from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
import wave

from openpyxl import Workbook

from src.ingestors import IngestionRouter
from src.ingestors import media_ingestor
from src.models import Transcript, TranscriptSegment


def test_workbook_streams_statistics_and_keeps_small_sheets(tmp_path):
    path = tmp_path / "metrics.xlsx"
    workbook = Workbook()
    main = workbook.active
    main.title = "营收"
    main.append(["项目", "金额", "说明"])
    for number in range(1, 36):
        main.append([f"项目 {number}", number, f"标记-{number:03}"])
    small = workbook.create_sheet("团队")
    small.append(["小组", "人数"])
    for index in range(30):
        small.append([f"组 {index}", index + 1])
    workbook.save(path)

    bundle = IngestionRouter().ingest([str(path)], tmp_path / "assets")
    revenue, teams = bundle.tables
    assert revenue.headers == ["项目", "金额", "说明"]
    assert len(revenue.rows) == 20
    assert "35 行" in revenue.summary
    assert "总和 630，均值 18，最小值 1，最大值 35" in revenue.summary
    assert "标记-035" not in bundle.sections[0].content_markdown
    assert bundle.sections[0].related_table_ids == [revenue.table_id]
    assert len(teams.rows) == 30
    assert "组 29" in bundle.sections[1].content_markdown


def test_csv_ragged_rows_remain_rectangular(tmp_path):
    path = tmp_path / "values.csv"
    path.write_text('类别;金额\n第一行;3\n第二行;4;含有|管道符\n', encoding="utf-8")
    bundle = IngestionRouter().ingest([str(path)], tmp_path / "assets")
    table = bundle.tables[0]
    assert table.headers == ["类别", "金额", "列 3"]
    assert table.rows == [["第一行", "3", ""], ["第二行", "4", "含有|管道符"]]
    assert "含有\\|管道符" in bundle.sections[0].content_markdown


def _wave_fixture(path: Path, samples: int) -> None:
    with wave.open(str(path), "wb") as recording:
        recording.setparams((1, 2, 8000, 0, "NONE", "not compressed"))
        recording.writeframes(b"\x00\x00" * samples)


def test_large_wav_without_ffmpeg_preserves_segment_offsets(tmp_path, monkeypatch):
    monkeypatch.setattr(media_ingestor, "MAX_UPLOAD_BYTES", 512)
    monkeypatch.setattr(media_ingestor.shutil, "which", lambda _: None)
    recording = tmp_path / "recording.wav"
    _wave_fixture(recording, 240)
    calls = []

    def transcribe(path):
        assert path.stat().st_size <= 512
        calls.append(path)
        return Transcript(text="预算项", segments=[TranscriptSegment(start=0.0, end=0.001, text="预算项")])

    client = Mock()
    client.transcribe.side_effect = transcribe
    bundle = IngestionRouter(client=client).ingest([str(recording)], tmp_path / "assets")
    assert len(calls) == 2
    assert bundle.sections[0].content_markdown == "[00:00:00.000 – 00:00:00.001] 预算项"
    assert bundle.sections[1].content_markdown == "[00:00:00.028 – 00:00:00.029] 预算项"
    assert not any(path.exists() for path in calls)


def test_normal_audio_without_ffmpeg_and_video_warning_remain_isolated(tmp_path, monkeypatch):
    monkeypatch.setattr(media_ingestor.shutil, "which", lambda _: None)
    video = tmp_path / "video.mp4"
    video.write_bytes(b"fixture")
    recording = tmp_path / "audio.mp3"
    recording.write_bytes(b"fixture")
    client = Mock()
    client.transcribe.return_value = Transcript(text="预算变更")
    bundle = IngestionRouter(client=client).ingest([str(video), str(recording)], tmp_path / "assets")
    client.transcribe.assert_called_once_with(recording)
    assert "[00:00:00.000] 预算变更" in bundle.sections[0].content_markdown
    assert any("ffmpeg" in message for message in bundle.warnings)


def test_video_transcription_uses_mono_mp3_and_keeps_other_parts(tmp_path, monkeypatch):
    monkeypatch.setattr(media_ingestor.shutil, "which", lambda _: "/fixture/ffmpeg")
    video = tmp_path / "video.webm"
    video.write_bytes(b"fixture")

    def extract(command, *, cwd, **kwargs):
        assert command[0] == "/fixture/ffmpeg"
        assert command[command.index("-ar") + 1] == "16000"
        assert command[command.index("-ac") + 1] == "1"
        (cwd / "audio-00000.mp3").write_bytes(b"fixture")
        (cwd / "audio-00001.mp3").write_bytes(b"fixture")
        (cwd / "segments.csv").write_text("audio-00000.mp3,0.0,60.0\naudio-00001.mp3,60.0,72.0")
        return SimpleNamespace(returncode=0)

    monkeypatch.setattr(media_ingestor.subprocess, "run", extract)
    client = Mock()
    client.transcribe.side_effect = [RuntimeError("配额错误"), Transcript(text="续录")]
    bundle = IngestionRouter(client=client).ingest([str(video)], tmp_path / "assets")
    assert bundle.sections[0].content_markdown == "[00:01:00.000] 续录"
    assert any("配额错误" in message for message in bundle.warnings)


def test_large_m4a_uses_native_decoder_without_ffmpeg(tmp_path, monkeypatch):
    from array import array
    from math import pi, sin

    import av

    audio = tmp_path / "recording.m4a"
    with av.open(str(audio), "w") as container:
        stream = container.add_stream("aac", rate=16000)
        stream.layout = "mono"
        for index in range(12):
            frame = av.AudioFrame(format="s16", layout="mono", samples=1024)
            frame.sample_rate = 16000
            frame.pts = index * frame.samples
            frame.planes[0].update(array("h", (round(16000 * sin(2 * pi * sample / 27)) for sample in range(1024))))
            for packet in stream.encode(frame):
                container.mux(packet)
        for packet in stream.encode(None):
            container.mux(packet)
    limit = 1024
    assert audio.stat().st_size > limit
    monkeypatch.setattr(media_ingestor, "MAX_UPLOAD_BYTES", limit)

    def impossible(_):
        raise AssertionError("音频分段不应查找系统 ffmpeg")

    monkeypatch.setattr(media_ingestor.shutil, "which", impossible)
    client = Mock()

    def transcribe(path):
        assert path.stat().st_size <= limit
        with wave.open(str(path), "rb") as recording:
            assert (recording.getnchannels(), recording.getframerate()) == (1, 16000)
        return Transcript(text="分段文字")

    client.transcribe.side_effect = transcribe
    bundle = IngestionRouter(client=client).ingest([str(audio)], tmp_path / "assets")
    assert not bundle.warnings
    assert len(bundle.sections) > 1
    assert bundle.sections[1].content_markdown == "[00:00:00.030] 分段文字"
