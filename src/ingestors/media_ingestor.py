"""Extract audio and transcribe it while retaining the source timeline."""

from __future__ import annotations

import csv
import shutil
import subprocess
import wave
from collections.abc import Iterator
from pathlib import Path
from tempfile import TemporaryDirectory

import av

from .base import BaseIngestor, IngestContext

MAX_UPLOAD_BYTES = 24_000_000
VIDEO_SUFFIXES = frozenset({".mp4", ".mov", ".webm"})
CHUNK_SECONDS = 1200


def _timestamp(seconds: float) -> str:
    milliseconds = max(0, round(seconds * 1000))
    minutes, rest = divmod(milliseconds, 60_000)
    hours, minutes = divmod(minutes, 60)
    secs, millis = divmod(rest, 1000)
    return f"{hours:02}:{minutes:02}:{secs:02}.{millis:03}"


def _wav_parts(path: Path, directory: Path) -> Iterator[tuple[Path, float]]:
    with wave.open(str(path), "rb") as source:
        params = source.getparams()
        frame_size = params.nchannels * params.sampwidth
        max_frames = (MAX_UPLOAD_BYTES - 64) // frame_size
        if max_frames < 1:
            raise ValueError("音频每帧大小超过上传上限")
        offset_frames = 0
        while data := source.readframes(max_frames):
            target = directory / f"chunk-{offset_frames}.wav"
            with wave.open(str(target), "wb") as chunk:
                chunk.setnchannels(params.nchannels)
                chunk.setsampwidth(params.sampwidth)
                chunk.setframerate(params.framerate)
                chunk.writeframes(data)
            yield target, offset_frames / params.framerate
            target.unlink()
            offset_frames += len(data) // frame_size


def _compressed_parts(path: Path, directory: Path) -> Iterator[tuple[Path, float]]:
    sample_rate = 16000
    sample_width = 2
    byte_limit = (MAX_UPLOAD_BYTES - 64) // sample_width * sample_width
    if byte_limit < sample_width:
        raise ValueError("音频每帧大小超过上传上限")

    def pcm_frames(container, stream):
        resampler = av.AudioResampler(format="s16", layout="mono", rate=sample_rate)
        for frame in container.decode(stream):
            yield from resampler.resample(frame)
        yield from resampler.resample(None)

    def write_chunk(data: bytearray, frame_offset: int) -> tuple[Path, float]:
        target = directory / f"chunk-{frame_offset}.wav"
        with wave.open(str(target), "wb") as chunk:
            chunk.setnchannels(1)
            chunk.setsampwidth(sample_width)
            chunk.setframerate(sample_rate)
            chunk.writeframes(data)
        return target, frame_offset / sample_rate

    with av.open(str(path)) as container:
        if not container.streams.audio:
            raise ValueError("未检测到可以转写的音轨")
        offset = 0
        buffer = bytearray()
        for frame in pcm_frames(container, container.streams.audio[0]):
            data = memoryview(frame.planes[0])[:frame.samples * sample_width]
            while data:
                size = min(byte_limit - len(buffer), len(data))
                buffer.extend(data[:size])
                data = data[size:]
                if len(buffer) == byte_limit:
                    target, seconds = write_chunk(buffer, offset)
                    yield target, seconds
                    target.unlink()
                    offset += len(buffer) // sample_width
                    buffer.clear()
        if buffer:
            target, seconds = write_chunk(buffer, offset)
            yield target, seconds
            target.unlink()


def _video_parts(path: Path, directory: Path, executable: str) -> Iterator[tuple[Path, float]]:
    result = subprocess.run(
        [
            executable,
            "-nostdin", "-hide_banner", "-loglevel", "error",
            "-i", str(path.resolve()), "-map", "0:a:0", "-vn",
            "-ar", "16000", "-ac", "1", "-c:a", "libmp3lame", "-b:a", "64k",
            "-f", "segment", "-segment_time", str(CHUNK_SECONDS),
            "-segment_list", "segments.csv", "-segment_list_type", "csv",
            "-reset_timestamps", "1", "audio-%05d.mp3",
        ],
        cwd=directory,
        capture_output=True,
        text=True,
        timeout=1800,
    )
    if result.returncode:
        message = result.stderr.strip().splitlines()
        raise ValueError(f"ffmpeg 无法读取音轨（退出码 {result.returncode}）" + (f"：{message[-1]}" if message else ""))
    manifest = directory / "segments.csv"
    if not manifest.is_file():
        raise ValueError("未检测到可以转写的音轨")
    with manifest.open(encoding="utf-8", newline="") as listing:
        for name, start, _ in csv.reader(listing):
            yield directory / name, float(start)


class MediaIngestor(BaseIngestor):
    source_type = "audio"

    def ingest(self, source: Path | str, ctx: IngestContext) -> None:
        path = Path(source)
        suffix = path.suffix.lower()
        video = suffix in VIDEO_SUFFIXES
        oversized = path.stat().st_size > MAX_UPLOAD_BYTES
        executable = shutil.which("ffmpeg") if video else None
        if video and not executable:
            ctx.warn("缺少 ffmpeg，已跳过视频音轨提取")
            return
        if not ctx.client.available("stt"):
            ctx.warn("语音转写服务未配置，无法提取音频内容")
            return
        with TemporaryDirectory(prefix="ppt-agent-audio-") as workspace:
            workdir = Path(workspace)
            if video:
                parts = _video_parts(path, workdir, executable)
            elif not oversized:
                parts = iter([(path, 0.0)])
            elif suffix == ".wav":
                try:
                    with wave.open(str(path), "rb"):
                        pass
                except (wave.Error, EOFError):
                    parts = _compressed_parts(path, workdir)
                else:
                    parts = _wav_parts(path, workdir)
            else:
                parts = _compressed_parts(path, workdir)

            had_part = False
            for part, offset in parts:
                had_part = True
                if part.stat().st_size > MAX_UPLOAD_BYTES:
                    ctx.warn(f"跳过 {_timestamp(offset)} 起的片段，分段文件仍超过 24 MB")
                    continue
                try:
                    transcript = ctx.client.transcribe(part)
                except Exception as exc:
                    ctx.warn(f"{_timestamp(offset)} 起的片段转写失败：{exc}")
                    continue
                lines = [
                    f"[{_timestamp(offset + segment.start)} – {_timestamp(offset + segment.end)}] {segment.text.strip()}"
                    for segment in transcript.segments if segment.text.strip()
                ]
                if not lines and transcript.text.strip():
                    lines.append(f"[{_timestamp(offset)}] {transcript.text.strip()}")
                if lines:
                    ctx.add_section(f"{path.stem} · {_timestamp(offset)}", "\n\n".join(lines))
                else:
                    ctx.warn(f"{_timestamp(offset)} 起的片段无可转写的语音")
            if not had_part:
                ctx.warn("未检测到可以转写的音轨")
