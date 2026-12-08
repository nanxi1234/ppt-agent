from types import SimpleNamespace
from unittest.mock import Mock

import httpx
import pytest
from openai import BadRequestError
from pydantic import BaseModel

from src.config import ModelEndpoint, Settings
from src.llm_client import ModelClient, ModelError


class Answer(BaseModel):
    text: str


def make_client():
    endpoint = ModelEndpoint("test", "https://example.com/v1", "dummy")
    sdk = Mock()
    pause = Mock()
    client = ModelClient(Settings(endpoint, endpoint, endpoint), client_factory=Mock(return_value=sdk), sleep=pause)
    return client, sdk, pause


def response(content):
    return SimpleNamespace(choices=[SimpleNamespace(message=SimpleNamespace(content=content))])


def test_schema_failure_retries_and_validates():
    client, sdk, pause = make_client()
    sdk.chat.completions.create.side_effect = [response('{"text": 1}'), response('{"text": "通过"}')]
    result = client.complete("测试", Answer, kind="vlm", image=b"image")
    assert result == Answer(text="通过")
    assert sdk.chat.completions.create.call_args.kwargs["response_format"]["type"] == "json_schema"
    messages = sdk.chat.completions.create.call_args.kwargs["messages"]
    assert messages[1]["content"][1]["image_url"]["url"].startswith("data:image/png;base64,")
    assert "校验错误" in messages[-1]["content"]
    pause.assert_called_once_with(1)
    sdk.close.assert_called_once()


def test_fallback_then_fenced_json():
    client, sdk, pause = make_client()
    error = BadRequestError(
        "unsupported response_format",
        response=httpx.Response(400, request=httpx.Request("POST", "https://example.com")),
        body=None,
    )
    sdk.chat.completions.create.side_effect = [error, error, response('```json\n{"text":"ok"}\n```')]
    assert client.complete("test", Answer).text == "ok"
    assert "response_format" not in sdk.chat.completions.create.call_args.kwargs
    pause.assert_not_called()


def test_validation_failure_has_bounded_backoff():
    client, sdk, pause = make_client()
    sdk.chat.completions.create.return_value = response("invalid JSON")
    with pytest.raises(ModelError, match="3 次"):
        client.complete("test", Answer)
    assert [call.args for call in pause.call_args_list] == [(1,), (2,)]


def test_env_fallback(monkeypatch):
    monkeypatch.setenv("LLM_API_KEY", "test")
    monkeypatch.setenv("LLM_BASE_URL", "https://example.com/v1")
    monkeypatch.setenv("LLM_MODEL", "dummy")
    for kind in ("VLM", "STT"):
        for field in ("API_KEY", "BASE_URL", "MODEL"):
            monkeypatch.setenv(f"{kind}_{field}", "")
    settings = Settings.from_env()
    assert settings.vlm == settings.llm
    assert settings.stt == ModelEndpoint("test", "https://example.com/v1", "whisper-1")


def test_transcription_retains_segment_times(tmp_path):
    client, sdk, _ = make_client()
    audio = tmp_path / "sample.wav"
    audio.write_bytes(b"fixture")
    sdk.audio.transcriptions.create.return_value.model_dump.return_value = {
        "text": "示例",
        "segments": [{"id": 1, "start": 0.5, "end": 2.0, "text": "示例"}],
    }
    result = client.transcribe(audio)
    assert (result.segments[0].start, result.segments[0].end) == (0.5, 2.0)
    assert sdk.audio.transcriptions.create.call_args.kwargs["timestamp_granularities"] == ["segment"]


def test_deepseek_uses_json_mode_without_reasoning_and_validates():
    endpoint = ModelEndpoint("test", "https://api.deepseek.com", "deepseek-flash")
    sdk = Mock()
    sdk.chat.completions.create.return_value = response('{"text": "已解析"}')
    client = ModelClient(Settings(endpoint, endpoint, endpoint), client_factory=Mock(return_value=sdk))
    assert client.complete("测试", Answer).text == "已解析"
    options = sdk.chat.completions.create.call_args.kwargs
    assert options["model"] == "deepseek-flash"
    assert options["response_format"] == {"type": "json_object"}
    assert options["extra_body"] == {"thinking": {"type": "disabled"}}
