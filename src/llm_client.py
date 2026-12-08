"""OpenAI-compatible chat, vision and transcription with validated results."""

import base64
import json
import re
import time
from pathlib import Path
from typing import Callable, Literal, TypeVar

from openai import APIConnectionError, APIStatusError, BadRequestError, OpenAI
from pydantic import BaseModel, ValidationError

from .config import ModelEndpoint, Settings
from .models import Transcript

T = TypeVar("T", bound=BaseModel)
Result = TypeVar("Result")
ModelKind = Literal["llm", "vlm", "stt"]


class ModelError(RuntimeError):
    """A model request failed or returned unusable data."""


def _message_json(content: str) -> str:
    fence = re.fullmatch(r"\s*```(?:json)?\s*(.*?)\s*```\s*", content, re.S | re.I)
    return fence[1] if fence else content


class ModelClient:
    def __init__(
        self,
        settings: Settings | None = None,
        *,
        attempts: int = 3,
        sleep: Callable[[float], None] = time.sleep,
        client_factory: Callable[..., OpenAI] = OpenAI,
    ) -> None:
        if attempts < 1:
            raise ValueError("attempts 必须大于或等于 1")
        self.settings = settings or Settings.from_env()
        self.attempts = attempts
        self._sleep = sleep
        self._factory = client_factory

    def available(self, kind: ModelKind) -> bool:
        return getattr(self.settings, kind).api_key not in ("", "your_api_key")

    def _connect(self, kind: ModelKind) -> tuple[OpenAI, ModelEndpoint]:
        if not self.available(kind):
            raise ModelError(f"请在 .env 中配置 {kind.upper()}_API_KEY")
        endpoint = getattr(self.settings, kind)
        return self._factory(
            api_key=endpoint.api_key, base_url=endpoint.base_url, max_retries=0, timeout=90,
        ), endpoint

    def _retry(self, operation: Callable[[], Result], kind: ModelKind) -> Result:
        for attempt in range(self.attempts):
            try:
                return operation()
            except APIStatusError as exc:
                if exc.status_code not in (408, 409, 429) and exc.status_code < 500:
                    raise ModelError(f"{kind.upper()} 请求失败（HTTP {exc.status_code}）") from exc
                failure = exc
            except (APIConnectionError, ValidationError, ValueError) as exc:
                failure = exc
            if attempt + 1 < self.attempts:
                self._sleep(2**attempt)
        detail = str(failure).strip().replace("\n", " ")
        detail = f"：{detail[:240]}" if detail else ""
        raise ModelError(
            f"{kind.upper()} 请求在 {self.attempts} 次尝试后失败"
            f"（{type(failure).__name__}{detail}）"
        ) from failure

    def complete(
        self,
        prompt: str,
        response_model: type[T],
        *,
        kind: Literal["llm", "vlm"] = "llm",
        image: bytes | None = None,
        mime_type: str = "image/png",
    ) -> T:
        client, endpoint = self._connect(kind)
        schema = response_model.model_json_schema()
        instruction = "只返回符合这个 JSON Schema 的 JSON 对象。\n" + json.dumps(schema, ensure_ascii=False)
        content: str | list[dict] = prompt
        if image is not None:
            data = base64.b64encode(image).decode("ascii")
            content = [
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": f"data:{mime_type};base64,{data}"}},
            ]
        messages = [{"role": "system", "content": instruction}, {"role": "user", "content": content}]
        formats = [
            {"type": "json_schema", "json_schema": {"name": response_model.__name__, "schema": schema, "strict": False}},
            {"type": "json_object"},
            None,
        ]
        if endpoint.is_deepseek:
            # DeepSeek's Chat Completions supports JSON mode, with schemas validated locally.
            formats = [{"type": "json_object"}]
        format_index = 0
        validation_feedback = ""

        def request() -> T:
            nonlocal format_index, validation_feedback
            while True:
                try:
                    kwargs = {}
                    if formats[format_index] is not None:
                        kwargs["response_format"] = formats[format_index]
                    if endpoint.is_deepseek:
                        kwargs["extra_body"] = {"thinking": {"type": "disabled"}}
                    attempt_messages = list(messages)
                    if validation_feedback:
                        attempt_messages.append({
                            "role": "user",
                            "content": (
                                "上一次输出未通过结构化校验。请修正后重新输出完整 JSON。"
                                f"\n校验错误：{validation_feedback[:1500]}"
                            ),
                        })
                    result = client.chat.completions.create(
                        model=endpoint.model,
                        messages=attempt_messages,
                        **kwargs,
                    )
                    break
                except BadRequestError as exc:
                    message = str(exc).lower()
                    if format_index + 1 == len(formats) or not any(
                        term in message for term in ("response_format", "json_schema", "json_object", "structured output")
                    ):
                        raise
                    format_index += 1
            if not result.choices or not isinstance(result.choices[0].message.content, str):
                validation_feedback = "模型没有返回 JSON 文本。"
                raise ValueError("模型没有返回 JSON 文本")
            try:
                return response_model.model_validate_json(
                    _message_json(result.choices[0].message.content)
                )
            except (ValidationError, ValueError) as exc:
                validation_feedback = str(exc)
                raise

        try:
            return self._retry(request, kind)
        finally:
            client.close()

    def transcribe(self, path: Path) -> Transcript:
        client, endpoint = self._connect("stt")

        def request() -> Transcript:
            with path.open("rb") as audio:
                try:
                    result = client.audio.transcriptions.create(
                        file=audio, model=endpoint.model, response_format="verbose_json",
                        timestamp_granularities=["segment"],
                    )
                except BadRequestError as exc:
                    if not any(term in str(exc).lower() for term in ("response_format", "timestamp", "verbose_json")):
                        raise
                    audio.seek(0)
                    result = client.audio.transcriptions.create(file=audio, model=endpoint.model, response_format="json")
            payload = result.model_dump(exclude_none=True)
            return Transcript.model_validate({
                "text": payload.get("text", ""),
                "segments": [
                    {key: segment.get(key) for key in ("start", "end", "text")}
                    for segment in payload.get("segments", [])
                ],
            })

        try:
            return self._retry(request, "stt")
        finally:
            client.close()
