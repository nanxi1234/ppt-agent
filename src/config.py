"""Runtime configuration read from environment variables or a local .env."""

import os
from dataclasses import dataclass
from urllib.parse import urlsplit

from dotenv import load_dotenv


@dataclass(frozen=True, slots=True)
class ModelEndpoint:
    api_key: str
    base_url: str
    model: str

    @property
    def is_deepseek(self) -> bool:
        return urlsplit(self.base_url).hostname == "api.deepseek.com"


@dataclass(frozen=True, slots=True)
class Settings:
    llm: ModelEndpoint
    vlm: ModelEndpoint
    stt: ModelEndpoint
    max_context_chars: int = 80_000
    default_max_qa_rounds: int = 2

    @classmethod
    def from_env(cls) -> "Settings":
        load_dotenv()

        def value(name: str, default: str = "") -> str:
            return os.getenv(name, "").strip() or default

        def integer(name: str, default: str, minimum: int) -> int:
            raw = value(name, default)
            try:
                parsed = int(raw)
            except ValueError:
                raise ValueError(f"{name} 必须为整数") from None
            if parsed < minimum:
                raise ValueError(f"{name} 必须大于或等于 {minimum}")
            return parsed

        llm = ModelEndpoint(
            value("LLM_API_KEY"), value("LLM_BASE_URL", "https://api.openai.com/v1"),
            value("LLM_MODEL", "gpt-4o"),
        )
        vlm = ModelEndpoint(
            value("VLM_API_KEY", llm.api_key), value("VLM_BASE_URL", llm.base_url),
            value("VLM_MODEL", llm.model),
        )
        stt = ModelEndpoint(
            value("STT_API_KEY", llm.api_key), value("STT_BASE_URL", llm.base_url),
            value("STT_MODEL", "whisper-1"),
        )
        return cls(
            llm, vlm, stt,
            integer("MAX_CONTEXT_CHARS", "80000", 1),
            integer("DEFAULT_MAX_QA_ROUNDS", "2", 0),
        )
