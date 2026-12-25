"""Application configuration with secret protection."""

from __future__ import annotations

from functools import lru_cache
from pathlib import Path
from typing import Literal

from pydantic import Field, SecretStr
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    """Runtime settings loaded from environment variables or .env file."""

    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    app_name: str = "DataPilot AI"
    app_env: Literal["development", "production", "test"] = "development"
    app_debug: bool = False
    api_host: str = "0.0.0.0"
    api_port: int = 8000
    api_base_url: str = "http://127.0.0.1:8000"
    cors_origins: str = "http://localhost:8501,http://127.0.0.1:8501"

    data_dir: Path = Path("./data")
    database_url: str = "sqlite:///./data/datapilot.db"
    max_upload_mb: int = 100
    csv_chunk_size: int = 25_000
    max_excel_preview_rows: int = 50_000

    llm_provider: Literal["auto", "gemini", "openai", "none"] = "auto"
    gemini_api_key: SecretStr | None = Field(default=None)
    gemini_model: str = "gemini-2.5-flash"
    openai_api_key: SecretStr | None = Field(default=None)
    openai_model: str = "gpt-4o-mini"

    @property
    def cors_origin_list(self) -> list[str]:
        origins = [o.strip() for o in self.cors_origins.split(",") if o.strip()]
        if self.app_env == "production":
            origins = [o for o in origins if o != "*"]
        return origins

    @property
    def uploads_dir(self) -> Path:
        return self.data_dir / "uploads"

    @property
    def artifacts_dir(self) -> Path:
        return self.data_dir / "artifacts"

    def active_llm_provider(self) -> Literal["gemini", "openai", "none"]:
        """Resolve which LLM provider is currently configured without leaking keys."""
        has_gemini = bool(self.gemini_api_key and self.gemini_api_key.get_secret_value().strip())
        has_openai = bool(self.openai_api_key and self.openai_api_key.get_secret_value().strip())

        if self.llm_provider == "none":
            return "none"
        if self.llm_provider == "gemini":
            return "gemini" if has_gemini else "none"
        if self.llm_provider == "openai":
            return "openai" if has_openai else "none"
        # Auto mode: prefer Gemini, fallback to OpenAI, else deterministic
        if has_gemini:
            return "gemini"
        if has_openai:
            return "openai"
        return "none"


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    settings = Settings()
    settings.data_dir.mkdir(parents=True, exist_ok=True)
    settings.uploads_dir.mkdir(parents=True, exist_ok=True)
    settings.artifacts_dir.mkdir(parents=True, exist_ok=True)
    return settings
