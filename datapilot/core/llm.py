"""Provider-agnostic LLM abstraction supporting Gemini, OpenAI, and deterministic mode."""

from __future__ import annotations

import logging
from typing import Any

from datapilot.core.config import Settings, get_settings

logger = logging.getLogger(__name__)


class LLMClient:
    """Wraps Gemini and OpenAI SDKs with safe lazy imports and deterministic fallback."""

    def __init__(self, settings: Settings | None = None) -> None:
        self.settings = settings or get_settings()
        self.provider = self.settings.active_llm_provider()

    @property
    def is_available(self) -> bool:
        return self.provider in {"gemini", "openai"}

    @property
    def provider_label(self) -> str:
        if self.provider == "gemini":
            return f"Gemini ({self.settings.gemini_model})"
        if self.provider == "openai":
            return f"OpenAI ({self.settings.openai_model})"
        return "Deterministic Engine (No LLM Key)"

    def generate_text(self, prompt: str, system_prompt: str = "", temperature: float = 0.2) -> str | None:
        """Return LLM response text, or None if unavailable or on error (never leaks keys)."""
        if not self.is_available:
            return None

        try:
            if self.provider == "gemini":
                return self._call_gemini(prompt, system_prompt, temperature)
            if self.provider == "openai":
                return self._call_openai(prompt, system_prompt, temperature)
        except Exception as exc:  # noqa: BLE001
            # Log exception type only to avoid accidentally printing sensitive request context.
            logger.warning("LLM call via %s failed (%s); falling back to deterministic mode.", self.provider, type(exc).__name__)
            return None
        return None

    def _call_gemini(self, prompt: str, system_prompt: str, temperature: float) -> str | None:
        from google import genai
        from google.genai import types

        assert self.settings.gemini_api_key is not None
        client = genai.Client(api_key=self.settings.gemini_api_key.get_secret_value())
        config = types.GenerateContentConfig(
            system_instruction=system_prompt or None,
            temperature=temperature,
        )
        response = client.models.generate_content(
            model=self.settings.gemini_model,
            contents=prompt,
            config=config,
        )
        text = getattr(response, "text", None)
        return text.strip() if text else None

    def _call_openai(self, prompt: str, system_prompt: str, temperature: float) -> str | None:
        from openai import OpenAI

        assert self.settings.openai_api_key is not None
        client = OpenAI(api_key=self.settings.openai_api_key.get_secret_value())
        messages: list[dict[str, Any]] = []
        if system_prompt:
            messages.append({"role": "system", "content": system_prompt})
        messages.append({"role": "user", "content": prompt})
        response = client.chat.completions.create(
            model=self.settings.openai_model,
            messages=messages,
            temperature=temperature,
        )
        content = response.choices[0].message.content if response.choices else None
        return content.strip() if content else None
