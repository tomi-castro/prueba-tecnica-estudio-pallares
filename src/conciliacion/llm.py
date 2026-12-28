"""Cliente LLM agnóstico con soporte para Gemini API (texto + visión + JSON estructurado)."""

from __future__ import annotations

import logging
import time
from typing import Callable, TypeVar

from pydantic import BaseModel

from conciliacion.config import Settings

logger = logging.getLogger(__name__)

T = TypeVar("T", bound=BaseModel)
R = TypeVar("R")


def _is_retryable_error(exc: Exception) -> bool:
    msg = str(exc).upper()
    return any(code in msg for code in ("429", "RESOURCE_EXHAUSTED", "503", "UNAVAILABLE", "TIMEOUT"))


class LLMClient:
    """Wrapper liviano sobre el proveedor LLM configurado.

    Si no hay API key o falta el SDK, opera en modo deshabilitado sin romper
    las etapas deterministas del pipeline. Incluye reintentos con backoff
    exponencial para respetar límites del tier gratuito.
    """

    def __init__(self, settings: Settings, *, max_retries: int = 4, base_delay: float = 2.0) -> None:
        self.settings = settings
        self.max_retries = max_retries
        self.base_delay = base_delay
        self._client = None
        self._init_client()

    def _call_with_retry(self, fn: Callable[[], R]) -> R:
        delay = self.base_delay
        for intento in range(1, self.max_retries + 1):
            try:
                return fn()
            except Exception as exc:
                if intento == self.max_retries or not _is_retryable_error(exc):
                    raise
                logger.warning(
                    "LLM rate limit/transitorio (intento %d/%d): %s. Reintentando en %.1fs...",
                    intento,
                    self.max_retries,
                    exc,
                    delay,
                )
                time.sleep(delay)
                delay *= 2
        raise RuntimeError("No debería alcanzarse este punto en _call_with_retry.")

    def _init_client(self) -> None:
        if self.settings.llm_provider != "gemini":
            logger.warning(
                "Proveedor '%s' no inicializado todavía; usando modo offline.",
                self.settings.llm_provider,
            )
            return
        if not self.settings.gemini_api_key:
            logger.info("GEMINI_API_KEY no configurada: ejecutando en modo determinista (sin LLM).")
            return
        try:
            from google import genai  # type: ignore[import-not-found]

            self._client = genai.Client(api_key=self.settings.gemini_api_key)
        except ImportError:
            logger.warning("Librería 'google-genai' no instalada; ejecutando sin LLM.")

    @property
    def enabled(self) -> bool:
        return self._client is not None

    def generate_text(
        self,
        prompt: str,
        *,
        system_instruction: str | None = None,
        temperature: float = 0.1,
    ) -> str | None:
        """Genera texto libre (ej. resumen ejecutivo o explicación contable)."""
        if not self.enabled:
            return None

        from google.genai import types  # type: ignore[import-not-found]

        config = types.GenerateContentConfig(
            temperature=temperature,
            system_instruction=system_instruction,
        )
        response = self._call_with_retry(
            lambda: self._client.models.generate_content(
                model=self.settings.llm_model,
                contents=prompt,
                config=config,
            )
        )
        return response.text

    def extract_structured(
        self,
        prompt: str,
        response_schema: type[T],
        *,
        file_bytes: bytes | None = None,
        mime_type: str | None = None,
        system_instruction: str | None = None,
    ) -> T | None:
        """Invoca al LLM exigiendo una respuesta validada contra un modelo Pydantic.

        Soporta adjuntar un archivo (PDF escaneado o imagen JPG/PNG) para visión multimodal.
        """
        if not self.enabled:
            return None

        from google.genai import types  # type: ignore[import-not-found]

        contents: list[object] = [prompt]
        if file_bytes is not None and mime_type is not None:
            contents.append(types.Part.from_bytes(data=file_bytes, mime_type=mime_type))

        config = types.GenerateContentConfig(
            temperature=0.0,
            system_instruction=system_instruction,
            response_mime_type="application/json",
            response_schema=response_schema,
        )
        response = self._call_with_retry(
            lambda: self._client.models.generate_content(
                model=self.settings.llm_model,
                contents=contents,
                config=config,
            )
        )
        if not response.text:
            return None
        return response_schema.model_validate_json(response.text)
