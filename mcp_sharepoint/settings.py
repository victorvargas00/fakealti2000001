"""Configuration helpers for the SharePoint MCP server."""
from __future__ import annotations

from dataclasses import dataclass
import os
from typing import Optional


@dataclass(slots=True)
class SharePointSettings:
    """Holds the runtime configuration for the SharePoint integration."""

    tenant_id: str
    site_url: str
    client_id: str
    client_secret: str
    default_library: str
    download_text_extensions: tuple[str, ...] = (".txt", ".md", ".csv", ".json")

    @classmethod
    def from_env(cls, *, prefix: str = "SHAREPOINT_") -> "SharePointSettings":
        """Create settings from environment variables.

        Expected variables:
          - SHAREPOINT_TENANT_ID
          - SHAREPOINT_SITE_URL (full site url like https://<tenant>.sharepoint.com/sites/<site>)
          - SHAREPOINT_CLIENT_ID
          - SHAREPOINT_CLIENT_SECRET
          - SHAREPOINT_DEFAULT_LIBRARY (server relative path, e.g. "/Shared Documents")
        """

        def read(name: str, *, default: Optional[str] = None) -> str:
            value = os.getenv(f"{prefix}{name}")
            if value is None:
                if default is not None:
                    return default
                raise RuntimeError(f"Missing required env var {prefix}{name}")
            return value

        raw_extensions = os.getenv(f"{prefix}TEXT_EXTENSIONS", "")
        extensions: tuple[str, ...]
        if raw_extensions:
            cleaned = [chunk.strip() for chunk in raw_extensions.split(",") if chunk.strip()]
            extensions = tuple(ext if ext.startswith(".") else f".{ext}" for ext in cleaned)
        else:
            extensions = cls.download_text_extensions

        return cls(
            tenant_id=read("TENANT_ID"),
            site_url=read("SITE_URL"),
            client_id=read("CLIENT_ID"),
            client_secret=read("CLIENT_SECRET"),
            default_library=read("DEFAULT_LIBRARY"),
            download_text_extensions=extensions,
        )
