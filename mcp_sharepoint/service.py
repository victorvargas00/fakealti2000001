"""SharePoint client helpers used by the MCP server."""
from __future__ import annotations

from dataclasses import dataclass
import io
import os
from typing import Sequence

try:  # Optional dependency, load lazily so imports fail with a friendly message
    from office365.runtime.auth.client_credential import ClientCredential
    from office365.sharepoint.client_context import ClientContext
except ImportError as exc:  # pragma: no cover - runtime guard
    raise ImportError(
        "office365-rest-python-client is required. Install with 'pip install "
        "office365-rest-python-client'."
    ) from exc

from .settings import SharePointSettings


@dataclass(slots=True)
class SharePointFile:
    """Represents a SharePoint file or folder."""

    name: str
    server_relative_path: str
    is_folder: bool
    size: int
    download_url: str

@dataclass(slots=True)
class SharePointDownload:
    file: SharePointFile
    content: str | bytes


class SharePointService:
    """Thin wrapper around the Office 365 SharePoint client."""

    def __init__(self, settings: SharePointSettings) -> None:
        self._settings = settings
        self._credential = ClientCredential(settings.client_id, settings.client_secret)

    def _context(self) -> ClientContext:
        ctx = ClientContext(self._settings.site_url).with_credentials(self._credential)
        return ctx

    @property
    def default_library(self) -> str:
        return self._settings.default_library

    @staticmethod
    def _ensure_server_relative(path: str) -> str:
        if not path.startswith("/"):
            return f"/{path}"
        return path

    def list_folder(self, server_relative_path: str | None = None) -> Sequence[SharePointFile]:
        """List folders and files inside the given SharePoint folder."""

        target_path = self._ensure_server_relative(server_relative_path or self.default_library)
        ctx = self._context()
        folder = ctx.web.get_folder_by_server_relative_url(target_path)
        ctx.load(folder.files)
        ctx.load(folder.folders)
        ctx.execute_query()

        items: list[SharePointFile] = []

        for subfolder in folder.folders:  # type: ignore[attr-defined]
            items.append(
                SharePointFile(
                    name=subfolder.properties.get("Name", ""),
                    server_relative_path=subfolder.properties.get("ServerRelativeUrl", target_path),
                    is_folder=True,
                    size=0,
                    download_url=self.build_absolute_url(subfolder.properties.get("ServerRelativeUrl", target_path)),
                )
            )

        for sp_file in folder.files:  # type: ignore[attr-defined]
            items.append(
                SharePointFile(
                    name=sp_file.properties.get("Name", ""),
                    server_relative_path=sp_file.properties.get("ServerRelativeUrl", target_path),
                    is_folder=False,
                    size=int(sp_file.properties.get("Length", 0)),
                    download_url=self.build_absolute_url(sp_file.properties.get("ServerRelativeUrl", target_path)),
                )
            )

        return items

    def download_file(self, server_relative_path: str, *, as_text: bool | None = None) -> SharePointDownload:
        """Download a SharePoint file and return its payload."""

        relative_path = self._ensure_server_relative(server_relative_path)
        ctx = self._context()
        sp_file = ctx.web.get_file_by_server_relative_url(relative_path)
        ctx.load(sp_file)
        buffer = io.BytesIO()
        sp_file.download(buffer)
        ctx.execute_query()
        payload = buffer.getvalue()
        is_text = self._should_return_text(relative_path) if as_text is None else as_text
        content: str | bytes = payload.decode("utf-8", errors="replace") if is_text else payload
        file_info = SharePointFile(
            name=os.path.basename(relative_path),
            server_relative_path=relative_path,
            is_folder=False,
            size=len(payload),
            download_url=self.build_absolute_url(relative_path),
        )
        return SharePointDownload(file=file_info, content=content)

    def upload_file(self, server_relative_folder: str, name: str, data: bytes) -> SharePointFile:
        folder_path = self._ensure_server_relative(server_relative_folder)
        ctx = self._context()
        folder = ctx.web.get_folder_by_server_relative_url(folder_path)
        folder.upload_file(name, data)
        ctx.execute_query()
        server_path = f"{folder_path.rstrip('/')}/{name}"
        return SharePointFile(
            name=name,
            server_relative_path=server_path,
            is_folder=False,
            size=len(data),
            download_url=self.build_absolute_url(server_path),
        )

    def build_absolute_url(self, server_relative_path: str) -> str:
        trimmed_site = self._settings.site_url.rstrip("/")
        trimmed_rel = self._ensure_server_relative(server_relative_path).lstrip("/")
        return f"{trimmed_site}/{trimmed_rel}"

    def _should_return_text(self, path: str) -> bool:
        return any(path.lower().endswith(ext.lower()) for ext in self._settings.download_text_extensions)
