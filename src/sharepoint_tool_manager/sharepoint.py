from __future__ import annotations

import base64
from pathlib import Path
from urllib.parse import quote

import requests

from .errors import SharePointApiError


class GraphSharePointClient:
    def __init__(self, token_provider) -> None:
        self._token_provider = token_provider

    def resolve_site_id(self, site_host: str, site_path: str) -> str:
        encoded_site_path = quote(site_path)
        response = self._request(
            f"https://graph.microsoft.com/v1.0/sites/{site_host}:{encoded_site_path}"
        )
        site_id = response.get("id")
        if not site_id:
            raise SharePointApiError("Site lookup succeeded but no site id was returned")
        return site_id

    def download_drive_item(self, site_id: str, drive_id: str, item_path: str, output_path: Path) -> Path:
        encoded_item_path = quote(item_path)
        download_url = (
            f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root:/{encoded_item_path}:/content"
        )
        response = requests.get(
            download_url,
            headers=self._headers(),
            timeout=60,
        )
        if response.status_code >= 400:
            raise SharePointApiError(self._format_error(response))
        output_path.write_bytes(response.content)
        return output_path

    def download_shared_item(self, share_url: str, output_path: Path) -> Path:
        encoded_share_url = _encode_share_url(share_url)
        download_url = f"https://graph.microsoft.com/v1.0/shares/{encoded_share_url}/driveItem/content"
        response = requests.get(
            download_url,
            headers=self._headers(),
            timeout=60,
        )
        if response.status_code >= 400:
            raise SharePointApiError(self._format_error(response))
        output_path.write_bytes(response.content)
        return output_path

    def _request(self, url: str) -> dict:
        response = requests.get(url, headers=self._headers(), timeout=30)
        if response.status_code >= 400:
            raise SharePointApiError(self._format_error(response))
        return response.json()

    def _headers(self) -> dict[str, str]:
        return {
            "Authorization": f"Bearer {self._token_provider.get_access_token()}",
            "Accept": "application/json",
        }

    @staticmethod
    def _format_error(response: requests.Response) -> str:
        try:
            payload = response.json()
        except ValueError:
            payload = {"error": {"message": response.text}}
        error = payload.get("error", {})
        message = error.get("message") or response.text or "Graph request failed"
        return f"HTTP {response.status_code}: {message}"


def _encode_share_url(share_url: str) -> str:
    raw_bytes = share_url.encode("utf-8")
    encoded = base64.b64encode(raw_bytes).decode("utf-8")
    encoded = encoded.rstrip("=").replace("/", "_").replace("+", "-")
    return f"u!{encoded}"
