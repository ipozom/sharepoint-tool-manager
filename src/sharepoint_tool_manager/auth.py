from __future__ import annotations

import os
from dataclasses import dataclass

import msal

from .errors import ConfigurationError


GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]


@dataclass(frozen=True)
class AuthConfig:
    tenant_id: str
    client_id: str
    client_secret: str | None
    auth_mode: str

    @classmethod
    def from_env(cls) -> "AuthConfig":
        tenant_id = os.getenv("SPTM_TENANT_ID", "").strip()
        client_id = os.getenv("SPTM_CLIENT_ID", "").strip()
        client_secret = os.getenv("SPTM_CLIENT_SECRET", "").strip() or None
        auth_mode = os.getenv("SPTM_AUTH_MODE", "device-code").strip() or "device-code"
        if not tenant_id:
            raise ConfigurationError("SPTM_TENANT_ID is required")
        if not client_id:
            raise ConfigurationError("SPTM_CLIENT_ID is required")
        if auth_mode not in {"device-code", "client-secret"}:
            raise ConfigurationError("SPTM_AUTH_MODE must be 'device-code' or 'client-secret'")
        if auth_mode == "client-secret" and not client_secret:
            raise ConfigurationError("SPTM_CLIENT_SECRET is required for client-secret auth")
        return cls(
            tenant_id=tenant_id,
            client_id=client_id,
            client_secret=client_secret,
            auth_mode=auth_mode,
        )


class TokenProvider:
    def __init__(self, config: AuthConfig) -> None:
        self._config = config
        self._authority = f"https://login.microsoftonline.com/{config.tenant_id}"

    def get_access_token(self) -> str:
        if self._config.auth_mode == "client-secret":
            app = msal.ConfidentialClientApplication(
                client_id=self._config.client_id,
                client_credential=self._config.client_secret,
                authority=self._authority,
            )
            result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)
        else:
            app = msal.PublicClientApplication(
                client_id=self._config.client_id,
                authority=self._authority,
            )
            flow = app.initiate_device_flow(scopes=GRAPH_SCOPE)
            if "user_code" not in flow:
                raise ConfigurationError("Unable to start device code flow")
            print(flow["message"])
            result = app.acquire_token_by_device_flow(flow)
        access_token = result.get("access_token")
        if not access_token:
            error_message = result.get("error_description") or result.get("error") or "Authentication failed"
            raise ConfigurationError(error_message)
        return access_token
