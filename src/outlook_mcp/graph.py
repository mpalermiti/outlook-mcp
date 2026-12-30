"""Microsoft Graph client factory."""

from __future__ import annotations

from typing import Any

from kiota_authentication_azure.azure_identity_authentication_provider import (
    AzureIdentityAuthenticationProvider,
)
from msgraph import GraphRequestAdapter, GraphServiceClient

from outlook_mcp.errors import AuthRequiredError
from outlook_mcp.intents import ids

# The only host the SDK client may authenticate a request to. The raw delta
# path pins the same host for the same reason (`tools/_delta.py`).
GRAPH_HOST = "graph.microsoft.com"


class GraphClient:
    """Wrapper around the Microsoft Graph SDK client."""

    def __init__(self, credential: Any) -> None:
        if credential is None:
            raise AuthRequiredError()
        # Disable CAE (Continuous Access Evaluation) — the default enables it,
        # which forces a fresh interactive auth flow instead of using the
        # cached token from `outlook-mcp auth`. It would also persist through
        # a SECOND cache: azure-identity adds a suffix to every cache name
        # (.nocae for this non-CAE cache, .cae for a CAE one), and each has its
        # own signal file in ~/.IdentityService and, on macOS from
        # azure-identity 1.27, its own Keychain item. The sign-in is in the
        # non-CAE one, and that is the only one `_mac_signin.py` carries over
        # from 1.26: ~/.IdentityService/outlook-mcp.nocae.
        #
        # `allowed_hosts` because kiota's default is "every host is valid": the
        # provider asks the credential for a token scoped to whatever host a
        # request names and attaches it. Every SDK request here goes to Graph,
        # including the `@odata.nextLink` pages followed with `with_url`, so a
        # request anywhere else is one this server never meant to authenticate
        # — it goes out with no token, and none is minted for it.
        auth_provider = AzureIdentityAuthenticationProvider(
            credential, is_cae_enabled=False, allowed_hosts=[GRAPH_HOST]
        )
        # A process that loads an intent tool asks for immutable ids on every request
        # (decision D2, `intents/ids.py`); any other process builds the SDK's default.
        http_client = ids.sdk_client() if ids.IMMUTABLE_IDS else None
        request_adapter = GraphRequestAdapter(auth_provider, http_client)
        self.sdk_client = GraphServiceClient(request_adapter=request_adapter)
        # Retained so delta-query tools can mint raw bearer tokens for direct
        # httpx calls to Graph's *delta endpoints — the SDK's typed delta
        # builders rebuild URL templates from query-parameter dataclasses and
        # silently drop the ``@removed`` annotation we need to surface to
        # callers, so the delta module bypasses the SDK.
        self.credential = credential
