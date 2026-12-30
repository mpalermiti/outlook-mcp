"""Made-up sign-ins for the Mac carry-over tests (#244), offline and on the runner.

The token caches here are written by MSAL's own ``TokenCache.add``, the code that
wrote the real ones under every azure-identity version, so their shape is not a
guess. Every id, name and token is invented.
"""

from __future__ import annotations

import base64
import json

import msal
from azure.identity import AuthenticationRecord

SERVICE = "Microsoft.Developer.IdentityService"
SHARED = (SERVICE, "MSALCache")  # every cache, up to azure-identity 1.26
OWN = (SERVICE, "outlook-mcp.nocae")  # this server's, from 1.27

ENVIRONMENT = "login.microsoftonline.com"
TENANT = "9188040d-6c67-4c5b-b112-36a304b66dad"  # the personal-account tenant
CLIENT_ID = "11111111-1111-4111-8111-111111111111"
OTHER_CLIENT_ID = "22222222-2222-4222-8222-222222222222"
USER = "00000000-0000-0000-aaaa-000000000001"
OTHER_USER = "00000000-0000-0000-bbbb-000000000002"
USERNAME = "someone@example.com"
OTHER_USERNAME = "someone.else@example.com"
SCOPES = ["https://graph.microsoft.com/Mail.ReadWrite", "https://graph.microsoft.com/User.Read"]
# A second sign-in of the same account and app, consented for less. MSAL files a
# refresh token under its scope list, so the two are two entries.
NARROW_SCOPES = ["https://graph.microsoft.com/Mail.Read", "https://graph.microsoft.com/User.Read"]

REFRESH_TOKEN = "made-up-refresh-token-saved-under-1.26"
ACCESS_TOKEN = "made-up-access-token-saved-under-1.26"
ID_TOKEN = "made-up.id-token.saved-under-1.26"


def home_account_id(user: str = USER) -> str:
    return f"{user}.{TENANT}"


def client_info(user: str = USER) -> str:
    raw = json.dumps({"uid": user, "utid": TENANT}).encode()
    return base64.urlsafe_b64encode(raw).decode().rstrip("=")


def record(
    user: str = USER,
    client_id: str = CLIENT_ID,
    username: str = USERNAME,
    authority: str = ENVIRONMENT,
) -> AuthenticationRecord:
    """The record `outlook-mcp auth` saved for that sign-in."""
    return AuthenticationRecord(
        tenant_id=TENANT,
        client_id=client_id,
        authority=authority,
        home_account_id=home_account_id(user),
        username=username,
    )


def sign_in(
    cache: msal.SerializableTokenCache,
    *,
    user: str = USER,
    client_id: str = CLIENT_ID,
    username: str = USERNAME,
    refresh_token: str = REFRESH_TOKEN,
    written: int = 1_000_000,
    environment: str = ENVIRONMENT,
    family: str | None = None,
    scopes: list[str] | None = None,
) -> msal.SerializableTokenCache:
    """Add one sign-in to `cache`, as MSAL does after a device-code flow."""
    response = {
        "token_type": "Bearer",
        "expires_in": 3600,
        "access_token": ACCESS_TOKEN,
        "refresh_token": refresh_token,
        "id_token": ID_TOKEN,
        "id_token_claims": {"sub": user, "preferred_username": username, "tid": TENANT},
        "client_info": client_info(user),
    }
    if family:
        response["foci"] = family
    cache.add(
        {
            "client_id": client_id,
            "scope": SCOPES if scopes is None else scopes,
            "token_endpoint": f"https://{environment}/consumers/oauth2/v2.0/token",
            "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
            "response": response,
        },
        now=written,
    )
    return cache


def cache_with(*sign_ins: dict) -> str:
    """The text of a Keychain item holding these sign-ins (keyword sets for `sign_in`)."""
    cache = msal.SerializableTokenCache()
    for keywords in sign_ins:
        sign_in(cache, **keywords)
    return cache.serialize()


def held(text: str, section: str) -> list[dict]:
    """The entries of one section of an item's text."""
    return list(json.loads(text).get(section, {}).values())


def refresh_tokens(text: str) -> set[str]:
    return {entry["secret"] for entry in held(text, "RefreshToken")}
