import json
import os
import msal
from pathlib import Path

BASE_DIR = Path(os.environ.get("SYNC_WORK_DIR", str(Path(__file__).resolve().parent)))
CONFIG = json.loads((BASE_DIR / "config.json").read_text())
CACHE_FILE = BASE_DIR / "token_cache.json"

SCOPES = ["Calendars.ReadWrite"]

def get_token(interactive=False):
    cache = msal.SerializableTokenCache()

    if CACHE_FILE.exists():
        cache.deserialize(CACHE_FILE.read_text())

    app = msal.PublicClientApplication(
        CONFIG["client_id"],
        authority=(
            "https://login.microsoftonline.com/"
            + CONFIG["tenant_id"]
        ),
        token_cache=cache
    )

    accounts = app.get_accounts()
    result = None

    if accounts:
        result = app.acquire_token_silent(
            SCOPES,
            account=accounts[0]
        )

    if not result or "access_token" not in result:
        if not interactive:
            raise RuntimeError(
                "Silent authentication failed. "
                "Interactive sign-in is required."
            )

        flow = app.initiate_device_flow(scopes=SCOPES)

        if "user_code" not in flow:
            raise RuntimeError("Device authentication failed.")

        print(flow["message"], flush=True)
        result = app.acquire_token_by_device_flow(flow)

    if cache.has_state_changed:
        fd = os.open(
            CACHE_FILE,
            os.O_WRONLY | os.O_CREAT | os.O_TRUNC,
            0o600
        )
        with os.fdopen(fd, "w") as f:
            f.write(cache.serialize())

    if "access_token" not in result:
        raise RuntimeError(
            result.get("error_description", "Authentication failed")
        )

    return result["access_token"]

if __name__ == "__main__":
    import sys
    get_token(interactive="--login" in sys.argv)
    print("Authentication successful.")
