"""Container healthcheck for the running API.

The check treats the service as healthy only when the API is reachable, the
LibreOffice binary is available, and the temporary storage root is writable.
Only stdlib modules are used so the container does not need curl.
"""

from __future__ import annotations

import json
import sys
import urllib.request

HEALTH_URL = "http://127.0.0.1:8528/api/v1/health"


def main() -> int:
    try:
        with urllib.request.urlopen(HEALTH_URL, timeout=3) as response:
            payload = json.load(response)
    except Exception as exc:  # pragma: no cover - depends on process state
        print(f"healthcheck failed: {exc}", file=sys.stderr)
        return 1

    healthy = (
        payload.get("status") == "ok"
        and payload.get("libreoffice_available") is True
        and payload.get("temp_root_writable") is True
    )
    if not healthy:
        print(f"healthcheck unhealthy: {json.dumps(payload)}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
