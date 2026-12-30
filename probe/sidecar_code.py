"""Runs INSIDE the outlook-register venv on Oracle: print CODEX<code> for the
newest Microsoft security code that arrived in a sidecar mailbox after
<since_iso>.

    python - sidecar_code.py <pool_repo> <sidecar_email> <since_iso>
    python - sidecar_code.py <pool_repo> <sidecar_email> --check

Adapted from blaxel_register/sidecar_code.py. Token rotation goes through
pool_health.lease._refresh_and_probe so the rotated refresh token is written
back under the pool's account lock.
"""

from __future__ import annotations

import json
import re
import sys
import urllib.parse
import urllib.request

CODE_RE = re.compile(r"(?:code is|Security code):?\s*(\d{6})")
ANY6_RE = re.compile(r"\b(\d{6})\b")
DEAD_TAGS = ("needs_reauth", "banned", "account file missing")


def main() -> int:
    pool_repo, sidecar, since = sys.argv[1], sys.argv[2], sys.argv[3]
    sys.path.insert(0, pool_repo)
    from pool_health.lease import LeaseError, _refresh_and_probe  # noqa: PLC0415

    try:
        token = _refresh_and_probe(pool_repo + "/accounts", sidecar)[0]
    except LeaseError as exc:
        print(exc, file=sys.stderr)
        return 4 if any(tag in str(exc) for tag in DEAD_TAGS) else 5
    if since == "--check":
        return 0
    newest = ""
    code = ""
    for folder in ("inbox", "junkemail"):
        query = urllib.parse.urlencode({
            "$top": "6", "$orderby": "receivedDateTime desc",
            "$select": "subject,receivedDateTime,from,body"})
        url = "https://graph.microsoft.com/v1.0/me/mailFolders/%s/messages?%s" % (folder, query)
        req = urllib.request.Request(url, headers={"Authorization": "Bearer " + token})
        with urllib.request.urlopen(req, timeout=25) as resp:
            mails = json.load(resp).get("value", [])
        for mail in mails:
            stamp = mail.get("receivedDateTime", "")
            if stamp < since:
                continue
            subject = str(mail.get("subject") or "")
            sender = str(((mail.get("from") or {}).get("emailAddress") or {}).get("address") or "")
            low = (subject + " " + sender).lower()
            if "microsoft" not in low and "code" not in low and "account" not in low:
                continue
            body = re.sub(r"<[^>]+>", " ", str((mail.get("body") or {}).get("content") or ""))
            hit = CODE_RE.search(body) or ANY6_RE.search(body)
            if hit and stamp >= newest:
                newest = stamp
                code = hit.group(1)
    if newest:
        print("CODEX" + code)
        return 0
    return 3


if __name__ == "__main__":
    sys.exit(main())
