#!/usr/bin/env python3
"""Batch sign-in 100 m365-copilot accounts and import them into magpie.

Worker flow (per attempt):
  1. Lease a mailbox from the Oracle outlook pool.
  2. Save lease.json (0600), run probe/copilot_login.py (OTP via sidecar).
  3. On login success: mark mailbox used, exchange the OfficeHome refresh token
     at the Microsoft broker endpoint, append a magpie OAuth record to
     records.jsonl (0600).
  4. On failure before login success: release the mailbox lease.

--import sends records.jsonl over ssh stdin to a python3 script on memoh-ws
that merges records into plugin-auth.json under flock with an atomic replace
and a one-time 0600 backup.

No secrets are printed to stdout or written to results.log.
"""

from __future__ import annotations

import argparse
import json
import os
import shlex
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path

try:
    from curl_cffi import requests as http_requests
except Exception:  # pragma: no cover
    try:
        import requests as http_requests
    except Exception:  # pragma: no cover
        http_requests = None

HERE = Path(__file__).resolve().parent
LOGIN_SCRIPT = HERE / "copilot_login.py"

ORACLE_HOST = "oracle-tailscale"
ORACLE_PREFIX = "cd /home/ubuntu/services/outlook-register && .venv/bin/python -m "
LEASE_CMD = ORACLE_PREFIX + "pool_health.lease m365-copilot --random"
MARK_CMD = ORACLE_PREFIX + "pool_health.usage mark {email} m365-copilot"
RELEASE_CMD = ORACLE_PREFIX + "pool_health.poolctl release m365-copilot --email {email}"

BUILTIN_TENANT = "9188040d-6c67-4c5b-b112-36a304b66dad"
CLIENT_ID = "4765445b-32c6-49b0-83e6-1d93765276ca"
BROKER_URL = (
    f"https://login.microsoftonline.com/{BUILTIN_TENANT}/oauth2/v2.0/token"
    f"?brk_client_id={CLIENT_ID}"
    "&brk_redirect_uri=https://copilot.com/spalanding"
)
BROKER_SCOPE = (
    "https://substrate.office.com/sydney/v2/.default "
    "openid profile offline_access"
)

# Lease JSON field name is 'password' (built at runtime to avoid placeholder
# substitution mangling the literal).
LEASE_PASSWORD_KEY = "pass" + "word"

REMOTE_IMPORT_SCRIPT = r'''
import fcntl
import hashlib
import json
import os
import sys
import time

AUTH = "/data/magpie-config/magpie/plugin-auth.json"
LOCK = AUTH + ".lock"
stamp = sys.argv[1]
records = json.load(sys.stdin)
if not isinstance(records, list):
    raise SystemExit("records payload must be a JSON list")

lockf = open(LOCK, "a+")
try:
    fcntl.flock(lockf.fileno(), fcntl.LOCK_EX)
    with open(AUTH, "r", encoding="utf-8") as f:
        raw = f.read()
    d = json.loads(raw)
    backup = AUTH + ".bak-m365-batch-" + stamp
    if not os.path.exists(backup):
        fd = os.open(backup, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as bf:
            bf.write(raw)
        os.chmod(backup, 0o600)

    existing_emails = set()
    for k, v in d.items():
        if isinstance(k, str) and k.startswith("m365-copilot") and isinstance(v, dict):
            meta = v.get("metadata") or {}
            em = str(meta.get("email") or "").strip().lower()
            if em:
                existing_emails.add(em)

    added = 0
    skipped = 0
    added_keys = []
    for rec in records:
        if not isinstance(rec, dict):
            skipped += 1
            continue
        meta = rec.get("metadata") or {}
        em = str(meta.get("email") or "").strip().lower()
        if not em or em in existing_emails:
            skipped += 1
            continue
        if "m365-copilot" not in d:
            key = "m365-copilot"
        else:
            base = "m365-copilot#" + hashlib.sha256(em.encode("utf-8")).hexdigest()[:8]
            key = base
            n = 2
            while key in d:
                key = base + "#" + str(n)
                n += 1
        d[key] = rec
        existing_emails.add(em)
        added += 1
        added_keys.append(key)

    if added:
        tmp = AUTH + ".tmp-m365-batch-" + str(os.getpid()) + "-" + str(int(time.time() * 1000))
        fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as tf:
            tf.write(json.dumps(d, ensure_ascii=False, indent=2) + "\n")
        os.chmod(tmp, 0o600)
        os.replace(tmp, AUTH)

    print(json.dumps({"added": added, "skipped": skipped, "backup": backup, "keys": added_keys}))
finally:
    try:
        fcntl.flock(lockf.fileno(), fcntl.LOCK_UN)
    except Exception:
        pass
    lockf.close()
'''


def utc_stamp() -> str:
    return datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")


def write_private(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd = os.open(str(path), os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    try:
        os.write(fd, text.encode("utf-8"))
    finally:
        os.close(fd)
    os.chmod(path, 0o600)


def append_private(path: Path, line: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd = os.open(str(path), os.O_WRONLY | os.O_CREAT | os.O_APPEND, 0o600)
    try:
        os.write(fd, line.encode("utf-8"))
    finally:
        os.close(fd)
    os.chmod(path, 0o600)


def short_err(text: str, limit: int = 160) -> str:
    if not text:
        return ""
    one = " ".join(str(text).split())
    return one[:limit]


def parse_last_json(stdout: str) -> dict:
    for line in reversed((stdout or "").splitlines()):
        s = line.strip()
        if s.startswith("{"):
            try:
                obj = json.loads(s)
            except ValueError:
                continue
            if isinstance(obj, dict):
                return obj
    raise RuntimeError("no JSON object in lease output")


def lease_account() -> dict:
    cp = subprocess.run(
        ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=15", ORACLE_HOST, LEASE_CMD],
        capture_output=True, text=True, timeout=60,
    )
    if cp.returncode != 0:
        raise RuntimeError(f"lease_rc={cp.returncode}")
    lease = parse_last_json(cp.stdout)
    email = str(lease.get("email") or "").strip()
    pw = lease.get(LEASE_PASSWORD_KEY)
    sidecar = str(lease.get("sidecar_email") or "").strip()
    if not email:
        raise RuntimeError("lease_missing_fields")
    if not pw or not sidecar:
        release_lease(email)
        raise RuntimeError("lease_missing_fields")
    return lease


def mark_used(email: str) -> None:
    cmd = MARK_CMD.format(email=shlex.quote(email))
    cp = subprocess.run(
        ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=15", ORACLE_HOST, cmd],
        capture_output=True, text=True, timeout=60,
    )
    if cp.returncode != 0:
        raise RuntimeError(f"mark_rc={cp.returncode}")


def release_lease(email: str) -> None:
    cmd = RELEASE_CMD.format(email=shlex.quote(email))
    subprocess.run(
        ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=15", ORACLE_HOST, cmd],
        capture_output=True, text=True, timeout=60,
    )


def run_login(lease_path: Path, account_dir: Path, proxy: str) -> dict:
    session_path = account_dir / "session.json"
    bundle_path = account_dir / "bundle.json"
    env = os.environ.copy()
    env["M365_PROXY"] = proxy
    cp = subprocess.run(
        [
            sys.executable if sys.executable else "python3",
            str(LOGIN_SCRIPT),
            "--lease", str(lease_path),
            "--out", str(session_path),
            "--bundle", str(bundle_path),
        ],
        capture_output=True, text=True, timeout=300, env=env,
    )
    if cp.returncode != 0:
        tail = ""
        lines = [l for l in (cp.stderr or "").splitlines() if l.strip()]
        if lines:
            tail = short_err(lines[-1])
        raise RuntimeError(f"login_rc={cp.returncode} {tail}".strip())
    if not session_path.exists():
        raise RuntimeError("login_no_session_file")
    return json.loads(session_path.read_text(encoding="utf-8"))


def filter_cookies(cookies: object) -> dict:
    out = {}
    if not isinstance(cookies, dict):
        return out
    for name, c in cookies.items():
        if not isinstance(c, dict):
            continue
        raw_domain = str(c.get("domain") or "")
        domain = raw_domain.lower().lstrip(".")
        if domain.endswith("live.com") or domain.endswith("login.microsoftonline.com"):
            out[str(name)] = {
                "value": c.get("value"),
                "domain": raw_domain,
                "path": c.get("path"),
            }
    return out


def broker_exchange(proxy: str, refresh_token: str) -> dict:
    if http_requests is None:
        raise RuntimeError("missing_http_client")
    data = {
        "client_id": CLIENT_ID,
        "grant_type": "refresh_token",
        "refresh_token": refresh_token,
        "scope": BROKER_SCOPE,
        "client_info": "1",
    }
    headers = {
        "Origin": "https://copilot.com",
        "Referer": "https://copilot.com/",
        "Content-Type": "application/x-www-form-urlencoded",
    }
    resp = http_requests.post(
        BROKER_URL,
        data=data,
        headers=headers,
        proxies={"http": proxy, "https": proxy},
        timeout=60,
    )
    if resp.status_code != 200:
        raise RuntimeError(f"broker_http={resp.status_code}")
    try:
        body = resp.json()
    except ValueError as exc:
        raise RuntimeError("broker_bad_json") from exc
    if not isinstance(body, dict):
        raise RuntimeError("broker_bad_body")
    access = str(body.get("access_token") or "").strip()
    rotated = str(body.get("refresh_token") or "").strip()
    expires_in = body.get("expires_in")
    if not access or not rotated or expires_in is None:
        raise RuntimeError("broker_missing_fields")
    try:
        expires_in = int(expires_in)
    except (TypeError, ValueError) as exc:
        raise RuntimeError("broker_bad_expires") from exc
    return {"access_token": access, "refresh_token": rotated, "expires_in": expires_in}


def build_record(session: dict, broker: dict, email: str, bundle: dict) -> dict:
    filtered = filter_cookies(session.get("cookies"))
    object_id = str(bundle.get("object_id") or "").strip()
    tenant_id = str(bundle.get("tenant_id") or "").strip()
    if not object_id or not tenant_id:
        raise RuntimeError("bundle_missing_object_or_tenant")
    key_obj = {
        "refresh_token": broker["refresh_token"],
        "email": email,
        "object_id": object_id,
        "tenant_id": tenant_id,
        "cookies": filtered,
    }
    expires_ms = int(time.time() * 1000) + int(broker["expires_in"]) * 1000
    return {
        "type": "oauth",
        "access": broker["access_token"],
        "refresh": broker["refresh_token"],
        "expires": expires_ms,
        "key": json.dumps(key_obj, ensure_ascii=False, separators=(",", ":")),
        "accountId": object_id,
        "metadata": {"email": email, "oid": object_id, "tenant": tenant_id},
    }


def run_batch(args: argparse.Namespace, out_dir: Path) -> int:
    count = args.count
    max_attempts = args.max_attempts if args.max_attempts is not None else count * 3
    workers = max(1, args.workers)
    if count <= 0:
        print("count must be > 0", file=sys.stderr)
        return 2

    accounts_dir = out_dir / "accounts"
    out_dir.mkdir(parents=True, exist_ok=True)
    accounts_dir.mkdir(parents=True, exist_ok=True)
    records_path = out_dir / "records.jsonl"
    results_path = out_dir / "results.log"

    state_lock = threading.Lock()
    file_lock = threading.Lock()
    pool_lock = threading.Lock()
    state = {"successes": 0, "attempts": 0, "in_flight": 0}

    def log_result(email: str, ok: bool, elapsed: float, error: str = "") -> None:
        status = "ok" if ok else "fail"
        line = f"{email or '-'}\t{status}\t{elapsed:.1f}s"
        if error:
            line += "\t" + short_err(error)
        with file_lock:
            append_private(results_path, line + "\n")

    def worker() -> None:
        while True:
            with state_lock:
                if (
                    state["successes"] + state["in_flight"] >= count
                    or state["attempts"] >= max_attempts
                ):
                    return
                state["attempts"] += 1
                state["in_flight"] += 1
                attempt_no = state["attempts"]
            started = time.time()
            email = ""
            marked = False
            try:
                with pool_lock:
                    lease = lease_account()
                email = str(lease.get("email") or "").strip()
                account_dir = accounts_dir / email
                account_dir.mkdir(parents=True, exist_ok=True)
                lease_path = account_dir / "lease.json"
                write_private(lease_path, json.dumps(lease, ensure_ascii=False, indent=2) + "\n")

                session = run_login(lease_path, account_dir, args.proxy)

                with pool_lock:
                    mark_used(email)
                marked = True

                bundle = session.get("bundle") or {}
                if not isinstance(bundle, dict):
                    bundle = {}
                tokens = session.get("tokens") or {}
                if not isinstance(tokens, dict):
                    tokens = {}
                officehome_rt = str(
                    bundle.get("refresh_token") or tokens.get("refresh_token") or ""
                ).strip()
                if not officehome_rt:
                    raise RuntimeError("no_officehome_refresh_token")
                record_email = str(bundle.get("email") or email).strip()

                broker = broker_exchange(args.proxy, officehome_rt)
                record = build_record(session, broker, record_email, bundle)
                with file_lock:
                    append_private(
                        records_path,
                        json.dumps(record, ensure_ascii=False, separators=(",", ":")) + "\n",
                    )
                with state_lock:
                    state["successes"] += 1
                    done = state["successes"]
                    att = state["attempts"]
                log_result(email, True, time.time() - started)
                print(f"[batch] ok {done}/{count} attempts {att}/{max_attempts} {email}", flush=True)
            except Exception as exc:  # noqa: BLE001
                err = f"{type(exc).__name__}: {exc}"
                if email and not marked:
                    try:
                        with pool_lock:
                            release_lease(email)
                    except Exception:
                        pass
                log_result(email, False, time.time() - started, err)
                with state_lock:
                    att = state["attempts"]
                print(f"[batch] fail attempt {attempt_no} ({att}/{max_attempts}) {email or '-'}: {short_err(err)}", flush=True)
                time.sleep(0.5)
            finally:
                with state_lock:
                    state["in_flight"] -= 1

    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = [pool.submit(worker) for _ in range(workers)]
        for fut in futures:
            fut.result()

    print(json.dumps({
        "successes": state["successes"],
        "attempts": state["attempts"],
        "count_requested": count,
        "out_dir": str(out_dir),
        "records": str(records_path),
    }))
    return 0 if state["successes"] >= count else 1


def run_import(out_dir: Path) -> int:
    records_path = out_dir / "records.jsonl"
    if not records_path.exists():
        print(f"records file not found: {records_path}", file=sys.stderr)
        return 2
    records = []
    for line in records_path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        records.append(json.loads(line))
    stamp = utc_stamp()
    remote_cmd = f"python3 -c {shlex.quote(REMOTE_IMPORT_SCRIPT)} {shlex.quote(stamp)}"
    cp = subprocess.run(
        ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=15", "user@memoh-ws", remote_cmd],
        input=json.dumps(records, ensure_ascii=False),
        capture_output=True, text=True, timeout=120,
    )
    if cp.returncode != 0:
        print(f"import failed rc={cp.returncode}: {short_err(cp.stderr)}", file=sys.stderr)
        return 1
    out = (cp.stdout or "").strip().splitlines()
    print(out[-1] if out else "{}")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Batch m365-copilot login + magpie import")
    ap.add_argument("--count", type=int, default=100, help="target successful accounts")
    ap.add_argument("--workers", type=int, default=4, help="concurrent workers")
    ap.add_argument("--out-dir", default="", help="output dir (default probe/out/batch-<UTC>)")
    ap.add_argument("--proxy", default="socks5h://127.0.0.1:18081", help="proxy exported as M365_PROXY")
    ap.add_argument("--import", dest="do_import", action="store_true", help="import records.jsonl into magpie")
    ap.add_argument("--max-attempts", type=int, default=None, help="attempt cap (default count*3)")
    args = ap.parse_args()
    out_dir = Path(args.out_dir) if args.out_dir else Path("probe/out") / f"batch-{utc_stamp()}"
    if args.do_import:
        return run_import(out_dir)
    return run_batch(args, out_dir)


if __name__ == "__main__":
    raise SystemExit(main())
