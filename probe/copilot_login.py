"""Pure-protocol sign-in to copilot.com (Microsoft consumer Copilot).

Flow (all HTTP, no browser):
  1. GET https://copilot.com/login -> 302 login.microsoftonline.com/oauth2/v2.0/authorize
     (client_id 4765445b-32c6-49b0-83e6-1d93765276ca, redirect copilot.com/landingv2,
     scope openid profile offline_access https://www.office.com/v2/OfficeHome.All)
  2. append username + login_hint, follow redirects -> login.live.com MSA page
     (ServerData holds PPFT, urlPost, email proof)
  3. POST GetOneTimeCode.srf (purpose eOTT_OtcLogin) -> code mailed to the
     account's sidecar_email (another pool account, read via Graph on Oracle)
  4. POST urlPost type=27 with the code -> Stay signed in -> consent -> callback
  5. auto-submit the form_post to https://copilot.com/landingv2 (code + id_token)
     -> copilot.com session cookies

Every HTTP request goes out through M365_PROXY (default a SOCKS tunnel to
memoh-ws: socks5h://127.0.0.1:18081) so egress is memoh-ws, not this host.
Output: JSON with cookies + tokens, chmod 0600, plus a magpie plugin
bundle (``m365-bundle.json`` next to the session output, or ``--bundle``).
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path

from curl_cffi import requests

SD_RE = re.compile(r"var ServerData\s*=\s*")
FT_VALUE_RE = re.compile(r'value="([^"]*)"', re.I)
HFORM_RE = re.compile(r'(<form[^>]*name="fmHF"[^>]*>)(.*?)</form>', re.S | re.I)
ACTION_RE = re.compile(r'action="([^"]*)"', re.I)
NAME_RE = re.compile(r'name="([^"]*)"', re.I)
ATTR_NAME_RE = re.compile(r"""\bname=["']([^"']*)["']""", re.I)
ATTR_VALUE_RE = re.compile(r"""\bvalue=["']([^"']*)["']""", re.I)

UA_LINUX = ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/150.0.0.0 Safari/537.36")

PASSKEY_CANCEL = {
    "authenticator": "", "transports": "", "aaguid": "", "credentialDeviceType": "",
    "credentialBackedUp": "", "attestationParseError": "", "error_code": "NotAllowedError",
    "suberror_code": "", "error_message": "The operation either timed out or was not allowed.",
    "mediation": "", "clientDataJson": "", "attestationObject": "", "credentialId": "",
    "clientExtensionResults": "", "i19": "",
}

COOKIE_ACTION = "https://copilot.com/landingv2"
CLIENT_ID = "4765445b-32c6-49b0-83e6-1d93765276ca"
TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
LOGIN_SCOPE = "openid profile offline_access https://www.office.com/v2/OfficeHome.All"


class LoginError(RuntimeError):
    pass


def server_data(markup: str) -> dict:
    m = SD_RE.search(markup or "")
    if not m:
        return {}
    try:
        data, _ = json.JSONDecoder().raw_decode(markup[m.end():])
        return data if isinstance(data, dict) else {}
    except ValueError:
        return {}


def field_token(data: dict) -> str:
    source = str(data.get("sFTTag") or "")
    if source:
        hit = FT_VALUE_RE.search(source)
        if hit:
            return html.unescape(hit.group(1))
    return str(data.get("sFT") or "")


def email_proof(data: dict) -> str:
    creds = ((data.get("oGetCredTypeResult") or {}).get("Credentials") or {})
    for proof in creds.get("OtcLoginEligibleProofs") or []:
        if int(proof.get("type") or 0) == 1 and proof.get("otcEnabled", True):
            return str(proof.get("data") or "")
    return ""


def utc_now_minus(seconds: int = 90) -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(time.time() - seconds))


def auto_form(markup: str) -> "tuple[str, dict]":
    m = HFORM_RE.search(markup or "")
    if not m:
        return "", {}
    action = ACTION_RE.search(m.group(1))
    fields = {}
    for tag in re.findall(r'<input[^>]*type="hidden"[^>]*>', m.group(2), re.I):
        name = NAME_RE.search(tag)
        value = FT_VALUE_RE.search(tag)
        if name:
            fields[name.group(1)] = html.unescape(value.group(1) if value else "")
    return (html.unescape(action.group(1)) if action else ""), fields


def hidden_fields(markup: str) -> dict:
    fields = {}
    for tag in re.findall(r"<input\b[^>]*>", markup or "", re.I):
        name = ATTR_NAME_RE.search(tag)
        if not name or name.group(1) in fields:
            continue
        value = ATTR_VALUE_RE.search(tag)
        fields[name.group(1)] = html.unescape(value.group(1)) if value else ""
    return fields


def is_passkey_interrupt(page) -> bool:
    url = str(getattr(page, "url", "") or "").lower()
    body = str(getattr(page, "text", "") or "").lower()
    return "interrupt/passkey" in url or "fido/create" in body or "passkey/enroll" in body


def skip_passkey(sess, page, timeout: int):
    fields = hidden_fields(page.text)
    post_back = fields.get("postBackUrl") or ""
    if not post_back or "passkey" not in post_back.lower():
        return None
    data = dict(PASSKEY_CANCEL)
    data["canary"] = fields.get("canary") or ""
    return sess.post(post_back, data=data, timeout=timeout, headers={
        "Content-Type": "application/x-www-form-urlencoded",
        "Origin": "https://account.live.com", "Referer": post_back.split("?")[0]})


def _post(sess, url: str, data: dict, referer: str, timeout: int):
    return sess.post(url, data=data, timeout=timeout, headers={
        "Referer": referer, "Origin": "https://" + url.split("/")[2],
        "Content-Type": "application/x-www-form-urlencoded"})


def parse_ucis(markup: str) -> dict:
    """Read the `ucis.X = '...'` assignments of the privacy-notice page."""
    out = {}
    for m in re.finditer(r"ucis\.([A-Za-z0-9_]+)\s*=\s*'([^']*)'", markup or ""):
        out[m.group(1)] = html.unescape(m.group(2).replace("\\u0026", "&"))
    for m in re.finditer(r"ucis\.([A-Za-z0-9_]+)\s*=\s*(\d+)\s*;", markup or ""):
        out[m.group(1)] = m.group(2)
    return out


def post_privacy_notice(sess, page, timeout: int):
    u = parse_ucis(page.text)
    keys = ["ClientId", "ConsentSurface", "ConsentType", "CorrelationId", "CountryRegion",
            "DeviceId", "SerializedEncryptionData", "FormFactor", "Market", "ModelType",
            "ModelVersion", "NoticeId", "Platform", "UserId", "UserVersion"]
    form = {}
    for k in keys:
        name = "correlation_id" if k == "CorrelationId" else k
        form[name] = str(u.get(k, ""))
    origin = page.url.split("/")[2]
    url = f"https://{origin}/recordnotice"
    from curl_cffi import CurlMime
    mp = CurlMime()
    for k, v in form.items():
        mp.addpart(name=k, data=str(v).encode("utf-8"))
    try:
        r = sess.post(url, multipart=mp, timeout=timeout,
                      headers={"Referer": page.url, "Origin": f"https://{origin}"})
        log_snippet = f"{r.status_code} len={len(r.text or '')}"
    finally:
        mp.close()
    print(f"[msa] recordnotice -> {log_snippet}")
    redirect = u.get("RedirectUrl") or page.url
    return sess.get(redirect, timeout=timeout, allow_redirects=True)


def read_sidecar_code(sidecar: str, since_iso: str, timeout_s: int = 150,
                      oracle_host: str = "oracle-tailscale",
                      pool_repo: str = "/home/ubuntu/services/outlook-register") -> str:
    """Poll the sidecar inbox on Oracle (Graph direct) for a Microsoft code."""
    script = Path(__file__).with_name("sidecar_code.py").read_text(encoding="utf-8")
    cmd = ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=10", oracle_host,
           f"cd {pool_repo} && .venv/bin/python - {pool_repo} {sidecar} {since_iso}"]
    deadline = time.time() + timeout_s
    last = ""
    while time.time() < deadline:
        proc = subprocess.run(cmd, input=script, capture_output=True, text=True, timeout=120)
        for line in (proc.stdout or "").splitlines():
            if line.startswith("CODEX"):
                return line[5:].strip()
        last = ((proc.stderr or proc.stdout or "").strip().splitlines() or [f"rc={proc.returncode}"])[-1]
        if proc.returncode in (4, 5):
            raise LoginError(f"sidecar {sidecar} unreadable: {last}")
        time.sleep(5)
    raise LoginError(f"no Microsoft code in sidecar {sidecar} within {timeout_s}s ({last})")


def sign_in(lease: dict, proxy: str, timeout: int = 45, log=print,
            read_code=None) -> dict:
    email = lease["email"]
    sidecar = lease.get("sidecar_email") or ""
    if not sidecar:
        raise LoginError("lease has no sidecar_email")

    sess = requests.Session(impersonate="chrome150", proxy=proxy)
    sess.headers.update({"Accept-Language": "en-US,en;q=0.9",
                         "User-Agent": UA_LINUX, "sec-ch-ua-platform": '"Linux"'})

    r0 = sess.get("https://copilot.com/login", timeout=timeout, allow_redirects=False)
    auth = r0.headers.get("location", "")
    if r0.status_code not in (301, 302, 303, 307, 308) or "login.microsoftonline.com" not in auth:
        raise LoginError(f"copilot.com/login unexpected: {r0.status_code} {auth[:100]}")
    from urllib.parse import urlparse, parse_qs, urlencode, urlunparse
    u = urlparse(auth)
    q = parse_qs(u.query, keep_blank_values=True)
    q["username"] = [email]
    q["login_hint"] = [email]
    auth2 = urlunparse(u._replace(query=urlencode(q, doseq=True)))
    page = sess.get(auth2, timeout=timeout, allow_redirects=True)
    log(f"[msa] login page: {page.url[:80]} len={len(page.text)}")
    data = server_data(page.text)
    alt = email_proof(data)
    if not alt:
        raise LoginError("Microsoft did not offer the email-code sign-in (password variant)")
    site = str(data.get("sSiteId") or "")
    client = str(data.get("sClientId") or "")
    uaid = str(data.get("sUnauthSessionID") or "")
    since = utc_now_minus(15)
    token0 = field_token(data)
    log(f"[msa] site={site} client={client} proof len={len(alt)}")
    sent = _post(sess, f"https://login.live.com/GetOneTimeCode.srf?id={site}&client_id={client}", {
        "login": email, "flowtoken": token0, "purpose": "eOTT_OtcLogin",
        "channel": "Email", "ChallengeViewSupported": "1", "uaid": uaid,
        "AltEmailE": alt, "lcid": "1033", "ProofConfirmation": sidecar},
        page.url, timeout)
    try:
        flow = sent.json()
    except ValueError:
        flow = {}
    if sent.status_code != 200 or not (flow or {}).get("FlowToken"):
        state = (flow or {}).get("State")
        extra = {k: v for k, v in (flow or {}).items()
                 if k not in ("FlowToken", "Canary") and isinstance(v, (int, str, bool)) and len(str(v)) < 80}
        raise LoginError(f"GetOneTimeCode {sent.status_code} state={state} extra={extra}")
    log(f"[msa] code requested (State={flow.get('State')}); reading sidecar inbox")
    code = (read_code or (lambda s: read_sidecar_code(sidecar, s)))(since)
    log(f"[msa] code received len={len(code)}")
    form = {
        "SentProofIDE": alt, "ProofConfirmation": sidecar, "ProofType": "1", "otc": code,
        "ps": "3", "psRNGCDefaultType": "", "psRNGCEntropy": "", "psRNGCSLK": "", "canary": "",
        "ctx": "", "hpgrequestid": "", "PPFT": flow["FlowToken"],
        "PPSX": str(data.get("sRandomBlob") or "Passport"), "NewUser": "1", "FoundMSAs": "",
        "fspost": "0", "i21": "0", "CookieDisclosure": "0", "IsFidoSupported": "1",
        "isSignupPost": "0", "isRecoveryAttemptPost": "0", "i13": "0", "login": email,
        "loginfmt": email, "type": "27", "LoginOptions": "3", "lrt": "", "lrtPartition": "",
        "hisRegion": "", "hisScaleUnit": "", "cpr": "0"}
    page = _post(sess, str(data["urlPost"]), form, page.url, timeout)
    log(f"[msa] code posted -> {page.url[:100]} len={len(page.text)}")
    tokens = {}
    for _ in range(8):
        url = page.url
        host = url.split("/")[2].split(":")[0].lower()
        if host.endswith("copilot.com") or host.endswith("copilot.cloud.microsoft"):
            log(f"[msa] reached {url[:100]}")
            break
        if host == "privacynotice.account.microsoft.com":
            log("[msa] privacy notice -> recordnotice")
            page = post_privacy_notice(sess, page, timeout)
            continue
        if is_passkey_interrupt(page):
            log("[msa] passkey: cancel enrollment")
            nxt = skip_passkey(sess, page, timeout)
            if nxt is not None:
                page = nxt
                continue
        action, fields = auto_form(page.text)
        if action:
            if "landingv2" in action:
                tokens = dict(fields)
            log(f"[msa] continue -> {action[:80]}")
            page = _post(sess, action, fields, url, timeout)
            continue
        d = server_data(page.text)
        if not d:
            dump = Path(__file__).with_name("out") / "last_page.html"
            dump.parent.mkdir(parents=True, exist_ok=True)
            dump.write_text(page.text or "", encoding="utf-8")
            dump.chmod(0o600)
            forms = re.findall(r"<form[^>]*>", page.text or "", re.I)
            inputs = re.findall(r'<input[^>]*name="([^"]+)"[^>]*>', page.text or "", re.I)
            raise LoginError(
                f"unrecognized Microsoft page: {url[:120]} len={len(page.text or '')} "
                f"forms={forms[:3]} inputs={inputs[:15]}")
        err = str(d.get("sErrTxt") or "")
        if err:
            raise LoginError(f"microsoft: {err[:160]}")
        if d.get("sCanary"):
            log("[msa] consent")
            page = _post(sess, url, {
                "ucaction": "Yes", "client_id": str(d.get("sClientId") or ""),
                "scope": str(d.get("sRawInputScopes") or ""), "cscope": "",
                "canary": str(d["sCanary"])}, url, timeout)
        elif d.get("urlPost"):
            log("[msa] stay signed in")
            page = _post(sess, str(d["urlPost"]), {
                "PPFT": field_token(d), "canary": "", "LoginOptions": "1", "type": "28",
                "hpgrequestid": "", "ctx": ""}, url, timeout)
        else:
            raise LoginError(f"Microsoft page without a next step: {url[:120]}")
    else:
        raise LoginError("Microsoft sign-in did not converge")

    # The authenticated app page carries a hybrid-SPA auth code the browser's
    # MSAL redeems (without redirect_uri) for tokens. Redeem it right away.
    spa_tokens = {}
    try:
        if os.environ.get("M365_SKIP_SPA") == "1":
            raise RuntimeError("spa redemption skipped by M365_SKIP_SPA")
        chat_page = sess.get("https://copilot.com/chat", timeout=timeout)
        log(f"[msa] authenticated /chat: {chat_page.status_code} len={len(chat_page.text)} title={(re.search(r'<title>(.*?)</title>', chat_page.text or '', re.S | re.I) or [None, ''])[1].strip()!r}")
        if os.environ.get("M365_SKIP_SPA") != "1":
            hm = None
        hm = re.search(r'window\.__staticRouterHydrationData = JSON\.parse\("(.*?)"\);</script>', chat_page.text or "", re.S)
        if hm and os.environ.get("M365_SKIP_SPA") != "1":
            hyd = json.loads(json.loads('"' + hm.group(1) + '"'))
            st = hyd.get("loaderData", {}).get("root", {}).get("store", {})
            auth = st.get("authOptions") or {}
            spa = auth.get("spaAuthCode") or ""
            ident = st.get("identity") or {}
            acct = st.get("accountInfo") or {}
            tokens["identity"] = {k: ident.get(k) for k in ("objectId", "puid", "tenantId", "userPrincipalName", "isMsa", "cosmicRing") if k in ident}
            if acct.get("objectId"):
                tokens["identity"].setdefault("objectId", acct.get("objectId"))
            if acct.get("substrateTenantId"):
                tokens["identity"]["substrateTenantId"] = acct.get("substrateTenantId")
            if acct.get("aadTenantId"):
                tokens["identity"]["aadTenantId"] = acct.get("aadTenantId")
            log(f"[msa] spaAuthCode len={len(spa)} identity keys={sorted(tokens['identity'])}")
            if spa:
                tr = sess.post(TOKEN_URL, data={
                    "grant_type": "authorization_code",
                    "client_id": CLIENT_ID,
                    "code": spa,
                    "scope": LOGIN_SCOPE,
                }, timeout=timeout, headers={
                    "Content-Type": "application/x-www-form-urlencoded",
                    "Origin": "https://copilot.com", "Referer": "https://copilot.com/"})
                try:
                    tj = tr.json()
                except ValueError:
                    tj = {}
                if tj.get("access_token") or tj.get("refresh_token"):
                    spa_tokens = {
                        "access_token": tj.get("access_token", ""),
                        "refresh_token": tj.get("refresh_token", ""),
                        "token_type": tj.get("token_type", ""),
                        "expires_in": tj.get("expires_in", 0),
                        "scope": tj.get("scope", ""),
                        "id_token": tj.get("id_token", ""),
                    }
                    tokens.update(spa_tokens)
                    log(f"[msa] spaAuthCode redeemed: access={len(spa_tokens['access_token'])} refresh={len(spa_tokens['refresh_token'])} scope={spa_tokens['scope'][:80]}")
                else:
                    log(f"[msa] spaAuthCode redeem failed {tr.status_code}: {str(tj.get('error_description') or tj.get('error') or '')[:180]}")
    except Exception as exc:  # noqa: BLE001
        if "skipped by M365_SKIP_SPA" not in str(exc) and os.environ.get("M365_SKIP_SPA") != "1":
            log(f"[msa] spaAuthCode step failed: {type(exc).__name__}: {str(exc)[:120]}")

    cookies = {}
    for c in sess.cookies.jar:
        cookies[c.name] = {"value": c.value, "domain": c.domain, "path": c.path}
    ident = tokens.get("identity") or {}
    refresh = str(tokens.get("refresh_token") or "").strip()
    object_id = str(ident.get("objectId") or "").strip()
    tenant_id = str(ident.get("substrateTenantId") or "").strip()
    bundle = {}
    if refresh and object_id and tenant_id:
        bundle = {"refresh_token": refresh, "email": email, "object_id": object_id, "tenant_id": tenant_id}
    return {
        "final_url": page.url,
        "email": email,
        "cookies": cookies,
        "tokens": {k: v for k, v in tokens.items() if k != "code"},
        "bundle": bundle,
        "title": (re.search(r"<title>(.*?)</title>", page.text or "", re.S | re.I) or [None, ""])[1].strip(),
        "html_len": len(page.text or ""),
    }


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--lease", default="/tmp/m365_lease.json", help="lease JSON from pool_health.lease")
    ap.add_argument("--proxy", default=os.environ.get("M365_PROXY", "socks5h://127.0.0.1:18081"))
    ap.add_argument("--out", default="probe/out/session.json")
    ap.add_argument("--bundle", default="", help="magpie plugin bundle path (default: m365-bundle.json next to --out)")
    args = ap.parse_args()
    lease = json.loads(Path(args.lease).read_text(encoding="utf-8"))
    result = sign_in(lease, args.proxy)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    out.chmod(0o600)
    if result.get("bundle"):
        bundle_path = Path(args.bundle) if args.bundle else out.with_name("m365-bundle.json")
        bundle_path.parent.mkdir(parents=True, exist_ok=True)
        bundle_path.write_text(json.dumps(result["bundle"], ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        bundle_path.chmod(0o600)
        print(f"bundle: {bundle_path} ({len(result['bundle'])} fields)")
    print(json.dumps({"final_url": result["final_url"], "title": result["title"],
                      "cookies": len(result["cookies"]),
                      "token_keys": sorted(result["tokens"])}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except LoginError as exc:
        print(f"LOGIN_ERROR: {exc}", file=sys.stderr)
        raise SystemExit(2)
