// Credential shapes for the Microsoft consumer Copilot (copilot.com) sign-in.
//
// The web sign-in produces a refresh token plus three identity fields the
// ChatHub URL and UploadFile headers need: the account email, the substrate
// object id, and the substrate tenant id (84df9e7f-… for consumer accounts).
// The refresh token is rotated by every token exchange, so it is stored in the
// auth entry's `key` as one JSON bundle and rewritten on each rotation.
//
// A bundle may also carry the long-lived login cookie jar (`cookies`: name ->
// {value, domain, path}) captured from the browser sign-in. When Microsoft
// rejects the refresh token with an expired-grant error, the plugin falls back
// to a silent SSO authorize request using those cookies and mints a new token.

export const DEFAULT_SUBSTRATE_TENANT = "84df9e7f-e9f6-40af-b435-aaaaaaaaaaaa"

export class CopilotError extends Error {
  constructor(message, { status = 502, code, signIn } = {}) {
    super(message)
    this.name = "CopilotError"
    this.status = status
    this.code = code
    this.signIn = signIn
  }
}

export const clean = (v) => (typeof v === "string" ? v.trim() : "")

function cleanCookie(entry) {
  if (!entry || typeof entry !== "object") return null
  const value = clean(entry.value)
  const domain = clean(entry.domain)
  const path = clean(entry.path) || "/"
  if (!value || !domain) return null
  return { value, domain, path }
}

// normalizeCookies turns either an object keyed by cookie name or an array of
// {name, value, domain, path} into the stored object form. Empty input yields {}.
export function normalizeCookies(raw) {
  const out = {}
  if (!raw) return out
  if (Array.isArray(raw)) {
    for (const entry of raw) {
      if (!entry || typeof entry !== "object") continue
      const name = clean(entry.name ?? entry.key)
      const cookie = cleanCookie(entry)
      if (name && cookie) out[name] = cookie
    }
    return out
  }
  if (typeof raw !== "object") return out
  for (const [name, entry] of Object.entries(raw)) {
    const cookie = cleanCookie(entry)
    if (clean(name) && cookie) out[name] = cookie
  }
  return out
}

function hasCookies(cookies) {
  return Boolean(cookies && Object.keys(cookies).length)
}

// parseBundle accepts a JSON bundle string, an object, or a bare refresh
// token string. Fields that are missing stay empty so the caller can fall
// back to metadata.
export function parseBundle(input) {
  let obj = input
  if (typeof input === "string") {
    const s = input.trim()
    if (!s) return {}
    if (s.startsWith("{")) {
      try {
        obj = JSON.parse(s)
      } catch {
        return {}
      }
    } else {
      obj = { refresh_token: s }
    }
  }
  if (!obj || typeof obj !== "object") return {}
  const out = {
    refresh_token: clean(obj.refresh_token ?? obj.refreshToken ?? obj.refresh),
    email: clean(obj.email ?? obj.user ?? obj.account),
    object_id: clean(obj.object_id ?? obj.objectId ?? obj.oid),
    tenant_id: clean(obj.tenant_id ?? obj.tenantId ?? obj.substrate_tenant_id ?? obj.substrateTenantId ?? obj.tenant),
  }
  const cookies = normalizeCookies(obj.cookies ?? obj.cookieJar)
  if (hasCookies(cookies)) out.cookies = cookies
  return out
}

export function bundleOf(creds) {
  return {
    refresh_token: creds.refresh_token,
    email: creds.email,
    object_id: creds.oid,
    tenant_id: creds.tenant,
  }
}

export function bundleKey(creds) {
  const bundle = bundleOf(creds)
  const cookies = normalizeCookies(creds.cookies)
  if (hasCookies(cookies)) bundle.cookies = cookies
  return JSON.stringify(bundle)
}

// credsOf reads the stored magpie auth entry. The key may be a JSON bundle or
// a bare refresh token whose identity fields live in auth.metadata.
export function credsOf(auth) {
  if (!auth || typeof auth !== "object") return null
  const bundle = parseBundle(auth.key ?? auth.bundle ?? auth)
  const meta = auth.metadata && typeof auth.metadata === "object" ? auth.metadata : {}
  // An OAuth record's own refresh field is the one magpie renews and saves;
  // a legacy bundle left in key can hold an already-spent token.
  const refresh_token = clean(auth.refresh) || clean(bundle.refresh_token)
  const email = clean(bundle.email || meta.email || auth.email)
  const oid = clean(bundle.object_id || meta.oid || meta.objectId || auth.accountId)
  const tenant = clean(bundle.tenant_id || meta.tenant || meta.tenantId) || DEFAULT_SUBSTRATE_TENANT
  if (!refresh_token || !email || !oid) return null
  const out = { refresh_token, email, oid, tenant }
  const cookies = normalizeCookies(bundle.cookies ?? meta.cookies ?? auth.cookies)
  if (hasCookies(cookies)) out.cookies = cookies
  return out
}

export function bundleObject(creds) {
  const bundle = bundleOf(creds)
  const cookies = normalizeCookies(creds.cookies)
  if (hasCookies(cookies)) bundle.cookies = cookies
  return bundle
}
