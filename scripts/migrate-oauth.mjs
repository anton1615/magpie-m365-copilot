// One-time migration of legacy m365-copilot api records to OAuth records.
//
// Run this on the magpie host AFTER the updated plugin is installed and
// reloaded (`magpie plugin add <plugin dir>`), so the old plugin code that
// exchanged tokens itself is no longer running. Each account's refresh token
// is single-use: this script exchanges one account and atomically writes that
// entry (tmp + rename, mode 0600) before touching the next, so an interrupted
// run never loses a token it already spent.
//
//   bun scripts/migrate-oauth.mjs /data/magpie-config/magpie/plugin-auth.json

import fs from "node:fs"
import path from "node:path"
import { exchangeRefreshToken } from "../src/api.mjs"

const authPath = process.argv[2]
if (!authPath) {
  console.error("usage: bun scripts/migrate-oauth.mjs <plugin-auth.json>")
  process.exit(2)
}

const backup = `${authPath}.bak-m365-oauth-${new Date().toISOString().replace(/[-:T.Z]/g, "").slice(0, 14)}`
fs.copyFileSync(authPath, backup)
fs.chmodSync(backup, 0o600)
console.log("backup", backup)

const all = JSON.parse(fs.readFileSync(authPath, "utf8"))
let changed = 0
let failed = 0

function writeAuth() {
  const tmp = path.join(path.dirname(authPath), `.plugin-auth.tmp-${process.pid}`)
  fs.writeFileSync(tmp, JSON.stringify(all, null, 2) + "\n", { mode: 0o600 })
  fs.renameSync(tmp, authPath)
}

for (const [key, entry] of Object.entries(all)) {
  if (!key.startsWith("m365-copilot")) continue
  if (entry.type === "oauth" && entry.access && entry.refresh && Number(entry.expires) > Date.now()) {
    console.log(key, "already oauth, expires in", Math.round((entry.expires - Date.now()) / 1000), "s")
    continue
  }
  let bundle = {}
  try {
    bundle = JSON.parse(entry.key)
  } catch {}
  const rt = entry.refresh || bundle.refresh_token
  if (!rt) {
    console.log(key, "SKIP: no refresh token")
    failed++
    continue
  }
  try {
    const fresh = await exchangeRefreshToken(rt)
    all[key] = {
      ...entry,
      type: "oauth",
      access: fresh.accessToken,
      refresh: fresh.refreshToken,
      expires: fresh.expiresAt,
      key: JSON.stringify({ ...bundle, refresh_token: fresh.refreshToken }),
    }
    writeAuth()
    changed++
    console.log(key, "migrated, expires in", Math.round((fresh.expiresAt - Date.now()) / 1000), "s")
  } catch (error) {
    failed++
    console.log(key, "FAILED", error.status, error.signIn || "", String(error.message).slice(0, 160))
  }
}

console.log("done:", changed, "migrated,", failed, "failed")
process.exit(failed ? 1 : 0)
