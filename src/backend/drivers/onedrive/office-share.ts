/** Read-only lookup: no createLink, no permissions changes. */
export function existingAnonymousViewLink(permissions: unknown, now = Date.now()): string | undefined {
  if (!Array.isArray(permissions)) return
  for (const p of permissions) {
    if (!p || p.inheritedFrom || p.hasPassword === true || p.link?.scope !== "anonymous" || p.link?.type !== "view") continue
    if (!Array.isArray(p.roles) || p.roles.length !== 1 || p.roles[0] !== "read") continue
    if (p.expirationDateTime) {
      const exp = Date.parse(p.expirationDateTime)
      if (!Number.isFinite(exp) || exp <= now) continue
    }
    try {
      const u = new URL(p.link.webUrl)
      if (u.protocol !== "https:" || u.username || u.password || u.port) continue
      if (u.hostname !== "onedrive.live.com" && u.hostname !== "1drv.ms" && !u.hostname.endsWith(".sharepoint.com")) continue
      if ([...u.searchParams.keys()].some(k => /^(access_token|refresh_token|id_token|client_secret|tempauth)$/i.test(k))) continue
      return u.href
    } catch {}
  }
}
