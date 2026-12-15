import type { FileItem } from "../internal/driver/base"

/** Only expose a native Office URL for an authorized /fs/get result. Never
 * create a sharing link or return Graph credentials or a download URL. */
export function getOfficeWebUrl(item: FileItem): string | undefined {
  if (item.is_dir || !/\.(xlsx?|xlsm|xlsb|docx?|docm|pptx?|pptm)$/i.test(item.name)) return
  if (!item.web_url) return
  try {
    const url = new URL(item.web_url)
    const host = url.hostname.toLowerCase()
    if (url.protocol !== "https:" || url.username || url.password || url.port) return
    if (host !== "onedrive.live.com" && !host.endsWith(".sharepoint.com")) return
    // Do not publish capability-bearing share links or credentials.
    for (const key of url.searchParams.keys()) {
      if (/^(authkey|access_token|token|tempauth|sig|sign|share|sharingtoken)$/i.test(key)) return
    }
    if (url.hash) return
    return url.href
  } catch {
    return
  }
}
