import app from "./index"
import { OpenListDB } from "./durable-objects/OpenListDB"

export { OpenListDB }

const reserved = new Set([
  "api", "assets", "static", "public",
  "logo", "guest", "onedrive",
  "admin", "login", "logout", "manage",
  "d", "p", "sd", "sad", "dav", "s3", "ae",
  "kv-list", "kv-get", "kv-put", "kv-delete"
])

function escapeHtml(value: string) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
}

export default {
  async fetch(...args: Parameters<typeof app.fetch>) {
    const request = args[0]
    const env = args[1] as any
    const url = new URL(request.url)

    if (request.method !== "GET") {
      return app.fetch(...args)
    }

    const destination =
      request.headers.get("Sec-Fetch-Dest")

    // Convert original share links to short links.
    const original = url.pathname.match(
      /^\/@s\/([a-zA-Z0-9_-]{1,64})(\/.*)?$/
    )

    // Identify short share links.
    const short = url.pathname.match(
      /^\/([a-zA-Z0-9_-]{1,64})(\/.*)?$/
    )

    const match = original || short

    if (
      !match ||
      reserved.has(match[1].toLowerCase()) ||
      (destination && destination !== "document")
    ) {
      return app.fetch(...args)
    }

    const id = match[1]

    try {
      const config = await env.KV?.get(
        "openlist_config", "json"
      )

      const exists =
        Array.isArray(config?.shares) &&
        config.shares.some(
          (share: any) => share.id === id
        )

      if (!exists) {
        return app.fetch(...args)
      }

      if (original) {
        if (destination !== "document") {
          return app.fetch(...args)
        }

        url.pathname =
          "/" + id + (match[2] || "")

        return new Response(null, {
          status: 302,
          headers: {
            "Location": url.toString(),
            "Cache-Control": "no-store"
          }
        })
      }

      const source = escapeHtml(
        "/@s" + url.pathname + url.search
      )

      const html = `<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<meta name="viewport"
content="width=device-width, initial-scale=1">
<title>GEOCONS Cloud</title>
<style>
html, body {
  margin: 0;
  padding: 0;
  width: 100%;
  height: 100%;
  overflow: hidden;
  background: #f5e6c4;
}
iframe {
  display: block;
  width: 100%;
  height: 100%;
  border: 0;
}
</style>
</head>
<body>
<iframe
  src="${source}"
  title="GEOCONS Cloud"
  allowfullscreen>
</iframe>
</body>
</html>`

      return new Response(html, {
        headers: {
          "Content-Type": "text/html; charset=utf-8",
          "Cache-Control": "no-store"
        }
      })

    } catch {
      return app.fetch(...args)
    }
  }
}
