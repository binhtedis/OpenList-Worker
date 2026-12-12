import app from "./index"
import { OpenListDB } from "./durable-objects/OpenListDB"

export { OpenListDB }

const reserved = new Set([
  "api", "assets", "static", "public",
  "logo", "guest", "onedrive",
  "admin", "login", "logout", "manage",
  "d", "p", "sd", "sad", "dav", "s3",
  "kv-list", "kv-get", "kv-put", "kv-delete"
])

export default {
  async fetch(...args: Parameters<typeof app.fetch>) {
    const request = args[0]
    const env = args[1] as any
    const url = new URL(request.url)

    const match = url.pathname.match(
      /^\/([a-zA-Z0-9_-]{1,64})\/?$/
    )

    if (
      match &&
      ["GET", "HEAD"].includes(request.method)
    ) {
      const id = match[1]

      if (!reserved.has(id.toLowerCase())) {
        try {
          const db = await env.KV?.get(
            "openlist_config", "json"
          )

          const exists =
            Array.isArray(db?.shares) &&
            db.shares.some(
              (share: any) => share.id === id
            )

          if (exists) {
            url.pathname = "/@s/" + id

            return new Response(null, {
              status: 302,
              headers: {
                "Location": url.toString(),
                "Cache-Control": "no-store"
              }
            })
          }
        } catch {
          // Keep normal OpenList routing
        }
      }
    }

    return app.fetch(...args)
  }
}
