import app from "./index"
import { OpenListDB } from "./durable-objects/OpenListDB"

export { OpenListDB }

const shortLinks = new Map([
  ["/Metro6", "/@s/Metro6"],
  ["/Metro4", "/@s/Metro4"],
  ["/Metro2", "/@s/Metro2"],
  ["/VanhDaiTanAn", "/@s/VanhDaiTanAn"],
])

export default {
  fetch(...args: Parameters<typeof app.fetch>) {
    const request = args[0]
    const url = new URL(request.url)
    const path = url.pathname.replace(/\/$/, "")
    const target = shortLinks.get(path)

    if (
      target &&
      ["GET", "HEAD"].includes(request.method)
    ) {
      url.pathname = target
      return Response.redirect(url.toString(), 302)
    }

    return app.fetch(...args)
  },
}
