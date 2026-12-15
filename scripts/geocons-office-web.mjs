import fs from 'node:fs'
import { fileURLToPath } from 'node:url'

// Loaded before the SPA. The existing OpenList UI and download URLs remain intact.
const index = fileURLToPath(new URL('../dist/index.html', import.meta.url))
const script = fs.readFileSync(new URL('./geocons-office-web.js', import.meta.url), 'utf8')
const tag = '<script id="geocons-office-web">\n' + script.replace(/<\/script/gi, '<\\/script') + '\n</script>'
let html = fs.readFileSync(index, 'utf8')
if (!html.includes('id="geocons-office-web"')) {
  if (!/<head(?:\s[^>]*)?>/i.test(html)) throw new Error('GEOCONS: missing frontend head')
  html = html.replace(/<head(?:\s[^>]*)?>/i, m => m + '\n' + tag)
  fs.writeFileSync(index, html)
}
console.log('GEOCONS: native OneDrive Office navigation enabled')
