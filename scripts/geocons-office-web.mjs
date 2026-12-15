import fs from 'node:fs'
import { fileURLToPath } from 'node:url'

const index = fileURLToPath(new URL('../dist/index.html', import.meta.url))
const script = fs.readFileSync(new URL('./geocons-office-web.js', import.meta.url), 'utf8')
const tag = '<script id="geocons-office-web">\n' + script.replace(/<\/script/gi, '<\\/script') + '\n</script>'
let html = fs.readFileSync(index, 'utf8')
// Replace an older injected version even when the frontend dist comes from cache.
html = html.replace(/<script\b[^>]*\bid=["']geocons-office-web["'][^>]*>[\s\S]*?<\/script\s*>/gi, '')
if (!/<head(?:\s[^>]*)?>/i.test(html)) throw new Error('GEOCONS: missing frontend head')
html = html.replace(/<head(?:\s[^>]*)?>/i, m => m + '\n' + tag)
fs.writeFileSync(index, html)
console.log('GEOCONS: Office Web V5 enabled')
