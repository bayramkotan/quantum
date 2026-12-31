#!/usr/bin/env node
/**
 * Pictures for the README, taken from the built site (dist/) with Playwright.
 *   npm run build && node tools/screenshots.mjs [OUT_DIR]
 * The release workflow runs this and publishes the pictures with the site under
 * screens/, so the README always shows the current version.
 * CHROME_PATH=/usr/bin/google-chrome uses an installed Chrome instead of
 * Playwright's own Chromium.
 */
import { createServer } from 'node:http'
import { existsSync, mkdirSync, readFileSync, statSync } from 'node:fs'
import { extname, join, normalize } from 'node:path'
import { chromium } from 'playwright'
import { PRESETS } from '../src/presets.js'

const ROOT = new URL('..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const DIST = join(ROOT, 'dist')
const OUT = process.argv[2] || join(DIST, 'screens')
const BASE = '/quantum/'
const MIME = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml', '.png': 'image/png', '.woff2': 'font/woff2', '.woff': 'font/woff', '.webmanifest': 'application/manifest+json' }

if (!existsSync(join(DIST, 'index.html'))) {
  console.error('dist/ is missing: run npm run build first')
  process.exit(1)
}
mkdirSync(OUT, { recursive: true })

const server = createServer((req, res) => {
  let path = decodeURIComponent(new URL(req.url, 'http://x').pathname)
  if (!path.startsWith(BASE)) path = BASE
  path = path.slice(BASE.length) || 'index.html'
  const file = normalize(join(DIST, path))
  if (!file.startsWith(DIST) || !existsSync(file) || !statSync(file).isFile()) {
    res.writeHead(404)
    return res.end()
  }
  res.writeHead(200, { 'Content-Type': MIME[extname(file)] || 'application/octet-stream' })
  res.end(readFileSync(file))
})
await new Promise((r) => server.listen(0, '127.0.0.1', r))
const origin = `http://127.0.0.1:${server.address().port}${BASE}`

const hash = (cfg) => '#s=' + Buffer.from(JSON.stringify(cfg), 'utf8').toString('base64')
const preset = (name, extra = {}) => ({ ...PRESETS[name], ...extra })

const shots = [
  { file: 'screenshot-paper.png', theme: 'paper', lang: 'tr', cfg: PRESETS.default, size: [1440, 900], clip: 'main' },
  { file: 'screenshot-board.png', theme: 'board', lang: 'en', cfg: preset('harmonic', { showAll: true }), size: [1440, 900], clip: 'main' },
  { file: 'kronig-penney.png', theme: 'paper', lang: 'en', cfg: preset('kronig'), size: [1440, 900], clip: '.figure' },
  { file: 'wave-packet.png', theme: 'paper', lang: 'en', cfg: preset('barrier', { E: 2 }), size: [1440, 900], clip: '.figure', packet: { x0: 4, sigma: 1, k0: 1.8 } },
  { file: 'scattering.png', theme: 'paper', lang: 'en', cfg: preset('barrier'), size: [1440, 900], clip: '.scattering', scatter: true },
  { file: 'delta-ramp.png', theme: 'paper', lang: 'en', cfg: preset('ramp', { E: 0.9, deltas: [{ s: 0.6, x: 10 }] }), size: [1440, 900], clip: '.figure' },
]

const browser = await chromium.launch(process.env.CHROME_PATH ? { executablePath: process.env.CHROME_PATH } : {})
for (const s of shots) {
  const page = await browser.newPage({ viewport: { width: s.size[0], height: s.size[1] }, deviceScaleFactor: 1.5 })
  await page.addInitScript(
    ([theme, lang, scatter]) => {
      localStorage.setItem('quantum.theme', JSON.stringify(theme))
      localStorage.setItem('quantum.lang', JSON.stringify(lang))
      localStorage.setItem('quantum.scatter', JSON.stringify(scatter))
    },
    [s.theme, s.lang, !!s.scatter],
  )
  await page.goto(origin + hash(s.cfg))
  await page.waitForSelector('.ladder, .plot canvas')
  await page.evaluate(() => document.fonts.ready)
  await page.waitForTimeout(1200)
  if (s.packet) {
    for (const [id, v] of [['px0', s.packet.x0], ['psigma', s.packet.sigma], ['pk0', s.packet.k0]]) {
      await page.fill(`#${id}`, String(v))
      await page.press(`#${id}`, 'Enter')
    }
    await page.locator('.packet button').click()
    await page.waitForSelector('.evo-set:not(:has-text("…"))')
    await page.waitForTimeout(2600)
    await page.locator('.evo-controls .btn-primary').click()
    await page.waitForTimeout(300)
  }
  if (s.scatter) await page.waitForSelector('.sc-t[d^="M"]')
  if (s.clip === 'main') await page.screenshot({ path: join(OUT, s.file) })
  else await page.locator(s.clip).first().screenshot({ path: join(OUT, s.file) })
  console.log(`wrote ${join(OUT, s.file)}`)
  await page.close()
}
await browser.close()
server.close()
