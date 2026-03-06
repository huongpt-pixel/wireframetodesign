import puppeteer from 'puppeteer';
import fs from 'fs';
import path from 'path';

const url = process.argv[2] || 'http://localhost:3000';
const label = process.argv[3] || '';
const dir = path.join(decodeURIComponent(path.dirname(new URL(import.meta.url).pathname)).replace(/^\/([A-Z]:)/, '$1'), 'temporary screenshots');
if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });

const existing = fs.readdirSync(dir).filter(f => f.startsWith('screenshot-')).length;
const filename = label ? `screenshot-${existing + 1}-${label}.png` : `screenshot-${existing + 1}.png`;

const browser = await puppeteer.launch({ headless: true });
const page = await browser.newPage();
await page.setViewport({ width: 1400, height: 900 });
await page.goto(url, { waitUntil: 'networkidle2', timeout: 30000 });
await page.screenshot({ path: path.join(dir, filename), fullPage: true });
await browser.close();
console.log(`Saved: ${path.join(dir, filename)}`);
