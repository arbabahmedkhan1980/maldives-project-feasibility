import puppeteer from 'puppeteer';
import { mkdirSync } from 'fs';
import { join } from 'path';

const dir = './temporary screenshots';
mkdirSync(dir, { recursive: true });

const browser = await puppeteer.launch({ headless: true, args: ['--no-sandbox'] });
const page = await browser.newPage();
await page.setViewport({ width: 1440, height: 900 });
await page.goto('http://localhost:3000', { waitUntil: 'networkidle2', timeout: 30000 });
await new Promise(r => setTimeout(r, 5000));

const sections = [
  { name: 'metrics', scroll: 1000 },
  { name: 'summary', scroll: 2200 },
  { name: 'market', scroll: 3800 },
  { name: 'economics', scroll: 6500 },
  { name: 'feasibility', scroll: 8500 },
  { name: 'revenue', scroll: 10500 },
  { name: 'projection', scroll: 12000 },
  { name: 'watervilla', scroll: 14000 },
  { name: 'islands', scroll: 15500 },
  { name: 'cta', scroll: 20000 },
];

for (const s of sections) {
  await page.evaluate(y => window.scrollTo(0, y), s.scroll);
  await new Promise(r => setTimeout(r, 800));
  await page.screenshot({ path: join(dir, `section-${s.name}.png`) });
  console.log(`Captured: ${s.name}`);
}

await browser.close();
console.log('Done');
