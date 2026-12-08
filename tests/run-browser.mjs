import { build } from 'esbuild';
import { mkdtempSync, writeFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { spawnSync } from 'node:child_process';
import { pathToFileURL } from 'node:url';

// A real browser supplies DOMParser, layout, and SVG without a DOM emulation dependency.
const folder = mkdtempSync(join(tmpdir(), 'xlsx-chart-tests-'));
try {
    const bundle = await build({ entryPoints: ['tests/charts.browser.ts'], bundle: true, write: false, format: 'iife' });
    const html = join(folder, 'tests.html');
    writeFileSync(html, `<html><body><script>${bundle.outputFiles[0].text.replace(/<\/script/gi, '<\\/script')}</script></body></html>`);
    const browser = process.env.BROWSER_EXE || 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
    const result = spawnSync(browser, ['--headless', '--disable-gpu', '--no-first-run', `--user-data-dir=${join(folder, 'profile')}`, '--virtual-time-budget=10000', '--dump-dom', ...(process.env.CHART_SCREENSHOT ? [`--screenshot=${resolve(process.env.CHART_SCREENSHOT)}`, '--window-size=1100,1000'] : []), pathToFileURL(html).href], { encoding: 'utf8', timeout: 45000 });
    const report = result.stdout?.match(/<pre id="result">([\s\S]*?)<\/pre>/)?.[1];
    console.log(report || result.error?.message || result.stderr);
    if (!report?.startsWith('PASS')) process.exitCode = 1;
} finally {
    rmSync(folder, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
}
