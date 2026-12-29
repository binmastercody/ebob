/*
 * Checks how the slideshow feels, with real touch input on a phone-sized page:
 *   frames   nothing but the slide moves: the card and the practice screen never show a half-done step
 *   gestures letting go early, changing direction, five fast flicks (exactly five steps), tapping Next quickly
 *   speed    frame times, also with the CPU slowed 4x
 * Needs the local server (see check-slides.mjs).   node tools/check-swipe.mjs [--lesson=vessel-shape] [--slow=4]
 */
import path from 'path';
import { createRequire } from 'module';
import { fileURLToPath } from 'url';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const require = createRequire(import.meta.url);
let pw; for (const t of [path.join(ROOT, 'node_modules'), path.resolve(ROOT, '../BInCloud Emulator/Binventory2.0-Tutorial/node_modules')]) { try { pw = pw || require(require.resolve('playwright-core', { paths: [t] })); } catch (e) {} }
const arg = (k, d) => { const a = process.argv.find((x) => x.startsWith('--' + k + '=')); return a ? a.slice(k.length + 3) : d; };
const lesson = arg('lesson', 'vessel-shape'), slow = +arg('slow', '1'), base = arg('base', 'http://127.0.0.1:8766/');
const url = arg('url', 'emulator.html?tutorial=free-mode&lesson=' + lesson);
const b = await pw.chromium.launch({ channel: 'chrome', headless: true });
const ctx = await b.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
const p = await ctx.newPage(), cdp = await ctx.newCDPSession(p);
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
let bad = 0; const say = (ok, t) => { if (!ok) bad++; console.log((ok ? 'ok   ' : 'FAIL ') + t); };
p.on('pageerror', (e) => say(false, 'JS ' + e.message));
let t0 = Date.now();
await p.goto(base + url);
await p.waitForFunction(() => window.EbobSlides && EbobSlides.at() === 0, null, { timeout: 30000 });
console.log('first card after ' + (Date.now() - t0) + 'ms');
if (slow > 1) await cdp.send('Emulation.setCPUThrottlingRate', { rate: slow });
const T = (type, x, y = 720) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: x == null ? [] : [{ x, y }] });
const at = () => p.evaluate(() => EbobSlides.at());
const idle = () => p.waitForFunction(() => !EbobSlides.busy(), null, { timeout: 30000, polling: 30 });
async function drag(xs, pause = 12) { await T('touchStart', xs[0]); for (const x of xs.slice(1)) { await T('touchMove', x); await wait(pause); } await T('touchEnd'); }
const line = (a, c, n) => Array.from({ length: n + 1 }, (_, i) => a + (c - a) * i / n);
const engine = () => p.evaluate(() => { const n = window.__ebobNativeTutorial && __ebobNativeTutorial.state(); return n ? n.index : EbobGuide.state().idx; });

/* frames */
const watch = () => p.evaluate(() => {
  window.__f = []; window.__go = true; const R = EbobClock.real; let last = R.now();
  (function f() {
    const n = R.now(), sl = document.documentElement.classList.contains('sb-sliding'), pics = [...document.querySelectorAll('.sb-pic')];
    const cv = document.getElementById('sbCover'), cover = !!cv && !cv.hidden;
    __f.push({ dt: n - last, sl, card: document.getElementById('sbStepTitle').textContent, top: pics.length,
      live: [...document.querySelectorAll('.backdrop.show, .menu-root.open, #mbLayer > *')].filter((e) => !e.closest('.sb-pic')).length + '/' + EbobSlides.at(), covered: cover || pics.some((x) => !sl && x.style.opacity !== '0') });
    last = n; if (window.__go) R.frame(f);
  })();
});
const frames = () => p.evaluate(() => { window.__go = false; return window.__f; });
const steps = Math.min(slow > 1 ? 4 : 8, await p.evaluate(() => +(document.querySelector('#sbDots').textContent.match(/of (\d+)/) || [0, 99])[1]) - 1);
let all = [], prep = [], half = [];
for (const d of [...Array(steps).fill(-1), ...Array(steps).fill(1)]) {
  await idle(); await watch();
  const x = d < 0 ? 310 : 80, from = await at();
  await drag(line(x, x + d * 200, 16), 14); await wait(520); await idle();
  const f = await frames(), to = await at();
  if (to !== from - d) say(false, `swipe ${d < 0 ? 'on' : 'back'} from ${from} landed on ${to}`);
  /* uncovered frames outside the slide may only show the first or the last state */
  const open = f.filter((q) => !q.sl && !q.covered).map((q) => q.card + '|' + q.live), kinds = [...new Set(open)];
  if (kinds.length > 2) half.push(`${from}>${to}: ${kinds.join('  ->  ')}`);
  const k = f.findIndex((q) => q.sl);
  prep.push(Math.round(f[k].dt)); all.push(...f.slice(k + 2).filter((q) => q.sl).map((q) => q.dt));
}
say(!half.length, 'no half-done step shown' + (half.length ? ': ' + half.join(' ; ') : ''));
all.sort((x, y) => x - y);
console.log(`     getting the next card ready: median ${[...prep].sort((x, y) => x - y)[prep.length >> 1]}ms, worst ${Math.max(...prep)}ms`);
console.log(`     frames while sliding (${all.length}): median ${all[all.length >> 1].toFixed(1)}ms, 95% ${all[Math.floor(all.length * .95)].toFixed(1)}ms, worst ${all[all.length - 1].toFixed(1)}ms`);

/* gestures */
say(await at() === 0, 'back on the first card');
await drag(line(310, 285, 5), 40); await idle(); say(await at() === 0 && await engine() === 0, 'let go early: stays (card and screen)');
await drag([...line(310, 180, 8), ...line(180, 300, 8)]); await idle(); say(await at() === 0 && await engine() === 0, 'changed direction mid-swipe: stays');
for (let i = 0; i < 5; i++) await drag(line(310, 130, 4), 6);
await idle(); say(await at() === 5 && await engine() === 5, 'five fast flicks on: ' + await at());
for (let i = 0; i < 5; i++) await drag(line(80, 260, 4), 6);
say(await at() === 0, 'five fast flicks back: ' + await at()); await idle(); say(await engine() === 0, 'the practice screen caught up');
const n = await p.locator('#sbBtns [data-sb=next]').boundingBox();
for (let i = 0; i < 4; i++) { await p.touchscreen.tap(n.x + n.width / 2, n.y + n.height / 2); await wait(30); }
await idle(); say(await at() === 4 && await engine() === 4, 'four quick taps on Next: ' + await at());
await drag(line(80, 260, 4), 6); await drag(line(310, 130, 4), 6); await drag(line(310, 130, 4), 6);
await idle(); say(await at() === 5 && await engine() === 5, 'back, on, on without waiting: ' + await at());
if (slow > 1) await cdp.send('Emulation.setCPUThrottlingRate', { rate: 1 });
await b.close();
console.log(bad ? bad + ' problems' : 'all good');
process.exit(bad ? 1 : 0);
