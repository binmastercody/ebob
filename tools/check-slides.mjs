/*
 * Checks the slideshow on every lesson with real touch input, at a phone (390x844), a short phone (375x667)
 * and a PC (1440x900, with a touch screen):
 *   1. swipe left on the card until the lesson says All done
 *   2. swipe right back to the first card; after each card the practice screen must match it and the
 *      circled item must be on screen (not under the card or the bar)
 *   3. go forward again by tapping the circled item (guided lessons) or Next (reading lessons, scenarios)
 * Needs a local server for the site, e.g.  python -m http.server 8766  in the project folder.
 *   node tools/check-slides.mjs [--only=id,id] [--size=390x844|375x667|desktop] [--base=http://127.0.0.1:8766/]
 * Results: tools/out/slides-check.json
 */
import fs from 'fs';
import path from 'path';
import { createRequire } from 'module';
import { fileURLToPath } from 'url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const require = createRequire(import.meta.url);
function loadPlaywright() {
  const tries = [path.join(ROOT, 'node_modules'), path.resolve(ROOT, '../BInCloud Emulator/Binventory2.0-Tutorial/node_modules')];
  for (const t of tries) { try { return require(require.resolve('playwright-core', { paths: [t] })); } catch (e) {} }
  throw new Error('playwright-core not found. Run: npm i -D playwright-core');
}
const { chromium } = loadPlaywright();
const arg = (k, d) => { const a = process.argv.find((x) => x.startsWith('--' + k + '=')); return a ? a.slice(k.length + 3) : d; };
const BASE = arg('base', 'http://127.0.0.1:8766/');
const ONLY = arg('only', '') ? arg('only', '').split(',') : null;
const SIZES = [
  { name: '390x844', width: 390, height: 844, isMobile: true },
  { name: '375x667', width: 375, height: 667, isMobile: true },
  { name: 'desktop', width: 1440, height: 900, isMobile: false }
].filter((s) => !arg('size', '') || s.name === arg('size', ''));
const WORKERS = +arg('workers', '3');
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const browser = await chromium.launch({ channel: 'chrome', headless: true });
const probe = await browser.newPage();
await probe.goto(BASE + 'doc.html?lesson=plan');
const LESSONS = (await probe.evaluate(() => EbobLessons.lessons.map((l) => ({
  id: l.id, kind: l.scenario ? 'scenario' : l.kind === 'doc' ? 'doc' : l.page === 'installer' ? 'installer' : 'guided',
  n: (l.steps || l.doc || []).length || l.stepCount,
  href: l.page === 'installer' ? 'installer.html?lesson=' + l.id : l.kind === 'doc' ? 'doc.html?lesson=' + l.id
    : l.scenario ? 'emulator.html?tutorial=' + l.scenario + '&fresh=1' : 'emulator.html?tutorial=free-mode&lesson=' + l.id
})))).filter((l) => !ONLY || ONLY.includes(l.id));
await probe.close();
/* the home page: five choices, each opens a list whose lessons are real links; PDF guides and free practice open */
const homeBad = [];
if (!arg('only', '')) for (const vp of [{ width: 1440, height: 900 }, { width: 390, height: 844 }]) {
  const h = await browser.newPage({ viewport: vp }); h.on('pageerror', (e) => homeBad.push('JS ' + e.message));
  for (const u of ['', 'emulator.html?menu=1', 'lessons.html']) {
    await h.goto(BASE + (u || 'index.html')); await h.waitForSelector('[data-sb-choice]', { timeout: 15000 }).catch(() => homeBad.push(vp.width + ' ' + (u || 'index') + ': no choices'));
  }
  const ids = await h.$$eval('[data-sb-choice]', (l) => l.map((e) => e.getAttribute('data-sb-choice')));
  if (ids.length !== 5) homeBad.push(vp.width + ': ' + ids.length + ' choices');
  for (const id of ids) {
    await h.click('[data-sb-choice="' + id + '"]');
    const n = await h.$$eval('#sbListBody a[href]', (l) => l.filter((e) => e.getClientRects().length).length);
    if (!n) homeBad.push(vp.width + ' ' + id + ': empty list'); else console.log('home ' + vp.width + ' ' + id + ': ' + n + ' links');
    await h.click('#sbList .sb-back');
  }
  await h.click('#sbLists [data-sharelist]'); await h.waitForSelector('.sg-dlg', { timeout: 5000 }).catch(() => homeBad.push(vp.width + ': PDF guides did not open'));
  await h.goto(BASE + 'emulator.html?tutorial=free-mode&free=1'); await h.waitForSelector('#vesselGrid .vessel', { timeout: 20000 }).catch(() => homeBad.push(vp.width + ': free practice did not open'));
  await h.close();
}
console.log(homeBad.length ? 'FAIL home\n       ' + homeBad.join('\n       ') : 'ok   home page');
if (process.argv.includes('--home')) { await browser.close(); process.exit(homeBad.length ? 1 : 0); }

async function run(lesson, size) {
  const ctx = await browser.newContext({ viewport: { width: size.width, height: size.height }, isMobile: size.isMobile, hasTouch: true, deviceScaleFactor: 1 });
  /* the short pace of the PDF builder: the tap pass does not sit through the reading pauses */
  await ctx.addInitScript(() => { try { localStorage.setItem('ebob-guide-display', JSON.stringify({ size: 1, pace: 'picture', contrast: false, motion: 'system' })); } catch (e) {} });
  const page = await ctx.newPage();
  const cdp = await ctx.newCDPSession(page);
  const errors = [], problems = [];
  page.on('pageerror', (e) => errors.push(String(e.message || e).slice(0, 200)));
  const t0 = Date.now();
  const ev = async (fn, a) => { let last; for (let i = 0; i < 50; i++) { try { return await page.evaluate(fn, a); } catch (e) { last = e; await sleep(100); } } throw new Error('page gone: ' + String(last && last.message).slice(0, 300).replace(/\s+/g, ' ')); };
  /* the card is drawn and nothing is in progress */
  async function settled(ms = 25000) {
    const end = Date.now() + ms;
    await sleep(40);
    while (Date.now() < end) {
      const ok = await ev(() => !!(window.EbobSlides && !EbobSlides.busy() && document.querySelector('#sbBtns [data-sb]')));
      if (ok) return true;
      await sleep(30);
    }
    problems.push('never settled: ' + await ev(() => JSON.stringify({ url: location.href, sb: !!window.EbobSlides, busy: window.EbobSlides && EbobSlides.busy(), ready: document.readyState, t: (document.body.innerText || '').slice(0, 80) })));
    return false;
  }
  /* what the practice screen shows: open windows, their text and values (clock times left out) */
  const screen = () => ev(() => {
    if (window.EbobGuide && EbobGuide.state && EbobGuide.state().do === 'wait') return '';   /* an installation under way: its text moves on by itself */
    const out = [];
    document.querySelectorAll('.backdrop.show, #vesselGrid, #instShell, #mbLayer, .menu-root.open, #winStartMenu, #svcCtxMenu').forEach((e) => {
      if (!e.getClientRects().length || e.closest('#sbPics')) return;
      out.push((e.id || e.className) + ':' + (e.innerText || '').replace(/\d{1,2}:\d\d(:\d\d)?( ?[AP]M)?/g, '').replace(/\s+/g, ' '));
      e.querySelectorAll('input,select,textarea').forEach((i) => { if (i.getClientRects().length) out.push(/check|radio/.test(i.type) ? String(i.checked) : i.value.replace(/\d{1,2}:\d\d(:\d\d)?/g, '')); });
    });
    return out.join('\n').replace(/Completed: Extracting/g, 'Extracting').replace(/_\d{8}_\d{6}/g, '');
  });
  /* row of cards on a PC: the picture that glided in must be the same as the live screen that takes its place */
  const samePicture = () => ev(() => {
    if (window.EbobGuide && EbobGuide.state && EbobGuide.state().do === 'wait') return null;
    if (EbobSlides.kind() !== 'row' || !document.getElementById('pageWrap') && !document.getElementById('instShell')) return null;
    const pic = EbobSlides.picture(EbobSlides.at()); if (!pic) return EbobSlides.at() ? 'no picture' : null; if (!pic.isConnected) return null;
    const read = (root) => [...root.querySelectorAll('.backdrop.show, [id=vesselGrid], [id=instShell], [id=mbLayer], .menu-root.open')].filter((e) => e.getClientRects().length).map((e) => {
      const v = [...e.querySelectorAll('input,select,textarea')].map((i) => /check|radio/.test(i.type) ? i.checked : i.value).join('|');
      return (e.id || e.className) + ':' + e.textContent + v; }).join('\n').replace(/\d{1,2}:\d\d(:\d\d)?( ?[AP]M)?/g, '').replace(/_\d{8}_\d{6}/g, '').replace(/\s+/g, ' ');
    const a = read(pic), b = read(document); if (a === b) return null;
    const q = [...b].findIndex((c, k) => c !== a[k]);
    return 'picture "' + a.slice(Math.max(0, q - 30), q + 50) + '" live "' + b.slice(Math.max(0, q - 30), q + 50) + '"';
  });
  const seen = {};
  const info = () => ev(() => {
    const s = window.EbobSlides, G = window.EbobGuide, N = window.__ebobNativeTutorial;
    const gs = G && G.state ? G.state() : null, ns = N && N.state ? N.state() : null;
    return { at: s.at(), ended: s.ended(), title: document.getElementById('sbStepTitle').textContent,
      eng: gs && gs.lesson ? gs.idx : ns ? ns.index : null, fin: gs ? !!gs.finished : ns ? !!ns.completed : null };
  });
  async function swipe(dir) {
    const box = await ev(() => { const r = document.getElementById('sbCard').getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height * 0.45, w: r.width }; });
    const dx = Math.min(160, box.w * 0.4) * (dir === 'left' ? -1 : 1);
    const x0 = box.x - dx / 2, y = box.y;
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: x0, y }] });
    for (let k = 1; k <= 6; k++) { await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: x0 + dx * k / 6, y: y + k }] }); await sleep(8); }
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
  }
  /* is the circled item fully on screen, inside the practice area? */
  const placement = () => ev(() => {
    const G = window.EbobGuide; if (!G || !G.layout) return null;
    const L = G.layout(); if (!L.target) return { none: true };
    const st = EbobSlides.stage(), t = L.target;
    const inside = t.l >= st.l - 2 && (t.r <= st.l + st.w + 2 || t.r - t.l > st.w) && t.t >= st.t - 2 && t.b <= st.t + st.h + 2;
    const cx = (t.l + t.r) / 2, cy = (t.t + t.b) / 2, hit = document.elementFromPoint(cx, cy);
    const tgt = document.querySelector('[data-eg-current]');
    return { inside, cover: hit && hit.closest && hit.closest('#sbShell') ? 'shell' : null, t, st };
  });

  try {
    await page.goto(BASE + lesson.href);
    await settled();
    /* 1. swipe forward to the end */
    for (let k = 0; k < lesson.n + 6; k++) {
      const i = await info();
      if (i.ended) break;
      const sp = await samePicture(); if (sp) problems.push('step ' + i.at + ' ' + sp);
      seen[i.at] = await screen();
      await swipe('left');
      await settled();
    }
    let i = await info();
    if (!i.ended) problems.push('swipe forward did not finish (at ' + i.at + ': ' + i.title + ')');
    /* 2. swipe back to the first card */
    const kind = await ev(() => EbobSlides.kind() + ' ' + EbobSlides.pictures());
    if (/^row/.test(kind) && +kind.slice(4) !== lesson.n + 1) problems.push('row: ' + kind.slice(4) + ' pictures for ' + (lesson.n + 1) + ' cards');
    let expect = lesson.n - 1;
    for (let k = 0; k < lesson.n + 4 && expect >= 0; k++) {
      await swipe('right');
      await settled();
      i = await info();
      const nowOn = await screen();
      if (seen[i.at] !== undefined && seen[i.at] !== nowOn) {
        const a = seen[i.at], q = [...nowOn].findIndex((c, k) => c !== a[k]);
        problems.push('back: step ' + i.at + ' screen differs: was "' + a.slice(Math.max(0, q - 20), q + 50) + '" now "' + nowOn.slice(Math.max(0, q - 20), q + 50) + '"');
      }
      if (i.at !== expect) { problems.push('back: card ' + i.at + ' expected ' + expect); expect = i.at; }
      if (i.eng !== null && i.eng !== i.at) problems.push('back: screen at step ' + i.eng + ' but card ' + i.at);
      if (lesson.kind === 'guided' || lesson.kind === 'installer') {
        const p = await placement();
        if (p && !p.none && (!p.inside || p.cover)) problems.push('back: step ' + i.at + ' circled item ' + (p.cover ? 'under the card' : 'off screen') + ' ' + JSON.stringify(p.t));
      }
      expect--;
    }
    i = await info();
    if (i.at !== 0) problems.push('swipe back stopped at ' + i.at);
    /* 3. forward by tapping */
    const tapNext = async () => { const b = await page.$('#sbBtns [data-sb=next]'); if (b) await b.tap(); };
    for (let k = 0; k < lesson.n + 6; k++) {
      await settled();
      i = await info();
      if (i.ended) break;
      const from = i.at;
      if (lesson.kind === 'guided' || lesson.kind === 'installer') {
        /* wait for the step to accept input */
        let mt = null;
        for (let w = 0; w < 100; w++) {
          mt = await ev(() => { const s = EbobGuide.state(); return s.phase === 'ready' ? EbobGuide.markTarget() : (s.phase === 'done' || s.finished ? { done: true, do: s.do } : null); });
          if (mt) break; await sleep(100);
        }
        if (mt && mt.do === 'wait') await tapNext();
        else if (mt && !mt.done) {
          if (mt.do === 'read') await tapNext();
          else {
            const el = await page.$('[data-eg-current]:not(#sbDeck *, #sbPics *)');
            await ev(() => { const e = document.querySelector('[data-eg-current]'); if (e) e.scrollIntoView({ block: 'nearest' }); });
            const p = await placement();
            if (p && !p.none && (!p.inside || p.cover)) problems.push('tap: step ' + from + ' circled item ' + (p.cover ? 'under the card' : 'off screen'));
            try {
              if (mt.do === 'type') { await el.tap(); await el.fill(mt.value); }
              else if (mt.do === 'select') { await el.selectOption({ label: mt.value }); }
              else await el.tap({ timeout: 4000 });
              if (mt.do === 'select' || mt.do === 'check' || mt.do === 'uncheck') { await sleep(150); if (await ev(() => EbobGuide.state().phase === 'ready')) await tapNext(); }
            } catch (e) { problems.push('tap: step ' + from + ' could not tap (' + String(e.message).split('\n')[0].slice(0, 90) + ')'); await tapNext(); }
          }
        }
      } else await tapNext();
      /* wait for the next card */
      const end = Date.now() + 25000;
      while (Date.now() < end) { i = await info(); if (i.ended || i.at !== from) break; await sleep(100); }
      if (!i.ended && i.at === from) { problems.push('tap: stuck on step ' + from + ' (' + i.title + ')'); await tapNext(); await settled(); }
    }
    i = await info();
    if (!i.ended) problems.push('tap forward did not finish');
  } catch (e) { problems.push('crash: ' + String(e.message).split('\n')[0]); }
  await ctx.close();
  return { id: lesson.id, kind: lesson.kind, size: size.name, ms: Date.now() - t0, problems, errors };
}

const jobs = [];
for (const s of SIZES) for (const l of LESSONS) jobs.push([l, s]);
const results = [];
async function worker() {
  while (jobs.length) {
    const [l, s] = jobs.shift();
    const r = await run(l, s);
    results.push(r);
    console.log((r.problems.length || r.errors.length ? 'FAIL ' : 'ok   ') + s.name.padEnd(8) + ' ' + l.id.padEnd(22) + ' ' + Math.round(r.ms / 1000) + 's' +
      (r.problems.length ? '\n       ' + r.problems.slice(0, 6).join('\n       ') : '') + (r.errors.length ? '\n       JS: ' + r.errors.slice(0, 3).join(' | ') : ''));
  }
}
await Promise.all(Array.from({ length: WORKERS }, worker));
await browser.close();
fs.mkdirSync(path.join(ROOT, 'tools', 'out'), { recursive: true });
fs.writeFileSync(path.join(ROOT, 'tools', 'out', arg('out', 'slides-check') + '.json'), JSON.stringify(results, null, 1));
const bad = results.filter((r) => r.problems.length || r.errors.length);
console.log('\n' + (results.length - bad.length) + ' of ' + results.length + ' passed');
process.exit(bad.length || homeBad.length ? 1 : 0);
