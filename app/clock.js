/*
 * A clock the slideshow (app/slides.js) can stop and run ahead. Loads before every other script on a lesson page.
 * The next step's clicks, waits and timers all run in one go, so a half-done step is never painted.
 *   EbobClock.run(work)   do work() now; inside it, pass(ms) runs every timer that falls due in that time
 *   EbobClock.hold() / resume()   nothing on the page moves by itself in between (a slide is on screen)
 *   EbobClock.real.*      the browser's own timers, for the slide itself
 * Covers setTimeout, setInterval, requestAnimationFrame, Date.now and performance.now. Not new Date(), and not
 * promises: the practice screens do not use either for their steps.
 */
(function () {
    "use strict";
    if (new URLSearchParams(location.search).get("pdf") === "1") return;
    /* The scout: a hidden second copy of the page that plays the lesson ahead for the row of cards (app/slides.js).
       It keeps its own storage and never takes the keyboard. */
    if (window.parent !== window && new URLSearchParams(location.search).get("peek") === "1") {
        ["localStorage", "sessionStorage"].forEach(function (name) {
            var m = {}, from = window.parent.__sbStorage || {};
            Object.keys(from[name] || {}).forEach(function (k) { m[k] = from[name][k]; });
            Object.defineProperty(window, name, { configurable: true, value: {
                getItem: function (k) { return Object.prototype.hasOwnProperty.call(m, k) ? m[k] : null; }, setItem: function (k, v) { m[k] = String(v); },
                removeItem: function (k) { delete m[k]; }, clear: function () { m = {}; }, key: function (i) { return Object.keys(m)[i] || null; }, get length() { return Object.keys(m).length; }
            } });
        });
        var active = null;
        Object.defineProperty(document, "activeElement", { configurable: true, get: function () { return active && active.isConnected ? active : document.body; } });
        HTMLElement.prototype.blur = function () { if (active === this) { active = null; this.dispatchEvent(new FocusEvent("blur")); } };
        HTMLElement.prototype.focus = function () { if (active === this) return; if (active) active.blur(); active = this; this.dispatchEvent(new FocusEvent("focus")); };
    } else {
        /* what was stored when the page opened: the scout starts from the same */
        try { window.__sbStorage = { localStorage: Object.assign({}, window.localStorage), sessionStorage: Object.assign({}, window.sessionStorage) }; } catch (e) {}
    }
    var real = {
        setTimeout: window.setTimeout.bind(window), clearTimeout: window.clearTimeout.bind(window),
        frame: window.requestAnimationFrame.bind(window), cancelFrame: window.cancelAnimationFrame.bind(window),
        date: Date.now.bind(Date), now: performance.now.bind(performance)
    };
    var timers = new Map(), nextId = 1e9, offset = 0, held = null, running = false;
    function now() { return held !== null ? held : real.now() + offset; }

    function call(t) {
        if (t.every != null) { t.due = Math.max(t.due + t.every, now()); if (held === null) arm(t); }
        else timers.delete(t.id);
        if (t.frame) t.fn.call(window, now()); else t.fn.apply(window, t.args);
    }
    function arm(t) {
        t.real = t.frame ? real.frame(function () { call(t); }) : real.setTimeout(function () { call(t); }, Math.max(0, t.due - now()));
    }
    function disarm(t) { if (t.frame) real.cancelFrame(t.real); else real.clearTimeout(t.real); }
    function add(fn, ms, args, frame, every) {
        ms = Math.max(1, Number(ms) || 0);   /* at least 1, so a timer that sets itself again cannot spin */
        if (typeof fn !== "function") { var code = String(fn); fn = function () { (0, eval)(code); }; }
        var t = { id: ++nextId, fn: fn, args: args, frame: frame, due: now() + ms, every: every ? Math.max(4, ms) : null };
        timers.set(t.id, t);
        if (held === null) arm(t);
        return t.id;
    }
    function drop(id) {
        var t = timers.get(id); if (!t) return;
        timers.delete(id);
        if (held === null) disarm(t);
    }
    window.setTimeout = function (fn, ms) { return add(fn, ms, [].slice.call(arguments, 2), false, false); };
    window.setInterval = function (fn, ms) { return add(fn, ms, [].slice.call(arguments, 2), false, true); };
    window.requestAnimationFrame = function (fn) { return add(fn, 16, [], true, false); };
    window.clearTimeout = window.clearInterval = window.cancelAnimationFrame = drop;
    /* the date moves with the pretend time, also for new Date(): a step may wait for a time stamp to change */
    var shift = 0;
    Date.now = function () { return Math.round(real.date() + now() - real.now() - shift); };
    window.Date = new Proxy(Date, {
        construct: function (D, a, as) { return Reflect.construct(D, a.length ? a : [D.now()], as === window.Date ? D : as); },
        apply: function (D) { return new D(D.now()).toString(); }
    });
    /* a lesson starting over starts at the PC's own time again */
    function sync() { shift = now() - real.now(); }
    performance.now = now;

    function hold() { if (held !== null) return; timers.forEach(disarm); held = real.now() + offset; }
    function resume() { if (held === null || running) return; offset = held - real.now(); held = null; timers.forEach(arm); }
    function pass(ms) {
        if (!running) return;
        var until = held + ms;
        for (var guard = 0; guard < 20000; guard++) {
            var next = null;
            timers.forEach(function (t) { if (t.due <= until && (!next || t.due < next.due)) next = t; });
            if (!next) break;
            held = Math.max(held, next.due);
            try { call(next); } catch (err) { console.error("Slide timer failed", err); }
        }
        held = until;
    }
    function run(work) {
        if (running) return work();
        var was = held !== null, E = Element.prototype, H = HTMLElement.prototype;
        var into = E.scrollIntoView, to = E.scrollTo, focus = H.focus;
        var touch = window.matchMedia && matchMedia("(hover: none)").matches;
        function calm(o) { return o && typeof o === "object" ? Object.assign({}, o, { behavior: "auto" }) : o; }
        hold(); running = true;
        E.scrollIntoView = function (o) { into.call(this, calm(o)); };
        E.scrollTo = function (o) { if (arguments.length > 1) to.apply(this, arguments); else to.call(this, calm(o)); };
        H.focus = function () { focus.call(this, { preventScroll: true }); };
        try { return work(); }
        finally {
            E.scrollIntoView = into; E.scrollTo = to; H.focus = focus;
            /* a swipe must not bring up the phone's keyboard */
            var f = document.activeElement;
            if (touch && f && /^(INPUT|TEXTAREA)$/.test(f.tagName)) f.blur();
            running = false;
            if (!was) resume();
        }
    }
    /* repeatable practice readings: the same step always gives the same numbers, also after going back */
    var rnd = 1;
    function seed(n) { rnd = (n + 1) * 2654435761 >>> 0; }
    Math.random = function () { rnd = rnd + 0x6D2B79F5 >>> 0; var t = rnd; t = Math.imul(t ^ t >>> 15, t | 1); t ^= t + Math.imul(t ^ t >>> 7, t | 61); return ((t ^ t >>> 14) >>> 0) / 4294967296; };
    seed(Math.floor(real.date() % 100000));
    window.EbobClock = { sync: sync, seed: seed, real: real, hold: hold, resume: resume, run: run, pass: pass, now: now, running: function () { return running; } };
})();
