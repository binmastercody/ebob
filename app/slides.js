/*
 * eBob guide shell, in the style of the SmartBob emulator: a red BinMaster bar, one home list
 * ("What do you need?"), and every lesson as a slideshow of short cards.
 *
 *   Phone: the practice screen on top, one short card below.
 *   PC: a row of three, the step before, this step (live) and the step after, with a big arrow at each end and the words beside it.
 *   Swipe left (or Next, or the right arrow key) = do this step in the practice screen and go on.
 *   Swipe right (or Back, or the left arrow key) = go back; the practice screen goes back too.
 *   Tapping the circled item in the practice screen still works.
 *
 * The lesson engines (app/guide.js for guided lessons and the two troubleshooting scenarios, doc.html for
 * reading lessons) call EbobSlides.start(engine), then show(i, step) for every card and finish(info) at the end.
 * engine = { title, lessonId, total, step(), reset() }: step() does the current step and lands on the next card, reset()
 * goes back to the first card. Both run on the pretend clock (app/clock.js), so they finish before anything is painted.
 *
 * Not used when a page is opened with ?pdf=1 (tools/build-pdfs.mjs): the PDF pictures stay as they were.
 */
(function () {
    "use strict";
    var qs = new URLSearchParams(location.search);
    if (qs.get("pdf") === "1") return;
    var LS = window.EbobLessons, D = window.EbobDisplay;
    if (!LS) return;

    var root = document.documentElement;
    var page = root.classList.contains("eg-installer") ? "installer" : root.classList.contains("eg-docpage") ? "doc" : "emulator";
    var lessonId = qs.get("lesson"), tutorial = String(qs.get("tutorial") || "").toLowerCase();
    var lesson = lessonId ? LS.byId(lessonId) : null;
    if (!lesson && tutorial && tutorial !== "free-mode") LS.lessons.forEach(function (l) { if (l.scenario === tutorial) lesson = l; });
    var HOME = "emulator.html?menu=1";
    var PKEY = "ebob-guide-progress";

    var mode = lesson ? "card" : (page === "emulator" && qs.get("free") !== "1" ? "home" : "free");
    var PEEK = window.parent !== window && qs.get("peek") === "1";   /* the hidden copy that plays the lesson ahead */
    /* a link to a lesson that lives on another page */
    if (lesson && lesson.scenario && !tutorial.indexOf("free") || lesson && page === "emulator" && (lesson.page === "installer" || lesson.kind === "doc")) { location.replace(hrefOf(lesson)); return; }
    root.classList.add("sb-on", "sb-at-" + mode);
    if (page === "doc") root.classList.add("sb-solo");

    function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
    function progress() { try { return JSON.parse(localStorage.getItem(PKEY) || "{}") || {}; } catch (e) { return {}; } }
    function hrefOf(l) {
        return l.page === "installer" ? "installer.html?lesson=" + l.id : l.kind === "doc" ? "doc.html?lesson=" + l.id
            : l.scenario ? "emulator.html?tutorial=" + l.scenario + "&fresh=1" : "emulator.html?tutorial=free-mode&lesson=" + l.id;
    }
    var CHEV = '<svg class="sb-chev" width="8" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M1.5 1.5L7 7l-5.5 5.5"/></svg>';
    var LEFT = '<svg width="10" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M8 2L2 8l6 6"/></svg>';
    var CHECK = '<svg class="sb-done" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" aria-label="Done"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>';
    var SHARE = '<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 12v7a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-7"/><path d="M8 8l4-4 4 4"/><path d="M12 4v12"/></svg>';

    /* ---------------- the shell ---------------- */
    var shell = document.createElement("div");
    shell.id = "sbShell";
    shell.className = "eg-ui";
    shell.innerHTML =
        '<header id="sbBar">' +
            '<a id="sbLogo" href="' + HOME + '" aria-label="BinMaster guides: home"><img src="assets/branding/binmaster-white.png" alt="BinMaster" width="256" height="60"></a>' +
            '<span class="sb-sp"></span>' +
            (lesson ? '<button type="button" class="sb-barbtn" id="sbShare" data-sg="openpdf" data-sg-id="' + esc(lesson.id) + '" title="Opens the PDF of this guide and copies its link">' + SHARE + '<span>Open PDF</span></button>' : "") +
            '<button type="button" class="sb-barbtn" id="sbDisplay" aria-label="Text size and pace"><span class="sb-aa" aria-hidden="true">Aa</span></button>' +
        "</header>" +
        '<button type="button" class="sb-arrow" id="sbArrowPrev" data-sb="back" aria-label="Back" disabled><svg width="22" height="36" viewBox="0 0 22 36" fill="none" stroke="currentColor" stroke-width="4.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M18 4L4 18l14 14"/></svg></button>' +
        '<button type="button" class="sb-arrow" id="sbArrowNext" data-sb="next" aria-label="Next"><svg width="22" height="36" viewBox="0 0 22 36" fill="none" stroke="currentColor" stroke-width="4.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 4l14 14L4 32"/></svg></button>' +
        '<aside id="sbSide">' +
            '<div class="sb-pane" id="sbHome"><div>' +
                '<h1 class="sb-big">What do you need?</h1>' +
                '<div id="sbLists"></div>' +
            "</div></div>" +
            '<div class="sb-pane" id="sbList">' +
                '<button type="button" class="sb-back" data-sb-home>' + LEFT + "Home</button>" +
                '<div class="sb-scroll"><h1 class="sb-big" id="sbListTitle"></h1><div id="sbListBody"></div></div>' +
            "</div>" +
            '<div class="sb-pane" id="sbCard" role="region" aria-label="Lesson">' +
                '<a class="sb-back" href="' + HOME + '">' + LEFT + '<span id="sbGuideTitle"></span></a>' +
                '<div class="sb-scroll" id="sbCardBody"><div id="sbSlide" aria-live="polite"><h2 id="sbStepTitle" tabindex="-1"></h2><div id="sbStepText"></div></div></div>' +
                '<p id="sbHint" role="status" aria-live="assertive"></p>' +
                '<div class="sb-actions"><div id="sbDots"></div><div id="sbBtns"></div></div>' +
            "</div>" +
            '<div class="sb-pane" id="sbFree">' +
                '<a class="sb-back" href="' + HOME + '">' + LEFT + "Home</a>" +
                '<div class="sb-scroll"><h2 class="sb-big">Look around</h2><p>' + (page === "installer"
                    ? "This is a practice copy of the Binventory Installer. Nothing is installed on this computer."
                    : "This is a practice copy of Binventory with a sample site. Click anything. Nothing you do here is saved.") + "</p></div>" +
            "</div>" +
        "</aside>";
    document.body.insertBefore(shell, document.body.firstChild);
    function $(id) { return document.getElementById(id); }

    if (D && D.attachPanel) D.attachPanel($("sbDisplay"), { title: "Text size and pace", place: function (p) {
        var r = $("sbDisplay").getBoundingClientRect();
        p.style.position = "fixed"; p.style.top = (r.bottom + 8) + "px"; p.style.right = "8px"; p.style.left = "auto";
    } });

    /* ---------------- home list ---------------- */
    function listRow(label, attrs, extra) {
        return '<a class="sb-row" ' + attrs + "><span>" + label + "</span>" + (extra || "") + CHEV + "</a>";
    }
    function renderHome() {
        var S = window.EbobShare; if (!S) return;
        $("sbLists").innerHTML =
            '<div class="sb-list">' + S.CHOICES.map(function (c) { return listRow(esc(c.title), 'href="#" data-sb-choice="' + c.id + '"'); }).join("") + "</div>" +
            '<div class="sb-list">' + listRow("PDF guides", 'href="#" data-sharelist') + listRow("Practice on my own", 'href="emulator.html?tutorial=free-mode&free=1"') + "</div>" +
            '<p class="sb-fine">A practice copy of Binventory Workstation 1.0. Nothing you do here changes a real system.</p>';
    }
    function renderChoice(id) {
        var S = window.EbobShare, c = null; if (!S) return false;
        S.CHOICES.forEach(function (x) { if (x.id === id) c = x; });
        if (!c) return false;
        var done = progress();
        $("sbListTitle").textContent = c.title;
        $("sbListBody").innerHTML = '<div class="sb-list">' + c.ids.map(function (lid) {
            var l = LS.byId(lid); if (!l) return "";
            return listRow(esc(l.title) + (l.desc ? "<small>" + esc(l.desc) + "</small>" : ""), 'href="' + hrefOf(l) + '"', done[l.id] ? CHECK : "");
        }).join("") + "</div>" + (c.pdf ? '<div class="sb-list">' + listRow(esc(c.pdf.title) + "<small>" + esc(c.pdf.blurb) + "</small>", 'href="' + c.pdf.href + '" target="_blank" rel="noopener"') + "</div>" : "");
        return true;
    }
    function setMode(m) {
        root.classList.remove("sb-at-home", "sb-at-list", "sb-at-card", "sb-at-free");
        root.classList.add("sb-at-" + m);
        mode = m;
        if (window.__ebobUpdateAppColumnLayout) setTimeout(window.__ebobUpdateAppColumnLayout, 0);
        window.dispatchEvent(new Event("resize"));
    }
    function openChoice(id, push) {
        if (!renderChoice(id)) return;
        setMode("list");
        try { history.replaceState(null, "", "emulator.html?tutorial=free-mode&do=" + id); } catch (e) {}
        var b = document.querySelector("#sbList .sb-back"); if (b && push) b.focus();
    }
    function goHome() {
        setMode("home");
        try { history.replaceState(null, "", "emulator.html?tutorial=free-mode&menu=1"); } catch (e) {}
    }
    shell.addEventListener("click", function (e) {
        var c = e.target.closest && e.target.closest("[data-sb-choice]");
        if (c) { e.preventDefault(); openChoice(c.getAttribute("data-sb-choice"), true); return; }
        if (e.target.closest && e.target.closest("[data-sb-home]")) { e.preventDefault(); goHome(); }
    });
    /* the program's drawings, loaded before a step needs one */
    var drawings = [];
    function loadDrawings(done) {
        var left = 1, once = false;
        function one() { if (--left <= 0 && !once) { once = true; done(); } }
        (window.__ebobDrawings ? window.__ebobDrawings() : []).forEach(function (src) { var i = new Image(); left++; i.onload = i.onerror = one; i.src = src; drawings.push(i); });
        real.setTimeout(function () { left = 0; one(); }, 6000);
        one();
    }
    function whenLoaded(fn) { if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", fn); else setTimeout(fn, 0); }
    if (mode === "home") {
        whenLoaded(function () {   /* share.js (the choices) loads after this file */
            renderHome();
            var want = String(qs.get("do") || "").toLowerCase();
            if (want) openChoice(want, false);
        });
    }

    /* ---------------- the card ---------------- */
    var C = window.EbobClock, real = C.real;
    var engine = null, total = 0, cards = {}, pics = {};
    var at = -1;            /* the card on screen; total = the All done card */
    var engAt = -1;         /* the step the practice screen is really on */
    var slide = null;       /* the slide under way */
    var topPic = null;      /* a picture lying over the practice screen until that has caught up with the card */
    var working = false;    /* the engine is running because of us, not because someone tapped the practice screen */
    var settleT = 0, picT = 0;
    var fresh = false;      /* the picture of this card still shows what the practice screen shows */
    var EASE = "cubic-bezier(.22, .7, .25, 1)", GAP = 16, KEEP_PICS = 10;
    var geo = { kind: "" };   /* "row": three cards; "one": one card with arrows; "": phone, or side by side */
    function calm() { return !!(D && D.reduceMotion && D.reduceMotion()); }

    function cardHtml(html) {
        html = String(html || "");
        if (!html) return "";
        if (/<(ol|ul|table|p|div|h\d)\b/i.test(html)) return html;   /* already laid out: leave it whole */
        var parts = html.split(/(?<=[.!?])\s+(?=[A-Z<"])/), rest = parts.slice(1).join(" ");
        return "<p>" + parts[0] + "</p>" + (rest ? '<p class="sb-why">' + rest + "</p>" : "");
    }
    function draw(i) {
        var c = cards[i]; if (!c) return;
        $("sbStepTitle").textContent = c.title;
        $("sbStepText").innerHTML = c.html;
        $("sbStepText").querySelectorAll("a[href^=http]").forEach(function (a) { a.target = "_blank"; a.rel = "noopener"; });
        $("sbCardBody").scrollTop = 0;
        clearHint();
    }
    function drawFoot(i) {
        var c = cards[i]; if (!c) return;
        var touch = window.matchMedia && matchMedia("(hover: none)").matches, had = document.activeElement && document.activeElement.getAttribute("data-sb");
        $("sbDots").innerHTML = i === total ? '<a class="sb-link" href="' + esc(c.again || location.href) + '">Start over</a>'
            : '<b style="--p:' + Math.round((i + 1) / total * 100) + '%"></b><span>' + (i === 0 && touch ? "Swipe to start" : (i + 1) + " of " + total) + "</span>";
        $("sbBtns").innerHTML = '<button type="button" class="sb-prev" data-sb="back" aria-label="Back"' + (i > 0 ? "" : " disabled") + ">" + LEFT + "</button>" +
            (i === total ? (c.next ? '<a class="sb-go" href="' + esc(c.next.href) + '">Next lesson</a>' : '<a class="sb-go" href="' + HOME + '">Home</a>')
                : '<button type="button" class="sb-go" data-sb="next">' + (i === total - 1 ? "Done" : "Next") + "</button>");
        $("sbArrowPrev").disabled = i <= 0;
        $("sbArrowNext").disabled = i >= total;
        if (had && had !== "" && !document.activeElement.classList.contains("sb-arrow")) { var b = $("sbBtns").querySelector('[data-sb="' + had + '"]:not([disabled])') || $("sbBtns").querySelector(".sb-go"); if (b) b.focus({ preventScroll: true }); }
    }
    /* the engine is on step i. When someone tapped the practice screen itself, only the card changes sides. */
    function arrived(i) {
        engAt = i; fresh = false;
        C.seed(i);
        if (working) return;
        var was = at;
        if (geo.kind === "row" && was >= 0 && was !== i) { rowFollow(was, i); return; }
        at = i;
        draw(i); drawFoot(i);
        if (geo.kind === "row") { rowFill(); pictureSoon(); return; }
        if (was >= 0 && was !== i && !calm()) $("sbSlide").animate([{ transform: "translate3d(" + (i < was ? -40 : 40) + "px,0,0)", opacity: 0 }, { transform: "none", opacity: 1 }], { duration: 220, easing: EASE });
        pictureSoon();
    }
    function show(i, step) { cards[i] = { title: step.title, html: cardHtml(step.html) }; arrived(i); }
    function finish(info) {
        lastCard(info);
        arrived(total);
    }
    function lastCard(info) {
        cards[total] = { title: "All done", html: "<p>" + esc(info.outro || "You finished this lesson.") + "</p>" + (info.next ? '<p class="sb-why">Next: ' + esc(info.next.title) + "</p>" : ""), next: info.next, again: info.again };
    }
    function wait(text) {
        $("sbStepTitle").textContent = "One moment";
        $("sbStepText").innerHTML = "<p>" + esc(text) + "</p>";
        $("sbDots").innerHTML = ""; $("sbBtns").innerHTML = "";
    }
    var hintT = 0;
    function clearHint() { var h = $("sbHint"); real.clearTimeout(hintT); h.classList.remove("on"); h.textContent = ""; }
    function hint(text) {
        if (working || slide) return;
        var h = $("sbHint");
        h.textContent = text; h.classList.add("on");
        real.clearTimeout(hintT); hintT = real.setTimeout(clearHint, 3000);
        nudge(-1);
    }
    function nudge(dir) {
        if (calm()) return;
        $("sbSlide").animate([{ transform: "none" }, { transform: "translate3d(" + dir * 18 + "px,0,0)" }, { transform: "none" }], { duration: 260, easing: "ease-in-out" });
    }

    /* ---------------- pictures of the practice screen ----------------
     * A picture is a copy of what the practice screen looked like on a step. The old screen leaves as a picture,
     * and going back shows the picture of the earlier step at once: the practice screen itself has no undo, so it
     * starts over and does the earlier steps again underneath, after you let go. */
    var layer = document.createElement("div");
    layer.id = "sbPics"; layer.setAttribute("aria-hidden", "true"); layer.inert = true;
    var cover = document.createElement("div"); cover.id = "sbCover"; cover.hidden = true;
    layer.appendChild(cover);
    document.body.appendChild(layer);

    function pieces(doc) {
        return [].filter.call((doc || document).body.children, function (e) {
            if (/^sb(Shell|Pics|Deck|Scout)$/.test(e.id) || /^(SCRIPT|STYLE|INPUT|LINK)$/.test(e.tagName) || !e.getClientRects().length) return false;
            if (e.id === "toast" || e.classList.contains("eg-sr-only") || e.classList.contains("eg-panel") || e.classList.contains("eg-coach")) return false;
            var cs = getComputedStyle(e);
            return cs.visibility !== "hidden" && cs.opacity !== "0";
        });
    }
    /* which windows are open: when this is the same on both cards the screen holds still and only the change fades in */
    function screenKey(doc) {
        var k = [];
        (doc || document).querySelectorAll(".backdrop.show, #mbLayer > *, .iw-pnl, #instShell, #instClosed, #simDesktop, #appShell").forEach(function (e) {
            if (!e.getClientRects().length) return;
            var cap = e.querySelector(".modal-cap-title, .mb-title");
            k.push(e.id || e.className, cap ? cap.textContent : "");
        });
        return k.join("|");
    }
    function take(doc) {
        if (page === "doc") return docPic(at);
        var pic = document.createElement("div"), scrolls = [], list = pieces(doc);
        pic.className = "sb-pic";
        list.forEach(function (node) {
            var copy = document.importNode(node, true), a = [node].concat([].slice.call(node.querySelectorAll("*"))), b = [copy].concat([].slice.call(copy.querySelectorAll("*")));
            a.forEach(function (e, i) {
                var c = b[i];
                if (e.scrollTop || e.scrollLeft) scrolls.push([c, e.scrollTop, e.scrollLeft]);
                if (e.name && c.removeAttribute) c.removeAttribute("name");   /* copied radio buttons must not switch the real ones off */
                if (e.tagName === "INPUT") { if (e.type === "checkbox" || e.type === "radio") c.checked = e.checked; else if (e.type !== "file") c.value = e.value; }
                else if (e.tagName === "TEXTAREA") c.value = e.value;
                else if (e.tagName === "SELECT") [].forEach.call(e.options, function (o, j) { c.options[j].selected = o.selected; });
                else if (e.tagName === "CANVAS") { try { c.getContext("2d").drawImage(e, 0, 0); } catch (x) {} }
            });
            if (getComputedStyle(node).position !== "fixed") {   /* laid out by the page: pin it where it is */
                var r = node.getBoundingClientRect();
                copy.style.cssText += ";position:absolute;margin:0 !important;left:" + r.left + "px;top:" + r.top + "px;width:" + r.width + "px;height:" + r.height + "px;max-width:none !important;box-sizing:border-box;translate:none";
            }
            pic.appendChild(copy);
        });
        pic.sbScrolls = scrolls; pic.sbKey = screenKey(doc); pic.sbSize = innerWidth + "x" + innerHeight;
        return pic;
    }
    function lay(pic) { layer.appendChild(pic); pic.sbScrolls.forEach(function (s) { s[0].scrollTop = s[1]; s[0].scrollLeft = s[2]; }); }
    function picOf(i) { var p = pics[i]; return p && p.sbSize === innerWidth + "x" + innerHeight ? p : null; }
    function keep(i, pic) { pics[i] = pic; if (geo.kind !== "row") Object.keys(pics).forEach(function (k) { if (Math.abs(k - at) > KEEP_PICS) delete pics[k]; }); }
    /* have the picture ready before the practice screen is tapped */
    function pictureSoon() {
        real.clearTimeout(picT);
        picT = real.setTimeout(function () { if (engine && !slide && !working && !topPic && !turning && engAt === at) { keep(at, take()); fresh = true; rowRenew(at); } }, 700);
    }
    /* that picture is good until someone does something in the practice screen */
    ["pointerdown", "input", "change", "keydown", "scroll", "wheel"].forEach(function (t) {
        document.addEventListener(t, function (e) {
            if (!fresh || (e.target && e.target.closest && e.target.closest("#sbShell"))) return;
            if (t === "pointerdown" && mode === "card" && e.pointerType === "touch") { var el = e.target; var up = function () { fresh = false; el.removeEventListener("click", up); }; el.addEventListener("click", up); return; }
            fresh = false; if (mode === "card") pictureSoon();
        }, { capture: true, passive: true });
    });
    /* entrance effects have had their time: show them finished. While a slide is on, the endless ones (the ring's
       pulse, alarm lights) stand still, or every frame would have to be painted again. */
    var paused = [];
    function endEffects(freeze) {
        document.getAnimations().forEach(function (a) {
            try {
                var t = a.effect && a.effect.getComputedTiming();
                if (!t || (a.effect.target && shell.contains(a.effect.target))) return;
                if (t.endTime !== Infinity) a.finish(); else if (freeze) { a.pause(); paused.push(a); }
            } catch (e) {}
        });
    }
    function unfreeze() { paused.forEach(function (a) { try { if (a.playState === "paused" && a.effect.target && a.effect.target.isConnected) a.play(); } catch (e) {} }); paused = []; }

    /* ---------------- moving the practice screen ---------------- */
    /* one step toward card `to`; false when it cannot get there */
    function toward(to) {
        if (engAt > to) { C.sync(); engine.reset(); return engAt <= to; }
        var was = engAt;
        C.seed(was);
        engine.step();
        return engAt > was;
    }
    /* runs with the pictures off the page, so the practice screen never finds a copy of itself */
    function work(fn) {
        working = true;
        root.classList.add("sb-working");
        var laid = topPic && topPic.parentNode ? topPic : null;
        if (laid) laid.remove();
        cover.style.pointerEvents = "none";   /* some steps tap what is at the circle's place: not the cover */
        try { return C.run(fn); }
        catch (err) { console.error("Slide step failed", err); return false; }
        finally { working = false; root.classList.remove("sb-working"); cover.style.pointerEvents = ""; if (laid) lay(laid); }
    }
    function goTo(to) {
        return work(function () {
            var n = 0, over = 0;
            while (engAt !== to && n++ < total + 3) { if (engAt > to && over++) break; if (!toward(to)) break; }
            return engAt === to;
        });
    }
    /* catch up under the picture, a step at a time, so a new swipe never has to wait for all of it */
    function settle() {
        real.clearTimeout(settleT);
        if (slide || !topPic) return;
        var ok = true;
        if (engAt > at && ++starts > 2) ok = false;   /* it keeps landing past this card: stop trying */
        else if (engAt !== at) ok = work(function () { return toward(at); });
        if (ok && engAt !== at) { settleT = real.setTimeout(settle, 0); return; }
        if (engAt !== at) { at = engAt; draw(at); drawFoot(at); }   /* could not get there: the card follows the screen */
        endEffects();
        starts = 0;
        topPic.remove(); topPic = null; cover.hidden = true;
        C.resume();
        pictureSoon();
    }
    var starts = 0;
    function settleSoon(ms) { starts = 0; real.clearTimeout(settleT); settleT = real.setTimeout(settle, ms); }

    /* ---------------- the slide ----------------
     * The old screen and card leave while the finished new ones come in, both under your finger. */
    var cardSlide = $("sbSlide"), cardBody = $("sbCardBody");
    function begin(dir) {
        finishSlide();
        if (!engine || at < 0) return false;
        if (geo.kind === "row") return rowGrab(dir);
        var from = at, to = at + dir;
        if (to < 0 || to > total) return false;
        real.clearTimeout(settleT); real.clearTimeout(picT);
        C.hold();
        var oldPic = topPic || (fresh && picOf(from)) || take();
        keep(from, oldPic);
        var newPic = engAt === to ? null : dir < 0 || engAt > to ? picOf(to) : null;
        if (!newPic && engAt !== to && !goTo(to)) {
            /* the step cannot be done from here: stay on this card */
            topPic = oldPic; if (!oldPic.parentNode) lay(oldPic);
            settleSoon(0);
            return false;
        }
        var ghost = cardSlide.cloneNode(true);
        ghost.id = ""; ghost.className = "sb-ghost"; ghost.setAttribute("aria-hidden", "true");
        ghost.querySelectorAll("[id]").forEach(function (e) { e.className += " " + e.id; e.removeAttribute("id"); });
        ghost.style.top = (cardSlide.offsetTop - cardBody.scrollTop) + "px";
        cardBody.appendChild(ghost);
        draw(to);
        if (newPic) { cover.hidden = false; lay(newPic); } else cover.hidden = true;
        lay(oldPic);
        endEffects(true);
        var still = oldPic.sbKey === (newPic ? newPic.sbKey : screenKey());
        slide = { dir: dir, from: from, to: to, p: 0, oldPic: oldPic, newPic: newPic, still: still, anims: [], ghost: ghost,
            w: $("sbCard").clientWidth + GAP, sw: stage().w + GAP, live: newPic ? [newPic] : pieces() };
        topPic = oldPic;
        root.classList.add("sb-sliding");
        move(0);
        return true;
    }
    /* where each piece is when the slide is p of the way over */
    function frames(p) {
        var s = slide, out = -s.dir * p, come = s.dir * (1 - p), f = [];
        if (s.still) f.push([s.oldPic, { opacity: String(1 - p) }]);
        else {
            f.push([s.oldPic, { translate: out * s.sw + "px 0" }]);
            s.live.forEach(function (e) { f.push([e, { translate: come * s.sw + "px 0" }]); });
        }
        f.push([s.ghost, { translate: out * s.w + "px 0" }], [cardSlide, { translate: come * s.w + "px 0" }]);
        return f;
    }
    function move(dx) {
        if (slide.row) { slide.p = Math.min(1, Math.max(0, -dx * slide.dir / slide.w)); rowStand(at + slide.dir * slide.p, 0); return; }
        slide.p = Math.min(1, Math.max(0, -dx * slide.dir / slide.w));
        frames(slide.p).forEach(function (f) { Object.assign(f[0].style, f[1]); });
    }
    /* let go: glide on to the new card, or back to the old one */
    function end(yes, speed) {
        var s = slide, left = yes ? 1 - s.p : s.p;
        if (s.row) { slide = null; if (yes) rowTo(at + s.dir); else { rowStand(at, TURN); rowRestSoon(); } return; }
        s.keep = yes;
        if (yes) { at = s.to; drawFoot(at); }
        var ms = calm() ? 0 : Math.max(140, Math.min(300, speed > 0 ? left * s.w / speed * 1.6 : 300 * Math.sqrt(left)));
        var a = frames(s.p), b = frames(yes ? 1 : 0);
        s.anims = a.map(function (f, i) { return f[0].animate([f[1], b[i][1]], { duration: ms, easing: EASE, fill: "forwards" }); });
        s.anims[0].onfinish = function () { if (slide === s) finishSlide(); };
    }
    function finishSlide() {
        var s = slide; if (!s) return;
        if (s.row) { end(false, 0); return; }
        slide = null;
        s.anims.forEach(function (a) { a.onfinish = null; a.cancel(); });
        s.live.concat(s.oldPic, cardSlide).forEach(function (e) { e.style.translate = ""; e.style.opacity = ""; });
        s.ghost.remove();
        unfreeze();
        root.classList.remove("sb-sliding");
        if (s.keep) { s.oldPic.remove(); topPic = s.newPic; }
        else { if (s.newPic) s.newPic.remove(); topPic = s.oldPic; draw(at); }
        if (topPic && engAt !== at) { cover.hidden = false; settleSoon(260); }
        else if (topPic) settle();
        else { cover.hidden = true; C.resume(); pictureSoon(); }
    }
    function forward() { if (geo.kind === "row") { rowGo(1); return; } if (begin(1)) end(true, 0); else if (engine && at >= 0) nudge(-1); }
    function back() { if (geo.kind === "row") { rowGo(-1); return; } if (begin(-1)) end(true, 0); else if (engine && at >= 0) nudge(1); }

    shell.addEventListener("click", function (e) {
        var b = e.target.closest && e.target.closest("[data-sb]");
        if (!b || b.disabled) return;
        e.preventDefault();
        if (b.getAttribute("data-sb") === "next") forward(); else back();
    });
    window.addEventListener("resize", function () {
        measure();
        if (!engine || at < 0) return;
        rowReset();
        if (slide) finishSlide();
        if (topPic) { if (engAt !== at) goTo(at); settle(); }
        pics = {}; pictureSoon();
    });

    /* swipe anywhere on the screen; scrolling up and down still works */
    (function bindSwipe() {
        var from = null, SKIP = "textarea, select, input[type=range], .sg-dlg, .eg-panel, .eg-pic-menu, .eg-pic-dlg";
        function point(e) { return { x: e.changedTouches[0].clientX, t: e.timeStamp }; }
        document.addEventListener("touchstart", function (e) {
            if (e.touches.length > 1) { if (from && from.side) release(e, false); from = null; return; }
            var el = e.target;
            from = null;
            if (mode !== "card" || !engine || at < 0 || !el || (el.closest && el.closest(SKIP))) return;
            from = { x: e.touches[0].clientX, y: e.touches[0].clientY, side: false, trail: [point(e)] };
            /* listen on the very thing under the finger: getting the next card ready may take it off the page,
               and from then on its touches no longer reach the document */
            function stop(ev) {
                el.removeEventListener("touchmove", drag); el.removeEventListener("touchend", stop); el.removeEventListener("touchcancel", stop);
                release(ev, ev.type === "touchend");
            }
            el.addEventListener("touchmove", drag, { passive: false });
            el.addEventListener("touchend", stop);
            el.addEventListener("touchcancel", stop);
        }, { passive: true, capture: true });
        function drag(e) {
            if (!from) return;
            var x = e.touches[0].clientX, dx = x - from.x, dy = e.touches[0].clientY - from.y;
            if (!from.side) {
                if (Math.abs(dy) > 10 && Math.abs(dy) > Math.abs(dx)) { from = null; return; }
                if (Math.abs(dx) < 8) return;
                from.side = true; from.x = x;   /* start from here, so the card does not jump to the finger */
                from.dir = dx < 0 ? 1 : -1;
                from.ready = begin(from.dir); from.fresh = true;
                if (e.cancelable) e.preventDefault();
                return;
            }
            if (e.cancelable) e.preventDefault();
            from.trail.push(point(e)); if (from.trail.length > 6) from.trail.shift();
            if (from.fresh) { from.fresh = false; from.x = x; }   /* getting ready took a moment: no catching up */
            from.dx = x - from.x;
            if (from.ready && slide) move(from.dx);
            else cardSlide.style.translate = from.dx * .25 + "px 0";   /* no more cards this way */
        }
        function release(e, ok) {
            var f = from; from = null;
            if (!f || !f.side) return;
            if (e.cancelable && e.type === "touchend") e.preventDefault();   /* a swipe is not a tap */
            if (!f.ready || !slide) {
                var pull = cardSlide.style.translate; cardSlide.style.translate = "";
                if (pull) cardSlide.animate([{ translate: pull }, { translate: "0px 0" }], { duration: 220, easing: "ease-out" });
                return;
            }
            var a = f.trail[0], b = point(e), speed = -f.dir * (b.x - a.x) / Math.max(1, b.t - a.t);   /* px per ms, toward the new card */
            end(ok && speed > -.2 && (speed > .25 || slide.p > .2 || slide.p * slide.w > 60), Math.abs(speed));
        }
    })();

    /* ---------------- PCs: a row of three cards ----------------
     * The middle card is the live practice screen. The cards beside it are pictures of the real steps, taken by a
     * hidden second copy of this page (the scout) that plays the lesson ahead once and then goes away. A click only
     * moves pictures; the live screen does its step underneath, and takes the middle again when the row stands still. */
    var TURN = 480, TURN_EASE = "cubic-bezier(.3,.7,.1,1)";
    var deck = document.createElement("div");
    deck.id = "sbDeck"; deck.className = "eg-ui"; deck.setAttribute("aria-hidden", "true");
    document.body.appendChild(deck);
    var row = {};            /* step number -> { el, pic, veil, name } */
    var turning = false, waiting = null, restT = 0, fillT = 0, scoutT = 0, scout = null, lastGo = 0, words = [];
    var peek = { ready: false, at: function () { return engAt; }, step: function () { var ok = work(function () { return toward(engAt + 1); }); endEffects(); return ok; } };

    /* the pictures repeat the ids of the real screen: page scripts must only ever find the real one */
    (function () {
        var P = Document.prototype;
        function copy(e) { return !!(e.parentElement && e.parentElement.closest(".sb-pic")); }
        function first(s) { return [].filter.call(P.querySelectorAll.call(document, s), function (e) { return !copy(e); })[0] || null; }
        document.getElementById = function (id) { var e = P.getElementById.call(document, id); return e && copy(e) ? first('[id="' + CSS.escape(id) + '"]') : e; };
        document.querySelector = function (s) { var e = P.querySelector.call(document, s); return e && copy(e) ? first(s) : e; };
        document.querySelectorAll = function (s) {
            var l = P.querySelectorAll.call(document, s);
            if (!deck.firstChild && layer.children.length < 2) return l;
            var a = [].filter.call(l, function (e) { return !copy(e); });
            return a.length === l.length ? l : a;
        };
    })();

    /* where everything stands. The practice screen's own small-screen rules go by its card, not by the window. */
    var mediaRules = null;
    function measure() {
        var vw = window.innerWidth, vh = window.innerHeight, bar = 56, was = geo.kind;
        var kind = mode !== "card" || !lesson || vw < 1000 || vh < 420 ? "" : vw >= 1350 && vh >= 600 ? "row" : "one";
        geo = { kind: kind };
        root.classList.toggle("sb-row", kind === "row");
        root.classList.toggle("sb-one", kind === "one");
        root.classList.toggle("sb-fit", !!kind);
        if (!kind) { ["--st-l", "--st-t", "--st-r", "--st-b", "--stw", "--wl"].forEach(function (v) { root.style.removeProperty(v); }); }
        else {
            var side = kind === "row" ? (vw >= 1540 ? 244 : 172) : 0, ends = 60 + 16 + (side ? side + 16 : 0), doc = page === "doc";
            var wordsW = doc ? 0 : 400 + 28;
            var w = Math.floor(Math.min(doc ? 640 : 1100, vw - 32 - wordsW - 2 * ends)), h = Math.min(doc ? 520 : Math.max(700, Math.round(w * .8)), 860, vh - bar - (doc ? 150 : 48));   /* the shape of a program window */
            if (page === "installer") { w = Math.min(w, 812); h = Math.min(h, Math.round(w / 560 * 482)); w = Math.min(w, Math.round(h / 482 * 560)); }   /* exactly the installer window */
            var left = Math.floor((vw - (w + 2 * ends + wordsW)) / 2);
            geo.side = side; geo.w = w; geo.h = h; geo.l = left + ends; geo.t = bar + (doc ? 60 : 24) + Math.floor((vh - bar - (doc ? 150 : 48) - h) / 2);
            geo.k = side / w; geo.far = w / 2 + 16 + side / 2;
            var set = { "--st-l": geo.l, "--st-t": geo.t, "--st-r": vw - geo.l - w, "--st-b": vh - geo.t - h, "--stw": w / 100, "--wl": geo.l + w + ends + 28 };
            Object.keys(set).forEach(function (v) { root.style.setProperty(v, set[v] + "px"); });
            $("sbArrowPrev").style.left = left + "px";
            $("sbArrowNext").style.left = (geo.l + w + ends - 60) + "px";
        }
        if (!mediaRules) {
            mediaRules = [];
            [].forEach.call(document.styleSheets, function (s) {
                if (/slides\.css/.test(s.href || "")) return;
                try { [].forEach.call(s.cssRules, function (r) { if (r.media && /(max|min)-width/.test(r.media.mediaText)) mediaRules.push([r, r.media.mediaText]); }); } catch (e) {}
            });
        }
        mediaRules.forEach(function (m) {
            var fits = true;
            m[1].replace(/\((max|min)-width:\s*([\d.]+)px\)/g, function (x, a, n) { if (a === "max" ? geo.w > +n : geo.w < +n) fits = false; });
            var want = kind ? (fits ? "all" : "not all") : m[1];
            if (m[0].media.mediaText !== want) m[0].media.mediaText = want;
        });
        if (was !== kind && window.__ebobUpdateAppColumnLayout) window.__ebobUpdateAppColumnLayout();
    }

    function docPic(i) {
        var p = document.createElement("div"), c = cards[i];
        p.className = "sb-pic sb-docpic";
        p.innerHTML = '<div class="sbStepTitle">' + esc(c.title) + '</div><div class="sbStepText">' + c.html + "</div>";
        p.sbScrolls = []; p.sbKey = "doc"; p.sbSize = innerWidth + "x" + innerHeight;
        return p;
    }
    function rowPic(i) { if (i < 0 || i > total) return null; if (page === "doc" && !picOf(i)) pics[i] = docPic(i); return picOf(i); }
    /* the picture of a step stands still: finished effects finished, endless ones stopped */
    function put(c, pic) {
        if (c.pic) c.pic.remove();
        c.pic = pic; c.el.insertBefore(pic, c.veil);
        if (page !== "doc") { var b = getComputedStyle(document.body); ["fontFamily", "fontSize", "lineHeight", "color"].forEach(function (k) { pic.style[k] = b[k]; }); }   /* the program's letters, not the guide's */
        pic.sbScrolls.forEach(function (s) { s[0].scrollTop = s[1]; s[0].scrollLeft = s[2]; });
        pic.getAnimations({ subtree: true }).forEach(function (a) { try { if (a.effect.getComputedTiming().endTime !== Infinity) a.finish(); else { a.currentTime = 0; a.pause(); } } catch (e) {} });
    }
    /* stand one card d places from the middle, gliding there in ms */
    function stand(c, d, ms) {
        var far = Math.abs(d), near = Math.min(far, 1), past = Math.min(Math.max(far - 1, 0), 1);
        [c.el, c.veil, c.name].forEach(function (e) { e.style.transitionDuration = ms + "ms"; });
        c.el.style.transform = "translate3d(" + (Math.sign(d) * geo.far * (near + past * .4)) + "px,0,0) scale(" + (1 + (geo.k - 1) * near) * (1 - past * .15) + ")";
        c.el.style.opacity = Math.max(.002, 1 - past);   /* never quite 0: the browser paints it before it is needed */
        c.el.style.zIndex = 5 - Math.min(4, Math.round(far) * 2);
        c.el.style.pointerEvents = Math.round(far) === 1 ? "auto" : "none";
        c.veil.style.opacity = near;
        c.name.style.opacity = Math.max(0, near * 2 - 1);
    }
    function rowStand(pos, ms) { if (calm()) ms = 0; Object.keys(row).forEach(function (i) { stand(row[i], i - pos, ms); }); }
    function addCard(i, from) {
        var pic = rowPic(i); if (!pic || row[i]) return row[i] || null;
        var el = document.createElement("div"), c = { el: el };
        el.className = "sb-step"; el.setAttribute("data-step", i);
        el.innerHTML = '<div class="veil"></div>';
        c.veil = el.firstChild;
        c.name = document.createElement("div"); c.name.className = "name";
        c.name.innerHTML = "<b>" + (i === total ? "Finish" : "Step " + (i + 1)) + "</b><span></span>";
        c.name.lastChild.textContent = cards[i] ? cards[i].title : "";
        el.appendChild(c.name);
        el.style.cssText = "left:" + geo.l + "px;top:" + geo.t + "px;width:" + geo.w + "px;height:" + geo.h + "px;--k:" + geo.k;
        row[i] = c;
        deck.appendChild(el);
        put(c, pic);
        stand(c, i - from, 0);
        return c;
    }
    function rowRenew(i) { if (geo.kind === "row" && row[i] && picOf(i) && row[i].pic !== picOf(i)) put(row[i], picOf(i)); }
    /* two steps ahead and two behind are ready while nobody sees them; the rest leaves */
    function rowFill() {
        if (geo.kind !== "row" || at < 0) return;
        [at + 1, at - 1, at, at + 2, at - 2].forEach(function (i) {
            if (row[i] || !rowPic(i)) return;
            var d = i - at, c = addCard(i, at);
            if (Math.abs(d) === 1 && !calm()) {   /* needed in sight: it comes out from behind the middle card */
                c.el.style.transform = "translate3d(" + d * geo.far * .4 + "px,0,0) scale(" + geo.k + ")";
                c.el.style.opacity = 0;
                c.el.getBoundingClientRect();
                stand(c, d, TURN);
            }
            if (d === 0 && !turning) c.el.classList.add("mid");
        });
        Object.keys(row).forEach(function (i) { if (Math.abs(i - at) > 2 && !turning) { row[i].el.remove(); delete row[i]; } });
        if (waiting && canGo(at + waiting.dir)) goOn();
    }
    function canGo(to) { return !!rowPic(to) && (!!rowPic(at) || (engAt === at && !turning)); }

    /* pictures take over from the live screen */
    function rowStart() {
        real.clearTimeout(restT); real.clearTimeout(picT); real.clearTimeout(fillT);
        if (turning) return;
        C.hold();
        if (engAt === at && !(fresh && picOf(at))) keep(at, take());
        if (row[at]) rowRenew(at); else addCard(at, at);
        turning = true;
        row[at].el.classList.remove("mid");
        cover.hidden = false;
        root.classList.add("sb-turning");
        row[at].el.getBoundingClientRect();
    }
    function rowWords(from, to) {
        var o = getComputedStyle(cardSlide).opacity, dir = to > from ? 1 : -1;
        words.forEach(function (a) { a.onfinish = null; a.cancel(); }); words = [];
        cardBody.querySelectorAll(".sb-ghost").forEach(function (g) { g.remove(); });
        if (page === "doc" || calm()) { draw(to); drawFoot(to); return; }
        var g = cardSlide.cloneNode(true);
        g.id = ""; g.className = "sb-ghost"; g.setAttribute("aria-hidden", "true"); g.removeAttribute("aria-live");
        g.querySelectorAll("[id]").forEach(function (e) { e.className += " " + e.id; e.removeAttribute("id"); });
        g.style.top = (cardSlide.offsetTop - cardBody.scrollTop) + "px";
        cardBody.appendChild(g);
        draw(to); drawFoot(to);
        var t = { duration: TURN, easing: TURN_EASE, fill: "both" };
        words = [g.animate([{ opacity: o, transform: "none" }, { opacity: 0, transform: "translate3d(" + -dir * 14 + "px,0,0)", offset: .5 }, { opacity: 0, transform: "translate3d(" + -dir * 28 + "px,0,0)" }], t),
            cardSlide.animate([{ opacity: 0, transform: "translate3d(" + dir * 28 + "px,0,0)" }, { opacity: 0, transform: "translate3d(" + dir * 14 + "px,0,0)", offset: .5 }, { opacity: 1, transform: "none" }], t)];
        words[1].onfinish = function () { g.remove(); words.forEach(function (a) { a.cancel(); }); words = []; };
    }
    function rowTo(to) {
        var from = at;
        rowStart();
        if (!row[to]) addCard(to, from);
        row[to].el.getBoundingClientRect();
        at = to;
        rowWords(from, to);
        rowStand(at, TURN);
        /* the card after next: once the row stands still; when clicking fast, right away */
        var hurry = real.now() - lastGo < TURN * 1.6; lastGo = real.now();
        if (hurry) fillT = real.setTimeout(rowFill, 50);
        rowRestSoon();
    }
    function rowRestSoon() { real.clearTimeout(restT); restT = real.setTimeout(rowRest, calm() ? 0 : TURN + 30); }
    /* the row stands still: the live screen does its steps under the picture, one at a time, and takes the middle */
    var tries = 0, waits = 0;
    function rowRest() {
        if (slide || !turning) return;
        if (engAt !== at) {
            var over = engAt > at; if (over) tries++;
            var ok = tries < 3 && work(function () { return toward(at); });
            if (ok && engAt !== at) { waits = 0; restT = real.setTimeout(rowRest, 0); return; }
            if (engAt < at && tries < 3 && waits++ < 10) { restT = real.setTimeout(rowRest, 250); return; }   /* still loading something: the picture stays a moment longer */
            if (engAt !== at) { at = engAt; draw(at); drawFoot(at); rowStand(at, TURN); }   /* the card follows the screen */
        }
        tries = 0; waits = 0;
        endEffects();
        turning = false;
        root.classList.remove("sb-turning");
        cover.hidden = true;
        Object.keys(row).forEach(function (i) { row[i].el.classList.toggle("mid", +i === at); });
        C.resume();
        rowFill();
        pictureSoon();
    }
    function rowGo(dir) {
        if (!engine || at < 0) return;
        if (slide) finishSlide();
        var to = at + dir;
        if (waiting) { if (waiting.dir === dir) waiting.more++; else stopWaiting(); return; }
        if (to < 0 || to > total) { nudge(-dir); return; }
        if (!canGo(to)) { waiting = { dir: dir, more: 0, t: real.setTimeout(goOn, 6000) }; if (!scout) startScout(); return; }
        rowTo(to);
    }
    function stopWaiting() { if (waiting) real.clearTimeout(waiting.t); waiting = null; }
    /* the awaited card is ready; or it took too long and the live screen goes on without it */
    function goOn() {
        var w = waiting; stopWaiting(); if (!w) return;
        var to = at + w.dir;
        if (canGo(to)) rowTo(to);
        else if (!turning && to >= 0 && to <= total) { goTo(to); endEffects(); if (engAt === to) { at = to; draw(at); drawFoot(at); rowStand(at, 0); rowFill(); pictureSoon(); } }
        for (var i = 0; i < w.more; i++) rowGo(w.dir);
    }
    /* someone did the step on the live screen itself */
    function rowFollow(from, to) {
        if (!rowPic(from) || !rowPic(to)) { at = to; draw(to); drawFoot(to); rowStand(at, 0); rowFill(); pictureSoon(); return; }
        if (!turning) {
            if (!row[from]) addCard(from, from);
            real.clearTimeout(picT);
            turning = true; row[from].el.classList.remove("mid"); cover.hidden = false; root.classList.add("sb-turning");
        }
        if (!row[to]) addCard(to, from);
        row[from].el.getBoundingClientRect();
        at = to;
        rowWords(from, to); rowStand(at, TURN); rowRestSoon();
    }
    function rowGrab(dir) {
        var to = at + dir;
        if (to < 0 || to > total || !canGo(to)) return false;
        rowStart();
        if (!row[to]) addCard(to, at);
        slide = { row: true, dir: dir, p: 0, w: geo.far };
        return true;
    }
    deck.addEventListener("click", function (e) {
        var s = e.target.closest(".sb-step"); if (!s) return;
        var d = s.getAttribute("data-step") - at;
        if (d > 0) forward(); else if (d < 0) back();
    });

    /* a new window size, or another layout: everything afresh */
    function rowReset() {
        real.clearTimeout(restT); real.clearTimeout(fillT); real.clearTimeout(scoutT); stopWaiting();
        if (scout) { scout.remove(); scout = null; }
        Object.keys(row).forEach(function (i) { row[i].el.remove(); }); row = {};
        if (turning) { turning = false; root.classList.remove("sb-turning"); if (engAt !== at) goTo(at); cover.hidden = true; C.resume(); }
        if (geo.kind !== "row" || PEEK) return;
        if (page === "doc") { rowFill(); return; }
        scoutT = real.setTimeout(startScout, 250);
    }
    function startScout() {
        if (scout || geo.kind !== "row" || PEEK || page === "doc") return;
        var f = scout = document.createElement("iframe"), next = 0, waited = 0, fails = 0;
        f.id = "sbScout"; f.tabIndex = -1; f.setAttribute("aria-hidden", "true"); f.title = "";
        var u = new URL(location.href); u.searchParams.set("peek", "1"); if (lesson.scenario) u.searchParams.set("fresh", "1");
        f.src = u.href;
        document.body.appendChild(f);
        function look() {
            if (scout !== f) return;
            var w = f.contentWindow, S = null;
            try { S = w && w.EbobSlides && w.EbobSlides.peek; } catch (e) {}
            if (!S || !S.ready) { if ((waited += 60) < 40000) scoutT = real.setTimeout(look, 60); return; }
            /* the cards in sight come first; the rest when nothing moves */
            if (turning && next > at + 2) { scoutT = real.setTimeout(look, 60); return; }
            /* a step can fail while something is still loading: try again before giving up */
            if (S.at() < next && !S.step() && S.at() < next) {
                if (fails++ < 12) { scoutT = real.setTimeout(look, 300); return; } console.warn("The scout stopped before step " + (next + 1)); f.remove(); return; }
            next = S.at(); fails = 0;
            var mine = next === at && !turning && picOf(at);
            if (!mine) { pics[next] = take(w.document); }
            if (w.EbobSlides.card(next)) cards[next] = cards[next] || w.EbobSlides.card(next);
            if (Math.abs(next - at) <= 2) { if (row[next] && !mine && next !== at) rowRenew(next); rowFill(); }
            if (next >= total) { f.remove(); scout = null; return; }
            next++;
            scoutT = real.setTimeout(look, next <= at + 2 || waiting ? 0 : 40);
        }
        look();
    }
    measure();

    /* arrow keys, also while a number box has focus: in a lesson they mean Next and Back */
    window.addEventListener("keydown", function (e) {
        if (mode !== "card" || !engine || e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return;
        if (e.key !== "ArrowRight" && e.key !== "ArrowLeft") return;
        var t = e.target;
        if (t && t.closest && t.closest(".sg-dlg, .eg-panel, .eg-pic-menu, .eg-pic-dlg")) return;
        e.preventDefault(); e.stopPropagation(); e.stopImmediatePropagation();
        if (e.key === "ArrowRight") forward(); else back();
    }, true);

    /* the part of the screen the practice window may use (CSS pixels) */
    function stage() {
        if (geo.kind) return { l: geo.l, t: geo.t, w: geo.w, h: geo.h };
        var bar = $("sbBar").getBoundingClientRect(), side = $("sbSide").getBoundingClientRect();
        var w = window.innerWidth, h = window.innerHeight, beside = side.left > 4 && side.top <= bar.bottom + 1;
        return { l: 0, t: bar.bottom, w: beside ? side.left : w, h: (beside ? h : side.top) - bar.bottom };
    }

    /* ---------------- for the engines ---------------- */
    window.EbobSlides = {
        on: true,
        page: page,
        start: function (eng) {
            engine = eng; total = eng.total;
            $("sbGuideTitle").textContent = eng.title;
            document.title = eng.title + " | BinMaster guide";
            /* open on the first card at once instead of sitting through the program's own start-up */
            var list = LS.lessons, nx = null;
            for (var k = list.indexOf(lesson) + 1; k > 0 && k < list.length && !nx; k++) if (list[k].steps || list[k].scenario || list[k].doc) nx = list[k];
            lastCard({ outro: lesson && lesson.outro, next: nx ? { title: nx.title, href: hrefOf(nx) } : null, again: lesson ? hrefOf(lesson) : "" });
            if (page === "doc") lesson.doc.forEach(function (d, i) { cards[i] = { title: d.title, html: cardHtml(d.html) }; });
            measure();
            whenLoaded(function () {
                if (at < 0) {   /* otherwise the lesson was ready before us and its first card is already up */
                    working = true;
                    try { C.run(function () { for (var ms = 0; ms < 20000 && engAt < 0; ms += 250) C.pass(250); if (engAt >= 0) C.pass(600); }); }
                    catch (err) { console.error("Lesson start failed", err); }
                    working = false;
                    endEffects();
                    if (engAt >= 0) arrived(engAt);
                }
                loadDrawings(function () { if (PEEK) { C.hold(); peek.ready = true; } });
                if (!PEEK) rowReset();
            });
        },
        show: show, wait: wait, hint: hint, finish: finish,
        busy: function () { return !!slide || !!topPic || working || turning || !!waiting; },
        card: function (i) { return cards[i] || null; },
        picture: function (i) { return pics[i] || null; },
        peek: peek, kind: function () { return geo.kind; }, pictures: function () { return Object.keys(pics).length; },
        at: function () { return at === total ? -1 : at; },
        ended: function () { return total > 0 && at === total; },
        hrefOf: hrefOf,
        stage: stage
    };
})();
