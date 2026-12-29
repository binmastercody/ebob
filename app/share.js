/* Share a guide. Every lesson has a guide link (the online lesson) and a PDF link (pdf/lessons/<id>.pdf,
   built by tools/build-pdfs.mjs). The same buttons appear in the menu box, the full lesson list, the
   lesson top bar and the "Share a guide" list: Copy guide link, Copy PDF link, and More (copy both,
   open, download or email the PDF). Copying is one click: the button says Copied, nothing pops up.
   Any element with data-sharelist opens the PDF guides list: one Open button per guide, which opens the PDF
   and copies its link in the same click. */
(function () {
    "use strict";
    var LS = window.EbobLessons;
    if (!LS) return;
    var SITE = "https://binmastercody.github.io/ebob/";
    var qs = new URLSearchParams(location.search);
    if (qs.get("pdf") === "1") return;

    /* The five choices of the "What would you like to do?" box. Lesson numbers (2.1, 2.2 ...) come from this
       order, so add new lessons at the end of a list. */
    var CHOICES = [
        { id: "install", title: "Install, upgrade or back up", blurb: "Put Binventory on a PC, upgrade it, or save a backup.",
          ids: ["plan", "install", "network-install", "install-import", "upgrade", "export", "install-site", "install-external-sql"] },
        { id: "site", title: "Set up my site", blurb: "A quick tour, sensor networks, vessels and users.",
          ids: ["tour", "system-setup", "site-setup", "sensor-network", "add-vessel", "more-vessels", "measure", "users", "vessel-shape", "vessel-contents"],
          pdf: { id: "vessel-book", href: "pdf/Binventory1.0-Vessel-Configuration.pdf", title: "Binventory 1.0 Vessel Configuration (PDF)", blurb: "Print or email it: every click for the size, shape and density of a vessel." } },
        { id: "alerts", title: "Set up alarms and email", blurb: "Get an email when a level is high or low.",
          ids: ["level-alarms", "email-setup", "contacts", "email-alerts"] },
        { id: "readings", title: "Readings and reports", blurb: "Schedules, groups, history and inventory reports.",
          ids: ["vessel-details", "groups", "schedules", "temporary-group", "inventory-report", "history-report", "site-status-report"] },
        { id: "trouble", title: "Fix a problem", blurb: "Step-by-step fixes for common problems.",
          ids: ["ts-comm-error", "ts-readings-wrong", "ts-no-schedule", "ts-no-email", "ts-pending-unknown", "ts-db-read-only", "ts-installer"] }
    ];
    var ICON = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 12v7a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-7"/><path d="M8 8l4-4 4 4"/><path d="M12 4v12"/></svg>';
    function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
    function hrefOf(l) {
        return l.page === "installer" ? "installer.html?lesson=" + l.id
            : l.kind === "doc" ? "doc.html?lesson=" + l.id
            : l.scenario ? "emulator.html?tutorial=" + l.scenario + "&fresh=1"
            : "emulator.html?tutorial=free-mode&lesson=" + l.id;
    }
    /* links are always the public site's, so they work for a customer even when copied from a local copy */
    function url(href) { return location.protocol === "https:" ? new URL(href, location.href).href : SITE + href; }

    var ITEMS = {}, GROUPS = [];
    CHOICES.forEach(function (c, i) {
        var g = { num: i + 1, title: c.title, items: [] };
        c.ids.forEach(function (id, k) {
            var l = LS.byId(id); if (!l) return;
            g.items.push(ITEMS[id] = { id: id, num: g.num + "." + (k + 1), title: l.title, desc: l.desc || "", guide: hrefOf(l), pdf: "pdf/lessons/" + id + ".pdf" });
        });
        if (c.pdf) g.items.push(ITEMS[c.pdf.id] = { id: c.pdf.id, num: "PDF", title: c.pdf.title, desc: c.pdf.blurb, guide: null, pdf: c.pdf.href });
        GROUPS.push(g);
    });
    function pdfName(it) { return (/^Binventory 1/.test(it.title) ? it.title.replace(/ \(PDF\)$/, "") : "Binventory 1.0 - " + it.title).replace(/[\\\/:*?"<>|]+/g, " ").replace(/\s+/g, " ").trim() + ".pdf"; }
    function linkLines(it) { return (it.guide ? ["Online guide: " + url(it.guide)] : []).concat("PDF guide: " + url(it.pdf)); }
    function textFor(it, what) {
        return what === "guide" ? url(it.guide) : what === "pdf" ? url(it.pdf) : [it.title].concat(linkLines(it)).join("\r\n");
    }
    /* no instructions in the email: the cursor lands on the empty first line, then the links */
    function mailtoUrl(it) {
        return "mailto:?subject=" + encodeURIComponent("Binventory guide: " + it.title) + "&body=" + encodeURIComponent(["", "", it.title].concat(linkLines(it)).join("\r\n"));
    }

    /* ---------- the buttons ---------- */
    function btn(it, what, label) {
        return '<button type="button" class="sg-btn" data-sg="' + what + '" data-sg-id="' + it.id + '" aria-label="' + esc(label + ": " + it.title) + '">' + label + "</button>";
    }
    function actions(id, opts) {
        var it = ITEMS[id]; if (!it) return "";
        opts = opts || {};
        return '<span class="sg-acts">' + (it.guide ? btn(it, "guide", "Copy guide link") : "") + btn(it, "pdf", "Copy PDF link") +
            (opts.both && it.guide ? btn(it, "both", "Copy both") : "") +
            '<button type="button" class="sg-btn sg-btn--more" data-share="' + it.id + '" aria-haspopup="menu" aria-expanded="false" aria-label="' + esc("More ways to share: " + it.title) + '">' +
            (opts.bar ? '<span class="sg-wide">More</span><span class="sg-narrow">Share</span>' : "More") + "</button></span>";
    }

    /* ---------- copy ---------- */
    var live = null;
    function say(t) {
        if (!live) { live = document.createElement("div"); live.className = "eg-ui eg-sr-only"; live.setAttribute("role", "status"); document.body.appendChild(live); }
        live.textContent = ""; setTimeout(function () { live.textContent = t; }, 30);
    }
    function copyText(text, now) {
        function legacy() {
            return new Promise(function (ok, fail) {
                var was = document.activeElement, ta = document.createElement("textarea");
                ta.value = text; ta.setAttribute("readonly", ""); ta.style.position = "fixed"; ta.style.opacity = "0";
                document.body.appendChild(ta); ta.select();
                var r = false; try { r = document.execCommand("copy"); } catch (e) {}
                ta.remove(); if (was && was.focus) was.focus({ preventScroll: true });
                r ? ok() : fail();
            });
        }
        if (now) return legacy().catch(function () { return navigator.clipboard.writeText(text); });
        if (navigator.clipboard && window.isSecureContext) return navigator.clipboard.writeText(text).catch(legacy);
        return legacy();
    }
    function copyFrom(b, text, now) {
        copyText(text, now).then(function () {
            if (b.__label == null) { b.__label = b.innerHTML; b.style.minWidth = b.offsetWidth + "px"; } /* keep the button the same width */
            b.classList.add("is-copied"); b.textContent = "Copied"; say(now ? "PDF opened, link copied" : "Copied");
            clearTimeout(b.__t);
            b.__t = setTimeout(function () { b.classList.remove("is-copied"); b.innerHTML = b.__label; b.style.minWidth = ""; b.__label = null; }, 1800);
        }, function () { if (!now) window.prompt("Copy this:", text.replace(/\r\n/g, "  ")); });
    }

    /* ---------- open, download, email ---------- */
    function clickLink(href, extra) {
        var a = document.createElement("a");
        a.className = "eg-ui"; a.href = href;
        if (extra) for (var k in extra) a.setAttribute(k, extra[k]);
        a.style.cssText = "position:fixed;left:-9999px;top:0;width:1px;height:1px;";
        document.body.appendChild(a); a.click();
        setTimeout(function () { a.remove(); }, 1000);
    }
    function download(it) { clickLink(it.pdf, { download: pdfName(it) }); }
    var opener = null, dlg = null, menu = null;
    function closeDlg() {
        if (dlg) dlg.remove();
        dlg = null;
        if (opener) { try { opener.focus(); } catch (e) {} }
    }
    function showDialog(text, it) {
        if (dlg) dlg.remove();
        dlg = document.createElement("div");
        dlg.className = "eg-ui eg-pic-dlg";
        dlg.innerHTML = '<div class="eg-pic-card" role="dialog" aria-modal="true" aria-labelledby="egPicDlgTitle">' +
            '<h2 id="egPicDlgTitle" class="eg-pic-dlg-title">PDF guide</h2>' +
            '<p class="eg-pic-status" role="status"></p>' +
            '<div class="eg-pic-actions"><button type="button" class="eg-btn eg-pic-save">Save PDF again</button>' +
            '<button type="button" class="eg-btn eg-btn--ghost eg-pic-cancel">OK</button></div></div>';
        dlg.querySelector(".eg-pic-status").textContent = text;
        document.body.appendChild(dlg);
        var save = dlg.querySelector(".eg-pic-save"), ok = dlg.querySelector(".eg-pic-cancel");
        save.addEventListener("click", function () { download(it); });
        ok.addEventListener("click", closeDlg);
        dlg.querySelector(".eg-pic-card").addEventListener("keydown", function (e) {
            if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); closeDlg(); return; }
            if (e.key !== "Tab") return;
            e.preventDefault();
            (document.activeElement === ok ? save : ok).focus();
        });
        setTimeout(function () { ok.focus(); }, 0);
    }
    function run(act, id, from) {
        var it = ITEMS[id];
        closeMenu();
        if (!it) return;
        if (act === "guide" || act === "pdf" || act === "both") { try { from.focus(); } catch (e) {} copyFrom(from, textFor(it, act)); return; }
        if (act === "openpdf") {
            /* copy first: once the PDF's tab is in front, the browser no longer lets this page copy */
            try { from.focus({ preventScroll: true }); } catch (e) {}
            copyFrom(from, url(it.pdf), true);
            window.open(it.pdf, "_blank", "noopener");
            return;
        }
        if (act === "open") { window.open(it.pdf, "_blank", "noopener"); return; }
        download(it);
        if (act === "download") { showDialog("Done. The PDF guide “" + pdfName(it) + "” is in your Downloads folder.", it); return; }
        setTimeout(function () { clickLink(mailtoUrl(it)); }, 300);
        showDialog("Done. Your email opens now. The PDF guide “" + pdfName(it) + "” is in your Downloads folder: drag it into the email, or click Attach and pick it.", it);
    }

    /* ---------- More menu ---------- */
    function closeMenu() {
        if (menu) { menu.remove(); menu = null; }
        document.querySelectorAll("[data-share][aria-expanded=true]").forEach(function (b) { b.setAttribute("aria-expanded", "false"); });
    }
    function openMenu(b) {
        closeMenu();
        var id = b.getAttribute("data-share"), it = ITEMS[id]; if (!it) return;
        opener = b;
        b.setAttribute("aria-expanded", "true");
        menu = document.createElement("div");
        menu.id = "egPicMenu";
        menu.className = "eg-ui eg-pic-menu";
        menu.setAttribute("role", "menu");
        menu.setAttribute("aria-label", "Share: " + it.title);
        /* on a narrow top bar the copy buttons are hidden, so they go in the menu */
        var sib = b.parentNode.querySelector("[data-sg]"), hidden = sib && sib.offsetWidth === 0;
        var list = (hidden ? [["guide", "Copy guide link"], ["pdf", "Copy PDF link"]] : []).concat(
            it.guide ? [["both", "Copy both links"]] : [], [["open", "Open PDF"], ["download", "Download PDF"], ["email", "Email PDF"]]);
        menu.innerHTML = list.map(function (x) { return '<button type="button" class="eg-pic-item" role="menuitem" data-act="' + x[0] + '">' + x[1] + "</button>"; }).join("");
        document.body.appendChild(menu);
        var r = b.getBoundingClientRect(), mw = menu.offsetWidth, mh = menu.offsetHeight;
        menu.style.left = Math.max(8, Math.min(window.innerWidth - mw - 8, r.right - mw)) + "px";
        var top = r.bottom + 6;
        if (top + mh > window.innerHeight - 8) top = Math.max(8, r.top - mh - 6);
        menu.style.top = top + "px";
        var items = Array.prototype.slice.call(menu.querySelectorAll("[role=menuitem]"));
        items[0].focus();
        menu.addEventListener("click", function (e) {
            var m = e.target.closest("[data-act]");
            if (m) run(m.getAttribute("data-act"), id, b);
        });
        menu.addEventListener("keydown", function (e) {
            var i = items.indexOf(document.activeElement);
            if (e.key === "ArrowDown") { e.preventDefault(); items[(i + 1) % items.length].focus(); }
            else if (e.key === "ArrowUp") { e.preventDefault(); items[(i - 1 + items.length) % items.length].focus(); }
            else if (e.key === "Home") { e.preventDefault(); items[0].focus(); }
            else if (e.key === "End") { e.preventDefault(); items[items.length - 1].focus(); }
            else if (e.key === "Tab") { closeMenu(); try { b.focus(); } catch (x) {} }
            else if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); closeMenu(); try { b.focus(); } catch (x) {} }
        });
    }

    /* ---------- Share a guide: every guide in one searchable list ---------- */
    var sg = null, sgOpener = null;
    function search(q) {
        var words = q.toLowerCase().split(/\s+/).filter(Boolean), n = 0;
        var html = GROUPS.map(function (g) {
            var hits = g.items.filter(function (it) {
                var hay = (it.num + " " + it.title + " " + it.desc + " " + g.title + " " + it.id).toLowerCase();
                return words.every(function (w) { return hay.indexOf(w) >= 0; });
            });
            n += hits.length;
            return hits.length ? '<h3 class="sg-group">' + esc(g.title) + '</h3><ul class="sg-rows">' + hits.map(function (it) {
                return '<li class="sg-row"><span class="sg-name">' + esc(it.title.replace(/ \(PDF\)$/, "")) + "</span>" + btn(it, "openpdf", "Open") + "</li>";
            }).join("") + "</ul>" : "";
        }).join("");
        return { n: n, html: html || '<p class="sg-none">No guides match. Try vessel, alarm, email, report or install.</p>' };
    }
    function closeList() {
        closeMenu();
        if (sg) sg.remove();
        sg = null;
        if (sgOpener) { try { sgOpener.focus({ preventScroll: true }); } catch (e) {} }
    }
    function openList(from) {
        if (sg) return;
        sgOpener = from || null;
        sg = document.createElement("div");
        sg.className = "eg-ui sg-dlg";
        sg.innerHTML = '<div class="sg-card" role="dialog" aria-modal="true" aria-labelledby="sgTitle">' +
            '<div class="sg-head"><div class="sg-title-row"><h2 class="sg-title" id="sgTitle">PDF guides</h2><button type="button" class="sg-btn sg-close" aria-label="Close">&#10005;</button></div>' +
            '<p class="sg-hint">Open also copies the link, ready to paste.</p>' +
            '<input type="search" class="sg-search" aria-label="Search guides" placeholder="Search" autocomplete="off"></div>' +
            '<div class="sg-list" tabindex="-1"></div></div>';
        document.body.appendChild(sg);
        var inp = sg.querySelector(".sg-search"), list = sg.querySelector(".sg-list");
        function draw() { closeMenu(); var s = search(inp.value); list.innerHTML = s.html; list.scrollTop = 0; return s.n; }
        inp.addEventListener("input", function () { var n = draw(); say(n + (n === 1 ? " guide" : " guides")); });
        list.addEventListener("scroll", closeMenu);
        sg.querySelector(".sg-close").addEventListener("click", closeList);
        sg.addEventListener("mousedown", function (e) { if (e.target === sg) closeList(); });
        sg.addEventListener("keydown", function (e) {
            e.stopPropagation(); /* typing here must not reach the practice screen */
            if (e.key === "Escape") { e.preventDefault(); if (menu) closeMenu(); else if (inp.value && document.activeElement === inp) { inp.value = ""; draw(); } else closeList(); return; }
            if (e.key !== "Tab") return;
            var f = Array.prototype.slice.call(sg.querySelectorAll("button, input")), a = document.activeElement;
            if (e.shiftKey && a === f[0]) { e.preventDefault(); f[f.length - 1].focus(); }
            else if (!e.shiftKey && a === f[f.length - 1]) { e.preventDefault(); f[0].focus(); }
        });
        draw();
        if (!matchMedia("(hover: none)").matches) setTimeout(function () { inp.focus(); }, 0); else sg.querySelector(".sg-close").focus();   /* no keyboard popping up on phones */
    }

    /* ---------- lesson top bar ---------- */
    function currentLesson() {
        if (qs.get("lesson")) return LS.byId(qs.get("lesson"));
        var sc = qs.get("tutorial");
        if (sc && sc !== "free-mode") for (var i = 0; i < LS.lessons.length; i++) if (LS.lessons[i].scenario === sc) return LS.lessons[i];
        return null;
    }
    function addTopButtons() {
        var lesson = currentLesson();
        if (!lesson || document.documentElement.classList.contains("eg-home") || document.documentElement.classList.contains("sb-on")) return;
        var bar = document.querySelector(".eg-toolbar");
        if (!bar) { setTimeout(addTopButtons, 60); return; }
        if (bar.querySelector(".sg-acts")) return;
        bar.insertAdjacentHTML("afterbegin", actions(lesson.id, { bar: true }));
        fitTop(bar);
        window.addEventListener("resize", function () { fitTop(bar); });
        if (window.EbobDisplay && window.EbobDisplay.onChange) window.EbobDisplay.onChange(function () { setTimeout(function () { fitTop(bar); }, 0); });
        if (document.fonts && document.fonts.ready) document.fonts.ready.then(function () { fitTop(bar); });
        window.addEventListener("load", function () { fitTop(bar); });
    }
    /* when the lesson title needs the room, the copy buttons fold into one Share button */
    function fitTop(bar) {
        var acts = bar.querySelector(".sg-acts"), title = document.querySelector(".eg-top-title"), top = document.querySelector(".eg-topbar");
        if (!acts || !title || !top) return;
        var name = title.querySelector(".eg-top-name") || title, home = top.querySelector(".eg-home");
        acts.classList.remove("sg-tight");
        var was = name.style.cssText; name.style.cssText += ";white-space:nowrap;display:inline-block;width:max-content;max-width:none";
        var need = name.getBoundingClientRect().width; name.style.cssText = was;
        function room() { return bar.getBoundingClientRect().left - (home ? home.getBoundingClientRect().right : 0) - 72; }
        if (room() < need || bar.getBoundingClientRect().right > document.documentElement.clientWidth + 1) acts.classList.add("sg-tight");
        /* reading lessons: the toolbar floats over the bar, so keep the title clear of it */
        if (top.classList.contains("eg-doc-top")) top.style.paddingRight = Math.ceil(window.innerWidth - bar.getBoundingClientRect().left + 12) + "px";
    }

    document.addEventListener("click", function (e) {
        var t = e.target; if (!t.closest) return;
        var c = t.closest("[data-sg]"), x = t.closest("[data-copy-text]"), m = t.closest("[data-share]"), l = t.closest("[data-sharelist]");
        if (c) { e.preventDefault(); run(c.getAttribute("data-sg"), c.getAttribute("data-sg-id"), c); return; }
        if (x) { e.preventDefault(); copyFrom(x, x.getAttribute("data-copy-text")); return; }
        if (m) { e.preventDefault(); if (menu && opener === m) closeMenu(); else openMenu(m); return; }
        if (menu && !t.closest("#egPicMenu")) closeMenu();
        if (l) { e.preventDefault(); openList(l); }
    });
    document.addEventListener("keydown", function (e) {
        if (e.key === "Escape" && menu) { closeMenu(); if (opener) try { opener.focus(); } catch (err) {} }
    });
    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", addTopButtons);
    else addTopButtons();

    window.EbobShare = { CHOICES: CHOICES, ITEMS: ITEMS, ICON: ICON, url: url, actions: actions, textFor: textFor, pdfName: pdfName, mailtoUrl: mailtoUrl, openList: openList };
})();
