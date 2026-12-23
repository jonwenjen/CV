/* Robin Chung - career site renderer.
 * Renders window.RESUME (data/resume.js, generated from data/resume.json).
 * No dependencies, no fetch: works from file:// and GitHub Pages.
 * All data is inserted with textContent / createElement (never innerHTML with data).
 */
(function () {
  "use strict";

  var R = window.RESUME;

  var FILES = {
    senior: "downloads/Robin_Chung_Resume_Senior_PE_TE.docx",
    data: "downloads/Robin_Chung_Resume_Data_Automation.docx",
    quality: "downloads/Robin_Chung_Resume_Manufacturing_Quality.docx",
    deck: "downloads/Robin_Chung_Career_Introduction.pptx"
  };
  var JOB_HIGHLIGHTS_OPEN = 7;
  // Phones start with less open; everything stays one tap away.
  var NARROW = window.matchMedia("(max-width: 719px)").matches;
  var CASES_OPEN = NARROW ? 1 : window.matchMedia("(max-width: 960px)").matches ? 2 : 3;
  var EVIDENCE_OPEN = NARROW ? 1 : 2;

  /* ---------------- helpers ---------------- */

  function $(sel, root) { return (root || document).querySelector(sel); }
  function $all(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }

  // el("div", {class: "x", text: "hi"}, [children])
  function el(tag, attrs, children) {
    var node = document.createElement(tag);
    if (attrs) {
      Object.keys(attrs).forEach(function (k) {
        var v = attrs[k];
        if (v === null || v === undefined || v === false) return;
        if (k === "text") node.textContent = String(v).replace(/ASE-KH/g, "ASE-\u2060KH"); // keep the name on one line
        else if (k === "class") node.className = v;
        else if (k === "hidden") node.hidden = !!v;
        else node.setAttribute(k, v === true ? "" : String(v));
      });
    }
    appendAll(node, children);
    return node;
  }

  function appendAll(node, children) {
    if (children === null || children === undefined) return node;
    if (!Array.isArray(children)) children = [children];
    children.forEach(function (c) {
      if (c === null || c === undefined || c === false) return;
      node.appendChild(typeof c === "string" ? document.createTextNode(c) : c);
    });
    return node;
  }

  function clear(node) { while (node && node.firstChild) node.removeChild(node.firstChild); return node; }

  function isNonEmpty(s) { return typeof s === "string" && s.trim() !== ""; }

  var SVG_NS = "http://www.w3.org/2000/svg";
  var ICONS = {
    download: [["path", { d: "M12 4v11M7 10l5 5 5-5M5 20h14" }]],
    copy: [["rect", { x: 9, y: 9, width: 11, height: 11, rx: 2 }], ["path", { d: "M5 15V5a1 1 0 0 1 1-1h9" }]],
    cap: [["path", { d: "M2 9l10-5 10 5-10 5z" }], ["path", { d: "M6 11v5c3 2.5 9 2.5 12 0v-5" }]]
  };

  function icon(name) {
    var svg = document.createElementNS(SVG_NS, "svg");
    svg.setAttribute("viewBox", "0 0 24 24");
    svg.setAttribute("fill", "none");
    svg.setAttribute("stroke", "currentColor");
    svg.setAttribute("stroke-width", "2");
    svg.setAttribute("stroke-linecap", "round");
    svg.setAttribute("stroke-linejoin", "round");
    svg.setAttribute("aria-hidden", "true");
    svg.setAttribute("focusable", "false");
    (ICONS[name] || []).forEach(function (spec) {
      var child = document.createElementNS(SVG_NS, spec[0]);
      Object.keys(spec[1]).forEach(function (k) { child.setAttribute(k, spec[1][k]); });
      svg.appendChild(child);
    });
    return svg;
  }

  // Append text to node, wrapping case-insensitive matches of `query` in <mark>.
  function appendHighlighted(node, text, query) {
    text = String(text);
    if (!query) { node.appendChild(document.createTextNode(text)); return node; }
    var lower = text.toLowerCase();
    var q = query.toLowerCase();
    var pos = 0;
    var idx = lower.indexOf(q, pos);
    while (idx !== -1) {
      if (idx > pos) node.appendChild(document.createTextNode(text.slice(pos, idx)));
      node.appendChild(el("mark", { text: text.slice(idx, idx + q.length) }));
      pos = idx + q.length;
      idx = lower.indexOf(q, pos);
    }
    if (pos < text.length) node.appendChild(document.createTextNode(text.slice(pos)));
    return node;
  }

  function list(items, cls) {
    return el("ul", { class: cls || "dot-list" }, (items || []).map(function (t) { return el("li", { text: t }); }));
  }

  // Collapsible block built on native <details>, so it works by keyboard and touch.
  function fold(summary, content, attrs) {
    var a = { class: "fold" };
    Object.keys(attrs || {}).forEach(function (k) { a[k] = attrs[k]; });
    return el("details", a, [el("summary", null, summary), el("div", { class: "fold-body" }, content)]);
  }

  /* ---------------- results ---------------- */

  function renderImpact() {
    var wrap = $("#impact-grid"), grid, theme;
    R.impact.forEach(function (it) {
      if (it.theme !== theme) {
        theme = it.theme;
        grid = el("div", { class: "impact-grid" });
        wrap.appendChild(el("section", { class: "impact-theme" }, [el("h3", { text: theme }), grid]));
      }
      grid.appendChild(el("article", { class: "impact-card" }, [
        el("span", { class: "impact-metric", text: it.metric }),
        el("h4", { class: "impact-label", text: it.label }),
        el("p", { class: "impact-detail", text: it.detail })
      ]));
    });
  }

  /* ---------------- real cases ---------------- */

  function caseCard(c) {
    function row(label, text, cls) {
      if (!isNonEmpty(text)) return null;
      return el("div", { class: "case-row" + (cls ? " " + cls : "") }, [el("dt", { text: label }), el("dd", { text: text })]);
    }
    return el("article", { class: "card case-card" }, [
      el("p", { class: "case-meta" }, [
        c.tag ? el("span", { class: "case-tag" + (c.tag === "AI" ? " is-ai" : ""), text: c.tag }) : null,
        el("span", { text: c.year })
      ]),
      el("h4", { text: c.title }),
      el("dl", { class: "case-rows" }, [
        row("Problem", c.situation),
        row("What I did", c.action),
        row("Result", c.result, "result")
      ])
    ]);
  }

  // Every topic is on the page: the first cases in full, the others behind one fold.
  function renderCases() {
    var links = $("#case-topics"), wrap = $("#case-list"), total = 0;
    R.leadership.forEach(function (p, i) {
      var id = "cases-" + (i + 1);
      var rest = p.cases.slice(CASES_OPEN);
      total += p.cases.length;
      links.appendChild(el("li", null, el("a", { href: "#" + id }, [p.pillar, el("span", { class: "topic-count", text: String(p.cases.length) })])));
      wrap.appendChild(el("section", { class: "case-topic", id: id, "aria-labelledby": id + "-title" }, [
        el("h3", { id: id + "-title", text: p.pillar }),
        el("p", { class: "topic-intro", text: p.intro }),
        el("div", { class: "grid-3" }, p.cases.slice(0, CASES_OPEN).map(caseCard)),
        rest.length ? fold("Show " + rest.length + " more " + p.pillar + " cases", el("div", { class: "grid-3" }, rest.map(caseCard)), { class: "fold fold-inline" }) : null
      ]));
    });
    $("#case-intro").textContent = total + " cases in " + R.leadership.length + " topics, each with what I did and the year.";
  }

  /* ---------------- strengths ---------------- */

  function renderEdge() {
    function evidence(items) {
      return el("ul", { class: "edge-evidence" }, items.map(function (x) {
        return el("li", null, [el("span", { class: "edge-year", text: x.year }), el("span", { text: x.text })]);
      }));
    }
    R.differentiators.forEach(function (d) {
      var open = d.feature ? d.evidence.length : EVIDENCE_OPEN;
      var rest = d.evidence.slice(open);
      $(d.feature ? "#edge-feature" : "#edge-grid").appendChild(el("article", { class: "card edge-card" + (d.feature ? " is-feature" : "") }, [
        d.feature ? el("p", { class: "edge-metric" }, [el("strong", { text: d.metric }), " " + d.metricLabel]) : null,
        el("h3", { text: d.title }),
        el("p", { class: "edge-approach", text: d.approach }),
        evidence(d.evidence.slice(0, open)),
        rest.length ? fold(rest.length === 1 ? "1 more example" : rest.length + " more examples", evidence(rest), { class: "fold fold-inline" }) : null
      ]));
    });
  }

  /* ---------------- evidence tables ---------------- */

  // Real table on wide screens; CSS turns each row into a small block on phones (labels from data-label).
  function table(labelledby, heads, rows) {
    return el("table", { class: "data-table", role: "table", "aria-labelledby": labelledby }, [
      el("thead", { role: "rowgroup" }, el("tr", { role: "row" }, heads.map(function (h) { return el("th", { scope: "col", role: "columnheader", text: h }); }))),
      el("tbody", { role: "rowgroup" }, rows.map(function (r) {
        return el("tr", { role: "row" }, r.map(function (c, i) {
          return i ? el("td", { role: "cell", "data-label": heads[i], text: c }) : el("th", { scope: "row", role: "rowheader", text: c });
        }));
      }))
    ]);
  }

  function renderEvidence() {
    $("#before-after").appendChild(table("evidence-title", ["Case", "Before", "After", "My part", "Year"],
      R.beforeAfter.map(function (r) { return [r.what, r.before, r.after, r.role, r.year]; })));
    var tools = table("tools-title", ["Tool", "What it gives", "Effect", "Year"],
      R.tools.map(function (t) { return [t.tool, t.output, t.effect, t.year]; }));
    $("#tools-table").appendChild(NARROW ? fold("Show all " + R.tools.length + " tools", tools) : tools);
  }

  /* ---------------- experience and education ---------------- */

  function renderExperience() {
    var tl = $("#timeline");
    R.experience.forEach(function (job) {
      var first = job.highlights.slice(0, JOB_HIGHLIGHTS_OPEN);
      var rest = job.highlights.slice(JOB_HIGHLIGHTS_OPEN);
      tl.appendChild(el("li", { class: "timeline-item" }, [
        el("span", { class: "timeline-dot", "aria-hidden": "true" }),
        el("article", { class: "card" }, [
          el("div", { class: "timeline-head" }, [
            el("h3", { text: job.role }),
            el("span", { class: "timeline-dates", text: job.start + " – " + job.end })
          ]),
          el("p", { class: "timeline-company" }, [el("strong", { text: job.company }), " · " + job.location]),
          el("p", { class: "timeline-summary", text: job.summary }),
          list(first),
          rest.length ? fold("Show " + rest.length + (rest.length === 1 ? " more result" : " more results"), list(rest), { class: "fold fold-inline" }) : null
        ])
      ]));
    });
    var edu = $("#education-list");
    R.education.forEach(function (e) {
      edu.appendChild(el("article", { class: "card edu-card" }, [
        el("span", { class: "edu-icon" }, icon("cap")),
        el("div", null, [el("h3", { text: e.school }), el("p", { text: e.program + " · " + e.start + " – " + e.end })])
      ]));
    });
  }

  /* ---------------- skills ---------------- */

  function renderSkills() {
    var grid = $("#skills-grid");
    Object.keys(R.skills).forEach(function (cat) {
      grid.appendChild(el("article", { class: "card skill-card" }, [
        el("h3", { text: cat }),
        el("ul", { class: "tag-list" }, R.skills[cat].map(function (s) { return el("li", { class: "tag", text: s }); }))
      ]));
    });
    var folds = $("#skill-folds");
    folds.appendChild(fold("Terms explained: test and quality words in plain English",
      el("dl", { class: "glossary" }, R.glossary.map(function (g) {
        return el("div", null, [el("dt", { text: g[0] }), el("dd", { text: g[1] })]);
      })), { id: "glossary" }));
    folds.appendChild(fold("Full profile and detailed competencies", [
      el("p", { text: R.summary.full }),
      list(R.positioning)
    ].concat(R.competencies.map(function (c) {
      return el("div", { class: "fold-group" }, [el("h3", { text: c.group }), list(c.items)]);
    }))));
  }

  /* ---------------- achievements ---------------- */

  function renderAchievements(query) {
    var wrap = clear($("#achievement-list"));
    var q = query.toLowerCase();
    var total = 0, shown = 0;
    R.achievements.forEach(function (y) {
      var count = 0;
      var body = [];
      y.groups.forEach(function (g) {
        total += g.items.length;
        var all = !q || g.title.toLowerCase().indexOf(q) !== -1;
        var items = g.items.filter(function (t) { return all || t.toLowerCase().indexOf(q) !== -1; });
        if (!items.length) return;
        count += items.length;
        body.push(el("div", { class: "fold-group" }, [
          y.groups.length > 1 ? appendHighlighted(el("h4"), g.title, query) : null,
          el("ul", { class: "dot-list" }, items.map(function (t) { return appendHighlighted(el("li"), t, query); }))
        ]));
      });
      if (!count) return;
      shown += count;
      wrap.appendChild(fold([
        el("h3", { class: "fold-year", text: y.year }),
        el("span", { class: "fold-title", text: y.headline }),
        el("span", { class: "fold-count", text: count + (count === 1 ? " item" : " items") })
      ], body, { open: !!q }));
    });
    if (!shown) wrap.appendChild(el("p", { class: "empty-state", text: "Nothing found. Try a shorter word, for example yield." }));
    $("#achievement-count").textContent = q ? "Found " + shown + " of " + total + " achievements." : total + " achievements in total.";
  }

  function setupAchievements() {
    var search = $("#achievement-search");
    var timer = null;
    function run() { renderAchievements(search.value.trim()); }
    search.addEventListener("input", function () { clearTimeout(timer); timer = setTimeout(run, 120); });
    search.addEventListener("keydown", function (e) { if (e.key === "Escape") { search.value = ""; run(); } });
    run();
  }

  /* ---------------- downloads ---------------- */

  function fileCard(type, title, desc, actions, extra) {
    return el("article", { class: "card download-card" }, [
      el("div", { class: "download-top" }, [
        el("span", { class: "file-badge " + type, "aria-hidden": "true", text: type.toUpperCase() }),
        el("h3", { text: title })
      ]),
      el("p", { class: "desc", text: desc }),
      el("div", { class: "download-actions" }, actions),
      extra || null
    ]);
  }

  function renderDownloads() {
    var grid = $("#download-grid");
    Object.keys(R.resumes).forEach(function (key, i) {
      var r = R.resumes[key];
      grid.appendChild(fileCard("docx", r.label, r.focus, [
        el("a", { class: "btn " + (i ? "btn-outline" : "btn-primary"), href: FILES[key], download: true, "aria-label": "Download Word: " + r.label }, [icon("download"), "Download Word"])
      ], fold("Preview " + r.results.length + " key results", list(r.results), { class: "fold fold-inline" })));
    });
    var more = $("#more-files");
    more.appendChild(fileCard("pptx", "Career introduction slides", "Thirteen slides with real cases and data, plus four backup slides and speaker notes.", [
      el("a", { class: "btn btn-outline", href: FILES.deck, download: true, "aria-label": "Download PowerPoint: career introduction slides" }, [icon("download"), "Download PowerPoint"])
    ]));
    more.appendChild(fileCard("txt", "LinkedIn text", "Headline, About, experience and skills, ready to copy.", [
      el("a", { class: "btn btn-outline", href: "linkedin.html" }, [icon("copy"), "Open and copy"]),
      el("a", { class: "btn btn-outline", href: "downloads/Robin_Chung_LinkedIn_Profile.txt", download: true, "aria-label": "Download text: LinkedIn text" }, [icon("download"), "Download text"])
    ]));
    $("#print-btn").addEventListener("click", function () { window.print(); });
  }

  /* ---------------- nav ---------------- */

  function setupNav() {
    var toggle = $(".nav-toggle");
    var nav = $("#site-nav");
    function setOpen(open) {
      nav.classList.toggle("is-open", open);
      toggle.setAttribute("aria-expanded", open ? "true" : "false");
      toggle.setAttribute("aria-label", open ? "Close navigation menu" : "Open navigation menu");
    }
    toggle.addEventListener("click", function () { setOpen(!nav.classList.contains("is-open")); });
    $all("a", nav).forEach(function (a) { a.addEventListener("click", function () { setOpen(false); }); });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && nav.classList.contains("is-open")) { setOpen(false); toggle.focus(); }
    });
    nav.addEventListener("focusout", function (e) {
      if (e.relatedTarget && !nav.contains(e.relatedTarget) && !toggle.contains(e.relatedTarget)) setOpen(false);
    });
    document.addEventListener("click", function (e) {
      if (nav.classList.contains("is-open") && !nav.contains(e.target) && !toggle.contains(e.target)) setOpen(false);
    });

    // Highlight the current section in the nav (scroll position based; cleared above the first section).
    var links = $all(".site-nav ul a");
    var targets = links.map(function (a) { return document.getElementById(a.getAttribute("href").slice(1)); });
    var ticking = false;
    function updateActive() {
      ticking = false;
      var line = window.innerHeight * 0.35;
      var current = -1;
      targets.forEach(function (t, i) {
        if (!t || t.hidden) return;
        var r = t.getBoundingClientRect();
        if (r.top <= line && r.bottom > line) current = i;
      });
      links.forEach(function (a, i) {
        var on = i === current;
        a.classList.toggle("is-active", on);
        if (on) a.setAttribute("aria-current", "true"); else a.removeAttribute("aria-current");
      });
    }
    window.addEventListener("scroll", function () {
      if (!ticking) { ticking = true; window.requestAnimationFrame(updateActive); }
    }, { passive: true });
    window.addEventListener("resize", updateActive);
    updateActive();
  }

  /* ---------------- links into collapsed blocks, and printing ---------------- */

  function setupFolds() {
    function openTarget() {
      var id = location.hash.slice(1);
      var t = id && document.getElementById(id);
      if (t && t.tagName === "DETAILS") t.open = true;
    }
    window.addEventListener("hashchange", openTarget);
    openTarget();
    var opened = [];
    window.addEventListener("beforeprint", function () {
      opened = $all("#experience details:not([open])");
      opened.forEach(function (d) { d.open = true; });
    });
    window.addEventListener("afterprint", function () { opened.forEach(function (d) { d.open = false; }); });
  }

  /* ---------------- init ---------------- */

  function safe(fn) {
    try { fn(); } catch (e) { if (window.console) console.warn("Render step failed:", fn.name, e); }
  }

  if (!R) {
    $all("main > .section").forEach(function (s) { s.hidden = true; });
    $("#hero-contact").insertAdjacentElement("afterend", el("p", { text: "Part of this page could not load. Please reload it, or use the Word resume above." }));
    safe(setupNav);
    return;
  }
  [renderImpact, renderEdge, renderCases, renderEvidence, renderExperience, renderSkills, setupAchievements,
    renderDownloads, setupNav, setupFolds].forEach(safe);
})();
