/* Robin Chung - career site renderer.
 * Renders everything from window.RESUME (data/resume.js) and window.LINKEDIN (data/linkedin.js).
 * No dependencies, no fetch: works from file:// and GitHub Pages.
 * All data is inserted with textContent / createElement (never innerHTML with data).
 */
(function () {
  "use strict";

  var R = window.RESUME;
  var LI = window.LINKEDIN;

  var DOWNLOADS = {
    senior: { file: "downloads/Robin_Chung_Resume_Senior_PE_TE.docx", type: "docx" },
    data: { file: "downloads/Robin_Chung_Resume_Data_Automation.docx", type: "docx" },
    quality: { file: "downloads/Robin_Chung_Resume_Manufacturing_Quality.docx", type: "docx" },
    deck: { file: "downloads/Robin_Chung_Career_Introduction.pptx", type: "pptx" },
    linkedin: { file: "downloads/Robin_Chung_LinkedIn_Profile.txt", type: "txt" }
  };

  var LIMITS = { headline: 220, about: 2600, experience: 2000 };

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
        if (k === "text") node.textContent = String(v);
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
    pin: [["path", { d: "M12 21s-7-6.2-7-11.5A7 7 0 0 1 19 9.5C19 14.8 12 21 12 21z" }], ["circle", { cx: 12, cy: 9.5, r: 2.5 }]],
    mail: [["rect", { x: 3, y: 5, width: 18, height: 14, rx: 2 }], ["path", { d: "M3.5 6.5l8.5 6.5 8.5-6.5" }]],
    phone: [["path", { d: "M5 4h3.5l1.7 4.3-2.2 1.4a11 11 0 0 0 6.3 6.3l1.4-2.2L20 15.5V19a1.5 1.5 0 0 1-1.6 1.5A16 16 0 0 1 3.5 5.6 1.5 1.5 0 0 1 5 4z" }]],
    linkedin: [["rect", { x: 3, y: 3, width: 18, height: 18, rx: 3 }], ["path", { d: "M8 10.5V16M8 7.5v.01M11.5 16v-5.5M11.5 13a2.5 2.5 0 0 1 5 0v3" }]],
    briefcase: [["rect", { x: 3, y: 7, width: 18, height: 13, rx: 2 }], ["path", { d: "M9 7V5h6v2M3 12h18" }]],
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

  function fileName(path) { return path.split("/").pop(); }

  /* ---------------- missing data guard ---------------- */

  if (!R || typeof R !== "object") {
    var main = $("#main");
    if (main) {
      clear(main);
      main.appendChild(el("section", { class: "section" }, el("div", { class: "container" }, el("div", { class: "kit-note" }, [
        el("p", { text: "Resume data could not be loaded. Make sure data/resume.js exists (generate it from data/resume.json)." })
      ]))));
    }
    return;
  }

  var profile = R.profile || {};
  var summary = R.summary || {};

  /* ---------------- simple bindings ---------------- */

  function renderBindings() {
    var map = {
      name: profile.name,
      headline: profile.headline,
      industry: [profile.industry, profile.yearsExperience ? profile.yearsExperience + " years" : ""].filter(isNonEmpty).join(" · "),
      summaryShort: summary.short,
      summaryFull: summary.full
    };
    $all("[data-bind]").forEach(function (node) {
      var key = node.getAttribute("data-bind");
      var val = map[key];
      if (isNonEmpty(val)) node.textContent = val;
      else if (key !== "name") node.hidden = true;
    });
    if (isNonEmpty(profile.name)) {
      document.title = profile.name + (isNonEmpty(profile.headline) ? " | " + profile.headline.split("|")[0].trim() : "");
    }
  }

  /* ---------------- hero ---------------- */

  function renderHero() {
    var list = $("#hero-contact");
    if (!list) return;
    clear(list);

    if (isNonEmpty(profile.location)) {
      list.appendChild(el("li", null, [icon("pin"), el("span", { text: profile.location })]));
    }
    if (isNonEmpty(profile.email)) {
      list.appendChild(el("li", null, [icon("mail"), el("a", { href: "mailto:" + profile.email.trim(), text: profile.email.trim() })]));
    }
    if (isNonEmpty(profile.phone)) {
      list.appendChild(el("li", null, [icon("phone"), el("a", { href: "tel:" + profile.phone.replace(/[^\d+]/g, ""), text: profile.phone.trim() })]));
    }
    if (isNonEmpty(profile.linkedin)) {
      var url = profile.linkedin.trim();
      var href = /^https?:\/\//i.test(url) ? url : "https://" + url;
      list.appendChild(el("li", null, [icon("linkedin"), el("a", { href: href, rel: "noopener", target: "_blank", text: url.replace(/^https?:\/\/(www\.)?/i, "") })]));
    }
    if (isNonEmpty(profile.yearsExperience)) {
      list.appendChild(el("li", null, [icon("briefcase"), el("span", { text: profile.yearsExperience + " years experience" })]));
    }
    if (!list.children.length) list.hidden = true;

    var cta = $("#cta-resume");
    if (cta) cta.setAttribute("href", DOWNLOADS.senior.file);
    var deck = $("#cta-deck");
    if (deck) deck.setAttribute("href", DOWNLOADS.deck.file);
  }

  /* ---------------- impact ---------------- */

  function renderImpact() {
    var grid = $("#impact-grid");
    var items = R.impact || [];
    if (!grid) return;
    if (!items.length) { $("#impact").hidden = true; return; }
    items.forEach(function (it) {
      grid.appendChild(el("article", { class: "impact-card reveal" }, [
        el("span", { class: "impact-metric", text: it.metric }),
        el("span", { class: "impact-label", text: it.label }),
        isNonEmpty(it.detail) ? el("p", { class: "impact-detail", text: it.detail }) : null
      ]));
    });
  }

  /* ---------------- leadership in practice ---------------- */

  function renderLeadership() {
    var tabs = $("#lead-tabs"), panel = $("#lead-panel");
    if (!tabs || !panel) return;
    var pillars = R.leadership || [];
    if (!pillars.length) { $("#leadership").hidden = true; return; }
    var buttons = [];
    function show(i) {
      buttons.forEach(function (b, j) {
        b.setAttribute("aria-selected", j === i ? "true" : "false");
        b.tabIndex = j === i ? 0 : -1;
        b.classList.toggle("is-active", j === i);
      });
      panel.textContent = "";
      panel.setAttribute("aria-labelledby", buttons[i].id);
      var grid = el("div", { class: "grid-3" });
      (pillars[i].cases || []).forEach(function (c) {
        grid.appendChild(el("article", { class: "card case-card" }, [
          el("h3", { text: c.title }),
          el("dl", { class: "case-rows" }, [
            el("div", { class: "case-row" }, [el("dt", { text: "What I did" }), el("dd", { text: c.action })]),
            el("div", { class: "case-row result" }, [el("dt", { text: "Result" }), el("dd", { text: c.result })])
          ])
        ]));
      });
      panel.appendChild(grid);
    }
    pillars.forEach(function (p, i) {
      var b = el("button", { type: "button", role: "tab", id: "lead-tab-" + i, class: "lead-tab", text: p.pillar });
      b.setAttribute("aria-controls", "lead-panel");
      b.addEventListener("click", function () { show(i); });
      b.addEventListener("keydown", function (e) {
        var n = null;
        if (e.key === "ArrowRight") n = (i + 1) % pillars.length;
        if (e.key === "ArrowLeft") n = (i - 1 + pillars.length) % pillars.length;
        if (n !== null) { e.preventDefault(); show(n); buttons[n].focus(); }
      });
      buttons.push(b);
      tabs.appendChild(b);
    });
    show(0);
  }

  /* ---------------- differentiators ---------------- */

  function renderEdge() {
    var grid = $("#edge-grid");
    if (!grid) return;
    var items = R.differentiators || [];
    if (!items.length) { $("#edge").hidden = true; return; }
    items.forEach(function (d) {
      function row(label, text, cls) {
        if (!isNonEmpty(text)) return null;
        return el("div", { class: "edge-row " + cls }, [el("dt", { text: label }), el("dd", { text: text })]);
      }
      grid.appendChild(el("article", { class: "card edge-card reveal" }, [
        el("h3", { text: d.title }),
        el("dl", { class: "edge-compare" }, [
          row("Approach", d.approach, "mine"),
          row("Evidence", d.evidence, "evidence")
        ])
      ]));
    });
  }

  /* ---------------- about ---------------- */

  function renderAbout() {
    var pos = $("#positioning-list");
    (R.positioning || []).forEach(function (p) { pos.appendChild(el("li", { text: p })); });
    if (!pos.children.length) pos.closest(".card").hidden = true;

    var domains = $("#domain-list");
    (profile.coreDomains || []).forEach(function (d) { domains.appendChild(el("li", { text: d })); });
    if (!domains.children.length) domains.hidden = true;
  }

  /* ---------------- competencies ---------------- */

  function renderCompetencies() {
    var grid = $("#competency-grid");
    (R.competencies || []).forEach(function (c, i) {
      var ul = el("ul", { class: "dot-list" });
      (c.items || []).forEach(function (it) { ul.appendChild(el("li", { text: it })); });
      grid.appendChild(el("article", { class: "card competency-card reveal" }, [
        el("h3", null, [el("span", { class: "competency-num", "aria-hidden": "true", text: String(i + 1) }), el("span", { text: c.group })]),
        ul
      ]));
    });
    if (!grid.children.length) $("#competencies").hidden = true;
  }

  /* ---------------- experience ---------------- */

  function renderExperience() {
    var tl = $("#timeline");
    (R.experience || []).forEach(function (job) {
      var dates = [job.start, job.end].filter(isNonEmpty).join(" – ");
      var hl = el("ul", { class: "dot-list" });
      (job.highlights || []).forEach(function (h) { hl.appendChild(el("li", { text: h })); });
      var companyLine = el("p", { class: "timeline-company" }, [el("strong", { text: job.company })]);
      if (isNonEmpty(job.location)) companyLine.appendChild(document.createTextNode(" · " + job.location));

      tl.appendChild(el("li", { class: "timeline-item reveal" }, [
        el("span", { class: "timeline-dot", "aria-hidden": "true" }),
        el("article", { class: "card" }, [
          el("div", { class: "timeline-head" }, [
            el("h3", { text: job.role }),
            dates ? el("span", { class: "timeline-dates", text: dates }) : null
          ]),
          companyLine,
          isNonEmpty(job.summary) ? el("p", { class: "timeline-summary", text: job.summary }) : null,
          hl.children.length ? hl : null
        ])
      ]));
    });
  }

  /* ---------------- achievements ---------------- */

  var achState = { year: "all", query: "" };

  function totalAchievements(list) {
    return list.reduce(function (sum, y) {
      return sum + (y.groups || []).reduce(function (s, g) { return s + (g.items || []).length; }, 0);
    }, 0);
  }

  function renderAchievementChips() {
    var wrap = $("#year-chips");
    var data = R.achievements || [];
    var chips = [{ year: "all", label: "All", count: totalAchievements(data) }].concat(data.map(function (y) {
      return { year: y.year, label: y.year, count: totalAchievements([y]) };
    }));
    chips.forEach(function (c) {
      var btn = el("button", {
        type: "button",
        class: "chip",
        "data-year": c.year,
        "aria-pressed": c.year === achState.year ? "true" : "false"
      }, [c.label, el("span", { class: "chip-count", "aria-hidden": "true", text: "(" + c.count + ")" })]);
      btn.setAttribute("aria-label", c.label + ", " + c.count + " achievements");
      btn.addEventListener("click", function () {
        achState.year = c.year;
        $all(".chip", wrap).forEach(function (b) {
          b.setAttribute("aria-pressed", b.getAttribute("data-year") === c.year ? "true" : "false");
        });
        renderAchievementList();
      });
      wrap.appendChild(btn);
    });

    var search = $("#achievement-search");
    var timer = null;
    search.addEventListener("input", function () {
      clearTimeout(timer);
      timer = setTimeout(function () {
        achState.query = search.value.trim();
        renderAchievementList();
      }, 120);
    });
    search.addEventListener("keydown", function (e) {
      if (e.key === "Escape") { search.value = ""; achState.query = ""; renderAchievementList(); }
    });
  }

  function renderAchievementList() {
    var list = clear($("#achievement-list"));
    var data = R.achievements || [];
    var q = achState.query.toLowerCase();
    var total = totalAchievements(data);
    var shown = 0;

    data.forEach(function (y) {
      if (achState.year !== "all" && y.year !== achState.year) return;
      var groupsWrap = el("div", { class: "year-groups" });
      var yearCount = 0;
      (y.groups || []).forEach(function (g) {
        var titleMatch = q && String(g.title).toLowerCase().indexOf(q) !== -1;
        var items = (g.items || []).filter(function (it) {
          return !q || titleMatch || String(it).toLowerCase().indexOf(q) !== -1;
        });
        if (!items.length) return;
        var ul = el("ul", { class: "dot-list" });
        items.forEach(function (it) { ul.appendChild(appendHighlighted(el("li"), it, achState.query)); });
        groupsWrap.appendChild(el("article", { class: "card achievement-group" }, [
          appendHighlighted(el("h4"), g.title, achState.query),
          ul
        ]));
        yearCount += items.length;
      });
      if (!yearCount) return;
      shown += yearCount;
      list.appendChild(el("section", { class: "year-block", "aria-label": "Achievements " + y.year }, [
        el("h3", { class: "year-label" }, [y.year, el("small", { text: yearCount + (yearCount === 1 ? " item" : " items") })]),
        groupsWrap
      ]));
    });

    if (!shown) {
      list.appendChild(el("div", { class: "empty-state" }, [
        el("p", { text: "No achievements match your filters." }),
        el("button", { type: "button", class: "btn btn-outline btn-sm", id: "achievement-reset", text: "Clear filters" })
      ]));
      $("#achievement-reset").addEventListener("click", resetAchievementFilters);
    }

    var label = "Showing " + shown + " of " + total + " achievements";
    if (achState.year !== "all") label += " in " + achState.year;
    if (achState.query) label += " matching “" + achState.query + "”";
    $("#achievement-count").textContent = label + ".";
  }

  function resetAchievementFilters() {
    achState.year = "all";
    achState.query = "";
    $("#achievement-search").value = "";
    $all("#year-chips .chip").forEach(function (b) {
      b.setAttribute("aria-pressed", b.getAttribute("data-year") === "all" ? "true" : "false");
    });
    renderAchievementList();
    $("#achievement-search").focus();
  }

  /* ---------------- resume versions (tabs) ---------------- */

  function renderVersions() {
    var sets = R.bulletSets || {};
    var keys = Object.keys(sets);
    var tablist = $("#version-tablist");
    var panels = $("#version-panels");
    if (!keys.length) { $("#versions").hidden = true; return; }

    var tabs = [];
    keys.forEach(function (key, i) {
      var set = sets[key];
      var tabId = "tab-" + key;
      var panelId = "panel-" + key;
      var selected = i === 0;
      var tab = el("button", {
        type: "button",
        role: "tab",
        class: "tab",
        id: tabId,
        "aria-selected": selected ? "true" : "false",
        "aria-controls": panelId,
        tabindex: selected ? "0" : "-1",
        "data-key": key,
        text: set.label || key
      });
      tabs.push(tab);
      tablist.appendChild(tab);

      var ol = el("ol", { class: "numbered-list" });
      (set.bullets || []).forEach(function (b) { ol.appendChild(el("li", { text: b })); });

      var dl = DOWNLOADS[key];
      var aside = el("aside", { class: "card version-aside" }, [
        el("h3", { text: "Word version" }),
        el("p", { text: "Full resume tailored for " + (set.label || key) + " roles." }),
        dl ? el("a", { class: "btn btn-primary", href: dl.file, download: true, "aria-label": "Download " + (set.label || key) + " resume (Word)" }, [icon("download"), "Download .docx"]) : null
      ]);

      panels.appendChild(el("div", {
        role: "tabpanel",
        class: "tab-panel",
        id: panelId,
        "aria-labelledby": tabId,
        tabindex: "0",
        hidden: !selected
      }, [ol, aside]));
    });

    function select(tab, focus) {
      tabs.forEach(function (t) {
        var on = t === tab;
        t.setAttribute("aria-selected", on ? "true" : "false");
        t.setAttribute("tabindex", on ? "0" : "-1");
        var p = document.getElementById(t.getAttribute("aria-controls"));
        if (p) p.hidden = !on;
      });
      if (focus) tab.focus();
    }

    tabs.forEach(function (tab, i) {
      tab.addEventListener("click", function () { select(tab, false); });
      tab.addEventListener("keydown", function (e) {
        var next = null;
        if (e.key === "ArrowRight") next = tabs[(i + 1) % tabs.length];
        else if (e.key === "ArrowLeft") next = tabs[(i - 1 + tabs.length) % tabs.length];
        else if (e.key === "Home") next = tabs[0];
        else if (e.key === "End") next = tabs[tabs.length - 1];
        if (next) { e.preventDefault(); select(next, true); }
      });
    });
  }

  /* ---------------- stories ---------------- */

  function renderStories() {
    var grid = $("#story-grid");
    (R.stories || []).forEach(function (s) {
      function row(label, text, cls) {
        if (!isNonEmpty(text)) return null;
        return el("div", { class: "star-row" + (cls ? " " + cls : "") }, [el("dt", { text: label }), el("dd", { text: text })]);
      }
      grid.appendChild(el("article", { class: "card story-card reveal" }, [
        el("h3", { text: s.title }),
        el("dl", { class: "star" }, [
          row("Situation", s.situation),
          row("Action", s.action),
          row("Result", s.result, "result")
        ])
      ]));
    });
    if (!grid.children.length) $("#stories").hidden = true;
  }

  /* ---------------- skills ---------------- */

  function renderSkills() {
    var grid = $("#skills-grid");
    var skills = R.skills || {};
    Object.keys(skills).forEach(function (cat) {
      var ul = el("ul", { class: "tag-list" });
      (skills[cat] || []).forEach(function (s) { ul.appendChild(el("li", { class: "tag", text: s })); });
      grid.appendChild(el("article", { class: "card skill-card reveal" }, [el("h3", { text: cat }), ul]));
    });
    if (!grid.children.length) $("#skills").hidden = true;
  }

  /* ---------------- education ---------------- */

  function renderEducation() {
    var wrap = $("#education-list");
    (R.education || []).forEach(function (e) {
      var years = [e.start, e.end].filter(isNonEmpty).join(" – ");
      wrap.appendChild(el("article", { class: "card edu-card reveal" }, [
        el("span", { class: "edu-icon" }, icon("cap")),
        el("div", null, [
          el("h3", { text: e.school }),
          isNonEmpty(e.program) ? el("p", { text: e.program }) : null,
          years ? el("p", { text: years }) : null
        ])
      ]));
    });
    if (!wrap.children.length) $("#education").hidden = true;
  }

  /* ---------------- downloads ---------------- */

  function renderDownloads() {
    var grid = $("#download-grid");
    var sets = R.bulletSets || {};
    var cards = [];
    ["senior", "data", "quality"].forEach(function (key) {
      var label = sets[key] && sets[key].label ? sets[key].label : key;
      cards.push({
        key: key,
        title: "Resume — " + label,
        desc: "Word resume emphasizing the " + label + " profile.",
        action: "Download .docx"
      });
    });
    cards.push({ key: "deck", title: "Career introduction deck", desc: "PowerPoint overview: profile, impact, capabilities and career timeline.", action: "Download .pptx" });
    cards.push({ key: "linkedin", title: "LinkedIn profile text", desc: "Plain-text headline, About, experience and skills for LinkedIn.", action: "Download .txt" });

    cards.forEach(function (c) {
      var d = DOWNLOADS[c.key];
      grid.appendChild(el("article", { class: "card download-card reveal" }, [
        el("div", { class: "download-top" }, [
          el("span", { class: "file-badge " + d.type, "aria-hidden": "true", text: d.type.toUpperCase() }),
          el("div", null, [el("h3", { text: c.title }), el("p", { class: "file-name", title: fileName(d.file), text: fileName(d.file) })])
        ]),
        el("p", { class: "desc", text: c.desc }),
        el("a", { class: "btn btn-outline btn-sm", href: d.file, download: true, "aria-label": c.action + ": " + c.title }, [icon("download"), c.action])
      ]));
    });

    $("#print-btn").addEventListener("click", function () { window.print(); });
  }

  /* ---------------- LinkedIn kit ---------------- */

  function copyText(text) {
    // Returns a Promise resolving to true (copied) or false (needs manual copy). Never rejects.
    function fallback() {
      var ok = false;
      var ta = document.createElement("textarea");
      ta.value = text;
      ta.setAttribute("readonly", "");
      ta.style.position = "fixed";
      ta.style.top = "0";
      ta.style.left = "-9999px";
      ta.style.opacity = "0";
      document.body.appendChild(ta);
      try {
        ta.select();
        ta.setSelectionRange(0, text.length);
        ok = !!(document.execCommand && document.execCommand("copy"));
      } catch (e) {
        ok = false;
      }
      document.body.removeChild(ta);
      return ok;
    }
    try {
      if (navigator.clipboard && typeof navigator.clipboard.writeText === "function" && window.isSecureContext !== false) {
        return navigator.clipboard.writeText(text).then(function () { return true; }, function () { return fallback(); });
      }
    } catch (e) { /* fall through */ }
    return Promise.resolve(fallback());
  }

  function selectNodeText(node) {
    try {
      var range = document.createRange();
      range.selectNodeContents(node);
      var sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    } catch (e) { /* ignore */ }
  }

  function kitItem(opts) {
    // opts: {id, title, sub, text, limit, limitLabel}
    var text = String(opts.text || "");
    var pre = el("pre", { class: "kit-text", id: opts.id + "-text", tabindex: "0", "aria-label": opts.title + " text" }, text);
    var counter = null;
    if (opts.limit) {
      var len = Array.from ? Array.from(text).length : text.length;
      var pct = Math.min(100, Math.round((len / opts.limit) * 100));
      var over = len > opts.limit;
      var meterFill = el("span");
      meterFill.style.width = pct + "%";
      counter = el("span", {
        class: "char-count" + (over ? " over" : ""),
        title: "LinkedIn limit: " + opts.limit + " characters"
      }, [
        len.toLocaleString("en-US") + " / " + opts.limit.toLocaleString("en-US") + " characters" + (over ? " (over limit)" : ""),
        el("span", { class: "char-meter", "aria-hidden": "true" }, meterFill)
      ]);
    } else if (opts.countLabel) {
      counter = el("span", { class: "char-count", text: opts.countLabel });
    }

    var status = el("span", { class: "visually-hidden", role: "status", "aria-live": "polite" });
    var btn = el("button", {
      type: "button",
      class: "btn btn-outline btn-sm copy-btn",
      "aria-label": "Copy " + opts.title,
      "data-state": "idle"
    }, [icon("copy"), el("span", { class: "copy-label", text: "Copy" })]);
    var resetTimer = null;
    btn.addEventListener("click", function () {
      copyText(text).then(function (ok) {
        var label = btn.querySelector(".copy-label");
        if (ok) {
          btn.setAttribute("data-state", "copied");
          label.textContent = "Copied";
          status.textContent = opts.title + " copied to clipboard.";
        } else {
          btn.setAttribute("data-state", "manual");
          label.textContent = "Press Ctrl+C";
          status.textContent = "Clipboard unavailable. Text selected; press Control+C or Command+C to copy.";
          selectNodeText(pre);
        }
        clearTimeout(resetTimer);
        resetTimer = setTimeout(function () {
          btn.setAttribute("data-state", "idle");
          label.textContent = "Copy";
        }, 2500);
      });
    });

    var titleNode = el("h3", { id: opts.id + "-title" }, [opts.title, opts.sub ? el("span", { class: "kit-sub", text: opts.sub }) : null]);
    return el("article", { class: "card kit-item", "aria-labelledby": opts.id + "-title" }, [
      el("div", { class: "kit-head" }, [titleNode, el("div", { class: "kit-actions" }, [counter, btn, status])]),
      pre
    ]);
  }

  function renderLinkedIn() {
    var kit = $("#linkedin-kit");
    var valid = LI && typeof LI === "object" && (isNonEmpty(LI.headline) || isNonEmpty(LI.about));
    if (!valid) {
      kit.appendChild(el("div", { class: "kit-note", role: "note" }, [
        el("p", null, [el("strong", { text: "LinkedIn copy is not available yet. " }), "The file data/linkedin.js has not been generated. Run the build tools to create it, then reload this page."])
      ]));
      return;
    }

    if (isNonEmpty(LI.headline)) {
      kit.appendChild(kitItem({ id: "li-headline", title: "Headline", text: LI.headline, limit: LIMITS.headline }));
    }
    if (isNonEmpty(LI.about)) {
      kit.appendChild(kitItem({ id: "li-about", title: "About", text: LI.about, limit: LIMITS.about }));
    }
    var exp = Array.isArray(LI.experience) ? LI.experience : [];
    if (exp.length) {
      kit.appendChild(el("h3", { class: "kit-subhead", text: "Experience descriptions" }));
      exp.forEach(function (x, i) {
        var sub = [x.company, x.dates, x.location].filter(isNonEmpty).join(" · ");
        kit.appendChild(kitItem({ id: "li-exp-" + i, title: x.title || ("Position " + (i + 1)), sub: sub, text: x.description || "", limit: LIMITS.experience }));
      });
    }
    var skills = Array.isArray(LI.skills) ? LI.skills.filter(isNonEmpty) : [];
    if (skills.length) {
      kit.appendChild(kitItem({ id: "li-skills", title: "Skills", text: skills.join(", "), countLabel: skills.length + " skills" }));
    }
    var featured = Array.isArray(LI.featured) ? LI.featured.filter(isNonEmpty) : [];
    if (featured.length) {
      kit.appendChild(kitItem({ id: "li-featured", title: "Featured", text: featured.map(function (f) { return "• " + f; }).join("\n"), countLabel: featured.length + " items" }));
    }
  }

  /* ---------------- footer ---------------- */

  function renderFooter() {
    var year = null;
    if (isNonEmpty(R.lastUpdated)) {
      var m = R.lastUpdated.match(/\d{4}/);
      if (m) year = m[0];
    }
    if (!year) {
      (R.achievements || []).forEach(function (a) {
        var m2 = String(a.year).match(/\d{4}$/);
        if (m2 && (!year || +m2[0] > +year)) year = m2[0];
      });
    }
    if (!year) {
      var d = new Date(document.lastModified);
      year = String(isNaN(d.getTime()) ? new Date().getFullYear() : d.getFullYear());
    }
    $("#footer-year").textContent = year;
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

  /* ---------------- reveal on scroll ---------------- */

  function setupReveal() {
    var reduce = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
    if (reduce || !("IntersectionObserver" in window)) return;
    document.documentElement.classList.add("js-reveal");
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (en) {
        if (en.isIntersecting) { en.target.classList.add("is-visible"); io.unobserve(en.target); }
      });
    }, { rootMargin: "0px 0px -40px 0px", threshold: 0.05 });
    $all(".reveal").forEach(function (n) { io.observe(n); });
    // Make sure printing always shows everything.
    window.addEventListener("beforeprint", function () {
      $all(".reveal").forEach(function (n) { n.classList.add("is-visible"); });
    });
  }

  /* ---------------- init ---------------- */

  function safe(fn) {
    try { fn(); } catch (e) { if (window.console) console.warn("Render step failed:", fn.name, e); }
  }

  renderBindings();
  [renderHero, renderImpact, renderLeadership, renderEdge, renderAbout, renderCompetencies, renderExperience, renderAchievementChips,
    renderAchievementList, renderVersions, renderStories, renderSkills, renderEducation, renderDownloads,
    renderLinkedIn, renderFooter, setupNav, setupReveal].forEach(safe);
})();
