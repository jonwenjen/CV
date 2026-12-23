/* LinkedIn text page: renders window.LINKEDIN (data/linkedin.js) with copy buttons. */
(function () {
  "use strict";

  var LI = window.LINKEDIN;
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
    download: [["path", { d: "M12 4v11M7 10l5 5 5-5M5 20h14" }]],
    copy: [["rect", { x: 9, y: 9, width: 11, height: 11, rx: 2 }], ["path", { d: "M5 15V5a1 1 0 0 1 1-1h9" }]],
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

  function copyText(text) {
    // Returns a Promise resolving to true (copied) or false (needs manual copy). Never rejects.
    function fallback() {
      var ok = false;
      var prev = document.activeElement;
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
      if (prev && prev.focus) prev.focus({ preventScroll: true });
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

    var titleNode = el("h2", { id: opts.id + "-title" }, [opts.title, opts.sub ? el("span", { class: "kit-sub", text: opts.sub }) : null]);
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
      kit.appendChild(el("h2", { class: "kit-subhead", text: "Experience descriptions" }));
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

  renderLinkedIn();
})();
