"use strict";
/* Mode chooser + Template mode. Relies on helpers from app.js ($, api, j, debounce). */
(() => {
  const TPL = { templates: [], selected: null, analysis: null, run: null, loaded: false };

  // ---------------------------------------------------------------- helpers
  function h(tag, attrs = {}, ...kids) {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === "class") e.className = v;
      else if (k.startsWith("on")) e[k] = v;
      else e.setAttribute(k, v);
    }
    for (const k of kids.flat()) if (k != null && k !== false) e.append(k);   // strings become text nodes: no HTML injection
    return e;
  }
  const clear = el => { el.textContent = ""; return el; };
  const status = (text, kind) => {
    const s = $("#tplStatus");
    s.className = "tpl-status" + (kind === "bad" ? " bad" : kind === "busy" ? " spin" : "");
    s.textContent = text || "";
  };
  const joinParas = ps => ps.map(p => p.join("")).join("\n");
  const fmtNum = v => (v == null ? "–" : (Math.abs(v) >= 1000 ? v.toLocaleString(undefined, { maximumFractionDigits: 2 }) : String(+v.toFixed(2))));
  const niceName = n => n.replace(/\.pptx$/i, "");
  const kindPill = k => h("span", { class: "pill" }, k);

  // ---------------------------------------------------------------- loading
  async function initTemplateMode() {
    status("");
    try {
      const [t, run] = await Promise.all([j("/api/templates"), j("/api/template-run")]);
      TPL.templates = t.templates; TPL.run = run; TPL.selected = run.template;
      $("#tplPeriod").value = run.period || ""; $("#tplNotes").value = run.notes || "";
      TPL.analysis = null;
      if (TPL.selected) await loadAnalysis(TPL.selected, false);
    } catch (err) { status(err.message, "bad"); }
    renderAll();
  }

  async function loadAnalysis(name, autoAnalyze) {
    const a = await j(`/api/templates/${encodeURIComponent(name)}/analysis`);
    TPL.analysis = a.analysis;
    if (autoAnalyze && a.status !== "ready") await analyze(name);
  }

  async function analyze(name) {
    status("Claude is reading the template slide by slide… this can take a minute.", "busy");
    try {
      const r = await j(`/api/templates/${encodeURIComponent(name)}/analyze`, { method: "POST" });
      TPL.analysis = r.analysis;
      TPL.templates = (await j("/api/templates")).templates;
      status("");
    } catch (err) { TPL.analysis = null; status(err.message, "bad"); }
  }

  async function selectTemplate(name) {
    try {
      TPL.run = await j("/api/template-run", { method: "PUT", json: { template: name } });
      TPL.selected = name; TPL.analysis = null;
      renderAll();
      await loadAnalysis(name, true);
    } catch (err) { status(err.message, "bad"); }
    renderAll();
  }

  // ---------------------------------------------------------------- rendering
  function renderAll() { renderGrid(); renderBreakdown(); renderFiles(); renderReview(); updateFill(); }

  function renderGrid() {
    const grid = clear($("#tplGrid"));
    if (!TPL.templates.length) grid.append(h("span", { class: "muted" }, "No templates yet. Upload a .pptx below, or put one in the ppt_templates folder."));
    TPL.templates.forEach(t => {
      const pill = t.analysis === "ready" ? h("span", { class: "pill ok" }, `Analysed · ${t.slides ?? "?"} slides`)
        : t.analysis === "stale" ? h("span", { class: "pill warn" }, "Changed since analysis")
        : h("span", { class: "pill" }, "Not analysed yet");
      grid.append(h("button", { class: "tpl-pick" + (t.name === TPL.selected ? " sel" : ""), onclick: () => selectTemplate(t.name) },
        h("span", { class: "nm" }, "📊 " + niceName(t.name)), pill));
    });
  }

  function renderBreakdown() {
    const box = clear($("#tplBreakdown"));
    if (!TPL.selected) return;
    const name = TPL.selected, a = TPL.analysis;
    if (!a) {
      box.append(h("p", { class: "muted" }, "This template hasn't been analysed yet."),
        h("button", { class: "btn small primary", onclick: async () => { await analyze(name); renderAll(); } }, "Analyse this template with Claude"));
      return;
    }
    box.append(h("h3", {}, `What's in “${niceName(name)}”`), h("p", { class: "bd-deck" }, a.deck_summary),
      h("div", { class: "bd-actions" },
        h("button", { class: "btn small ghost", onclick: async () => { await analyze(name); renderAll(); } }, "Re-analyse"),
        h("span", { class: "muted" }, "Open a slide to see the data it holds.")));
    a.slides.forEach(s => {
      const pts = h("ul");
      s.data_points.forEach(d => pts.append(h("li", {},
        h("strong", {}, d.label), " ", kindPill(d.kind),
        d.data_needed ? h("div", { class: "muted" }, "Needs: " + d.data_needed) : null,
        d.example ? h("div", { class: "eg" }, "e.g. " + d.example) : null)));
      box.append(h("details", { class: "bd-slide" },
        h("summary", {}, `Slide ${s.slide} — ${s.topic} `, h("span", {}, `· ${s.data_points.length} data point${s.data_points.length === 1 ? "" : "s"}`)),
        h("div", { class: "bd-body" }, h("p", {}, s.summary), pts,
          s.static_elements.length ? h("div", { class: "bd-static" }, "Kept as is: " + s.static_elements.join("; ")) : null)));
    });
  }

  function renderFiles() {
    const ul = clear($("#tplFileList"));
    ((TPL.run && TPL.run.files) || []).forEach(f => ul.append(h("li", {},
      h("span", { class: "nm" }, "📄 " + f.name), h("span", { class: "muted" }, `${f.chars.toLocaleString()} characters`),
      f.warning ? h("span", { class: "warn" }, f.warning) : null,
      h("button", { title: "Remove", onclick: () => removeFile(f.name) }, "✕"))));
  }

  function updateFill() {
    const btn = $("#tplFill");
    btn.disabled = !(TPL.selected && TPL.run && TPL.run.files.length);
    btn.title = btn.disabled ? "Choose a template and add a data file first" : "";
  }

  // ---------------------------------------------------------------- step 2 actions
  async function removeFile(name) {
    try { TPL.run = await j(`/api/template-run/files/${encodeURIComponent(name)}`, { method: "DELETE" }); } catch (err) { return status(err.message, "bad"); }
    renderAll();
  }

  async function saveSettings() {
    TPL.run = await j("/api/template-run", { method: "PUT", json: { period: $("#tplPeriod").value, notes: $("#tplNotes").value } });
  }

  async function fill() {
    const btn = $("#tplFill");
    btn.disabled = true;
    status("Claude is refreshing the deck from your data… this can take a minute or two.", "busy");
    try {
      await saveSettings();
      TPL.run = await j("/api/template-run/fill", { method: "POST" });
      status("Done. Review the changes below.");
      renderAll();
      $("#tplStep3").scrollIntoView({ behavior: "smooth", block: "start" });
    } catch (err) { status(err.message, "bad"); updateFill(); }
  }

  // ---------------------------------------------------------------- step 3: review
  async function editPlan(item, value) {
    TPL.run = await j("/api/template-run/plan", { method: "PUT", json: { id: item.id, kind: item.kind, value } });
  }

  function chartGrid(oldC, newC) {
    const head = h("tr", {}, h("th", {}), ...newC.series.map((s, i) => h("th", {}, s.name || `Series ${i + 1}`)));
    const rows = newC.categories.map((cat, ci) => h("tr", {}, h("td", {}, cat), ...newC.series.map((s, si) => {
      const oi = oldC.categories.indexOf(cat), was = oi >= 0 && oldC.series[si] ? oldC.series[si].values[oi] : undefined;
      const now = s.values[ci];
      return h("td", {}, fmtNum(now), was !== undefined && was !== now ? h("span", { class: "was" }, fmtNum(was)) : null);
    })));
    return h("div", { class: "rv-grid" }, h("table", { class: "rv-table" }, h("thead", {}, head), h("tbody", {}, ...rows)));
  }

  function tableGrid(rows) {
    return h("div", { class: "rv-grid" }, h("table", { class: "rv-table txt" }, h("tbody", {},
      ...rows.map((r, i) => h("tr", {}, ...r.map(c => h(i === 0 ? "th" : "td", {}, c)))))));
  }

  function reviewItem(item) {
    const keep = h("button", { class: "btn small ghost", title: "Use the template's original content for this element",
      onclick: async () => { try { await editPlan(item, null); renderReview(); } catch (err) { status(err.message, "bad"); } } }, "Keep original");
    const head = h("div", { class: "rv-head" }, h("strong", {}, item.name), kindPill(item.kind), h("span", { class: "spacer" }),
      item.state === "changed" ? keep : null);

    if (item.state === "not_found") {
      const body = [h("p", { class: "rv-nf" }, "⚠ No data found for this: " + item.what + " It still shows last period's value.")];
      if (item.kind === "text") {
        const ta = h("textarea", { rows: Math.max(2, joinParas(item.old).split("\n").length) });
        ta.value = joinParas(item.old);
        ta.onchange = async () => {
          try { await editPlan(item, ta.value.split("\n").map(l => [l])); renderReview(); status("Saved"); } catch (err) { status(err.message, "bad"); }
        };
        body.push(h("div", { class: "muted" }, "Type the new value if you know it:"), ta);
      } else body.push(item.kind === "chart" ? chartGrid(item.old, item.old) : tableGrid(item.old));
      return h("div", { class: "rv-item nf" }, head, ...body);
    }

    if (item.kind === "text") {
      const ta = h("textarea", { rows: Math.max(2, joinParas(item.new).split("\n").length) });
      ta.value = joinParas(item.new);
      ta.onchange = async () => {
        try { await editPlan(item, ta.value.split("\n").map(l => [l])); status("Saved"); } catch (err) { status(err.message, "bad"); }
      };
      return h("div", { class: "rv-item" }, head, h("div", { class: "rv-cols" },
        h("div", { class: "rv-col" }, h("h4", {}, "Was"), h("div", { class: "rv-old" }, joinParas(item.old))),
        h("div", { class: "rv-col" }, h("h4", {}, "Now (editable)"), ta)));
    }
    if (item.kind === "chart") return h("div", { class: "rv-item" }, head, chartGrid(item.old, item.new));
    return h("div", { class: "rv-item" }, head, tableGrid(item.new),
      h("details", {}, h("summary", { class: "muted" }, "Previous version"), tableGrid(item.old)));
  }

  function renderReview() {
    const step = $("#tplStep3"), run = TPL.run;
    step.hidden = !(run && run.has_plan);
    if (step.hidden) return;
    $("#tplSummary").textContent = run.summary || "";
    const warn = clear($("#tplWarn"));
    const notes = [...(run.warnings || [])];
    const missing = run.review.reduce((n, s) => n + s.items.filter(i => i.state === "not_found").length, 0);
    if (missing) notes.unshift(`${missing} item${missing > 1 ? "s" : ""} had no matching data and still show last period's values (marked ⚠ below).`);
    if (notes.length) warn.append(h("div", { class: "tpl-alert" }, h("strong", {}, "Please check"), h("ul", {}, ...notes.map(n => h("li", {}, n)))));

    const box = clear($("#tplReview"));
    const untouched = [];
    run.review.forEach(s => {
      if (!s.items.length) { untouched.push(s.slide); return; }
      box.append(h("section", { class: "rv-slide" },
        h("h3", {}, `Slide ${s.slide}`, s.topic ? h("span", {}, " — " + s.topic) : null), ...s.items.map(reviewItem)));
    });
    if (untouched.length) box.append(h("p", { class: "rv-unchanged" }, `Unchanged: slide${untouched.length > 1 ? "s" : ""} ${untouched.join(", ")} (nothing in them depends on the new data).`));
  }

  async function generate() {
    status("Building the PowerPoint…", "busy");
    try {
      const r = await api("/api/template-run/generate", { method: "POST" });
      const blob = await r.blob();
      const m = /filename\*?=(?:UTF-8'')?"?([^";]+)"?/i.exec(r.headers.get("Content-Disposition") || "");
      const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: m ? decodeURIComponent(m[1]) : "refreshed.pptx" });
      a.click(); URL.revokeObjectURL(a.href);
      let warnings = [];
      try { warnings = JSON.parse(r.headers.get("X-WSR-Warnings") || "[]"); } catch {}
      status(warnings.length ? "Downloaded, with notes (see 'Please check')." : "Downloaded ✓");
      if (warnings.length) { TPL.run.warnings = warnings; renderReview(); }
    } catch (err) { status(err.message, "bad"); }
  }

  // ---------------------------------------------------------------- wiring
  $("#tplUpload").onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    const fd = new FormData(); fd.append("file", f);
    status("Uploading template…", "busy");
    try {
      const { name } = await j("/api/templates", { method: "POST", body: fd });
      TPL.templates = (await j("/api/templates")).templates; renderGrid();
      await selectTemplate(name);     // picks it and has Claude analyse it
    } catch (err) { status(err.message, "bad"); }
    e.target.value = "";
  };
  $("#tplFiles").onchange = async e => {
    const files = [...e.target.files]; if (!files.length) return;
    const fd = new FormData(); files.forEach(f => fd.append("files", f));
    status("Reading your file(s)…", "busy");
    try { TPL.run = await j("/api/template-run/files", { method: "POST", body: fd }); status(""); } catch (err) { status(err.message, "bad"); }
    renderAll(); e.target.value = "";
  };
  const saveLater = debounce(() => saveSettings().catch(() => {}), 600);
  $("#tplPeriod").oninput = $("#tplNotes").oninput = saveLater;
  $("#tplFill").onclick = fill;
  $("#tplGenerate").onclick = generate;

  // ---------------------------------------------------------------- modes
  function setMode(mode) {
    document.body.dataset.mode = mode;
    try { sessionStorage.setItem("wsrMode", mode); } catch {}
    $("#modeBtn").hidden = mode === "choose";
    if (mode === "template") initTemplateMode();
  }
  document.querySelectorAll(".mode-card").forEach(b => (b.onclick = () => setMode(b.dataset.mode)));
  $("#modeBtn").onclick = () => setMode("choose");
  let saved = null;
  try { saved = sessionStorage.getItem("wsrMode"); } catch {}
  setMode(saved === "manual" || saved === "template" ? saved : "choose");   // a refresh keeps your mode; a new tab starts at the chooser
})();
