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
  async function showFeedLinks() {
    const box = $("#feedLinks");
    try {
      const { files } = await j("/api/data-feed-templates");
      box.hidden = !files.length;
      clear(box).append("No data file yet? Download the weekly data feed workbook, fill it in, then add it below: ",
        ...files.flatMap((f, i) => [i ? ", " : "", h("a", { href: `/api/data-feed-templates/${encodeURIComponent(f.name)}`, download: f.name }, "📥 " + f.name)]));
    } catch { box.hidden = true; }   // a missing helper link must never block the page
  }

  async function initTemplateMode() {
    status("");
    showFeedLinks();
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
      TPL.selected = name; TPL.analysis = null; TPL.addForm = null;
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
        h("span", { class: "muted" }, "Open a slide to see the data it holds. You can add your own instruction to any figure.")));
    const removedNow = TPL.run.slides.removed;
    a.slides.forEach(s => {
      const gone = removedNow.includes(s.slide);
      const pts = h("ul");
      s.data_points.forEach(d => {
        // the user's own instruction for this figure: it is followed exactly when the template is filled
        const inst = h("textarea", { rows: "2", class: "bd-inst",
          placeholder: "Your instruction (optional): how should this figure be worked out? e.g. “Count incidents whose State is Resolved and whose Assignment Group contains WTA.”" });
        inst.value = d.instruction || "";
        inst.onchange = async () => {
          try {
            await j(`/api/templates/${encodeURIComponent(name)}/analysis/instruction`, { method: "PUT", json: { slide: s.slide, label: d.label, instruction: inst.value } });
            d.instruction = inst.value.trim(); status("Instruction saved");
          } catch (err) { status(err.message, "bad"); }
        };
        pts.append(h("li", {}, h("strong", {}, d.label), " ", kindPill(d.kind),
          d.data_needed ? h("div", { class: "muted" }, "Needs: " + d.data_needed) : null,
          d.example ? h("div", { class: "eg" }, "e.g. " + d.example) : null, inst));
      });
      const toggle = h("button", { class: "btn small ghost bd-rm", title: gone ? "Keep this slide in the deck" : "Leave this slide out of the deck",
        onclick: e => { e.preventDefault(); e.stopPropagation(); toggleRemoved(s.slide); } }, gone ? "↩ Restore" : "🗑 Remove");
      box.append(h("details", { class: "bd-slide" + (gone ? " removed" : "") },
        h("summary", {}, h("span", { class: "bd-title" }, `Slide ${s.slide} — ${s.topic} `, h("span", {}, gone ? "· will be removed from the deck"
          : `· ${s.data_points.length} data point${s.data_points.length === 1 ? "" : "s"}`)), toggle),
        h("div", { class: "bd-body" }, h("p", {}, s.summary), pts,
          s.static_elements.length ? h("div", { class: "bd-static" }, "Kept as is: " + s.static_elements.join("; ")) : null)));
    });
    box.append(renderAddedSlides());
  }

  // ---------------------------------------------------------------- customising the deck: delete / add slides
  const CHART_OPTIONS = [
    ["auto", "✨ Auto", "Claude picks the best chart for the data"], ["bar", "▥ Bar", "Vertical columns"],
    ["barh", "☰ Horizontal bar", "Horizontal bars, good for rankings"], ["stacked", "▤ Stacked bar", "Each column split into parts"],
    ["line", "📈 Line", "Trend over time"], ["area", "◢ Area", "Trend over time, filled"],
    ["pie", "◔ Pie", "Shares of a whole"], ["doughnut", "◎ Doughnut", "Shares of a whole"], ["none", "✕ No chart", "Text only"]];
  const chartLabel = v => (CHART_OPTIONS.find(o => o[0] === v) || [v, v])[1];
  const topics = () => Object.fromEntries(((TPL.analysis && TPL.analysis.slides) || []).map(s => [s.slide, s.topic]));
  const planCopy = () => ({ removed: [...TPL.run.slides.removed], added: TPL.run.slides.added.map(x => ({ ...x })) });

  async function savePlan(plan) {
    try { TPL.run = await j("/api/template-run/slides", { method: "PUT", json: plan }); renderAll(); } catch (err) { status(err.message, "bad"); }
  }
  function toggleRemoved(n) {
    const p = planCopy();
    p.removed = p.removed.includes(n) ? p.removed.filter(x => x !== n) : [...p.removed, n];
    savePlan(p);
  }
  const placement = s => (s.after ? `after slide ${s.after}${topics()[s.after] ? " — " + topics()[s.after] : ""}` : "at the end of the deck");

  function renderAddedSlides() {
    const wrap = h("div", { class: "added" }, h("h3", {}, "Slides you've added"));
    const specs = TPL.run.slides.added;
    if (!specs.length && !TPL.addForm) wrap.append(h("p", { class: "muted" }, "None yet. Add a slide to show something the template doesn't cover; Claude builds it from your data."));
    specs.forEach((s, i) => wrap.append(h("div", { class: "added-card" },
      h("div", { class: "ac-main" }, h("strong", {}, s.heading), h("div", { class: "muted" }, s.description),
        h("div", { class: "ac-meta" }, h("span", { class: "pill" }, chartLabel(s.chart_type)), h("span", { class: "muted" }, placement(s)))),
      h("div", { class: "ac-btns" },
        h("button", { class: "btn small ghost", onclick: () => { TPL.addForm = { index: i }; renderBreakdown(); } }, "Edit"),
        h("button", { class: "btn small ghost", onclick: () => { const p = planCopy(); p.added.splice(i, 1); savePlan(p); } }, "Remove")))));
    wrap.append(TPL.addForm ? addForm(TPL.addForm.index)
      : h("button", { class: "btn small primary", onclick: () => { TPL.addForm = { index: null }; renderBreakdown(); } }, "＋ Add a new slide"));
    return wrap;
  }

  function addForm(index) {
    const editing = index != null ? TPL.run.slides.added[index] : null;
    let chart = editing ? editing.chart_type : "auto";
    const heading = h("input", { placeholder: "e.g. Incidents by priority", maxlength: "120" });
    const desc = h("textarea", { rows: "4", placeholder: "In plain words: what should it show, and what do you expect from it? e.g. “How many incidents did we get each day this week, split by priority? Point out the busiest day.”" });
    heading.value = editing ? editing.heading : ""; desc.value = editing ? editing.description : "";
    const chips = h("div", { class: "chips", role: "radiogroup", "aria-label": "Chart type" });
    const paint = () => chips.querySelectorAll(".chip").forEach(c => { c.classList.toggle("on", c.dataset.v === chart); c.setAttribute("aria-checked", String(c.dataset.v === chart)); });
    CHART_OPTIONS.forEach(([v, label, tip]) => chips.append(h("button", { type: "button", class: "chip", "data-v": v, role: "radio", title: tip, onclick: () => { chart = v; paint(); } }, label)));
    paint();
    const after = h("select");
    after.add(new Option("At the end of the deck", ""));
    ((TPL.analysis && TPL.analysis.slides) || []).forEach(s => after.add(new Option(`After slide ${s.slide} — ${s.topic}`, String(s.slide))));
    after.value = editing && editing.after ? String(editing.after) : "";
    const save = h("button", { class: "btn small primary", onclick: () => {
      const spec = { ...(editing || {}), heading: heading.value, description: desc.value, chart_type: chart, after: after.value ? Number(after.value) : null };
      const p = planCopy();
      if (editing) p.added[index] = spec; else p.added.push(spec);
      TPL.addForm = null;
      savePlan(p);
    } }, editing ? "Save changes" : "Add slide");
    const cancel = h("button", { class: "btn small ghost", onclick: () => { TPL.addForm = null; renderBreakdown(); } }, "Cancel");
    return h("div", { class: "add-form" },
      h("h4", {}, editing ? "Edit this slide" : "New slide"),
      h("label", {}, "Heading", heading),
      h("label", {}, "What should this slide show, and what do you expect?", desc,
        h("small", { class: "muted" }, "Claude works out which columns to use from your data. The numbers are calculated by the program, not guessed.")),
      h("div", { class: "lbl" }, "Chart"), chips,
      h("label", {}, "Where should it go?", after),
      h("div", { class: "row" }, save, cancel));
  }

  function renderFiles() {
    const ul = clear($("#tplFileList"));
    ((TPL.run && TPL.run.files) || []).forEach(f => {
      // what the workbook's own Index says each sheet holds, and where it disagrees with the real sheets
      const idx = f.index || [];
      const indexView = idx.length || (f.index_warnings || []).length ? h("details", { class: "idx" },
        h("summary", {}, `📑 Index read: ${idx.length} sheet${idx.length === 1 ? "" : "s"}` +
          ((f.index_warnings || []).length ? ` · ${f.index_warnings.length} to check` : "")),
        ...(f.index_warnings || []).map(w => h("div", { class: "warn" }, "⚠ " + w)),
        h("ul", {}, ...idx.map(e => h("li", {},
          h("strong", {}, `${e.no ? "Sheet " + e.no + " · " : ""}${e.name}`), " — ", e.about || "(no description in the Index)", " ",
          h("span", { class: "muted" }, !e.exists ? "(sheet not found)" : e.rows ? `(${e.rows} rows)` : "(empty this time)"),
          e.notes ? h("div", { class: "muted" }, "Notes: " + e.notes) : null)))) : null;
      ul.append(h("li", {},
        h("span", { class: "nm" }, "📄 " + f.name), h("span", { class: "muted" }, `${f.chars.toLocaleString()} characters`),
        f.warning ? h("span", { class: "warn" }, f.warning) : null,
        h("button", { title: "Remove", onclick: () => removeFile(f.name) }, "✕"), indexView));
    });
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

  // ---- slides the user asked for: built content, edits, chart switch
  async function buildOne(spec) {
    status(`Claude is building “${spec.heading}”…`, "busy");
    try { TPL.run = await j(`/api/template-run/new-slides/${spec.id}/build`, { method: "POST" }); status(""); } catch (err) { status(err.message, "bad"); }
    renderAll();
  }
  async function editNew(id, body) {
    TPL.run = await j(`/api/template-run/new-slides/${id}`, { method: "PUT", json: body });
  }

  function newSlidesReview() {
    const list = TPL.run.new_slides || [];
    if (!list.length) return null;
    const sec = h("section", { class: "rv-slide" }, h("h3", {}, "New slides", h("span", {}, " — built from your data")));
    list.forEach(({ spec, result }) => sec.append(newSlideCard(spec, result)));
    return sec;
  }

  function newSlideCard(spec, res) {
    const buildBtn = h("button", { class: "btn small " + (res && res.ok ? "ghost" : "primary"), onclick: () => buildOne(spec) }, res ? "Rebuild" : "Build this slide");
    const rmBtn = h("button", { class: "btn small ghost", title: "Remove this new slide", onclick: () => {
      const p = planCopy(); p.added = p.added.filter(s => s.id !== spec.id); savePlan(p); } }, "Remove");
    const head = h("div", { class: "rv-head" }, h("strong", {}, spec.heading), h("span", { class: "pill" }, chartLabel(spec.chart_type)),
      h("span", { class: "muted" }, "· " + placement(spec)), h("span", { class: "spacer" }), buildBtn, rmBtn);
    if (!res) return h("div", { class: "rv-item nf" }, head, h("p", { class: "rv-nf" }, "Not built yet. It is left out of the deck until you build it."));
    // only a genuine failure (Claude or the network), not missing data, ends up here
    if (!res.ok) return h("div", { class: "rv-item nf" }, head, h("p", { class: "rv-nf" }, "⚠ Couldn't build this slide: " + res.reason),
      h("div", { class: "muted" }, "Try Build again. If it keeps failing, tell me the message above."));

    // data coverage: the slide is always built; this says how much of it the uploaded data actually backs
    const coverage = res.data_status || "full";
    if (coverage !== "full") {
      head.insertBefore(h("span", { class: "pill warn" }, coverage === "none" ? "No data available" : "Partial data"), head.querySelector(".spacer"));
    }
    // this note is for you only: it is NOT written on the slide
    const coverageNote = coverage === "full" ? null : h("div", { class: "tpl-alert" },
      h("strong", {}, coverage === "none" ? "No data available for this slide. " : "Your data only partly covers this slide. "),
      res.data_reason || "",
      h("div", {}, coverage === "none"
        ? "The slide is in the deck as an outline: the topic and what it should cover, with no numbers. Nothing about missing data appears on it. Add the data and rebuild to fill it in."
        : "The slide shows only what your data supports, and doesn't mention the gap. Add the missing data and rebuild to complete it."));

    const field = (label, el) => h("label", {}, label, el);
    const kicker = h("input", { maxlength: "60" }), headline = h("input", { maxlength: "120" });
    const bullets = h("textarea", { rows: String(Math.max(3, res.bullets.length)) });
    kicker.value = res.kicker; headline.value = res.headline; bullets.value = res.bullets.join("\n");
    const save = (body) => async () => { try { await editNew(spec.id, body()); status("Saved"); } catch (err) { status(err.message, "bad"); } };
    kicker.onchange = save(() => ({ kicker: kicker.value }));
    headline.onchange = save(() => ({ headline: headline.value }));
    bullets.onchange = save(() => ({ bullets: bullets.value.split("\n") }));

    const typeSel = h("select");
    CHART_OPTIONS.filter(o => o[0] !== "auto").forEach(([v, label]) => typeSel.add(new Option(label, v)));
    typeSel.value = res.chart ? res.chart.type : "none";
    typeSel.disabled = !res.chart_data;
    typeSel.onchange = async () => {
      try { await editNew(spec.id, { chart_type: typeSel.value }); renderAll(); } catch (err) { status(err.message, "bad"); renderAll(); }
    };
    const notes = [...(res.problems || [])];
    if (res.unverified) notes.push("These numbers were read from the text of your file, not calculated from a spreadsheet, so please check them.");

    return h("div", { class: "rv-item" }, head, coverageNote,
      h("div", { class: "rv-cols" }, h("div", { class: "rv-col" }, field("Section label", kicker), field("Headline", headline), field("Points (one per line)", bullets)),
        h("div", { class: "rv-col" }, field("Chart type", typeSel), res.chart ? chartGrid(res.chart, res.chart)
          : h("div", { class: "muted" }, res.chart_data ? "No chart on this slide." : "This slide has no chart."))),
      notes.length ? h("div", { class: "tpl-alert" }, h("ul", {}, ...notes.map(n => h("li", {}, n)))) : null,
      res.derivation ? h("div", { class: "muted" }, "How this was worked out: " + res.derivation) : null,
      (res.computed || []).length ? h("details", {}, h("summary", { class: "muted" }, "Tables the program calculated"),
        h("ul", {}, ...res.computed.map(t => h("li", {}, `${t.description} — ${t.rows_used} rows used${t.rows_skipped ? `, ${t.rows_skipped} skipped (unusable values)` : ""}`)))) : null);
  }

  function renderReview() {
    const step = $("#tplStep3"), run = TPL.run;
    step.hidden = !(run && run.has_plan);
    if (step.hidden) return;
    $("#tplSummary").textContent = run.summary || "";
    const warn = clear($("#tplWarn"));
    const notes = [...(run.warnings || [])];
    const missing = run.review.reduce((n, s) => n + s.items.filter(i => i.state === "not_found").length, 0);
    notes.push(...(run.data_notes || []));   // new slides the data doesn't fully cover (not written on the slides)
    if (missing) notes.unshift(`${missing} item${missing > 1 ? "s" : ""} had no matching data and still show last period's values (marked ⚠ below).`);
    if (notes.length) warn.append(h("div", { class: "tpl-alert" }, h("strong", {}, "Please check"), h("ul", {}, ...notes.map(n => h("li", {}, n)))));

    const box = clear($("#tplReview"));
    const fresh = newSlidesReview();
    if (fresh) box.append(fresh);
    if (run.slides.removed.length) {
      const names = run.slides.removed.map(n => `${n}${topics()[n] ? " (" + topics()[n] + ")" : ""}`);
      box.append(h("p", { class: "rv-unchanged" }, `Left out of the deck: slide${names.length > 1 ? "s" : ""} ${names.join(", ")}.`));
    }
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
