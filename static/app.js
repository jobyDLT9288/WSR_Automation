"use strict";
const $ = (s, r = document) => r.querySelector(s);
let report = null, templates = [], current = 0, selectedTemplate = null;
const track = $("#track");

// ---------- helpers ----------
async function api(url, opts = {}) {
  if (opts.json !== undefined) {
    opts.body = JSON.stringify(opts.json);
    opts.headers = { "Content-Type": "application/json" };
    delete opts.json;
  }
  const r = await fetch(url, opts);
  if (!r.ok) {
    let msg = r.statusText;
    try { msg = (await r.json()).error || msg; } catch {}
    throw new Error(msg);
  }
  return r;
}
const j = async (url, opts) => (await api(url, opts)).json();
function setStatus(t, bad) { const s = $("#status"); s.textContent = t; s.style.color = bad ? "var(--bad)" : ""; }
const debounce = (fn, ms = 600) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
const totalPanels = () => report.slides.length + 1; // + final page

// ---------- init ----------
(async function init() {
  const data = await j("/api/report");
  report = data.report; templates = data.templates;
  $("#dateBadge").textContent = report.date;
  $("#prevBadge").textContent = data.previous_date ? `Comparing with ${data.previous_date}` : "No earlier report to compare";
  const rt = $("#reportTitle");
  rt.value = report.title;
  rt.addEventListener("input", debounce(() => j("/api/report", { method: "PUT", json: { title: rt.value } })));
  const rp = $("#reportPeriod");
  rp.value = report.period || "";
  rp.addEventListener("input", debounce(() => j("/api/report", { method: "PUT", json: { period: rp.value } })));
  render();
  go(0, false);
})();

function render() {
  track.innerHTML = "";
  report.slides.forEach((s, i) => track.appendChild(buildSlide(s, i)));
  track.appendChild(buildFinal());
  renderDots();
}

function renderDots() {
  const d = $("#dots"); d.innerHTML = "";
  for (let i = 0; i < totalPanels(); i++) {
    const b = document.createElement("button");
    const isFinal = i === report.slides.length;
    b.className = "dot" + (i === current ? " active" : "") + (!isFinal && report.slides[i].accepted ? " done" : "");
    b.title = isFinal ? "Template & export" : `Slide ${i + 1}`;
    b.onclick = () => go(i);
    d.appendChild(b);
  }
}

// ---------- navigation (swipe) ----------
function go(i, animate = true) {
  current = Math.max(0, Math.min(i, totalPanels() - 1));
  track.style.transition = animate ? "" : "none";
  track.style.transform = `translateX(${-current * 100}%)`;
  if (!animate) requestAnimationFrame(() => (track.style.transition = ""));
  const isFinal = current === report.slides.length;
  $("#backBtn").disabled = current === 0;
  $("#nextBtn").style.display = isFinal ? "none" : "";
  $("#finishBtn").style.display = isFinal ? "none" : "";
  $("#nextBtn").textContent = current === report.slides.length - 1 ? "Next slide (new) →" : "Next slide →";
  if (isFinal) refreshFinal();
  renderDots();
  setStatus("");
}
$("#resetBtn").onclick = async () => {
  const n = report.slides.length;
  if (!confirm(`Start this report over?\n\nAll ${n} slide${n > 1 ? "s" : ""} for ${report.date} will be cleared: data, images, ` +
               `Claude's responses, charts and style references. The report title and period are kept.\n\n` +
               `(A backup is kept in the data/_trash and uploads/_trash folders.)`)) return;
  try {
    const r = await j(`/api/reset?date=${report.date}`, { method: "POST" });
    report = r.report; render(); go(0, false); setStatus("Report reset — start again from slide 1");
  } catch (err) { setStatus(err.message, true); }
};
$("#backBtn").onclick = () => go(current - 1);
$("#finishBtn").onclick = () => go(report.slides.length);
$("#nextBtn").onclick = async () => {
  if (current === report.slides.length - 1) {          // last slide -> create a blank one and swipe to it
    const s = await j("/api/slides", { method: "POST" });
    report.slides.push(s);
    const final = track.lastElementChild;
    track.insertBefore(buildSlide(s, report.slides.length - 1), final);
    renumber();
  }
  go(current + 1);
};
function renumber() { track.querySelectorAll(".slide:not(.final) .num").forEach((n, i) => (n.textContent = i + 1)); }

// ---------- slide panel ----------
function buildSlide(s, index) {
  const el = $("#slideTpl").content.firstElementChild.cloneNode(true);
  el.dataset.id = s.id;
  $(".num", el).textContent = index + 1;
  const title = $(".title", el), raw = $(".raw", el);
  title.value = s.title; raw.value = s.raw_text;

  const save = debounce(() => {
    s.title = title.value; s.raw_text = raw.value;
    j(`/api/slides/${s.id}`, { method: "PUT", json: { title: s.title, raw_text: s.raw_text } })
      .then(() => { setStatus("Saved"); loadHistory(el, s); }).catch(e => setStatus(e.message, true));
  });
  raw.oninput = save;
  title.oninput = () => { s.title = title.value; paintPreview(el, s); save(); };

  // import document -> append text
  $(".docFile", el).onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    const fd = new FormData(); fd.append("file", f);
    try {
      const { text, warning } = await j(`/api/slides/${s.id}/extract`, { method: "POST", body: fd });
      raw.value = (raw.value ? raw.value + "\n\n" : "") + text;
      raw.dispatchEvent(new Event("input"));
      setStatus(warning || `Imported ${f.name} ✓`, !!warning);
    } catch (err) { setStatus(err.message, true); }
    e.target.value = "";
  };

  // images
  const imgBox = $(".images", el);
  const imagesChanged = () => paintPreview(el, s);
  s.images.forEach(im => imgBox.appendChild(imageCard(s, im, imagesChanged)));
  $(".imgFile", el).onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    const fd = new FormData(); fd.append("file", f);
    try {
      const im = await j(`/api/slides/${s.id}/images?date=${report.date}`, { method: "POST", body: fd });
      s.images.push(im); imgBox.appendChild(imageCard(s, im, imagesChanged)); imagesChanged();
    } catch (err) { setStatus(err.message, true); }
    e.target.value = "";
  };

  wireStyleRef(el, s);

  $(".delSlide", el).onclick = async () => {
    if (!confirm("Delete this slide and its images?")) return;
    try { await api(`/api/slides/${s.id}`, { method: "DELETE" }); } catch (err) { return setStatus(err.message, true); }
    report.slides = report.slides.filter(x => x.id !== s.id);
    el.remove(); renumber();
    go(Math.min(current, report.slides.length - 1), false);
  };

  // claude
  const chat = $(".chat", el), msg = $(".msg", el);
  s.chat.forEach(t => addBubble(chat, t.role, t.content));
  paintBullets(el, s);
  paintChart(el, s);
  loadHistory(el, s);

  const busy = on => el.querySelectorAll(".compile,.send,.accept,.msg,.offerYes,.offerNo,.addChart,.clearResp").forEach(b => (b.disabled = on));
  async function ask(message) {
    busy(true); setStatus("Claude is thinking…");
    try {
      const r = await j(`/api/slides/${s.id}/chat`, { method: "POST", json: { message } });
      addBubble(chat, "assistant", r.reply);
      Object.assign(s, { bullets: r.bullets, headline: r.headline, accepted: false, chart: r.chart,
                         chart_suggestion: r.chart_suggestion, chart_decision: r.chart_decision });
      paintBullets(el, s); paintChart(el, s); renderDots(); setStatus("");
    } catch (err) { addBubble(chat, "error", err.message); setStatus("", false); }
    busy(false);
  }

  // chart decisions: Claude offers a visualization, the user says yes/no (or adds / removes one later)
  const decide = async d => {
    await j(`/api/slides/${s.id}/chart-decision`, { method: "POST", json: { decision: d } });
    s.chart_decision = d; s.chart_suggestion = ""; if (d === "no") s.chart = null;
    paintChart(el, s);
  };
  $(".clearResp", el).onclick = async () => {
    const what = s.accepted ? "This slide is accepted; clearing removes it from the deck until you compile and accept again.\n\n" : "";
    if (!confirm(`${what}Clear Claude's chat, draft points and chart for this slide? Your data, images and title are kept.`)) return;
    try {
      await api(`/api/slides/${s.id}/clear`, { method: "POST" });
      Object.assign(s, { chat: [], bullets: [], headline: "", accepted: false, chart: null, chart_decision: null, chart_suggestion: "" });
      chat.innerHTML = "";
      paintBullets(el, s); paintChart(el, s); renderDots(); setStatus("Responses cleared");
    } catch (err) { setStatus(err.message, true); }
  };
  $(".offerYes", el).onclick = async () => { await decide("yes"); ask("Yes, please add that chart."); };
  $(".addChart", el).onclick = async () => { await decide("yes"); ask("Please add a chart for this slide's data."); };
  $(".offerNo", el).onclick = () => decide("no").catch(err => setStatus(err.message, true));
  $(".rmChart", el).onclick = () => decide("no").catch(err => setStatus(err.message, true));
  $(".compile", el).onclick = async () => {
    // make sure latest text is saved before compiling
    await j(`/api/slides/${s.id}`, { method: "PUT", json: { title: title.value, raw_text: raw.value } });
    s.title = title.value; s.raw_text = raw.value;
    ask("");
  };
  const send = () => {
    const m = msg.value.trim(); if (!m) return;
    addBubble(chat, "user", m); msg.value = ""; ask(m);
  };
  $(".send", el).onclick = send;
  msg.onkeydown = e => { if (e.key === "Enter") send(); };

  $(".accept", el).onclick = async () => {
    try {
      await j(`/api/slides/${s.id}/accept`, { method: "POST", json: { bullets: s.bullets } });
      s.accepted = true; paintBullets(el, s); renderDots(); setStatus("Slide accepted ✓");
    } catch (err) { setStatus(err.message, true); }
  };
  return el;
}

// ---------- style reference ----------
const LAYOUTS = {
  text_left_visual_right: "Text left, chart / images right", visual_left_text_right: "Chart / images left, text right",
  text_top_visual_bottom: "Text on top, chart / images below", text_only: "Text only, full width", two_column_text: "Text in two columns",
};
const BULLET_STYLES = { dots: "Dots", numbers: "Numbers", cards: "Cards", none: "Plain lines" };
const stylePalette = s => (s.style_ref && s.style_ref.spec ? s.style_ref.spec.palette.map(h => "#" + h) : PALETTE);

function wireStyleRef(el, s) {
  const card = $(".sr-card", el), status = $(".sr-status", el), upload = $(".sr-upload", el);
  const selL = $(".srLayout", el), selB = $(".srBullets", el), sw = $(".sr-swatches", el);
  Object.entries(LAYOUTS).forEach(([k, v]) => selL.add(new Option(v, k)));
  Object.entries(BULLET_STYLES).forEach(([k, v]) => selB.add(new Option(v, k)));

  function paint(error) {
    const ref = s.style_ref, spec = ref && ref.spec;
    card.hidden = !ref; upload.hidden = !!ref;
    if (ref) {
      $(".sr-img", el).src = `/uploads/${report.date}/${ref.file}`;
      status.className = "sr-status " + (spec ? "muted" : "err");
      status.textContent = spec ? (spec.notes || "Style read from the image.")
        : (error || "Claude couldn't read this image's style yet. Try Re-analyze.");
      sw.innerHTML = "";
      if (spec) [spec.background, spec.title_color, spec.accent_color, spec.text_color, ...spec.palette].forEach(h => {
        const d = document.createElement("span"); d.style.background = "#" + h; d.title = "#" + h; sw.appendChild(d);
      });
      selL.disabled = selB.disabled = !spec;
      if (spec) { selL.value = spec.layout; selB.value = spec.bullet_style; }
      $(".srRetry", el).textContent = spec ? "Re-analyze" : "Retry";
    }
    paintChart(el, s);   // chart colours + preview follow the style
  }

  const analyze = async (url, opts) => {
    setStatus("Claude is reading the reference image…");
    try {
      const r = await j(url, opts);
      s.style_ref = r.style_ref; paint(r.error); setStatus(r.error ? "" : "Style applied to this slide ✓");
    } catch (err) { setStatus(err.message, true); }
  };
  $(".styleFile", el).onchange = e => {
    const f = e.target.files[0]; if (!f) return;
    const fd = new FormData(); fd.append("file", f);
    analyze(`/api/slides/${s.id}/style-ref?date=${report.date}`, { method: "POST", body: fd });
    e.target.value = "";
  };
  $(".srRetry", el).onclick = () => analyze(`/api/slides/${s.id}/style-ref/analyze`, { method: "POST" });
  $(".srRemove", el).onclick = async () => {
    try { await api(`/api/slides/${s.id}/style-ref?date=${report.date}`, { method: "DELETE" }); } catch (err) { return setStatus(err.message, true); }
    s.style_ref = null; paint(); setStatus("Style reference removed");
  };
  const tweak = async () => {
    if (!s.style_ref || !s.style_ref.spec) return;
    const change = { layout: selL.value, bullet_style: selB.value };
    try {
      await j(`/api/slides/${s.id}`, { method: "PUT", json: { style_spec: change } });
      Object.assign(s.style_ref.spec, change); paint();
    } catch (err) { setStatus(err.message, true); }
  };
  selL.onchange = selB.onchange = tweak;
  paint();
}

function imageCard(s, im, onChange) {
  const c = document.createElement("div"); c.className = "img-card";
  c.innerHTML = `<img alt=""><textarea rows="3" placeholder="Describe this image (what it shows, why it matters)…"></textarea><button class="btn small danger">✕</button>`;
  $("img", c).src = `/uploads/${report.date}/${im.file}`;
  const ta = $("textarea", c); ta.value = im.description;
  ta.oninput = debounce(() => {
    im.description = ta.value;
    j(`/api/slides/${s.id}`, { method: "PUT", json: { image_descriptions: { [im.file]: ta.value } } });
  });
  $("button", c).onclick = async () => {
    await api(`/api/slides/${s.id}/images/${im.file}?date=${report.date}`, { method: "DELETE" });
    s.images = s.images.filter(x => x.file !== im.file); c.remove(); onChange();
  };
  return c;
}

function addBubble(chat, role, text) {
  const b = document.createElement("div"); b.className = `msg-bubble ${role}`; b.textContent = text;
  chat.appendChild(b); chat.scrollTop = chat.scrollHeight;
}

function paintBullets(el, s) {
  const hl = $(".headline", el);
  hl.value = s.headline || "";
  hl.oninput = () => {
    s.headline = hl.value; s.accepted = false; markAccept(el, s);
    clearTimeout(hl._t);
    hl._t = setTimeout(() => j(`/api/slides/${s.id}`, { method: "PUT", json: { headline: s.headline } }).catch(() => {}), 600);
  };
  const ul = $(".bullets", el); ul.innerHTML = "";
  s.bullets.forEach((b, i) => {
    const li = document.createElement("li");
    li.innerHTML = `<input><button title="Remove">✕</button>`;
    const inp = $("input", li); inp.value = b;
    inp.oninput = () => { s.bullets[i] = inp.value; s.accepted = false; markAccept(el, s); };
    $("button", li).onclick = () => { s.bullets.splice(i, 1); s.accepted = false; paintBullets(el, s); };
    ul.appendChild(li);
  });
  $(".empty", el).style.display = s.bullets.length ? "none" : "";
  markAccept(el, s);
}
function markAccept(el, s) {
  const a = $(".accept", el);
  a.classList.toggle("done", s.accepted);
  a.textContent = s.accepted ? "✓ Accepted (edit to re-confirm)" : "✓ Looks good — accept this slide";
  a.style.display = s.bullets.length ? "" : "none";
  paintPreview(el, s);
}

// live preview of the slide as it will be exported (bullets, chart, images)
function paintPreview(el, s) {
  const wrap = $(".preview-wrap", el), has = s.bullets.length || s.chart;
  wrap.hidden = !has;
  if (!has) return;
  const badge = $(".pv-badge", el);
  badge.textContent = s.accepted ? "✓ Accepted — will be in the deck" : "Draft — accept this slide to include it";
  badge.classList.toggle("ok", s.accepted);
  $(".pv-kicker", el).textContent = s.title || "";
  $(".pv-title", el).textContent = s.headline || s.title || "Untitled slide";
  const ul = $(".pv-bullets", el); ul.innerHTML = "";
  s.bullets.forEach(b => { const li = document.createElement("li"); li.textContent = b; ul.appendChild(li); });
  // follow the slide's style reference: colours, layout and bullet style (mirrors the exporter's rules)
  const st = s.style_ref && s.style_ref.spec, pv = $(".preview", el);
  [...pv.classList].filter(c => /^(lay|bs)-/.test(c)).forEach(c => pv.classList.remove(c));
  pv.classList.toggle("styled", !!st);
  const vars = { "--pv-bg": null, "--pv-title": null, "--pv-accent": null, "--pv-text": null, "--pv-align": null, "--pv-title-scale": null };
  if (st) {
    const visuals = !!(s.chart || s.images.length);
    let lay = st.layout;
    if (!visuals) lay = lay === "two_column_text" ? lay : "text_only";
    else if (lay === "text_only" || lay === "two_column_text") lay = "text_left_visual_right";
    pv.classList.add("lay-" + lay, "bs-" + st.bullet_style);
    Object.assign(vars, { "--pv-bg": "#" + st.background, "--pv-title": "#" + st.title_color, "--pv-accent": "#" + st.accent_color,
      "--pv-text": "#" + st.text_color, "--pv-align": st.title_align, "--pv-title-scale": { small: .8, medium: 1, large: 1.2 }[st.title_size] });
  }
  pv.classList.toggle("no-caps", !!st && !st.uppercase_label);
  for (const [k, v] of Object.entries(vars)) v === null ? pv.style.removeProperty(k) : pv.style.setProperty(k, v);

  const chartBox = $(".pv-chart", el); chartBox.hidden = !s.chart;
  if (s.chart) renderChart(chartBox, s.chart, true, stylePalette(s));
  const imgs = $(".pv-imgs", el); imgs.innerHTML = "";
  s.images.forEach(im => {
    const i = document.createElement("img");
    i.src = `/uploads/${report.date}/${im.file}`; i.alt = im.description || "";
    imgs.appendChild(i);
  });
  imgs.hidden = !s.images.length;
  $(".pv-right", el).hidden = !(s.chart || s.images.length);
}

// ---------- history range ----------
async function loadHistory(el, s) {
  let h;
  try { h = await j(`/api/slides/${s.id}/history`); } catch { return; }
  const box = $(".history", el), note = $(".hist-note", el);
  const mode = $(".histMode", el), from = $(".histFrom", el), to = $(".histTo", el);
  const hist = s.history = h.history;

  if (!h.dates.length) {
    $(".hist-line", el).hidden = true;
    note.textContent = "No earlier data for this slide yet, so there is nothing to compare against.";
    return;
  }
  $(".hist-line", el).hidden = false;
  const fill = (sel, val, fallback) => {
    sel.innerHTML = "";
    h.dates.forEach(d => sel.add(new Option(d, d)));
    sel.value = val && h.dates.includes(val) ? val : fallback;
  };
  fill(from, hist.from, h.dates[0]);
  fill(to, hist.to, h.dates[h.dates.length - 1]);
  mode.value = hist.mode;
  $(".rangeBox", el).hidden = hist.mode !== "range";

  const describe = () => {
    note.textContent = h.used.length
      ? `${h.dates.length} earlier report${h.dates.length > 1 ? "s" : ""} available. Claude will use: ${h.used.join(", ")}.`
      : hist.mode === "off" ? `${h.dates.length} earlier report(s) available, but history is turned off.`
      : `${h.dates.length} earlier report(s) available, but none fall in that range.`;
  };
  describe();

  const save = async () => {
    const next = { mode: mode.value, from: mode.value === "range" ? from.value : null, to: mode.value === "range" ? to.value : null };
    if (next.from && next.to && next.from > next.to) [next.from, next.to] = [next.to, next.from];
    try {
      await j(`/api/slides/${s.id}`, { method: "PUT", json: { history: next } });
      loadHistory(el, s);
    } catch (err) { setStatus(err.message, true); }
  };
  mode.onchange = from.onchange = to.onchange = save;
}

// ---------- chart (offer, preview) ----------
function paintChart(el, s) {
  const hasChart = !!s.chart;
  const offer = !hasChart && s.chart_decision == null && s.chart_suggestion;
  $(".chart-box", el).hidden = !hasChart;
  $(".chart-offer", el).hidden = !offer;
  if (offer) $(".offer-text", el).textContent = "📊 " + s.chart_suggestion;
  $(".addChart", el).hidden = hasChart || !!offer || !s.bullets.length;
  if (hasChart) renderChart($(".chart-box .chart-svg", el), s.chart, false, stylePalette(s));
  paintPreview(el, s);
}

const PALETTE = ["#4f46e5", "#16a34a", "#ea580c", "#0891b2", "#c026d3", "#ca8a04"];
const NS = "http://www.w3.org/2000/svg";
function svg(tag, attrs = {}, text) {
  const n = document.createElementNS(NS, tag);
  for (const [k, v] of Object.entries(attrs)) n.setAttribute(k, v);
  if (text !== undefined) n.textContent = text;   // textContent, never innerHTML: chart text comes from the model
  return n;
}
const short = (t, n) => (t.length > n ? t.slice(0, n - 1) + "…" : t);
const fmt = v => (Math.abs(v) >= 1000 ? v.toLocaleString(undefined, { maximumFractionDigits: 0 }) : +v.toFixed(2) + "");

function renderChart(box, c, compact = false, pal = PALETTE) {
  box.innerHTML = "";
  const W = compact ? 320 : 560, H = compact ? 220 : 280, root = svg("svg", { viewBox: `0 0 ${W} ${H}`, role: "img", "aria-label": c.title || "chart" });
  box.appendChild(root);
  if (c.title) root.appendChild(svg("text", { x: W / 2, y: 16, "text-anchor": "middle", "font-weight": 600 }, c.title));

  if (c.type === "pie") return renderPie(root, c, W, H, compact, pal);

  const multi = c.series.length > 1, L = 52, R = 12, T = c.title ? 30 : 12, B = multi ? 62 : 44;
  const all = c.series.flatMap(s => s.values);
  const lo = Math.min(0, ...all), hi = Math.max(...all, lo + 1);
  const step = niceStep((hi - lo) / 4), top = Math.ceil(hi / step) * step, bot = Math.floor(lo / step) * step;
  const y = v => T + (H - T - B) * (1 - (v - bot) / (top - bot));
  const n = c.categories.length, band = (W - L - R) / n;

  for (let t = bot; t <= top + 1e-9; t += step) {
    root.appendChild(svg("line", { class: "grid", x1: L, x2: W - R, y1: y(t), y2: y(t) }));
    root.appendChild(svg("text", { x: L - 6, y: y(t) + 4, "text-anchor": "end" }, fmt(t)));
  }
  if (c.y_label) root.appendChild(svg("text", { x: 12, y: (T + H - B) / 2, "text-anchor": "middle",
    transform: `rotate(-90 12 ${(T + H - B) / 2})` }, short(c.y_label, 28)));
  c.categories.forEach((cat, i) =>
    root.appendChild(svg("text", { x: L + band * (i + 0.5), y: H - B + 15, "text-anchor": "middle" }, short(cat, band > 70 ? 14 : 8))));

  c.series.forEach((s, si) => {
    const col = pal[si % pal.length];
    if (c.type === "bar") {
      const bw = (band * 0.7) / c.series.length;
      s.values.forEach((v, i) => {
        const x = L + band * i + band * 0.15 + bw * si, y0 = y(Math.max(v, 0)), y1 = y(Math.min(v, 0));
        const r = svg("rect", { x, y: y0, width: bw, height: Math.max(y1 - y0, 1), fill: col, rx: 2 });
        r.appendChild(svg("title", {}, `${s.name}, ${c.categories[i]}: ${fmt(v)}`));
        root.appendChild(r);
        if (n * c.series.length <= 16) root.appendChild(svg("text", { x: x + bw / 2, y: y0 - 3, "text-anchor": "middle" }, fmt(v)));
      });
    } else {
      const pts = s.values.map((v, i) => [L + band * (i + 0.5), y(v)]);
      root.appendChild(svg("polyline", { points: pts.map(p => p.join(",")).join(" "), fill: "none", stroke: col, "stroke-width": 2.5 }));
      pts.forEach(([px, py], i) => {
        const d = svg("circle", { cx: px, cy: py, r: 4, fill: col });
        d.appendChild(svg("title", {}, `${s.name}, ${c.categories[i]}: ${fmt(s.values[i])}`));
        root.appendChild(d);
      });
    }
  });
  root.appendChild(svg("line", { class: "axis", x1: L, x2: W - R, y1: y(0), y2: y(0) }));
  if (multi) legend(root, c.series.map(s => s.name), W / 2, H - 10, true, pal);
}

function niceStep(raw) {
  const p = Math.pow(10, Math.floor(Math.log10(raw || 1))), f = raw / p;
  return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * p;
}

function legend(root, names, cx, y, center, pal) {
  const items = names.map((n, i) => ({ n: short(n, 18), i })), w = 22 + 7 * Math.max(...items.map(x => x.n.length));
  let x = center ? cx - (items.length * w) / 2 : cx;
  items.forEach(({ n, i }) => {
    root.appendChild(svg("rect", { x, y: y - 9, width: 10, height: 10, fill: pal[i % pal.length], rx: 2 }));
    root.appendChild(svg("text", { x: x + 14, y }, n));
    x += w;
  });
}

function renderPie(root, c, W, H, compact, pal) {
  const vals = c.series[0].values, total = vals.reduce((a, b) => a + b, 0) || 1;
  const cx = compact ? 85 : 170, cy = H / 2 + 8, r = compact ? 66 : 95;
  const lx = compact ? 160 : 330, ly = compact ? 70 : 50, lstep = compact ? 18 : 20, lmax = compact ? 16 : 22;
  let a0 = -Math.PI / 2;
  vals.forEach((v, i) => {
    const a1 = a0 + (v / total) * 2 * Math.PI, large = a1 - a0 > Math.PI ? 1 : 0;
    const p = (a, rr) => [cx + rr * Math.cos(a), cy + rr * Math.sin(a)];
    const [x0, y0] = p(a0, r), [x1, y1] = p(a1, r);
    const d = vals.length === 1 ? `M ${cx - r} ${cy} a ${r} ${r} 0 1 0 ${2 * r} 0 a ${r} ${r} 0 1 0 ${-2 * r} 0`
      : `M ${cx} ${cy} L ${x0} ${y0} A ${r} ${r} 0 ${large} 1 ${x1} ${y1} Z`;
    const slice = svg("path", { d, fill: pal[i % pal.length], stroke: "var(--card)", "stroke-width": 2 });
    slice.appendChild(svg("title", {}, `${c.categories[i]}: ${fmt(v)} (${Math.round((v / total) * 100)}%)`));
    root.appendChild(slice);
    a0 = a1;
  });
  c.categories.forEach((cat, i) => {
    const y = ly + i * lstep;
    root.appendChild(svg("rect", { x: lx, y: y - 9, width: 10, height: 10, fill: pal[i % pal.length], rx: 2 }));
    root.appendChild(svg("text", { x: lx + 16, y }, `${short(cat, lmax)} — ${Math.round((vals[i] / total) * 100)}%`));
  });
}

// ---------- final page ----------
function buildFinal() {
  const el = $("#finalTpl").content.firstElementChild.cloneNode(true);
  $(".generate", el).onclick = async () => {
    if (!selectedTemplate) return setStatus("Pick a template first.", true);
    setStatus("Building PowerPoint…");
    try {
      const r = await api(`/api/generate?date=${report.date}`, { method: "POST", json: { template: selectedTemplate } });
      const url = URL.createObjectURL(await r.blob());
      const a = Object.assign(document.createElement("a"), { href: url, download: `WSR_${report.date}.pptx` });
      a.click(); URL.revokeObjectURL(url); setStatus("Downloaded ✓");
    } catch (err) { setStatus(err.message, true); }
  };
  return el;
}
function refreshFinal() {
  const el = track.lastElementChild;
  const box = $(".templates", el); box.innerHTML = "";
  if (!templates.length) box.innerHTML = `<span class="muted">No .pptx files in ppt_templates/ — add one and reload.</span>`;
  templates.forEach(t => {
    const d = document.createElement("div"); d.className = "tpl" + (t === selectedTemplate ? " sel" : "");
    d.textContent = "📊 " + t;
    d.onclick = () => { selectedTemplate = t; refreshFinal(); };
    box.appendChild(d);
  });
  const ol = $(".summary", el); ol.innerHTML = "";
  report.slides.forEach((s, i) => {
    const li = document.createElement("li");
    li.className = s.accepted ? "ok" : "no";
    li.textContent = `${s.title || "(untitled)"}${s.chart ? " 📊" : ""} — ${s.accepted ? "accepted" : "not accepted, will be skipped"}`;
    li.style.cursor = "pointer"; li.onclick = () => go(i);
    ol.appendChild(li);
  });
}
