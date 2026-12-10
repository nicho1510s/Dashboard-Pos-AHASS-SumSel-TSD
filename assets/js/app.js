/* =====================================================================
   Monitoring POS AHASS — Unit Entry & Sales Ability
   Sumber data (dicoba berurutan):
   1. LANGSUNG dari Google Spreadsheet (semua tab "UE POS <BULAN>" terdeteksi otomatis)
   2. data/UE_POS_AHASS.xlsx hasil sinkron GitHub Actions (cadangan)
   3. Data contoh
   ===================================================================== */
(function () {
  const CFG = {
    dataUrl: "data/UE_POS_AHASS.xlsx",
    metaUrl: "data/meta.json",
    configUrl: "config.json",
    checkEveryMin: 5,
    tabPrefix: "UE POS ",
    tabs: null,          // opsional dari config.json: daftar nama tab manual
    liveUrl: null,       // opsional: alamat gviz lain (untuk uji)
  };
  let SHEET_ID = "17uQxNnFVIUxRWOZ4DISYrpUzoD3OQmTq";

  /* ---------------- util ---------------- */
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const nf = new Intl.NumberFormat("id-ID");
  const fInt = (v) => (v == null || !isFinite(v) ? "–" : nf.format(Math.round(v)));
  const fRp = (v) => (v == null || !isFinite(v) ? "–" : "Rp " + nf.format(Math.round(v)));
  const fRpC = (v) => {
    if (v == null || !isFinite(v)) return "–";
    const a = Math.abs(v);
    if (a >= 1e9) return "Rp " + (v / 1e9).toFixed(2).replace(".", ",") + " M";
    if (a >= 1e6) return "Rp " + (v / 1e6).toFixed(1).replace(".", ",") + " jt";
    if (a >= 1e3) return "Rp " + Math.round(v / 1e3) + " rb";
    return "Rp " + Math.round(v);
  };
  const fAxisRp = (v) => fRpC(v).replace("Rp ", "");
  const fPct = (v, d = 1) => (v == null || !isFinite(v) ? "–" : (v * 100).toFixed(d).replace(".", ",") + "%");
  const norm = (s) => String(s ?? "").toLowerCase().replace(/\s+/g, " ").trim();
  const shortName = (p) => String(p).split(" / ")[0].trim();
  const KELAS = ["High", "Middle", "Low"];
  const kColor = (k) => (KELAS.includes(k) ? `var(--k-${k.toLowerCase()})` : "var(--text-secondary)");
  const HARI = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  const sum = (a) => a.reduce((x, y) => x + (y || 0), 0);

  function toNum(v) {
    if (v == null || v === "") return 0;
    if (typeof v === "number") return v;
    if (typeof v === "boolean") return v ? 1 : 0;
    let s = String(v).replace(/rp/i, "").replace(/\s/g, "");
    if (s === "-" || s === "") return 0;
    const pct = s.endsWith("%");
    s = s.replace("%", "");
    if (/,\d{1,2}$/.test(s) || /^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, "").replace(",", ".");
    else s = s.replace(/,/g, "");
    const n = parseFloat(s);
    return isNaN(n) ? 0 : pct ? n / 100 : n;
  }

  /* ---------------- bulan ---------------- */
  const MONTHS = [["JAN"], ["FEB", "PEB"], ["MAR"], ["APR"], ["MEI", "MAY"], ["JUN"], ["JUL"], ["AGU", "AGS", "AGT", "AUG"], ["SEP"], ["OKT", "OCT"], ["NOV", "NOP"], ["DES", "DEC"]];
  const MLABEL = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
  const MFULL = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
  function detectMonth(name) {
    const up = String(name).toUpperCase();
    const ym = up.match(/20\d\d/);
    const toks = up.split(/[^A-Z]+/).filter((t) => t && t !== "UE" && t !== "POS");
    for (const t of toks) {
      for (let m = 0; m < 12; m++) {
        if (MONTHS[m].some((a) => t.startsWith(a))) {
          let y;
          if (ym) y = +ym[0];
          else {
            // tanpa tahun: anggap tahun berjalan; bulan yang "di depan" bulan ini = tahun lalu
            const now = new Date(Date.now() + 7 * 3600e3);
            y = now.getUTCFullYear();
            if (m + 1 > now.getUTCMonth() + 2) y -= 1;
          }
          return { key: `${y}-${String(m + 1).padStart(2, "0")}`, label: MLABEL[m] + (ym ? " " + y : ""), full: MFULL[m] + " " + y, order: y * 12 + m, y, m: m + 1 };
        }
      }
    }
    return null;
  }
  const monthDays = (mo) => (mo && mo.y ? new Date(mo.y, mo.m, 0).getDate() : 31);
  const dayName = (mo, d) => (mo && mo.y ? HARI[new Date(mo.y, mo.m - 1, d).getDay()] + ", " : "") + d + (mo && mo.y ? " " + MLABEL[mo.m - 1] : "");

  /* ---------------- parsing ---------------- */
  function parseSheet(grid) {
    let hr = -1;
    for (let r = 0; r < Math.min(grid.length, 20); r++) {
      if ((grid[r] || []).some((c) => norm(c).includes("nama pos"))) { hr = r; break; }
    }
    const hrows = [hr - 1, hr, hr + 1].filter((r) => r >= 0).map((r) => grid[r] || []);
    const find = (fn) => {
      for (const row of hrows) for (let c = 0; c < row.length; c++) if (typeof row[c] === "string" && fn(norm(row[c]))) return c;
      return -1;
    };
    const col = {
      rank: find((s) => s === "rank"),
      ahass: find((s) => s.includes("no ahass") || s === "ahass"),
      group: find((s) => s === "group" || s === "dealer" || s === "nama dealer"),
      kelas: find((s) => s.includes("kelas")),
      name: find((s) => s.includes("nama pos")),
      total: find((s) => s === "total" || s === "total ue"),
      target: find((s) => s.includes("target")),
      sip: find((s) => s.includes("sip")),
      rev: find((s) => s.includes("revenue")),
    };
    // Cadangan bila judul kolom tidak terbaca (mis. CSV Google menghapus teks di kolom angka)
    if (col.name < 0) {
      const cnt = {};
      grid.slice(0, 120).forEach((row) => (row || []).forEach((v, c) => { if (typeof v === "string" && / \/ /.test(v)) cnt[c] = (cnt[c] || 0) + 1; }));
      const best = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
      if (!best || best[1] < 2) return null;
      col.name = +best[0];
    }
    if (col.kelas < 0) {
      const cnt = {};
      grid.slice(0, 120).forEach((row) => (row || []).forEach((v, c) => { if (typeof v === "string" && /^(high|middle|low)$/i.test(v.trim())) cnt[c] = (cnt[c] || 0) + 1; }));
      const best = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
      if (best) col.kelas = +best[0];
    }
    if (col.total < 0) col.total = col.name + 32;
    if (col.target < 0) col.target = col.name + 33;
    if (col.sip < 0) col.sip = col.name + 35;
    if (col.rev < 0) col.rev = col.name + 36;
    const dayCols = [];
    for (let c = col.name + 1; c < col.total; c++) {
      let d = null;
      for (const row of [grid[hr] || [], grid[hr + 1] || []]) {
        const v = row[c];
        if (typeof v === "number" && v >= 1 && v <= 31 && Number.isInteger(v)) d = v;
        else if (typeof v === "string" && /^\d{1,2}$/.test(v.trim())) d = +v;
      }
      if (d) dayCols.push([d, c]);
    }
    if (!dayCols.length && col.total - col.name === 32) for (let d = 1; d <= 31; d++) dayCols.push([d, col.name + d]);
    const out = [];
    for (let r = hr + 1; r < grid.length; r++) {
      const row = grid[r];
      if (!row) continue;
      const name = row[col.name];
      if (name == null || typeof name !== "string" || !name.trim()) continue;
      const n = norm(name);
      if (n.includes("nama pos") || n.startsWith("total") || n.startsWith("grand") || !/[a-z]/.test(n)) continue;
      let kelas = col.kelas >= 0 ? String(row[col.kelas] ?? "").trim() : "";
      kelas = KELAS.find((k) => k.toLowerCase() === kelas.toLowerCase()) || kelas || "Lainnya";
      const days = new Array(31).fill(null);
      dayCols.forEach(([d, c]) => { const v = row[c]; days[d - 1] = v == null || v === "" ? null : toNum(v); });
      const sipV = col.sip >= 0 ? row[col.sip] : null;
      out.push({
        pos: name.trim().replace(/\s+/g, " "),
        short: shortName(name),
        dealer: col.group >= 0 && row[col.group] ? String(row[col.group]).trim() : (name.split(" / ")[1] || "–").trim(),
        kelas,
        ahass: col.ahass >= 0 && row[col.ahass] != null ? String(row[col.ahass]) : "",
        ue: toNum(row[col.total]),
        target: col.target >= 0 ? toNum(row[col.target]) : 0,
        rev: col.rev >= 0 ? toNum(row[col.rev]) : 0,
        sip: sipV === true || /^(true|ya|yes|sudah|1|✓)$/i.test(String(sipV ?? "").trim()),
        days: dayCols.length ? days : null,
      });
    }
    return out;
  }

  function buildData(sheets) {
    const months = [], recs = [];
    let extra = 0;
    sheets.forEach((sh) => {
      const rows = parseSheet(sh.grid);
      if (!rows || !rows.length) return;
      let m = detectMonth(sh.name);
      if (!m || months.some((x) => x.key === m.key)) m = { key: "sheet:" + sh.name, label: sh.name, full: sh.name, order: 1e9 + extra++ };
      months.push(m);
      rows.forEach((r) => recs.push({ ...r, mkey: m.key }));
    });
    months.sort((a, b) => a.order - b.order);
    return { months, recs };
  }

  /* ---------------- baca langsung dari Google Spreadsheet ---------------- */
  function parseCSV(t) {
    const rows = [];
    let row = [], f = "", q = false;
    for (let i = 0; i < t.length; i++) {
      const c = t[i];
      if (q) { if (c === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
      else if (c === '"') q = true;
      else if (c === ",") { row.push(f); f = ""; }
      else if (c === "\n" || c === "\r") { if (c === "\r" && t[i + 1] === "\n") i++; row.push(f); rows.push(row); row = []; f = ""; }
      else f += c;
    }
    if (f !== "" || row.length) { row.push(f); rows.push(row); }
    return rows.map((r) => r.map((v) => { const x = v.trim(); return x === "" ? null : /^-?\d+$/.test(x) ? +x : x; }));
  }
  const liveBase = () => CFG.liveUrl || `https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq`;
  async function gvizText(sheet) {
    const u = liveBase() + "?tqx=out:csv&headers=0" + (sheet ? "&sheet=" + encodeURIComponent(sheet) : "") + "&_=" + Date.now();
    const r = await fetch(u, { cache: "no-store" });
    if (!r.ok) throw new Error("HTTP " + r.status);
    const t = await r.text();
    if (!t.trim() || /^\s*(<|\/\*|google\.visualization|\))/.test(t)) throw new Error("respon bukan CSV (spreadsheet tidak bisa dibaca langsung)");
    return t;
  }
  const PROBE = ["JAN", "FEB", "MAR", "APR", "MEI", "MAY", "JUN", "JUL", "AGU", "AGS", "AGT", "AUG", "SEP", "OKT", "OCT", "NOV", "NOP", "DES", "DEC"];
  let liveTabs = null;
  // Cari semua tab bulan. Catatan: Google mengembalikan tab PERTAMA bila nama tab tidak ada,
  // jadi tab yang isinya sama dengan tab pertama diperlakukan khusus.
  async function discoverTabs() {
    if (CFG.tabs && CFG.tabs.length) return CFG.tabs.map((n) => ({ sheet: n }));
    const first = await gvizText(null);
    const names = PROBE.map((a) => CFG.tabPrefix + a);
    const res = await Promise.all(names.map((n) => gvizText(n).then((t) => [n, t]).catch(() => [n, null])));
    const unique = [], same = [], seen = new Set([first]);
    res.forEach(([n, t]) => {
      if (t == null) return;
      if (t === first) same.push(n);
      else if (!seen.has(t)) { seen.add(t); unique.push({ sheet: n, text: t }); }
    });
    let firstName = null;
    if (same.length === 1) firstName = same[0];
    else if (same.length > 1) {
      const ids = unique.map((u) => detectMonth(u.sheet)).filter(Boolean).sort((a, b) => a.order - b.order);
      const pick = (m) => same.find((n) => (detectMonth(n) || {}).m === m);
      if (ids.length) {
        // 1) bulan yang "bolong" di tengah, 2) bulan setelah yang terakhir, 3) bulan sebelum yang pertama
        const have = new Set(ids.map((x) => x.order));
        const gaps = [];
        for (let o = ids[0].order + 1; o < ids[ids.length - 1].order; o++) if (!have.has(o)) gaps.push((o % 12) + 1);
        const order = [...gaps, (ids[ids.length - 1].m % 12) + 1, ((ids[0].m + 10) % 12) + 1];
        for (const m of order) { firstName = pick(m); if (firstName) break; }
      }
      if (!firstName) { const now = new Date(Date.now() + 7 * 3600e3); firstName = pick(now.getUTCMonth() + 1) || same[0]; }
    }
    const tabs = [...unique];
    if (firstName) tabs.push({ sheet: firstName, text: first });
    if (!tabs.length) throw new Error("tab 'UE POS <BULAN>' tidak ditemukan");
    return tabs;
  }
  async function loadLive(rediscover) {
    if (!liveTabs || rediscover) liveTabs = await discoverTabs();
    const texts = await Promise.all(liveTabs.map((t) => (t.text ? Promise.resolve(t.text) : gvizText(t.sheet))));
    liveTabs.forEach((t) => delete t.text);
    const data = buildData(liveTabs.map((t, i) => ({ name: t.sheet, grid: parseCSV(texts[i]) })));
    if (!data.months.length) throw new Error("data POS tidak terbaca dari tab spreadsheet");
    let h = 5381;
    texts.join("\u0001").split("").forEach((ch) => { h = ((h * 33) ^ ch.charCodeAt(0)) >>> 0; });
    return { data, sig: liveTabs.map((t) => t.sheet).join("|") + ":" + h };
  }

  function sampleData() {
    const s = window.SAMPLE_SHEET;
    const m = { key: "sheet:contoh", label: "Contoh", full: "Data contoh", order: 0 };
    const recs = s.rows.map(([, ahass, group, kelas, pos, ue, target, rev, sip]) => ({
      pos, short: shortName(pos), dealer: group, kelas, ahass: String(ahass), ue, target, rev, sip, days: null, mkey: m.key,
    }));
    return { months: [m], recs };
  }

  /* ---------------- state ---------------- */
  const st = {
    data: { months: [], recs: [] }, updated: null, sample: false, source: "", loadedAt: null, sig: "", why: [],
    month: "", kelas: "", dealer: "", pos: "", hideZero: true, q: "",
    sortBy: "ue", heat: "ue",
    posSort: { key: "ue", dir: -1 }, dealerSort: { key: "ue", dir: -1 },
  };
  const withM = (r) => ({ ...r, sa: r.ue ? r.rev / r.ue : null, acv: r.target ? r.ue / r.target : null });
  const agg = (rs) => {
    const ue = sum(rs.map((r) => r.ue)), rev = sum(rs.map((r) => r.rev)), target = sum(rs.map((r) => r.target));
    return { ue, rev, target, sa: ue ? rev / ue : null, acv: target ? ue / target : null, n: rs.length, active: rs.filter((r) => r.ue > 0).length, sip: rs.filter((r) => r.sip).length };
  };
  const monthObj = (k) => st.data.months.find((m) => m.key === k);
  const monthIdx = () => st.data.months.findIndex((m) => m.key === st.month);
  const prevMonth = () => { const i = monthIdx(); return i > 0 ? st.data.months[i - 1] : null; };
  const isLatest = () => monthIdx() === st.data.months.length - 1;
  const selPos = () => (st.pos ? st.data.recs.find((r) => r.pos === st.pos) : null);

  // pilihan sesuai dropdown
  const filtered = () => st.data.recs.filter((r) => (!st.kelas || r.kelas === st.kelas) && (!st.dealer || r.dealer === st.dealer) && (!st.pos || r.pos === st.pos));
  // pembanding: jika 1 POS dipilih -> semua POS sekelas; selain itu -> pilihan dropdown
  const peers = () => {
    const p = selPos();
    if (!p) return filtered();
    return st.data.recs.filter((r) => r.kelas === p.kelas);
  };
  const inMonth = (rs, k = st.month) => rs.filter((r) => r.mkey === k).map(withM);

  function dailyOf(rs) {
    const out = new Array(31).fill(null);
    let any = false;
    rs.forEach((r) => r.days && r.days.forEach((v, i) => { if (v != null) { out[i] = (out[i] || 0) + v; any = true; } }));
    return any ? out : null;
  }
  function samePeriodUE(r, ld) {
    if (!r || !r.days) return null;
    return sum(r.days.slice(0, ld));
  }
  // info bulan berjalan: {partial, ld}
  function periodInfo() {
    const mo = monthObj(st.month), ld = lastDay(inMonth(st.data.recs)), n = monthDays(mo);
    return { partial: isLatest() && !!(mo && mo.y) && ld > 0 && ld < n, ld, n };
  }
  function lastDay(rs) {
    let ld = 0;
    rs.forEach((r) => r.days && r.days.forEach((v, i) => { if (v > 0 && i + 1 > ld) ld = i + 1; }));
    return ld;
  }

  /* ---------------- tooltip / toast ---------------- */
  const tip = $("tip");
  function showTip(html, ev) {
    tip.innerHTML = html; tip.classList.add("show");
    const pad = 14, w = tip.offsetWidth, h = tip.offsetHeight;
    let x = ev.clientX + pad, y = ev.clientY + pad;
    if (x + w > innerWidth - 8) x = ev.clientX - w - pad;
    if (y + h > innerHeight - 8) y = ev.clientY - h - pad;
    tip.style.left = x + "px"; tip.style.top = y + "px";
  }
  const hideTip = () => tip.classList.remove("show");
  const tipRows = (title, rows) => `<b>${esc(title)}</b>` + rows.map(([k, v]) => `<div class="row"><span>${esc(k)}</span><span>${v}</span></div>`).join("");
  const posTip = (r) => tipRows(r.short, [["Dealer", esc(r.dealer)], ["Kelas", esc(r.kelas)], ["Unit Entry", fInt(r.ue)], ["Target", fInt(r.target)], ["ACV", fPct(r.acv)], ["Revenue", fRp(r.rev)], ["Sales Ability", fRp(r.sa)]]);
  let toastT;
  function toast(msg) { const t = $("toast"); t.textContent = msg; t.classList.add("show"); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove("show"), 3500); }

  /* ---------------- svg helpers ---------------- */
  const svgNS = "http://www.w3.org/2000/svg";
  function el(tag, attrs = {}, parent) {
    const e = document.createElementNS(svgNS, tag);
    for (const k in attrs) e.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(e);
    return e;
  }
  function niceTicks(max, n = 4) {
    if (!(max > 0)) max = 1;
    const raw = max / n, p = Math.pow(10, Math.floor(Math.log10(raw))), m = raw / p;
    const step = (m <= 1 ? 1 : m <= 2 ? 2 : m <= 2.5 ? 2.5 : m <= 5 ? 5 : 10) * p;
    const top = Math.ceil(max / step) * step, t = [];
    for (let v = 0; v <= top + step / 2; v += step) t.push(v);
    return t;
  }
  const empty = (box, msg) => { box.innerHTML = `<div class="empty">${msg}</div>`; };
  const median = (a) => { const s = [...a].sort((x, y) => x - y), n = s.length; return n ? (n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2) : 0; };
  const showLabel = (n, i) => n <= 13 || i === 0 || (i + 1) % 5 === 0;

  function axes(svg, W, H, m, yt, Y, fmtAxis) {
    const g = el("g", { class: "grid" }, svg);
    yt.forEach((v) => {
      el("line", { x1: m.l, x2: W - m.r, y1: Y(v), y2: Y(v) }, g);
      el("text", { x: m.l - 6, y: Y(v) + 4, "text-anchor": "end" }, svg).textContent = fmtAxis(v);
    });
  }

  /** Grafik batang. opt: labels, values, color, fmt, fmtAxis, name, sel, targets[], ref, refLabel, tipLabel(i), h, ml, valueLabels */
  function barChart(box, o) {
    box.innerHTML = "";
    if (!o.values.some((v) => v)) return empty(box, "Belum ada data.");
    const W = box.clientWidth || 400, H = o.h || 240, m = { l: o.ml || 48, r: 10, t: 18, b: 24 };
    const iw = W - m.l - m.r, ih = H - m.t - m.b;
    const top = Math.max(...o.values.map((v) => v || 0), ...(o.targets || []).map((v) => v || 0), o.ref || 0);
    const yt = niceTicks(top * 1.08), yMax = yt[yt.length - 1];
    const n = o.labels.length, bw = iw / n, Y = (v) => m.t + ih - (v / yMax) * ih;
    const svg = el("svg", { width: W, height: H }, box);
    axes(svg, W, H, m, yt, Y, o.fmtAxis);
    o.values.forEach((v, i) => {
      const w = Math.max(2, Math.min(56, bw * 0.62)), x = m.l + i * bw + (bw - w) / 2;
      const faded = o.sel != null && o.sel >= 0 && o.sel !== i;
      const g = el("g", {}, svg);
      el("rect", { x: m.l + i * bw, y: m.t, width: bw, height: ih, style: "fill:transparent" }, g);
      if (v) {
        el("rect", { x, y: Y(v), width: w, height: Math.max(0, m.t + ih - Y(v)), rx: Math.min(4, w / 3), style: `fill:${o.color};fill-opacity:${faded ? 0.4 : 1}` }, g);
        const tt = o.targets && o.targets[i];
        let ly = Y(v) - 5;
        if (tt && Math.abs(ly - Y(tt)) < 12) ly = Math.min(ly, Y(tt) - 6);
        if (o.valueLabels) el("text", { x: x + w / 2, y: ly, "text-anchor": "middle", class: faded ? "" : "t-strong", style: "font-size:11px" }, g).textContent = o.fmtLabel ? o.fmtLabel(v) : o.fmt(v);
      }
      const t = o.targets && o.targets[i];
      if (t) el("line", { x1: x - 4, x2: x + w + 4, y1: Y(t), y2: Y(t), style: "stroke:var(--text-primary);stroke-width:2;stroke-linecap:round" }, g);
      if (showLabel(n, i)) el("text", { x: x + w / 2, y: H - 6, "text-anchor": "middle" }, svg).textContent = o.labels[i];
      g.addEventListener("mousemove", (e) => {
        const rows = [[o.name, o.fmt(v)]];
        if (t) rows.push(["Target", o.fmt(t)], ["ACV", fPct(v / t)]);
        showTip(tipRows(o.tipLabel ? o.tipLabel(i) : o.labels[i], rows), e);
      });
      g.addEventListener("mouseleave", hideTip);
    });
    if (o.ref) {
      el("line", { x1: m.l, x2: W - m.r, y1: Y(o.ref), y2: Y(o.ref), style: "stroke:var(--text-primary);stroke-dasharray:4 4;stroke-opacity:.7" }, svg);
      el("text", { x: W - m.r, y: Y(o.ref) - 5, "text-anchor": "end", class: "t-strong", style: "paint-order:stroke;stroke:var(--surface-1);stroke-width:3px" }, svg).textContent = o.refLabel || "";
    }
  }

  /** Grafik garis. opt: labels, series[{name,color,values,dash}], fmt, fmtAxis, sel, h, ml, tipLabel(i), ref, refLabel */
  function lineChart(box, o) {
    box.innerHTML = "";
    const all = o.series.flatMap((s) => s.values).filter((v) => v != null);
    if (!all.length) return empty(box, "Belum ada data.");
    const W = box.clientWidth || 400, H = o.h || 240, m = { l: o.ml || 52, r: 14, t: 18, b: 24 };
    const iw = W - m.l - m.r, ih = H - m.t - m.b;
    const yt = niceTicks(Math.max(...all, o.ref || 0) * 1.1), yMax = yt[yt.length - 1];
    const n = o.labels.length;
    const X = (i) => m.l + (n === 1 ? iw / 2 : (i / (n - 1)) * iw), Y = (v) => m.t + ih - (v / yMax) * ih;
    const svg = el("svg", { width: W, height: H }, box);
    if (o.sel != null && o.sel >= 0 && n > 1) {
      const bw = iw / (n - 1);
      const bx = Math.max(m.l, X(o.sel) - bw / 2), bx2 = Math.min(W - m.r, X(o.sel) + bw / 2);
      el("rect", { x: bx, y: m.t, width: Math.max(0, bx2 - bx), height: ih, style: "fill:var(--surface-2)" }, svg);
    }
    axes(svg, W, H, m, yt, Y, o.fmtAxis);
    o.labels.forEach((l, i) => { if (showLabel(n, i)) el("text", { x: X(i), y: H - 6, "text-anchor": "middle" }, svg).textContent = l; });
    if (o.ref) {
      el("line", { x1: m.l, x2: W - m.r, y1: Y(o.ref), y2: Y(o.ref), style: "stroke:var(--text-primary);stroke-dasharray:3 3;stroke-opacity:.6" }, svg);
      el("text", { x: m.l + 4, y: Y(o.ref) - 5 }, svg).textContent = o.refLabel || "";
    }
    o.series.forEach((s) => {
      let d = "";
      s.values.forEach((v, i) => { if (v == null) return; d += (d && s.values[i - 1] != null ? "L" : "M") + X(i).toFixed(1) + "," + Y(v).toFixed(1); });
      el("path", { d, style: `fill:none;stroke:${s.color};stroke-width:2;stroke-linejoin:round;stroke-linecap:round;${s.dash ? "stroke-dasharray:5 4;" : ""}` }, svg);
      if (n <= 13) s.values.forEach((v, i) => { if (v != null) el("circle", { cx: X(i), cy: Y(v), r: s.dash ? 3 : 4, style: `fill:${s.dash ? "var(--surface-1)" : s.color};stroke:${s.dash ? s.color : "var(--surface-1)"};stroke-width:2` }, svg); });
    });
    const cross = el("line", { y1: m.t, y2: m.t + ih, style: "stroke:var(--text-secondary);stroke-width:1;opacity:0;pointer-events:none" }, svg);
    const hit = el("rect", { x: m.l - 10, y: 0, width: iw + 20, height: H, style: "fill:transparent" }, svg);
    hit.addEventListener("mousemove", (e) => {
      const px = e.clientX - svg.getBoundingClientRect().left;
      const i = n === 1 ? 0 : Math.max(0, Math.min(n - 1, Math.round(((px - m.l) / iw) * (n - 1))));
      cross.setAttribute("x1", X(i)); cross.setAttribute("x2", X(i)); cross.style.opacity = 1;
      showTip(tipRows(o.tipLabel ? o.tipLabel(i) : o.labels[i], o.series.filter((s) => s.values[i] != null).map((s) => [s.name, o.fmt(s.values[i])])), e);
    });
    hit.addEventListener("mouseleave", () => { cross.style.opacity = 0; hideTip(); });
  }

  /* ---------------- dropdowns ---------------- */
  function opts(sel, list, cur, allLabel) {
    sel.innerHTML = (allLabel ? `<option value="">${esc(allLabel)}</option>` : "") + list.map(([v, l]) => `<option value="${esc(v)}"${v === cur ? " selected" : ""}>${esc(l)}</option>`).join("");
    sel.classList.toggle("active", !!cur && !!allLabel);
  }
  function renderFilters() {
    const R = st.data.recs;
    opts($("fMonth"), st.data.months.map((m) => [m.key, m.full || m.label]), st.month);
    const kelasList = [...new Set(R.map((r) => r.kelas))].sort((a, b) => ((KELAS.indexOf(a) + 9) % 9) - ((KELAS.indexOf(b) + 9) % 9));
    if (st.kelas && !kelasList.includes(st.kelas)) st.kelas = "";
    opts($("fKelas"), kelasList.map((k) => [k, k]), st.kelas, "Semua kelas");
    const dealers = [...new Set(R.filter((r) => !st.kelas || r.kelas === st.kelas).map((r) => r.dealer))].sort((a, b) => a.localeCompare(b));
    if (st.dealer && !dealers.includes(st.dealer)) st.dealer = "";
    opts($("fDealer"), dealers.map((d) => [d, d]), st.dealer, `Semua dealer (${dealers.length})`);
    const posMap = new Map();
    R.filter((r) => (!st.kelas || r.kelas === st.kelas) && (!st.dealer || r.dealer === st.dealer)).forEach((r) => posMap.set(r.pos, r));
    const posList = [...posMap.values()].sort((a, b) => a.dealer.localeCompare(b.dealer) || a.short.localeCompare(b.short));
    if (st.pos && !posMap.has(st.pos)) st.pos = "";
    const fp = $("fPos");
    if (st.dealer) {
      opts(fp, posList.map((p) => [p.pos, p.short]), st.pos, `Semua POS (${posList.length})`);
    } else {
      let h = `<option value="">Semua POS (${posList.length})</option>`, cur = null;
      posList.forEach((p) => {
        if (p.dealer !== cur) { if (cur !== null) h += "</optgroup>"; cur = p.dealer; h += `<optgroup label="${esc(cur)}">`; }
        h += `<option value="${esc(p.pos)}"${p.pos === st.pos ? " selected" : ""}>${esc(p.short)}</option>`;
      });
      fp.innerHTML = h + (cur !== null ? "</optgroup>" : "");
      fp.classList.toggle("active", !!st.pos);
    }
    $("hideZero").checked = st.hideZero;
    const seg = (box, items, cur, fn) => {
      box.innerHTML = "";
      items.forEach(([v, l]) => { const b = document.createElement("button"); b.textContent = l; b.setAttribute("aria-pressed", String(v === cur)); b.onclick = () => fn(v); box.appendChild(b); });
    };
    seg($("sortSeg"), [["ue", "Urut UE"], ["sa", "Urut SA"], ["acv", "Urut ACV"]], st.sortBy, (v) => { st.sortBy = v; renderAll(); });
    seg($("heatSeg"), [["ue", "Unit Entry"], ["sa", "Sales Ability"], ["acv", "ACV"]], st.heat, (v) => { st.heat = v; renderAll(); });
    const kl = KELAS.filter((k) => kelasList.includes(k)).map((k) => `<span><i style="background:${kColor(k)}"></i>${k}</span>`).join("");
    $("kelasLegend").innerHTML = kl;
  }

  /* ---------------- profil POS ---------------- */
  function renderProfile() {
    const box = $("profile"), p = selPos();
    if (!p) { box.hidden = true; return; }
    box.hidden = false;
    const peersNow = inMonth(st.data.recs.filter((r) => r.kelas === p.kelas)).filter((r) => r.ue > 0);
    const me = inMonth(st.data.recs.filter((r) => r.pos === p.pos))[0];
    const rk = (k) => { if (!me || !me.ue) return "–"; const s = [...peersNow].sort((a, b) => (b[k] ?? -1) - (a[k] ?? -1)); return "#" + (s.findIndex((r) => r.pos === p.pos) + 1); };
    box.innerHTML = `
      <div class="logo" style="background:${kColor(p.kelas)}">${esc(p.kelas[0] || "?")}</div>
      <div>
        <div class="pname">${esc(p.short)}</div>
        <div class="chips">
          <span class="chip">Dealer <b>${esc(p.dealer)}</b></span>
          <span class="chip">Kelas <b>${esc(p.kelas)}</b></span>
          ${p.ahass ? `<span class="chip">No AHASS <b>${esc(p.ahass)}</b></span>` : ""}
          <span class="chip">SIP <b>${me && me.sip ? "✓ Sudah" : "Belum"}</b></span>
        </div>
      </div>
      <div class="rankbox" title="Peringkat di antara POS aktif kelas yang sama, bulan ${esc(monthObj(st.month)?.label)}">
        <div><div class="n">${rk("ue")}</div><div class="l">Peringkat UE<br>dari ${peersNow.length} POS ${esc(p.kelas)}</div></div>
        <div><div class="n">${rk("sa")}</div><div class="l">Peringkat SA<br>dari ${peersNow.length} POS ${esc(p.kelas)}</div></div>
      </div>`;
  }

  /* ---------------- KPI ---------------- */
  function delta(cur, prev, pp, lbl) {
    const pm = prevMonth();
    if (!pm || cur == null || prev == null || (!pp && !prev)) return "";
    const d = pp ? cur - prev : (cur - prev) / prev;
    if (!isFinite(d)) return "";
    const cls = d > 0.0005 ? "up" : d < -0.0005 ? "down" : "";
    const ar = d > 0.0005 ? "▲" : d < -0.0005 ? "▼" : "■";
    const txt = pp ? Math.abs(d * 100).toFixed(1).replace(".", ",") + " pp" : fPct(Math.abs(d));
    return `<span class="${cls}">${ar} ${txt}</span> vs ${esc(lbl || pm.label)}`;
  }
  function renderKpis() {
    const F = filtered(), mo = monthObj(st.month);
    const curR = inMonth(F), cur = agg(curR);
    const pm = prevMonth(), prevR = pm ? inMonth(F, pm.key) : [], prev = pm ? agg(prevR) : {};
    const pi = periodInfo(), ld = pi.ld, nDays = pi.n, partial = pi.partial;
    let ueDelta = delta(cur.ue, prev.ue);
    if (partial) {
      const pv = prevR.every((r) => r.days) && prevR.length ? sum(prevR.map((r) => samePeriodUE(r, ld))) : null;
      ueDelta = pv ? delta(cur.ue, pv, false, `${pm.label} tgl 1–${ld}`) : "";
    }
    const proj = partial ? (cur.ue / ld) * nDays : null;
    const acvCol = (v) => (v == null ? "var(--text-secondary)" : v >= 1 ? "var(--good)" : v >= 0.8 ? "var(--warn)" : "var(--bad)");
    const tiles = [];
    tiles.push(`<div class="kpi hero"><div class="label">Unit Entry${partial ? ` (s/d tgl ${ld})` : ""}</div>
      <div class="value">${fInt(cur.ue)} <small>/ target ${fInt(cur.target)}</small></div>
      <div class="progress"><b style="width:${Math.min(100, (cur.acv || 0) * 100)}%;background:${acvCol(cur.acv)}"></b></div>
      <div class="meta">ACV ${fPct(cur.acv)}${ueDelta ? " · " + ueDelta : ""}</div></div>`);
    const bench = st.pos || st.dealer || st.kelas ? agg(inMonth(st.data.recs.filter((r) => !selPos() ? (!st.kelas || r.kelas === st.kelas) : r.kelas === selPos().kelas))) : null;
    const benchName = selPos() ? "kelas " + selPos().kelas : st.kelas ? "kelas " + st.kelas : "semua POS";
    const showBench = bench && (st.pos || st.dealer);
    tiles.push(`<div class="kpi hero"><div class="label">Sales Ability (Rp/UE)</div>
      <div class="value">${fRp(cur.sa)}</div>
      <div class="meta">${delta(cur.sa, prev.sa) || "&nbsp;"}</div>
      ${showBench ? `<div class="meta">Rata-rata ${esc(benchName)}: <b>${fRp(bench.sa)}</b></div>` : ""}</div>`);
    tiles.push(`<div class="kpi"><div class="label">Revenue${partial ? ` (s/d tgl ${ld})` : ""}</div><div class="value">${fRpC(cur.rev)}</div><div class="meta">${(partial ? "Bulan berjalan" : delta(cur.rev, prev.rev)) || "&nbsp;"}</div></div>`);
    if (partial) {
      tiles.push(`<div class="kpi"><div class="label">Proyeksi UE akhir ${esc(mo.label)}</div><div class="value">${fInt(proj)}</div>
        <div class="meta">${cur.target ? (proj >= cur.target ? `<span class="up">✓ diperkirakan capai target</span>` : `<span class="down">⚠ kurang ±${fInt(cur.target - proj)} unit</span>`) : ""}</div>
        <div class="meta">Laju ${fInt(cur.ue / ld)} UE/hari · perlu ${fInt(Math.max(0, cur.target - cur.ue) / Math.max(1, nDays - ld))}/hari</div></div>`);
    } else {
      const days = ld || (mo && mo.y ? nDays : 0);
      tiles.push(`<div class="kpi"><div class="label">Rata-rata UE per hari</div><div class="value">${days ? fInt(cur.ue / days) : "–"}</div><div class="meta">${days ? days + " hari data" : "Data harian tidak tersedia"}</div></div>`);
    }
    if (!st.pos) tiles.push(`<div class="kpi"><div class="label">POS aktif (UE &gt; 0)</div><div class="value">${cur.active} <small>/ ${cur.n}</small></div><div class="meta">${cur.n - cur.active} POS belum ada UE · SIP ${cur.sip}/${cur.n}</div></div>`);
    $("kpis").innerHTML = tiles.join("");
  }

  /* ---------------- alerts ---------------- */
  function renderAlerts() {
    const ul = $("alerts"), F = filtered(), mo = monthObj(st.month);
    const curR = inMonth(F), act = curR.filter((r) => r.ue > 0);
    const pm = prevMonth();
    const prevMap = pm ? new Map(inMonth(st.data.recs, pm.key).map((r) => [r.pos, r])) : new Map();
    const ld = lastDay(inMonth(st.data.recs));
    const nDays = monthDays(mo), partial = isLatest() && ld > 0 && ld < nDays;
    const items = [];
    const link = (r) => `<a data-pos="${esc(r.pos)}">${esc(r.short)}</a>`;
    const list = (rs, f) => rs.slice(0, 4).map((r) => link(r) + (f ? ` (${f(r)})` : "")).join(", ") + (rs.length > 4 ? ` +${rs.length - 4} lainnya` : "");

    const zero = curR.filter((r) => !r.ue);
    if (zero.length) items.push(["bad", "!", "Tanpa UE", `${zero.length} POS belum ada Unit Entry: ${list(zero)}.`]);
    if (ld >= 4) {
      const idle = act.filter((r) => r.days && [ld - 3, ld - 2, ld - 1].every((i) => !r.days[i]));
      if (idle.length) items.push(["warn", "‖", "Berhenti input", `${idle.length} POS tanpa UE 3 hari terakhir (tgl ${ld - 2}–${ld}): ${list(idle)}.`]);
    }
    if (partial) {
      const behind = act.filter((r) => r.target && (r.ue / ld) * nDays < r.target).sort((a, b) => a.ue / a.target - b.ue / b.target);
      if (behind.length) items.push(["warn", "⚠", "Proyeksi di bawah target", `${behind.length} POS diperkirakan tidak capai target: ${list(behind, (r) => fPct((r.ue / ld) * nDays / r.target, 0))}.`]);
    } else {
      const low = act.filter((r) => r.acv != null && r.acv < 0.8).sort((a, b) => a.acv - b.acv);
      if (low.length) items.push(["warn", "⚠", "ACV < 80%", `${low.length} POS jauh di bawah target: ${list(low, (r) => fPct(r.acv, 0))}.`]);
    }
    if (pm) {
      const ch = act.map((r) => [r, prevMap.get(r.pos)]).filter(([, p]) => p && p.sa && p.ue);
      const saDown = ch.filter(([r, p]) => (r.sa - p.sa) / p.sa < -0.1).sort((a, b) => (a[0].sa - a[1].sa) / a[1].sa - (b[0].sa - b[1].sa) / b[1].sa).map(([r]) => r);
      if (saDown.length && !partial) items.push(["bad", "▼", "SA turun > 10%", `vs ${esc(pm.label)}: ${list(saDown, (r) => "▼ " + fPct(Math.abs((r.sa - prevMap.get(r.pos).sa) / prevMap.get(r.pos).sa), 0))}.`]);
      else if (saDown.length) items.push(["bad", "▼", "SA turun > 10%", `vs ${esc(pm.label)}: ${list(saDown)}.`]);
      if (!partial) {
        const ueDown = ch.filter(([r, p]) => (r.ue - p.ue) / p.ue < -0.1).map(([r]) => r);
        if (ueDown.length) items.push(["bad", "▼", "UE turun > 10%", `vs ${esc(pm.label)}: ${list(ueDown, (r) => "▼ " + fPct(Math.abs((r.ue - prevMap.get(r.pos).ue) / prevMap.get(r.pos).ue), 0))}.`]);
      }
      const saUp = ch.filter(([r, p]) => (r.sa - p.sa) / p.sa > 0.1).map(([r]) => r);
      if (saUp.length) items.push(["good", "▲", "SA naik > 10%", `vs ${esc(pm.label)}: ${list(saUp)}.`]);
    }
    const hit = act.filter((r) => r.acv >= 1);
    if (hit.length) items.push(["good", "✓", "Capai target", `${hit.length} POS sudah ≥ 100% target: ${list(hit.sort((a, b) => b.acv - a.acv), (r) => fPct(r.acv, 0))}.`]);
    if (act.length >= 4 && !st.pos) {
      const mUE = median(act.map((r) => r.ue)), mSA = median(act.map((r) => r.sa));
      const ups = act.filter((r) => r.ue >= mUE && r.sa < mSA).sort((a, b) => b.ue - a.ue);
      if (ups.length) items.push(["", "★", "Peluang upselling", `UE tinggi tapi SA di bawah median (${fRpC(mSA)}): ${list(ups)}.`]);
    }
    $("alertsHint").textContent = `${mo ? mo.full || mo.label : ""}${partial ? ` · data s/d tanggal ${ld}` : ""}`;
    ul.innerHTML = items.length ? items.map(([c, ic, tag, txt]) => `<li class="${c}"><span class="ic">${ic}</span><span><span class="tag">${tag}</span>${txt}</span></li>`).join("")
      : `<li class="good"><span class="ic">✓</span><span>Tidak ada catatan — semua POS pada pilihan ini dalam kondisi baik.</span></li>`;
    ul.querySelectorAll("a[data-pos]").forEach((a) => (a.onclick = () => pickPos(a.dataset.pos)));
  }

  /* ---------------- tren bulanan ---------------- */
  function renderMonthly() {
    const F = filtered(), ms = st.data.months, labels = ms.map((m) => m.label), sel = monthIdx();
    const p = selPos();
    const color = p ? kColor(p.kelas) : st.kelas ? kColor(st.kelas) : "var(--main)";
    const per = ms.map((m) => agg(F.filter((r) => r.mkey === m.key)));
    barChart($("chUE"), {
      labels, values: per.map((a) => (a.n ? a.ue : null)), targets: per.map((a) => a.target), color, sel,
      fmt: fInt, fmtAxis: fInt, name: "Unit Entry", valueLabels: ms.length <= 12, fmtLabel: fInt, tipLabel: (i) => ms[i].full || ms[i].label,
    });
    const series = [{ name: p ? p.short : "Pilihan", color, values: per.map((a) => (a.ue ? a.sa : null)) }];
    let leg = `<span><i class="line" style="border-color:${color}"></i>${esc(p ? p.short : st.dealer || st.kelas || "Semua POS")}</span>`;
    if (st.pos || st.dealer) {
      const bRecs = st.data.recs.filter((r) => (p ? r.kelas === p.kelas : !st.kelas || r.kelas === st.kelas));
      const bName = p ? "Rata-rata kelas " + p.kelas : st.kelas ? "Rata-rata kelas " + st.kelas : "Rata-rata semua POS";
      series.push({ name: bName, color: "var(--text-secondary)", dash: true, values: ms.map((m) => agg(bRecs.filter((r) => r.mkey === m.key)).sa) });
      leg += `<span><i class="dash" style="color:var(--text-secondary)"></i>${esc(bName)}</span>`;
    }
    $("saLegend").innerHTML = leg;
    lineChart($("chSA"), { labels, series, fmt: fRp, fmtAxis: fAxisRp, sel, ml: 56, tipLabel: (i) => ms[i].full || ms[i].label });
  }

  /* ---------------- harian & progres ---------------- */
  function renderDaily() {
    const mo = monthObj(st.month), curR = inMonth(filtered());
    const daily = dailyOf(curR), nDays = monthDays(mo);
    $("dailyTitle").textContent = `Unit Entry harian — ${mo ? mo.full || mo.label : ""}`;
    const p = selPos(), color = p ? kColor(p.kelas) : st.kelas ? kColor(st.kelas) : "var(--main)";
    if (!daily) { empty($("chDaily"), "Data harian (kolom tanggal 1–31) tidak tersedia."); empty($("chPace"), "Data harian tidak tersedia."); $("paceLegend").innerHTML = ""; return; }
    const ld = lastDay(curR), vals = daily.slice(0, nDays);
    const used = vals.slice(0, ld || nDays), avg = sum(used) / Math.max(1, used.length);
    barChart($("chDaily"), {
      labels: vals.map((_, i) => String(i + 1)), values: vals.map((v) => v || 0), color, fmt: fInt, fmtAxis: fInt, name: "Unit Entry",
      ref: avg, refLabel: "rata-rata " + avg.toFixed(1).replace(".", ","), tipLabel: (i) => dayName(mo, i + 1), h: 240, ml: 40,
    });
    // progres kumulatif
    const target = sum(curR.map((r) => r.target));
    const upto = ld || nDays;
    let c = 0;
    const cum = vals.map((v, i) => (i < upto ? (c += v || 0) : null));
    const series = [{ name: "Aktual (kumulatif)", color, values: cum }];
    let leg = `<span><i class="line" style="border-color:${color}"></i>Aktual</span>`;
    if (target) {
      series.push({ name: "Laju target", color: "var(--text-secondary)", dash: true, values: vals.map((_, i) => (target * (i + 1)) / nDays) });
      leg += `<span><i class="dash" style="color:var(--text-secondary)"></i>Laju target</span>`;
    }
    const partial = isLatest() && ld > 0 && ld < nDays;
    if (partial) {
      const rate = c / ld;
      series.push({ name: "Proyeksi", color, dash: true, values: vals.map((_, i) => (i + 1 >= ld ? c + rate * (i + 1 - ld) : null)) });
      leg += `<span><i class="dash" style="color:${color}"></i>Proyeksi</span>`;
    }
    $("paceLegend").innerHTML = leg;
    $("paceHint").textContent = target ? `Target bulan ini ${fInt(target)} UE. ${partial ? `Data s/d tanggal ${ld}.` : ""}` : "Akumulasi UE harian.";
    lineChart($("chPace"), { labels: vals.map((_, i) => String(i + 1)), series, fmt: fInt, fmtAxis: fInt, ml: 48, tipLabel: (i) => dayName(mo, i + 1) });
  }

  /* ---------------- peringkat (butterfly) ---------------- */
  function scopeRows() {
    const rows = inMonth(peers());
    return st.hideZero ? rows.filter((r) => r.ue > 0 || r.pos === st.pos) : rows;
  }
  function renderRank() {
    const box = $("rank"), rows = scopeRows().filter((r) => r.ue > 0);
    const p = selPos();
    $("rankHint").textContent = p ? `Dibandingkan dengan ${rows.length} POS aktif kelas ${p.kelas}. Garis hitam = target.` : `${rows.length} POS aktif. Kiri: Unit Entry (garis hitam = target). Kanan: Sales Ability.`;
    if (!rows.length) return empty(box, "Belum ada POS dengan Unit Entry.");
    box.innerHTML = "";
    rows.sort((a, b) => (b[st.sortBy] ?? -1) - (a[st.sortBy] ?? -1));
    const W = box.clientWidth || 600, rowH = 26, top = 24, labW = Math.min(200, W * 0.32), gap = 16, pw = (W - labW - gap - 6) / 2;
    const svg = el("svg", { width: W, height: top + rows.length * rowH + 4 }, box);
    const ueMax = Math.max(...rows.map((r) => Math.max(r.ue, r.target))) || 1, saMax = Math.max(...rows.map((r) => r.sa)) || 1;
    const x0 = labW, x1 = labW + pw + gap;
    el("text", { x: x0, y: 13, class: "t-strong", style: "font-weight:600" }, svg).textContent = "Unit Entry";
    el("text", { x: x1, y: 13, class: "t-strong", style: "font-weight:600" }, svg).textContent = "Sales Ability";
    rows.forEach((r, i) => {
      const y = top + i * rowH, me = r.pos === st.pos, dim = p && !me;
      const g = el("g", { style: "cursor:pointer" }, svg);
      el("rect", { x: 0, y, width: W, height: rowH, rx: 4, style: me ? "fill:color-mix(in srgb, var(--main) 16%, transparent)" : "fill:transparent" }, g);
      el("text", { x: labW - 8, y: y + rowH / 2 + 4, "text-anchor": "end", class: "t-strong", style: me ? "font-weight:700" : "" }, g).textContent = `${i + 1}. ` + (r.short.length > 26 ? r.short.slice(0, 25) + "…" : r.short);
      const bh = 12, by = y + (rowH - bh) / 2;
      const uw = Math.max(2, (r.ue / ueMax) * (pw - 46));
      el("rect", { x: x0, y: by, width: uw, height: bh, rx: 3, style: `fill:${kColor(r.kelas)};fill-opacity:${dim ? 0.35 : 1}` }, g);
      if (r.target) { const tx = x0 + (r.target / ueMax) * (pw - 46); el("line", { x1: tx, x2: tx, y1: by - 3, y2: by + bh + 3, style: "stroke:var(--text-primary);stroke-width:2" }, g); }
      el("text", { x: x0 + uw + 6, y: by + bh - 2, class: me ? "t-strong" : "" }, g).textContent = fInt(r.ue);
      const sw = Math.max(2, (r.sa / saMax) * (pw - 56));
      el("rect", { x: x1, y: by, width: sw, height: bh, rx: 3, style: `fill:${kColor(r.kelas)};fill-opacity:${dim ? 0.25 : 0.6}` }, g);
      el("text", { x: x1 + sw + 6, y: by + bh - 2, class: me ? "t-strong" : "" }, g).textContent = fRpC(r.sa);
      g.addEventListener("mousemove", (e) => showTip(posTip(r), e));
      g.addEventListener("mouseleave", hideTip);
      g.addEventListener("click", () => pickPos(r.pos));
    });
    if (p) { const i = rows.findIndex((r) => r.pos === st.pos); if (i > 6) box.scrollTop = top + (i - 5) * rowH; }
  }

  /* ---------------- kuadran ---------------- */
  function renderQuad() {
    const box = $("quad"), pts = scopeRows().filter((r) => r.ue > 0 && r.sa != null);
    if (!pts.length) return empty(box, "Belum ada POS dengan Unit Entry.");
    box.innerHTML = "";
    const W = box.clientWidth || 600, H = Math.max(380, Math.min(500, W * 0.75)), m = { l: 60, r: 16, t: 14, b: 40 };
    const iw = W - m.l - m.r, ih = H - m.t - m.b;
    const xt = niceTicks(Math.max(...pts.map((p) => p.ue)) * 1.05, 5), yt = niceTicks(Math.max(...pts.map((p) => p.sa)) * 1.08, 5);
    const xMax = xt[xt.length - 1], yMax = yt[yt.length - 1];
    const X = (v) => m.l + (v / xMax) * iw, Y = (v) => m.t + ih - (v / yMax) * ih;
    const maxRev = Math.max(...pts.map((p) => p.rev)) || 1, R = (v) => 5 + Math.sqrt(v / maxRev) * 12;
    const svg = el("svg", { width: W, height: H }, box);
    const g = el("g", { class: "grid" }, svg);
    yt.forEach((v) => { el("line", { x1: m.l, x2: W - m.r, y1: Y(v), y2: Y(v) }, g); el("text", { x: m.l - 6, y: Y(v) + 4, "text-anchor": "end" }, svg).textContent = fAxisRp(v); });
    xt.forEach((v) => { el("text", { x: X(v), y: H - m.b + 16, "text-anchor": "middle" }, svg).textContent = fInt(v); });
    el("text", { x: m.l + iw / 2, y: H - 4, "text-anchor": "middle", class: "t-strong" }, svg).textContent = "Unit Entry →";
    el("text", { x: 12, y: m.t + ih / 2, transform: `rotate(-90 12 ${m.t + ih / 2})`, "text-anchor": "middle", class: "t-strong" }, svg).textContent = "Sales Ability →";
    const mx = median(pts.map((p) => p.ue)), my = median(pts.map((p) => p.sa));
    const ql = { style: "stroke:var(--text-secondary);stroke-dasharray:4 4" };
    el("line", { x1: X(mx), x2: X(mx), y1: m.t, y2: m.t + ih, ...ql }, svg);
    el("line", { x1: m.l, x2: W - m.r, y1: Y(my), y2: Y(my), ...ql }, svg);
    [[W - m.r - 6, m.t + 12, "end", "★ UE & SA tinggi"], [m.l + 6, m.t + 12, "start", "SA tinggi, UE rendah"], [W - m.r - 6, m.t + ih - 8, "end", "UE tinggi, SA rendah → upselling"], [m.l + 6, m.t + ih - 8, "start", "Perlu perhatian"]]
      .forEach(([x, y, a, t]) => { el("text", { x, y, "text-anchor": a, style: "font-weight:600" }, svg).textContent = t; });
    const p = selPos();
    [...pts].sort((a, b) => (a.pos === st.pos) - (b.pos === st.pos) || b.rev - a.rev).forEach((d) => {
      const me = d.pos === st.pos;
      const c = el("circle", { cx: X(d.ue), cy: Y(d.sa), r: R(d.rev), style: `fill:${kColor(d.kelas)};fill-opacity:${p && !me ? 0.3 : 0.85};stroke:${me ? "var(--text-primary)" : "var(--surface-1)"};stroke-width:${me ? 3 : 2};cursor:pointer` }, svg);
      c.addEventListener("mousemove", (e) => showTip(posTip(d), e));
      c.addEventListener("mouseleave", hideTip);
      c.addEventListener("click", () => pickPos(d.pos));
    });
    const lab = new Set(p ? pts.filter((d) => d.pos === st.pos) : [...[...pts].sort((a, b) => b.sa - a.sa).slice(0, 3), ...[...pts].sort((a, b) => b.ue - a.ue).slice(0, 2)]);
    const placed = [];
    lab.forEach((d) => {
      const right = X(d.ue) < W - 150;
      let ly = Y(d.sa) + 4;
      const lx = X(d.ue) + (right ? 1 : -1) * (R(d.rev) + 4);
      while (placed.some(([px, py]) => Math.abs(py - ly) < 13 && Math.abs(px - lx) < 110)) ly += 13;
      placed.push([lx, ly]);
      el("text", { x: lx, y: ly, "text-anchor": right ? "start" : "end", class: "t-strong", style: "font-weight:600;pointer-events:none;paint-order:stroke;stroke:var(--surface-1);stroke-width:3px" }, svg).textContent = d.short.replace(/^pos (service )?/i, "");
    });
  }

  /* ---------------- heatmap ---------------- */
  function renderHeat() {
    const box = $("heat"), ms = st.data.months, met = st.heat, src = peers();
    const by = new Map();
    src.forEach((r) => {
      if (!by.has(r.pos)) by.set(r.pos, { pos: r.pos, short: r.short, dealer: r.dealer, kelas: r.kelas, m: {} });
      by.get(r.pos).m[r.mkey] = withM(r);
    });
    let rows = [...by.values()];
    if (st.hideZero) rows = rows.filter((p) => p.pos === st.pos || Object.values(p.m).some((r) => r.ue > 0));
    if (!rows.length) return empty(box, "Tidak ada POS untuk ditampilkan.");
    const val = (r) => (!r ? null : met === "ue" ? r.ue : met === "acv" ? r.acv : r.sa);
    const fmt = met === "ue" ? fInt : met === "acv" ? (v) => fPct(v, 0) : fAxisRp;
    rows.sort((a, b) => (val(b.m[st.month]) ?? -1) - (val(a.m[st.month]) ?? -1));
    const vals = rows.flatMap((p) => ms.map((m) => val(p.m[m.key]))).filter((v) => v > 0).sort((a, b) => a - b);
    const rank = (v) => { let lo = 0, hi = vals.length; while (lo < hi) { const mid = (lo + hi) >> 1; vals[mid] < v ? (lo = mid + 1) : (hi = mid); } return vals.length > 1 ? lo / (vals.length - 1) : 0.5; };
    const color = (v) => {
      if (met === "acv") {
        const d = Math.max(-1, Math.min(1, (v - 1) / 0.3)), pct = Math.round(Math.abs(d) * 85);
        return [`color-mix(in srgb, ${d < 0 ? "var(--bad)" : "var(--k-high)"} ${pct}%, var(--surface-2))`, pct > 55 ? "#fff" : "var(--text-primary)"];
      }
      const i = Math.min(5, Math.floor(rank(v) * 0.999 * 6));
      return [`var(--seq-${i})`, `var(--st-${i})`];
    };
    const pm = prevMonth(), pi = periodInfo(), lfl = pi.partial && met !== "sa";
    let h = `<table class="heat"><thead><tr><th class="l">POS</th>` + ms.map((m) => `<th style="text-align:center${m.key === st.month ? ";color:var(--text-primary)" : ""}">${esc(m.label)}</th>`).join("") + (pm ? `<th>Δ vs ${esc(pm.label)}${lfl ? `<br><small>tgl 1–${pi.ld}</small>` : ""}</th>` : "") + `</tr></thead><tbody>`;
    rows.forEach((p) => {
      h += `<tr data-pos="${esc(p.pos)}" class="${p.pos === st.pos ? "sel" : ""}"><td class="l"><span class="dot" style="background:${kColor(p.kelas)}"></span><span class="pos-name">${esc(p.short)}</span><div class="pos-sub">${esc(p.dealer)} · ${esc(p.kelas)}</div></td>`;
      ms.forEach((m) => {
        const v = val(p.m[m.key]);
        const ol = m.key === st.month ? "box-shadow:inset 0 0 0 2px var(--text-primary);" : "";
        if (!v) { h += `<td style="text-align:center;color:var(--text-secondary);background:var(--surface-2);${ol}">–</td>`; return; }
        const [bg, fg] = color(v);
        h += `<td style="text-align:center;background:${bg};color:${fg};${ol}">${fmt(v)}</td>`;
      });
      if (pm) {
        const c = val(p.m[st.month]);
        let pv = val(p.m[pm.key]);
        if (lfl) { const su = samePeriodUE(p.m[pm.key], pi.ld); pv = su == null ? null : met === "ue" ? su : p.m[pm.key].target ? su / p.m[pm.key].target : null; }
        if (lfl && met === "acv") pv = null; // ACV bulan berjalan belum sebanding
        if (c && pv) {
          const d = met === "acv" ? c - pv : (c - pv) / pv;
          h += `<td class="${d >= 0 ? "up" : "down"}">${d >= 0 ? "▲" : "▼"} ${met === "acv" ? Math.abs(d * 100).toFixed(1).replace(".", ",") + " pp" : fPct(Math.abs(d))}</td>`;
        } else h += `<td style="color:var(--text-secondary)">–</td>`;
      }
      h += "</tr>";
    });
    box.innerHTML = h + "</tbody></table>";
    box.querySelectorAll("tr[data-pos]").forEach((tr) => (tr.onclick = () => pickPos(tr.dataset.pos)));
  }

  /* ---------------- tabel ---------------- */
  function sortable(table, cols, rows, ss, onRow, selKey) {
    const c = cols.find((x) => x.key === ss.key) || cols[0];
    rows.sort((a, b) => {
      const va = c.sort ? c.sort(a) : a[c.key], vb = c.sort ? c.sort(b) : b[c.key];
      if (typeof va === "string" || typeof vb === "string") return String(va ?? "").localeCompare(String(vb ?? "")) * ss.dir;
      return ((va ?? -Infinity) - (vb ?? -Infinity)) * ss.dir;
    });
    table.innerHTML = `<thead><tr>` + cols.map((x) => `<th class="${x.l ? "l" : ""}" data-k="${x.key}" ${x.key === ss.key ? `aria-sort="${ss.dir > 0 ? "ascending" : "descending"}"` : ""}>${x.label}</th>`).join("") + `</tr></thead><tbody>` +
      rows.map((r, i) => `<tr data-i="${i}" class="${selKey && selKey(r) ? "sel" : ""}">` + cols.map((x) => `<td class="${x.l ? "l" : ""}">${x.render ? x.render(r) : esc(r[x.key])}</td>`).join("") + "</tr>").join("") + "</tbody>";
    table.querySelectorAll("th").forEach((th) => (th.onclick = () => { if (ss.key === th.dataset.k) ss.dir *= -1; else { ss.key = th.dataset.k; ss.dir = -1; } renderAll(); }));
    if (onRow) table.querySelectorAll("tbody tr").forEach((tr) => (tr.onclick = () => onRow(rows[+tr.dataset.i])));
  }

  let tableRows = [];
  function renderTable() {
    const pm = prevMonth(), q = norm(st.q);
    const prevMap = pm ? new Map(inMonth(st.data.recs, pm.key).map((r) => [r.pos, r])) : new Map();
    let rows = scopeRows();
    const bySA = rows.filter((r) => r.sa != null).sort((a, b) => b.sa - a.sa), byUE = rows.filter((r) => r.ue > 0).sort((a, b) => b.ue - a.ue);
    const rSA = new Map(bySA.map((r, i) => [r.pos, i + 1])), rUE = new Map(byUE.map((r, i) => [r.pos, i + 1]));
    const pi = periodInfo();
    rows = rows.map((r) => {
      const p = prevMap.get(r.pos);
      const pu = pi.partial ? samePeriodUE(p, pi.ld) : p && p.ue;
      return { ...r, rUE: rUE.get(r.pos) ?? null, rSA: rSA.get(r.pos) ?? null, dUE: pu && r.ue ? (r.ue - pu) / pu : null, dSA: p && p.sa && r.sa ? (r.sa - p.sa) / p.sa : null };
    }).filter((r) => !q || norm(r.pos).includes(q) || norm(r.ahass).includes(q) || norm(r.dealer).includes(q));
    tableRows = rows;
    $("tableHint").textContent = `${rows.length} POS · ${monthObj(st.month)?.full || ""}${selPos() ? " · dibandingkan dengan POS sekelas" : ""} · klik kolom untuk mengurutkan`;
    const dl = (v) => (v == null ? "–" : `<span class="${v >= 0 ? "up" : "down"}">${v >= 0 ? "▲" : "▼"} ${fPct(Math.abs(v))}</span>`);
    const acvBar = (v) => { if (v == null) return "–"; const c = v >= 1 ? "var(--good)" : v >= 0.8 ? "var(--warn)" : "var(--bad)"; return `${fPct(v)}<span class="bar"><b style="width:${Math.min(100, v * 100)}%;background:${c}"></b></span>`; };
    sortable($("posTable"), [
      { key: "short", label: "POS", l: true, render: (r) => `<span class="dot" style="background:${kColor(r.kelas)}"></span><span class="pos-name">${esc(r.short)}</span><div class="pos-sub">${esc(r.dealer)} · ${esc(r.kelas)}${r.ahass ? " · " + esc(r.ahass) : ""}</div>` },
      { key: "ue", label: "Unit Entry", render: (r) => `<b>${fInt(r.ue)}</b>` },
      { key: "rUE", label: "#UE", sort: (r) => (r.rUE == null ? -1e9 : -r.rUE), render: (r) => r.rUE ?? "–" },
      { key: "dUE", label: pm ? `Δ UE vs ${esc(pm.label)}${pi.partial ? ` (tgl 1–${pi.ld})` : ""}` : "Δ UE", render: (r) => dl(r.dUE) },
      { key: "target", label: "Target", render: (r) => fInt(r.target) },
      { key: "acv", label: "ACV", render: (r) => acvBar(r.acv) },
      { key: "sa", label: "Sales Ability", render: (r) => `<b>${fRp(r.sa)}</b>` },
      { key: "rSA", label: "#SA", sort: (r) => (r.rSA == null ? -1e9 : -r.rSA), render: (r) => r.rSA ?? "–" },
      { key: "dSA", label: pm ? `Δ SA vs ${esc(pm.label)}` : "Δ SA", render: (r) => dl(r.dSA) },
      { key: "rev", label: "Revenue", render: (r) => fRpC(r.rev) },
      { key: "sip", label: "SIP", sort: (r) => (r.sip ? 1 : 0), render: (r) => (r.sip ? `<span class="badge ok">✓ Sudah</span>` : `<span class="badge">Belum</span>`) },
    ], rows, st.posSort, (r) => pickPos(r.pos), (r) => r.pos === st.pos);
  }

  function renderDealers() {
    const rows = inMonth(st.data.recs.filter((r) => !st.kelas || r.kelas === st.kelas));
    const by = new Map();
    rows.forEach((r) => { if (!by.has(r.dealer)) by.set(r.dealer, []); by.get(r.dealer).push(r); });
    const list = [...by.entries()].map(([dealer, rs]) => ({ dealer, ...agg(rs) }));
    sortable($("dealerTable"), [
      { key: "dealer", label: "Dealer", l: true, render: (r) => `<span class="pos-name">${esc(r.dealer)}</span>` },
      { key: "active", label: "POS aktif", render: (r) => `${r.active} / ${r.n}` },
      { key: "ue", label: "Unit Entry", render: (r) => `<b>${fInt(r.ue)}</b>` },
      { key: "target", label: "Target", render: (r) => fInt(r.target) },
      { key: "acv", label: "ACV", render: (r) => fPct(r.acv) },
      { key: "sa", label: "Sales Ability", render: (r) => `<b>${fRp(r.sa)}</b>` },
      { key: "rev", label: "Revenue", render: (r) => fRpC(r.rev) },
    ], list, st.dealerSort, (r) => { st.dealer = r.dealer; st.pos = ""; renderAll(); scrollTo({ top: 0, behavior: "smooth" }); }, (r) => r.dealer === st.dealer);
  }

  /* ---------------- render utama & URL ---------------- */
  function writeHash() {
    const p = new URLSearchParams();
    if (st.month) p.set("bulan", st.month);
    if (st.kelas) p.set("kelas", st.kelas);
    if (st.dealer) p.set("dealer", st.dealer);
    if (st.pos) p.set("pos", st.pos);
    history.replaceState(null, "", location.pathname + location.search + (p.toString() ? "#" + p.toString() : ""));
  }
  function readHash() {
    const p = new URLSearchParams(location.hash.slice(1));
    return { month: p.get("bulan") || "", kelas: p.get("kelas") || "", dealer: p.get("dealer") || "", pos: p.get("pos") || "" };
  }
  function pickPos(pos) {
    const r = st.data.recs.find((x) => x.pos === pos);
    if (!r) return;
    st.pos = pos; st.kelas = r.kelas; st.dealer = r.dealer;
    renderAll();
    scrollTo({ top: 0, behavior: "smooth" });
  }

  function renderAll() {
    hideTip();
    renderFilters();
    writeHash();
    renderProfile();
    renderKpis();
    renderAlerts();
    renderMonthly();
    renderDaily();
    renderRank();
    renderQuad();
    renderHeat();
    renderTable();
    renderDealers();
  }

  /* ---------------- data & sinkron ---------------- */
  function syncText() {
    if (st.sample) return "Data contoh — spreadsheet belum terbaca";
    let t = "Sumber: Google Spreadsheet";
    if (st.source === "live") {
      t += " (langsung) · dimuat " + new Date(st.loadedAt).toLocaleTimeString("id-ID", { timeZone: "Asia/Jakarta", hour: "2-digit", minute: "2-digit" }) + " WIB · cek otomatis tiap " + CFG.checkEveryMin + " menit";
    } else if (st.updated) {
      const d = new Date(st.updated);
      const mins = Math.round((Date.now() - d) / 60000);
      const rel = mins < 1 ? "baru saja" : mins < 60 ? mins + " menit lalu" : mins < 1440 ? Math.round(mins / 60) + " jam lalu" : Math.round(mins / 1440) + " hari lalu";
      t += " · diperbarui " + d.toLocaleString("id-ID", { timeZone: "Asia/Jakarta", day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" }) + " WIB (" + rel + ")";
    }
    const nPos = new Set(st.data.recs.map((r) => r.pos)).size;
    return t + ` · ${st.data.months.length} bulan · ${nPos} POS`;
  }

  function applyData(data, keepFilters) {
    st.data = data;
    const real = data.months.filter((m) => m.order < 1e9);
    const latest = (real.length ? real : data.months)[(real.length ? real : data.months).length - 1].key;
    const h = keepFilters ? { month: st.month, kelas: st.kelas, dealer: st.dealer, pos: st.pos } : readHash();
    st.month = data.months.some((m) => m.key === h.month) ? h.month : latest;
    st.kelas = h.kelas; st.dealer = h.dealer; st.pos = h.pos;
    $("syncInfo").textContent = syncText();
    $("liveDot").className = "live-dot " + (st.sample ? "warn" : "ok");
    document.body.classList.remove("loading");
    $("loader").hidden = true;
    const b = $("banner");
    if (!checkCss()) { renderAll(); return; }
    b.hidden = !st.sample;
    b.innerHTML = st.sample ? `<b>Menampilkan data contoh — spreadsheet belum terbaca.</b><br>
      Baca langsung: ${esc(st.why[0] || "-")}<br>File sinkron GitHub: ${esc(st.why[1] || "-")}<br>
      Pastikan spreadsheet dibagikan <b>Anyone with the link → Viewer</b>. Bila tetap gagal, jalankan sinkron GitHub (tab <b>Actions</b> → <b>Run workflow</b>, lihat README).` : "";
    renderAll();
  }

  async function fetchMeta() {
    try { const r = await fetch(CFG.metaUrl + "?t=" + Date.now(), { cache: "no-store" }); if (r.ok) return (await r.json()).updated || null; } catch (e) { /* belum ada */ }
    return null;
  }
  async function loadXlsx() {
    const res = await fetch(CFG.dataUrl + "?t=" + Date.now(), { cache: "no-store" });
    if (!res.ok) throw new Error(res.status === 404 ? "file data/UE_POS_AHASS.xlsx belum ada" : "HTTP " + res.status);
    const data = buildData(await window.readXlsx(await res.arrayBuffer()));
    if (!data.months.length) throw new Error("sheet UE POS tidak ditemukan di file");
    return data;
  }
  async function loadData(keepFilters, rediscover) {
    st.why = [];
    try {
      const { data, sig } = await loadLive(rediscover);
      st.sample = false; st.source = "live"; st.loadedAt = Date.now(); st.sig = sig;
      applyData(data, keepFilters);
      return true;
    } catch (e) { st.why[0] = e.message === "Failed to fetch" ? "diblokir/ tidak bisa diakses dari browser" : e.message; liveTabs = null; }
    try {
      const data = await loadXlsx();
      st.sample = false; st.source = "xlsx"; st.loadedAt = Date.now();
      st.updated = await fetchMeta();
      applyData(data, keepFilters);
      return true;
    } catch (e) { st.why[1] = e.message; }
    console.warn("Memakai data contoh:", st.why);
    st.sample = true; st.source = "sample";
    applyData(sampleData(), keepFilters);
    return false;
  }

  function checkCss() {
    // Bila style.css belum ikut ter-update, tampilan akan berantakan — beri tahu pengguna.
    if (!getComputedStyle(document.body).getPropertyValue("--gutter").trim()) {
      const b = $("banner");
      b.hidden = false;
      b.innerHTML = "<b>File tampilan (assets/css/style.css) masih versi lama.</b> Upload ulang semua isi zip ke repo, lalu tekan <b>Ctrl + Shift + R</b> (Mac: <b>Cmd + Shift + R</b>).";
      return false;
    }
    return true;
  }

  async function init() {
    checkCss();
    try { const t = localStorage.getItem("pos-theme"); if (t) document.documentElement.dataset.theme = t; } catch (e) { /* abaikan */ }
    try {
      const c = await (await fetch(CFG.configUrl + "?t=" + Date.now(), { cache: "no-store" })).json();
      if (c.sheetId) SHEET_ID = c.sheetId;
      if (c.tabPrefix) CFG.tabPrefix = c.tabPrefix;
      if (Array.isArray(c.tabs) && c.tabs.length) CFG.tabs = c.tabs;
      if (c.liveUrl) CFG.liveUrl = c.liveUrl;
      if (c.title) { $("appTitle").textContent = c.title; document.title = c.title + " — Unit Entry & Sales Ability"; }
    } catch (e) { /* pakai default */ }
    $("sheetBtn").href = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/edit`;
    await loadData(false, true);
    // cek data baru secara berkala
    setInterval(async () => {
      if (st.source === "live") {
        try {
          const { data, sig } = await loadLive(false);
          st.loadedAt = Date.now();
          if (sig !== st.sig) { st.sig = sig; applyData(data, true); toast("Data terbaru dari spreadsheet sudah dimuat"); }
        } catch (e) { /* coba lagi nanti */ }
        $("syncInfo").textContent = syncText();
        return;
      }
      const u = await fetchMeta();
      if (st.source === "xlsx" && u && u !== st.updated) { await loadData(true); toast("Data terbaru dari spreadsheet sudah dimuat"); }
      else if (st.source === "sample") { if (await loadData(true, true)) toast("Data spreadsheet berhasil dimuat"); }
      else $("syncInfo").textContent = syncText();
    }, CFG.checkEveryMin * 60000);
  }

  /* ---------------- event ---------------- */
  $("fMonth").onchange = (e) => { st.month = e.target.value; renderAll(); };
  $("fKelas").onchange = (e) => { st.kelas = e.target.value; st.dealer = ""; st.pos = ""; renderAll(); };
  $("fDealer").onchange = (e) => { st.dealer = e.target.value; st.pos = ""; renderAll(); };
  $("fPos").onchange = (e) => { if (e.target.value) pickPos(e.target.value); else { st.pos = ""; renderAll(); } };
  $("resetBtn").onclick = () => { st.kelas = st.dealer = st.pos = st.q = ""; $("tSearch").value = ""; renderAll(); };
  $("hideZero").onchange = (e) => { st.hideZero = e.target.checked; renderAll(); };
  let qT;
  $("tSearch").oninput = (e) => { clearTimeout(qT); qT = setTimeout(() => { st.q = e.target.value; renderTable(); }, 150); };
  $("refreshBtn").onclick = async () => { const ok = await loadData(true, true); toast(ok ? "Data dimuat ulang" : "Gagal memuat data spreadsheet, menampilkan data contoh"); };
  $("printBtn").onclick = () => print();
  $("themeBtn").onclick = () => {
    const root = document.documentElement;
    const dark = root.dataset.theme ? root.dataset.theme === "dark" : matchMedia("(prefers-color-scheme: dark)").matches;
    root.dataset.theme = dark ? "light" : "dark";
    try { localStorage.setItem("pos-theme", root.dataset.theme); } catch (e) { /* abaikan */ }
    renderAll();
  };
  $("exportBtn").onclick = () => {
    const mo = monthObj(st.month);
    const head = ["Bulan", "No AHASS", "Dealer", "Kelas", "Nama POS", "Unit Entry", "Target", "ACV", "Sales Ability", "Revenue", "SIP"];
    const lines = [head, ...tableRows.map((r) => [mo?.full || "", r.ahass, r.dealer, r.kelas, r.pos, r.ue, r.target, r.acv == null ? "" : (r.acv * 100).toFixed(2) + "%", r.sa == null ? "" : Math.round(r.sa), Math.round(r.rev), r.sip ? "Sudah" : "Belum"])];
    const csv = lines.map((l) => l.map((v) => `"${String(v ?? "").replace(/"/g, '""')}"`).join(";")).join("\n");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob(["﻿" + csv], { type: "text/csv" }));
    a.download = `POS-AHASS-${(mo?.label || "data").replace(/\s/g, "-")}.csv`;
    a.click();
  };
  addEventListener("hashchange", () => { const h = readHash(); Object.assign(st, { month: h.month || st.month, kelas: h.kelas, dealer: h.dealer, pos: h.pos }); renderAll(); });
  let rT, lastW = 0;
  new ResizeObserver((en) => {
    const w = en[0].contentRect.width;
    if (Math.abs(w - lastW) < 2) return;
    lastW = w; clearTimeout(rT); rT = setTimeout(() => st.data.months.length && renderAll(), 150);
  }).observe(document.querySelector("main"));

  init();
})();
