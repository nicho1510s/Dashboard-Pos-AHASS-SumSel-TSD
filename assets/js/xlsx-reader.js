/* Pembaca .xlsx ringan tanpa library (pakai DecompressionStream bawaan browser).
   readXlsx(arrayBuffer) -> [{ name, grid }]  dengan grid[row][col] = nilai sel (0-based). */
(function () {
  const u16 = (v, o) => v.getUint16(o, true);
  const u32 = (v, o) => v.getUint32(o, true);

  async function inflate(bytes) {
    const ds = new DecompressionStream("deflate-raw");
    const stream = new Blob([bytes]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function unzip(buf) {
    const v = new DataView(buf);
    let eocd = -1;
    for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 70000); i--) {
      if (u32(v, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error("File bukan .xlsx yang valid");
    const count = u16(v, eocd + 10);
    let p = u32(v, eocd + 16);
    const files = {};
    const dec = new TextDecoder();
    for (let n = 0; n < count; n++) {
      if (u32(v, p) !== 0x02014b50) break;
      const method = u16(v, p + 10), csize = u32(v, p + 20);
      const nlen = u16(v, p + 28), elen = u16(v, p + 30), clen = u16(v, p + 32);
      const lho = u32(v, p + 42);
      const name = dec.decode(new Uint8Array(buf, p + 46, nlen));
      p += 46 + nlen + elen + clen;
      files[name] = async () => {
        const start = lho + 30 + u16(v, lho + 26) + u16(v, lho + 28);
        const data = new Uint8Array(buf, start, csize);
        const out = method === 0 ? data : await inflate(data);
        return dec.decode(out);
      };
    }
    return files;
  }

  const xml = (s) => new DOMParser().parseFromString(s, "application/xml");
  const all = (node, tag) => Array.from(node.getElementsByTagNameNS("*", tag));

  function colIndex(ref) {
    let c = 0;
    for (const ch of ref) {
      const k = ch.charCodeAt(0);
      if (k < 65 || k > 90) break;
      c = c * 26 + (k - 64);
    }
    return c - 1;
  }

  async function readXlsx(buf) {
    const files = await unzip(buf);
    const get = async (n) => (files[n] ? files[n]() : null);
    const wb = xml(await get("xl/workbook.xml"));
    const relsDoc = xml(await get("xl/_rels/workbook.xml.rels"));
    const rels = {};
    all(relsDoc, "Relationship").forEach((r) => {
      let t = r.getAttribute("Target");
      t = t.startsWith("/") ? t.slice(1) : "xl/" + t;
      rels[r.getAttribute("Id")] = t;
    });
    const shared = [];
    const ssTxt = await get("xl/sharedStrings.xml");
    if (ssTxt) {
      all(xml(ssTxt), "si").forEach((si) => {
        shared.push(all(si, "t").map((t) => t.textContent).join(""));
      });
    }
    const sheets = [];
    for (const s of all(wb, "sheet")) {
      const name = s.getAttribute("name");
      const rid = s.getAttribute("r:id") ||
        s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      const path = rels[rid];
      const txt = path && (await get(path));
      if (!txt) continue;
      const doc = xml(txt);
      const grid = [];
      all(doc, "row").forEach((row) => {
        const r = parseInt(row.getAttribute("r"), 10) - 1;
        const cells = (grid[r] = grid[r] || []);
        all(row, "c").forEach((c) => {
          const ref = c.getAttribute("r");
          const ci = colIndex(ref);
          const t = c.getAttribute("t");
          const vEl = all(c, "v")[0];
          let val = vEl ? vEl.textContent : null;
          if (t === "s") val = shared[parseInt(val, 10)];
          else if (t === "inlineStr") val = all(c, "t").map((x) => x.textContent).join("");
          else if (t === "b") val = val === "1";
          else if (t === "e") val = null;
          else if (t !== "str" && val !== null && val !== "" && !isNaN(val)) val = parseFloat(val);
          cells[ci] = val;
        });
      });
      sheets.push({ name, grid });
    }
    return sheets;
  }

  window.readXlsx = readXlsx;
})();
