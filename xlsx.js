// (0.15.0) Load the Dashboard Timing data file (.xlsx) directly, e.g. the attachment of an e-mail.
// Builds the same references list as Excel's "Mobile: references for the phone app..." (modMovil.ExportarRefsMovil),
// with every owner of the file in one list (the Person filter chooses). Uses readZip() and isoKey() from app.js.
(function () {
  const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  // REFS columns (modTablas / modMovil)
  const C = { STATUS: 17, ACTIVE: 18, LASTCHANGE: 19, WEIGHT: 20, PRODUCT: 22, PARTS: 23, SHORT: 24, PRESS2: 25, DIMS: 26, TOOLW: 27 };
  const SEM1 = 3;                                         // TIMING: first week column (A = RefID, B = Line)

  const xmlDoc = t => new DOMParser().parseFromString(t, "application/xml");
  const kids = (el, name) => el ? [...el.getElementsByTagNameNS(NS, name)] : [];
  const kid = (el, name) => kids(el, name)[0] || null;
  const dec = new TextDecoder();

  async function text(z, path) { const b = await z.bytes(path); return b ? dec.decode(b) : null; }
  function resolve(base, target) {                        // "xl/worksheets/sheet1.xml" + "../drawings/d.xml"
    if (target.startsWith("/")) return target.slice(1);
    const p = base.split("/"); p.pop();
    for (const s of target.split("/")) { if (s === "..") p.pop(); else if (s !== ".") p.push(s); }
    return p.join("/");
  }
  async function rels(z, path) {                          // rels of a part: Id -> full path
    const p = path.split("/"), f = p.pop();
    const t = await text(z, [...p, "_rels", f + ".rels"].join("/"));
    const m = new Map();
    if (!t) return m;
    for (const r of xmlDoc(t).getElementsByTagName("Relationship")) m.set(r.getAttribute("Id"), resolve(path, r.getAttribute("Target")));
    return m;
  }
  function colNum(ref) { let n = 0; for (const ch of ref) { const c = ch.charCodeAt(0); if (c < 65 || c > 90) break; n = n * 26 + c - 64; } return n; }
  const clean = x => Number(Number(x).toPrecision(15));   // 1.2000000000000002 -> 1.2 (as Excel shows it)

  // ---------- Workbook ----------
  async function openBook(blob) {
    const z = await readZip(blob);
    const wbXml = await text(z, "xl/workbook.xml");
    if (!wbXml) throw new Error("This is not an Excel (.xlsx) file.");
    const wr = await rels(z, "xl/workbook.xml");
    const sheets = new Map();
    for (const s of kids(xmlDoc(wbXml), "sheet")) sheets.set(String(s.getAttribute("name")).toUpperCase(), wr.get(s.getAttributeNS(RNS, "id")));
    const ss = [];
    const sst = await text(z, "xl/sharedStrings.xml");
    if (sst) for (const si of kids(xmlDoc(sst), "si")) ss.push(kids(si, "t").filter(t => t.parentNode.localName !== "rPh").map(t => t.textContent).join(""));
    return { z, sheets, ss, styles: null };
  }

  // Sheet -> { rows: Map(row -> Map(col -> value)), style: Map("r,c" -> s), path }; values like Excel's Value2
  async function readSheet(book, name, withStyle) {
    const path = book.sheets.get(name.toUpperCase());
    if (!path) return null;
    const t = await text(book.z, path);
    if (!t) return null;
    const rows = new Map(), style = new Map();
    for (const row of kids(xmlDoc(t), "row")) {
      const r = Number(row.getAttribute("r"));
      const m = new Map();
      for (const c of kids(row, "c")) {
        const ref = c.getAttribute("r") || "", col = colNum(ref), typ = c.getAttribute("t") || "n";
        if (withStyle && c.getAttribute("s")) style.set(r + "," + col, Number(c.getAttribute("s")));
        const v = kid(c, "v");
        let val = null;
        if (typ === "s") val = v ? book.ss[Number(v.textContent)] ?? "" : "";
        else if (typ === "inlineStr") val = kids(c, "t").map(x => x.textContent).join("");
        else if (typ === "str") val = v ? v.textContent : "";
        else if (typ === "b") val = v ? v.textContent === "1" : null;
        else if (typ === "e") val = { error: v ? v.textContent : "#N/A" };
        else if (v && v.textContent !== "") val = clean(v.textContent);
        if (val !== null && val !== "") m.set(col, val);
      }
      if (m.size) rows.set(r, m);
    }
    return { rows, style, path };
  }
  const cell = (sh, r, c) => { const m = sh && sh.rows.get(r); const v = m ? m.get(c) : undefined; return v === undefined ? null : v; };
  const isErr = v => v && typeof v === "object" && "error" in v;
  function lastRow(sh, col) { let u = 0; if (sh) for (const [r, m] of sh.rows) if (r > u && m.has(col)) u = r; return u; }
  function lastCol(sh, row) { let u = 0; const m = sh && sh.rows.get(row); if (m) for (const c of m.keys()) if (c > u) u = c; return u; }

  // ---------- Like the VBA helpers ----------
  const str = v => (v === null || isErr(v)) ? "" : typeof v === "boolean" ? (v ? "True" : "False") : String(v);   // CStr / J()
  const isNum = v => v !== null && !isErr(v) && String(v).trim() !== "" && !isNaN(Number(v));
  const jnum = v => isNum(v) ? Math.round(Number(v)) : null;                    // JNum
  const numOrNull = v => isNum(v) ? Number(v) : null;                            // NumJsonV
  function serialDate(x) { return new Date(Math.round((Number(x) - 25569) * 86400000)); }   // Excel serial -> UTC date
  const p2 = n => String(n).padStart(2, "0");
  const ymd = d => `${d.getUTCFullYear()}-${p2(d.getUTCMonth() + 1)}-${p2(d.getUTCDate())}`;
  function shortDate(v) {                                  // FechaCorta
    if (v === null || isErr(v)) return "";
    if (isNum(v) && Number(v) > 30000 && Number(v) < 80000) return ymd(serialDate(v));
    return String(v).trim();
  }
  function dateTime(v) {                                   // FechaTexto
    if (v === null || isErr(v)) return "";
    if (isNum(v) && Number(v) > 30000) { const d = serialDate(v); return `${ymd(d)} ${p2(d.getUTCHours())}:${p2(d.getUTCMinutes())}`; }
    return str(v);
  }

  // ---------- Tables ----------
  function timingByRef(sh) {                               // TimingPorRef
    const res = new Map();
    if (!sh) return res;
    const ult = lastRow(sh, 1), ultC = lastCol(sh, 1);
    if (ult < 2 || ultC < SEM1) return res;
    const filas = new Map();
    for (let r = 2; r <= ult; r++) {
      const id = str(cell(sh, r, 1)).trim();
      if (id && !id.includes("/")) { if (!filas.has(id.toLowerCase())) filas.set(id.toLowerCase(), { id, rows: [] }); filas.get(id.toLowerCase()).rows.push(r); }
    }
    for (const { id, rows } of filas.values()) {
      let a = 0, b = 0;
      for (const r of rows) for (let c = SEM1; c <= ultC; c++) {
        const v = cell(sh, r, c);
        if (!isErr(v) && str(v).trim() !== "") { if (!a || c < a) a = c; if (c > b) b = c; }
      }
      if (!a) continue;
      const w = [];
      for (let c = a; c <= b; c++) w.push(jnum(cell(sh, 1, c)));
      res.set(id.toLowerCase(), { w, lines: rows.map(r => { const l = []; for (let c = a; c <= b; c++) l.push(str(cell(sh, r, c))); return [str(cell(sh, r, 2)), l]; }) });
    }
    return res;
  }
  function rowsByRef(sh, cols, types) {                    // FilasPorRef
    const res = new Map();
    if (!sh) return res;
    const ult = lastRow(sh, 1);
    for (let r = 2; r <= ult; r++) {
      const id = str(cell(sh, r, 1)).trim();
      if (!id) continue;
      const row = cols.map((c, k) => { const x = cell(sh, r, c); return types[k] === "n" ? numOrNull(x) : types[k] === "d" ? shortDate(x) : str(x); });
      const key = id.toLowerCase();
      if (!res.has(key)) res.set(key, []);
      res.get(key).push(row);
    }
    return res;
  }
  function qualityByRef(sh) {                              // CalidadPorRef: last C/F measurement
    const res = new Map(), when = new Map();
    if (!sh) return res;
    const ult = lastRow(sh, 1), names = ["LH", "RH", "P3", "P4", "P5", "P6"], cols = [6, 7, 10, 11, 12, 13];
    for (let r = 2; r <= ult; r++) {
      const id = str(cell(sh, r, 1)).trim();
      const parts = [];
      cols.forEach((c, k) => { const v = cell(sh, r, c); if (isNum(v)) { let x = Number(v); if (x > 1.5) x /= 100; parts.push([names[k], Math.round(x * 10000) / 10000]); } });
      if (!id || !parts.length) continue;
      const d = cell(sh, r, 2), wk = cell(sh, r, 3);
      const f = (isNum(d) ? Number(d) : 0) * 1e6 + (parseFloat(str(wk)) || 0);
      const key = id.toLowerCase();
      if (!when.has(key) || f >= when.get(key)) { when.set(key, f); res.set(key, { stage: str(cell(sh, r, 4)), week: jnum(wk), parts }); }
    }
    return res;
  }

  // ---------- Timing codes and their colours (Config D:F, like CargarCodigos) ----------
  const THEME_IDX = [1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11];     // Excel theme index -> clrScheme order (dk1 lt1 dk2 lt2 ...)
  const INDEXED = ["000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF","000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF","800000","008000","000080","808000","800080","008080","C0C0C0","808080","9999FF","993366","FFFFCC","CCFFFF","660066","FF8080","0066CC","CCCCFF","000080","FF00FF","FFFF00","00FFFF","800080","800000","008080","0000FF","00CCFF","CCFFFF","CCFFCC","FFFF99","99CCFF","FF99CC","CC99FF","FFCC99","3366FF","33CCCC","99CC00","FFCC00","FF9900","FF6600","666699","969696","003366","339966","003300","333300","993300","993366","333399","333333"];
  async function loadStyles(book) {
    const st = { xfs: [], fills: [], fonts: [], theme: [] };
    const t = await text(book.z, "xl/styles.xml");
    const th = await text(book.z, "xl/theme/theme1.xml");
    if (th) {
      const cs = xmlDoc(th).getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "clrScheme")[0];
      if (cs) for (const e of cs.children) { const c = e.firstElementChild; st.theme.push(c ? (c.getAttribute("val") || c.getAttribute("lastClr") || "") : ""); }
    }
    if (!t) return st;
    const d = xmlDoc(t);
    st.fills = kids(kid(d, "fills"), "fill").map(f => { const p = kid(f, "patternFill"); return p && p.getAttribute("patternType") && p.getAttribute("patternType") !== "none" ? kid(p, "fgColor") : null; });
    st.fonts = kids(kid(d, "fonts"), "font").map(f => kid(f, "color"));
    st.xfs = kids(kid(d, "cellXfs"), "xf").map(x => ({ fill: Number(x.getAttribute("fillId") || 0), font: Number(x.getAttribute("fontId") || 0) }));
    return st;
  }
  function tint(hex, t) {
    if (!t) return hex;
    return hex.match(/../g).map(h => { let v = parseInt(h, 16); v = t < 0 ? v * (1 + t) : v + (255 - v) * t; return p2(Math.round(v).toString(16)).toUpperCase(); }).join("");
  }
  function colorOf(st, el, dflt) {
    if (!el) return dflt;
    let hex = "";
    if (el.getAttribute("rgb")) hex = el.getAttribute("rgb").slice(-6);
    else if (el.getAttribute("theme") !== null) hex = st.theme[THEME_IDX[Number(el.getAttribute("theme"))]] || "";
    else if (el.getAttribute("indexed") !== null) hex = INDEXED[Number(el.getAttribute("indexed"))] || "";
    if (!/^[0-9a-fA-F]{6}$/.test(hex)) return dflt;
    return "#" + tint(hex.toUpperCase(), Number(el.getAttribute("tint") || 0));
  }
  async function codes(book) {
    const sh = await readSheet(book, "Config", true);
    const res = {};
    if (!sh) return res;
    const st = await loadStyles(book);
    const ult = lastRow(sh, 4);
    for (let r = 2; r <= ult; r++) {
      let cod = str(cell(sh, r, 6)).trim();
      if (!cod) cod = str(cell(sh, r, 4)).trim();
      if (!cod || cod in res) continue;
      const xf = st.xfs[sh.style.get(r + ",6") || 0] || { fill: 0, font: 0 };
      res[cod] = [str(cell(sh, r, 5)), colorOf(st, st.fills[xf.fill], "#FFFFFF"), colorOf(st, st.fonts[xf.font], "#000000")];
    }
    if (res["2D3D"] && !res["2D&3D"]) res["2D&3D"] = res["2D3D"];
    return res;
  }

  // ---------- Reference pictures (PIC_<RefID>_1 in sheet PHOTOS or in the owner's sheet), 160 px like Excel ----------
  async function pictures(book, sheetName) {
    const res = new Map();                                 // "pic_<id>_1" (lower case) -> media path
    const path = book.sheets.get(sheetName.toUpperCase());
    if (!path) return res;
    for (const dPath of (await rels(book.z, path)).values()) {
      if (!/drawings\/[^/]+\.xml$/.test(dPath)) continue;
      const t = await text(book.z, dPath);
      if (!t) continue;
      const dr = await rels(book.z, dPath);
      const doc = xmlDoc(t);
      for (const pic of doc.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "pic")) {
        const nv = pic.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "cNvPr")[0];
        const blip = pic.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "blip")[0];
        if (!nv || !blip) continue;
        const media = dr.get(blip.getAttributeNS(RNS, "embed"));
        if (media) res.set(String(nv.getAttribute("name")).toLowerCase(), media);
      }
    }
    return res;
  }
  async function thumb(book, media, maxSide) {
    const b = await book.z.bytes(media);
    if (!b) return "";
    const type = /\.png$/i.test(media) ? "image/png" : /\.gif$/i.test(media) ? "image/gif" : "image/jpeg";
    const url = URL.createObjectURL(new Blob([b], { type }));
    try {
      const img = await new Promise((ok, ko) => { const i = new Image(); i.onload = () => ok(i); i.onerror = ko; i.src = url; });
      const k = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
      const cv = document.createElement("canvas");
      cv.width = Math.max(1, Math.round(img.naturalWidth * k)); cv.height = Math.max(1, Math.round(img.naturalHeight * k));
      const g = cv.getContext("2d");
      g.fillStyle = "#fff"; g.fillRect(0, 0, cv.width, cv.height);
      g.drawImage(img, 0, 0, cv.width, cv.height);
      return cv.toDataURL("image/jpeg", 0.8);
    } catch (e) { return ""; }
    finally { URL.revokeObjectURL(url); }
  }

  // ---------- The references list ----------
  async function refsFromXlsx(file) {
    const book = await openBook(file);
    const refs = await readSheet(book, "REFS");
    if (!refs) throw new Error("This Excel file has no REFS sheet: open the Dashboard Timing data file (.xlsx).");
    const ult = lastRow(refs, 1);
    if (ult < 2) throw new Error("There are no references in REFS.");
    const [tim, cf, ship, com, hlto, notes] = await Promise.all(["TIMING", "CF", "SHIPPING", "COMMENTS", "HLTO", "NOTES"].map(n => readSheet(book, n)));
    const extras = {
      timing: timingByRef(tim),
      cf: rowsByRef(cf, [2, 3, 4, 5, 6, 7, 8, 10, 11, 12, 13], "dnsnnnsnnnn"),
      ship: rowsByRef(ship, [2, 3, 4, 5, 6, 7, 8, 9], "nnsssdds"),
      comments: rowsByRef(com, [2, 3, 4], "dss"),
      hlto: rowsByRef(hlto, [2, 3, 4, 5, 6, 7, 8], "ddssssd"),
      notes: rowsByRef(notes, [2, 3, 4], "nss"),
    };
    const quality = qualityByRef(cf);
    const pics = await pictures(book, "PHOTOS");
    const ownerPics = new Map();
    const list = [], owners = [];
    for (let r = 2; r <= ult; r++) {
      const v = c => cell(refs, r, c);
      const id = str(v(1)).trim();
      const act = str(v(C.ACTIVE)).trim().toLowerCase();
      if (!id || act === "no" || act.startsWith("deleted")) continue;   // hidden or in the recycle bin (like the PC)
      const own = str(v(2)).trim() || "No owner";
      if (!owners.includes(own)) owners.push(own);
      const ref = {
        id: str(v(1)), owner: str(v(2)), project: str(v(3)), supplier: str(v(4)), pn: str(v(5)), no: str(v(6)), plant: str(v(9)),
        status: jnum(v(C.STATUS)),
        info: {
          cad: str(v(7)), nd: str(v(8)), type: str(v(10)), material: str(v(12)), thickness: str(v(13)), width: str(v(14)),
          pitch: str(v(15)), press: str(v(16)), weight: str(v(C.WEIGHT)), lastChange: dateTime(v(C.LASTCHANGE)),
          product: str(v(C.PRODUCT)), partsDie: str(v(C.PARTS)), shortName: str(v(C.SHORT)), press2: str(v(C.PRESS2)),
          toolDim: str(v(C.DIMS)), toolWeight: str(v(C.TOOLW)),
        },
      };
      const key = id.toLowerCase();
      if (quality.has(key)) ref.quality = quality.get(key);
      for (const [n, m] of Object.entries(extras)) if (m.has(key)) ref[n] = m.get(key);
      const pk = "pic_" + key + "_1";
      let media = pics.get(pk);
      if (!media && str(v(2)).trim()) {                    // FotoDeRef: then the owner's own sheet
        const o = str(v(2)).trim();
        if (!ownerPics.has(o)) ownerPics.set(o, await pictures(book, o));
        media = ownerPics.get(o).get(pk);
      }
      if (media) { const t = await thumb(book, media, 160); if (t) ref.thumb = t; }
      list.push(ref);
    }
    const when = file.lastModified ? new Date(file.lastModified) : new Date();
    return {
      format: "DashboardTiming-refs", version: 4, created: when.toISOString().slice(0, 19),
      week: isoKey(new Date()), codes: await codes(book),
      owner: owners.length === 1 ? owners[0] : owners.join(" + "), owners,
      source: file.name || "Excel", fromExcel: true, refs: list,
    };
  }

  // .xlsx / .xlsm by name, or a zip that has xl/workbook.xml
  async function isXlsx(file) {
    if (/\.xls[xm]$/i.test(file.name || "")) return true;
    const h = new Uint8Array(await file.slice(0, 2).arrayBuffer());
    if (h[0] !== 0x50 || h[1] !== 0x4b) return false;
    try { return (await readZip(file)).has("xl/workbook.xml"); } catch (e) { return false; }
  }

  window.refsFromXlsx = refsFromXlsx;
  window.isXlsx = isXlsx;
})();
