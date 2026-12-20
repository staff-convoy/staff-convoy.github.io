/* Deconfliction (ANNEX C, EFMS movement coordination request): fills the supervisor's own Excel form for one convoy date
   with the number of vehicles and their plates, and the number of staff, each way; and draws the same form as a PDF.
   The Excel is edited in place (JSZip), so the form keeps its own look, map and signatures.
   Works in the browser (JSZip, jsPDF) and in Node for tests. */
(function (root) {
  "use strict";
  var MAIN = "EFMS", LOG = "LOG"; // sheet names start with these
  var MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  var NS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

  function esc(s) { return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }
  function unesc(s) { return String(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#10;/g, "\n").replace(/&amp;/g, "&"); }
  function longDate(iso) { var p = iso.split("-"); return Number(p[2]) + " " + MONTHS[Number(p[1]) - 1] + " " + p[0]; }
  function dtg(d) { var p = function (n) { return String(n).padStart(2, "0"); };
    return d.getDate() + " " + MONTHS[d.getMonth()] + " " + d.getFullYear() + " - " + p(d.getHours()) + p(d.getMinutes()); }
  var colNo = function (ref) { var l = ref.match(/^[A-Z]+/)[0], n = 0; for (var i = 0; i < l.length; i++) n = n * 26 + l.charCodeAt(i) - 64; return n; };

  // which file holds which sheet
  async function sheetFiles(zip) {
    var wb = await zip.file("xl/workbook.xml").async("string"), rels = await zip.file("xl/_rels/workbook.xml.rels").async("string"), out = {};
    (wb.match(/<sheet [^>]*\/>/g) || []).forEach(function (s) {
      var name = unesc((s.match(/name="([^"]*)"/) || [])[1] || ""), id = (s.match(/r:id="([^"]*)"/) || [])[1];
      var rel = (rels.match(new RegExp('<Relationship [^>]*Id="' + id + '"[^>]*>')) || [""])[0], t = (rel.match(/Target="([^"]*)"/) || [])[1];
      if (t) out[name] = "xl/" + t.replace(/^\/?xl\//, "").replace(/^\//, "");
    });
    return out;
  }
  function pick(files, start) { var k = Object.keys(files).find(function (n) { return n.trim().toUpperCase().indexOf(start) === 0; }); return k && files[k]; }

  // put text into one cell, keeping its style (s); the cell is added to its row when the row does not have it
  function setCell(xml, ref, text, style) {
    var row = ref.match(/\d+/)[0];
    var re = new RegExp('<c r="' + ref + '"(?: [^>]*?)?(?:/>|>[\\s\\S]*?</c>)');
    var m = xml.match(re), s = style !== undefined ? style : m && (m[0].match(/ s="(\d+)"/) || [])[1];
    var cell = '<c r="' + ref + '"' + (s !== undefined && s !== null ? ' s="' + s + '"' : "") + ' t="inlineStr"><is><t xml:space="preserve">' + esc(text) + "</t></is></c>";
    if (m) return xml.replace(re, cell);
    var rre = new RegExp('(<row r="' + row + '"[^>]*?)(?:/>|>([\\s\\S]*?)</row>)'), rm = xml.match(rre);
    if (!rm) return xml; // the form has no such row: leave it
    var cells = rm[2] || "", col = colNo(ref), at = cells.length, cm, cre = /<c r="([A-Z]+)\d+"/g;
    while ((cm = cre.exec(cells))) if (colNo(cm[1]) > col) { at = cm.index; break; }
    return xml.replace(rre, rm[1] + ">" + cells.slice(0, at) + cell + cells.slice(at) + "</row>");
  }
  function setRowHeight(xml, row, pt) {
    return xml.replace(new RegExp('<row r="' + row + '"([^>]*?)(/?)>'), function (all, attrs, close) {
      attrs = attrs.replace(/ ht="[^"]*"/, "").replace(/ customHeight="[^"]*"/, "");
      return '<row r="' + row + '"' + attrs + ' ht="' + pt + '" customHeight="1"' + close + ">"; });
  }
  // a copy of cell style s that wraps text and sits at the top: returns its number
  async function wrapStyle(zip, s) {
    var f = zip.file("xl/styles.xml"), xml = await f.async("string"), m = xml.match(/<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/);
    var xfs = m[2].match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g), base = xfs[Number(s)] || xfs[0];
    var head = base.match(/<xf [^>]*?(?=\/?>)/)[0].replace(/ applyAlignment="[^"]*"/, "") + ' applyAlignment="1"';
    var xf = head + '><alignment vertical="top" wrapText="1"/></xf>';
    xml = xml.replace(m[0], '<cellXfs count="' + (xfs.length + 1) + '">' + m[2] + xf + "</cellXfs>");
    zip.file("xl/styles.xml", xml); return xfs.length;
  }

  // request number: EFMS LOG HQ 01, 02, 03 ... (one per convoy)
  var reqId = function (n) { return "EFMS LOG HQ " + String(n || 1).padStart(2, "0"); };
  var plateText = function (t) { return t.plates.length ? t.plates.join("\n") : "-"; };

  // d: {date: 'YYYY-MM-DD', submitted: Date, to: {plates: [..], staff: n}, from: {plates: [..], staff: n}}
  // to = UNP 5-20 to Naqoura, from = Naqoura to UNP 5-20
  async function fill(zip, d) {
    var files = await sheetFiles(zip), main = pick(files, MAIN), log = pick(files, LOG);
    var to = d.to || {plates: [], staff: 0}, from = d.from || {plates: [], staff: 0}, nTo = to.plates.length, nFrom = from.plates.length;
    if (main) {
      var x = await zip.file(main).async("string"), wrap = await wrapStyle(zip, (x.match(/<c r="C19" s="(\d+)"/) || [])[1] || 0);
      x = setCell(x, "B2", "for " + longDate(d.date));
      x = setCell(x, "C4", reqId(d.reqNo));
      x = setCell(x, "C5", " " + dtg(d.submitted || new Date()));
      x = setCell(x, "C19", "UNP 5-20 - NAQ: " + nTo);
      x = setCell(x, "D19", "NAQ - UNP 5-20: " + nFrom);
      x = setCell(x, "C20", "UNP 5-20 - NAQ: " + to.staff);
      x = setCell(x, "D20", "NAQ - UNP 5-20: " + from.staff);
      x = setCell(x, "B21", "Vehicle plates:", await wrapStyle(zip, (x.match(/<c r="B21" s="(\d+)"/) || [])[1] || 0));
      x = setCell(x, "C21", plateText(to), wrap);
      x = setCell(x, "D21", plateText(from), wrap);
      x = setRowHeight(x, 21, Math.max(1, nTo, nFrom) * 18.75 + 2);
      zip.file(main, x);
    }
    if (log) {
      var y = await zip.file(log).async("string");
      y = setCell(y, "A2", reqId(d.reqNo));
      y = setCell(y, "N2", "UNP 5-20-NAQ " + to.staff + "\nNAQ-UNP 5-20 " + from.staff);
      y = setCell(y, "P2", "UNP 5-20-NAQ " + nTo + "\nNAQ-UNP 5-20 " + nFrom);
      y = setCell(y, "Q2", "UN Marked Vehicles\nUNP 5-20-NAQ: " + (to.plates.join(", ") || "-") + "\nNAQ-UNP 5-20: " + (from.plates.join(", ") || "-"));
      zip.file(log, y);
    }
    return zip;
  }

  // --- reading the filled form back, for the PDF ---
  async function cellsOf(zip, path) {
    var ss = [], f = zip.file("xl/sharedStrings.xml");
    if (f) ((await f.async("string")).match(/<si>[\s\S]*?<\/si>/g) || []).forEach(function (si) {
      ss.push(unesc((si.match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).map(function (t) { return t.replace(/<[^>]+>/g, ""); }).join(""))); });
    var xml = await zip.file(path).async("string"), out = {}, m, re = /<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    while ((m = re.exec(xml))) { var body = m[3] || "", t = (m[2].match(/ t="([^"]*)"/) || [])[1], v;
      if (t === "s") v = ss[Number((body.match(/<v>([^<]*)<\/v>/) || [])[1])];
      else if (t === "inlineStr") v = unesc((body.match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).map(function (q) { return q.replace(/<[^>]+>/g, ""); }).join(""));
      else { var n = (body.match(/<v>([^<]*)<\/v>/) || [])[1]; v = n === undefined ? "" : Number(n); }
      out[m[1]] = v; }
    return out;
  }
  // pictures of the form, top to bottom: [{row, data (bytes), ext, w, h (EMU)}]
  async function picturesOf(zip, sheetPath) {
    var relsPath = sheetPath.replace(/worksheets\/(.*)$/, "worksheets/_rels/$1.rels"), rf = zip.file(relsPath); if (!rf) return [];
    var rels = await rf.async("string"), dr = (rels.match(/<Relationship [^>]*drawing"?[^>]*>/) || [""])[0].match(/Target="([^"]*)"/);
    if (!dr) return [];
    var dPath = "xl/" + dr[1].replace(/^\.\.\//, ""), dxml = zip.file(dPath) && await zip.file(dPath).async("string"); if (!dxml) return [];
    var drf = zip.file(dPath.replace(/drawings\/(.*)$/, "drawings/_rels/$1.rels")), drels = drf ? await drf.async("string") : "", out = [];
    var anchors = dxml.match(/<xdr:(oneCellAnchor|twoCellAnchor|absoluteAnchor)[\s\S]*?<\/xdr:\1>/g) || [];
    for (var i = 0; i < anchors.length; i++) { var a = anchors[i], emb = (a.match(/r:embed="([^"]*)"/) || [])[1]; if (!emb) continue;
      var rel = (drels.match(new RegExp('<Relationship [^>]*Id="' + emb + '"[^>]*>')) || [""])[0], t = (rel.match(/Target="([^"]*)"/) || [])[1]; if (!t) continue;
      var mPath = "xl/" + t.replace(/^\.\.\//, ""), mf = zip.file(mPath); if (!mf) continue;
      var ext = a.match(/<a:ext cx="(\d+)" cy="(\d+)"/) || a.match(/<xdr:ext cx="(\d+)" cy="(\d+)"/);
      out.push({row: Number((a.match(/<xdr:row>(\d+)<\/xdr:row>/) || [])[1] || 0), data: await mf.async("uint8array"), ext: /\.png$/i.test(mPath) ? "PNG" : "JPEG",
        w: ext ? Number(ext[1]) : 1, h: ext ? Number(ext[2]) : 1}); }
    return out.sort(function (p, q) { return p.row - q.row; });
  }
  var str = function (v) { return v === undefined || v === null ? "" : String(v).replace(/ /g, " ").trim(); };
  var hhmm = function (v) { if (typeof v !== "number") return str(v); var m = Math.round(v * 1440); return String(Math.floor(m / 60) % 24).padStart(2, "0") + ":" + String(m % 60).padStart(2, "0"); };

  // opts.picture(bytes, ext) -> {data, ext} lets the browser make the big map smaller before it goes into the PDF
  async function pdf(jsPDF, zip, d, opts) {
    opts = opts || {};
    var files = await sheetFiles(zip), main = pick(files, MAIN); if (!main) throw new Error("This form has no EFMS sheet.");
    var c = await cellsOf(zip, main), pics = await picturesOf(zip, main);
    var to = d.to, from = d.from;
    var doc = new jsPDF({unit: "mm", format: "a4"}), L = 16, R = 194, W = R - L, y = 16, NAVY = [11, 31, 63];
    var need = function (h) { if (y + h > 284) { doc.addPage(); y = 16; } };
    var font = function (st, sz, col) { doc.setFont("helvetica", st); doc.setFontSize(sz); var k = col || [0, 0, 0]; doc.setTextColor(k[0], k[1], k[2]); };
    var head = function (t) { need(12); y += 3; font("bold", 11.5, NAVY); doc.text(t, L, y); y += 1.6; doc.setDrawColor(NAVY[0], NAVY[1], NAVY[2]); doc.setLineWidth(0.4); doc.line(L, y, R, y); y += 5.2; };
    var pair = function (k, v) { font("bold", 10); var kl = doc.splitTextToSize(k, 62); font("normal", 10); var vl = doc.splitTextToSize(v || "", W - 66);
      var h = Math.max(kl.length, vl.length) * 4.6; need(h); font("bold", 10); doc.text(kl, L, y); font("normal", 10); doc.text(vl, L + 66, y); y += h + 0.8; };
    var para = function (t) { font("normal", 10); var ls = doc.splitTextToSize(t, W); need(ls.length * 4.6); doc.text(ls, L, y); y += ls.length * 4.6 + 1; };
    var put = async function (p, maxW, maxH) { if (!p) return; var w = maxW, h = w * p.h / p.w; if (h > maxH) { h = maxH; w = h * p.w / p.h; }
      need(h + 2); var img = opts.picture ? await opts.picture(p.data, p.ext) : {data: p.data, ext: p.ext};
      try { doc.addImage(img.data, img.ext, L + (W - w) / 2, y, w, h); } catch (e) { /* a picture that cannot be read is left out */ }
      y += h + 4; };

    font("bold", 16, NAVY); doc.text(str(c.B1) || "MOVEMENT COORDINATION REQUEST", 105, y, {align: "center"}); y += 7;
    font("bold", 12); doc.text(str(c.B2), 105, y, {align: "center"}); y += 9;
    pair(str(c.B4).replace(/:\s*$/, "") + ":", str(c.C4));
    pair(str(c.B5).replace(/:\s*$/, "") + ":", str(c.C5));
    pair(str(c.B6) + ":", str(c.C6));
    head(str(c.B8) || "1. REQUESTING ORGANISATION");
    pair(str(c.B9), str(c.C9)); pair(str(c.B10), str(c.C10)); pair(str(c.B11), str(c.C11));
    head((str(c.B13) || "2. PURPOSE OF MOVEMENT").replace(/:\s*$/, ""));
    [c.B14, c.B15, c.B16].map(str).filter(Boolean).forEach(para);
    head(str(c.B18) || "3. MOVEMENT DETAILS");
    // the table: the two legs of the round trip side by side
    var cols = [L, L + 50, L + 50 + (W - 50) / 2, R], rowsT = [
      ["", "UNP 5-20 to NAQ", "NAQ to UNP 5-20"],
      ["Total Vehicles", String(to.plates.length), String(from.plates.length)],
      ["Vehicle plates", to.plates.join("\n") || "-", from.plates.join("\n") || "-"],
      ["Total Personnel (staff)", String(to.staff), String(from.staff)]];
    doc.setLineWidth(0.25); doc.setDrawColor(120, 120, 120);
    rowsT.forEach(function (r, i) { var lines = r.map(function (t) { return t.split("\n"); }), h = Math.max.apply(null, lines.map(function (l) { return l.length; })) * 4.8 + 3;
      need(h); if (i === 0) { doc.setFillColor(11, 31, 63); doc.rect(L, y, W, h, "F"); } else if (i % 2 === 0) { doc.setFillColor(242, 244, 248); doc.rect(L, y, W, h, "F"); }
      for (var k = 0; k < 3; k++) { font(i === 0 || k === 0 ? "bold" : "normal", 10.5, i === 0 ? [255, 255, 255] : [0, 0, 0]); doc.text(lines[k], cols[k] + 2.5, y + 5.2); doc.rect(cols[k], y, cols[k + 1] - cols[k], h); }
      y += h; });
    y += 6;
    head((str(c.B22) || "4. ROUTE").replace(/:\s*$/, ""));
    [c.B23, c.B24].map(str).filter(Boolean).forEach(para);
    y += 1; await put(pics.filter(function (p) { return p.row < 58; })[0], W, 62);
    pair(str(c.B59).replace(/:\s*$/, "") + ":", hhmm(c.C59));
    pair(str(c.B60).replace(/:\s*$/, "") + ":", hhmm(c.C60));
    pair(str(c.B61).replace(/:\s*$/, "") + ":", hhmm(c.C61));
    y += 1;
    // route sequence
    var rs = [], cw = [L, L + 34, L + 92, L + 134, R];
    for (var r = 63; r <= 67; r++) { var row = ["B", "C", "D", "E"].map(function (k) { return str(c[k + r]); }); if (row.some(Boolean)) rs.push(row); }
    need(rs.length * 7.2);
    rs.forEach(function (row, i) { var ls = row.map(function (t, k) { font(i === 0 ? "bold" : "normal", 9.5); return doc.splitTextToSize(t, cw[k + 1] - cw[k] - 4); });
      var h = Math.max.apply(null, ls.map(function (l) { return l.length; })) * 4.4 + 2.6; need(h);
      if (i === 0) { doc.setFillColor(230, 234, 242); doc.rect(L, y, W, h, "F"); }
      for (var k = 0; k < 4; k++) { font(i === 0 ? "bold" : "normal", 9.5); doc.text(ls[k], cw[k] + 2, y + 4.8); doc.rect(cw[k], y, cw[k + 1] - cw[k], h); }
      y += h; });
    y += 5;
    await put(pics.filter(function (p) { return p.row >= 58; })[0], W * 0.8, 40);
    return doc;
  }

  var api = {fill: fill, pdf: pdf, longDate: longDate, reqId: reqId};
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.DECONF = api;
})(typeof window !== "undefined" ? window : this);
