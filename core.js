"use strict";
/* 공통 엔진: ZIP, DOCX·HWPX 태그 채우기, XLSX·CSV 읽기. 외부 라이브러리 없음. */
(function (root) {
  var W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  var HP = "http://www.hancom.co.kr/hwpml/2011/paragraph";
  var XML_NS = "http://www.w3.org/XML/1998/namespace";
  var TAG = /\{\{\s*([^{}]+?)\s*\}\}/g;
  var MAX_UNZIPPED = 80 * 1024 * 1024;
  var MAX_ROWS = 500;
  var enc = new TextEncoder();

  /* ---------- ZIP ---------- */
  var CRC = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(b) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  function concat(chunks) {
    var len = chunks.reduce(function (a, c) { return a + c.length; }, 0);
    var out = new Uint8Array(len), p = 0;
    chunks.forEach(function (c) { out.set(c, p); p += c.length; });
    return out;
  }
  function zipWrite(entries) {
    var parts = [], central = [], offset = 0, now = new Date();
    var time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    var date = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    entries.forEach(function (e) {
      var name = enc.encode(e.name), crc = crc32(e.data), size = e.data.length;
      var lh = new Uint8Array(30), l = new DataView(lh.buffer);
      l.setUint32(0, 0x04034b50, true); l.setUint16(4, 20, true); l.setUint16(6, 0x0800, true);
      l.setUint16(10, time, true); l.setUint16(12, date, true); l.setUint32(14, crc, true);
      l.setUint32(18, size, true); l.setUint32(22, size, true); l.setUint16(26, name.length, true);
      parts.push(lh, name, e.data);
      var ch = new Uint8Array(46), c = new DataView(ch.buffer);
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
      c.setUint16(12, time, true); c.setUint16(14, date, true); c.setUint32(16, crc, true);
      c.setUint32(20, size, true); c.setUint32(24, size, true); c.setUint16(28, name.length, true);
      c.setUint32(42, offset, true);
      central.push(ch, name);
      offset += 30 + name.length + size;
    });
    var cd = concat(central);
    var end = new Uint8Array(22), d = new DataView(end.buffer);
    d.setUint32(0, 0x06054b50, true); d.setUint16(8, entries.length, true); d.setUint16(10, entries.length, true);
    d.setUint32(12, cd.length, true); d.setUint32(16, offset, true);
    return concat(parts.concat([cd, end]));
  }
  async function inflate(data) {
    if (typeof DecompressionStream === "undefined") throw new Error("이 브라우저는 압축 해제를 지원하지 않습니다. 최신 Chrome이나 Edge에서 열어 주세요.");
    var stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  async function zipRead(buf) {
    var bytes = new Uint8Array(buf), v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var bad = new Error("파일을 읽지 못했습니다. 암호가 걸렸거나 옛 형식(.doc, .hwp, .xls)이면 새 형식(.docx, .hwpx, .xlsx)으로 다시 저장해 주세요.");
    var eocd = -1;
    for (var i = bytes.length - 22; i >= 0 && i >= bytes.length - 22 - 65535; i--) {
      if (v.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw bad;
    var count = v.getUint16(eocd + 10, true), p = v.getUint32(eocd + 16, true);
    var out = [], total = 0, dec = new TextDecoder();
    for (var n = 0; n < count; n++) {
      if (v.getUint32(p, true) !== 0x02014b50) throw bad;
      var flags = v.getUint16(p + 8, true), method = v.getUint16(p + 10, true);
      var csize = v.getUint32(p + 20, true), usize = v.getUint32(p + 24, true);
      var nlen = v.getUint16(p + 28, true), xlen = v.getUint16(p + 30, true), clen = v.getUint16(p + 32, true);
      var lo = v.getUint32(p + 42, true);
      var name = dec.decode(bytes.subarray(p + 46, p + 46 + nlen));
      total += usize;
      if ((flags & 1) || (method !== 0 && method !== 8)) throw bad;
      if (total > MAX_UNZIPPED) throw new Error("파일이 너무 큽니다.");
      var start = lo + 30 + v.getUint16(lo + 26, true) + v.getUint16(lo + 28, true);
      var raw = bytes.subarray(start, start + csize);
      if (!name.endsWith("/")) out.push({ name: name, data: method === 8 ? await inflate(raw) : raw.slice() });
      p += 46 + nlen + xlen + clen;
    }
    return out;
  }

  /* ---------- XML ---------- */
  function parseXml(bytes) {
    var doc = new DOMParser().parseFromString(new TextDecoder().decode(bytes), "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error("파일 내부 내용을 읽지 못했습니다.");
    return doc;
  }
  function serialize(doc) {
    var xml = new XMLSerializer().serializeToString(doc);
    if (!xml.startsWith("<?xml")) xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml;
    return enc.encode(xml);
  }

  /* ---------- 문서 양식 ---------- */
  var KINDS = {
    docx: { parts: /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/, ns: W, br: "br" },
    hwpx: { parts: /^Contents\/(section\d+|masterpage\d+|header)\.xml$/, ns: HP, br: "lineBreak" }
  };
  async function openTemplate(buf) {
    var entries = await zipRead(buf);
    var has = function (re) { return entries.some(function (e) { return re.test(e.name); }); };
    if (has(/^word\/document\.xml$/)) return { kind: "docx", entries: entries };
    if (has(/^Contents\/section\d+\.xml$/)) return { kind: "hwpx", entries: entries };
    throw new Error("Word(.docx)나 한글(.hwpx) 양식만 쓸 수 있습니다.");
  }
  // {{이름}}이 여러 조각으로 저장되기도 해서, 문단 단위로 글자 조각을 이어 붙여 찾습니다.
  function paragraphs(doc, ns) {
    var map = new Map();
    Array.prototype.forEach.call(doc.getElementsByTagNameNS(ns, "t"), function (t) {
      var p = t.parentNode;
      while (p && !(p.localName === "p" && p.namespaceURI === ns)) p = p.parentNode;
      if (!p) return;
      if (!map.has(p)) map.set(p, []);
      var nodes = map.get(p);
      Array.prototype.forEach.call(t.childNodes, function (c) { if (c.nodeType === 3) nodes.push(c); });
    });
    return map;
  }
  function templateTags(tpl) {
    var found = new Set(), k = KINDS[tpl.kind];
    tpl.entries.forEach(function (e) {
      if (!k.parts.test(e.name)) return;
      paragraphs(parseXml(e.data), k.ns).forEach(function (nodes) {
        var text = nodes.map(function (n) { return n.nodeValue; }).join("");
        for (var m of text.matchAll(TAG)) found.add(m[1]);
      });
    });
    return Array.from(found);
  }
  function clean(value) {
    return String(value ?? "").replace(/\r\n?/g, "\n").replace(/\t/g, " ").replace(/[\u0000-\u0009\u000B-\u001F\uFFFE\uFFFF]/g, "");
  }
  // 첫 줄은 node에 넣고, 나머지 줄은 줄바꿈 요소를 사이에 넣어 뒤에 붙입니다.
  function writeText(node, head, lines, tail, kind) {
    var doc = node.ownerDocument, k = KINDS[kind];
    var last = lines.length - 1;
    node.nodeValue = head + lines[0] + (last === 0 ? tail : "");
    if (kind === "docx") node.parentNode.setAttributeNS(XML_NS, "xml:space", "preserve");
    if (last === 0) return;
    var anchor = kind === "docx" ? node.parentNode : node;
    var parent = anchor.parentNode, next = anchor.nextSibling;
    for (var i = 1; i <= last; i++) {
      var text = lines[i] + (i === last ? tail : "");
      var br = doc.createElementNS(k.ns, (kind === "docx" ? "w:" : "hp:") + k.br);
      parent.insertBefore(br, next);
      if (kind === "docx") {
        var t = doc.createElementNS(k.ns, "w:t");
        t.setAttributeNS(XML_NS, "xml:space", "preserve");
        t.textContent = text;
        parent.insertBefore(t, next);
      } else parent.insertBefore(doc.createTextNode(text), next);
    }
  }
  function fillPart(bytes, values, kind) {
    var doc = parseXml(bytes), changed = false;
    paragraphs(doc, KINDS[kind].ns).forEach(function (nodes, p) {
      var starts = [], text = "";
      nodes.forEach(function (n) { starts.push(text.length); text += n.nodeValue; });
      var matches = Array.from(text.matchAll(TAG));
      if (!matches.length) return;
      function locate(pos) {
        var i = starts.length - 1;
        while (starts[i] > pos) i--;
        return i;
      }
      for (var x = matches.length - 1; x >= 0; x--) {
        var m = matches[x], a = m.index, b = a + m[0].length;
        var i = locate(a), j = locate(b - 1);
        var lines = clean(values.get(m[1])).split("\n");
        var head = nodes[i].nodeValue.slice(0, a - starts[i]);
        var tail = nodes[j].nodeValue.slice(b - starts[j]);
        if (i === j) writeText(nodes[i], head, lines, tail, kind);
        else {
          for (var y = i + 1; y < j; y++) nodes[y].nodeValue = "";
          nodes[j].nodeValue = tail;
          if (kind === "docx") nodes[j].parentNode.setAttributeNS(XML_NS, "xml:space", "preserve");
          writeText(nodes[i], head, lines, "", kind);
        }
      }
      changed = true;
      if (kind === "hwpx") {   // 저장돼 있던 줄 배치 정보는 지워 한글이 다시 계산하게 합니다.
        Array.from(p.childNodes).forEach(function (c) { if (c.localName === "linesegarray") p.removeChild(c); });
      }
    });
    return changed ? serialize(doc) : bytes;
  }
  function fill(tpl, values) {
    var k = KINDS[tpl.kind];
    return zipWrite(tpl.entries.map(function (e) {
      var data = e.data;
      if (k.parts.test(e.name)) data = fillPart(data, values, tpl.kind);
      else if (tpl.kind === "hwpx" && e.name === "Preview/PrvText.txt") {
        data = enc.encode(new TextDecoder().decode(data).replace(TAG, function (all, key) {
          return values.has(key) ? clean(values.get(key)) : all;
        }));
      }
      return { name: e.name, data: data };
    }));
  }

  /* ---------- 명단: CSV·붙여넣기 ---------- */
  function decodeText(buf) {
    try { return new TextDecoder("utf-8", { fatal: true }).decode(buf); }
    catch (e) { return new TextDecoder("euc-kr").decode(buf); }   // 한글 엑셀의 CSV 저장 방식
  }
  function parseDelimited(text) {
    text = text.replace(/^\uFEFF/, "");
    var delim = text.split("\n", 1)[0].indexOf("\t") >= 0 ? "\t" : ",";
    var rows = [], row = [], cell = "", quoted = false;
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (quoted) {
        if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false; }
        else cell += c;
      } else if (c === '"' && cell === "") quoted = true;
      else if (c === delim) { row.push(cell); cell = ""; }
      else if (c === "\n") { row.push(cell); rows.push(row); row = []; cell = ""; }
      else if (c !== "\r") cell += c;
    }
    row.push(cell); rows.push(row);
    return rows;
  }

  /* ---------- 명단: XLSX (첫 번째 시트) ---------- */
  function els(node, name) { return Array.from(node.getElementsByTagName("*")).filter(function (e) { return e.localName === name; }); }
  function richText(el) {
    return els(el, "t").filter(function (t) { return t.parentNode.localName !== "rPh"; })
      .map(function (t) { return t.textContent; }).join("");
  }
  function formatNumber(raw, id, code, date1904) {
    var n = Number(raw);
    if (!isFinite(n)) return raw;
    var bare = (code || "").replace(/"[^"]*"|\[[^\]]*\]|\\./g, "");
    var builtinDate = (id >= 14 && id <= 17) || id === 22 || (id >= 27 && id <= 36) || (id >= 50 && id <= 58);
    var builtinTime = (id >= 18 && id <= 21) || (id >= 45 && id <= 47);
    var isDate = builtinDate || /[yd]/i.test(bare), isTime = builtinTime || /[hs]/i.test(bare);
    if (isDate || isTime) {
      var d = new Date(Math.round((n + (date1904 ? 1462 : 0) - 25569) * 86400000));
      var two = function (x) { return String(x).padStart(2, "0"); };
      var day = /년/.test(code || "")
        ? d.getUTCFullYear() + "년 " + (d.getUTCMonth() + 1) + "월 " + d.getUTCDate() + "일"
        : d.getUTCFullYear() + "-" + two(d.getUTCMonth() + 1) + "-" + two(d.getUTCDate());
      var clock = two(d.getUTCHours()) + ":" + two(d.getUTCMinutes());
      return isDate ? (isTime ? day + " " + clock : day) : clock;
    }
    var decimals = id === 2 || id === 4 || id === 10 ? 2 : ((bare.split(";")[0].match(/\.(0+)/) || [])[1] || "").length;
    var fixed = !!(code && /0/.test(bare)) || (id >= 1 && id <= 4) || id === 9 || id === 10;
    if (id === 9 || id === 10 || bare.indexOf("%") >= 0) return (n * 100).toFixed(decimals) + "%";
    if (id === 3 || id === 4 || /#,##|0,0/.test(bare)) return n.toLocaleString("en-US", { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
    if (fixed) {
      var s = n.toFixed(decimals);
      var zeros = (bare.match(/^(0+)$/) || [])[1];           // 001 같은 번호 서식
      return zeros ? s.padStart(zeros.length, "0") : s;
    }
    return String(Math.round(n * 1e10) / 1e10);
  }
  async function readXlsx(buf) {
    var files = new Map((await zipRead(buf)).map(function (e) { return [e.name, e.data]; }));
    var xml = function (n) { return files.has(n) ? parseXml(files.get(n)) : null; };
    var wb = xml("xl/workbook.xml");
    if (!wb) throw new Error("엑셀(.xlsx) 파일이 아닙니다.");
    var sheet = els(wb, "sheet").filter(function (s) { return !/hidden/i.test(s.getAttribute("state") || ""); })[0];
    var rid = sheet.getAttribute("r:id");
    var rel = els(xml("xl/_rels/workbook.xml.rels"), "Relationship").filter(function (r) { return r.getAttribute("Id") === rid; })[0];
    var target = rel.getAttribute("Target").replace(/^\//, "");
    if (!target.startsWith("xl/")) target = "xl/" + target;
    var shared = xml("xl/sharedStrings.xml");
    shared = shared ? els(shared, "si").map(richText) : [];
    var styles = xml("xl/styles.xml"), formats = [], codes = new Map();
    if (styles) {
      els(styles, "numFmt").forEach(function (f) { codes.set(Number(f.getAttribute("numFmtId")), f.getAttribute("formatCode")); });
      var xfs = els(styles, "cellXfs")[0];
      if (xfs) formats = els(xfs, "xf").map(function (x) { return Number(x.getAttribute("numFmtId") || 0); });
    }
    var pr = els(wb, "workbookPr")[0];
    var date1904 = !!pr && /^(1|true)$/.test(pr.getAttribute("date1904") || "");
    var rows = [];
    els(xml(target), "row").forEach(function (r) {
      var row = [];
      els(r, "c").forEach(function (c, index) {
        var ref = (c.getAttribute("r") || "").match(/^[A-Z]+/);
        var col = ref ? ref[0].split("").reduce(function (a, ch) { return a * 26 + ch.charCodeAt(0) - 64; }, 0) - 1 : index;
        var type = c.getAttribute("t") || "n";
        var v = els(c, "v")[0], raw = v ? v.textContent : "";
        var out = "";
        if (type === "s") out = shared[Number(raw)] || "";
        else if (type === "inlineStr") out = richText(c);
        else if (type === "b") out = raw === "1" ? "TRUE" : "FALSE";
        else if (type === "str" || type === "e" || type === "d") out = raw;
        else if (raw !== "") {
          var id = formats[Number(c.getAttribute("s") || 0)] || 0;
          out = formatNumber(raw, id, codes.get(id), date1904);
        }
        if (col < 200) row[col] = out;
      });
      for (var i = 0; i < row.length; i++) if (row[i] === undefined) row[i] = "";
      rows.push(row);
    });
    return rows;
  }

  function toTable(rows) {
    rows = rows.filter(function (r) { return r.some(function (v) { return String(v).trim() !== ""; }); });
    if (rows.length < 2) throw new Error("명단에는 항목 이름 줄과 내용 1줄 이상이 필요합니다.");
    var headers = rows[0].map(function (h) { return String(h).trim(); });
    var named = headers.filter(Boolean);
    if (new Set(named).size !== named.length) throw new Error("첫 줄에 같은 항목 이름이 두 번 있습니다.");
    if (rows.length - 1 > MAX_ROWS) throw new Error("한 번에 " + MAX_ROWS + "줄까지 만들 수 있습니다.");
    return {
      headers: named,
      rows: rows.slice(1).map(function (r) {
        var m = new Map();
        headers.forEach(function (h, k) { if (h) m.set(h, String(r[k] ?? "").trim()); });
        return m;
      })
    };
  }
  function fileName(pattern, values, index, used, ext) {
    var base = pattern.replace(TAG, function (_, k) { return values.get(k) ?? ""; })
      .replace(/[\\\/:*?"<>|\u0000-\u001F]/g, "_").replace(/^[. ]+|[. ]+$/g, "").slice(0, 100);
    if (!base) base = "문서_" + (index + 1);
    if (/^(con|prn|aux|nul|com\d|lpt\d)$/i.test(base)) base = "_" + base;
    var name = base, n = 2;
    while (used.has(name.toLowerCase())) name = base + " (" + n++ + ")";
    used.add(name.toLowerCase());
    return name + "." + ext;
  }

  /* ---------- 내장 예시 양식 (직접 만든 것) ---------- */
  function para(text, size, align, before, after, bold) {
    return '<w:p><w:pPr><w:spacing w:before="' + before + '" w:after="' + after + '"/><w:jc w:val="' + align + '"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕"/>' + (bold ? "<w:b/>" : "") +
      '<w:sz w:val="' + size + '"/><w:szCs w:val="' + size + '"/></w:rPr><w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>';
  }
  function makeDocx(body) {
    var files = {
      "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
      "_rels/.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
      "word/document.xml": '<w:document xmlns:w="' + W + '"><w:body>' + body +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1400" w:right="1300" w:bottom="1300" w:left="1300" w:header="700" w:footer="700" w:gutter="0"/></w:sectPr></w:body></w:document>'
    };
    return {
      kind: "docx",
      entries: Object.keys(files).map(function (n) {
        return { name: n, data: enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + files[n]) };
      })
    };
  }
  function sampleCertificate() {
    return makeDocx(
      para("제 {{번호}} 호", 22, "left", 0, 600) + para("수 료 증", 72, "center", 600, 1200, true) +
      para("성명 : {{이름}}", 32, "left", 0, 240) + para("과정 : {{과정}}", 32, "left", 0, 240) +
      para("기간 : {{기간}}", 32, "left", 0, 960) + para("위 사람은 위 과정을 성실히 마쳤기에 이 증서를 드립니다.", 30, "center", 0, 1600) +
      para("{{수료일}}", 28, "center", 0, 900) + para("{{발급기관}}", 40, "center", 0, 0, true));
  }
  function sampleMinutes() {
    return makeDocx(
      para("회 의 록", 48, "center", 0, 480, true) +
      para("회의명 : {{회의명}}", 22, "left", 0, 120) + para("일시 : {{일시}}", 22, "left", 0, 120) +
      para("장소 : {{장소}}", 22, "left", 0, 120) + para("참석자 : {{참석자}}", 22, "left", 0, 360) +
      para("■ 주요 결론", 26, "left", 0, 120, true) + para("{{주요결론}}", 22, "left", 0, 360) +
      para("■ 논의 내용", 26, "left", 0, 120, true) + para("{{논의내용}}", 22, "left", 0, 360) +
      para("■ 할 일", 26, "left", 0, 120, true) + para("{{할일}}", 22, "left", 0, 0));
  }

  var MIME = {
    docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    hwpx: "application/hwp+zip", zip: "application/zip"
  };
  var lastUrl = null;
  function download(bytes, name, ext, holder) {
    if (lastUrl) URL.revokeObjectURL(lastUrl);
    lastUrl = URL.createObjectURL(new Blob([bytes], { type: MIME[ext] }));
    var a = document.createElement("a");
    a.href = lastUrl; a.download = name; a.textContent = "내려받기가 안 되면 여기를 누르세요: " + name;
    if (holder) holder.replaceChildren(a);
    a.click();
  }

  root.Core = {
    TAG: TAG, zipRead: zipRead, zipWrite: zipWrite, openTemplate: openTemplate, templateTags: templateTags, fill: fill,
    decodeText: decodeText, parseDelimited: parseDelimited, readXlsx: readXlsx, toTable: toTable, fileName: fileName,
    sampleCertificate: sampleCertificate, sampleMinutes: sampleMinutes, download: download
  };
})(window);
