"use strict";
(function () {
  var C = window.Core, $ = function (id) { return document.getElementById(id); };
  var SAMPLE = [
    ["번호", "이름", "과정", "기간", "수료일", "발급기관"],
    ["2026-001", "김하늘", "사무 자동화 입문", "2026.11.02 ~ 11.27", "2026년 11월 27일", "새싹배움터(가상)"],
    ["2026-002", "이바다", "사무 자동화 입문", "2026.11.02 ~ 11.27", "2026년 11월 27일", "새싹배움터(가상)"],
    ["2026-003", "박새봄", "엑셀 실무", "2026.11.09 ~ 12.04", "2026년 12월 4일", "새싹배움터(가상)"]
  ].map(function (r) { return r.join("\t"); }).join("\n");
  var template = null;
  function say(ok, msg) { var s = $("status"); s.className = ok ? "ok" : "err"; s.textContent = msg; }
  function current() { return template || C.sampleCertificate(); }
  function info(name, tpl) {
    $("tplInfo").textContent = "사용 중: " + name + " / 바꿀 항목: " + (C.templateTags(tpl).join(", ") || "없음");
  }
  function useSample() { template = null; $("tpl").value = ""; info("예시 수료증", current()); }
  function table() { return C.toTable(C.parseDelimited($("list").value)); }
  function quote(v) { return /[\t\n"]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }

  $("list").value = SAMPLE;
  useSample();
  $("dlSample").addEventListener("click", function () {
    C.download(C.zipWrite(C.sampleCertificate().entries), "예시_수료증_양식.docx", "docx", $("again"));
  });
  $("resetTpl").addEventListener("click", useSample);
  $("tpl").addEventListener("change", async function () {
    var f = this.files[0];
    if (!f) return;
    try {
      var t = await C.openTemplate(await f.arrayBuffer());
      info(f.name, t);
      template = t;
      $("status").className = "";
    } catch (e) { useSample(); say(false, e.message); }
  });
  $("data").addEventListener("change", async function () {
    var f = this.files[0];
    if (!f) return;
    try {
      var buf = await f.arrayBuffer();
      if (/\.xlsx$/i.test(f.name)) {
        var rows = await C.readXlsx(buf);
        $("list").value = rows.map(function (r) { return r.map(quote).join("\t"); }).join("\n");
      } else $("list").value = C.decodeText(buf);
      $("table").replaceChildren();
      $("status").className = "";
    } catch (e) { $("list").value = ""; say(false, e.message); }
  });
  $("preview").addEventListener("click", function () {
    try {
      var t = table(), el = document.createElement("table");
      [t.headers].concat(t.rows.slice(0, 5).map(function (m) { return t.headers.map(function (h) { return m.get(h); }); }))
        .forEach(function (cells, i) {
          var tr = el.insertRow();
          cells.forEach(function (v) { var c = document.createElement(i ? "td" : "th"); c.textContent = v; tr.appendChild(c); });
        });
      $("table").replaceChildren(el);
      say(true, "모두 " + t.rows.length + "줄입니다. 앞의 5줄까지 보여 드립니다.");
    } catch (e) { say(false, e.message); }
  });
  $("make").addEventListener("click", function () {
    $("again").replaceChildren();
    try {
      var tpl = current(), t = table(), tags = C.templateTags(tpl);
      if (!tags.length) throw new Error("양식에 {{항목}} 표시가 없습니다.");
      var missing = tags.filter(function (x) { return t.headers.indexOf(x) < 0; });
      if (missing.length) throw new Error("명단 첫 줄에 없는 항목: " + missing.join(", "));
      var pattern = $("pattern").value;
      var unknown = Array.from(pattern.matchAll(C.TAG), function (m) { return m[1]; })
        .filter(function (x) { return t.headers.indexOf(x) < 0; });
      if (unknown.length) throw new Error("파일 이름 규칙의 항목이 명단에 없습니다: " + unknown.join(", "));
      var used = new Set(), blanks = [];
      var files = t.rows.map(function (values, i) {
        if (tags.some(function (x) { return !values.get(x); })) blanks.push(i + 2);
        return { name: C.fileName(pattern, values, i, used, tpl.kind), data: C.fill(tpl, values) };
      });
      C.download(C.zipWrite(files), "문서_" + files.length + "건.zip", "zip", $("again"));
      say(true, files.length + "개 파일을 ZIP으로 만들었습니다." +
        (blanks.length ? "\n빈 칸이 있는 줄(항목 이름 줄 포함 번호): " + blanks.join(", ") : ""));
    } catch (e) { say(false, e.message); }
  });
})();
