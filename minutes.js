"use strict";
(function () {
  var C = window.Core, $ = function (id) { return document.getElementById(id); };
  var template = null, tags = [];
  function say(ok, msg) { var s = $("status"); s.className = ok ? "ok" : "err"; s.textContent = msg; }
  function current() { return template || C.sampleMinutes(); }
  function render(name) {
    tags = C.templateTags(current());
    $("tplInfo").textContent = "사용 중: " + name + " / 채울 항목: " + (tags.join(", ") || "없음");
    $("fields").replaceChildren();
    tags.forEach(function (t, i) {
      var label = document.createElement("label"), area = document.createElement("textarea");
      label.className = "field"; label.textContent = t; label.htmlFor = "f" + i; area.id = "f" + i;
      $("fields").append(label, area);
    });
  }
  render("예시 회의록");
  $("dlSample").addEventListener("click", function () {
    C.download(C.zipWrite(C.sampleMinutes().entries), "예시_회의록_양식.docx", "docx", $("again"));
  });
  $("tpl").addEventListener("change", async function () {
    var f = this.files[0];
    if (!f) return;
    try {
      var t = await C.openTemplate(await f.arrayBuffer());
      if (!C.templateTags(t).length) throw new Error("양식에 {{항목}} 표시가 없습니다.");
      template = t; render(f.name); $("status").className = "";
    } catch (e) { template = null; this.value = ""; render("예시 회의록"); say(false, e.message); }
  });
  $("copy").addEventListener("click", async function () {
    var memo = $("memo").value.trim();
    if (!memo) return say(false, "회의 메모를 먼저 붙여넣으세요.");
    var shape = "{\n" + tags.map(function (t) { return "  " + JSON.stringify(t) + ": \"\""; }).join(",\n") + "\n}";
    var text = "아래 회의 메모를 정리해 JSON 하나만 답하세요. 설명이나 코드 표시는 붙이지 마세요.\n" +
      "- 항목 이름은 그대로 쓰고, 값은 모두 문자열로 쓰세요. 여러 줄은 \\n으로 나누세요.\n" +
      "- 메모에 없는 내용은 지어내지 말고 빈 문자열로 두세요.\n\n" + shape + "\n\n[회의 메모]\n" + memo;
    $("prompt").value = text;
    try { await navigator.clipboard.writeText(text); say(true, "복사했습니다. 쓰던 AI에 붙여넣으세요."); }
    catch (e) { $("prompt").hidden = false; $("prompt").select(); say(true, "아래 요청문을 선택해 복사하세요."); }
  });
  $("apply").addEventListener("click", function () {
    var raw = $("answer").value, a = raw.indexOf("{"), b = raw.lastIndexOf("}");
    var data;
    try { data = JSON.parse(raw.slice(a, b + 1)); } catch (e) { data = null; }
    if (!data || Array.isArray(data) || typeof data !== "object") return say(false, "답에서 JSON을 읽지 못했습니다. AI에게 'JSON만 다시 달라'고 해 보세요.");
    var missing = [];
    tags.forEach(function (t, i) {
      if (!Object.prototype.hasOwnProperty.call(data, t)) return missing.push(t);
      var v = data[t];
      $("f" + i).value = Array.isArray(v) ? v.map(String).join("\n") : String(v ?? "");
    });
    say(!missing.length, missing.length ? "답에 없는 항목: " + missing.join(", ") : "칸을 채웠습니다. 내용을 확인한 뒤 문서를 만드세요.");
  });
  $("make").addEventListener("click", function () {
    try {
      var tpl = current(), values = new Map(tags.map(function (t, i) { return [t, $("f" + i).value]; }));
      var empty = tags.filter(function (t) { return !values.get(t).trim(); });
      if (empty.length === tags.length) throw new Error("채운 칸이 없습니다.");
      C.download(C.fill(tpl, values), "회의록." + tpl.kind, tpl.kind, $("again"));
      say(true, "문서를 만들었습니다." + (empty.length ? "\n비어 있는 항목: " + empty.join(", ") : ""));
    } catch (e) { say(false, e.message); }
  });
})();
