"use strict";
(function () {
  var $ = function (id) { return document.getElementById(id); };
  var table = new Map();   // 표시 → 원래 값. 저장하지 않습니다.
  var RULES = [
    ["이메일", /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g],
    ["주민번호", /(?<!\d)\d{6}\s?-\s?[1-8]\d{6}(?!\d)/g],
    ["카드번호", /(?<!\d)(?:\d{4}[- ]?){3}\d{4}(?!\d)/g],
    ["전화", /(?<![\d-])(?:\+82[- ]?(?:0)?1\d|0\d{1,2})[- .)]?\d{3,4}[- .]?\d{4}(?![\d-])/g],
    ["사업자번호", /(?<![\d-])\d{3}-\d{2}-\d{5}(?![\d-])/g]
  ];
  function say(ok, msg) { var s = $("status"); s.className = ok ? "ok" : "err"; s.textContent = msg; }
  function mask(text, words) {
    table = new Map();
    var seen = new Map(), counts = {};
    function token(kind, value) {
      var key = kind + "\u0000" + value;
      if (!seen.has(key)) {
        counts[kind] = (counts[kind] || 0) + 1;
        var t = "[" + kind + counts[kind] + "]";
        seen.set(key, t); table.set(t, value);
      }
      return seen.get(key);
    }
    RULES.forEach(function (r) { text = text.replace(r[1], function (v) { return token(r[0], v); }); });
    var list = Array.from(new Set(words)).sort(function (a, b) { return b.length - a.length; });
    if (list.length) {
      // 긴 말부터 한 번에 바꿔, 이미 바꾼 표시는 다시 건드리지 않습니다.
      var esc = list.map(function (w) { return w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); });
      var re = new RegExp("(\\[(?:이메일|주민번호|카드번호|전화|사업자번호)\\d+\\])|(" + esc.join("|") + ")", "g");
      text = text.replace(re, function (all, done, word) { return done ? done : token("가림", word); });
    }
    return { text: text, counts: counts };
  }
  $("mask").addEventListener("click", function () {
    var src = $("source").value;
    if (!src.trim()) return say(false, "원문을 먼저 붙여넣으세요.");
    if (/\[(이메일|주민번호|카드번호|전화|사업자번호|가림)\d+\]/.test(src)) return say(false, "원문에 [전화1] 같은 표시가 이미 있습니다. 지우고 다시 해 주세요.");
    var words = $("words").value.split("\n").map(function (w) { return w.trim(); }).filter(Boolean);
    var result = mask(src, words);
    $("masked").value = result.text;
    var found = Object.keys(result.counts).map(function (k) { return k + " " + result.counts[k] + "개"; });
    $("summary").textContent = found.length ? "바꾼 값: " + found.join(", ") : "바꾼 값이 없습니다.";
    var missed = words.filter(function (w) { return src.indexOf(w) < 0; });
    say(true, "결과를 눈으로 확인한 뒤 복사하세요." + (missed.length ? "\n원문에 없는 말: " + missed.join(", ") : ""));
  });
  $("copy").addEventListener("click", async function () {
    try { await navigator.clipboard.writeText($("masked").value); say(true, "복사했습니다."); }
    catch (e) { $("masked").select(); say(true, "선택한 글을 직접 복사하세요."); }
  });
  $("restore").addEventListener("click", function () {
    var lost = [];
    var out = $("reply").value.replace(/\[\s*(이메일|주민번호|카드번호|전화|사업자번호|가림)\s*(\d+)\s*\]/g, function (all, k, n) {
      var t = "[" + k + n + "]";
      if (table.has(t)) return table.get(t);
      lost.push(all); return all;
    });
    $("restored").value = out;
    say(!lost.length && table.size > 0, table.size === 0 ? "먼저 1번과 2번에서 가리기를 해 주세요."
      : lost.length ? "되돌리지 못한 표시: " + lost.join(", ") : "되돌렸습니다.");
  });
})();
