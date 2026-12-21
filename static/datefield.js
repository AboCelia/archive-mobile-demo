/* حقل التاريخ بيكتب نفسه: أرقام بس، والشرطات بتتحط لوحدها.
   يقبل الأرقام العربية-الهندية والإنجليزية، والشرطات اللي بيكتبها المستخدم،
   وأي تاريخ ملزوق جاهز (20/12/2026 أو 2026-12-20). */
(function () {
  var AR = "٠١٢٣٤٥٦٧٨٩";
  function latin(text) {
    var out = "";
    for (var i = 0; i < text.length; i++) {
      var index = AR.indexOf(text.charAt(i));
      out += index >= 0 ? String(index) : text.charAt(i);
    }
    return out;
  }
  function format(raw) {
    var text = latin(raw || "");
    // تاريخ ملزوق بصيغة سنة-شهر-يوم: بنقلبه يوم/شهر/سنة
    var iso = text.match(/^\s*(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})\s*$/);
    if (iso) {
      return pad(iso[3]) + "/" + pad(iso[2]) + "/" + iso[1];
    }
    var digits = text.replace(/\D/g, "");
    if (!digits) { return ""; }
    if (digits.length <= 2) { return digits; }
    if (digits.length <= 4) { return digits.slice(0, 2) + "/" + digits.slice(2); }
    return digits.slice(0, 2) + "/" + digits.slice(2, 4) + "/" + digits.slice(4, 8);
  }
  function pad(value) {
    value = String(value);
    return value.length === 1 ? "0" + value : value;
  }
  function attach(input) {
    if (input.dataset.dateReady) { return; }
    input.dataset.dateReady = "1";
    input.setAttribute("dir", "ltr");
    input.setAttribute("inputmode", "numeric");
    input.setAttribute("autocomplete", "off");
    if (!input.getAttribute("placeholder")) { input.setAttribute("placeholder", "dd/mm/yyyy"); }
    input.addEventListener("input", function () {
      var atEnd = input.selectionStart === input.value.length;
      var next = format(input.value);
      if (next !== input.value) {
        input.value = next;
        if (atEnd) { try { input.setSelectionRange(next.length, next.length); } catch (e) {} }
      }
    });
    input.addEventListener("blur", function () {
      input.value = format(input.value);
    });
  }
  function start() {
    var fields = document.querySelectorAll("input[data-date]");
    for (var i = 0; i < fields.length; i++) { attach(fields[i]); }
  }
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", start);
  } else {
    start();
  }
  window.dateFieldFormat = format;
})();
