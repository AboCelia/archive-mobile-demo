/* Enter = زي Tab: ينقل للخانة اللي بعدها في شاشات الإدخال، وآخر خانة بتحفظ.
 *
 * القواعد (طلب المستخدم ٢١/١٢/٢٠٢٦):
 * - Enter في خانة نص/رقم/تاريخ → الخانة القابلة للكتابة اللي بعدها، زي Tab بالظبط.
 * - آخر خانة في الفورم → Enter ما بيعملش حاجة خالص: **مش بيحفظ ومش بيبعت الفورم**
 *   (طلب المستخدم ٢١/١٢: «مش يغيّر الصفحة»). الحفظ بالزرار بس.
 * - الملاحظات (textarea) زي ما هي: Enter سطر جديد.
 * - القوايم (select) بتتخطى، والخانات المقفولة/المقروءة بس مش بتوقف.
 * - صناديق البحث والفلترة (فورم GET، أو type=search، أو اسم q/search/s_...) Enter فيها يبحث — مش بنلمسه.
 * - أي فورم فيه data-enter="off" بيتساب على حاله.
 */
(function () {
  var SKIP_TYPES = {hidden: 1, checkbox: 1, radio: 1, file: 1, submit: 1, button: 1,
                    reset: 1, image: 1, color: 1, range: 1, search: 1};
  var SEARCH_NAMES = /^(q|s|search|query)$|^s_/i;

  function tagOf(el) {
    return (el && el.tagName) ? String(el.tagName).toUpperCase() : "";
  }

  function visible(el) {
    if (el.offsetParent === undefined) { return true; }   // في الاختبارات مفيش تخطيط
    return el.offsetParent !== null;
  }

  function usable(el) {
    if (!el) { return false; }
    var tag = tagOf(el);
    if (tag === "TEXTAREA" || tag === "SELECT") {
      return !el.disabled && !el.readOnly && visible(el);
    }
    if (tag !== "INPUT") { return false; }
    var type = String(el.type || "text").toLowerCase();
    if (SKIP_TYPES[type]) { return false; }
    if (el.disabled || el.readOnly) { return false; }
    return visible(el);
  }

  function isSearch(el) {
    if (String(el.type || "").toLowerCase() === "search") { return true; }
    return SEARCH_NAMES.test(String(el.name || ""));
  }

  function nextIndex(fields, from) {
    for (var i = from + 1; i < fields.length; i++) {
      if (usable(fields[i])) { return i; }
    }
    return -1;
  }

  function handle(event) {
    if (event.key !== "Enter" || event.isComposing) { return; }
    if (event.shiftKey || event.ctrlKey || event.altKey || event.metaKey) { return; }
    var el = event.target;
    if (tagOf(el) !== "INPUT") { return; }
    if (!usable(el) || isSearch(el)) { return; }
    var form = el.form;
    if (!form) { return; }
    if (String(form.method || "get").toLowerCase() !== "post") { return; }
    if (form.getAttribute && form.getAttribute("data-enter") === "off") { return; }
    var fields = Array.prototype.slice.call(form.querySelectorAll("input,select,textarea"));
    var index = nextIndex(fields, fields.indexOf(el));
    if (index >= 0) {
      event.preventDefault();
      var next = fields[index];
      if (next.focus) { next.focus(); }
      if (tagOf(next) === "INPUT" && next.select) {
        try { next.select(); } catch (error) { /* مش كل الحقول بتتقبل التحديد */ }
      }
      return;
    }
    // آخر خانة: Enter ما بيعملش حاجة. بنمنع الإرسال الافتراضي بس، ومفيش submit.
    event.preventDefault();
  }

  if (typeof window !== "undefined") {
    window.enterNav = {nextIndex: nextIndex, usable: usable, isSearch: isSearch,
                       handle: handle};
  }
  if (typeof document !== "undefined" && document.addEventListener) {
    document.addEventListener("keydown", handle, true);
  }
})();
