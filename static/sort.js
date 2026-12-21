/* ترتيب أي جدول من رأس العمود: ضغطة ترتّب، ضغطة تانية تعكس (طلب المستخدم ٢١/١٢).
   الترتيب بيحصل على الصفوف المعروضة في الصفحة دي، وكل شاشة بتحتفظ بترتيبها. */
(function () {
  "use strict";
  var KEY = "tableSort:" + location.pathname;

  function toLatin(text) {
    return String(text || "").replace(/[\u0660-\u0669\u06F0-\u06F9]/g, function (ch) {
      var i = "٠١٢٣٤٥٦٧٨٩".indexOf(ch);
      return i < 0 ? "0123456789"["۰۱۲۳۴۵۶۷۸۹".indexOf(ch)] : i;
    });
  }

  function key(text) {
    var t = toLatin(text).trim();
    if (!t) return { empty: true };
    var m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return { date: new Date(+m[3], +m[2] - 1, +m[1]).getTime() };
    m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?$/);
    if (m) return { date: new Date(+m[1], +m[2] - 1, +m[3]).getTime() };
    var n = t.replace(/[,\s\u066c]/g, "").replace(/[−–—]/g, "-");
    if (/^-?\d+(\.\d+)?$/.test(n)) return { num: parseFloat(n) };
    return { text: t };
  }

  function compare(a, b) {
    // الفاضي آخر النتايج في الاتجاهين
    if (a.empty || b.empty) return (a.empty ? 1 : 0) - (b.empty ? 1 : 0);
    if (a.num !== undefined && b.num !== undefined) return a.num - b.num;
    if (a.date !== undefined && b.date !== undefined) return a.date - b.date;
    var sa = a.text !== undefined ? a.text : (a.num !== undefined ? a.num : a.date);
    var sb = b.text !== undefined ? b.text : (b.num !== undefined ? b.num : b.date);
    // الأرقام والتواريخ قبل النصوص لما النوعين مختلفين
    var rankA = a.text !== undefined ? 2 : 1, rankB = b.text !== undefined ? 2 : 1;
    if (rankA !== rankB) return rankA - rankB;
    return String(sa).localeCompare(String(sb), "ar", { numeric: true, sensitivity: "base" });
  }

  function cellText(row, index) {
    var cell = row.children[index];
    return cell ? cell.textContent : "";
  }

  function clearMarks(table) {
    Array.prototype.forEach.call(table.querySelectorAll("th"), function (th) {
      th.classList.remove("sorted-asc", "sorted-desc");
      th.removeAttribute("aria-sort");
      var badge = th.querySelector(".sort-mark");
      if (badge) badge.remove();
    });
  }

  function mark(th, dir) {
    th.classList.add(dir === 1 ? "sorted-asc" : "sorted-desc");
    th.setAttribute("aria-sort", dir === 1 ? "ascending" : "descending");
    var badge = document.createElement("span");
    badge.className = "sort-mark";
    badge.textContent = dir === 1 ? "▲" : "▼";
    th.appendChild(badge);
  }

  function sortTable(table, index, dir) {
    var body = table.tBodies[0];
    if (!body) return;
    var rows = Array.prototype.slice.call(body.rows);
    rows.sort(function (r1, r2) {
      var result = compare(key(cellText(r1, index)), key(cellText(r2, index)));
      return dir === 1 ? result : -result;
    });
    rows.forEach(function (row) { body.appendChild(row); });
  }

  function prepare(table, tableIndex) {
    var head = table.tHead;
    if (!head || !head.rows.length) return;
    var cells = head.rows[head.rows.length - 1].children;
    Array.prototype.forEach.call(cells, function (th, index) {
      if (th.hasAttribute("colspan") || th.classList.contains("no-sort")) return;
      th.classList.add("sortable");
      th.addEventListener("click", function (event) {
        if (event.target.closest("a,button,input,select")) return;
        var dir = th.classList.contains("sorted-asc") ? -1 : 1;
        clearMarks(table);
        mark(th, dir);
        sortTable(table, index, dir);
        try {
          sessionStorage.setItem(KEY + ":" + tableIndex,
            JSON.stringify({ column: index, dir: dir }));
        } catch (e) { /* التخزين مقفول؟ الترتيب شغال عادي */ }
      });
    });
    var saved = null;
    try { saved = JSON.parse(sessionStorage.getItem(KEY + ":" + tableIndex) || "null"); }
    catch (e) { saved = null; }
    if (saved && typeof saved.column === "number" && cells[saved.column]) {
      var target = cells[saved.column];
      clearMarks(table);
      mark(target, saved.dir === -1 ? -1 : 1);
      sortTable(table, saved.column, saved.dir === -1 ? -1 : 1);
    }
  }

  function run() {
    var tables = document.querySelectorAll("table");
    Array.prototype.forEach.call(tables, function (table, index) {
      if (table.classList.contains("no-sort") || table.classList.contains("diff-matrix")) return;
      prepare(table, index);
    });
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", run);
  } else {
    run();
  }
})();
