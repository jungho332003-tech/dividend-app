// 인라인 스크립트 없이(CSP 'self') 동작하도록 data-* 속성으로 기능을 연결합니다.
(function () {
  "use strict";

  // 확인창이 필요한 폼
  document.querySelectorAll("form[data-confirm]").forEach(function (form) {
    form.addEventListener("submit", function (e) {
      if (!window.confirm(form.getAttribute("data-confirm"))) e.preventDefault();
    });
  });

  // 체크박스 전체 선택
  document.querySelectorAll("input[data-check-all]").forEach(function (all) {
    var name = all.getAttribute("data-check-all");
    var boxes = all.form.querySelectorAll('input[type=checkbox][name="' + name + '"]');
    all.addEventListener("change", function () {
      boxes.forEach(function (b) { b.checked = all.checked; });
    });
  });
  // 선택한 항목이 없으면 제출 막기
  document.querySelectorAll("[data-need-checked]").forEach(function (btn) {
    btn.addEventListener("click", function (e) {
      var name = btn.getAttribute("data-need-checked");
      if (!btn.form.querySelector('input[type=checkbox][name="' + name + '"]:checked')) {
        e.preventDefault();
        window.alert("받을 자료를 먼저 선택하세요.");
      }
    });
  });

  // 인쇄
  document.querySelectorAll("[data-print]").forEach(function (btn) {
    btn.addEventListener("click", function () { window.print(); });
  });

  // 표 검색
  document.querySelectorAll("input[data-filter-table]").forEach(function (input) {
    var table = document.querySelector(input.getAttribute("data-filter-table"));
    var counter = document.querySelector("[data-filter-count]");
    if (!table) return;
    var rows = Array.prototype.slice.call(table.tBodies[0].rows);
    input.addEventListener("input", function () {
      var words = input.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
      var shown = 0;
      rows.forEach(function (tr) {
        var text = tr.textContent.toLowerCase();
        var ok = words.every(function (w) { return text.indexOf(w) !== -1; });
        tr.classList.toggle("hidden", !ok);
        if (ok) shown++;
      });
      if (counter) counter.textContent = shown;
    });
  });

  // 권한 매트릭스 일괄 설정
  function matrixRows(kind) {
    var t = document.querySelector('table[data-matrix="' + kind + '"]');
    return t ? Array.prototype.slice.call(t.tBodies[0].rows) : [];
  }
  function setLevel(tr, level) {
    var radio = tr.querySelector('input[type=radio][value="' + level + '"]');
    if (radio) radio.checked = true;
  }
  document.querySelectorAll("[data-set-level]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var level = btn.getAttribute("data-set-level");
      matrixRows(btn.getAttribute("data-kind")).forEach(function (tr) { setLevel(tr, level); });
    });
  });
  document.querySelectorAll("[data-mask-sensitive]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      matrixRows(btn.getAttribute("data-kind")).forEach(function (tr) {
        var tag = tr.getAttribute("data-tag");
        var checked = tr.querySelector("input[type=radio]:checked");
        if ((tag === "sensitive" || tag === "personal") && (!checked || checked.value === "show")) setLevel(tr, "mask");
      });
    });
  });

  // 업로드 화면: 자료 종류에 따라 입력칸 전환
  var uploadForm = document.querySelector("form[data-upload-form]");
  if (uploadForm) {
    var sync = function () {
      var kindInput = uploadForm.querySelector("input[name=kind]:checked");
      var kind = kindInput ? kindInput.value : "payroll";
      uploadForm.querySelectorAll("[data-kind-only]").forEach(function (el) {
        el.classList.toggle("hidden", el.getAttribute("data-kind-only") !== kind);
      });
      var at = uploadForm.querySelector("input[name=publish_at]");
      var later = uploadForm.querySelector("input[name=publish][value=later]");
      if (at && later) at.classList.toggle("hidden", !later.checked);
    };
    uploadForm.addEventListener("change", sync);
    sync();
  }

  // 표 → CSV 저장 (엑셀에서 한글이 깨지지 않도록 BOM 포함)
  document.querySelectorAll("[data-export-table]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var table = document.querySelector(btn.getAttribute("data-export-table"));
      if (!table) return;
      var lines = Array.prototype.map.call(table.rows, function (tr) {
        return Array.prototype.map.call(tr.cells, function (td) {
          return '"' + td.textContent.trim().replace(/"/g, '""') + '"';
        }).join(",");
      });
      var blob = new Blob(["﻿" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
      var a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = btn.getAttribute("data-filename") || "export.csv";
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
    });
  });
})();
