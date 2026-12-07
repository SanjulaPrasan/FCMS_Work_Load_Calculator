/**
 * Client-side ExcelJS Exporter for FCMS Academic Workload Calculator.
 * Fetches `template.xlsx`, preserves all University of Kelaniya formatting
 * and merged cells, safely performs dynamic row insertion without corrupting
 * merges, injects live Excel formulas, fixes all 5 template bugs in SPEC.md,
 * and syncs the `Weights` tab to the Draft 01 PDF.
 */
(function (root, factory) {
  const rules =
    typeof module === "object" && module.exports
      ? require("./rules.js")
      : root.FCMSRules;
  const api = factory(rules);
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  root.FCMSExporter = api;
})(typeof globalThis !== "undefined" ? globalThis : window, function (R) {
  "use strict";

  function colToIndex(letters) {
    let num = 0;
    for (let i = 0; i < letters.length; i++) {
      num = num * 26 + (letters.charCodeAt(i) - 64);
    }
    return num;
  }

  function indexToCol(index) {
    let col = "";
    let n = index;
    while (n > 0) {
      const rem = (n - 1) % 26;
      col = String.fromCharCode(65 + rem) + col;
      n = Math.floor((n - 1) / 26);
    }
    return col;
  }

  function parseRange(rangeStr) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(rangeStr.trim());
    if (!m) return null;
    return {
      minCol: colToIndex(m[1].toUpperCase()),
      minRow: parseInt(m[2], 10),
      maxCol: colToIndex(m[3].toUpperCase()),
      maxRow: parseInt(m[4], 10),
    };
  }

  function setFormula(ws, row, col, formulaStr) {
    const clean = formulaStr.startsWith("=") ? formulaStr.slice(1) : formulaStr;
    ws.getCell(row, col).value = { formula: clean };
  }

  function createLayout() {
    return {
      // Sem 1 A1
      s1_a1_start: 11,
      s1_a1_end: 12,
      s1_a1_sub: 13,

      // Sem 1 A2
      s1_a2_start: 16,
      s1_a2_subj_end: 22,
      s1_a2_intern: 23,
      s1_a2_diss: 24,
      s1_a2_end: 24,
      s1_a2_sub: 25,

      // Sem 2 A1 (Row 29 is 'Semester (ii)' label)
      s2_a1_start: 30,
      s2_a1_end: 35,
      s2_a1_sub: 36,

      // Sem 2 A2
      s2_a2_start: 39,
      s2_a2_end: 46,
      s2_a2_sub: 47,

      // Category A Combined Totals
      cat_a_sub: 49,
      cat_a_total: 50,

      // Sem 1 B
      s1_b_start: 54,
      s1_b_end: 57,
      s1_b_sub: 58,

      // Sem 2 B
      s2_b_start: 62,
      s2_b_end: 65,
      s2_b_sub: 66,

      // Category B Combined Totals
      cat_b_sub: 67,
      cat_b_total: 68,

      // Sem 1 C
      s1_c_dept_hdr: 73,
      s1_c_dept_start: 74,
      s1_c_dept_end: 75,
      s1_c_fac_hdr: 76,
      s1_c_fac_start: 77,
      s1_c_fac_end: 78,
      s1_c_uni_hdr: 79,
      s1_c_uni_start: 80,
      s1_c_uni_end: 81,
      s1_c_sub: 82,

      // Sem 2 C
      s2_c_dept_hdr: 85,
      s2_c_dept_start: 86,
      s2_c_dept_end: 87,
      s2_c_fac_hdr: 88,
      s2_c_fac_start: 89,
      s2_c_fac_end: 90,
      s2_c_uni_hdr: 91,
      s2_c_uni_start: 92,
      s2_c_uni_end: 93,
      s2_c_sub: 94,

      // Category C Combined Totals & Grand Total
      cat_c_sub: 95,
      cat_c_total: 96,
      grand_total: 97,

      // Summary Table
      sum_a1: 102,
      sum_a2: 103,
      sum_cat_a: 104,
      sum_cat_b: 105,
      sum_cat_c: 106,
      sum_total: 107,
    };
  }

  function shiftLayout(layout, insertAt, amount, growFields) {
    if (amount <= 0) return;
    const growSet = new Set(growFields || []);
    for (const key of Object.keys(layout)) {
      if (growSet.has(key)) {
        layout[key] += amount;
      } else if (layout[key] >= insertAt) {
        layout[key] += amount;
      }
    }
  }

  function cloneStyle(style) {
    if (!style) return {};
    return JSON.parse(JSON.stringify(style));
  }

  function copyRowStyle(ws, srcRowNum, dstRowNum, maxCol) {
    const cols = maxCol || 14;
    const srcRow = ws.getRow(srcRowNum);
    const dstRow = ws.getRow(dstRowNum);
    if (srcRow.height != null) {
      dstRow.height = srcRow.height;
    }
    for (let c = 1; c <= cols; c++) {
      const srcCell = ws.getCell(srcRowNum, c);
      const dstCell = ws.getCell(dstRowNum, c);
      dstCell.style = cloneStyle(srcCell.style);
    }
  }

  /**
   * Safely insert `amount` rows at `insertAt`:
   * 1. Record & unmerge all merged ranges with maxRow >= insertAt.
   * 2. Splice `amount` empty rows at `insertAt`.
   * 3. Copy styles & row height from `styleSrcRow` (< insertAt) into new rows.
   * 4. Re-merge recorded ranges at their shifted row coordinates.
   * 5. Update tracked layout coordinates.
   */
  function safeInsertRows(ws, insertAt, amount, styleSrcRow, layout, growFields) {
    if (amount <= 0) return;

    const currentMerges = Array.isArray(ws.model.merges) ? [...ws.model.merges] : [];
    const affected = [];

    for (const coord of currentMerges) {
      const parsed = parseRange(coord);
      if (parsed && parsed.maxRow >= insertAt) {
        affected.push(parsed);
        ws.unMergeCells(coord);
      }
    }

    const blankRows = Array.from({ length: amount }, () => []);
    ws.spliceRows(insertAt, 0, ...blankRows);

    for (let r = insertAt; r < insertAt + amount; r++) {
      copyRowStyle(ws, styleSrcRow, r, 14);
    }

    for (const m of affected) {
      const newMinRow = m.minRow >= insertAt ? m.minRow + amount : m.minRow;
      const newMaxRow = m.maxRow + amount;
      ws.mergeCells(newMinRow, m.minCol, newMaxRow, m.maxCol);
    }

    shiftLayout(layout, insertAt, amount, growFields);
  }

  function clearRowValues(ws, row, startCol, endCol) {
    for (let c = startCol; c <= endCol; c++) {
      ws.getCell(row, c).value = null;
    }
  }

  function writeA1Section(ws, entries, semester, layout) {
    const startKey = semester === "Semester 1" ? "s1_a1_start" : "s2_a1_start";
    const endKey = semester === "Semester 1" ? "s1_a1_end" : "s2_a1_end";

    const startRow = layout[startKey];
    let endRow = layout[endKey];
    const capacity = endRow - startRow + 1;

    if (entries.length > capacity) {
      const extra = entries.length - capacity;
      safeInsertRows(ws, endRow + 1, extra, endRow, layout, [endKey]);
      endRow = layout[endKey];
    }

    for (let r = startRow; r <= endRow; r++) {
      clearRowValues(ws, r, 1, 11);
    }

    entries.forEach((entry, idx) => {
      const r = startRow + idx;
      const subLabel = R.A1_SUBCATEGORIES[entry.sub_category].label;
      const displayName = entry.course ? String(entry.course) : subLabel;

      ws.getCell(r, 1).value = displayName;
      ws.getCell(r, 2).value = Number(entry.hours);
      ws.getCell(r, 3).value = parseInt(entry.class_size, 10);
      const dCell = ws.getCell(r, 4);
      dCell.value = Number(entry.contribution_pct != null ? entry.contribution_pct : 100) / 100;
      dCell.numFmt = "0%";

      const { col, formula } = R.a1Formula(entry, r);
      setFormula(ws, r, colToIndex(col), formula);
      setFormula(ws, r, 11, `=SUM(E${r}:J${r})`);
    });
  }

  function isInternshipVivaOnly(entry) {
    const hasOther = Boolean(entry.a2_1 || entry.a2_2 || entry.a2_3 || entry.a2_4 || entry.a2_5);
    return !hasOther && Boolean(entry.a2_6) && entry.a2_6.viva_type === "Internship Viva";
  }

  function isDissertationSpecial(entry) {
    const hasSubjectParts = Boolean(entry.a2_1 || entry.a2_2 || entry.a2_3 || entry.a2_4);
    const hasA25 = Boolean(entry.a2_5);
    const hasDissViva = Boolean(entry.a2_6) && entry.a2_6.viva_type === "Dissertation Viva";
    return !hasSubjectParts && (hasA25 || hasDissViva);
  }

  function writeA2Row(ws, row, entry, defaultLabel) {
    const title = entry.course || defaultLabel || "";
    ws.getCell(row, 1).value = title;

    if (entry.credits != null && entry.credits !== "") {
      ws.getCell(row, 2).value = Number(entry.credits);
    }

    // Column C (Class size / dissertations / viva students).
    // For A2.6 Viva (both Internship and Dissertation), Col J uses
    // =(30/60)*C{r}*{num_vivas} when C{r} holds num_students_examined, or
    // =(30/60)*{num_students}*{num_vivas} if C{r} holds a different A2.5 count.
    let cVal = entry.class_size;
    let cHoldsViva = false;
    const a2_5 = entry.a2_5;
    const a2_6 = entry.a2_6;

    if (a2_5 && Number(a2_5.num_dissertations || 0) > 0) {
      cVal = parseInt(a2_5.num_dissertations, 10);
      if (a2_6 && parseInt(a2_6.num_students_examined || 0, 10) === cVal) {
        cHoldsViva = true;
      }
    } else if (
      (cVal == null || Number(cVal || 0) === 0) &&
      a2_6 &&
      Number(a2_6.num_students_examined || 0) > 0
    ) {
      cVal = parseInt(a2_6.num_students_examined, 10);
      cHoldsViva = true;
    }

    if (cVal != null && Number(cVal) > 0) {
      ws.getCell(row, 3).value = parseInt(cVal, 10);
    }

    const hasSubjectParts = Boolean(entry.a2_1 || entry.a2_2 || entry.a2_3 || entry.a2_4);
    if (hasSubjectParts) {
      const dCell = ws.getCell(row, 4);
      dCell.value = Number(entry.contribution_pct != null ? entry.contribution_pct : 100) / 100;
      dCell.numFmt = "0%";
    }

    const formulas = R.a2Formulas(entry, row, cHoldsViva);
    const cols = Object.keys(formulas);
    for (const colLetter of cols) {
      setFormula(ws, row, colToIndex(colLetter), formulas[colLetter]);
    }
    if (cols.length > 0) {
      setFormula(ws, row, 11, `=SUM(E${row}:J${row})`);
    }
  }

  function writeA2Sem1(ws, entries, layout) {
    const subjectEntries = [];
    const internEntries = [];
    const dissEntries = [];

    for (const e of entries) {
      if (isInternshipVivaOnly(e)) internEntries.push(e);
      else if (isDissertationSpecial(e)) dissEntries.push(e);
      else subjectEntries.push(e);
    }

    // 1. Insert extra subject rows before Internship row if needed
    const subjCap = layout.s1_a2_subj_end - layout.s1_a2_start + 1;
    if (subjectEntries.length > subjCap) {
      const extra = subjectEntries.length - subjCap;
      safeInsertRows(ws, layout.s1_a2_subj_end + 1, extra, layout.s1_a2_subj_end, layout, [
        "s1_a2_subj_end",
      ]);
    }

    for (let r = layout.s1_a2_start; r <= layout.s1_a2_subj_end; r++) {
      clearRowValues(ws, r, 1, 11);
    }
    subjectEntries.forEach((e, idx) => writeA2Row(ws, layout.s1_a2_start + idx, e));

    // 2. Internship (Whole year) row
    clearRowValues(ws, layout.s1_a2_intern, 2, 11);
    ws.getCell(layout.s1_a2_intern, 1).value = "Internship (Whole year)";
    if (internEntries.length > 0) {
      const first = { ...internEntries[0], course: internEntries[0].course || "Internship (Whole year)" };
      writeA2Row(ws, layout.s1_a2_intern, first, "Internship (Whole year)");

      if (internEntries.length > 1) {
        const extra = internEntries.length - 1;
        const insertPos = layout.s1_a2_intern + 1;
        safeInsertRows(ws, insertPos, extra, layout.s1_a2_intern, layout, []);
        internEntries.slice(1).forEach((extraE, idx) => {
          const r = insertPos + idx;
          clearRowValues(ws, r, 1, 11);
          writeA2Row(ws, r, extraE, "Internship (Whole year)");
        });
      }
    }

    // 3. Dissertation (Whole year) row (pair single A2.5 + single A2.6 cleanly)
    clearRowValues(ws, layout.s1_a2_diss, 2, 11);
    ws.getCell(layout.s1_a2_diss, 1).value = "Dissertation (Whole year)";
    if (dissEntries.length > 0) {
      const a25Only = dissEntries.filter((e) => e.a2_5 && !e.a2_6);
      const a26Only = dissEntries.filter((e) => e.a2_6 && !e.a2_5);
      const both = dissEntries.filter((e) => e.a2_5 && e.a2_6);

      const mergedDiss = [...both];
      const pairCount = Math.min(a25Only.length, a26Only.length);
      for (let i = 0; i < pairCount; i++) {
        mergedDiss.push({
          category: "A2",
          semester: "Semester 1",
          course: "Dissertation (Whole year)",
          a2_5: a25Only[i].a2_5,
          a2_6: a26Only[i].a2_6,
        });
      }
      mergedDiss.push(...a25Only.slice(pairCount), ...a26Only.slice(pairCount));

      const firstDiss = { ...mergedDiss[0], course: mergedDiss[0].course || "Dissertation (Whole year)" };
      writeA2Row(ws, layout.s1_a2_diss, firstDiss, "Dissertation (Whole year)");

      if (mergedDiss.length > 1) {
        const extra = mergedDiss.length - 1;
        const insertPos = layout.s1_a2_end + 1;
        safeInsertRows(ws, insertPos, extra, layout.s1_a2_diss, layout, ["s1_a2_end"]);
        mergedDiss.slice(1).forEach((extraE, idx) => {
          const r = insertPos + idx;
          clearRowValues(ws, r, 1, 11);
          writeA2Row(ws, r, extraE, "Dissertation (Whole year)");
        });
      }
    }
  }

  function writeA2Sem2(ws, entries, layout) {
    const cap = layout.s2_a2_end - layout.s2_a2_start + 1;
    if (entries.length > cap) {
      const extra = entries.length - cap;
      safeInsertRows(ws, layout.s2_a2_end + 1, extra, layout.s2_a2_end, layout, ["s2_a2_end"]);
    }

    for (let r = layout.s2_a2_start; r <= layout.s2_a2_end; r++) {
      clearRowValues(ws, r, 1, 11);
    }

    entries.forEach((e, idx) => {
      let defaultLbl = null;
      if (isInternshipVivaOnly(e)) defaultLbl = "Internship Viva";
      else if (isDissertationSpecial(e)) defaultLbl = "Dissertation";
      writeA2Row(ws, layout.s2_a2_start + idx, e, defaultLbl);
    });
  }

  function writeBSection(ws, entries, semester, layout) {
    const startKey = semester === "Semester 1" ? "s1_b_start" : "s2_b_start";
    const endKey = semester === "Semester 1" ? "s1_b_end" : "s2_b_end";

    const bySub = { B1: [], B2: [], B3: [], B4: [], B5: [] };
    for (const e of entries) bySub[e.sub_category].push(e);

    const rowPlan = [];
    if (semester === "Semester 1") {
      // Base template has B1, B2, B4, B5 (4 rows). Any B3 forces a dynamic row insertion.
      for (const sub of ["B1", "B2", "B3", "B4", "B5"]) {
        if (bySub[sub].length > 0) {
          for (const e of bySub[sub]) rowPlan.push([sub, e]);
        } else if (sub !== "B3") {
          rowPlan.push([sub, null]);
        }
      }
    } else {
      for (const sub of ["B1", "B2"]) {
        if (bySub[sub].length > 0) {
          for (const e of bySub[sub]) rowPlan.push([sub, e]);
        } else {
          rowPlan.push([sub, null]);
        }
      }
      if (bySub.B3.length > 0 || bySub.B4.length > 0) {
        for (const e of bySub.B3) rowPlan.push(["B3", e]);
        for (const e of bySub.B4) rowPlan.push(["B4", e]);
      } else {
        rowPlan.push(["B4", null]);
      }
      if (bySub.B5.length > 0) {
        for (const e of bySub.B5) rowPlan.push(["B5", e]);
      } else {
        rowPlan.push(["B5", null]);
      }
    }

    const startRow = layout[startKey];
    let endRow = layout[endKey];
    const cap = endRow - startRow + 1;

    if (rowPlan.length > cap) {
      const extra = rowPlan.length - cap;
      safeInsertRows(ws, endRow + 1, extra, endRow, layout, [endKey]);
      endRow = layout[endKey];
    }

    for (let r = startRow; r <= endRow; r++) {
      clearRowValues(ws, r, 1, 12);
    }

    rowPlan.forEach(([sub, entry], idx) => {
      const r = startRow + idx;
      if (!entry) {
        ws.getCell(r, 1).value = R.B_SUBCATEGORIES[sub].default_desc;
        return;
      }

      let desc = entry.description || R.B_SUBCATEGORIES[sub].default_desc;
      if (sub === "B3" && entry.visit_type && !desc.toLowerCase().includes(entry.visit_type.toLowerCase())) {
        desc = `${desc} (${entry.visit_type})`;
      } else if (sub === "B5" && entry.role && !desc.toLowerCase().includes(entry.role.toLowerCase())) {
        desc = `${desc} (${entry.role})`;
      }

      ws.getCell(r, 1).value = desc;
      const [bVal, cVal, dVal] = R.getBCellValues(entry);
      if (bVal != null) ws.getCell(r, 2).value = bVal;
      if (cVal != null) ws.getCell(r, 3).value = cVal;
      if (dVal != null) ws.getCell(r, 4).value = dVal;

      const { col, formula } = R.bFormula(entry, r);
      setFormula(ws, r, colToIndex(col), formula);
      setFormula(ws, r, 12, `=SUM(E${r}:I${r})`);
    });
  }

  function writeCSubblock(ws, entries, startKey, endKey, layout) {
    const startRow = layout[startKey];
    let endRow = layout[endKey];
    const cap = endRow - startRow + 1;

    if (entries.length > cap) {
      const extra = entries.length - cap;
      safeInsertRows(ws, endRow + 1, extra, endRow, layout, [endKey]);
      endRow = layout[endKey];
    }

    // Clear all template placeholder labels & stale values
    for (let r = startRow; r <= endRow; r++) {
      clearRowValues(ws, r, 1, 12);
    }

    entries.forEach((entry, idx) => {
      const r = startRow + idx;
      const sub = entry.sub_category;
      let desc = entry.description || R.C_SUBCATEGORIES[sub].label;
      if (entry.is_split) desc = `${desc} (50% Split)`;

      ws.getCell(r, 1).value = desc;
      const countVal = R.getCCountValue(entry);
      if (countVal != null) ws.getCell(r, 2).value = countVal;

      const { col, formula } = R.cFormula(entry, r);
      setFormula(ws, r, colToIndex(col), formula);
      setFormula(ws, r, 12, `=SUM(C${r}:K${r})`);
    });
  }

  function writeCSection(ws, entries, semester, layout) {
    const prefix = semester === "Semester 1" ? "s1_c" : "s2_c";

    // Clear stray template formula on Department sub-header row (originally L73)
    ws.getCell(layout[`${prefix}_dept_hdr`], 12).value = null;

    const c1 = entries.filter((e) => R.C_SUBCATEGORIES[e.sub_category].level === "C1");
    const c2 = entries.filter((e) => R.C_SUBCATEGORIES[e.sub_category].level === "C2");
    const c3 = entries.filter((e) => R.C_SUBCATEGORIES[e.sub_category].level === "C3");

    writeCSubblock(ws, c1, `${prefix}_dept_start`, `${prefix}_dept_end`, layout);
    writeCSubblock(ws, c2, `${prefix}_fac_start`, `${prefix}_fac_end`, layout);
    writeCSubblock(ws, c3, `${prefix}_uni_start`, `${prefix}_uni_end`, layout);
  }

  function rewriteAllTotalsAndSummary(ws, layout, post) {
    // 1. Sem 1 A1 Subtotal (Cols E:J + K) — fixes missing F13:J13
    for (let c = 5; c <= 10; c++) {
      const col = indexToCol(c);
      setFormula(ws, layout.s1_a1_sub, c, `=SUM(${col}${layout.s1_a1_start}:${col}${layout.s1_a1_end})`);
    }
    setFormula(ws, layout.s1_a1_sub, 11, `=SUM(K${layout.s1_a1_start}:K${layout.s1_a1_end})`);

    // 2. Sem 1 A2 Subtotal (Cols E:K)
    for (let c = 5; c <= 11; c++) {
      const col = indexToCol(c);
      setFormula(ws, layout.s1_a2_sub, c, `=SUM(${col}${layout.s1_a2_start}:${col}${layout.s1_a2_end})`);
    }

    // 3. Sem 2 A1 Subtotal (Cols E:K) — fixes missing F36, H36, J36
    for (let c = 5; c <= 11; c++) {
      const col = indexToCol(c);
      setFormula(ws, layout.s2_a1_sub, c, `=SUM(${col}${layout.s2_a1_start}:${col}${layout.s2_a1_end})`);
    }

    // 4. Sem 2 A2 Subtotal (Cols E:K)
    for (let c = 5; c <= 11; c++) {
      const col = indexToCol(c);
      setFormula(ws, layout.s2_a2_sub, c, `=SUM(${col}${layout.s2_a2_start}:${col}${layout.s2_a2_end})`);
    }

    // 5. Category A Combined Totals (Rows 49 & 50 shifted)
    for (let c = 5; c <= 11; c++) {
      const col = indexToCol(c);
      setFormula(
        ws,
        layout.cat_a_sub,
        c,
        `=${col}${layout.s1_a1_sub}+${col}${layout.s1_a2_sub}+${col}${layout.s2_a1_sub}+${col}${layout.s2_a2_sub}`
      );
    }
    setFormula(ws, layout.cat_a_total, 13, `=K${layout.cat_a_sub}`);

    // 6. Category B Subtotals & Totals (E:I and L; clear unused J:K)
    for (const [subR, startR, endR] of [
      [layout.s1_b_sub, layout.s1_b_start, layout.s1_b_end],
      [layout.s2_b_sub, layout.s2_b_start, layout.s2_b_end],
    ]) {
      for (const c of [5, 6, 7, 8, 9, 12]) {
        const col = indexToCol(c);
        setFormula(ws, subR, c, `=SUM(${col}${startR}:${col}${endR})`);
      }
      ws.getCell(subR, 10).value = null;
      ws.getCell(subR, 11).value = null;
    }

    for (const c of [5, 6, 7, 8, 9, 12]) {
      const col = indexToCol(c);
      setFormula(ws, layout.cat_b_sub, c, `=${col}${layout.s1_b_sub}+${col}${layout.s2_b_sub}`);
    }
    ws.getCell(layout.cat_b_sub, 10).value = null;
    ws.getCell(layout.cat_b_sub, 11).value = null;
    setFormula(ws, layout.cat_b_total, 13, `=L${layout.cat_b_sub}`);

    // 7. Category C Subtotals & Totals (C:L across Dept + Faculty + Uni data rows)
    const cBlocks = [
      [
        layout.s1_c_sub,
        layout.s1_c_dept_start,
        layout.s1_c_dept_end,
        layout.s1_c_fac_start,
        layout.s1_c_fac_end,
        layout.s1_c_uni_start,
        layout.s1_c_uni_end,
      ],
      [
        layout.s2_c_sub,
        layout.s2_c_dept_start,
        layout.s2_c_dept_end,
        layout.s2_c_fac_start,
        layout.s2_c_fac_end,
        layout.s2_c_uni_start,
        layout.s2_c_uni_end,
      ],
    ];
    for (const [subR, d1, d2, f1, f2, u1, u2] of cBlocks) {
      for (let c = 3; c <= 12; c++) {
        const col = indexToCol(c);
        setFormula(ws, subR, c, `=SUM(${col}${d1}:${col}${d2},${col}${f1}:${col}${f2},${col}${u1}:${col}${u2})`);
      }
    }

    for (let c = 3; c <= 12; c++) {
      const col = indexToCol(c);
      setFormula(ws, layout.cat_c_sub, c, `=${col}${layout.s1_c_sub}+${col}${layout.s2_c_sub}`);
    }
    setFormula(ws, layout.cat_c_total, 13, `=L${layout.cat_c_sub}`);

    // 8. Grand Total (M97 shifted)
    setFormula(
      ws,
      layout.grand_total,
      13,
      `=M${layout.cat_a_total}+M${layout.cat_b_total}+M${layout.cat_c_total}`
    );

    // 9. Summary Table (Rows 102..107 shifted)
    // A1 row
    let r = layout.sum_a1;
    setFormula(ws, r, 2, `=K${layout.s1_a1_sub}`);
    setFormula(ws, r, 3, `=K${layout.s2_a1_sub}`);
    setFormula(ws, r, 4, `=B${r}+C${r}`);
    setFormula(ws, r, 5, "=$E$6/3");
    setFormula(ws, r, 6, `=D${r}-E${r}`);

    // A2 row
    r = layout.sum_a2;
    setFormula(ws, r, 2, `=K${layout.s1_a2_sub}`);
    setFormula(ws, r, 3, `=K${layout.s2_a2_sub}`);
    setFormula(ws, r, 4, `=B${r}+C${r}`);
    ws.getCell(r, 5).value = null;
    ws.getCell(r, 6).value = null;

    // Category A row
    r = layout.sum_cat_a;
    setFormula(ws, r, 2, `=K${layout.s1_a1_sub}+K${layout.s1_a2_sub}`);
    setFormula(ws, r, 3, `=K${layout.s2_a1_sub}+K${layout.s2_a2_sub}`);
    setFormula(ws, r, 4, `=B${r}+C${r}`);
    ws.getCell(r, 5).value = null;
    ws.getCell(r, 6).value = null;

    // Category B row
    r = layout.sum_cat_b;
    const supFloor = R.getSupervisionFloor(post);
    setFormula(ws, r, 2, `=L${layout.s1_b_sub}`);
    setFormula(ws, r, 3, `=L${layout.s2_b_sub}`);
    setFormula(ws, r, 4, `=B${r}+C${r}`);
    ws.getCell(r, 5).value = supFloor != null ? supFloor : null;
    setFormula(ws, r, 6, `=IF(ISNUMBER(E${r}),D${r}-E${r},"")`);

    // Category C row
    r = layout.sum_cat_c;
    setFormula(ws, r, 2, `=L${layout.s1_c_sub}`);
    setFormula(ws, r, 3, `=L${layout.s2_c_sub}`);
    setFormula(ws, r, 4, `=B${r}+C${r}`);
    ws.getCell(r, 5).value = null;
    ws.getCell(r, 6).value = null;

    // Total (A+B+C) row — FIXES B107/C107 A2 DOUBLE-COUNTING BUG
    r = layout.sum_total;
    setFormula(ws, r, 2, `=SUM(B${layout.sum_cat_a}:B${layout.sum_cat_c})`);
    setFormula(ws, r, 3, `=SUM(C${layout.sum_cat_a}:C${layout.sum_cat_c})`);
    setFormula(ws, r, 4, `=D${layout.sum_cat_a}+D${layout.sum_cat_b}+D${layout.sum_cat_c}`);
    setFormula(ws, r, 5, "=$E$6");
    setFormula(ws, r, 6, `=D${r}-E${r}`);
  }

  function syncWeightsSheet(wb) {
    const ws = wb.getWorksheet("Weights");
    if (!ws) return;
    ws.getCell("D33").value = "MCQ- 3 Hours";
    ws.getCell("D34").value = "Essay Type/ Case type- 1 hour for 100 marks * total number of student";
    ws.getCell("D35").value = "15 m per Assignment * number of student";
    ws.getCell("D36").value = "30m per group * number of Groups";
    ws.getCell("C5").value =
      "AF = 1.0 (Class Size <= 40); AF = 0.005 x Class Size + 0.8 (Class Size > 40)";

    const d60 = String(ws.getCell("D60").value || "").trim();
    if (!d60.includes("30")) {
      ws.getCell("D60").value = `${d60} (Maximum of 30 hours per subcommittee served per year)`.trim();
    }
    const d68 = String(ws.getCell("D68").value || "").trim();
    if (!d68.includes("30")) {
      ws.getCell("D68").value = `${d68} (Maximum of 30 hours per year)`.trim();
    }
  }

  /**
   * Generate a populated .xlsx buffer from a template ArrayBuffer using ExcelJS.
   * @param {Object} profile - { department, lecturer_name, post, year }
   * @param {Array} entries - Workload task entries
   * @param {ArrayBuffer|Uint8Array} templateBuffer - Raw bytes of template.xlsx
   * @param {Object} [excelJsLib] - Optional ExcelJS reference (defaults to global ExcelJS)
   * @returns {Promise<{ buffer: ArrayBuffer|Uint8Array, layout: Object }>}
   */
  async function exportWorkloadFromBuffer(profile, entries, templateBuffer, excelJsLib) {
    const ExcelLib =
      excelJsLib ||
      (typeof globalThis !== "undefined" && globalThis.ExcelJS) ||
      (typeof window !== "undefined" && window.ExcelJS) ||
      (typeof ExcelJS !== "undefined" ? ExcelJS : null);
    if (!ExcelLib) {
      throw new Error("ExcelJS library is not loaded.");
    }

    const wb = new ExcelLib.Workbook();
    await wb.xlsx.load(templateBuffer);
    wb.calcProperties.fullCalcOnLoad = true;

    const ws = wb.getWorksheet("Sheet01");
    if (!ws) {
      throw new Error("template.xlsx is missing expected worksheet 'Sheet01'.");
    }

    const layout = createLayout();

    // Staff Profile Header
    const department = String(profile.department || "Finance").trim() || "Finance";
    const lecturerName = String(profile.lecturer_name || "").trim();
    const post = String(profile.post);
    const minHours = R.getMinHours(post);

    ws.getCell("A1").value = `Academic Staff Work Loads - Department of ${department}`;
    ws.getCell("E4").value = lecturerName;
    ws.getCell("E5").value = post;
    ws.getCell("E6").value = minHours;

    // Expand 50/50 split annual Category C roles
    const expanded = R.expandSplitEntries(entries || []);

    const s1A1 = expanded.filter((e) => e.category === "A1" && e.semester === "Semester 1");
    const s2A1 = expanded.filter((e) => e.category === "A1" && e.semester === "Semester 2");
    const s1A2 = expanded.filter((e) => e.category === "A2" && e.semester === "Semester 1");
    const s2A2 = expanded.filter((e) => e.category === "A2" && e.semester === "Semester 2");
    const s1B = expanded.filter((e) => e.category === "B" && e.semester === "Semester 1");
    const s2B = expanded.filter((e) => e.category === "B" && e.semester === "Semester 2");
    const s1C = expanded.filter((e) => e.category === "C" && e.semester === "Semester 1");
    const s2C = expanded.filter((e) => e.category === "C" && e.semester === "Semester 2");

    // Populate sections top-to-bottom so row insertions cascade cleanly
    writeA1Section(ws, s1A1, "Semester 1", layout);
    writeA2Sem1(ws, s1A2, layout);
    writeA1Section(ws, s2A1, "Semester 2", layout);
    writeA2Sem2(ws, s2A2, layout);
    writeBSection(ws, s1B, "Semester 1", layout);
    writeBSection(ws, s2B, "Semester 2", layout);
    writeCSection(ws, s1C, "Semester 1", layout);
    writeCSection(ws, s2C, "Semester 2", layout);

    // Rewrite every total, subtotal, grand total, and summary formula
    rewriteAllTotalsAndSummary(ws, layout, post);

    // Sync Weights sheet text to PDF authority
    syncWeightsSheet(wb);

    const outBuffer = await wb.xlsx.writeBuffer();
    return { buffer: outBuffer, layout };
  }

  /**
   * Fetch `./template.xlsx` in the browser, populate it, and return `{ blob, filename, layout }`.
   */
  async function exportWorkloadBrowser(profile, entries, templateUrl) {
    const url = templateUrl || "./template.xlsx";
    const resp = await fetch(url);
    if (!resp.ok) {
      throw new Error(`Failed to fetch ${url} (HTTP ${resp.status}). Serve web/ over HTTP.`);
    }
    const templateBuf = await resp.arrayBuffer();
    const { buffer, layout } = await exportWorkloadFromBuffer(profile, entries, templateBuf);

    const safeName =
      String(profile.lecturer_name || "Lecturer")
        .trim()
        .replace(/[^A-Za-z0-9_-]+/g, "_")
        .replace(/^_+|_+$/g, "") || "Lecturer";
    const safeYear =
      String(profile.year || new Date().getFullYear())
        .trim()
        .replace(/[^A-Za-z0-9_-]+/g, "_") || String(new Date().getFullYear());

    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    return {
      blob,
      filename: `Workload_${safeName}_${safeYear}.xlsx`,
      layout,
    };
  }

  return {
    createLayout,
    exportWorkloadFromBuffer,
    exportWorkloadBrowser,
  };
});
