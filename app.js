/**
 * FCMS Academic Workload Calculator — Standalone Zero-Backend UI Controller.
 * Depends on global FCMSRules (rules.js) and FCMSExporter (excel_exporter.js).
 */
(function () {
  "use strict";

  const R = window.FCMSRules;
  const EX = window.FCMSExporter;
  const STORAGE_KEY = "fcms_workload_session_v1";

  // -------------------------------------------------------------------------
  // Application State
  // -------------------------------------------------------------------------
  const state = {
    profile: {
      department: "Finance",
      lecturer_name: "",
      post: "Senior Lecturer Grade I and II",
      year: String(new Date().getFullYear()),
    },
    entries: [],
    editingId: null,
    selectedCategory: "A1",
    // Wizard form model (re-initialized cleanly when switching categories or editing)
    form: {},
  };

  let toastTimer = null;

  function uid() {
    return Math.random().toString(36).slice(2, 10);
  }

  function escapeHtml(str) {
    return String(str == null ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function showToast(message) {
    const el = document.getElementById("toast");
    el.textContent = message;
    el.classList.remove("hidden");
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.add("hidden"), 2800);
  }

  function persistLocal() {
    try {
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({ profile: state.profile, entries: state.entries })
      );
    } catch (_) {
      // Ignore storage quota / private-mode restrictions
    }
  }

  function restoreLocal() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw);
      if (parsed && parsed.profile && Array.isArray(parsed.entries)) {
        if (!R.ACADEMIC_POSTS[parsed.profile.post]) {
          parsed.profile.post = "Senior Lecturer Grade I and II";
        }
        state.profile = { ...state.profile, ...parsed.profile };
        state.entries = parsed.entries.map((e) => ({ ...e, id: e.id || uid() }));
      }
    } catch (_) {
      // Ignore malformed localStorage
    }
  }

  // -------------------------------------------------------------------------
  // Default Form Models & Entry -> Form Hydration
  // -------------------------------------------------------------------------
  function defaultFormFor(cat) {
    if (cat === "A1") {
      return {
        semester: "Semester 1",
        course: "",
        sub_category: "A1.1",
        mode: "First Time",
        input_mode: "hours",
        hours: 45,
        credits: 3,
        class_size: 60,
        contribution_pct: 100,
      };
    }
    if (cat === "A2") {
      return {
        semester: "Semester 1",
        a2_mode: "subject", // "subject" | "dissertation" | "viva"
        course: "",
        credits: 3,
        class_size: 60,
        contribution_pct: 100,
        use_21: true,
        a21_mcq: 0,
        a21_essay: 2,
        a21_case: 0,
        use_22: false,
        a22_mcq: 0,
        a22_essay: 1,
        a22_case: 0,
        use_23: true,
        a23_role: "First Examiner",
        a23_mcq: false,
        a23_ec: true,
        a23_marks: 100,
        use_24: false,
        a24_ind: 1,
        a24_grp: 0,
        a24_grpa: 0,
        // A2.5
        a25_role: "1st Examiner",
        a25_count: 5,
        // A2.6
        a26_type: "Internship Viva",
        a26_students: 10,
        a26_vivas: 1,
      };
    }
    if (cat === "B") {
      return {
        semester: "Semester 1",
        sub_category: "B1",
        description: "",
        students: 5,
        weeks: 15,
        visit_type: "Residential",
        days: 2,
        num_groups: 5,
        role: "Secretary / Chair / Editor-in-Chief",
        count: 1,
        allocation: 1.0,
      };
    }
    // Category C
    return {
      semester: "Semester 1",
      level: "C1",
      sub_category: "C1-1",
      description: "",
      split_50_50: false,
      mode: "Subject Coordinator (teaches part)",
      num_subjects: 1,
      weeks: 15,
      num_courses: 1,
      evaluations_per_course: 2,
      num_students: 60,
      num_events: 2,
      hours_per_event: 10,
      num_committees: 1,
      num_sittings: 5,
      num_meetings: 10,
    };
  }

  function hydrateFormFromEntry(entry) {
    const base = defaultFormFor(entry.category);
    base.semester = entry.semester || "Semester 1";

    if (entry.category === "A1") {
      base.course = entry.course || "";
      base.sub_category = entry.sub_category || "A1.1";
      base.mode = entry.mode || Object.keys(R.A1_SUBCATEGORIES[base.sub_category].modes)[0];
      base.input_mode = "hours";
      base.hours = Number(entry.hours || 45);
      base.credits = Math.max(0.5, base.hours / 15);
      base.class_size = Number(entry.class_size || 60);
      base.contribution_pct = Number(entry.contribution_pct != null ? entry.contribution_pct : 100);
      return base;
    }

    if (entry.category === "A2") {
      const hasSubj = Boolean(entry.a2_1 || entry.a2_2 || entry.a2_3 || entry.a2_4);
      if (entry.a2_5 && !hasSubj) {
        base.a2_mode = "dissertation";
        base.a25_role = entry.a2_5.role || "1st Examiner";
        base.a25_count = Number(entry.a2_5.num_dissertations || 5);
      } else if (entry.a2_6 && !hasSubj && !entry.a2_5) {
        base.a2_mode = "viva";
        base.a26_type = entry.a2_6.viva_type || "Internship Viva";
        base.a26_students = Number(entry.a2_6.num_students_examined || 10);
        base.a26_vivas = Number(entry.a2_6.num_vivas_conducted != null ? entry.a2_6.num_vivas_conducted : 1);
      } else {
        base.a2_mode = "subject";
        base.course = entry.course || "";
        base.credits = Number(entry.credits != null ? entry.credits : 3);
        base.class_size = Number(entry.class_size || 60);
        base.contribution_pct = Number(entry.contribution_pct != null ? entry.contribution_pct : 100);
        base.use_21 = Boolean(entry.a2_1);
        if (entry.a2_1) {
          base.a21_mcq = Number(entry.a2_1.num_mcq_questions || 0);
          base.a21_essay = Number(entry.a2_1.essay_paper_hours || 0);
          base.a21_case = Number(entry.a2_1.case_paper_hours || 0);
        }
        base.use_22 = Boolean(entry.a2_2);
        if (entry.a2_2) {
          base.a22_mcq = Number(entry.a2_2.num_mcq_questions || 0);
          base.a22_essay = Number(entry.a2_2.essay_paper_hours || 0);
          base.a22_case = Number(entry.a2_2.case_paper_hours || 0);
        }
        base.use_23 = Boolean(entry.a2_3);
        if (entry.a2_3) {
          base.a23_role = entry.a2_3.role || "First Examiner";
          base.a23_mcq = Boolean(entry.a2_3.include_mcq);
          base.a23_ec = Boolean(entry.a2_3.include_essay_case);
          base.a23_marks = Number(entry.a2_3.paper_marks != null ? entry.a2_3.paper_marks : 100);
        }
        base.use_24 = Boolean(entry.a2_4);
        if (entry.a2_4) {
          base.a24_ind = Number(entry.a2_4.num_ind_assignments || 0);
          base.a24_grp = Number(entry.a2_4.num_groups || 0);
          base.a24_grpa = Number(entry.a2_4.num_grp_assignments || 0);
        }
      }
      return base;
    }

    if (entry.category === "B") {
      base.sub_category = entry.sub_category || "B1";
      base.description = entry.description || "";
      if (entry.students != null) base.students = Number(entry.students);
      if (entry.weeks != null) base.weeks = Number(entry.weeks);
      if (entry.visit_type) base.visit_type = entry.visit_type;
      if (entry.days != null) base.days = Number(entry.days);
      if (entry.num_groups != null) base.num_groups = Number(entry.num_groups);
      if (entry.role) base.role = entry.role;
      if (entry.count != null) base.count = Number(entry.count);
      if (entry.allocation != null) base.allocation = Number(entry.allocation);
      return base;
    }

    // Category C
    const subMeta = R.C_SUBCATEGORIES[entry.sub_category] || R.C_SUBCATEGORIES["C1-1"];
    base.level = subMeta.level;
    base.sub_category = entry.sub_category || "C1-1";
    base.description = entry.description || "";
    base.split_50_50 = Boolean(entry.split_50_50 || entry.is_split);
    if (entry.mode) base.mode = entry.mode;
    if (entry.num_subjects != null) base.num_subjects = Number(entry.num_subjects);
    if (entry.weeks != null) base.weeks = Number(entry.weeks);
    if (entry.num_courses != null) base.num_courses = Number(entry.num_courses);
    if (entry.evaluations_per_course != null) base.evaluations_per_course = Number(entry.evaluations_per_course);
    if (entry.num_students != null) base.num_students = Number(entry.num_students);
    if (entry.num_events != null) base.num_events = Number(entry.num_events);
    if (entry.hours_per_event != null) base.hours_per_event = Number(entry.hours_per_event);
    if (entry.num_committees != null) base.num_committees = Number(entry.num_committees);
    if (entry.num_sittings != null) base.num_sittings = Number(entry.num_sittings);
    if (entry.num_meetings != null) base.num_meetings = Number(entry.num_meetings);
    return base;
  }

  // -------------------------------------------------------------------------
  // Build Entry Object from Current Wizard Form
  // -------------------------------------------------------------------------
  function buildCandidateEntry() {
    const cat = state.selectedCategory;
    const f = state.form;

    if (cat === "A1") {
      const hours = f.input_mode === "credits" ? Number(f.credits || 0) * 15 : Number(f.hours || 0);
      const classSize = Math.max(1, parseInt(f.class_size || 1, 10));
      const pcf = Math.min(100, Math.max(1, Number(f.contribution_pct || 100)));
      if (hours <= 0) return null;
      return {
        category: "A1",
        semester: f.semester,
        course: String(f.course || "").trim() || R.A1_SUBCATEGORIES[f.sub_category].label,
        sub_category: f.sub_category,
        mode: f.mode,
        hours,
        class_size: classSize,
        contribution_pct: pcf,
      };
    }

    if (cat === "A2") {
      const candidate = { category: "A2", semester: f.semester };
      if (f.a2_mode === "subject") {
        candidate.course = String(f.course || "").trim() || "Assessment Course";
        candidate.credits = Number(f.credits || 0);
        candidate.class_size = Math.max(1, parseInt(f.class_size || 1, 10));
        candidate.contribution_pct = Math.min(100, Math.max(1, Number(f.contribution_pct || 100)));

        if (f.use_21) {
          const mcq = Number(f.a21_mcq || 0);
          const essay = Number(f.a21_essay || 0);
          const cased = Number(f.a21_case || 0);
          if (mcq > 0 || essay > 0 || cased > 0) {
            candidate.a2_1 = { num_mcq_questions: mcq, essay_paper_hours: essay, case_paper_hours: cased };
          }
        }
        if (f.use_22) {
          const mcq = Number(f.a22_mcq || 0);
          const essay = Number(f.a22_essay || 0);
          const cased = Number(f.a22_case || 0);
          if (mcq > 0 || essay > 0 || cased > 0) {
            candidate.a2_2 = { num_mcq_questions: mcq, essay_paper_hours: essay, case_paper_hours: cased };
          }
        }
        if (f.use_23) {
          const marks = Number(f.a23_marks || 0);
          if (f.a23_mcq || (f.a23_ec && marks > 0)) {
            candidate.a2_3 = {
              role: f.a23_role,
              include_mcq: Boolean(f.a23_mcq),
              include_essay_case: Boolean(f.a23_ec),
              paper_marks: marks,
            };
          }
        }
        if (f.use_24) {
          const nInd = Number(f.a24_ind || 0);
          const nGrp = Number(f.a24_grp || 0);
          const nGrpA = Number(f.a24_grpa || 0);
          if (nInd > 0 || (nGrp > 0 && nGrpA > 0)) {
            candidate.a2_4 = {
              num_ind_assignments: nInd,
              num_groups: nGrp,
              num_grp_assignments: nGrpA,
            };
          }
        }
      } else if (f.a2_mode === "dissertation") {
        const count = Math.max(1, parseInt(f.a25_count || 0, 10));
        candidate.course =
          f.semester === "Semester 1"
            ? "Dissertation (Whole year)"
            : `Dissertation Marking (${f.a25_role})`;
        candidate.a2_5 = { role: f.a25_role, num_dissertations: count };
      } else {
        // Viva Examination (A2.6) — BOTH Internship Viva and Dissertation Viva
        const nStu = Math.max(1, parseInt(f.a26_students || 0, 10));
        const nVivas = Math.max(1, parseInt(f.a26_vivas || 1, 10));
        candidate.course =
          f.semester === "Semester 1"
            ? f.a26_type === "Internship Viva"
              ? "Internship (Whole year)"
              : "Dissertation (Whole year)"
            : f.a26_type;
        candidate.a2_6 = {
          viva_type: f.a26_type,
          num_students_examined: nStu,
          num_vivas_conducted: nVivas,
        };
      }

      const comps = R.calcA2Components(candidate);
      return Object.keys(comps).length > 0 ? candidate : null;
    }

    if (cat === "B") {
      const sub = f.sub_category;
      const candidate = {
        category: "B",
        semester: f.semester,
        sub_category: sub,
        description: String(f.description || "").trim() || R.B_SUBCATEGORIES[sub].default_desc,
      };
      if (sub === "B1" || sub === "B2") {
        candidate.students = Math.max(1, parseInt(f.students || 1, 10));
        candidate.weeks = Math.max(1, parseInt(f.weeks || 1, 10));
      } else if (sub === "B3") {
        candidate.visit_type = f.visit_type;
        candidate.days = Math.max(1, parseInt(f.days || 1, 10));
      } else if (sub === "B4") {
        candidate.num_groups = Math.max(1, parseInt(f.num_groups || 1, 10));
      } else if (sub === "B5") {
        candidate.role = f.role;
        candidate.count = Math.max(1, parseInt(f.count || 1, 10));
        candidate.allocation = Number(f.allocation || 1.0);
      }
      return candidate;
    }

    // Category C
    const sub = f.sub_category;
    const candidate = {
      category: "C",
      semester: f.semester,
      sub_category: sub,
      description: String(f.description || "").trim() || R.C_SUBCATEGORIES[sub].label,
    };
    if (R.ANNUAL_C_ROLES.has(sub)) {
      candidate.split_50_50 = Boolean(f.split_50_50);
    }
    if (sub === "C1-1") {
      candidate.mode = f.mode;
      candidate.num_subjects = Math.max(1, parseInt(f.num_subjects || 1, 10));
    } else if (sub === "C1-3") {
      candidate.weeks = Math.max(1, parseInt(f.weeks || 1, 10));
    } else if (sub === "C1-4") {
      candidate.num_courses = Math.max(1, parseInt(f.num_courses || 1, 10));
      candidate.evaluations_per_course = Math.max(1, parseInt(f.evaluations_per_course || 1, 10));
    } else if (sub === "C1-6" || sub === "C1-7") {
      candidate.num_students = Math.max(1, parseInt(f.num_students || 1, 10));
    } else if (sub === "C1-8") {
      candidate.num_events = Math.max(1, parseInt(f.num_events || 1, 10));
      candidate.hours_per_event = Math.min(10, Math.max(1, Number(f.hours_per_event || 10)));
    } else if (sub === "C2-1") {
      candidate.weeks = Math.max(1, parseInt(f.weeks || 30, 10));
    } else if (sub === "C2-2") {
      candidate.num_committees = Math.max(1, parseInt(f.num_committees || 1, 10));
    } else if (sub === "C2-3" || sub === "C2-4") {
      candidate.num_sittings = Math.max(1, parseInt(f.num_sittings || 1, 10));
    } else if (sub === "C3-5" || sub === "C3-6") {
      candidate.num_meetings = Math.max(1, parseInt(f.num_meetings || 1, 10));
    }
    return candidate;
  }

  // -------------------------------------------------------------------------
  // Human-Readable Entry Summaries & Formula Previews
  // -------------------------------------------------------------------------
  function entrySummaryText(entry) {
    if (entry.category === "A1") {
      return `${entry.course || ""} | ${entry.sub_category} (${entry.mode}) | ${R.fmtNum(
        entry.hours
      )}h, Class ${entry.class_size}, ${R.fmtNum(entry.contribution_pct != null ? entry.contribution_pct : 100)}%`;
    }
    if (entry.category === "A2") {
      const comps = ["a2_1", "a2_2", "a2_3", "a2_4", "a2_5", "a2_6"]
        .filter((k) => Boolean(entry[k]))
        .map((k) => k.toUpperCase().replace("_", "."));
      let extra = "";
      if (entry.a2_6 && !entry.a2_1 && !entry.a2_2 && !entry.a2_3 && !entry.a2_4 && !entry.a2_5) {
        const nStu = Number(entry.a2_6.num_students_examined || 0);
        const nVivas = Number(entry.a2_6.num_vivas_conducted != null ? entry.a2_6.num_vivas_conducted : 1);
        extra = ` (${entry.a2_6.viva_type}: ${nStu} students × ${nVivas} ${nVivas === 1 ? "viva" : "vivas"})`;
      }
      return `${entry.course || "Assessment"} | ${comps.join(", ")}${extra}`;
    }
    if (entry.category === "B") {
      const sub = entry.sub_category;
      const desc = entry.description || R.B_SUBCATEGORIES[sub].default_desc;
      if (sub === "B1" || sub === "B2") return `${sub}: ${desc} (${entry.students} students × ${entry.weeks} wks)`;
      if (sub === "B3") return `${sub}: ${desc} (${entry.visit_type}, ${entry.days} days)`;
      if (sub === "B4") return `${sub}: ${desc} (${entry.num_groups} groups)`;
      const alloc = Number(entry.allocation) === 0.5 ? "Half Year" : "Full Year";
      return `${sub}: ${desc} (${entry.role} ×${entry.count || 1}, ${alloc})`;
    }
    if (entry.category === "C") {
      const sub = entry.sub_category;
      const desc = entry.description || R.C_SUBCATEGORIES[sub].label;
      const splitTag = entry.split_50_50 || entry.is_split ? " [Split 50/50]" : "";
      return `${sub}: ${desc}${splitTag}`;
    }
    return "";
  }

  function entryFormulaPreview(entry) {
    if (entry.category === "A1") {
      const { col, formula } = R.a1Formula(entry, 11);
      return `${col}r: ${formula.replace(/11/g, "r")}`;
    }
    if (entry.category === "A2") {
      const cViva = Boolean(entry.a2_6) && !entry.a2_1 && !entry.a2_2 && !entry.a2_3 && !entry.a2_4 && !entry.a2_5;
      const fmap = R.a2Formulas(entry, 16, cViva);
      return Object.entries(fmap)
        .map(([col, f]) => `${col}r: ${f.replace(/16/g, "r")}`)
        .join(" | ");
    }
    if (entry.category === "B") {
      const { col, formula } = R.bFormula(entry, 54);
      return `${col}r: ${formula.replace(/54/g, "r")}`;
    }
    if (entry.category === "C") {
      const previewE = { ...entry, is_split: Boolean(entry.split_50_50 || entry.is_split) };
      const { col, formula } = R.cFormula(previewE, 74);
      return `${col}r: ${formula.replace(/74/g, "r")}${entry.split_50_50 ? " (each semester)" : ""}`;
    }
    return "";
  }

  // -------------------------------------------------------------------------
  // Rendering: Sidebar, Metrics Banner, Summary Table
  // -------------------------------------------------------------------------
  function renderSidebarProfile() {
    const postSel = document.getElementById("profile-post");
    if (postSel.options.length === 0) {
      for (const name of R.POST_NAMES) {
        const opt = document.createElement("option");
        opt.value = name;
        opt.textContent = name;
        postSel.appendChild(opt);
      }
    }
    document.getElementById("profile-department").value = state.profile.department;
    document.getElementById("profile-name").value = state.profile.lecturer_name;
    postSel.value = state.profile.post;
    document.getElementById("profile-year").value = state.profile.year;

    const minHrs = R.getMinHours(state.profile.post);
    const supFloor = R.getSupervisionFloor(state.profile.post);
    document.getElementById("norm-summary-card").innerHTML = `
      <div class="norm-row"><span>Min. Annual Norm (E6)</span><strong>${minHrs} SCH</strong></div>
      <div class="norm-row"><span>Min. In-Class A1 (E6/3)</span><strong>${(minHrs / 3).toFixed(1)} SCH</strong></div>
      <div class="norm-row"><span>Supervision Floor (B)</span><strong>${supFloor != null ? supFloor + " SCH" : "N/A"}</strong></div>
    `;
  }

  function renderDashboard() {
    const s = R.summarizeWorkload(state.entries, state.profile.post);
    const sign = (v) => (v >= 0 ? `+${v.toFixed(1)}` : v.toFixed(1));

    const bDeltaHtml =
      s.supervision_floor != null
        ? `<span class="metric-delta ${s.b_change >= 0 ? "ok" : "warn"}">${sign(s.b_change)} h (floor ${s.supervision_floor})</span>`
        : `<span class="metric-delta neutral">No floor for post</span>`;

    document.getElementById("metrics-grid").innerHTML = `
      <div class="metric-card">
        <span class="metric-label">A1 Teaching vs 1/3 Min</span>
        <span class="metric-value">${s.a1_total.toFixed(1)} h</span>
        <span class="metric-delta ${s.a1_change >= 0 ? "ok" : "warn"}">${sign(s.a1_change)} h (min ${s.a1_min.toFixed(1)})</span>
      </div>
      <div class="metric-card">
        <span class="metric-label">Category A (A1 + A2)</span>
        <span class="metric-value">${s.cat_a_total.toFixed(1)} h</span>
        <span class="metric-delta neutral">A2: ${s.a2_total.toFixed(1)} h</span>
      </div>
      <div class="metric-card">
        <span class="metric-label">Category B (Supervision)</span>
        <span class="metric-value">${s.cat_b_total.toFixed(1)} h</span>
        ${bDeltaHtml}
      </div>
      <div class="metric-card">
        <span class="metric-label">Category C (Coord.)</span>
        <span class="metric-value">${s.cat_c_total.toFixed(1)} h</span>
        <span class="metric-delta neutral">Sem 1: ${s.sem1_c.toFixed(1)} &bull; Sem 2: ${s.sem2_c.toFixed(1)}</span>
      </div>
      <div class="metric-card">
        <span class="metric-label">Grand Total</span>
        <span class="metric-value">${s.grand_total.toFixed(1)} h</span>
        <span class="metric-delta neutral">Norm: ${s.min_hours} h</span>
      </div>
      <div class="metric-card">
        <span class="metric-label">Surplus / Deficit</span>
        <span class="metric-value">${sign(s.total_change)} h</span>
        <span class="metric-delta ${s.total_change >= 0 ? "ok" : "warn"}">${s.total_change >= 0 ? "Compliant" : "Below Norm"}</span>
      </div>
    `;

    // Render Annual Summary Table
    const fmt = (v) => (v == null ? "—" : Number(v).toFixed(2));
    const cls = (v) => (v == null ? "" : v >= 0 ? "pos" : "neg");
    const rows = [
      ["A1 - Teaching and Learning", s.sem1_a1, s.sem2_a1, s.a1_total, s.a1_min, s.a1_change, false],
      ["A2 - Assessment", s.sem1_a2, s.sem2_a2, s.a2_total, null, null, false],
      ["Category A", s.cat_a_sem1, s.cat_a_sem2, s.cat_a_total, null, null, false],
      ["Category B", s.sem1_b, s.sem2_b, s.cat_b_total, s.supervision_floor, s.b_change, false],
      ["Category C", s.sem1_c, s.sem2_c, s.cat_c_total, null, null, false],
      ["Total (A+B+C)", s.sem1_grand, s.sem2_grand, s.grand_total, s.min_hours, s.total_change, true],
    ];

    document.getElementById("summary-table-body").innerHTML = rows
      .map(
        ([label, s1, s2, tot, req, chg, isTotal]) => `
        <tr class="${isTotal ? "row-total" : ""}">
          <td>${escapeHtml(label)}</td>
          <td class="num">${fmt(s1)}</td>
          <td class="num">${fmt(s2)}</td>
          <td class="num">${fmt(tot)}</td>
          <td class="num">${fmt(req)}</td>
          <td class="num ${cls(chg)}">${chg == null ? "—" : (chg >= 0 ? "+" : "") + chg.toFixed(2)}</td>
        </tr>`
      )
      .join("");
  }

  // -------------------------------------------------------------------------
  // Rendering: Wizard Fields & Live Preview
  // -------------------------------------------------------------------------
  function semesterSelectHtml(selected) {
    return `
      <div class="field">
        <label for="f-semester">Semester</label>
        <select id="f-semester" data-bind="semester">
          <option value="Semester 1" ${selected === "Semester 1" ? "selected" : ""}>Semester 1</option>
          <option value="Semester 2" ${selected === "Semester 2" ? "selected" : ""}>Semester 2</option>
        </select>
      </div>
    `;
  }

  function renderWizardFields() {
    const cat = state.selectedCategory;
    const f = state.form;
    const container = document.getElementById("wizard-fields");

    // Update category tabs & edit banner
    document.querySelectorAll(".cat-tab").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.cat === cat);
      btn.disabled = state.editingId !== null;
    });

    const editBanner = document.getElementById("edit-banner");
    const cancelBtn = document.getElementById("btn-cancel-edit");
    const submitBtn = document.getElementById("btn-submit-entry");
    const wizardTitle = document.getElementById("wizard-title");

    if (state.editingId) {
      const target = state.entries.find((e) => e.id === state.editingId);
      editBanner.classList.remove("hidden");
      document.getElementById("edit-banner-text").innerHTML =
        `<strong>Editing entry:</strong> ${escapeHtml(entrySummaryText(target))} (${escapeHtml(target.semester)})`;
      wizardTitle.textContent = "Edit Workload Task";
      submitBtn.textContent = "Save Changes";
      cancelBtn.classList.remove("hidden");
    } else {
      editBanner.classList.add("hidden");
      wizardTitle.textContent = "Add Workload Task";
      submitBtn.textContent = "Add Entry";
      cancelBtn.classList.add("hidden");
    }

    if (cat === "A1") {
      const subOptions = Object.entries(R.A1_SUBCATEGORIES)
        .map(
          ([code, meta]) =>
            `<option value="${code}" ${f.sub_category === code ? "selected" : ""}>${escapeHtml(meta.label)}</option>`
        )
        .join("");

      const modes = R.A1_SUBCATEGORIES[f.sub_category].modes;
      if (!Object.prototype.hasOwnProperty.call(modes, f.mode)) {
        f.mode = Object.keys(modes)[0];
      }
      const modeOptions = Object.entries(modes)
        .map(
          ([mName, twmf]) =>
            `<option value="${escapeHtml(mName)}" ${f.mode === mName ? "selected" : ""}>${escapeHtml(mName)} (TWMF = ${R.fmtNum(twmf)})</option>`
        )
        .join("");

      const hoursOrCreditsField =
        f.input_mode === "hours"
          ? `
            <div class="field">
              <label for="f-hours">Total Allocated Hours (SCHM)</label>
              <input id="f-hours" type="number" min="0.5" max="500" step="0.5" value="${f.hours}" data-bind="hours" data-type="number" />
            </div>`
          : `
            <div class="field">
              <label for="f-credits">Course Credits (×15 = ${R.fmtNum(Number(f.credits || 0) * 15)} h)</label>
              <input id="f-credits" type="number" min="0.5" max="20" step="0.5" value="${f.credits}" data-bind="credits" data-type="number" />
            </div>`;

      container.innerHTML = `
        <div class="form-grid cols-wide-2">
          <div class="field">
            <label for="f-course">Course Code &amp; Subject Title</label>
            <input id="f-course" type="text" value="${escapeHtml(f.course)}" placeholder="e.g., FINA 21423 - Corporate Finance" data-bind="course" />
          </div>
          ${semesterSelectHtml(f.semester)}
        </div>
        <div class="form-grid cols-2">
          <div class="field">
            <label for="f-a1-sub">Teaching Sub-Category</label>
            <select id="f-a1-sub" data-bind="sub_category" data-rerender="true">${subOptions}</select>
          </div>
          <div class="field">
            <label for="f-a1-mode">Delivery Mode (TWMF)</label>
            <select id="f-a1-mode" data-bind="mode">${modeOptions}</select>
          </div>
        </div>
        <div class="form-grid cols-4">
          <div class="field">
            <label for="f-inmode">Hours Input Mode</label>
            <select id="f-inmode" data-bind="input_mode" data-rerender="true">
              <option value="hours" ${f.input_mode === "hours" ? "selected" : ""}>Total Hours</option>
              <option value="credits" ${f.input_mode === "credits" ? "selected" : ""}>Credits (×15)</option>
            </select>
          </div>
          ${hoursOrCreditsField}
          <div class="field">
            <label for="f-cls">Class Size</label>
            <input id="f-cls" type="number" min="1" max="2000" step="1" value="${f.class_size}" data-bind="class_size" data-type="int" />
          </div>
          <div class="field">
            <label for="f-pcf">Contribution (%)</label>
            <input id="f-pcf" type="number" min="1" max="100" step="5" value="${f.contribution_pct}" data-bind="contribution_pct" data-type="number" />
          </div>
        </div>
      `;
    } else if (cat === "A2") {
      let bodyHtml = "";
      if (f.a2_mode === "subject") {
        bodyHtml = `
          <div class="form-grid cols-4">
            <div class="field" style="grid-column: span 2;">
              <label for="f-a2-course">Course Code &amp; Subject Title</label>
              <input id="f-a2-course" type="text" value="${escapeHtml(f.course)}" placeholder="e.g., FINA 21423 - Corporate Finance" data-bind="course" />
            </div>
            <div class="field">
              <label for="f-a2-cred">Credits</label>
              <input id="f-a2-cred" type="number" min="0" max="20" step="0.5" value="${f.credits}" data-bind="credits" data-type="number" />
            </div>
            <div class="field">
              <label for="f-a2-cls">Class Size</label>
              <input id="f-a2-cls" type="number" min="1" max="2000" step="1" value="${f.class_size}" data-bind="class_size" data-type="int" />
            </div>
          </div>
          <div class="form-grid cols-wide-2">
            <div class="field">
              <label>Applicable Assessment Components (multiple allowed on one row)</label>
              <div class="checkbox-group">
                <label class="check-pill"><input type="checkbox" ${f.use_21 ? "checked" : ""} data-bind="use_21" data-type="bool" data-rerender="true" /> A2.1 Setting Paper</label>
                <label class="check-pill"><input type="checkbox" ${f.use_22 ? "checked" : ""} data-bind="use_22" data-type="bool" data-rerender="true" /> A2.2 Moderating Paper</label>
                <label class="check-pill"><input type="checkbox" ${f.use_23 ? "checked" : ""} data-bind="use_23" data-type="bool" data-rerender="true" /> A2.3 Paper Marking</label>
                <label class="check-pill"><input type="checkbox" ${f.use_24 ? "checked" : ""} data-bind="use_24" data-type="bool" data-rerender="true" /> A2.4 Assignment Marking</label>
              </div>
            </div>
            <div class="field">
              <label for="f-a2-pcf">Contribution (%)</label>
              <input id="f-a2-pcf" type="number" min="1" max="100" step="5" value="${f.contribution_pct}" data-bind="contribution_pct" data-type="number" />
            </div>
          </div>
          ${
            f.use_21
              ? `<div class="sub-panel">
                  <div class="sub-panel-title">A2.1 Setting Exam Paper &amp; Answer Script</div>
                  <div class="form-grid cols-3">
                    <div class="field"><label>MCQ Questions (2h / 30 Qs)</label><input type="number" min="0" max="300" step="5" value="${f.a21_mcq}" data-bind="a21_mcq" data-type="int" /></div>
                    <div class="field"><label>Essay Paper Hours (3h / hr)</label><input type="number" min="0" max="10" step="0.5" value="${f.a21_essay}" data-bind="a21_essay" data-type="number" /></div>
                    <div class="field"><label>Case-Based Paper Hours (4h / hr)</label><input type="number" min="0" max="10" step="0.5" value="${f.a21_case}" data-bind="a21_case" data-type="number" /></div>
                  </div>
                </div>`
              : ""
          }
          ${
            f.use_22
              ? `<div class="sub-panel">
                  <div class="sub-panel-title">A2.2 Moderating Exam Paper</div>
                  <div class="form-grid cols-3">
                    <div class="field"><label>MCQ Questions (1h / 30 Qs)</label><input type="number" min="0" max="300" step="5" value="${f.a22_mcq}" data-bind="a22_mcq" data-type="int" /></div>
                    <div class="field"><label>Essay Paper Hours (1h / hr)</label><input type="number" min="0" max="10" step="0.5" value="${f.a22_essay}" data-bind="a22_essay" data-type="number" /></div>
                    <div class="field"><label>Case-Based Paper Hours (2h / hr)</label><input type="number" min="0" max="10" step="0.5" value="${f.a22_case}" data-bind="a22_case" data-type="number" /></div>
                  </div>
                </div>`
              : ""
          }
          ${
            f.use_23
              ? `<div class="sub-panel">
                  <div class="sub-panel-title">A2.3 Paper Marking &amp; Finalizing (PDF Rates: same for 1st &amp; 2nd Examiner)</div>
                  <div class="form-grid cols-4">
                    <div class="field">
                      <label>Examiner Role</label>
                      <select data-bind="a23_role">
                        <option value="First Examiner" ${f.a23_role === "First Examiner" ? "selected" : ""}>First Examiner</option>
                        <option value="Second Examiner" ${f.a23_role === "Second Examiner" ? "selected" : ""}>Second Examiner</option>
                      </select>
                    </div>
                    <div class="field">
                      <label>MCQ Component</label>
                      <label class="check-pill"><input type="checkbox" ${f.a23_mcq ? "checked" : ""} data-bind="a23_mcq" data-type="bool" /> MCQ (3h flat)</label>
                    </div>
                    <div class="field">
                      <label>Essay / Case Component</label>
                      <label class="check-pill"><input type="checkbox" ${f.a23_ec ? "checked" : ""} data-bind="a23_ec" data-type="bool" data-rerender="true" /> Essay / Case</label>
                    </div>
                    <div class="field">
                      <label>Essay / Case Marks</label>
                      <input type="number" min="0" max="200" step="10" value="${f.a23_marks}" ${!f.a23_ec ? "disabled" : ""} data-bind="a23_marks" data-type="number" />
                    </div>
                  </div>
                </div>`
              : ""
          }
          ${
            f.use_24
              ? `<div class="sub-panel">
                  <div class="sub-panel-title">A2.4 Assignment Marking (PDF Rates: 15m Individual, 30m Group)</div>
                  <div class="form-grid cols-3">
                    <div class="field"><label>Individual Assignments / Student</label><input type="number" min="0" max="20" step="1" value="${f.a24_ind}" data-bind="a24_ind" data-type="int" /></div>
                    <div class="field"><label>Number of Groups</label><input type="number" min="0" max="500" step="1" value="${f.a24_grp}" data-bind="a24_grp" data-type="int" /></div>
                    <div class="field"><label>Group Assignments / Group</label><input type="number" min="0" max="20" step="1" value="${f.a24_grpa}" data-bind="a24_grpa" data-type="int" /></div>
                  </div>
                </div>`
              : ""
          }
        `;
      } else if (f.a2_mode === "dissertation") {
        bodyHtml = `
          <div class="form-grid cols-2">
            <div class="field">
              <label for="f-a25-role">Examiner Role (3h / dissertation)</label>
              <select id="f-a25-role" data-bind="a25_role">
                <option value="1st Examiner" ${f.a25_role === "1st Examiner" ? "selected" : ""}>1st Examiner</option>
                <option value="2nd Examiner" ${f.a25_role === "2nd Examiner" ? "selected" : ""}>2nd Examiner</option>
              </select>
            </div>
            <div class="field">
              <label for="f-a25-cnt">Number of Dissertations</label>
              <input id="f-a25-cnt" type="number" min="1" max="200" step="1" value="${f.a25_count}" data-bind="a25_count" data-type="int" />
            </div>
          </div>
        `;
      } else {
        // A2.6 Viva — Number of Vivas Conducted for BOTH Internship Viva and Dissertation Viva
        bodyHtml = `
          <div class="form-grid cols-3">
            <div class="field">
              <label for="f-a26-type">Viva Type (30m / student / viva)</label>
              <select id="f-a26-type" data-bind="a26_type">
                <option value="Internship Viva" ${f.a26_type === "Internship Viva" ? "selected" : ""}>Internship Viva</option>
                <option value="Dissertation Viva" ${f.a26_type === "Dissertation Viva" ? "selected" : ""}>Dissertation Viva</option>
              </select>
            </div>
            <div class="field">
              <label for="f-a26-stu">Number of Students Examined</label>
              <input id="f-a26-stu" type="number" min="1" max="500" step="1" value="${f.a26_students}" data-bind="a26_students" data-type="int" />
            </div>
            <div class="field">
              <label for="f-a26-vivas">Number of Vivas Conducted</label>
              <input id="f-a26-vivas" type="number" min="1" max="20" step="1" value="${f.a26_vivas}" data-bind="a26_vivas" data-type="int" />
            </div>
          </div>
        `;
      }

      container.innerHTML = `
        <div class="form-grid cols-wide-2">
          <div class="field">
            <label for="f-a2-mode">Assessment Entry Type</label>
            <select id="f-a2-mode" data-bind="a2_mode" data-rerender="true">
              <option value="subject" ${f.a2_mode === "subject" ? "selected" : ""}>Course / Subject Assessment (A2.1–A2.4)</option>
              <option value="dissertation" ${f.a2_mode === "dissertation" ? "selected" : ""}>Dissertation Marking (A2.5)</option>
              <option value="viva" ${f.a2_mode === "viva" ? "selected" : ""}>Viva Examination (A2.6)</option>
            </select>
          </div>
          ${semesterSelectHtml(f.semester)}
        </div>
        ${bodyHtml}
      `;
    } else if (cat === "B") {
      const subOpts = Object.entries(R.B_SUBCATEGORIES)
        .map(
          ([code, meta]) =>
            `<option value="${code}" ${f.sub_category === code ? "selected" : ""}>${escapeHtml(meta.label)}</option>`
        )
        .join("");

      let specificHtml = "";
      if (f.sub_category === "B1" || f.sub_category === "B2") {
        specificHtml = `
          <div class="form-grid cols-2">
            <div class="field"><label>Number of Students</label><input type="number" min="1" max="500" step="1" value="${f.students}" data-bind="students" data-type="int" /></div>
            <div class="field"><label>Number of Weeks</label><input type="number" min="1" max="52" step="1" value="${f.weeks}" data-bind="weeks" data-type="int" /></div>
          </div>
        `;
      } else if (f.sub_category === "B3") {
        specificHtml = `
          <div class="form-grid cols-2">
            <div class="field">
              <label>Field Visit Type</label>
              <select data-bind="visit_type">
                <option value="Residential" ${f.visit_type === "Residential" ? "selected" : ""}>Residential (10 h/day)</option>
                <option value="Non-residential" ${f.visit_type === "Non-residential" ? "selected" : ""}>Non-residential (5 h/day)</option>
              </select>
            </div>
            <div class="field"><label>Number of Days</label><input type="number" min="1" max="60" step="1" value="${f.days}" data-bind="days" data-type="int" /></div>
          </div>
        `;
      } else if (f.sub_category === "B4") {
        specificHtml = `
          <div class="form-grid cols-2">
            <div class="field"><label>Number of Groups (2 h/group)</label><input type="number" min="1" max="200" step="1" value="${f.num_groups}" data-bind="num_groups" data-type="int" /></div>
          </div>
        `;
      } else {
        const roleOpts = Object.entries(R.B_SUBCATEGORIES.B5.role_rates)
          .map(
            ([rName, rate]) =>
              `<option value="${escapeHtml(rName)}" ${f.role === rName ? "selected" : ""}>${escapeHtml(rName)} (${rate} h/yr)</option>`
          )
          .join("");
        specificHtml = `
          <div class="form-grid cols-3">
            <div class="field"><label>Research / Editorial Role</label><select data-bind="role">${roleOpts}</select></div>
            <div class="field"><label>Count</label><input type="number" min="1" max="50" step="1" value="${f.count}" data-bind="count" data-type="int" /></div>
            <div class="field">
              <label>Allocation</label>
              <select data-bind="allocation" data-type="number">
                <option value="1" ${Number(f.allocation) === 1 ? "selected" : ""}>Full Year (1.0)</option>
                <option value="0.5" ${Number(f.allocation) === 0.5 ? "selected" : ""}>Half Year / 1 Semester (0.5)</option>
              </select>
            </div>
          </div>
        `;
      }

      container.innerHTML = `
        <div class="form-grid cols-wide-2">
          <div class="field">
            <label for="f-b-sub">Supervision Sub-Category</label>
            <select id="f-b-sub" data-bind="sub_category" data-rerender="true">${subOpts}</select>
          </div>
          ${semesterSelectHtml(f.semester)}
        </div>
        <div class="field">
          <label for="f-b-desc">Activity Description (optional)</label>
          <input id="f-b-desc" type="text" value="${escapeHtml(f.description)}" placeholder="${escapeHtml(R.B_SUBCATEGORIES[f.sub_category].default_desc)}" data-bind="description" />
        </div>
        ${specificHtml}
      `;
    } else {
      // Category C
      const levelSubs = Object.keys(R.C_SUBCATEGORIES).filter(
        (k) => R.C_SUBCATEGORIES[k].level === f.level
      );
      if (!levelSubs.includes(f.sub_category)) {
        f.sub_category = levelSubs[0];
        if (f.sub_category === "C2-1") f.weeks = 30;
      }
      const subOpts = levelSubs
        .map(
          (code) =>
            `<option value="${code}" ${f.sub_category === code ? "selected" : ""}>${escapeHtml(R.C_SUBCATEGORIES[code].label)}</option>`
        )
        .join("");

      const isAnnual = R.ANNUAL_C_ROLES.has(f.sub_category);
      const splitHtml = isAnnual
        ? `
          <div class="field">
            <label>Annual Role Allocation</label>
            <div class="radio-group">
              <label class="check-pill">
                <input type="radio" name="c_split_mode" value="full" ${!f.split_50_50 ? "checked" : ""} data-split-radio="false" />
                Full Annual (in selected semester)
              </label>
              <label class="check-pill">
                <input type="radio" name="c_split_mode" value="split" ${f.split_50_50 ? "checked" : ""} data-split-radio="true" />
                Split 50/50 across Semester 1 &amp; Semester 2
              </label>
            </div>
          </div>`
        : "";

      let roleInputsHtml = "";
      const sub = f.sub_category;
      if (sub === "C1-1") {
        const mOpts = Object.entries(R.C1_1_MODES)
          .map(
            ([mName, rate]) =>
              `<option value="${escapeHtml(mName)}" ${f.mode === mName ? "selected" : ""}>${escapeHtml(mName)} (${rate} h/subj/sem)</option>`
          )
          .join("");
        roleInputsHtml = `
          <div class="form-grid cols-wide-2">
            <div class="field"><label>Coordinator Mode</label><select data-bind="mode">${mOpts}</select></div>
            <div class="field"><label>Number of Subjects</label><input type="number" min="1" max="30" step="1" value="${f.num_subjects}" data-bind="num_subjects" data-type="int" /></div>
          </div>`;
      } else if (sub === "C1-3") {
        roleInputsHtml = `<div class="field"><label>Number of Weeks (2 h/week)</label><input type="number" min="1" max="52" step="1" value="${f.weeks}" data-bind="weeks" data-type="int" /></div>`;
      } else if (sub === "C1-4") {
        roleInputsHtml = `
          <div class="form-grid cols-2">
            <div class="field"><label>Number of Courses</label><input type="number" min="1" max="30" step="1" value="${f.num_courses}" data-bind="num_courses" data-type="int" /></div>
            <div class="field"><label>Evaluations per Course</label><input type="number" min="1" max="20" step="1" value="${f.evaluations_per_course}" data-bind="evaluations_per_course" data-type="int" /></div>
          </div>`;
      } else if (sub === "C1-6" || sub === "C1-7") {
        roleInputsHtml = `<div class="field"><label>Number of Students (MAX(30, students × 0.5) / yr)</label><input type="number" min="1" max="2000" step="5" value="${f.num_students}" data-bind="num_students" data-type="int" /></div>`;
      } else if (sub === "C1-8") {
        roleInputsHtml = `
          <div class="form-grid cols-2">
            <div class="field"><label>Number of Events (max 30 h/sem)</label><input type="number" min="1" max="20" step="1" value="${f.num_events}" data-bind="num_events" data-type="int" /></div>
            <div class="field"><label>Hours per Event (1–10)</label><input type="number" min="1" max="10" step="1" value="${f.hours_per_event}" data-bind="hours_per_event" data-type="number" /></div>
          </div>`;
      } else if (sub === "C2-1") {
        roleInputsHtml = `<div class="field"><label>Active Weeks (2 h/wk, max 60 h/yr)</label><input type="number" min="1" max="52" step="1" value="${f.weeks}" data-bind="weeks" data-type="int" /></div>`;
      } else if (sub === "C2-2") {
        roleInputsHtml = `<div class="field"><label>Number of Committees (10 h each)</label><input type="number" min="1" max="20" step="1" value="${f.num_committees}" data-bind="num_committees" data-type="int" /></div>`;
      } else if (sub === "C2-3") {
        roleInputsHtml = `<div class="field"><label>Number of Sittings (3 h/sitting, max 30 h/yr)</label><input type="number" min="1" max="50" step="1" value="${f.num_sittings}" data-bind="num_sittings" data-type="int" /></div>`;
      } else if (sub === "C2-4") {
        roleInputsHtml = `<div class="field"><label>Number of Sittings (2 h/sitting, max 20 h/yr)</label><input type="number" min="1" max="50" step="1" value="${f.num_sittings}" data-bind="num_sittings" data-type="int" /></div>`;
      } else if (sub === "C3-5") {
        roleInputsHtml = `<div class="field"><label>Number of Meetings Attended (2 h/meeting, max 40 h/yr)</label><input type="number" min="1" max="50" step="1" value="${f.num_meetings}" data-bind="num_meetings" data-type="int" /></div>`;
      } else if (sub === "C3-6") {
        roleInputsHtml = `<div class="field"><label>Number of Meetings Attended (2 h/meeting, max 30 h/yr)</label><input type="number" min="1" max="50" step="1" value="${f.num_meetings}" data-bind="num_meetings" data-type="int" /></div>`;
      } else if (sub === "C3-3" || sub === "C3-4") {
        const mh = R.getMinHours(state.profile.post);
        roleInputsHtml = `<span class="field-hint">Grade-linked role: 20% of work norm (E6 = ${mh} &rarr; ${(0.2 * mh).toFixed(1)} h/yr).</span>`;
      } else {
        roleInputsHtml = `<span class="field-hint">Fixed SCH allocation per FCMS Accountability Framework PDF.</span>`;
      }

      container.innerHTML = `
        <div class="form-grid cols-wide-2">
          <div class="field">
            <label for="f-c-lvl">Coordination Level</label>
            <select id="f-c-lvl" data-bind="level" data-rerender="true">
              <option value="C1" ${f.level === "C1" ? "selected" : ""}>Level C1 — Department / Programme Level</option>
              <option value="C2" ${f.level === "C2" ? "selected" : ""}>Level C2 — Faculty Level</option>
              <option value="C3" ${f.level === "C3" ? "selected" : ""}>Level C3 — University Level</option>
            </select>
          </div>
          ${semesterSelectHtml(f.semester)}
        </div>
        <div class="form-grid cols-2">
          <div class="field">
            <label for="f-c-sub">Role / Sub-Category</label>
            <select id="f-c-sub" data-bind="sub_category" data-rerender="true">${subOpts}</select>
          </div>
          <div class="field">
            <label for="f-c-desc">Role / Activity Description (optional)</label>
            <input id="f-c-desc" type="text" value="${escapeHtml(f.description)}" placeholder="${escapeHtml(R.C_SUBCATEGORIES[f.sub_category].label)}" data-bind="description" />
          </div>
        </div>
        ${splitHtml}
        ${roleInputsHtml}
      `;
    }

    renderLivePreview();
  }

  function renderLivePreview() {
    const previewEl = document.getElementById("live-preview");
    const submitBtn = document.getElementById("btn-submit-entry");
    const candidate = buildCandidateEntry();

    if (!candidate) {
      previewEl.className = "preview-box warn";
      previewEl.innerHTML = "<strong>Incomplete Entry:</strong> Select and fill at least one active component to calculate SCH.";
      submitBtn.disabled = true;
      return;
    }

    submitBtn.disabled = false;
    previewEl.className = "preview-box";
    const minHours = R.getMinHours(state.profile.post);

    if (candidate.category === "A1") {
      const sch = R.calcA1Sch(candidate);
      const af = R.calcAf(candidate.class_size);
      const { col, formula } = R.a1Formula(candidate, 11);
      previewEl.innerHTML = `
        <div><strong>Live Preview:</strong> ${sch.toFixed(2)} SCH &bull; AF = ${af.toFixed(3)} ${candidate.class_size <= 40 ? "(clamped &le; 40)" : "(0.005×C+0.8)"}</div>
        <div><strong>Excel Formula (Col ${col}):</strong> <code>${escapeHtml(formula.replace(/11/g, "{r}"))}</code></div>
      `;
    } else if (candidate.category === "A2") {
      const comps = R.calcA2Components(candidate);
      const total = R.calcA2Sch(candidate);
      const cViva = Boolean(candidate.a2_6) && !candidate.a2_1 && !candidate.a2_2 && !candidate.a2_3 && !candidate.a2_4 && !candidate.a2_5;
      const fmap = R.a2Formulas(candidate, 16, cViva);
      const breakdown = Object.entries(comps)
        .map(([k, v]) => `${k}: ${v.toFixed(2)}h`)
        .join(" | ");
      const fTxt = Object.entries(fmap)
        .map(([col, f]) => `Col ${col}: <code>${escapeHtml(f.replace(/16/g, "{r}"))}</code>`)
        .join(" &bull; ");
      previewEl.innerHTML = `
        <div><strong>Live Preview:</strong> ${total.toFixed(2)} SCH (${escapeHtml(breakdown)})</div>
        <div><strong>Excel Formulas:</strong> ${fTxt}</div>
      `;
    } else if (candidate.category === "B") {
      const sch = R.calcBSch(candidate);
      const { col, formula } = R.bFormula(candidate, 54);
      previewEl.innerHTML = `
        <div><strong>Live Preview:</strong> ${sch.toFixed(2)} SCH</div>
        <div><strong>Excel Formula (Col ${col}):</strong> <code>${escapeHtml(formula.replace(/54/g, "{r}"))}</code></div>
      `;
    } else {
      const isSplit = Boolean(candidate.split_50_50);
      const previewE = { ...candidate, is_split: isSplit };
      const { col, formula } = R.cFormula(previewE, 74);
      if (isSplit) {
        const each = R.calcCSch(previewE, minHours);
        previewEl.innerHTML = `
          <div><strong>Live Preview:</strong> ${(each * 2).toFixed(2)} SCH annual (${each.toFixed(2)} SCH in Sem 1 + ${each.toFixed(2)} SCH in Sem 2)</div>
          <div><strong>Excel Formula (Col ${col}):</strong> <code>${escapeHtml(formula.replace(/74/g, "{r}"))}</code> per semester</div>
        `;
      } else {
        const sch = R.calcCSch(previewE, minHours);
        previewEl.innerHTML = `
          <div><strong>Live Preview:</strong> ${sch.toFixed(2)} SCH</div>
          <div><strong>Excel Formula (Col ${col}):</strong> <code>${escapeHtml(formula.replace(/74/g, "{r}"))}</code></div>
        `;
      }
    }
  }

  // -------------------------------------------------------------------------
  // Rendering: Grouped Entered Tasks List
  // -------------------------------------------------------------------------
  function renderEntriesList() {
    const container = document.getElementById("entries-container");
    const countPill = document.getElementById("entries-count-pill");
    const n = state.entries.length;
    countPill.textContent = `${n} ${n === 1 ? "entry" : "entries"}`;

    if (n === 0) {
      container.innerHTML = `<div class="empty-state">No tasks added yet. Use the wizard above to add teaching, assessment, supervision, or coordination entries.</div>`;
      return;
    }

    const minHours = R.getMinHours(state.profile.post);
    const groups = [
      ["A1", "Category A1 — Teaching and Learning"],
      ["A2", "Category A2 — Assessment"],
      ["B", "Category B — Academic Supervision"],
      ["C", "Category C — Academic Coordination and Support"],
    ];

    container.innerHTML = groups
      .map(([code, title]) => {
        const list = state.entries.filter((e) => e.category === code);
        if (list.length === 0) return "";
        const rowsHtml = list
          .map((e) => {
            const sch = R.calcEntrySch(e, minHours);
            const semLabel =
              e.category === "C" && e.split_50_50 && !e.is_split
                ? "Sem 1 & 2 (50/50)"
                : e.semester;
            const isEditing = state.editingId === e.id;
            return `
              <div class="task-row ${isEditing ? "is-editing" : ""}">
                <div><span class="sem-badge">${escapeHtml(semLabel)}</span></div>
                <div class="task-main">
                  <div class="task-desc">${escapeHtml(entrySummaryText(e))}</div>
                  <div class="task-formula">${escapeHtml(entryFormulaPreview(e))}</div>
                </div>
                <div class="task-sch">${sch.toFixed(2)} h</div>
                <div class="task-actions">
                  <button type="button" class="btn-icon" data-action="edit" data-id="${escapeHtml(e.id)}">Edit</button>
                  <button type="button" class="btn-icon danger" data-action="delete" data-id="${escapeHtml(e.id)}">Delete</button>
                </div>
              </div>
            `;
          })
          .join("");

        return `
          <details class="task-group" open>
            <summary>
              <span>${escapeHtml(title)}</span>
              <span>${list.length} ${list.length === 1 ? "entry" : "entries"}</span>
            </summary>
            <div>${rowsHtml}</div>
          </details>
        `;
      })
      .join("");
  }

  function renderAll() {
    renderSidebarProfile();
    renderDashboard();
    renderWizardFields();
    renderEntriesList();
  }

  // -------------------------------------------------------------------------
  // Event Binding
  // -------------------------------------------------------------------------
  function bindEvents() {
    // Sidebar Profile inputs
    const onProfileChange = () => {
      state.profile.department = document.getElementById("profile-department").value;
      state.profile.lecturer_name = document.getElementById("profile-name").value;
      state.profile.post = document.getElementById("profile-post").value;
      state.profile.year = document.getElementById("profile-year").value;
      persistLocal();
      renderSidebarProfile();
      renderDashboard();
      renderLivePreview();
      renderEntriesList();
    };
    ["profile-department", "profile-name", "profile-post", "profile-year"].forEach((id) => {
      const el = document.getElementById(id);
      el.addEventListener("input", onProfileChange);
      el.addEventListener("change", onProfileChange);
    });

    // Category Tabs
    document.getElementById("category-tabs").addEventListener("click", (ev) => {
      const btn = ev.target.closest(".cat-tab");
      if (!btn || btn.disabled) return;
      const cat = btn.dataset.cat;
      if (cat && cat !== state.selectedCategory) {
        state.selectedCategory = cat;
        state.form = defaultFormFor(cat);
        renderWizardFields();
      }
    });

    // Dynamic Wizard Form Input Binding
    const wizardFields = document.getElementById("wizard-fields");
    const handleFieldEvent = (ev) => {
      const el = ev.target;
      if (el.hasAttribute("data-split-radio")) {
        state.form.split_50_50 = el.getAttribute("data-split-radio") === "true";
        renderLivePreview();
        return;
      }
      const key = el.getAttribute("data-bind");
      if (!key) return;
      const dtype = el.getAttribute("data-type");
      if (dtype === "bool") {
        state.form[key] = el.checked;
      } else if (dtype === "int") {
        state.form[key] = parseInt(el.value, 10) || 0;
      } else if (dtype === "number") {
        state.form[key] = parseFloat(el.value) || 0;
      } else {
        state.form[key] = el.value;
      }

      // Sync special defaults when changing sub-category in Category C
      if (state.selectedCategory === "C" && key === "sub_category" && state.form.sub_category === "C2-1") {
        state.form.weeks = 30;
      }

      if (el.getAttribute("data-rerender") === "true") {
        renderWizardFields();
      } else {
        // Update credit-hours caption live if editing credits
        if (state.selectedCategory === "A1" && key === "credits") {
          const lbl = document.querySelector('label[for="f-credits"]');
          if (lbl) lbl.textContent = `Course Credits (×15 = ${R.fmtNum(Number(state.form.credits || 0) * 15)} h)`;
        }
        renderLivePreview();
      }
    };
    wizardFields.addEventListener("input", handleFieldEvent);
    wizardFields.addEventListener("change", handleFieldEvent);

    // Submit (Add Entry / Save Changes)
    document.getElementById("btn-submit-entry").addEventListener("click", () => {
      const candidate = buildCandidateEntry();
      if (!candidate) return;

      if (state.editingId) {
        candidate.id = state.editingId;
        const idx = state.entries.findIndex((e) => e.id === state.editingId);
        if (idx >= 0) state.entries[idx] = candidate;
        state.editingId = null;
        state.form = defaultFormFor(state.selectedCategory);
        showToast("Saved changes to entry.");
      } else {
        candidate.id = uid();
        state.entries.push(candidate);
        state.form = defaultFormFor(state.selectedCategory);
        showToast("Entry added to workload.");
      }
      persistLocal();
      renderDashboard();
      renderWizardFields();
      renderEntriesList();
    });

    // Cancel Edit
    document.getElementById("btn-cancel-edit").addEventListener("click", () => {
      state.editingId = null;
      state.form = defaultFormFor(state.selectedCategory);
      renderWizardFields();
      renderEntriesList();
      showToast("Edit cancelled.");
    });

    // Edit & Delete Controls in Entered Tasks List
    document.getElementById("entries-container").addEventListener("click", (ev) => {
      const btn = ev.target.closest("button[data-action]");
      if (!btn) return;
      const action = btn.dataset.action;
      const id = btn.dataset.id;

      if (action === "delete") {
        state.entries = state.entries.filter((e) => e.id !== id);
        if (state.editingId === id) {
          state.editingId = null;
          state.form = defaultFormFor(state.selectedCategory);
        }
        persistLocal();
        renderDashboard();
        renderWizardFields();
        renderEntriesList();
        showToast("Entry removed.");
      } else if (action === "edit") {
        const entry = state.entries.find((e) => e.id === id);
        if (!entry) return;
        state.editingId = entry.id;
        state.selectedCategory = entry.category;
        state.form = hydrateFormFromEntry(entry);
        renderWizardFields();
        renderEntriesList();

        // Smooth auto-scroll to task form anchor
        setTimeout(() => {
          const anchor = document.getElementById("task-form-anchor");
          if (anchor) {
            anchor.scrollIntoView({ behavior: "smooth", block: "start" });
          }
        }, 40);
      }
    });

    // Save Session JSON
    document.getElementById("btn-save-json").addEventListener("click", () => {
      const payload = JSON.stringify(
        { profile: state.profile, entries: state.entries },
        null,
        2
      );
      const blob = new Blob([payload], { type: "application/json" });
      const safeName =
        String(state.profile.lecturer_name || "session")
          .trim()
          .replace(/[^A-Za-z0-9_-]+/g, "_")
          .replace(/^_+|_+$/g, "") || "session";
      const safeYear = String(state.profile.year || new Date().getFullYear()).replace(/[^A-Za-z0-9_-]+/g, "_");
      triggerDownload(blob, `FCMS_Workload_${safeName}_${safeYear}.json`);
      showToast("Session saved as JSON.");
    });

    // Load Session JSON
    document.getElementById("input-load-json").addEventListener("change", (ev) => {
      const file = ev.target.files && ev.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        try {
          const data = JSON.parse(String(reader.result));
          if (!data || !data.profile || !Array.isArray(data.entries)) {
            throw new Error("Missing profile or entries array.");
          }
          if (!R.ACADEMIC_POSTS[data.profile.post]) {
            data.profile.post = "Senior Lecturer Grade I and II";
          }
          state.profile = { ...state.profile, ...data.profile };
          state.entries = data.entries.map((e) => ({ ...e, id: e.id || uid() }));
          state.editingId = null;
          state.form = defaultFormFor(state.selectedCategory);
          persistLocal();
          renderAll();
          showToast(`Loaded ${state.entries.length} workload entries.`);
        } catch (err) {
          showToast("Invalid JSON session file: " + err.message);
        } finally {
          ev.target.value = "";
        }
      };
      reader.readAsText(file);
    });

    // Clear All Entries
    document.getElementById("btn-clear-all").addEventListener("click", () => {
      if (state.entries.length === 0) return;
      state.entries = [];
      state.editingId = null;
      state.form = defaultFormFor(state.selectedCategory);
      persistLocal();
      renderDashboard();
      renderWizardFields();
      renderEntriesList();
      showToast("All workload entries cleared.");
    });

    // Export Excel (.xlsx)
    document.getElementById("btn-export-xlsx").addEventListener("click", async () => {
      const btn = document.getElementById("btn-export-xlsx");
      const origText = btn.textContent;
      btn.disabled = true;
      btn.textContent = "Generating Excel...";
      try {
        const { blob, filename } = await EX.exportWorkloadBrowser(
          state.profile,
          state.entries,
          "./template.xlsx"
        );
        triggerDownload(blob, filename);
        showToast(`Downloaded ${filename}`);
      } catch (err) {
        console.error("Excel export failed:", err);
        showToast("Export failed: " + err.message);
      } finally {
        btn.disabled = false;
        btn.textContent = origText;
      }
    });
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  // Expose helper hook for automated verification if needed
  window.FCMSApp = {
    state,
    renderAll,
    exportNow: () => EX.exportWorkloadBrowser(state.profile, state.entries, "./template.xlsx"),
  };

  // Boot
  restoreLocal();
  state.form = defaultFormFor(state.selectedCategory);
  bindEvents();
  renderAll();
})();
