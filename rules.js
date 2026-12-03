/**
 * FCMS Academic Accountability Framework (Draft 01 PDF) — Rules, Weights,
 * Live SCH Calculators, and Live Excel Formula Generators (Browser + Node).
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  root.FCMSRules = api;
})(typeof globalThis !== "undefined" ? globalThis : window, function () {
  "use strict";

  // -------------------------------------------------------------------------
  // Staff Posts & Minimum Annual Work Norms (PDF Authority)
  // -------------------------------------------------------------------------
  const ACADEMIC_POSTS = {
    "Head of Department / Unit Coordinator": {
      min_hours: 180,
      supervision_floor: 40,
    },
    "Senior Professor / Professor": {
      min_hours: 300,
      supervision_floor: 40,
    },
    "Associate Professor": {
      min_hours: 360,
      supervision_floor: 40,
    },
    "Senior Lecturer Grade I and II": {
      min_hours: 380,
      supervision_floor: 40,
    },
    "Lecturer / Lecturer (Probationary)": {
      min_hours: 450,
      supervision_floor: null,
    },
    "Instructor / Temporary Lecturer": {
      min_hours: 480,
      supervision_floor: null,
    },
    "Demonstrator / Tutor": {
      min_hours: 480,
      supervision_floor: null,
    },
  };

  const POST_NAMES = Object.keys(ACADEMIC_POSTS);

  function getMinHours(post) {
    if (!Object.prototype.hasOwnProperty.call(ACADEMIC_POSTS, post)) {
      throw new Error("Unknown academic post: " + post);
    }
    return ACADEMIC_POSTS[post].min_hours;
  }

  function getSupervisionFloor(post) {
    if (!Object.prototype.hasOwnProperty.call(ACADEMIC_POSTS, post)) {
      throw new Error("Unknown academic post: " + post);
    }
    return ACADEMIC_POSTS[post].supervision_floor;
  }

  function fmtNum(value) {
    if (typeof value === "boolean") return value ? "1" : "0";
    const f = Number(value);
    if (!Number.isFinite(f)) return "0";
    if (Number.isInteger(f)) return String(f);
    return String(Number(f.toPrecision(12)));
  }

  // -------------------------------------------------------------------------
  // Category A1 — Teaching and Learning
  // -------------------------------------------------------------------------
  const A1_SUBCATEGORIES = {
    "A1.1": {
      label: "A1.1 Lectures",
      column: "E",
      modes: {
        "First Time": 3,
        "Continuation from Last Year": 2,
      },
    },
    "A1.2": {
      label: "A1.2 Tutorials",
      column: "F",
      modes: {
        "By the Lecturer": 1.5,
        "Tutor / Temporary Lecturer": 2.5,
      },
    },
    "A1.3": {
      label: "A1.3 Discussions",
      column: "G",
      modes: {
        "In-class Group Discussion": 2.0,
        "Field Discussion": 2.5,
      },
    },
    "A1.4": {
      label: "A1.4 Practical Sessions",
      column: "H",
      modes: {
        "Lecturer in charge": 1.5,
        "Tutor / Temporary Lecturer": 1.0,
      },
    },
    "A1.5.1": {
      label: "A1.5.1 Field Sessions (Within a Course Module)",
      column: "I",
      modes: {
        "Within a Course Module": 0.5,
      },
    },
    "A1.5.2": {
      label: "A1.5.2 Field Sessions (Facilitating group projects)",
      column: "J",
      modes: {
        "Facilitating group projects": 1.5,
      },
    },
  };

  function calcAf(classSize) {
    const c = Number(classSize);
    return c > 40 ? 0.005 * c + 0.8 : 1.0;
  }

  function getA1Twmf(subCategory, mode) {
    const sub = A1_SUBCATEGORIES[subCategory];
    if (!sub) throw new Error("Unknown A1 sub-category: " + subCategory);
    if (!Object.prototype.hasOwnProperty.call(sub.modes, mode)) {
      throw new Error("Unknown mode '" + mode + "' for " + subCategory);
    }
    return Number(sub.modes[mode]);
  }

  function calcA1Sch(entry) {
    const hours = Number(entry.hours || 0);
    const classSize = Number(entry.class_size || 0);
    const pcf = Number(entry.contribution_pct != null ? entry.contribution_pct : 100) / 100;
    const twmf = getA1Twmf(entry.sub_category, entry.mode);
    return hours * pcf * calcAf(classSize) * twmf;
  }

  function a1Formula(entry, row) {
    const sub = entry.sub_category;
    const col = A1_SUBCATEGORIES[sub].column;
    const twmf = getA1Twmf(sub, entry.mode);
    const formula = `=B${row}*D${row}*IF(C${row}>40,0.005*C${row}+0.8,1)*${fmtNum(twmf)}`;
    return { col, formula };
  }

  // -------------------------------------------------------------------------
  // Category A2 — Assessment
  // -------------------------------------------------------------------------
  const A2_COLUMNS = {
    "A2.1": "E",
    "A2.2": "F",
    "A2.3": "G",
    "A2.4": "H",
    "A2.5": "I",
    "A2.6": "J",
  };

  function calcA2Components(entry) {
    const pcf = Number(entry.contribution_pct != null ? entry.contribution_pct : 100) / 100;
    const classSize = Number(entry.class_size || 0);
    const results = {};

    // A2.1 Setting Exam Paper & Answer Script
    const a2_1 = entry.a2_1;
    if (a2_1) {
      let parts = 0;
      const mcq = Number(a2_1.num_mcq_questions || 0);
      const essay = Number(a2_1.essay_paper_hours || 0);
      const cased = Number(a2_1.case_paper_hours || 0);
      if (mcq > 0) parts += (mcq / 30) * 2;
      if (essay > 0) parts += essay * 3;
      if (cased > 0) parts += cased * 4;
      if (parts > 0) results["A2.1"] = parts * pcf;
    }

    // A2.2 Moderating Exam Paper
    const a2_2 = entry.a2_2;
    if (a2_2) {
      let parts = 0;
      const mcq = Number(a2_2.num_mcq_questions || 0);
      const essay = Number(a2_2.essay_paper_hours || 0);
      const cased = Number(a2_2.case_paper_hours || 0);
      if (mcq > 0) parts += (mcq / 30) * 1;
      if (essay > 0) parts += essay * 1;
      if (cased > 0) parts += cased * 2;
      if (parts > 0) results["A2.2"] = parts * pcf;
    }

    // A2.3 Paper Marking & Finalizing (PDF rates: same for 1st & 2nd Examiner)
    const a2_3 = entry.a2_3;
    if (a2_3) {
      let total23 = 0;
      if (a2_3.include_mcq) total23 += 3 * pcf;
      if (a2_3.include_essay_case) {
        const marks = Number(a2_3.paper_marks != null ? a2_3.paper_marks : 100);
        if (marks > 0 && classSize > 0) {
          total23 += (marks / 100) * 1 * classSize * pcf;
        }
      }
      if (total23 > 0) results["A2.3"] = total23;
    }

    // A2.4 Assignment Marking (PDF rates: 15m individual, 30m group)
    const a2_4 = entry.a2_4;
    if (a2_4) {
      let total24 = 0;
      const nInd = Number(a2_4.num_ind_assignments || 0);
      const nGrp = Number(a2_4.num_groups || 0);
      const nGrpA = Number(a2_4.num_grp_assignments || 0);
      if (nInd > 0 && classSize > 0) {
        total24 += (15 / 60) * nInd * classSize * pcf;
      }
      if (nGrp > 0 && nGrpA > 0) {
        total24 += (30 / 60) * nGrp * nGrpA * pcf;
      }
      if (total24 > 0) results["A2.4"] = total24;
    }

    // A2.5 Dissertation Marking (3h per dissertation for both 1st & 2nd Examiner)
    const a2_5 = entry.a2_5;
    if (a2_5) {
      const nDiss = Number(a2_5.num_dissertations || 0);
      if (nDiss > 0) results["A2.5"] = 3 * nDiss;
    }

    // A2.6 Viva (30m per student examined * number of vivas conducted)
    const a2_6 = entry.a2_6;
    if (a2_6) {
      const nStu = Number(a2_6.num_students_examined || 0);
      const nVivas = Number(a2_6.num_vivas_conducted != null ? a2_6.num_vivas_conducted : 1);
      if (nStu > 0 && nVivas > 0) {
        results["A2.6"] = (30 / 60) * nStu * nVivas;
      }
    }

    return results;
  }

  function calcA2Sch(entry) {
    return Object.values(calcA2Components(entry)).reduce((acc, v) => acc + v, 0);
  }

  function a2Formulas(entry, row, cCellHoldsVivaStudents) {
    const formulas = {};

    // A2.1 (Col E)
    const a2_1 = entry.a2_1;
    if (a2_1) {
      const terms = [];
      const mcq = Number(a2_1.num_mcq_questions || 0);
      const essay = Number(a2_1.essay_paper_hours || 0);
      const cased = Number(a2_1.case_paper_hours || 0);
      if (mcq > 0) terms.push(`(${fmtNum(mcq)}/30)*2`);
      if (essay > 0) terms.push(`${fmtNum(essay)}*3`);
      if (cased > 0) terms.push(`${fmtNum(cased)}*4`);
      if (terms.length) formulas.E = `=(${terms.join("+")})*D${row}`;
    }

    // A2.2 (Col F)
    const a2_2 = entry.a2_2;
    if (a2_2) {
      const terms = [];
      const mcq = Number(a2_2.num_mcq_questions || 0);
      const essay = Number(a2_2.essay_paper_hours || 0);
      const cased = Number(a2_2.case_paper_hours || 0);
      if (mcq > 0) terms.push(`(${fmtNum(mcq)}/30)*1`);
      if (essay > 0) terms.push(`${fmtNum(essay)}*1`);
      if (cased > 0) terms.push(`${fmtNum(cased)}*2`);
      if (terms.length) formulas.F = `=(${terms.join("+")})*D${row}`;
    }

    // A2.3 (Col G)
    const a2_3 = entry.a2_3;
    if (a2_3) {
      const terms = [];
      if (a2_3.include_mcq) terms.push(`3*D${row}`);
      if (a2_3.include_essay_case) {
        const marks = Number(a2_3.paper_marks != null ? a2_3.paper_marks : 100);
        if (marks > 0) terms.push(`(${fmtNum(marks)}/100)*1*C${row}*D${row}`);
      }
      if (terms.length) formulas.G = `=${terms.join("+")}`;
    }

    // A2.4 (Col H)
    const a2_4 = entry.a2_4;
    if (a2_4) {
      const terms = [];
      const nInd = Number(a2_4.num_ind_assignments || 0);
      const nGrp = Number(a2_4.num_groups || 0);
      const nGrpA = Number(a2_4.num_grp_assignments || 0);
      if (nInd > 0) terms.push(`(15/60)*${fmtNum(nInd)}*C${row}*D${row}`);
      if (nGrp > 0 && nGrpA > 0) terms.push(`(30/60)*${fmtNum(nGrp)}*${fmtNum(nGrpA)}*D${row}`);
      if (terms.length) formulas.H = `=${terms.join("+")}`;
    }

    // A2.5 (Col I)
    const a2_5 = entry.a2_5;
    if (a2_5) {
      const nDiss = Number(a2_5.num_dissertations || 0);
      if (nDiss > 0) formulas.I = `=3*C${row}`;
    }

    // A2.6 (Col J) — Both Internship Viva & Dissertation Viva support num_vivas_conducted
    const a2_6 = entry.a2_6;
    if (a2_6) {
      const nStu = Number(a2_6.num_students_examined || 0);
      const nVivas = Number(a2_6.num_vivas_conducted != null ? a2_6.num_vivas_conducted : 1);
      if (nStu > 0 && nVivas > 0) {
        if (cCellHoldsVivaStudents) {
          formulas.J = `=(30/60)*C${row}*${fmtNum(nVivas)}`;
        } else {
          formulas.J = `=(30/60)*${fmtNum(nStu)}*${fmtNum(nVivas)}`;
        }
      }
    }

    return formulas;
  }

  // -------------------------------------------------------------------------
  // Category B — Academic Supervision
  // -------------------------------------------------------------------------
  const B_SUBCATEGORIES = {
    B1: {
      label: "B1 Undergraduate Research Projects",
      default_desc: "Supervision of Undergraduate Research Projects",
      column: "E",
    },
    B2: {
      label: "B2 Internship / Professional Placement",
      default_desc: "Supervision of Internship Programme / Professional Placement",
      column: "F",
    },
    B3: {
      label: "B3 Field Visit for Academic Purpose",
      default_desc: "Supervision of Field Visit for Academic Purpose",
      column: "G",
      visit_rates: {
        Residential: 10,
        "Non-residential": 5,
      },
    },
    B4: {
      label: "B4 Group Projects / Skills Development Program",
      default_desc: "Supervision of Group Projects / Skills Development Program",
      column: "H",
      rate: 2,
    },
    B5: {
      label: "B5 Dept/Faculty/University Research Activities / Non-Paid Journal Review",
      default_desc: "Department / Faculty / University Research Activities / Non-Paid Journal Review",
      column: "I",
      role_rates: {
        "Secretary / Chair / Editor-in-Chief": 40,
        "Other (e.g., Paper Review)": 10,
      },
      allocations: {
        "Full Year": 1.0,
        "Half Year / 1 Semester": 0.5,
      },
    },
  };

  function getBCellValues(entry) {
    const sub = entry.sub_category;
    if (sub === "B1" || sub === "B2") {
      return [Number(entry.students), Number(entry.weeks), null];
    }
    if (sub === "B3") {
      const rate = B_SUBCATEGORIES.B3.visit_rates[entry.visit_type];
      return [Number(entry.days), rate, null];
    }
    if (sub === "B4") {
      return [Number(entry.num_groups), 2, null];
    }
    if (sub === "B5") {
      const count = Number(entry.count != null ? entry.count : 1);
      const rate = B_SUBCATEGORIES.B5.role_rates[entry.role];
      const alloc = Number(entry.allocation != null ? entry.allocation : 1.0);
      return [count, rate, alloc];
    }
    throw new Error("Unknown Category B sub-category: " + sub);
  }

  function calcBSch(entry) {
    const sub = entry.sub_category;
    const [bVal, cVal, dVal] = getBCellValues(entry);
    if (sub === "B1") return bVal * cVal * 1;
    if (sub === "B2") return bVal * cVal * (15 / 60);
    if (sub === "B3") return bVal * cVal;
    if (sub === "B4") return bVal * 2;
    if (sub === "B5") return bVal * cVal * dVal;
    throw new Error("Unknown Category B sub-category: " + sub);
  }

  function bFormula(entry, row) {
    const sub = entry.sub_category;
    const col = B_SUBCATEGORIES[sub].column;
    if (sub === "B1") return { col, formula: `=B${row}*C${row}*1` };
    if (sub === "B2") return { col, formula: `=B${row}*C${row}*(15/60)` };
    if (sub === "B3") return { col, formula: `=B${row}*C${row}` };
    if (sub === "B4") return { col, formula: `=B${row}*2` };
    if (sub === "B5") return { col, formula: `=B${row}*C${row}*D${row}` };
    throw new Error("Unknown Category B sub-category: " + sub);
  }

  // -------------------------------------------------------------------------
  // Category C — Academic Coordination and Support
  // -------------------------------------------------------------------------
  const C1_1_MODES = {
    "Subject Coordinator (teaches part)": 3,
    "Course Convener": 3,
    "Visiting Staff Teach All Lectures": 10,
  };

  const C_SUBCATEGORIES = {
    "C1-1": { level: "C1", label: "C1-1 Subject Coordinator / Course Convener", column: "C", annual: false },
    "C1-2": { level: "C1", label: "C1-2 Academic Advisor (Dept Level)", column: "D", annual: false },
    "C1-3": { level: "C1", label: "C1-3 Academic Mentor / Guide", column: "E", annual: false },
    "C1-4": { level: "C1", label: "C1-4 Peer Evaluation", column: "F", annual: false },
    "C1-5": { level: "C1", label: "C1-5 Degree Programme Coordinator", column: "G", annual: true },
    "C1-6": { level: "C1", label: "C1-6 Internship Coordinator", column: "H", annual: true },
    "C1-7": { level: "C1", label: "C1-7 Dissertation Coordinator", column: "I", annual: true },
    "C1-8": { level: "C1", label: "C1-8 Academic Event / Year Coordinator", column: "J", annual: false },
    "C1-9": { level: "C1", label: "C1-9 Treasurer / Senior Exec Secretary / Advisor (Student/Alumni Assoc - Dept)", column: "K", annual: true },

    "C2-1": { level: "C2", label: "C2-1 Official Position of Faculty Unit/Center", column: "C", annual: true },
    "C2-2": { level: "C2", label: "C2-2 Member of Faculty-level Committee", column: "D", annual: false },
    "C2-3": { level: "C2", label: "C2-3 Chairperson of Dean/Faculty Board Subcommittee", column: "E", annual: false },
    "C2-4": { level: "C2", label: "C2-4 Member of Dean/Faculty Board Subcommittee", column: "F", annual: false },

    "C3-1": { level: "C3", label: "C3-1 Student / Personal Counsellor", column: "C", annual: true },
    "C3-2": { level: "C3", label: "C3-2 Academic Warden", column: "D", annual: true },
    "C3-3": { level: "C3", label: "C3-3 Official Position of University Unit/Center", column: "E", annual: true },
    "C3-4": { level: "C3", label: "C3-4 Administrative / Student Support (University)", column: "F", annual: true },
    "C3-5": { level: "C3", label: "C3-5 Official of VC/Senate University Committee", column: "G", annual: false },
    "C3-6": { level: "C3", label: "C3-6 Member of VC/Senate University Committee", column: "H", annual: false },
    "C3-7": { level: "C3", label: "C3-7 Treasurer / Senior Exec Secretary / Advisor (Student/Alumni Assoc - Uni)", column: "I", annual: true },
  };

  const ANNUAL_C_ROLES = new Set(
    Object.keys(C_SUBCATEGORIES).filter((k) => C_SUBCATEGORIES[k].annual)
  );

  function getCCountValue(entry) {
    const sub = entry.sub_category;
    if (sub === "C1-1") return Number(entry.num_subjects);
    if (sub === "C1-3") return Number(entry.weeks);
    if (sub === "C1-4") return Number(entry.num_courses);
    if (sub === "C1-6" || sub === "C1-7") return Number(entry.num_students);
    if (sub === "C1-8") return Number(entry.num_events);
    if (sub === "C2-1") return Number(entry.weeks != null ? entry.weeks : 30);
    if (sub === "C2-2") return Number(entry.num_committees != null ? entry.num_committees : 1);
    if (sub === "C2-3" || sub === "C2-4") return Number(entry.num_sittings);
    if (sub === "C3-5" || sub === "C3-6") return Number(entry.num_meetings);
    return null;
  }

  function calcCSch(entry, minHours) {
    const sub = entry.sub_category;
    const isSplit = Boolean(entry.is_split) && ANNUAL_C_ROLES.has(sub);

    if (sub === "C1-1") return Number(entry.num_subjects) * C1_1_MODES[entry.mode];
    if (sub === "C1-2") return 10;
    if (sub === "C1-3") return Number(entry.weeks) * 2;
    if (sub === "C1-4") return Number(entry.num_courses) * Number(entry.evaluations_per_course) * 1;
    if (sub === "C1-5") return isSplit ? 60 : 120;
    if (sub === "C1-6" || sub === "C1-7") {
      const val = Math.max(30, Number(entry.num_students) * 0.5);
      return isSplit ? val / 2 : val;
    }
    if (sub === "C1-8") {
      const hrs = Number(entry.hours_per_event != null ? entry.hours_per_event : 10);
      return Math.min(Number(entry.num_events) * hrs, 30);
    }
    if (sub === "C1-9") return isSplit ? 15 : 30;
    if (sub === "C2-1") {
      const weeks = Number(entry.weeks != null ? entry.weeks : 30);
      const val = Math.min(weeks * 2, 60);
      return isSplit ? val / 2 : val;
    }
    if (sub === "C2-2") return Number(entry.num_committees != null ? entry.num_committees : 1) * 10;
    if (sub === "C2-3") return Math.min(Number(entry.num_sittings) * 3, 30);
    if (sub === "C2-4") return Math.min(Number(entry.num_sittings) * 2, 20);
    if (sub === "C3-1" || sub === "C3-2" || sub === "C3-7") return isSplit ? 15 : 30;
    if (sub === "C3-3" || sub === "C3-4") return (isSplit ? 0.1 : 0.2) * Number(minHours);
    if (sub === "C3-5") return Math.min(Number(entry.num_meetings) * 2, 40);
    if (sub === "C3-6") return Math.min(Number(entry.num_meetings) * 2, 30);
    throw new Error("Unknown Category C sub-category: " + sub);
  }

  function cFormula(entry, row) {
    const sub = entry.sub_category;
    const col = C_SUBCATEGORIES[sub].column;
    const isSplit = Boolean(entry.is_split) && ANNUAL_C_ROLES.has(sub);

    if (sub === "C1-1") return { col, formula: `=B${row}*${C1_1_MODES[entry.mode]}` };
    if (sub === "C1-2") return { col, formula: "=10" };
    if (sub === "C1-3") return { col, formula: `=B${row}*2` };
    if (sub === "C1-4") return { col, formula: `=B${row}*${fmtNum(entry.evaluations_per_course)}*1` };
    if (sub === "C1-5") return { col, formula: isSplit ? "=60" : "=120" };
    if (sub === "C1-6" || sub === "C1-7") {
      const base = `MAX(30,B${row}*0.5)`;
      return { col, formula: isSplit ? `=${base}/2` : `=${base}` };
    }
    if (sub === "C1-8") {
      const hrs = fmtNum(entry.hours_per_event != null ? entry.hours_per_event : 10);
      return { col, formula: `=MIN(B${row}*${hrs},30)` };
    }
    if (sub === "C1-9") return { col, formula: isSplit ? "=15" : "=30" };
    if (sub === "C2-1") {
      return { col, formula: isSplit ? `=MIN(B${row}*2,60)/2` : `=MIN(B${row}*2,60)` };
    }
    if (sub === "C2-2") return { col, formula: `=B${row}*10` };
    if (sub === "C2-3") return { col, formula: `=MIN(B${row}*3,30)` };
    if (sub === "C2-4") return { col, formula: `=MIN(B${row}*2,20)` };
    if (sub === "C3-1" || sub === "C3-2" || sub === "C3-7") {
      return { col, formula: isSplit ? "=15" : "=30" };
    }
    if (sub === "C3-3" || sub === "C3-4") {
      return { col, formula: isSplit ? "=0.1*$E$6" : "=0.2*$E$6" };
    }
    if (sub === "C3-5") return { col, formula: `=MIN(B${row}*2,40)` };
    if (sub === "C3-6") return { col, formula: `=MIN(B${row}*2,30)` };
    throw new Error("Unknown Category C sub-category: " + sub);
  }

  // -------------------------------------------------------------------------
  // Unified Entry Evaluation & Workload Summary
  // -------------------------------------------------------------------------
  function calcEntrySch(entry, minHours) {
    const mh = minHours != null ? minHours : 380;
    if (entry.category === "A1") return calcA1Sch(entry);
    if (entry.category === "A2") return calcA2Sch(entry);
    if (entry.category === "B") return calcBSch(entry);
    if (entry.category === "C") return calcCSch(entry, mh);
    throw new Error("Unknown category: " + entry.category);
  }

  function expandSplitEntries(entries) {
    const expanded = [];
    for (const e of entries) {
      if (
        e.category === "C" &&
        ANNUAL_C_ROLES.has(e.sub_category) &&
        e.split_50_50 &&
        !e.is_split
      ) {
        expanded.push({ ...e, semester: "Semester 1", is_split: true, split_50_50: false });
        expanded.push({ ...e, semester: "Semester 2", is_split: true, split_50_50: false });
      } else {
        expanded.push({ ...e });
      }
    }
    return expanded;
  }

  function summarizeWorkload(entries, post) {
    const minHours = getMinHours(post);
    const supFloor = getSupervisionFloor(post);
    const a1Min = minHours / 3;
    const expanded = expandSplitEntries(entries);

    const totals = {
      sem1_a1: 0,
      sem2_a1: 0,
      sem1_a2: 0,
      sem2_a2: 0,
      sem1_b: 0,
      sem2_b: 0,
      sem1_c: 0,
      sem2_c: 0,
    };

    for (const e of expanded) {
      const semKey = e.semester === "Semester 1" ? "sem1" : "sem2";
      const catKey = e.category.toLowerCase();
      totals[`${semKey}_${catKey}`] += calcEntrySch(e, minHours);
    }

    const a1Total = totals.sem1_a1 + totals.sem2_a1;
    const a2Total = totals.sem1_a2 + totals.sem2_a2;
    const catASem1 = totals.sem1_a1 + totals.sem1_a2;
    const catASem2 = totals.sem2_a1 + totals.sem2_a2;
    const catATotal = catASem1 + catASem2;
    const catBTotal = totals.sem1_b + totals.sem2_b;
    const catCTotal = totals.sem1_c + totals.sem2_c;

    const sem1Grand = catASem1 + totals.sem1_b + totals.sem1_c;
    const sem2Grand = catASem2 + totals.sem2_b + totals.sem2_c;
    const grandTotal = catATotal + catBTotal + catCTotal;

    return {
      ...totals,
      a1_total: a1Total,
      a2_total: a2Total,
      cat_a_sem1: catASem1,
      cat_a_sem2: catASem2,
      cat_a_total: catATotal,
      cat_b_total: catBTotal,
      cat_c_total: catCTotal,
      sem1_grand: sem1Grand,
      sem2_grand: sem2Grand,
      grand_total: grandTotal,
      min_hours: minHours,
      a1_min: a1Min,
      a1_change: a1Total - a1Min,
      supervision_floor: supFloor,
      b_change: supFloor != null ? catBTotal - supFloor : null,
      total_change: grandTotal - minHours,
    };
  }

  return {
    ACADEMIC_POSTS,
    POST_NAMES,
    A1_SUBCATEGORIES,
    A2_COLUMNS,
    B_SUBCATEGORIES,
    C1_1_MODES,
    C_SUBCATEGORIES,
    ANNUAL_C_ROLES,
    getMinHours,
    getSupervisionFloor,
    fmtNum,
    calcAf,
    getA1Twmf,
    calcA1Sch,
    a1Formula,
    calcA2Components,
    calcA2Sch,
    a2Formulas,
    getBCellValues,
    calcBSch,
    bFormula,
    getCCountValue,
    calcCSch,
    cFormula,
    calcEntrySch,
    expandSplitEntries,
    summarizeWorkload,
  };
});
