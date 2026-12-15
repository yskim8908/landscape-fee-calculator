// 4개 variant의 criteria_draft.json/reduction_table.json(서로 다른 모양으로 작성됨)을 정규화해서
// ../data/criteria/<variant>.json, ../data/reduction/<variant>.json으로 만든다. 1회성 빌드 스크립트.
const fs = require("fs");
const path = require("path");

const CIRCLED = { "①": 1, "②": 2, "③": 3, "④": 4, "⑤": 5, "⑥": 6, "⑦": 7, "⑧": 8 };
function normalizeCode(code) {
  if (typeof code === "number") return code;
  if (code == null) return 0;
  if (CIRCLED[code] != null) return CIRCLED[code];
  if (/^[①-⑧]{2}$/.test(code)) return [...code].map((c) => CIRCLED[c]).join(""); // "⑥⑦" -> "67" 형태는 안씀
  return code;
}
function normalizeComplexCode(code) {
  // "⑥⑦" / "⑦⑧" 같은 복합코드는 숫자쌍 문자열로 통일(calc.js가 "⑥⑦"/"⑦⑧" 두 표기 다 체크)
  return code;
}

const STAGING = __dirname;
const DATA_ROOT = path.join(__dirname, "..", "data");

// 원문 표 자체의 코드 번호 표기 이상 — 단위·의미가 일치하는 쪽으로 명시적 치환(추측 아님, 근거는
// formulas.md에 기록돼 있음. road_detail의 동일 항목이 "도로연장" 코드를 쓰는 것과 일치시킴).
const OVERRIDES = {
  basic: { "25": 5, "44": 7 },
  feasibility_basic: { "24": 5 },
};

function loadCriteria(variant) {
  const raw = JSON.parse(fs.readFileSync(path.join(STAGING, variant, "criteria_draft.json"), "utf-8"));
  const overrides = OVERRIDES[variant] || {};
  return raw
    .map((row) => {
      let code = row.환산계수;
      if (typeof code === "string" && CIRCLED[code] != null) code = CIRCLED[code];
      if (overrides[row.id] != null) {
        code = overrides[row.id];
      }
      const out = {
        id: row.id,
        order: Number(row.order ?? row.id),
        phase: row.phase,
        업무구분: row.업무구분,
        단위: row.단위,
        환산계수: code,
        보정계수: row.보정계수 || {},
        grades: row.grades,
      };
      if (row.세부항목) out.세부항목 = row.세부항목;
      if (row.grades_bim) out.grades_bim = row.grades_bim;
      if (overrides[row.id] != null) out._환산계수_원문표기 = row.환산계수;
      // BIM설계 적용 시에만 발생하는 전용 신설 업무(기존 항목의 BIM 토글이 아님) — grades_bim
      // 없이 grades만 있고 업무구분 자체에 "BIM"이 들어있는 4개 항목(basic id29/49,
      // basic_detail id33/64)이 여기 해당. BIM미적용 과업에는 이 줄 자체가 없어야 한다.
      if (/BIM/.test(row.업무구분) && !row.grades_bim) out.bimOnly = true;
      return out;
    })
    .sort((a, b) => a.order - b.order);
}

function loadReduction(variant, criteria) {
  const raw = JSON.parse(fs.readFileSync(path.join(STAGING, variant, "reduction_table.json"), "utf-8"));
  const rows = Array.isArray(raw) ? raw : raw.rows;
  const byLabel = {};
  criteria.forEach((c) => { byLabel[c.업무구분] = c.id; });

  return rows.map((r) => {
    const 교량없을때 = r.교량없을때 || r.교량없을때감소 || r.감소기준인원수_교량없을때 || null;
    const 터널없을때 = r.터널없을때 || r.터널없을때감소 || r.감소기준인원수_터널없을때 || null;
    const criteria_id = r.criteria_id || byLabel[r.업무구분] || null;
    return {
      criteria_id,
      phase: r.phase,
      업무구분: r.업무구분,
      교량없을때,
      터널없을때,
    };
  });
}

const VARIANTS = ["feasibility", "basic", "feasibility_basic", "basic_detail"];

for (const variant of VARIANTS) {
  const criteria = loadCriteria(variant);
  const reduction = loadReduction(variant, criteria);

  fs.writeFileSync(path.join(DATA_ROOT, "criteria", `${variant}.json`), JSON.stringify(criteria, null, 2), "utf-8");
  fs.writeFileSync(path.join(DATA_ROOT, "reduction", `${variant}.json`), JSON.stringify(reduction, null, 2), "utf-8");

  const unmatched = reduction.filter((r) => !r.criteria_id);
  const codeHist = {};
  criteria.forEach((c) => { codeHist[String(c.환산계수)] = (codeHist[String(c.환산계수)] || 0) + 1; });

  console.log(`[${variant}] criteria=${criteria.length} reduction=${reduction.length} unmatched_reduction=${unmatched.length}`);
  console.log(`  codes: ${JSON.stringify(codeHist)}`);
  if (unmatched.length) console.log("  UNMATCHED:", JSON.stringify(unmatched));
}
