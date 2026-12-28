// 항만(타당성조사/기본계획/기본설계/실시설계/기본및실시설계) 대행비 산정 —
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] "제4장 항만분야 설계 투입인원수 산정기준"
// 4-1~4-5를 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 21~25번 폴더 PNG 이미지 직접 대조).
//
// 이 바구니는 road/railway(노반)과 근본적으로 다른 적용수량 체계를 쓴다 — "노선연장(km)"
// 대신 "과업대상면적(㎡)"이 기본 축이고, 환산계수 공식도 두 그룹으로 갈린다:
//   1. "면적(①②③)" 계열: 기준 미만일 때 배율이 1(flat) — 작은 사업이라고 배율이 1 밑으로
//      안 내려간다. ①②는 "조사·성과품작성" phase와 "계획·설계" phase가 서로 다른 α를 쓴다.
//   2. "연약지반/수역시설/배후부지/방파제/접안시설/호안/시설연장/매몰및침식(④~⑪)" 계열: 기준
//      미만일 때 "그대로 적용"(=정규화한 값 자체를 배율로 씀) — road의 "노선연장" 패턴과 동일.
// 두 계열 다 "1+α×(X-1)" 모양(X=raw/기준단위)은 같되, 아래로 갈 때의 처리만 다르다.
//
// variant마다 "기준단위(base)"가 줄어든다(예: 과업대상면적 기준이 타당성조사·기본계획·기본설계는
// 20,000㎡인데 실시설계·기본및실시설계는 10,000㎡로 더 작아짐, 방파제·접안시설 연장 기준도
// 50m→10m로 줄어듦) — 같은 공식·같은 α값인데 "기준단위"만 설계가 상세해질수록 작아지는 것으로
// 이미지에서 직접 확인했다. 그래서 CODE_TABLE을 variant별로 따로 두되 "같은 개념 생성 함수"로
// 공식·α값은 재사용하고 base만 variant별로 다르게 넘긴다.
//
// "수역시설"(⑤) 하나의 코드 번호가 "항만 수역시설"(기준 1,000㎡)과 "항로준설 수역시설"(기준
// 10,000㎡) 두 가지 서로 다른 입력값에 공유돼 쓰인다(원본 표에도 둘 다 "⑤"로 찍혀 있음) — criteria
// JSON 쪽에서 세부항목이 다른 두 행에 "환산입력" 필드(수역시설/항로준설)를 추가로 달아 어느 입력을
// 쓸지 구분한다.
//
// 보정계수 축도 variant마다 다르다: 항만유형(12값, 전 variant 공통) + 지역(타당성조사·기본계획은
// 3값, 기본설계부터는 "기타도서지역" 추가 4값) + 기본계획성격(기본계획에만, 신항/기존항) +
// 공사성격·수심(기본설계부터만, 신설/재개발/보수보강 & 수심 5구간). 이 바구니는 road/railway류와
// 달리 교량·터널 같은 "없을 때 차감" 개념 자체가 없어 reduction 기능도 통째로 뺐다.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설";

const VARIANTS = ["feasibility", "basic_plan", "basic", "detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_port_criteria_${variant}`;
}

async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => d.data());
}

async function fetchWageByGrade(db) {
  const snap = await db.collection("pumsem_wage_rates").get();
  const byGrade = {};
  snap.docs.forEach((d) => {
    byGrade[d.id] = Number(d.data()[WAGE_FIELD]) || 0;
  });
  return byGrade;
}

function round2(x) { return Math.round(x * 100) / 100; }
function round3(x) { return Math.round(x * 1000) / 1000; }

// ── 환산계수 공식 두 모양 ────────────────────────────────────────────────────────────
// "면적(①②③)" 계열 — 기준 미만: 1(flat).
function thresholdFlatOne(raw, base, alpha, slope) {
  const X = (Number(raw) || 0) / base;
  if (X < 1) return 1;
  const a = alpha - slope * X;
  return round3(1 + a * (X - 1));
}
// "연장/기타면적(④~⑪)" 계열 — 기준 미만: 정규화값 그대로.
function thresholdAsIs(raw, base, alpha, slope) {
  const X = (Number(raw) || 0) / base;
  if (X < 1) return round3(X);
  const a = alpha - slope * X;
  return round3(1 + a * (X - 1));
}
// "식" 단위(③) — 기준 미만: 1, 이상: 1+(X-1)×slope(α 없이 고정 slope).
function flatFormula(raw, base, slope) {
  const X = (Number(raw) || 0) / base;
  if (X < 1) return 1;
  return round3(1 + (X - 1) * slope);
}

// ── 코드 개념 생성 함수(variant별로 base만 바꿔 재사용) ────────────────────────────────
const AREA1 = (base) => ({ kind: "areaFlatOne", field: "과업대상면적", base, alphaA: 0.4, alphaB: 0.5, slope: 0.001 });
const AREA2 = (base) => ({ kind: "areaFlatOne", field: "과업대상면적", base, alphaA: 0.3, alphaB: 0.4, slope: 0.001 });
const AREA3 = (base) => ({ kind: "flat", field: "과업대상면적", base, slope: 0.05 });
const SOFT_GROUND = (base) => ({ kind: "asIs", field: "연약지반면적", base, alpha: 0.4, slope: 0.001 });
const WATER_FACILITY = (base1, base2) => ({
  kind: "asIsDual",
  fields: { 수역시설: { field: "항만수역시설면적", base: base1 }, 항로준설: { field: "항로준설수역시설면적", base: base2 } },
  alpha: 0.8, slope: 0.003,
});
const BACK_LAND = (base) => ({ kind: "flatOne", field: "배후부지면적", base, alpha: 0.4, slope: 0.001 });
const BREAKWATER = (base) => ({ kind: "asIs", field: "방파제연장", base, alpha: 0.7, slope: 0.0002 });
const BERTH = (base) => ({ kind: "asIs", field: "접안시설연장", base, alpha: 0.9, slope: 0.003 });
const REVETMENT = (base) => ({ kind: "asIs", field: "호안연장", base, alpha: 0.5, slope: 0.001 });
const FACILITY_LEN = (base) => ({ kind: "asIs", field: "시설연장", base, alpha: 0.5, slope: 0.0002 });
const EROSION = (base) => ({ kind: "asIs", field: "매몰및침식대책시설연장", base, alpha: 0.8, slope: 0.003 });

// ── variant별 코드 테이블(이미지 직접 대조로 확정) ─────────────────────────────────────
const CODE_TABLE = {
  feasibility: { // 21번, 타당성조사 — 코드가 ①②③④⑤ 5개뿐(연약지반·수역시설·배후부지·방파제·호안·매몰침식 자체가 없음)
    1: AREA1(20000), 2: AREA2(50000), 3: AREA3(50000),
    4: BERTH(50), 5: FACILITY_LEN(100),
  },
  basic_plan: { // 22번, 기본계획 — ①~⑩
    1: AREA1(20000), 2: AREA2(50000), 3: AREA3(50000),
    4: SOFT_GROUND(10000), 5: WATER_FACILITY(1000, 10000), 6: BACK_LAND(50000),
    7: BREAKWATER(50), 8: BERTH(50), 9: REVETMENT(100), 10: FACILITY_LEN(100),
  },
  basic: { // 23번, 기본설계 — ①~⑪(매몰및침식 추가)
    1: AREA1(20000), 2: AREA2(50000), 3: AREA3(50000),
    4: SOFT_GROUND(10000), 5: WATER_FACILITY(1000, 10000), 6: BACK_LAND(50000),
    7: BREAKWATER(50), 8: BERTH(50), 9: REVETMENT(100), 10: FACILITY_LEN(100), 11: EROSION(50),
  },
  detail: { // 24번, 실시설계 — basic과 코드 구성은 같되 면적·연장 기준단위가 더 촘촘해짐
    1: AREA1(10000), 2: AREA2(50000), 3: AREA3(50000),
    4: SOFT_GROUND(10000), 5: WATER_FACILITY(1000, 10000), 6: BACK_LAND(50000),
    7: BREAKWATER(10), 8: BERTH(10), 9: REVETMENT(100), 10: FACILITY_LEN(100), 11: EROSION(10),
  },
  basic_detail: { // 25번, 기본및실시설계 — detail과 기준단위 동일(이미지 직접 대조로 확인)
    1: AREA1(10000), 2: AREA2(50000), 3: AREA3(50000),
    4: SOFT_GROUND(10000), 5: WATER_FACILITY(1000, 10000), 6: BACK_LAND(50000),
    7: BREAKWATER(10), 8: BERTH(10), 9: REVETMENT(100), 10: FACILITY_LEN(100), 11: EROSION(10),
  },
};

function resolveCode(variant, code, phase, input, row) {
  const cfg = CODE_TABLE[variant][code];
  if (!cfg) return 1;
  if (cfg.kind === "areaFlatOne") {
    const alpha = (phase === "조사" || phase === "성과품작성") ? cfg.alphaA : cfg.alphaB;
    return thresholdFlatOne(input[cfg.field], cfg.base, alpha, cfg.slope);
  }
  if (cfg.kind === "flat") {
    return flatFormula(input[cfg.field], cfg.base, cfg.slope);
  }
  if (cfg.kind === "asIs") {
    return thresholdAsIs(input[cfg.field], cfg.base, cfg.alpha, cfg.slope);
  }
  // 2026-12-19 추가: ⑥배후부지면적은 "미만 구간: 1(flat)"로 다른 asIs 항목들과 다름(원본 "22번" 폴더
  // 이미지 대조로 확인) — ①②와 같은 thresholdFlatOne을 쓰되 phase 구분 없는 단일 alpha로 호출.
  if (cfg.kind === "flatOne") {
    return thresholdFlatOne(input[cfg.field], cfg.base, cfg.alpha, cfg.slope);
  }
  if (cfg.kind === "asIsDual") {
    const sub = (row && row.환산입력 && cfg.fields[row.환산입력]) || cfg.fields.수역시설;
    return thresholdAsIs(input[sub.field], sub.base, cfg.alpha, cfg.slope);
  }
  return 1;
}

// ── 보정계수 ──────────────────────────────────────────────────────────────────────
// "항만유형 및 선박규모" — 전 variant 공통 12값(이미지 직접 대조로 확인).
const PORT_TYPE_TABLE = {
  "소형선부두": 0.2,
  "일반부두(5만톤이상)": 0.8,
  "일반부두(5만톤미만)": 0.7,
  "특수부두(컨테이너4천TEU이상)": 1.0,
  "특수부두(컨테이너4천TEU미만)": 0.9,
  "돌핀": 1.0,
  "기타특수부두(자동차,여객)": 0.7,
  "방파제": 0.7,
  "호안(침식,접속,가호안등)": 0.4,
  "기타외곽시설": 0.5,
  "준설및매립(항로준설,투기장)": 0.1,
  "배후부지": 0.3,
};
const REGION_TABLE_3 = { "동해": 1.1, "서해": 1.1, "남해": 1.0 };
const REGION_TABLE_4 = { "동해": 1.1, "서해": 1.1, "남해": 1.0, "기타도서지역(제주도제외)": 1.2 };
const BASIC_PLAN_CHAR_TABLE = { "신항": 1.0, "기존항": 0.4 };
const CONSTRUCTION_CHAR_TABLE = { "신설": 1.0, "재개발": 0.9, "보수·보강": 0.5 };
const DEPTH_TABLE = {
  "5m이하": 0.7, "5m초과~10m이하": 0.8, "10m초과~15m이하": 0.9, "15m초과~20m이하": 1.0, "20m초과": 1.1,
};

const CORR_AXES_BY_VARIANT = {
  feasibility: { 항만유형: PORT_TYPE_TABLE, 지역: REGION_TABLE_3 },
  basic_plan: { 항만유형: PORT_TYPE_TABLE, 지역: REGION_TABLE_3, 기본계획성격: BASIC_PLAN_CHAR_TABLE },
  basic: { 항만유형: PORT_TYPE_TABLE, 지역: REGION_TABLE_4, 공사성격: CONSTRUCTION_CHAR_TABLE, 수심: DEPTH_TABLE },
  detail: { 항만유형: PORT_TYPE_TABLE, 지역: REGION_TABLE_4, 공사성격: CONSTRUCTION_CHAR_TABLE, 수심: DEPTH_TABLE },
  basic_detail: { 항만유형: PORT_TYPE_TABLE, 지역: REGION_TABLE_4, 공사성격: CONSTRUCTION_CHAR_TABLE, 수심: DEPTH_TABLE },
};
// index.js의 입력 검증(assertPortInput)에서 선택지 목록을 보여주는 데 사용.
const CORR_VALUES = CORR_AXES_BY_VARIANT;

function computeCorrectionFactors(variant, input) {
  const axes = CORR_AXES_BY_VARIANT[variant];
  const out = {};
  for (const key of Object.keys(axes)) {
    out[key] = axes[key][input[key]] ?? 1.0;
  }
  return out;
}

// ── criteriaRows × input → 등급별 "최종 인원수" ─────────────────────────────────────
function computeCriteriaResult(variant, criteriaRows, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(variant, input);

  const effectiveRows = criteriaRows.filter((row) => !row.조건부 || input[`${row.조건부}적용`]);

  return effectiveRows.map((row) => {
    const baseGrades = row.grades;
    const code = row.환산계수;
    const envFactor = typeof code === "number" && code > 0 ? resolveCode(variant, code, row.phase, input, row) : 1;

    let 보정계수값 = 1;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key] && corr[key] != null) 보정계수값 *= corr[key];
    });
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2((Number(baseGrades[g]) || 0) * multiplier);
    });

    // 환산계수/보정계수값은 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      phase: row.phase,
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      환산계수: envFactor,
      보정계수: 보정계수값,
      적용배율: multiplier,
      비고: `환산계수 ${row.환산계수 || "없음"}`,
    };
  });
}

function computeLaborCost(criteriaResult, wageByGrade, periodByIndex = {}) {
  let total = 0;
  const rows = criteriaResult.map((row, idx) => {
    const isTechnical = GRADES.some((g) => row.grades[g] > 0);
    const period = periodByIndex[idx] != null ? Number(periodByIndex[idx]) : 1;
    if (!isTechnical) return { ...row, 기간: 0, 계: 0 };
    const laborSum = GRADES.reduce((acc, g) => acc + row.grades[g] * (wageByGrade[g] || 0), 0);
    const 계 = Math.round(laborSum * period * 100) / 100;
    total += 계;
    return { ...row, 기간: period, 계 };
  });
  return { rows, 직접인건비: Math.round(total) };
}

function formatArea(m2) {
  return `${Number(m2).toLocaleString("ko-KR")}㎡`;
}
function formatLengthM(m) {
  return `${Number(m).toLocaleString("ko-KR")}m`;
}

module.exports = {
  GRADES,
  VARIANTS,
  WAGE_FIELD,
  CORR_VALUES,
  CORR_AXES_BY_VARIANT,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatArea,
  formatLengthM,
};
