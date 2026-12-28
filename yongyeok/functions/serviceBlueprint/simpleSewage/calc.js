// 간이공공하수처리시설(기본설계/실시설계/기본및실시설계) 대행비 산정 — 「간이공공하수처리시설
// 설계 표준품셈」(2026년 공표, 산업통상부) 제2장을 그대로 코드로 옮긴 것. 3개 variant:
// basic(기본설계)/detail(실시설계)/basic_detail(기본및실시설계). road/waterworks와 달리 이
// 표준품셈은 "건설엔지니어링 대가 등에 관한 기준" [별표1]이 아니라 별도 고시 문서라 노임단가
// 분야만 기존 "건설" 컬럼을 그대로 재사용한다(전용 컬럼이 없는 건 교통·관로세척·도로실시와 동일 사유).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설";

const VARIANTS = ["basic", "detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_simple_sewage_criteria_${variant}`;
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

function round2(x) {
  return Math.round(x * 100) / 100;
}
function round3(x) {
  return Math.round(x * 1000) / 1000;
}

// 환산계수 — 원문 "마. 환산계수 및 보정계수"표 그대로.
//   ① 식 = (Q/50,000)^0.15
//   ② 처리시설용량 = Q<50,000이면 (Q/50,000)^0.4, Q≥50,000이면 (Q/50,000)^0.5
//   ③ 건(기타 인허가 지원) = Nc^0.8  (detail/basic_detail에만 있음)
function resolveFactor(code, input) {
  const Q = Math.max(0, Number(input.시설용량) || 0);
  switch (code) {
    case 1:
      return round3(Math.pow(Q / 50000, 0.15));
    case 2:
      return round3(Math.pow(Q / 50000, Q < 50000 ? 0.4 : 0.5));
    case 3: {
      const Nc = Math.max(0, Number(input.기타인허가지원건수) || 0);
      return round3(Math.pow(Nc, 0.8));
    }
    default:
      return 1;
  }
}

// 보정계수 — 3단계 전부 동일한 표(공사성격/시설위치특성/처리특성).
const CORR_VALUES = {
  공사성격: { 신설: 1.0, 증설: 1.1 },
  시설위치특성: { 지상: 1.0, 지하: 1.4 },
  처리특성: { 기본처리: 1.0, 복합처리: 1.2 },
};

function computeCorrectionFactors(input) {
  const out = {};
  for (const key of Object.keys(CORR_VALUES)) {
    const table = CORR_VALUES[key];
    out[key] = table[input[key]] ?? 1.0;
  }
  return out;
}

function computeCriteriaResult(criteriaRows, variant, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(input);

  return criteriaRows.map((row) => {
    const code = Number(row.환산계수) || 0;
    const envFactor = resolveFactor(code, input);

    let 보정계수값 = 1;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key]) 보정계수값 *= corr[key];
    });
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(row.grades[g]) || 0;
      grades[g] = round2(base * multiplier);
    });

    // 환산계수/보정계수값은 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      phase: row.phase,
      업무구분: row.업무구분,
      단위: row.단위,
      grades,
      환산계수: envFactor,
      보정계수: 보정계수값,
      적용배율: multiplier,
      비고: "",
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

function formatCapacity(value) {
  return `${Number(value).toLocaleString("ko-KR")}㎥/일`;
}

module.exports = {
  GRADES,
  VARIANTS,
  WAGE_FIELD,
  CORR_VALUES,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatCapacity,
};
