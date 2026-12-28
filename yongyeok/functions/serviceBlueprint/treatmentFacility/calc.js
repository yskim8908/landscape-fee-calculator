// 하수처리시설 설계 대행비 산정 — 「하수도설계 표준품셈」(2022.01 공표, 산업통상자원부)
// 제2장을 그대로 코드로 옮긴 것. variant 3종(basic/detail/basic_detail)을 공유 엔진으로 처리.
// 환산계수 코드: ①식(소수점 구간별 Q^지수), ②처리시설용량(소수점 구간별 Q^지수),
// ③회(기술협의, N^0.7), ④건(인허가지원, M^0.8 — detail/basic_detail에만 존재)

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설";
const VARIANTS = ["basic", "detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_treatment_facility_criteria_${variant}`;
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
function round4(x) {
  return Math.round(x * 10000) / 10000;
}

// 환산계수 — ①식/②처리시설용량은 Q<500/Q≥500 구간별로 지수가 다르다(①: 0.65/0.35, ②: 0.95/0.48).
function resolveFactor(code, input) {
  const Q = Math.max(0, Number(input.총시설용량) || 0);
  const N = Math.max(0, Number(input.기술협의횟수) || 0);
  const M = Math.max(0, Number(input.인허가지원건수) || 0);
  switch (code) {
    case 1:
      return round4(Math.pow(Q / 500, Q < 500 ? 0.65 : 0.35));
    case 2:
      return round4(Math.pow(Q / 500, Q < 500 ? 0.95 : 0.48));
    case 3:
      return round4(Math.pow(N, 0.7));
    case 4:
      return round4(Math.pow(M, 0.8));
    default:
      return 1;
  }
}

// 보정계수 — ㉮공사성격/㉯시설위치특성/㉰지역특성/㉱운영특성/㉲처리특성은 사용자가 선택,
// ㉳처리시설수는 1+0.1×(M-1) 공식으로 통합발주 시설수에 따라 자동 산출.
const CORR_VALUES = {
  공사성격: { 신설: 1.0, 증설: 1.2, 재건설: 1.4 },
  시설위치특성: { 지상: 1.0, 지하: 1.3 },
  지역특성: { 내륙: 1.0, 도서: 1.3, 특별지역: 1.5 },
  운영특성: { 위탁: 1.0, 중심: 1.2 },
  처리특성: { 고도처리: 1.0, 총인처리: 1.2 },
};

function computeCorrectionFactors(input) {
  const out = {};
  for (const key of Object.keys(CORR_VALUES)) {
    out[key] = round2(CORR_VALUES[key][input[key]] ?? 1.0);
  }
  const 처리시설수 = Math.max(1, Number(input.통합발주처리시설수) || 1);
  out.처리시설수 = round2(1 + 0.1 * (처리시설수 - 1));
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
    보정계수값 = round4(보정계수값);
    const multiplier = round4(envFactor * 보정계수값);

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
  WAGE_FIELD,
  VARIANTS,
  CORR_VALUES,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatCapacity,
};
