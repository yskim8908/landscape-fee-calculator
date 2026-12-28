// 하수관로 설계 대행비 산정 — 「하수도설계 표준품셈」(2022.01 공표, 산업통상자원부)
// 제3장을 그대로 코드로 옮긴 것. variant 3종(basic/detail/basic_detail)을 공유 엔진으로 처리.
// 환산계수 코드: ①식(소수점 구간별 L^지수), ②관로연장(소수점 구간별 L^지수),
// ③중계펌프장용량((Q/10000)^0.4), ④회(기술협의, N^0.7), ⑤건(인허가지원, M^0.8 — detail/basic_detail에만 존재)

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설";
const VARIANTS = ["basic", "detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_sewer_pipe_criteria_${variant}`;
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

// 환산계수 — ①식/②관로연장은 L<10/L≥10 구간별로 지수가 다르다(①: 0.7/0.6, ②: 0.9/0.85).
function resolveFactor(code, input) {
  const L = Math.max(0, Number(input.관로연장) || 0);
  const Q = Math.max(0, Number(input.중계펌프장용량) || 0);
  const N = Math.max(0, Number(input.기술협의횟수) || 0);
  const M = Math.max(0, Number(input.인허가지원건수) || 0);
  switch (code) {
    case 1:
      return round4(Math.pow(L / 10, L < 10 ? 0.7 : 0.6));
    case 2:
      return round4(Math.pow(L / 10, L < 10 ? 0.9 : 0.85));
    case 3:
      return round4(Math.pow(Q / 10000, 0.4));
    case 4:
      return round4(Math.pow(N, 0.7));
    case 5:
      return round4(Math.pow(M, 0.8));
    default:
      return 1;
  }
}

// 보정계수 — ㉮관직경(복합계수는 대표관직경 1개 선택으로 단순화)/㉯배제방식/㉰지역특성, 전부 사용자 선택.
const CORR_VALUES = {
  관직경: { 소구경: 1.0, 중구경: 1.25, 대구경: 1.6, 사각형거: 2.2 },
  배제방식: { 분류식: 1.0, 합류식: 1.1 },
  지역특성: { 내륙: 1.0, 도서: 1.3 },
};

function computeCorrectionFactors(input) {
  const out = {};
  for (const key of Object.keys(CORR_VALUES)) {
    out[key] = round2(CORR_VALUES[key][input[key]] ?? 1.0);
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

function formatLength(value) {
  return `${Number(value).toLocaleString("ko-KR")}km`;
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
  formatLength,
};
