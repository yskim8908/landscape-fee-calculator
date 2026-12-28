// 상수도관망의 세척 대행비 산정 — "상수도관망 관리" 품셈집 제2장(환경부고시 상수도관망시설
// 유지관리업무 세부기준 제2조 제2항의 "관세척" 정의를 인용) 1:1 대응. 환경영향평가·교통영향평가와
// 달리 ① 환산계수가 항목마다 2종류(300m 단위 vs 식 단위)로 갈리고, ② "보정계수"가 세척연장이
// 아니라 관경(管徑)·적용공법(플러싱/피그·맥동류세척/기타공법)이라는 별도 축으로 더 붙는다는 점이
// 다르다 — 사용자가 원본 품셈표(투입인원수 산정기준)를 보고 셀 단위로 직접 확인해준 값을
// 그대로 포팅함(2026-11-23).

const GRADES = ["고급기술자", "중급기술자", "초급기술자", "중급숙련기술자", "초급숙련기술자"];
// 교통영향평가의 "건설" 필드 선택과 동일한 사유 — 상수도관망 세척 전용 분야 컬럼이
// 노임단가 고시에 없어서 "건설"로 지정(2026-11-23, 잠정 — 틀리면 이 한 줄만 고치면 됨).
const WAGE_FIELD = "건설";

// ㉯㉰㉱ — 적용공법 3종은 서로 배타적인 선택지(프로젝트당 하나만 고름).
const METHOD_FACTOR = { 플러싱: 0.3, 피그및맥동류세척: 0.4, 기타공법: 1.0 };
const METHODS = Object.keys(METHOD_FACTOR);

async function fetchCriteriaRows(db) {
  const snap = await db.collection("pumsem_pipecleaning_criteria").orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    // 2026-12-19: 필드를 하나하나 골라 담다가 "정의"를 빠뜨렸던 버그 이후, 문서 전체를
    // 먼저 펼쳐 담고(앞으로 생길 필드도 자동 포함) 타입 변환이 필요한 것만 덮어쓰는 방식으로 변경.
    return {
      ...data,
      단위: data.단위 || "",
      grades: data.grades || {},
      환산계수: Number(data.환산계수) || 1, // 1=300m 단위(L/300), 2=식 단위((L/300)^0.7)
      보정관경: !!data.보정관경,
      보정플러싱: !!data.보정플러싱,
      보정피그맥동류: !!data.보정피그맥동류,
      보정기타공법: !!data.보정기타공법,
      설명: data.설명 || "",
    };
  });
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

// 환산계수: L=세척연장(m), 100m 이하인 경우 100m 적용.
// rule 1(①) = L/300, rule 2(②) = (L/300)^0.7
function computeAlpha(rule, length) {
  const L = Math.max(Number(length) || 0, 100);
  const base = L / 300;
  if (rule === 2) return round3(Math.pow(base, 0.7));
  return round3(base);
}

// 관경 보정(㉮): D<=300 → 1.0, 300<D<=600 → 1.2, D>600 → 1.3
function diameterFactor(diameter) {
  const D = Number(diameter) || 0;
  if (D <= 300) return 1.0;
  if (D <= 600) return 1.2;
  return 1.3;
}

/**
 * length: 세척연장(m), diameter: 관경(mm), method: "플러싱"|"피그및맥동류세척"|"기타공법"
 * 행마다 적용 여부가 다른 보정이라, 그 행이 해당 보정 플래그를 갖고 있을 때만 곱한다
 * (예: 5.1 준비작업은 플러싱일 때만 보정되고, 피그·맥동류/기타공법일 땐 보정 없음=그대로).
 */
function computeCriteriaResult(criteriaRows, length, diameter, method) {
  if (!METHODS.includes(method)) {
    throw new Error(`알 수 없는 적용공법입니다: ${method}`);
  }
  const D = diameterFactor(diameter);
  const methodFactor = METHOD_FACTOR[method];

  return criteriaRows.map((row) => {
    const a = computeAlpha(row.환산계수, length);
    let 보정계수 = 1;
    if (row.보정관경) 보정계수 *= D;
    if (method === "플러싱" && row.보정플러싱) 보정계수 *= methodFactor;
    else if (method === "피그및맥동류세척" && row.보정피그맥동류) 보정계수 *= methodFactor;
    else if (method === "기타공법" && row.보정기타공법) 보정계수 *= methodFactor;
    보정계수 = Math.round(보정계수 * 1e6) / 1e6;
    const grades = {};
    for (const g of GRADES) {
      const base = Number(row.grades[g]) || 0;
      if (base <= 0) {
        grades[g] = 0;
        continue;
      }
      grades[g] = round2(base * a * 보정계수);
    }
    // α는 기존 호환용, 환산계수/보정계수는 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가).
    return { 업무구분: row.업무구분, 세부항목: row.세부항목, 단위: row.단위, grades, α: a, 환산계수: a, 보정계수 };
  });
}

// criteriaResult 각 행 × 노임단가 × 기간(기본 1일) → 직접인건비 합계. (환경·교통과 동일 패턴)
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

function formatLength(length) {
  return `${Number(length).toLocaleString("ko-KR")}m`;
}

module.exports = {
  GRADES,
  WAGE_FIELD,
  METHODS,
  METHOD_FACTOR,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeAlpha,
  diameterFactor,
  computeCriteriaResult,
  computeLaborCost,
  formatLength,
};
