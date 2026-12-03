// 교통영향평가 대행비 산정 — 환경영향평가와 달리 환산계수가 업무항목마다 다른 게 아니라,
// "총 소요인력 = S(기준표 인·일수) × α × β"처럼 α·β가 사업 전체에 공통으로 걸리는 단일 배율이다.
// (도시교통정비 촉진법 시행령 제5조 별표 "기술업무 소요인력 산정기준" 1:1 대응)
// α = (X/Y)^(2/5) — X: 이번 사업 규모, Y: 교통영향평가 대상이 되는 법정 최소 규모(건축물 용도별로 다름)
// β = 사업유형 가중치 × 지역 가중치 × 약식여부 가중치
// 데이터(품셈 기준표·대상규모 임계값)는 환경영향평가와 같은 방식으로 Firestore 컬렉션에서 받는다.
// 노임단가는 pumsem_wage_rates를 그대로 쓰되, 이 품셈 표에만 있는 "보조" 등급은 공식 노임단가
// 고시에 해당 등급이 없어 "고급숙련기술자" 단가로 대체하기로 함(2026-11-16 사용자 결정).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자", "보조"];
const WAGE_FIELD = "건설"; // 교통영향평가는 엔지니어링기술 분야 분류상 전용 컬럼이 없어 "건설"로 봄(2026-11-16 결정)
const BOJO_WAGE_PROXY_GRADE = "고급숙련기술자";

// MVP 범위: "건축물(단일용도)" 사업만 지원 — 개발사업/도로/철도 등은 X·Y 단위(면적 vs 거리 vs 처리량)가
// 달라 추후 별도 작업으로 확장한다(2026-11-16 스코프 결정).
async function fetchCriteriaRows(db) {
  const snap = await db.collection("pumsem_traffic_criteria").orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    return {
      업무구분: data.업무구분,
      세부항목: data.세부항목,
      grades: data.grades || {},
      선택: !!data.선택, // true면 "필요시 적용" 항목 — 기본은 미포함, 사용자가 선택해야 반영
    };
  });
}

// 문서 ID는 Firestore 경로 제약 때문에 "/"를 "·"로 바꿔 저장했으므로, 조회 키는 원래 용도명이
// 담긴 "용도명" 필드를 쓴다(문서 ID가 아님) — "의원/한의원"처럼 "/"가 들어간 이름도 그대로 조회 가능.
async function fetchThresholds(db) {
  const snap = await db.collection("pumsem_traffic_thresholds").get();
  const byUsage = {};
  snap.docs.forEach((d) => {
    const data = d.data();
    byUsage[data.용도명 || d.id] = data;
  });
  return byUsage;
}

async function fetchWageByGrade(db) {
  const snap = await db.collection("pumsem_wage_rates").get();
  const byGrade = {};
  snap.docs.forEach((d) => {
    byGrade[d.id] = Number(d.data()[WAGE_FIELD]) || 0;
  });
  const byTrafficGrade = {};
  for (const g of GRADES) {
    byTrafficGrade[g] = g === "보조" ? byGrade[BOJO_WAGE_PROXY_GRADE] || 0 : byGrade[g] || 0;
  }
  return byTrafficGrade;
}

function round3(x) {
  return Math.round(x * 1000) / 1000;
}

function round2(x) {
  return Math.round(x * 100) / 100;
}

// α = (X/Y)^(2/5)
function computeAlpha(사업규모, 임계값) {
  const X = Number(사업규모) || 0;
  const Y = Number(임계값) || 0;
  if (Y <= 0) return 0;
  return round3(Math.pow(X / Y, 2 / 5));
}

/**
 * region: "도시교통정비지역" | "교통권역"
 * 약식: boolean (약식 교통영향평가 여부)
 * 사업유형가중치: 건축물=1.0 고정(MVP 범위가 건축물뿐이라 다른 유형 가중치는 미지원)
 */
function computeBeta({ region, 약식 }) {
  const factor사업유형 = 1.0; // 건축물
  const factor지역 = region === "교통권역" ? 0.7 : 1.0;
  const factor약식 = 약식 ? 0.7 : 1.0;
  return round3(factor사업유형 * factor지역 * factor약식);
}

// 모든 업무항목에 동일한 α×β를 곱한다(환경영향평가처럼 항목별로 환산계수가 다르지 않음).
// optionalFlags: { [세부항목]: boolean } — "선택" 항목을 포함할지 여부, 기본 false(미포함).
function computeCriteriaResult(criteriaRows, alphaBeta, optionalFlags = {}) {
  return criteriaRows.map((row) => {
    if (row.선택 && !optionalFlags[row.세부항목]) {
      const zeroGrades = {};
      GRADES.forEach((g) => (zeroGrades[g] = 0));
      return { 업무구분: row.업무구분, 세부항목: row.세부항목, grades: zeroGrades, 포함: false };
    }
    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(row.grades[g]) || 0;
      grades[g] = round2(base * alphaBeta);
    });
    return { 업무구분: row.업무구분, 세부항목: row.세부항목, grades, 포함: true };
  });
}

// criteriaResult 각 행 × 노임단가 × 기간(기본 1일) → 직접인건비 합계. (환경영향평가와 동일 패턴)
function computeLaborCost(criteriaResult, wageByGrade, periodByIndex = {}) {
  let total = 0;
  const rows = criteriaResult.map((row, idx) => {
    if (!row.포함) return { ...row, 기간: 0, 계: 0 };
    const period = periodByIndex[idx] != null ? Number(periodByIndex[idx]) : 1;
    const laborSum = GRADES.reduce((acc, g) => acc + row.grades[g] * (wageByGrade[g] || 0), 0);
    const 계 = Math.round(laborSum * period * 100) / 100;
    total += 계;
    return { ...row, 기간: period, 계 };
  });
  return { rows, 직접인건비: Math.round(total) };
}

module.exports = {
  GRADES,
  WAGE_FIELD,
  fetchCriteriaRows,
  fetchThresholds,
  fetchWageByGrade,
  computeAlpha,
  computeBeta,
  computeCriteriaResult,
  computeLaborCost,
};
