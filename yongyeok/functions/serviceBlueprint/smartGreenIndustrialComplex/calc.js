// 스마트그린산업단지 기본계획 대행비 산정 — 「스마트그린산업단지 기본계획 표준품셈」(2025.01 공표,
// 산업통상자원부)을 그대로 코드로 옮긴 것. variant 없음(품셈 원문이 "제2장 스마트그린산업단지
// 기본계획" 한 장(章)만 다루고, 목차상 그 외 장 구분이 없어 소분류 1개로 확정 — 2026-12-25 목차
// 검토로 확인).
//
// GRADES는 기술사/특급기술자/고급기술자/중급기술자/초급기술자 5등급으로 다른 "건설엔지니어링
// 대가 등에 관한 기준" 계열(road/dam/ruralMaintenance 등)과 동일한 명칭·순서.
//
// 이 바구니의 특징:
// - 환산계수가 품목마다 ①/② 단 2가지뿐이다(다른 바구니 대비 매우 단순). ①은 대상면적(계획면적)의
//   단일 거듭제곱식, ②는 "식" 단위(6.기술협의 3개 품목)에 고정 적용되는 1.0.
// - 품셈 원문(제1-6절, 7~8페이지)에 "보정계수" 항목 자체가 없다(마.환산계수 표에 ①②만 있고
//   보정계수 표가 없음) — dam/pipecleaning류와 달리 보정계수 축이 0개인 바구니. 확인 필요: 사용자가
//   원문과 대조해 정말 보정계수가 없는 품셈인지 재확인 요망(2026-12-25, 바구니빌더 1차 추정).
// - 조건부로 통째로 빠지는 품목이 없다(이전지구 조건부가 있던 ruralMaintenance와 다름) —
//   filterApplicableRows가 필요 없어 postEnvironmentalMonitoring처럼 생략했다.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];

// 노임단가 분야 컬럼 — 이 품셈 자체에는 전용 분야 컬럼이 없어(정보통신 계열) 사용자 지시로
// "건설"로 확정(2026-12-25).
const WAGE_FIELD = "건설";

function collectionName() {
  return "pumsem_smart_green_industrial_complex_criteria";
}

async function fetchCriteriaRows(db) {
  const snap = await db.collection(collectionName()).orderBy("order").get();
  return snap.docs.map((d) => d.data()); // 문서 통째로 반환(화이트리스트 금지, 2026-12-19 전수 통일 규칙)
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

// 환산계수 ①=대상면적 거듭제곱식 (A/2,000,000)^0.25, A=계획면적(㎡). ②=기술협의(식 단위) 고정 1.0.
// input: { 계획면적 }
function resolveFactor(code, input) {
  const A = Math.max(0, Number(input.계획면적) || 0);
  switch (code) {
    case 1:
      return round3(Math.pow(A / 2000000, 0.25));
    case 2:
      return 1.0;
    default:
      return 1.0;
  }
}

// 이 품셈은 보정계수 축이 없어(원문에 보정계수 표 자체가 없음) 환산계수만으로 적용배율이 결정된다.
function computeCriteriaResult(criteriaRows, input) {
  return criteriaRows.map((row) => {
    const code = Number(row.환산계수) || 0;
    const multiplier = resolveFactor(code, input);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2((Number(row.grades[g]) || 0) * multiplier);
    });

    // 이 바구니는 보정계수 개념이 없다(환산계수만 적용) — "5.투입인원수 산정" 탭 칸 분리용으로
    // 보정계수는 1(적용 없음)로 고정(2026-12-27 추가).
    return {
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      환산계수: multiplier,
      보정계수: 1,
      적용배율: multiplier,
      비고: `환산계수${row.환산계수 || "없음"}`,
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

module.exports = {
  GRADES,
  WAGE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  resolveFactor,
  computeCriteriaResult,
  computeLaborCost,
};
