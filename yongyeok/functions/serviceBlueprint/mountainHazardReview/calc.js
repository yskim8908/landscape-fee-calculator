// 산지관리(재해위험성 검토) 대행비 산정 — 「산지관리 표준품셈」(2025.01 공표, 산업통상자원부)
// 제2장 재해위험성 검토를 그대로 코드로 옮긴 것. variant 없음, 가장 작은 바구니(품목 6개).
// GRADES는 특급/고급/중급/초급 4등급뿐 — 기술사가 없다(원문 표 자체에 기술사 컬럼이 없음,
// 재해위험성 검토가 산지전용허가 660㎡~5천㎡ 미만 소규모 건에 적용되는 업무라 그런 것으로 추정).
// 노임단가 분야는 "기타"(농림분야는 노임단가 공표표의 "기타" 컬럼에 포함, 2026-12-25 사용자 확인).
//
// 보정계수 "㉮조사수준"은 곱셈이 아니라 조건 분기다(2026-12-26, 사용자 지적으로 수정) —
// 원문 들여쓰기 구조를 보면 "사면안정해석·토석류시뮬레이션" 두 줄은 "실태조사 수행 시, 1.0"
// 밑에 딸린 하위조건이지, 독립된 두 번째 배율이 아니다. 즉:
//   실태조사 미수행 → 0.7로 끝(사면안정해석·토석류시뮬레이션 조건은 아예 안 봄)
//   실태조사 수행 → 1.0을 기본값으로, 사면안정해석+토석류시뮬레이션 둘 다 미실시면 0.9,
//                   둘 다 실시면 1.1로 그 1.0을 대체(하나만 실시하는 경우는 원문에 숫자가
//                   없어 기본값 1.0 유지 — 여전히 확인 필요한 지점).
// 이전엔 0.7×0.9처럼 두 조건을 곱해서 원문에 없는 숫자(0.63)를 만들어내고 있었다.
// 4.1(재해위험성 검토의견서 작성)에만 적용되고 나머지 품목엔 보정계수가 없다.

const GRADES = ["특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "기타"; // 농림분야 — 노임단가 공표표에서 "농림"은 "기타" 컬럼에 포함됨(2026-12-25 사용자 확인)

function collectionName() {
  return "pumsem_mountain_hazard_review_criteria";
}

async function fetchCriteriaRows(db) {
  const snap = await db.collection(collectionName()).orderBy("order").get();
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

// input: { 기초조사개소수, 실태조사개소수, 사면안정해석개소수, 토석류시뮬레이션개소수 }
function resolveFactor(code, input) {
  switch (code) {
    case 1:
      return 1;
    case 2:
      return round3(Math.max(0, Number(input.기초조사개소수) || 0));
    case 3:
      return round3(Math.max(0, Number(input.실태조사개소수) || 0));
    case 4:
      return round3(Math.max(0, Number(input.사면안정해석개소수) || 0));
    case 5:
      return round3(Math.max(0, Number(input.토석류시뮬레이션개소수) || 0));
    default:
      return 1;
  }
}

function surveyLevelCorrection(input) {
  const 실태조사수행 = (Number(input.실태조사개소수) || 0) > 0;
  if (!실태조사수행) return 0.7; // 미수행이면 여기서 끝 — 아래 하위조건은 보지 않는다.

  const 사면안정해석수행 = (Number(input.사면안정해석개소수) || 0) > 0;
  const 토석류시뮬레이션수행 = (Number(input.토석류시뮬레이션개소수) || 0) > 0;
  if (사면안정해석수행 && 토석류시뮬레이션수행) return 1.1;
  if (!사면안정해석수행 && !토석류시뮬레이션수행) return 0.9;
  return 1.0; // 하나만 실시 — 원문에 숫자 없어 기본값(실태조사 수행 시의 1.0) 유지
}

// 개소수 기반 품목(2.1/3.1/3.2/3.3)은 해당 개소수가 0이면 "그 작업 자체를 안 한 것"이므로
// 줄 자체를 뺀다(숫자만 0으로 두지 않음) — 1.1/4.1처럼 "식" 단위(환산계수 항상 1)인 품목은
// 절대 걸러지지 않는다(2026-12-25, 사용자 지시로 62번 "이전지구" 조건부 품목과 같은 원칙 적용).
//
// 중요 — index.js에서 이 함수(또는 computeCriteriaResult)가 리턴한 배열만 계속 재사용할 것.
// 원본(필터 전, 6개) criteriaRows와 필터링된 결과를 따로 들고 있으면 "labor.rows[i] ↔
// criteriaRows[i]" 자리 번호 매칭이 밀려서 엉뚱한 품목끼리 짝지어진다(다른 바구니들의 기존
// "정의 필드 전달" 패턴이 이 실수에 취약하다 — ruralMaintenance/calc.js와 동일한 원칙).
function filterApplicableRows(criteriaRows, input) {
  return criteriaRows.filter((row) => {
    const code = Number(row.환산계수) || 0;
    return resolveFactor(code, input) > 0;
  });
}

function computeCriteriaResult(criteriaRows, input) {
  const corr = surveyLevelCorrection(input);
  const rows = filterApplicableRows(criteriaRows, input);
  return rows.map((row) => {
    const code = Number(row.환산계수) || 0;
    const 환산계수값 = resolveFactor(code, input);
    // "보정계수"는 row.보정조사수준(4.1 품목에만 해당)이 아니면 적용 안 된 것 — 1로 둔다
    // ("5.투입인원수 산정" 탭에 칸을 분리해 보여주려고 2026-12-27에 추가, 빈칸이면 곱셈
    // 수식이 0이 돼버리니 "적용 없음=1"로 표시).
    const 보정계수값 = row.보정조사수준 ? corr : 1;
    const multiplier = round3(환산계수값 * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2((Number(row.grades[g]) || 0) * multiplier);
    });

    return {
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      환산계수: 환산계수값,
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

module.exports = {
  GRADES,
  WAGE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  filterApplicableRows,
  surveyLevelCorrection,
  computeCriteriaResult,
  computeLaborCost,
};
