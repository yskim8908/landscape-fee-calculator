// 상수도관망의 누수탐사 대행비 산정 — 「상수도관망 관리 표준품셈」(2023.01 공표, 산업통상자원부)
// 제3장을 그대로 코드로 옮긴 것. variant 없음(단일 바구니). 노임단가는 기존 "건설" 컬럼 재사용
// (전용 컬럼이 없는 건 다른 바구니와 동일 사유).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자", "중급숙련기술자"];
const WAGE_FIELD = "건설";

function collectionName() {
  return "pumsem_leak_detection_criteria";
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
function round4(x) {
  return Math.round(x * 10000) / 10000;
}

// 환산계수 — 원문 "마. 환산계수 및 보정계수"표 그대로(①~⑲, 소수점 넷째 자리에서 반올림).
// ①⑦⑧⑨⑩은 전부 "대상 소블록 개소수"가 입력값이나, ①만 0.9제곱(체감), ⑦⑧⑨⑩은 그대로 선형,
// ⑲(성과보고서)는 같은 소블록 개소수의 0.3제곱이다 — 품셈 원문이 코드별로 지수를 다르게 뒀다.
function resolveFactor(code, input) {
  const num = (v) => Math.max(0, Number(v) || 0);
  switch (code) {
    case 1: return round4(Math.pow(num(input.소블록개소수), 0.9));
    case 2: return round4(num(input.현황조사연장));
    case 3: return round4(num(input.유량측정횟수));
    case 4: return round4(num(input.유량분석횟수));
    case 5: return round4(num(input.수압측정횟수));
    case 6: return round4(num(input.수압분석횟수));
    case 7: return round4(num(input.소블록개소수));
    case 8: return round4(num(input.소블록개소수));
    case 9: return round4(num(input.소블록개소수));
    case 10: return round4(num(input.소블록개소수));
    case 11: return round4(num(input.하수관로연장));
    case 12: return round4(num(input.급수전개소수));
    case 13: return round4(num(input.관로연장));
    case 14: return round4(num(input.관로조사연장));
    case 15: return round4(num(input.관로탐사연장));
    case 16: return round4(num(input.누수확인조사건수));
    case 17: return round4(num(input.누수복구입회건수));
    case 18: return round4(num(input.누수민원대응건수));
    case 19: return round4(Math.pow(num(input.소블록개소수), 0.3));
    default: return 1;
  }
}

// 보정계수 — 복잡도/밀집도 둘 다 "단위연장당 계량기수"(N = 대상구간 계량기수 ÷ 대상지역
// 현황조사 관로연장)로 자동 산출되는 값이라, 사용자가 직접 고르는 선택지가 아니다.
function computeCorrectionFactors(input) {
  const 계량기수 = Math.max(0, Number(input.대상구간계량기수) || 0);
  const 연장 = Math.max(0.0001, Number(input.현황조사연장) || 0.0001);
  const N = 계량기수 / 연장;
  const 복잡도 = N < 25 ? 0.9 : N < 55 ? 1.0 : 1.1;
  const 밀집도 = N >= 55 ? 0.9 : N >= 25 ? 1.0 : 1.1;
  return { 복잡도: round2(복잡도), 밀집도: round2(밀집도), 단위연장당계량기수: round2(N) };
}

function computeCriteriaResult(criteriaRows, input) {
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

module.exports = {
  GRADES,
  WAGE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
};
