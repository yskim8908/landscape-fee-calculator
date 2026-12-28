// 블록시스템 구축 기본계획 대행비 산정 — 「상수도관망 관리 표준품셈」(2023.01 공표,
// 산업통상자원부) 제6장을 그대로 코드로 옮긴 것. variant 없음. 환산계수 코드가 ①~⑮(15개)인데,
// ⑮(소블록개소수^0.7)는 "3. 블록시스템 구축 기본계획 수립" 대분류 전체 11개 항목이 전부 공유한다
// (원문 자체가 그렇게 돼 있음 — 계획수립 단계는 전부 같은 소블록 규모 척도로 산정).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자", "중급숙련기술자"];
const WAGE_FIELD = "건설";

function collectionName() {
  return "pumsem_block_system_planning_criteria";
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

// 환산계수 — ①⑮는 소블록개소수의 거듭제곱(0.9 / 0.7), 나머지는 전부 해당 수량 그대로(선형).
function resolveFactor(code, input) {
  const num = (v) => Math.max(0, Number(v) || 0);
  switch (code) {
    case 1: return round4(Math.pow(num(input.소블록개소수), 0.9));
    case 2: return round4(num(input.현황조사연장));
    case 3: return round4(num(input.관로탐사연장));
    case 4: return round4(num(input.관로조사연장));
    case 5: return round4(num(input.소블록개소수));
    case 6: return round4(num(input.밸브개소수));
    case 7: return round4(num(input.소블록개소수));
    case 8: return round4(num(input.구간개소수));
    case 9: return round4(num(input.관리블록개소수));
    case 10: return round4(num(input.유량분석횟수));
    case 11: return round4(num(input.유량측정횟수));
    case 12: return round4(num(input.수압측정횟수));
    case 13: return round4(num(input.급수패턴측정개소수));
    case 14: return round4(num(input.급수전개소수));
    case 15: return round4(Math.pow(num(input.소블록개소수), 0.7));
    default: return 1;
  }
}

// 보정계수 — 복잡도/밀집도는 "단위연장당 계량기수"로 자동 산출(상수도관망도작성·누수탐사와 동일
// 공식), 사업성격은 블록시스템 구축/운영 현황에 따라 사용자가 직접 선택한다.
function computeCorrectionFactors(input) {
  const 계량기수 = Math.max(0, Number(input.대상구간계량기수) || 0);
  const 연장 = Math.max(0.0001, Number(input.현황조사연장) || 0.0001);
  const N = 계량기수 / 연장;
  const 복잡도 = N < 25 ? 0.9 : N < 55 ? 1.0 : 1.1;
  const 밀집도 = N >= 55 ? 0.9 : N >= 25 ? 1.0 : 1.1;
  const 사업성격표 = { 구축운영: 0.3, 구축미운영: 0.5, 미구축: 1.0 };
  const 사업성격 = 사업성격표[input.사업성격] ?? 1.0;
  return { 복잡도: round2(복잡도), 밀집도: round2(밀집도), 사업성격: round2(사업성격), 단위연장당계량기수: round2(N) };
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
