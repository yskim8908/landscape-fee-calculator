// 상수도관망시설의 점검·정비 대행비 산정 — 「상수도관망 관리 표준품셈」(2023.01 공표,
// 산업통상자원부) 제4장을 그대로 코드로 옮긴 것. variant 없음. 이 바구니는 다른 바구니와 달리
// 보정계수가 전혀 없다(원문 "마.환산계수 및 보정계수"표 자체에 보정계수 열이 없음) — 환산계수
// ①~⑳ 전부 해당 시설물의 "개소수" 또는 "연장(km)"을 그대로 쓰는 선형(지수 없는) 식이다.
// GRADES도 다른 바구니와 달리 4등급뿐(기술사/특급기술자/고급기술자 없음 — 점검·정비는
// 전문기술인력이 아니라 중급기술자 이하가 수행하는 현장성 업무이기 때문, 품셈 원문 표 그대로).

const GRADES = ["중급기술자", "초급기술자", "중급숙련기술자", "초급숙련기술자"];
const WAGE_FIELD = "건설";

function collectionName() {
  return "pumsem_valve_inspection_criteria";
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
function round5(x) {
  return Math.round(x * 100000) / 100000;
}

const CODE_FIELD = {
  1: "관로연장", 2: "가압시설개소수",
  3: "제수밸브실_200이하", 4: "제수밸브실_350이하", 5: "제수밸브실_400_700",
  6: "제수밸브실_800_1600", 7: "제수밸브실_1650이상",
  8: "밸브보호통원형밸브실개소수", 9: "공기밸브실개소수", 10: "이토밸브실개소수",
  11: "신축관실_700이하", 12: "신축관실_800_1600", 13: "신축관실_1650이상",
  14: "안전감압밸브실개소수",
  15: "분해제수밸브_350이하", 16: "분해제수밸브_400_700", 17: "분해제수밸브_800_1600", 18: "분해제수밸브_1650이상",
  19: "분해공기밸브개소수",
};

// 환산계수 — ①~⑲는 전부 해당 수량 그대로(선형), ⑳(성과품 작성)만 고정 1.0.
function resolveFactor(code, input) {
  if (code === 20) return 1;
  const field = CODE_FIELD[code];
  return round5(Math.max(0, Number(input[field]) || 0));
}

function computeCriteriaResult(criteriaRows, input) {
  return criteriaRows.map((row) => {
    const code = Number(row.환산계수) || 0;
    const multiplier = resolveFactor(code, input);

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(row.grades[g]) || 0;
      grades[g] = round2(base * multiplier);
    });

    // 이 바구니는 보정계수 개념이 없다(환산계수만 적용) — "5.투입인원수 산정" 탭 칸 분리용으로
    // 보정계수는 1(적용 없음)로 고정(2026-12-27 추가).
    return {
      phase: row.phase,
      업무구분: row.업무구분,
      단위: row.단위,
      grades,
      환산계수: multiplier,
      보정계수: 1,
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
  CODE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCriteriaResult,
  computeLaborCost,
};
