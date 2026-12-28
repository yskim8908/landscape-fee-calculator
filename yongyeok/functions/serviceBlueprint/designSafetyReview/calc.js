// 설계의 안전성 검토(DFS, Design For Safety) 대행비 산정 — 건설기술 진흥법 제62조제18항 및
// 동법 시행령 제75조의2 근거 품셈. 토목분야/건축분야 2변형(variant)이 있고, 업무정의(무엇을
// 검토하는지)는 완전히 동일하며 ①공사비 환산계수 공식의 계수와 ②㉮시설물유형 분류표(난이도
// 배수)만 다르다(2026-12-09 전수 대조로 확인).
//
// 보정계수㉮(시설물의 종류)는 원문이 "단순 0.7이상~0.9미만 / 보통 0.9이상~1.1미만 /
// 복잡 1.1이상~1.3이하"라는 "범위"만 제시하고 그 안에서 어떤 값을 쓸지는 정하지 않는다 —
// 세분류 표에도 구체적 수치가 없다. MVP로 각 구간의 중간값(0.8/1.0/1.2)을 잠정 채택했다
// (designSafetyReview/data/facility_types/*.json의 "배수" 필드) — 사용자 확인 전까지 가배정.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const VARIANTS = ["civil", "building"];

const WAGE_FIELD = "건설";

// ②공사비(M, 억원) 환산계수 — 변형별 계수가 다르다.
const CONVERSION2 = {
  civil: { base: 0.43, low: 3, mid: 50, lowExp: 0.3, highExp: 0.35 },
  building: { base: 0.53, low: 10, mid: 50, lowExp: 0.4, highExp: 0.3 },
};

function collectionName(variant) {
  return `pumsem_dfs_criteria_${variant}`;
}

async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    // 2026-12-19: 다른 3개 바구니(environment/pipecleaning/postEnvironmentalMonitoring)와
    // 통일 — 문서 전체를 먼저 펼쳐 담고(앞으로 생길 필드도 자동 포함) 타입 변환이 필요한 것만 덮어쓴다.
    return {
      ...data,
      단위: data.단위 || "",
      grades: data.grades || {},
      환산계수: Number(data.환산계수) || 0,
      보정시설물유형: !!data.보정시설물유형,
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

async function fetchFacilityType(db, variant, typeId) {
  const doc = await db.collection(`pumsem_dfs_facility_types_${variant}`).doc(typeId).get();
  if (!doc.exists) throw new Error(`시설물유형 분류표에 없는 항목입니다: ${typeId}`);
  const data = doc.data();
  return { 배수: Number(data.배수) || 1.0, 난이도: data.난이도, label: data.label };
}

function round2(x) {
  return Math.round(x * 100) / 100;
}
function round3(x) {
  return Math.round(x * 1000) / 1000;
}

// 환산계수② — 공사비(M, 억원) 구간별 거듭제곱 공식. 변형별 계수만 다르고 식 모양은 같다.
function alpha2(variant, M) {
  const c = CONVERSION2[variant];
  if (!c) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  if (M <= c.low) return c.base;
  if (M <= c.mid) return round3(Math.pow(M / c.mid, c.lowExp));
  return round3(Math.pow(M / c.mid, c.highExp));
}

function alpha(rule, variant, M, 교육협의횟수) {
  if (rule === 1) return 1.0;
  if (rule === 2) return alpha2(variant, M);
  if (rule === 3) return Math.max(Number(교육협의횟수) || 1, 1); // ③교육 및 협의 = S(횟수, 그대로 곱함)
  return 1.0;
}

/**
 * variant: "civil" | "building"
 * 공사비: 억원 단위
 * 시설물배수: fetchFacilityType()이 돌려준 배수(단순 0.8 / 보통 1.0 / 복잡 1.2, 잠정값)
 * 교육협의횟수: ③교육 및 협의(S) 보정에 쓰이는 횟수(회) — 2.5/3.2/3.6.1 항목에 적용
 */
function computeCriteriaResult(criteriaRows, variant, 공사비, 시설물배수, 교육협의횟수) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);

  return criteriaRows.map((row) => {
    const a = alpha(row.환산계수, variant, 공사비, 교육협의횟수);
    const 보정계수 = row.보정시설물유형 ? 시설물배수 : 1;
    const 적용배율 = round3(a * 보정계수);

    const grades = {};
    for (const g of GRADES) {
      const base = Number(row.grades[g]) || 0;
      grades[g] = base <= 0 ? 0 : round2(base * 적용배율);
    }
    const 비고 = [`환산계수${row.환산계수 || "없음"}`, row.보정시설물유형 ? `시설물유형×${시설물배수}` : null].filter(Boolean).join(", ");
    // 환산계수/보정계수는 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return { 업무구분: row.업무구분, 단위: row.단위, grades, 환산계수: a, 보정계수, 적용배율, 비고 };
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

function formatConstructionCost(공사비억원) {
  return `${Number(공사비억원).toLocaleString("ko-KR")}억원`;
}

module.exports = {
  GRADES,
  VARIANTS,
  WAGE_FIELD,
  CONVERSION2,
  fetchCriteriaRows,
  fetchWageByGrade,
  fetchFacilityType,
  computeCriteriaResult,
  computeLaborCost,
  formatConstructionCost,
};
