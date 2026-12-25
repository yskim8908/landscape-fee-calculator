// 철도시설 정밀진단 및 성능평가(신호제어분야) 표준품셈(2026년 공표, 산업통상부) 포팅.
// 2개 variant(소분류)가 있다:
//   diagnosis   = 제2장 철도시설 정밀진단 (기본업무 22개, 환산계수 22개, 보정계수 없음)
//   performance = 제3장 철도시설 성능평가 (기본업무 5개 중 3번이 3.1/3.2/3.3로 세분화되어
//                 투입인원수 산정기준표 리프 행은 7개, 환산계수 3개, 보정계수 없음)
// 두 장 모두 "환산계수"만 있고(보정계수 없음) 공식이 전부 아래 세 가지 형태 중 하나다:
//   const  : 고정값(대개 1.0)
//   linear : (변수 ÷ divisor)        — 예: S/3, N/100
//   power  : (변수 ÷ divisor)^exponent — 예: (A/100)^0.3, (M/10)^0.8
// 총칙(1-4)의 "투입인원수(인ㆍ일) = ∑(기준인원수 × 환산계수 × 보정계수)" 중 보정계수 항은
// 이 품셈엔 없어 항상 1로 취급한다. 총칙 1-4-6~9의 야간할증25%/협소작업10%/작업시간제한
// 할증률표는 이 품셈 특유의 "보정계수"가 아니라 여러 품셈에 공통될 법한 범용 할증 규정이라
// 이 calc.js에는 반영하지 않았다 — 적용 여부는 사람 판단 필요(7단계 확인 리포트 참고).

const VARIANTS = ["diagnosis", "performance"];

// 제2장(정밀진단) 5등급 — 특급/고급/중급/초급/초급숙련.
const GRADES_DIAGNOSIS = ["특급기술자", "고급기술자", "중급기술자", "초급기술자", "초급숙련기술자"];
// 제3장(성능평가) 4등급 — 초급숙련기술자 없음(원문 표에 해당 열 자체가 없음).
const GRADES_PERFORMANCE = ["특급기술자", "고급기술자", "중급기술자", "초급기술자"];

function GRADES(variant) {
  if (variant === "diagnosis") return GRADES_DIAGNOSIS;
  if (variant === "performance") return GRADES_PERFORMANCE;
  throw new Error(`알 수 없는 variant입니다: ${variant}`);
}

// 노임단가 분야 컬럼 — 사용자 지시로 "정보통신" 확정.
const WAGE_FIELD = "정보통신";

function collectionName(variant) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  return `pumsem_railway_diagnosis_signal_criteria_${variant}`;
}

// 화이트리스트 금지 — 문서 전체를 펼쳐 담고, 타입 변환이 필요한 필드만 덮어쓴다.
async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    return {
      ...data,
      단위: data.단위 || "",
      grades: data.grades || {},
      환산계수: data.환산계수 || { type: "const", value: 1 },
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

// 총칙 1-4-4: "투입인원수는 소수점 넷째자리에서 반올림한다" = 소수점 3자리까지 남긴다.
function round3(x) {
  return Math.round((Number(x) || 0) * 1000) / 1000;
}

/**
 * 환산계수 해석 — row.환산계수(const/linear/power 중 하나)와 그 행에 대응하는
 * 사용자 입력 수량(qty — 원문의 S/A/N/L/M에 해당하는 값 하나)으로 환산계수 값을 계산한다.
 * const  : value 그대로(수량 무시)
 * linear : (qty ÷ divisor)
 * power  : (qty ÷ divisor) ^ exponent
 */
function resolveConversionFactor(row, qty) {
  const cfg = row.환산계수 || { type: "const", value: 1 };
  if (cfg.type === "const") return round3(cfg.value != null ? cfg.value : 1);
  const divisor = Number(cfg.divisor) || 1;
  const q = Number(qty) || 0;
  const ratio = q / divisor;
  if (cfg.type === "power") return round3(Math.pow(ratio, Number(cfg.exponent) || 1));
  return round3(ratio); // linear
}

/**
 * variant: "diagnosis" | "performance"
 * criteriaRows: fetchCriteriaRows() 결과(순서 보장, id/order 오름차순)
 * quantitiesByRow: { [row.id]: number } — const 타입 행은 사용되지 않으므로 생략 가능.
 *   예) diagnosis 02번(현장조사, S=역사수)이면 { "02": 5 } 처럼 넘긴다.
 */
function computeCriteriaResult(variant, criteriaRows, quantitiesByRow = {}) {
  const grades = GRADES(variant);
  return criteriaRows.map((row) => {
    const qty = quantitiesByRow[row.id];
    const 환산계수값 = resolveConversionFactor(row, qty);
    const rowGrades = {};
    for (const g of grades) {
      const base = Number(row.grades[g]) || 0;
      rowGrades[g] = base <= 0 ? 0 : round3(base * 환산계수값);
    }
    const 비고 = row.변수설명 ? `환산계수=${환산계수값}(${row.변수설명})` : `환산계수=${환산계수값}`;
    return { 업무구분: row.업무구분, 단위: row.단위, grades: rowGrades, 환산계수값, 비고 };
  });
}

// criteriaResult × 노임단가(정보통신) × 기간(기본 1일) → 직접인건비.
function computeLaborCost(variant, criteriaResult, wageByGrade, periodByIndex = {}) {
  const grades = GRADES(variant);
  let total = 0;
  const rows = criteriaResult.map((row, idx) => {
    const isTechnical = grades.some((g) => row.grades[g] > 0);
    const period = periodByIndex[idx] != null ? Number(periodByIndex[idx]) : 1;
    if (!isTechnical) return { ...row, 기간: 0, 계: 0 };
    const laborSum = grades.reduce((acc, g) => acc + row.grades[g] * (wageByGrade[g] || 0), 0);
    const 계 = Math.round(laborSum * period * 100) / 100;
    total += 계;
    return { ...row, 기간: period, 계 };
  });
  return { rows, 직접인건비: Math.round(total) };
}

module.exports = {
  VARIANTS,
  GRADES,
  GRADES_DIAGNOSIS,
  GRADES_PERFORMANCE,
  WAGE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  resolveConversionFactor,
  computeCriteriaResult,
  computeLaborCost,
};
