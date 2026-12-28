// 농촌공간 재구조화 및 재생 대행비 산정 — 「농촌공간 재구조화 및 재생 기본 및 시행계획
// 표준품셈」(2026.01 공표, 산업통상부)을 그대로 코드로 옮긴 것.
//
// 사용자가 직접 확인해준 대로, 폴더명("기본 및 실시설계")과 달리 품셈 원문은 "기본계획"(제2장)과
// "시행계획"(제3장)이 완전히 분리된 두 개의 독립된 표(업무목록·투입인원수산정기준·환산계수)다 —
// 품목 구성 자체가 다르므로 dam/postEnvironmentalMonitoring과 같은 variant 분리 패턴을 썼다.
// GRADES는 두 variant 모두 기술사/특급/고급/중급/초급 5등급으로 동일.
//
// basic(기본계획)만 보정계수(읍ㆍ면 개소수/인구밀도)가 있고, implementation(시행계획)은 원문에
// 보정계수 섹션 자체가 없다 — "시행계획은 보정계수 없음"이 버그가 아니라 원문 그대로임에 주의.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "기타"; // 농림분야 — 노임단가 공표표에서 "농림"은 "기타" 컬럼에 포함됨(2026-12-25 사용자 확인)

const VARIANTS = ["basic", "implementation"];
const VARIANT_LABELS = { basic: "기본계획", implementation: "시행계획" };

function collectionName(variant) {
  return `pumsem_rural_restructuring_criteria_${variant}`;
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
function round3(x) {
  return Math.round(x * 1000) / 1000;
}

// basic(기본계획) input: { 대상지역면적(㎢), 읍면개소수, 주민공람공청회횟수, 관계기관협의횟수,
//                         의회의견청취횟수, 위원회자문심의지원횟수, 인구 }
function resolveBasicFactor(code, input) {
  switch (code) {
    case 1:
      return 1;
    case 2:
      return round3(Math.pow(Math.max(0, Number(input.대상지역면적) || 0) / 600, 0.6));
    case 3:
      return round3(Math.pow(Math.max(0, Number(input.읍면개소수) || 0), 0.6));
    case 4:
      return round3(Math.max(0, Number(input.주민공람공청회횟수) || 0));
    case 5:
      return round3(Math.max(0, Number(input.관계기관협의횟수) || 0));
    case 6:
      return round3(Math.max(0, Number(input.의회의견청취횟수) || 0));
    case 7:
      return round3(Math.max(0, Number(input.위원회자문심의지원횟수) || 0));
    default:
      return 1;
  }
}

function populationDensityFactor(P) {
  if (P < 50) return 0.6;
  if (P < 100) return 0.8;
  if (P < 300) return 1.0;
  return 1.2;
}

function computeBasicCorrectionFactors(input) {
  const N1 = Math.max(0, Number(input.읍면개소수) || 0);
  const A = Math.max(0.0001, Number(input.대상지역면적) || 0);
  const 인구 = Math.max(0, Number(input.인구) || 0);
  const P = 인구 / A;
  return {
    보정읍면: round3(Math.pow(N1 / 10, 0.5)),
    보정인구밀도: populationDensityFactor(P),
  };
}

// implementation(시행계획) input: { 후보개소수, 지정개소수, 계획면적(㎡), 읍면개소수,
//                                  주민공람공청회횟수, 관계기관협의횟수, 의회의견청취횟수,
//                                  위원회자문심의지원횟수 }
function resolveImplementationFactor(code, input) {
  switch (code) {
    case 1:
      return 1;
    case 2:
      return round3(Math.max(0, Number(input.후보개소수) || 0));
    case 3:
      return round3(Math.max(0, Number(input.지정개소수) || 0));
    case 4:
      return round3(Math.pow(Math.max(0, Number(input.계획면적) || 0) / 30000, 0.6));
    case 5:
      return round3(Math.pow(Math.max(0, Number(input.읍면개소수) || 0), 0.6));
    case 6:
      return round3(Math.max(0, Number(input.주민공람공청회횟수) || 0));
    case 7:
      return round3(Math.max(0, Number(input.관계기관협의횟수) || 0));
    case 8:
      return round3(Math.max(0, Number(input.의회의견청취횟수) || 0));
    case 9:
      return round3(Math.max(0, Number(input.위원회자문심의지원횟수) || 0));
    default:
      return 1;
  }
}

function computeCriteriaResult(variant, criteriaRows, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = variant === "basic" ? computeBasicCorrectionFactors(input) : null;

  return criteriaRows.map((row) => {
    const code = Number(row.환산계수) || 0;
    const envFactor = variant === "basic" ? resolveBasicFactor(code, input) : resolveImplementationFactor(code, input);

    let 보정계수값 = 1;
    if (variant === "basic") {
      if (row.보정읍면) 보정계수값 *= corr.보정읍면;
      if (row.보정인구밀도) 보정계수값 *= corr.보정인구밀도;
    }
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2((Number(row.grades[g]) || 0) * multiplier);
    });

    // 환산계수/보정계수값은 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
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
  VARIANTS,
  VARIANT_LABELS,
  WAGE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  resolveBasicFactor,
  resolveImplementationFactor,
  computeBasicCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
};
