// 하천(하천개수실시설계/생태하천실시설계) 대행비 산정 —
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] "제5장 하천분야 설계 투입인원수 산정기준"
// 5-1~5-2를 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 26~27번 폴더 PNG 이미지 직접 대조).
//
// 이 바구니는 다른 군(철도·철도궤도·항만)과 달리 **"단계"가 아니라 "유형"이 다른 것**이다 —
// 하천개수실시설계(channel)와 생태하천실시설계(eco) 둘 다 "실시설계" 한 단계뿐이고, 사업 성격
// 자체가 다르다(전자는 치수 목적의 제방·호안 축조, 후자는 하천환경·생태 복원 목적). 그래서
// chat.html 쪽 질문도 "단계 선택"이 아니라 "유형 선택"으로 설계했다(§산출근거 라이브러리 원본
// PDF를 직접 열어 "5-1 하천개수 실시설계"/"5-2 생태하천 실시설계"가 같은 장(제5장) 안의 두
// 하위절로 나란히 있는 것을 확인 — 단계 순서가 아니라 유형 분기임을 재확인함).
//
// 두 variant의 "기본 길이 변수"가 서로 다르다:
//   - channel: ①축제(축보)연장(km)이 거의 모든 km 단위 행의 공통 스케일 변수다(조사·계획·설계
//     전반이 "둑 쌓는 길이"로 스케일됨). ③연약지반연장(km)은 "시설물 안정검토" 항목의 연약지반
//     전용 세부행 하나에만 쓰이는 별개 변수(고정 α, slope 없음).
//   - eco: ①하천연장(km)이 공통 스케일 변수이고, ③축제(축보)연장(km)은 "1. 제방 및 호안설계"
//     단 하나의 행에만 쓰이는 별개 변수(이쪽은 channel의 ①과 동일한 slope 공식 모양).
// ④교량연장(100m)·⑤교량개소는 두 variant 전부 동일한 가중합산식(통과하천×도로성격 2x2 매트릭스)을
// 쓴다 — road/railway류의 "100m 단위 입력"과 같은 관례로, 사용자가 100m 단위로 이미 정규화한
// 값(예: 150m→1.5)을 직접 입력한다고 가정한다.
//
// 보정계수는 5축(지역특성/하천등급/연약지반/기본계획경과년수/기본계획변경) 전부 두 variant가 공유
// 하되, **"하천등급" 값이 variant마다 반대로 뒤집혀 있다**(channel: 국가하천1.0/지방하천1.1,
// eco: 국가하천1.1/지방하천1.0 — 이미지 직접 대조로 확인, 오타 아님).
//
// 교량·터널 "없을 때 차감" 개념은 이 바구니에 없다(reduction 기능 없음 — 항만·철도궤도와 동일).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설";

const VARIANTS = ["channel", "eco"];
const VARIANT_LABELS = { channel: "하천개수실시설계", eco: "생태하천실시설계" };

function collectionName(variant) {
  return `pumsem_river_criteria_${variant}`;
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

function round2(x) { return Math.round(x * 100) / 100; }
function round3(x) { return Math.round(x * 1000) / 1000; }

function lengthFactorDependent(L, base, slope) {
  const length = Number(L) || 0;
  if (length < 1) return round3(length);
  const alpha = base - slope * length;
  return round3(1 + alpha * (length - 1));
}
function lengthFactorFixed(L, alpha) {
  const length = Number(L) || 0;
  if (length < 1) return round3(length);
  return round3(1 + alpha * (length - 1));
}
function factor2_formula(L) {
  const length = Number(L) || 0;
  if (length < 5) return 1;
  return round3(1 + (length - 5) * 0.05);
}

// ── ①의 phase별 α(기준값) — 두 variant 전부 동일(조사·성과품작성 0.6 / 계획 0.65 / 설계 0.7,
// slope 0.003) — 이 바구니는 철도·항만류와 달리 "조사"와 "성과품작성"이 같은 값이긴 하지만
// "계획"도 따로 분리된 3단계 α 체계라는 점이 특이하다(다른 바구니는 보통 2그룹).
const ALPHA1_BY_PHASE = { 조사: 0.6, 성과품작성: 0.6, 계획: 0.65, 설계: 0.7 };
const SLOPE1 = 0.003;
function factor1(L, phase) {
  const alpha = ALPHA1_BY_PHASE[phase] ?? ALPHA1_BY_PHASE.조사;
  return lengthFactorDependent(L, alpha, SLOPE1);
}
// channel 전용 ③연약지반연장 — 고정 α(길이에 무관), 값은 ①과 동일한 phase별 기준값을 그대로 재사용.
function factor3_softGround(L, phase) {
  const alpha = ALPHA1_BY_PHASE[phase] ?? ALPHA1_BY_PHASE.조사;
  return lengthFactorFixed(L, alpha);
}
// eco 전용 ③축제(축보)연장 — ①과 완전히 동일한 공식(slope 포함), "1.제방 및 호안설계" 행 하나에만 쓰임.
function factor3_embankment(L, phase) {
  return factor1(L, phase);
}

// ── 교량연장(④)/교량개소(⑤) 가중합산 — 두 variant 공통.
// 통과하천(국가하천/지방하천이하) × 도로성격(지방도 2차로이상/군도 2차로이하) 2x2 매트릭스.
function bridgeLengthFactor({ A = 0, B = 0, C = 0, D = 0 } = {}) {
  return round3(1.0 * (Number(A) || 0) + 0.7 * (Number(B) || 0) + 0.9 * (Number(C) || 0) + 0.63 * (Number(D) || 0));
}
function bridgeCountFactor({ A = 0, B = 0, C = 0, D = 0 } = {}) {
  return round3(1.0 * (Number(A) || 0) + 0.7 * (Number(B) || 0) + 0.8 * (Number(C) || 0) + 0.56 * (Number(D) || 0));
}

function resolveCode(variant, code, phase, input) {
  switch (code) {
    case 1: {
      const L = variant === "channel" ? input.축제축보연장 : input.하천연장;
      return factor1(L, phase);
    }
    case 2: {
      const L = variant === "channel" ? input.축제축보연장 : input.하천연장;
      return factor2_formula(L);
    }
    case 3: {
      return variant === "channel"
        ? factor3_softGround(input.연약지반연장, phase)
        : factor3_embankment(input.축제축보연장, phase);
    }
    case 4: return bridgeLengthFactor(input.교량연장 || {});
    case 5: return bridgeCountFactor(input.교량개소 || {});
    default: return 1;
  }
}

// ── 보정계수 ──────────────────────────────────────────────────────────────────────
const REGION_TABLE = { "산지,농경지": 1.0, "도심지": 1.3 };
const SOFT_GROUND_TABLE = { "유": 1.2, "무": 1.0 };
const PLAN_YEARS_TABLE = { "2년미만": 0.8, "2년이상5년미만": 1.0, "5년이상": 1.2 };
const PLAN_CHANGE_TABLE = { "유": 1.3, "무": 1.0 };
// "하천등급" 값이 variant마다 반대로 뒤집혀 있다 — 이미지 직접 대조로 확인(오타 아님).
const RIVER_GRADE_TABLE_BY_VARIANT = {
  channel: { "국가하천": 1.0, "지방하천": 1.1 },
  eco: { "국가하천": 1.1, "지방하천": 1.0 },
};

function computeCorrectionFactors(variant, input) {
  return {
    지역특성: REGION_TABLE[input.지역특성] ?? 1.0,
    하천등급: RIVER_GRADE_TABLE_BY_VARIANT[variant][input.하천등급] ?? 1.0,
    연약지반: SOFT_GROUND_TABLE[input.연약지반있음 ? "유" : "무"],
    기본계획경과년수: PLAN_YEARS_TABLE[input.기본계획경과년수] ?? 1.0,
    기본계획변경: PLAN_CHANGE_TABLE[input.기본계획변경있음 ? "유" : "무"],
  };
}
// index.js의 입력 검증에서 선택지 목록을 보여주는 데 사용(하천등급은 variant별로 다르므로 별도 접근자 제공).
const CORR_VALUES = {
  지역특성: REGION_TABLE,
  기본계획경과년수: PLAN_YEARS_TABLE,
};
function riverGradeOptions(variant) {
  return RIVER_GRADE_TABLE_BY_VARIANT[variant];
}

// ── criteriaRows × input → 등급별 "최종 인원수" ─────────────────────────────────────
function computeCriteriaResult(variant, criteriaRows, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(variant, input);

  return criteriaRows.map((row) => {
    const code = row.환산계수;
    const envFactor = typeof code === "number" && code > 0 ? resolveCode(variant, code, row.phase, input) : 1;

    let 보정계수값 = 1;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key] && corr[key] != null) 보정계수값 *= corr[key];
    });
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2((Number(row.grades[g]) || 0) * multiplier);
    });

    // 환산계수/보정계수값은 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      phase: row.phase,
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      환산계수: envFactor,
      보정계수: 보정계수값,
      적용배율: multiplier,
      비고: `환산계수 ${row.환산계수 || "없음"}`,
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

function formatLength(km) {
  return `${Number(km).toLocaleString("ko-KR")}km`;
}

module.exports = {
  GRADES,
  VARIANTS,
  VARIANT_LABELS,
  WAGE_FIELD,
  CORR_VALUES,
  riverGradeOptions,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatLength,
};
