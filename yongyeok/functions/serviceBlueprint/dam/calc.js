// 댐(타당성조사/기본계획/기본설계/실시설계) 대행비 산정 —
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] "제6장 댐분야 설계 투입인원수 산정기준"
// 6-1~6-4를 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 28~31번 폴더 PNG 이미지 직접 대조).
//
// 적용수량 축이 7개(①유역면적/②유역면적(식)/③건축면적/④댐높이/⑤진입도로연장/⑥시설용량/
// ⑦저수용량)로, 다른 어떤 바구니보다 많다 — 댐 사업 자체가 유역조사+수문분석+토목+건축+기계+
// 발전설비까지 다 아우르기 때문. 4개 variant 전부 "①②④⑤⑥⑦ 코드 번호 체계"는 동일하지만(road류와
// 달리 재번호 매김이 없다), **그 중 ①③④⑦의 α(또는 slope) 값 자체가 "실시설계"(detail)만 다르다**
// (이미지 직접 대조로 확인 — feasibility/basic_plan/basic 3개는 완전히 같고, detail만 ①③④⑦의
// 기준값이 바뀐다). ②⑤⑥은 4개 variant 전부 동일.
//
// "①②③④⑤⑦" 코드는 전부 "기준 미만: 그대로 적용"(as-is) 패턴이다(도로의 "노선연장" 패턴과 동일) —
// 항만의 "면적(①②③)=기준미만 flat 1" 패턴과는 다르다(헷갈리지 않도록 주의). 단 "⑥시설용량"만
// 예외로, 기준(1,000kw) 미만이어도 1이 아니라 **700kw(=7, 100kw 단위 정규화 값)를 고정 최저치로
// 적용**하는 특이한 "floor" 패턴이다(이미지 "나." 표에 "1,000kw 미만: 700kw 적용"이라고 명시).
//
// "④댐높이"·"⑦저수용량"은 phase에 따라 α가 갈린다(조사·성과품작성 그룹 vs 계획·설계 그룹) —
// 단, detail(실시설계)의 ⑦은 "전단계"라는 단일 α만 있어 모든 phase가 공유한다(실시설계에는
// "계획" phase 자체가 사실상 없어서 — 계획phase 행이 3개뿐이고 전부 code⑦/0이기 때문으로 추정).
//
// 보정계수는 4축(댐형식/여수로형식/경과년수/댐연장) 전부 4개 variant가 공유. reduction(차감표)
// 개념은 이 바구니에 없다(항만·철도궤도·하천과 동일).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설";

const VARIANTS = ["feasibility", "basic_plan", "basic", "detail"];
const VARIANT_LABELS = {
  feasibility: "타당성조사",
  basic_plan: "기본계획",
  basic: "기본설계",
  detail: "실시설계",
};

function collectionName(variant) {
  return `pumsem_dam_criteria_${variant}`;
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

// "기준 미만: 그대로 적용" 계열(①②③④⑤⑦ 전부 이 모양).
// 안전장치: 원문 공식 α=base-(slope*X)는 X가 아주 커지면(예: 저수용량이 수백 천만톤급인 초대형
// 댐) α 자체가 음수로 넘어가면서 배율이 음수로 튀는 수학적 허점이 있다(실제 사례 검증, 2026-12-16
// — 원문 표 자체가 "상식적인 규모 범위" 안에서만 쓰도록 만들어진 것으로 보임). 품셈 숫자가
// 마이너스 인원으로 나오는 건 어떤 해석으로도 말이 안 되므로, 최종값은 0 미만으로 내려가지
// 않도록 클램프한다(다른 바구니들의 "최소 0" 관례와 동일).
function asIsThreshold(raw, base, thresholdX, alpha, slope) {
  const X = (Number(raw) || 0) / base;
  if (X < thresholdX) return round3(X);
  const a = alpha - slope * X;
  return round3(Math.max(0, thresholdX + a * (X - thresholdX)));
}
// ②유역면적(식) — "그대로"가 아니라 "미만:1" flat(댐 바구니에서 유일하게 flat인 코드).
function flatThreshold(raw, base, slope) {
  const X = (Number(raw) || 0) / base;
  if (X < 1) return 1;
  return round3(1 + (X - 1) * slope);
}
// ⑥시설용량 — 기준 미만이어도 "700kw(=7)" 고정 최저치를 적용하는 특이 패턴.
function facilityCapacityFactor(raw, alpha, slope) {
  const X = (Number(raw) || 0) / 100;
  if (X < 10) return 7;
  return round3(Math.max(0, 7 + (alpha - slope * X) * (X - 7)));
}

// ── variant별 코드 파라미터(이미지 직접 대조로 확정) ───────────────────────────────────
const COMMON_1347 = { // feasibility/basic_plan/basic 공유
  1: { base: 100, thresholdX: 1, alpha: 0.2, slope: 0.001 },
  3: { base: 1000, thresholdX: 1, alpha: 0.2, slope: 0.02 },
  4: { base: 10, thresholdX: 4, slope: 0.005, phase: { A: 0.6, B: 0.7 } }, // A=조사·성과품작성, B=계획·설계
  7: { base: 1, thresholdX: 5, phase: { A: { alpha: 0.3, slope: 0.003 }, B: { alpha: 0.3, slope: 0.0025 } } },
};
const CODE_PARAMS_BY_VARIANT = {
  feasibility: COMMON_1347,
  basic_plan: COMMON_1347,
  basic: COMMON_1347,
  detail: {
    1: { base: 100, thresholdX: 1, alpha: 0.3, slope: 0.002 },
    3: { base: 1000, thresholdX: 1, alpha: 0.1, slope: 0.001 },
    4: { base: 10, thresholdX: 4, slope: 0.005, phase: { A: 0.7, B: 0.8 } },
    7: { base: 1, thresholdX: 5, single: { alpha: 0.4, slope: 0.0025 } },
  },
};
// ②⑤⑥은 전 variant 공통.
const CODE_2 = { base: 100, slope: 0.002 };
const CODE_5 = { base: 1, thresholdX: 1, alpha: 0.8, slope: 0.005 };
const CODE_6 = { alpha: 0.5, slope: 0.002 };

function phaseGroup(phase) {
  return (phase === "조사" || phase === "성과품작성") ? "A" : "B";
}

function resolveCode(variant, code, phase, input) {
  const params = CODE_PARAMS_BY_VARIANT[variant];
  switch (code) {
    case 1: {
      const p = params[1];
      return asIsThreshold(input.유역면적, p.base, p.thresholdX, p.alpha, p.slope);
    }
    case 2:
      return flatThreshold(input.유역면적, CODE_2.base, CODE_2.slope);
    case 3: {
      const p = params[3];
      return asIsThreshold(input.건축면적, p.base, p.thresholdX, p.alpha, p.slope);
    }
    case 4: {
      const p = params[4];
      const alpha = p.phase[phaseGroup(phase)];
      return asIsThreshold(input.댐높이, p.base, p.thresholdX, alpha, p.slope);
    }
    case 5:
      return asIsThreshold(input.진입도로연장, CODE_5.base, CODE_5.thresholdX, CODE_5.alpha, CODE_5.slope);
    case 6:
      return facilityCapacityFactor(input.시설용량, CODE_6.alpha, CODE_6.slope);
    case 7: {
      const p = params[7];
      const { alpha, slope } = p.single || p.phase[phaseGroup(phase)];
      return asIsThreshold(input.저수용량, p.base, p.thresholdX, alpha, slope);
    }
    default:
      return 1;
  }
}

// ── 보정계수 — 4개 variant 공통 ────────────────────────────────────────────────────
const DAM_TYPE_TABLE = { "필댐": 0.9, "CFRD": 1.0, "콘크리트댐(복합댐)": 1.2 };
const SPILLWAY_TYPE_TABLE = { "필댐,CFRD": 1.0, "콘크리트댐(복합댐)": 0.9 };
const ELAPSED_YEARS_TABLE = { "2년미만": 1.0, "2년이상5년미만": 1.1, "5년이상": 1.2 };
const DAM_LENGTH_TABLE = { "300m이하": 1.0, "300m초과~500m이하": 1.1, "500m초과": 1.2 };

const CORR_VALUES = {
  댐형식: DAM_TYPE_TABLE,
  여수로형식: SPILLWAY_TYPE_TABLE,
  경과년수: ELAPSED_YEARS_TABLE,
  댐연장: DAM_LENGTH_TABLE,
};

function computeCorrectionFactors(input) {
  return {
    댐형식: DAM_TYPE_TABLE[input.댐형식] ?? 1.0,
    여수로형식: SPILLWAY_TYPE_TABLE[input.여수로형식] ?? 1.0,
    경과년수: ELAPSED_YEARS_TABLE[input.경과년수] ?? 1.0,
    댐연장: DAM_LENGTH_TABLE[input.댐연장] ?? 1.0,
  };
}

// ── criteriaRows × input → 등급별 "최종 인원수" ─────────────────────────────────────
function computeCriteriaResult(variant, criteriaRows, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(input);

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

function formatHeight(m) {
  return `${Number(m).toLocaleString("ko-KR")}m`;
}

module.exports = {
  GRADES,
  VARIANTS,
  VARIANT_LABELS,
  WAGE_FIELD,
  CORR_VALUES,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatHeight,
};
