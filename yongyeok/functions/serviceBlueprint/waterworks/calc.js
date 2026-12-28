// 상수도(타당성조사/기본설계/실시설계/기본및실시설계) 대행비 산정 — 「건설엔지니어링 대가 등에
// 관한 기준」[별표1] "상수도분야 투입인원수 산정기준"을 그대로 코드로 옮긴 것. 4개 variant가
// 있다: feasibility(32.타당성조사)/basic(33.기본설계)/detail(34.실시설계)/basic_detail(35.기본및실시설계)
// — 사용자(상수도 실무자, 2026-12-09)가 "계산식이 거의 비슷하다"고 확인한 대로, ①~⑩ 환산계수
// 공식의 틀은 4단계가 동일하고 계수(α의 기울기)만 두 그룹으로 나뉜다:
//   COARSE(feasibility, basic) — ④⑤⑥⑦: -0.006X, ⑧: -0.015X, ⑨계획·설계: -0.015X, ⑩: -0.06X
//   FINE(detail, basic_detail) — ④⑤⑥⑦: -0.005X, ⑧: -0.01X,  ⑨계획·설계: -0.01X,  ⑩: -0.05X
// (환산계수_보정계수_이미지 1.png를 4단계 전부 육안 대조해 확인, 2026-12-09)
// ③시설용량2(조사단계)만 feasibility가 -0.003X, 나머지 3단계가 -0.005X로 더 다르다.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설"; // 교통·관로세척·도로실시와 동일한 사유(상수도 전용 노임단가 컬럼 없음)

const VARIANTS = ["feasibility", "basic", "detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_waterworks_criteria_${variant}`;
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

// 단계별 α 기울기 프로필 — "조사·성과품작성/계획/설계" 공식의 틀은 같고 기울기만 다르다.
const ALPHA_PROFILE = {
  COARSE: { c4: 0.006, c5: 0.006, c6: 0.006, c7: 0.006, c8: 0.015, c9plan: 0.015, c10: 0.06 },
  FINE: { c4: 0.005, c5: 0.005, c6: 0.005, c7: 0.005, c8: 0.01, c9plan: 0.01, c10: 0.05 },
};
const STAGE_PROFILE = { feasibility: "COARSE", basic: "COARSE", detail: "FINE", basic_detail: "FINE" };
const STAGE_C3_K = { feasibility: 0.003, basic: 0.005, detail: 0.005, basic_detail: 0.005 };

// 환산계수 공통 모양 — "기준단위 미만: 값 그대로, 이상: 1+α×(X-1)" (X는 기준단위로 정규화한 값).
function scaleFactorFromX(X, alpha) {
  if (X < 1) return round3(X);
  return round3(1 + alpha * (X - 1));
}
function normalize(rawValue, unitSize) {
  return (Number(rawValue) || 0) / unitSize;
}

// 시설용량1·2(①③) — 취수·정수·고도처리·가압장·배수지용량 중 가장 큰 값, 단 배수지용량은
// 2배 적용(품셈 각주 그대로). 관로용량(도수·배수·송수관로 가중평균)은 이 앱의 입력 항목에 없어
// 제외한다(단순화, 2026-12-09) — 시설용량1·2도 같은 각주를 공유해 이 앱에서는 구분하지 않는다.
function deriveCapacity(input) {
  const 취수 = Number(input.취수용량) || 0;
  const 정수 = Number(input.정수용량) || 0;
  const 고도처리 = Number(input.고도처리용량) || 0;
  const 가압장 = Number(input.가압장용량) || 0;
  const 배수지x2 = (Number(input.배수지용량) || 0) * 2;
  return Math.max(취수, 정수, 고도처리, 가압장, 배수지x2);
}

function resolveWaterworksFactor(code, phase, variant, input, capacity) {
  const profile = ALPHA_PROFILE[STAGE_PROFILE[variant] || "COARSE"];
  switch (code) {
    case 1: {
      const X = normalize(capacity, 20000);
      const alpha = phase === "계획" ? 0.5 - 0.005 * X : 0.4 - 0.005 * X; // 조사·성과품작성
      return scaleFactorFromX(X, alpha);
    }
    case 2: {
      // 시설용량1(식단위) — "만㎥/일" 단위로 그대로 비교(2만㎥/일 단위인 ①과 분모가 다름)
      const Y = (Number(capacity) || 0) / 10000;
      if (Y < 5) return 1;
      return round3(1 + (Y / 5 - 1) * 0.05);
    }
    case 3: {
      const X = normalize(capacity, 20000);
      const k = STAGE_C3_K[variant] ?? 0.005;
      return scaleFactorFromX(X, 0.4 - k * X);
    }
    case 4: {
      const X = normalize(input.취수용량, 20000);
      return scaleFactorFromX(X, 0.7 - profile.c4 * X);
    }
    case 5: {
      const X = normalize(input.정수용량, 20000);
      return scaleFactorFromX(X, 0.5 - profile.c5 * X);
    }
    case 6: {
      const X = normalize(input.고도처리용량, 20000);
      return scaleFactorFromX(X, 0.5 - profile.c6 * X);
    }
    case 7: {
      const X = normalize(input.가압장용량, 20000);
      return scaleFactorFromX(X, 0.7 - profile.c7 * X);
    }
    case 8: {
      const X = normalize(input.배수지용량, 20000); // ⑧ 자체는 2배 미적용(품셈 원문 그대로)
      return scaleFactorFromX(X, 0.7 - profile.c8 * X);
    }
    case 9: {
      const X = normalize(input.관로연장, 5);
      const alpha = phase === "조사" ? 0.7 - 0.01 * X : 0.9 - profile.c9plan * X;
      return scaleFactorFromX(X, alpha);
    }
    case 10: {
      const X = normalize(input.터널연장, 1);
      return scaleFactorFromX(X, 0.5 - profile.c10 * X);
    }
    default:
      return 1; // 환산계수 없음(0) — 보정계수만 적용되거나 고정값
  }
}

// 보정계수 — 4단계 전부 동일한 표(공사성격/지역특성/관경/수종/공사종류).
// 관경은 "관경유형별 연장 가중평균"이 원문 규정이나, 노선 전체 균일 조건으로 가정하고
// 대표 구경 하나만 선택받는다(도로실시 CORR_VALUES와 같은 단순화 방침, 2026-12-09).
const CORR_VALUES = {
  공사성격: { "신설·확장": 1.0, 단순확장: 0.8, 개량: 0.7 },
  지역특성: { 도심: 1.1, 일반: 1.0 },
  관경: { "1500이상": 1.5, "1000~1500미만": 1.2, "700~1000미만": 1.0, "700미만": 0.8 },
  수종: { 생활용수: 1.0, 공업용수: 0.8 },
  공사종류: {
    "정수·관로·고도처리·(배수시설)": 1.0,
    "정수·관로·(배수시설)": 0.7,
    "정수·고도처리·(배수시설)": 0.8,
    "정수·(배수시설)": 0.6,
    "관로·(배수시설)_1500mm초과": 0.7,
    "관로·(배수시설)_1500mm이하": 0.5,
    "고도처리·(배수시설)": 0.6,
  },
};

function computeCorrectionFactors(input) {
  const out = {};
  for (const key of Object.keys(CORR_VALUES)) {
    const table = CORR_VALUES[key];
    const selected = input[key];
    out[key] = table[selected] ?? 1.0;
  }
  return out;
}

function computeCriteriaResult(criteriaRows, variant, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(input);
  const capacity = deriveCapacity(input);

  return criteriaRows.map((row) => {
    const code = Number(row.환산계수) || 0;
    const envFactor = resolveWaterworksFactor(code, row.phase, variant, input, capacity);

    // row.보정계수는 입력데이터 필드명(어떤 보정항목이 이 품목에 해당하는지 담은 불린 객체) —
    // 계산된 최종 보정배율은 이름이 겹치지 않게 "보정계수값"으로 둔다.
    let 보정계수값 = 1;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key]) 보정계수값 *= corr[key];
    });
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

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

// criteriaResult × 노임단가 → 등급별 금액 합계(직접인건비). 다른 바구니와 동일 패턴.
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

function formatCapacity(value) {
  return `${Number(value).toLocaleString("ko-KR")}㎥/일`;
}
function formatLength(km) {
  return `${Number(km).toLocaleString("ko-KR")}km`;
}

module.exports = {
  GRADES,
  VARIANTS,
  WAGE_FIELD,
  CORR_VALUES,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  deriveCapacity,
  computeCriteriaResult,
  computeLaborCost,
  formatCapacity,
  formatLength,
};
