// 철도(노반)(타당성조사/타당성조사및기본계획/기본설계/실시설계/기본설계및실시설계) 대행비 산정 —
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] "제2장 철도(노반)분야 설계 투입인원수 산정기준"
// 2-1~2-5를 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 13~17번 폴더 PNG 이미지 직접 대조).
//
// road/calc.js의 구조를 그대로 따른다(variant별 상수 테이블 나열 + resolver 함수) — road의 주석에
// 적힌 대로, 공식을 억지로 하나로 합치면 틀린 값이 나올 위험이 있어 variant별로 따로 둔다.
//
// 이 바구니는 road와 달리 "보정계수(철도유형/공사성격/지역특성) 값 자체"는 5개 variant 전부
// 동일하다(이미지 직접 대조로 확인 — road는 variant마다 값이 달랐던 것과 다른 점). 대신
// "①노선연장 공식의 α(기준값)·slope"는 두 그룹으로 갈린다:
//   - feasibility/feasibility_basic: slope=0.002, 조사·설계phase 공유 α=0.5
//   - basic: slope=0.005, 조사·설계phase 공유 α=0.5(모양은 위와 같지만 slope만 다름)
//   - detail/basic_detail: slope=0.005, 조사·성과품작성phase 공유 α=0.6, 설계phase α=0.85(기울기 큼)
// "⑤연약지반연장/⑥토공연장"(basic/detail/basic_detail에만 있음)은 같은 phase별 α값을 "길이에
// 무관한 고정값"으로 그대로 재사용한다(이미지에 "(α = 조사,설계 0.5, 계획 0.6, 성과품작성 0.4)"
// 식으로 똑같이 적혀있음 — FACTOR1의 phase별 α 기준표와 완전히 동일한 숫자라 ALPHA_BASE 하나로
// 공유 가능).
//
// feasibility/feasibility_basic(이하 "simple" 그룹)은 교량·터널을 "연장 구간별(A/B/C, 경간장)"로
// 세분하지 않고 "개소 수" 하나만 받는 단순식만 쓴다(①②④⑤ 4개 코드뿐). basic/detail/basic_detail
// (이하 "complex" 그룹)은 road의 detail/basic_detail처럼 ①~⑧ 8개 코드를 전부 쓰고, BIM설계
// 적용 여부에 따라 grades_bim(있으면)으로 교체되며, BIM적용 때만 생기는 전용 신설 업무(bimOnly)도
// 있다(기준표 자체에 "BIM 설계 적용시" 행이 별도로 있음 — road_detail 때는 없던 패턴).
//
// "교량·터널이 없는 경우 감소기준인원수"(차감표) 해석은 road와 동일(곱하기 전 기준인원수에서
// 차감). 원본 표의 번호 표기 불일치(차감표가 "노선설계"라 적은 게 실제로는 계획phase의
// "노선선정"을 가리키는 경우 등)는 road의 방침과 동일하게 추측으로 고치지 않고, 각 reduction
// JSON 파일의 "_비고" 필드에 근거를 남긴 채 criteria 쪽 업무구분 이름을 그대로 베껴 넣었다.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설"; // 철도 전용 노임단가 컬럼이 고시에 없어 "건설"로 지정(도로·상수도와 동일 관례).

const VARIANTS = ["feasibility", "feasibility_basic", "basic", "detail", "basic_detail"];
const SIMPLE_VARIANTS = ["feasibility", "feasibility_basic"];
const COMPLEX_VARIANTS = ["basic", "detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_railway_criteria_${variant}`;
}
function reductionCollectionName(variant) {
  return `pumsem_railway_reduction_${variant}`;
}

async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => d.data());
}

async function fetchReductionRows(db, variant) {
  const snap = await db.collection(reductionCollectionName(variant)).get();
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

// ── 길이형 환산계수 공통 모양 — "1km 미만: 그대로, 1km 이상: 1+α*(L-1)" ──────────────────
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
// ②노선연장(식) — 5개 variant 전부 동일 공식(이미지 직접 대조로 확인).
function factor2_formula(L) {
  const length = Number(L) || 0;
  if (length < 5) return 1;
  return round3(1 + (length - 5) * 0.05);
}
// 유사구조물 할인(개소 2개 이상일 때 0.2+할인율×개소, 미만이면 개소 그대로) — 전 variant 공통.
function similarStructureCount(count, discount) {
  const n = Number(count) || 0;
  if (n >= 2) return round3(0.2 + discount * n);
  return n;
}

// ── ①노선연장(km)/⑤연약지반연장/⑥토공연장 phase별 α 기준값 ───────────────────────────
// "⑤⑥"은 "①"과 같은 phase별 α 숫자를 그대로 재사용하되, 길이에 따라 줄어들지 않는(slope=0) 고정값으로
// 쓴다(이미지 "나." 표에 두 공식의 α 숫자가 완전히 동일하게 적혀 있음).
const ALPHA_BASE = {
  feasibility: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 },
  feasibility_basic: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 },
  basic: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 },
  detail: { 조사: 0.6, 성과품작성: 0.6, 계획: 0.7, 설계: 0.85 },
  basic_detail: { 조사: 0.6, 성과품작성: 0.6, 계획: 0.7, 설계: 0.85 },
};
const SLOPE = {
  feasibility: 0.002,
  feasibility_basic: 0.002,
  basic: 0.005,
  detail: 0.005,
  basic_detail: 0.005,
};
function factor1(variant, L, phase) {
  const base = ALPHA_BASE[variant][phase] ?? ALPHA_BASE[variant].조사;
  return lengthFactorDependent(L, base, SLOPE[variant]);
}
function factorFixedAlpha(variant, L, phase) {
  const alpha = ALPHA_BASE[variant][phase] ?? ALPHA_BASE[variant].조사;
  return lengthFactorFixed(L, alpha);
}

// ── 교량연장(100m)/터널연장(km) 가중합산(complex 그룹 전용, ③④) ───────────────────────
// 가중치는 basic·detail·basic_detail 전부 교량 1.0/0.9/0.7, 터널 1.0/0.9/0.7로 동일(이미지 직접
// 대조로 확인 — road와 달리 variant별 차이가 없다).
function bridgeLengthFactor({ A50 = 0, B20to50 = 0, C20under = 0 } = {}) {
  return round3(1.0 * A50 + 0.9 * B20to50 + 0.7 * C20under);
}
function tunnelLengthFactor({ G1 = 0, H2 = 0, I3 = 0 } = {}) {
  return round3(1.0 * G1 + 0.9 * H2 + 0.7 * I3);
}
// 교량개소(⑦)/터널개소(⑧) — 유사구조물 할인 후 가중합산. 교량 할인율 0.8/가중치 1.0·0.9·0.7,
// 터널 할인율 0.7/가중치 1.0·0.9·0.8(터널 쪽 3번째 가중치만 0.8로 교량과 다름 — 이미지 직접 확인).
function bridgeCountFactor({ D50 = 0, E20to50 = 0, F20under = 0 } = {}) {
  const Dp = similarStructureCount(D50, 0.8);
  const Ep = similarStructureCount(E20to50, 0.8);
  const Fp = similarStructureCount(F20under, 0.8);
  return round3(1.0 * Dp + 0.9 * Ep + 0.7 * Fp);
}
function tunnelCountFactor({ J1 = 0, K2 = 0, L3 = 0 } = {}) {
  const Jp = similarStructureCount(J1, 0.7);
  const Kp = similarStructureCount(K2, 0.7);
  const Lp = similarStructureCount(L3, 0.7);
  return round3(1.0 * Jp + 0.9 * Kp + 0.8 * Lp);
}

// ── 보정계수 값 테이블 — 5개 variant 전부 동일(이미지 직접 대조로 확인) ────────────────────
const CORR_TABLE = {
  철도유형: { 고속철도: 1.3, "일반철도(복선)": 1.0, "일반철도(단선)": 0.8 },
  공사성격: { 신설: 1.0, 개량: 1.2 },
  지역특성: { 일반부: 1.0, 도시부: 1.3 },
};
const CORR_VALUES = Object.fromEntries(VARIANTS.map((v) => [v, CORR_TABLE]));

function computeCorrectionFactors(variant, input) {
  const out = {};
  for (const key of Object.keys(CORR_TABLE)) {
    const selected = input[key];
    out[key] = CORR_TABLE[key][selected] ?? 1.0;
  }
  return out;
}

// ── simple 그룹(feasibility/feasibility_basic) 환산계수 코드 — ①②③④⑤ 5개 ─────────────
// (2026-12-19 수정: ③토공연장이 criteria json의 "구조물설계-토공설계" 행에서 실제로 쓰이는데
// 누락돼 있었음 — 원본 "13/14번" 폴더 이미지 "③ 토공연장(km)" 표와 대조해 추가. 공식은
// complex 그룹의 ⑥토공연장과 동일한 "1km 미만 그대로, 1km 이상 1+α×(L-1)"(α는 phase별 고정값).
function resolveSimple(variant, code, phase, input) {
  switch (code) {
    case 1: return factor1(variant, input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return factorFixedAlpha(variant, input.토공연장, phase);
    case 4: return similarStructureCount(input.교량개소, 0.8);
    case 5: return similarStructureCount(input.터널개소, 0.7);
    default: return 1; // 환산계수 없음
  }
}
const SIMPLE_BRIDGE_CODES = [4];
const SIMPLE_TUNNEL_CODES = [5];

// ── complex 그룹(basic/detail/basic_detail) 환산계수 코드 — ①~⑧ ──────────────────────
function resolveComplex(variant, code, phase, input) {
  switch (code) {
    case 1: return factor1(variant, input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return bridgeLengthFactor(input.교량연장 || {});
    case 4: return tunnelLengthFactor(input.터널연장 || {});
    case 5: return factorFixedAlpha(variant, input.연약지반연장, phase);
    case 6: return factorFixedAlpha(variant, input.토공연장 ?? input.노선연장, phase);
    case 7: return bridgeCountFactor(input.교량개소 || {});
    case 8: return tunnelCountFactor(input.터널개소 || {});
    default: return 1;
  }
}
const COMPLEX_BRIDGE_CODES = [3, 7];
const COMPLEX_TUNNEL_CODES = [4, 8];

function isComplex(variant) {
  return COMPLEX_VARIANTS.includes(variant);
}

// ── criteriaRows × input → 등급별 "최종 인원수"(환산계수×보정계수, 차감표 반영) ──────────
function computeCriteriaResult(variant, criteriaRows, input, reductionRows = []) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(variant, input);
  const complex = isComplex(variant);
  const resolver = complex ? (c, p) => resolveComplex(variant, c, p, input) : (c, p) => resolveSimple(variant, c, p, input);
  const bridgeCodes = complex ? COMPLEX_BRIDGE_CODES : SIMPLE_BRIDGE_CODES;
  const tunnelCodes = complex ? COMPLEX_TUNNEL_CODES : SIMPLE_TUNNEL_CODES;

  const 교량있음 = !!(input.교량연장 || input.교량개소);
  const 터널있음 = !!(input.터널연장 || input.터널개소);

  const reductionByLabel = {};
  reductionRows.forEach((r) => { reductionByLabel[r.업무구분] = r; });

  // BIM설계 적용 시에만 발생하는 전용 신설 업무(bimOnly) — simple 그룹에는 이 플래그가 붙은 행
  // 자체가 없어 필터가 항상 통과한다.
  const effectiveRows = criteriaRows.filter((row) => !row.bimOnly || input.BIM적용);

  return effectiveRows.map((row) => {
    const baseGrades = input.BIM적용 && row.grades_bim ? row.grades_bim : row.grades;

    const reduction = reductionByLabel[row.업무구분];
    const adjustedGrades = {};
    const reductionNotes = [];
    GRADES.forEach((g) => {
      let base = Number(baseGrades[g]) || 0;
      if (reduction) {
        if (!교량있음 && reduction.교량없을때 && reduction.교량없을때[g]) {
          base = Math.max(0, round2(base - reduction.교량없을때[g]));
          reductionNotes.push("교량없음 차감");
        }
        if (!터널있음 && reduction.터널없을때 && reduction.터널없을때[g]) {
          base = Math.max(0, round2(base - reduction.터널없을때[g]));
          reductionNotes.push("터널없음 차감");
        }
      }
      adjustedGrades[g] = base;
    });

    const code = row.환산계수;
    let envFactor;
    let note = "";
    if (code === "⑦⑧") {
      // "구조 및 수리계산서"(교량·터널 둘 다에 걸림) — road와 동일한 단순화: 교량·터널 중
      // 하나라도 있으면 1.0(보정계수만 적용), 둘 다 없으면 0.
      envFactor = 교량있음 || 터널있음 ? 1 : 0;
      note = "교량·터널 중 하나라도 있으면 반영(가중치 미세분 — 추후 정교화 필요)";
    } else if (typeof code === "number" && code > 0) {
      envFactor = resolver(code, row.phase);
      if (bridgeCodes.includes(code) && !교량있음) envFactor = 0;
      if (tunnelCodes.includes(code) && !터널있음) envFactor = 0;
    } else {
      envFactor = 1; // 환산계수 없음(표에 빈칸으로 남은 행 — "교량설계(100m)"처럼 적용수량만 있고 배율 공식이 없는 경우)
    }

    let 보정계수값 = 1;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key] && corr[key] != null) 보정계수값 *= corr[key];
    });
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2(adjustedGrades[g] * multiplier);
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
      비고: [note, reductionNotes.length ? `(${[...new Set(reductionNotes)].join(", ")})` : ""].filter(Boolean).join(" "),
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

function formatLength(km) {
  return `${Number(km).toLocaleString("ko-KR")}km`;
}

module.exports = {
  GRADES,
  VARIANTS,
  SIMPLE_VARIANTS,
  COMPLEX_VARIANTS,
  WAGE_FIELD,
  CORR_VALUES,
  collectionName,
  reductionCollectionName,
  fetchCriteriaRows,
  fetchReductionRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatLength,
  isComplex,
};
