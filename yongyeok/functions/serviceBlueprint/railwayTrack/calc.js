// 철도궤도(기본설계/실시설계/기본및실시설계) 대행비 산정 —
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] "제3장 철도궤도분야 설계 투입인원수 산정기준"
// 3-1~3-3을 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 18~20번 폴더 PNG 이미지 직접 대조).
//
// railway(철도 노반) 바구니와 달리 이 바구니는:
//   1. 교량·터널 개념이 아예 없다 — "교량·터널 없을 때 차감표" 자체가 원본에 없어서 reduction
//      기능을 통째로 뺐다(fetchReductionRows 없음).
//   2. 환산계수 공식(①~⑦)이 variant(basic/detail/basic_detail) 전부 완전히 동일하다(이미지
//      직접 대조로 확인) — ①노선연장 공식만 phase별 α가 "조사·성과품작성 공유" 패턴이라는 점이
//      railway(노반)의 "조사·설계 공유" 패턴과 다르다.
//   3. "정거장개소"(⑥)·"시종착개소"(⑦)는 road/railway의 "유사구조물 할인(0.2+할인율×개소)"과
//      전혀 다른 모양이다 — 여객용/화물용/도시철도용 정거장을 가중치(1.0/1.2/0.5)로 합산한 뒤,
//      그 합산값(raw) 자체가 1.2 이상일 때만 "0.2+0.5×raw"로 할인한다(raw가 아니라 원시
//      개소수에 할인을 적용하는 게 아님 — 이미지 "나." 표에 그렇게 명시돼 있다).
//   4. basic(기본설계)에는 없고 detail·basic_detail(실시설계·기본및실시설계)에만 있는 보정계수가
//      2개 더 있다: "열차운영계획(TPS 유무)"(유=1/무=0, "기초열차운행(TPS)" 행에만 적용)와
//      "궤도형식"(BIM 개방형 포맷 행에만 적용, 콘크리트전용=1/혼합=1/자갈전용=0.6) — 후자는
//      사용자에게 따로 묻지 않고 자갈궤도연장·콘크리트궤도연장 입력값으로부터 자동 판정한다.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설";

const VARIANTS = ["basic", "detail", "basic_detail"];
// TPS유무·궤도형식 보정계수는 이 두 variant에만 존재(이미지 "나." 표에 basic은 이 두 항목 자체가 없음).
const VARIANTS_WITH_TPS = ["detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_railwaytrack_criteria_${variant}`;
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

function lengthFactorDependent(L, base, slope) {
  const length = Number(L) || 0;
  if (length < 1) return round3(length);
  const alpha = base - slope * length;
  return round3(1 + alpha * (length - 1));
}

// ①노선연장(km) — 조사·성과품작성 단계가 같은 α(0.5)를 공유하는 게 railway(노반)과 다른 점.
const FACTOR1_ALPHA = { 조사: 0.5, 성과품작성: 0.5, 계획: 0.6, 설계: 0.7 };
function factor1(L, phase) {
  const alpha = FACTOR1_ALPHA[phase] ?? FACTOR1_ALPHA.조사;
  return lengthFactorDependent(L, alpha, 0.002);
}
// ②노선연장(식) — road/railway(노반)의 slope 0.05와 달리 이 바구니는 0.002로 훨씬 완만하다
// (이미지 "나." 표에 명시된 그대로 — 궤도분야는 노선연장이 늘어도 "식" 단위 업무 배율이 거의
// 늘지 않는다는 뜻으로 해석됨).
function factor2_formula(L) {
  const length = Number(L) || 0;
  if (length < 5) return 1;
  return round3(1 + (length - 5) * 0.002);
}
// ③자갈궤도연장(km) — 길이 자체(자갈궤도연장)가 공식의 L과 α 양쪽에 다 쓰인다.
const GRAVEL_ALPHA = { 계획: 0.5, 설계: 0.6, 성과품작성: 0.4 };
function gravelFactor(L, phase) {
  const alpha = GRAVEL_ALPHA[phase] ?? GRAVEL_ALPHA.계획;
  return lengthFactorDependent(L, alpha, 0.003);
}
// ④콘크리트궤도연장(km)
const CONCRETE_ALPHA = { 계획: 0.8, 설계: 0.9, 성과품작성: 0.7 };
function concreteFactor(L, phase) {
  const alpha = CONCRETE_ALPHA[phase] ?? CONCRETE_ALPHA.계획;
  return lengthFactorDependent(L, alpha, 0.002);
}
// ⑤궤도철거연장(km) — 계획단계에는 이 코드를 쓰는 업무 자체가 없어 설계·성과품작성 두 phase만 있음.
const REMOVAL_ALPHA = { 설계: 0.5, 성과품작성: 0.3 };
function removalFactor(L, phase) {
  const alpha = REMOVAL_ALPHA[phase] ?? REMOVAL_ALPHA.설계;
  return lengthFactorDependent(L, alpha, 0.002);
}
// ⑥정거장개소 — a(여객용)*1.0 + b(화물용, 여객+화물겸용 포함)*1.2 + c(도시철도용)*0.5를 구한 뒤,
// 그 합(raw)이 1.2 미만이면 그대로, 1.2 이상이면 "0.2+0.5×raw"로 할인한다.
function stationFactor({ passenger = 0, freight = 0, urban = 0 } = {}) {
  const raw = 1.0 * (Number(passenger) || 0) + 1.2 * (Number(freight) || 0) + 0.5 * (Number(urban) || 0);
  if (raw < 1.2) return round3(raw);
  return round3(0.2 + 0.5 * raw);
}
// ⑦시종착개소 — d(일반철도)*1.0 + e(도시철도)*0.3, 할인 없음.
function terminalFactor({ general = 0, urban = 0 } = {}) {
  const raw = 1.0 * (Number(general) || 0) + 0.3 * (Number(urban) || 0);
  return round3(raw);
}

function resolveCode(code, phase, input) {
  switch (code) {
    case 1: return factor1(input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return gravelFactor(input.자갈궤도연장, phase);
    case 4: return concreteFactor(input.콘크리트궤도연장, phase);
    case 5: return removalFactor(input.궤도철거연장, phase);
    case 6: return stationFactor(input.정거장개소 || {});
    case 7: return terminalFactor(input.시종착개소 || {});
    default: return 1;
  }
}

// ── 보정계수 ──────────────────────────────────────────────────────────────────────
const CORR_BASE_TABLE = {
  철도유형: { 고속철도: 1.3, "일반철도(복선)": 1.0, "일반철도(단선)": 0.8 },
  공사성격: { 신설: 1.0, 개량: 1.2 },
  지역특성: { 일반부: 1.0, 도시부: 1.3 },
};
const TPS_TABLE = { 유: 1, 무: 0 };
const TRACK_TYPE_TABLE = { 콘크리트: 1, 혼합: 1, 자갈: 0.6 };

function CORR_VALUES_FOR(variant) {
  const table = { ...CORR_BASE_TABLE };
  if (VARIANTS_WITH_TPS.includes(variant)) {
    table.TPS유무 = TPS_TABLE;
    table.궤도형식 = TRACK_TYPE_TABLE;
  }
  return table;
}
const CORR_VALUES = Object.fromEntries(VARIANTS.map((v) => [v, CORR_VALUES_FOR(v)]));

function deriveTrackType(input) {
  const gravel = Number(input.자갈궤도연장) > 0;
  const concrete = Number(input.콘크리트궤도연장) > 0;
  if (gravel && concrete) return "혼합";
  if (concrete) return "콘크리트";
  return "자갈";
}

function computeCorrectionFactors(variant, input) {
  const table = CORR_VALUES_FOR(variant);
  const out = {};
  for (const key of Object.keys(table)) {
    if (key === "궤도형식") {
      out[key] = table[key][deriveTrackType(input)] ?? 1.0;
    } else if (key === "TPS유무") {
      out[key] = table[key][input.TPS유무 ? "유" : "무"] ?? 0;
    } else {
      out[key] = table[key][input[key]] ?? 1.0;
    }
  }
  return out;
}

// ── criteriaRows × input → 등급별 "최종 인원수" ─────────────────────────────────────
function computeCriteriaResult(variant, criteriaRows, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(variant, input);

  const effectiveRows = criteriaRows.filter((row) => !row.bimOnly || input.BIM적용);

  return effectiveRows.map((row) => {
    const baseGrades = input.BIM적용 && row.grades_bim ? row.grades_bim : row.grades;

    const code = row.환산계수;
    const envFactor = typeof code === "number" && code > 0 ? resolveCode(code, row.phase, input) : 1;

    let 보정계수값 = 1;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key] && corr[key] != null) 보정계수값 *= corr[key];
    });
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2((Number(baseGrades[g]) || 0) * multiplier);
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
  VARIANTS_WITH_TPS,
  WAGE_FIELD,
  CORR_VALUES,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatLength,
};
