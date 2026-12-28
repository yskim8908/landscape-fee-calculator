// 전기설비 엔지니어링 표준품셈(2023.01 공표, 산업통상자원부)을 그대로 코드로 옮긴 것.
// 목차(제1장 총칙 / 제2장 전기설비 진단 / 제3장 전력계통 분석 / [부록] 전기설비 안전관리
// 직접인건비 산정기준) 확인 결과, "투입인원수 산정기준 + 환산계수(+보정계수)"가 독립적으로
// 정의된 소분류(variant)는 정확히 2개다 — 예상했던 것과 일치:
//   - diagnosis      = 제2장 "전기설비 진단" (69개 기본업무, 환산계수 16종, 보정계수 4축)
//   - systemAnalysis = 제3장 "전력계통 분석" (11개 기본업무, 환산계수 8종, 보정계수 1축)
// [부록] "전기설비 안전관리 직접인건비 산정기준"은 품셈 원문에 "본 부록은 표준품셈이 아니며,
// 의견 또는 질의의 대상이 아니다"라고 명시돼 있어, 이번 바구니 작업 범위에서 완전히 제외했다
// (JSON/코드 어디에도 부록 데이터 없음 — 향후 별도 과제로 보류, `용역청사진 통합 메모.md` 기록 대상).
//
// GRADES: 기술사/특급기술자/고급기술자/중급기술자/초급기술자 5등급 — 기존 dam/road류와 동일.
// WAGE_FIELD = "전기" — 노임단가 분야 확정(2026-12-25 사용자 확정 지시, 확인 필요 아님).
//
// 조건부로 통째로 빠지는 행은 없다(ruralMaintenance의 "이전지구" 같은 전제조건이 이 품셈엔
// 없음) — 그래서 filterApplicableRows()는 별도로 두지 않았고, 수량을 0으로 두면 해당 행의
// 환산계수가 0이 되어 자연히 투입인원수 0으로 떨어지는 방식으로 "미해당"을 표현한다.
//
// ── 확인 필요 1 (사용자 지시로 이미 확정, 기록용 주석) ──
// 제2장 보정계수 ㉮"설비전압" 표에 "설비전압 < 154kV, 1.0" / "설비전압 ≥ 54kV, 1.5"로 기준
// 전압이 행마다 다르게(154 / 54) 적혀 있다(이미지로 원문 직접 대조 확인,
// assets/diagnosis/환산계수_보정계수/2.png). 사용자가 "둘 다 154인 것 같다, 54는 154의 오기로
// 판단하고 154로 쓰되 주석을 남기라"고 확정(2026-12-25) — 아래 resolveVoltageFactor()에서
// 기준값을 154로 반영했다. **품셈 원문에는 54로 적혀 있으나 오기로 판단, 154로 반영함.**
//
// ── 확인 필요 2 ──
// 계전요소수 보정계수의 임계조건이 제2장(㉱)과 제3장(㉮)에서 서로 다르게 표기돼 있다 —
// 제2장: "N ≤ 5, 1.0 / N > 5, N×0.1+0.5", 제3장: "N < 5, 1.0 / N ≥ 5, N×0.1+0.5" (경계값 5의
// 포함 방향이 반대). 오타인지 실제로 각 장마다 다른 기준인지 품셈 원문상 구분할 근거가 없어
// 원문 표기 그대로 각각 반영했다(아래 resolveRelayElementFactor 2곳 참고) — 최종 확정은 사람 확인 필요.
//
// ── 확인 필요 3 ──
// 제2장 14.1 "전력품질 분석" 업무는 원문 주석에 "시험항목(플리커, 노이즈, dip, swell 등)의
// 특성에 따라 발주처와 협의하여 대가를 산정한다"고 돼 있다. 품셈 기준인원수(0.02/0.10/0.10)를
// 기본값으로 그대로 반영했지만, 실제로는 시험항목에 따라 협의가 필요한 항목이라는 점을
// criteria JSON의 "정의" 필드에 주석으로 남겨뒀다(계산 로직 자체는 건드리지 않음).
//
// ── 확인 필요 4 ──
// 제2장 ㉰"계전기 종류" 보정계수 표의 "※ 비범용성 계전기의 경우 발주처와 별도 협의하여
// 산정한다"는 예외 규정은 수치화할 기준이 없어 코드에 반영하지 않았다(아날로그/디지털 2택1만
// 구현). 비범용성 계전기 케이스는 발주처 협의 영역으로 남겨둔다.

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const VARIANTS = ["diagnosis", "systemAnalysis"];
const WAGE_FIELD = "전기"; // 2026-12-25 사용자 확정

function collectionName(variant) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  return `pumsem_electrical_engineering_criteria_${variant}`;
}

// 화이트리스트 금지 — 문서 전체를 펼쳐 담고 타입 변환이 필요한 필드만 덮어쓴다(2026-12-19 전수
// 통일 규칙, §42 "정의" 필드 누락 사고 재발방지).
async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    return {
      ...data,
      단위: data.단위 || "",
      grades: data.grades || {},
      환산계수: Number(data.환산계수) || 0,
      보정설비전압: !!data.보정설비전압,
      보정환경조건: !!data.보정환경조건,
      보정계전기종류: !!data.보정계전기종류,
      보정계전요소수: !!data.보정계전요소수,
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

function round2(x) {
  return Math.round(x * 100) / 100;
}
function round3(x) {
  return Math.round(x * 1000) / 1000;
}

// ============================================================================
// 제2장 전기설비 진단 (variant: "diagnosis")
// ============================================================================
// 환산계수 — ①식=1.0 고정, ②~⑯은 전부 "N"(해당 설비군의 수량) 단순 비례.
// 코드값(①=1 … ⑯=16)은 criteria JSON의 "환산계수" 필드에 정수로 저장돼 있고, 실제 수량은
// 호출부가 input.N[코드] 형태로 넘긴다(여러 품목이 같은 코드를 공유 — 예: 2.1~2.9는 전부
// 코드③=전력케이블 회로수 하나를 공유).
function resolveDiagnosisAlpha(code, N) {
  if (code === 1) return 1.0; // ① 식: 1.0 고정
  return round3(Math.max(0, Number(N) || 0));
}

// ㉮ 설비전압 — 확인 필요 1 참고(원문 54kV를 154로 반영).
function resolveVoltageFactor(설비전압kV) {
  const V = Number(설비전압kV) || 0;
  return V >= 154 ? 1.5 : 1.0;
}

// ㉯ 환경조건 — 일반/고소/밀폐장소 3택1.
function resolveEnvironmentFactor(환경조건) {
  if (환경조건 === "고소") return 1.2;
  if (환경조건 === "밀폐장소") return 1.5;
  return 1.0; // 일반(기본값)
}

// ㉰ 계전기 종류 — 아날로그/디지털 2택1.
function resolveRelayTypeFactor(계전기종류) {
  return 계전기종류 === "디지털" ? 1.5 : 1.0;
}

// ㉱ 계전 요소수 — 제2장 기준: N ≤ 5 → 1.0, N > 5 → N×0.1+0.5 (확인 필요 2 참고).
function resolveRelayElementFactorCh2(계전요소수) {
  const N = Math.max(0, Number(계전요소수) || 0);
  return N <= 5 ? 1.0 : round3(N * 0.1 + 0.5);
}

/**
 * input(diagnosis): {
 *   N: { 2:개소수, 3:회로수, 4:BAY수, 5:변압기수, 6:차단기수, 7:보호계전기수, 8:CT수, 9:PT수,
 *        10:피뢰서지흡수기수, 11:피뢰설비개소수, 12:커패시터대수, 13:접지설비개소수,
 *        14:비상발전기대수, 15:전력품질개소수, 16:회전기대수 },
 *   설비전압: number(kV), 환경조건: "일반"|"고소"|"밀폐장소",
 *   계전기종류: "아날로그"|"디지털", 계전요소수: number
 * }
 */
function computeDiagnosisResult(criteriaRows, input) {
  const N = input.N || {};
  const voltageFactor = resolveVoltageFactor(input.설비전압);
  const envFactor = resolveEnvironmentFactor(input.환경조건);
  const relayTypeFactor = resolveRelayTypeFactor(input.계전기종류);
  const relayElementFactor = resolveRelayElementFactorCh2(input.계전요소수);

  return criteriaRows.map((row) => {
    const 환산계수값 = resolveDiagnosisAlpha(row.환산계수, N[row.환산계수]);
    let 보정계수값 = 1;
    if (row.보정설비전압) 보정계수값 *= voltageFactor;
    if (row.보정환경조건) 보정계수값 *= envFactor;
    if (row.보정계전기종류) 보정계수값 *= relayTypeFactor;
    if (row.보정계전요소수) 보정계수값 *= relayElementFactor;
    보정계수값 = round3(보정계수값);
    const 적용배율 = round3(환산계수값 * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(row.grades[g]) || 0;
      grades[g] = base <= 0 ? 0 : round2(base * 적용배율);
    });

    const 비고 = [
      `환산계수${row.환산계수 || "없음"}`,
      row.보정설비전압 ? `설비전압×${voltageFactor}` : null,
      row.보정환경조건 ? `환경조건×${envFactor}` : null,
      row.보정계전기종류 ? `계전기종류×${relayTypeFactor}` : null,
      row.보정계전요소수 ? `계전요소수×${relayElementFactor}` : null,
    ].filter(Boolean).join(", ");

    // 환산계수/보정계수는 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      환산계수: 환산계수값,
      보정계수: 보정계수값,
      적용배율,
      비고,
    };
  });
}

// ============================================================================
// 제3장 전력계통 분석 (variant: "systemAnalysis")
// ============================================================================
// 환산계수 — 코드③(보호계전기 대수)·⑦(개소수)은 "N" 단순 비례, 나머지(①②④⑤⑥⑧, 전부
// "회로수/대/배·분전반수" 계열)는 1≤N<100 → N^0.95, N≥100 → 80×(N/100)^0.80 로 동일한 체감
// 함수를 공유한다(원문 이미지 assets/systemAnalysis/환산계수_보정계수/1.png 직접 대조 확인).
const SYSTEM_ANALYSIS_IDENTITY_CODES = [3, 7];

function resolveSystemAnalysisAlpha(code, N) {
  const n = Math.max(0, Number(N) || 0);
  if (SYSTEM_ANALYSIS_IDENTITY_CODES.includes(code)) return round3(n);
  if (n < 100) return round3(Math.pow(n, 0.95));
  return round3(80 * Math.pow(n / 100, 0.8));
}

// ㉮ 계전 요소수 — 제3장 기준: N < 5 → 1.0, N ≥ 5 → N×0.1+0.5 (확인 필요 2 참고, 제2장과
// 경계조건 방향이 반대라 별도 함수로 분리했다).
function resolveRelayElementFactorCh3(계전요소수) {
  const N = Math.max(0, Number(계전요소수) || 0);
  return N < 5 ? 1.0 : round3(N * 0.1 + 0.5);
}

/**
 * input(systemAnalysis): {
 *   N: { 1:회로수(변압기+케이블+전동기+발전기 대수 합), 2:계전기대수, 3:보호계전기대수,
 *        4:회로수(1+부하설비수), 5:전동기대수, 6:배·분전반수, 7:개소수(접지설계 대상),
 *        8:회로수(1+고조파발생원수) },
 *   계전요소수: number
 * }
 */
function computeSystemAnalysisResult(criteriaRows, input) {
  const N = input.N || {};
  const relayElementFactor = resolveRelayElementFactorCh3(input.계전요소수);

  return criteriaRows.map((row) => {
    const 환산계수값 = resolveSystemAnalysisAlpha(row.환산계수, N[row.환산계수]);
    const 보정계수값 = row.보정계전요소수 ? round3(relayElementFactor) : 1;
    const 적용배율 = round3(환산계수값 * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(row.grades[g]) || 0;
      grades[g] = base <= 0 ? 0 : round2(base * 적용배율);
    });

    const 비고 = [
      `환산계수${row.환산계수 || "없음"}`,
      row.보정계전요소수 ? `계전요소수×${relayElementFactor}` : null,
    ].filter(Boolean).join(", ");

    // 환산계수/보정계수는 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      업무구분: row.업무구분,
      세부항목: "",
      단위: row.단위,
      grades,
      환산계수: 환산계수값,
      보정계수: 보정계수값,
      적용배율,
      비고,
    };
  });
}

// variant에 따라 분기하는 단일 진입점 — index.js는 이 함수 하나만 호출하면 된다.
function computeCriteriaResult(variant, criteriaRows, input) {
  if (variant === "diagnosis") return computeDiagnosisResult(criteriaRows, input);
  if (variant === "systemAnalysis") return computeSystemAnalysisResult(criteriaRows, input);
  throw new Error(`알 수 없는 variant입니다: ${variant}`);
}

// criteriaResult × 노임단가(전기) × 기간(기본 1일) → 직접인건비. 기존 바구니들과 동일한 패턴.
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
  WAGE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  resolveDiagnosisAlpha,
  resolveVoltageFactor,
  resolveEnvironmentFactor,
  resolveRelayTypeFactor,
  resolveRelayElementFactorCh2,
  resolveSystemAnalysisAlpha,
  resolveRelayElementFactorCh3,
  computeCriteriaResult,
  computeLaborCost,
};
