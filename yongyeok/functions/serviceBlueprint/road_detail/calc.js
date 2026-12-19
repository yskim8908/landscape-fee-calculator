// 도로 실시설계 대행비 산정 — 「건설엔지니어링 대가 등에 관한 기준」[별표1]
// "제1장 도로분야 설계 투입인원수 산정기준 1-3 실시설계"를 그대로 코드로 옮긴 것.
// 환경·교통·관로세척보다 구조가 복잡한 이유 두 가지:
//  ① 환산계수 코드가 하나의 표 안에 여러 개(①~⑧)이고 공식도 전부 다르다(총연장 지수함수,
//     교량·터널은 경간장/방재등급별 구성비를 가중합산).
//  ② 교량·터널은 "개소"와 "연장(100m/km)" 두 기준이 따로 있어 criteria 한 항목이 사실은
//     criteria 두 줄(단위가 다른)로 쪼개져 있다 — data/criteria/*.json에 이미 그렇게 분리해 저장함.
// 사용자 결정(2026-12-06): ①②번(교량·터널 경간장/방재등급 구성, BIM 토글)은 최대한 정확하게
// 반영, ③출입시설 중 "인터체인지"는 품셈 원문도 "※별도산정"이라 이번 MVP에서는 제외(한 줄
// 안내만 남기고 별도 검토 예정).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
// 교통·관로세척과 같은 사유 — 도로 전용 분야 컬럼이 노임단가 고시에 없어 "건설"로 지정.
const WAGE_FIELD = "건설";

async function fetchCriteriaRows(db) {
  const snap = await db.collection("pumsem_road_detail_criteria").orderBy("order").get();
  return snap.docs.map((d) => d.data());
}

// "교량이나 터널이 없는 경우에는 기준인원수에서 다음 기준인원수를 감하여야 한다" 차감표 —
// 2026-12-06 최초 구현 때는 누락했다가, 도로군 나머지 4단계(2026-12-11)를 만들면서 그 단계들
// 원문에도 전부 있는 걸 보고 이 표가 실시설계 품셈에도 있다는 걸 재확인해 뒤늦게 추가함
// (serviceBlueprint/road/calc.js와 동일한 해석 — 곱하기 "전" 기준인원수에서 뺀다).
async function fetchReductionRows(db) {
  const snap = await db.collection("pumsem_road_detail_reduction").get();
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

// 총연장(km) 기반 지수형 환산계수 — ①(총연장-km), ⑤(연약지반연장), ⑥(도로연장)이 전부
// "1km 미만이면 그대로, 1km 이상이면 1+α*(L-1)" 모양을 공유한다(α 공식만 다름).
// ①만 "α = 기준 - 0.005*L"로 길이에 따라 α 자체가 줄어들고, ⑤⑥은 α가 phase별 고정값이다.
function lengthFactor(L, alpha) {
  const length = Number(L) || 0;
  if (length < 1) return round3(length);
  return round3(1 + alpha * (length - 1));
}

const PHASE_ALPHA_1 = { 조사: 0.6, 계획: 0.7, 설계: 0.8, 성과품작성: 0.6 }; // α = 기준 - 0.005*L
function factor1(총연장, phase) {
  const L = Number(총연장) || 0;
  const base = PHASE_ALPHA_1[phase] ?? 0.6;
  return lengthFactor(L, base - 0.005 * L);
}

const PHASE_ALPHA_FIXED = { 조사: 0.6, 계획: 0.7, 설계: 0.8, 성과품작성: 0.6 }; // ⑤⑥ 공통
function factor5or6(L, phase) {
  return lengthFactor(L, PHASE_ALPHA_FIXED[phase] ?? 0.6);
}

// ②총연장(식) — "5km 미만=1, 5km 이상=1+(L-5)*0.05"
function factor2(총연장) {
  const L = Number(총연장) || 0;
  if (L < 5) return 1;
  return round3(1 + (L - 5) * 0.05);
}

// ③교량연장(100m 단위, 경간장 구성비 가중합산) / ④터널연장(km, 방재등급 구성비 가중합산)
// — 사용자가 "최대한 정확하게" 요청해서, 경간장(또는 방재등급)별 연장을 각각 입력받아
// 그대로 가중합산한다(구성비를 하나의 평균 계수로 뭉개지 않음).
function factor3_bridgeLength({ A50 = 0, B20to50 = 0, C20under = 0 }) {
  return round3(1.0 * A50 + 0.9 * B20to50 + 0.7 * C20under);
}
function factor4_tunnelLength({ G1 = 0, H2 = 0, I3 = 0 }) {
  return round3(1.0 * G1 + 0.8 * H2 + 0.7 * I3);
}

// ⑦교량개소 / ⑧터널개소 — 같은 범위(경간장·방재등급)의 개소가 2개 이상이면 "유사구조물"
// 할인(환산개소 = 0.2+0.8×개소, 터널은 0.2+0.7×개소)을 먼저 적용한 뒤 가중합산한다.
function similarStructureCount(count, discountRate) {
  const n = Number(count) || 0;
  if (n >= 2) return round3(0.2 + discountRate * n);
  return n;
}
function factor7_bridgeCount({ D50 = 0, E20to50 = 0, F20under = 0 }) {
  const Dp = similarStructureCount(D50, 0.8);
  const Ep = similarStructureCount(E20to50, 0.8);
  const Fp = similarStructureCount(F20under, 0.8);
  return round3(1.0 * Dp + 0.8 * Ep + 0.6 * Fp);
}
function factor8_tunnelCount({ J1 = 0, K2 = 0, L3 = 0 }) {
  const Jp = similarStructureCount(J1, 0.7);
  const Kp = similarStructureCount(K2, 0.7);
  const Lp = similarStructureCount(L3, 0.7);
  return round3(1.0 * Jp + 0.9 * Kp + 0.7 * Lp);
}

// 보정계수(도로등급/공사성격/지역특성/차로수) — 실시설계(1-3) 표 기준 배율.
// 구간이 혼재된 노선은 "연장 기준 가중평균 적용"이라고 원문에 있으나, 이번 MVP는
// 노선 전체가 균일한 조건이라고 가정하고 단일 선택값만 받는다(2026-12-06, 질문 과다를
// 피하기 위한 범위 결정 — 추후 구간별 입력으로 고도화 가능, §보조창 설계와 연결 예정).
const CORR_VALUES = {
  도로등급: { 일반국도: 1.0, 고속국도: 1.3, 지방도이하: 0.7 }, // 2026-12-19 수정: 원본("8번" 폴더) 이미지는 0.7인데 0.8로 잘못 입력돼 있었음
  공사성격: { 신설: 1.0, 확장: 1.3, 단순확장: 0.6, 시설개량: 0.2 },
  지역특성: { 지방: 1.0, 도시: 1.4 },
  차로수: { "2차로": 0.6, "4차로": 1.0, "6차로": 1.3, "8차로이상": 1.5 },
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

// 환산계수 코드별로 "이 항목에 적용할 배율"을 계산해서 돌려준다.
// bridge/tunnel 구간 입력(경간장별 연장·개소)이 없으면(교량·터널이 아예 없는 과업) 0 처리 —
// 실제 "차감표"(교량·터널 없을 때 감소기준인원수)는 별도 데이터로 처리한다(아래 REDUCTION 참고).
function resolveEnvironmentFactor(code, phase, input) {
  switch (code) {
    case 1:
      return factor1(input.노선연장, phase);
    case 2:
      return factor2(input.노선연장);
    case 3:
      return factor3_bridgeLength(input.교량연장 || {});
    case 4:
      return factor4_tunnelLength(input.터널연장 || {});
    case 5:
      return factor5or6(input.연약지반연장, phase);
    case 6:
      return factor5or6(input.노선연장, phase); // "도로연장" — 교량·터널 구간 제외 노선 전체연장을 그대로 사용(단순화, 아래 비고 참고)
    case 7:
      return factor7_bridgeCount(input.교량개소 || {});
    case 8:
      return factor8_tunnelCount(input.터널개소 || {});
    default:
      return 1; // 환산계수 없음(0) 또는 "⑦⑧"처럼 복합 코드는 별도 처리(아래 참고)
  }
}

// criteriaRows(54개 criteria 줄) × input → 등급별 "최종 인원수"(환산계수×보정계수 적용,
// BIM 적용 시 grades_bim 사용) 배열을 돌려준다. 다른 바구니의 computeCriteriaResult와
// 역할은 같되, criteriaRows 한 줄이 "교량(개소)"/"교량(연장)"처럼 이미 분리돼 있어서
// 항목 단위로 환산계수 코드가 다를 수 있다는 점만 다르다.
function computeCriteriaResult(criteriaRows, input, reductionRows = []) {
  const corr = computeCorrectionFactors(input);
  const 교량있음 = !!(input.교량연장 || input.교량개소);
  const 터널있음 = !!(input.터널연장 || input.터널개소);

  const reductionByLabel = {};
  reductionRows.forEach((r) => { reductionByLabel[r.업무구분] = r; });

  return criteriaRows.map((row) => {
    const rawGrades = input.BIM적용 && row.grades_bim ? row.grades_bim : row.grades;

    // 차감표 적용 — "기준인원수에서 다음 기준인원수를 감하여야 한다"를 곱셈 "전" 기준인원수에서
    // 빼는 것으로 해석(road/calc.js와 동일한 해석, 발주기관 질의 전까지 유지).
    const reduction = reductionByLabel[row.업무구분];
    const baseGrades = {};
    GRADES.forEach((g) => {
      let base = Number(rawGrades[g]) || 0;
      if (reduction) {
        if (!교량있음 && reduction.교량없을때 && reduction.교량없을때[g]) base = Math.max(0, round2(base - reduction.교량없을때[g]));
        if (!터널있음 && reduction.터널없을때 && reduction.터널없을때[g]) base = Math.max(0, round2(base - reduction.터널없을때[g]));
      }
      baseGrades[g] = base;
    });

    const code = row.환산계수;

    // "⑦⑧"처럼 복합 코드(구조및수리계산서 — 교량·터널·지하차도 전부에 걸림)는 단순화해서
    // 교량·터널·지하차도 중 하나라도 있으면 1.0(보정계수만 적용), 셋 다 없으면 0으로 처리한다
    // — 정교한 가중치가 공식에 안 나와 있어 사용자 확인 후 정교화 필요(아래 비고에 명시).
    let envFactor;
    let note = "";
    if (code === "⑦⑧") {
      const 지하차도있음 = !!input.지하차도포함;
      envFactor = 교량있음 || 터널있음 || 지하차도있음 ? 1 : 0;
      note = "교량·터널·지하차도 중 하나라도 있으면 반영(가중치 미세분 — 추후 정교화 필요)";
    } else if (typeof code === "number" && code > 0) {
      envFactor = resolveEnvironmentFactor(code, row.phase, input);
      // 교량·터널 전용 코드(③④⑦⑧)인데 해당 구조물 자체가 없는 과업이면 0으로 처리
      if ((code === 3 || code === 7) && !교량있음) envFactor = 0;
      if ((code === 4 || code === 8) && !터널있음) envFactor = 0;
    } else {
      envFactor = 1; // 환산계수 없음(0) — 보정계수만 적용되거나 아예 고정값
    }

    let multiplier = envFactor;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key]) multiplier *= corr[key];
    });

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(baseGrades[g]) || 0;
      grades[g] = round2(base * multiplier);
    });

    return {
      phase: row.phase,
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      적용배율: round3(multiplier),
      비고: note,
    };
  });
}

// criteriaResult × 노임단가 → 등급별 금액 합계(직접인건비). 다른 바구니와 동일 패턴
// (기준×배율을 소수 2자리로 반올림한 뒤 단가를 곱한다는 운영 규칙을 그대로 따름).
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
  WAGE_FIELD,
  CORR_VALUES,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
  formatLength,
};
