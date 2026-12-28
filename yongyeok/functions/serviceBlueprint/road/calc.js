// 도로(타당성조사/기본설계/실시설계/타당성조사및기본설계/기본설계및실시설계) 대행비 산정 —
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] "제1장 도로분야 설계 투입인원수 산정기준"
// 1-1/1-2/1-3/1-4/1-5를 코드로 옮긴 것.
//
// "1-3 실시설계"는 원래 road_detail 모듈이 별개 바구니로 따로 처리하고 있었다(1-1·1-2·1-4·1-5를
// 나중에 추가할 때 "이미 라이브로 쓰이던 기능을 건드렸다가 깨뜨리지 말자"는 이유로 일부러 합치지
// 않음). 사용자가 "도로 설계의 한 단계일 뿐인데 코드만 둘로 쪼개져 있어 UI에서도 따로 노는 게
// 이상하다"고 지적해 variant "detail"로 병합했다(2026-12-13). 대조해보니 보정계수(도로등급
// "지방도이하"=0.8, 결합표/basic_detail은 0.7) 한 값만 빼고 환산계수 공식·가중치·차감표 해석까지
// 전부 road_detail=basic_detail과 완전히 동일했다 — 애초에 road.js 쪽 주석들이 여기저기서
// "basic_detail(=road_detail)"이라고 밝혀둔 그대로였다. Firestore 컬렉션은 재시딩 없이 road_detail이
// 쓰던 기존 컬렉션(pumsem_road_detail_criteria/_reduction)을 그대로 재사용한다(아래
// collectionName/reductionCollectionName의 "detail" 특례 참고).
//
// waterworks처럼 공식을 COARSE/FINE 두 그룹으로 묶을 수 없었다 — variant마다 phase별 α값,
// 교량·터널 가중치, 보정계수 수치가 서로 다르게 나왔다(근거: _staging/<variant>/formulas.md,
// 백그라운드 조사 4건+원본 이미지 교차검증, 2026-12-11). 그래서 variant별 상수 테이블을 그대로
// 나열하는 방식으로 구현했다 — 억지로 공식을 하나로 합치면 오히려 틀린 값이 나올 위험이 크다.
//
// "교량·터널이 없는 경우 감소기준인원수"(차감표) — 원문 "기준인원수에서 다음 기준인원수를 감하여야
// 한다"는 문구를, 환산계수·보정계수를 곱하기 "전"의 기준인원수(grades)에서 빼는 것으로 해석해
// 구현했다(적용배율을 곱한 "이후" 금액에서 빼는 해석도 가능하나, "기준인원수"라는 표현이 원표의
// grades 열을 가리키는 것으로 보여 이 해석을 택함 — 발주기관 질의 전까지는 이 해석을 유지).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설"; // 도로 전용 노임단가 컬럼이 고시에 없어 "건설"로 지정.

const VARIANTS = ["feasibility", "basic", "detail", "feasibility_basic", "basic_detail"];

function collectionName(variant) {
  // "detail"(실시설계)은 옛 road_detail 바구니가 쓰던 컬렉션을 재시딩 없이 그대로 재사용한다.
  if (variant === "detail") return "pumsem_road_detail_criteria";
  return `pumsem_road_criteria_${variant}`;
}
function reductionCollectionName(variant) {
  if (variant === "detail") return "pumsem_road_detail_reduction";
  return `pumsem_road_reduction_${variant}`;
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
function lengthFactorFixed(L, alpha) {
  const length = Number(L) || 0;
  if (length < 1) return round3(length);
  return round3(1 + alpha * (length - 1));
}
function lengthFactorDependent(L, base, slope) {
  const length = Number(L) || 0;
  if (length < 1) return round3(length);
  const alpha = base - slope * length;
  return round3(1 + alpha * (length - 1));
}
// ②총연장(식) — 4개 variant 전부 동일 공식.
function factor2_formula(L) {
  const length = Number(L) || 0;
  if (length < 5) return 1;
  return round3(1 + (length - 5) * 0.05);
}
// 유사구조물 할인(개소 2개 이상일 때) — road_detail과 동일 모양.
function similarStructureCount(count, discount) {
  const n = Number(count) || 0;
  if (n >= 2) return round3(0.2 + discount * n);
  return n;
}

// ── ①총연장(km) / ⑤도로연장(basic·feasibility_basic) phase별 α 설정 ─────────────────────
// mode "dependent": α가 총연장 L에 따라 줄어드는 1차식(기준값 - slope*L).
// mode "fixed": phase별로 고정된 α값(길이와 무관).
const FACTOR1 = {
  feasibility: { mode: "dependent", slope: 0.002, base: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 } },
  basic: { mode: "dependent", slope: 0.005, base: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 } }, // 2026-12-19 수정: "10번" 원본 이미지는 길이 감소항(slope)이 있는 dependent 공식인데 fixed로 잘못 구현돼 있었음
  detail: { mode: "dependent", slope: 0.005, base: { 조사: 0.6, 설계: 0.8, 계획: 0.7, 성과품작성: 0.6 } }, // basic_detail과 동일(병합 전 road_detail 고유값)
  feasibility_basic: { mode: "dependent", slope: 0.005, base: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 } },
  basic_detail: { mode: "dependent", slope: 0.005, base: { 조사: 0.6, 설계: 0.8, 계획: 0.7, 성과품작성: 0.6 } },
};
function factor1(variant, L, phase) {
  const cfg = FACTOR1[variant];
  if (cfg.mode === "dependent") {
    const base = cfg.base[phase] ?? cfg.base.조사;
    return lengthFactorDependent(L, base, cfg.slope);
  }
  const alpha = cfg.alpha[phase] ?? cfg.alpha.조사;
  return lengthFactorFixed(L, alpha);
}

// basic·feasibility_basic의 "도로연장" 코드 — factor1과 모양은 같으나 고정 α(길이 무관).
const FACTOR_ROAD_LENGTH_ALPHA = {
  basic: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 },
  feasibility_basic: { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 },
};
function factor_roadLength(variant, L, phase) {
  const alpha = FACTOR_ROAD_LENGTH_ALPHA[variant][phase] ?? FACTOR_ROAD_LENGTH_ALPHA[variant].조사;
  return lengthFactorFixed(L, alpha);
}

// basic_detail의 "연약지반연장"/"도로연장" — road_detail의 factor5or6과 동일(고정 α, 길이 무관).
const BASIC_DETAIL_ROAD_ALPHA = { 조사: 0.6, 계획: 0.7, 설계: 0.8, 성과품작성: 0.6 };
function factor_basicDetail_roadOrSoftGround(L, phase) {
  const alpha = BASIC_DETAIL_ROAD_ALPHA[phase] ?? BASIC_DETAIL_ROAD_ALPHA.조사;
  return lengthFactorFixed(L, alpha);
}

// ── 교량연장(100m)/터널연장(km) 가중합산 ───────────────────────────────────────────────
// 교량연장 가중치는 4개 variant(및 road_detail) 전부 1.0/0.9/0.7로 동일하게 확인됨.
function bridgeLengthFactor({ A50 = 0, B20to50 = 0, C20under = 0 } = {}) {
  return round3(1.0 * A50 + 0.9 * B20to50 + 0.7 * C20under);
}
// 터널연장 가중치는 variant별로 다르다(이미지 직접 대조로 확인):
// basic·feasibility_basic = 1.0/0.9/0.8, detail·basic_detail = 1.0/0.8/0.7.
const TUNNEL_LENGTH_WEIGHTS = {
  basic: [1.0, 0.9, 0.8],
  feasibility_basic: [1.0, 0.9, 0.8],
  detail: [1.0, 0.8, 0.7],
  basic_detail: [1.0, 0.8, 0.7],
};
function tunnelLengthFactor(variant, { G1 = 0, H2 = 0, I3 = 0 } = {}) {
  const [a, b, c] = TUNNEL_LENGTH_WEIGHTS[variant];
  return round3(a * G1 + b * H2 + c * I3);
}

// ── 교량개소/터널개소(유사구조물 할인 후 가중합산) ─────────────────────────────────────
// feasibility는 경간장/방재등급 구간분리 없이 "0.2+할인율×개소" 단일식만 쓴다(표에 세분화 없음).
function flatCountFactor(count, discount) {
  const n = Number(count) || 0;
  return round3(0.2 + discount * n);
}
// 교량개소 가중치: basic·feasibility_basic = 1.0/0.9/0.7, detail·basic_detail = 1.0/0.8/0.6.
const BRIDGE_COUNT_WEIGHTS = {
  basic: [1.0, 0.9, 0.7],
  feasibility_basic: [1.0, 0.9, 0.7],
  detail: [1.0, 0.8, 0.6],
  basic_detail: [1.0, 0.8, 0.6],
};
function bridgeCountFactor(variant, { D50 = 0, E20to50 = 0, F20under = 0 } = {}) {
  const [a, b, c] = BRIDGE_COUNT_WEIGHTS[variant];
  const Dp = similarStructureCount(D50, 0.8);
  const Ep = similarStructureCount(E20to50, 0.8);
  const Fp = similarStructureCount(F20under, 0.8);
  return round3(a * Dp + b * Ep + c * Fp);
}
// 터널개소 가중치는 basic·feasibility_basic·basic_detail 전부 1.0/0.9/0.7로 동일(할인 0.7).
function tunnelCountFactor({ J1 = 0, K2 = 0, L3 = 0 } = {}) {
  const Jp = similarStructureCount(J1, 0.7);
  const Kp = similarStructureCount(K2, 0.7);
  const Lp = similarStructureCount(L3, 0.7);
  return round3(1.0 * Jp + 0.9 * Kp + 0.7 * Lp);
}

// ── 보정계수 값 테이블(variant별, 원본 이미지 직접 대조로 확정 — road_detail과 다른 경우 많음) ──
const CORR_VALUES = {
  feasibility: {
    도로등급: { 일반국도: 1.0, 고속국도: 1.2, 지방도이하: 0.9 },
    공사성격: { 신설: 1.0, 확장: 1.1 },
    지역특성: { 지방: 1.0, 도시: 1.2 },
  },
  basic: {
    도로등급: { 일반국도: 1.0, 고속국도: 1.3, 지방도이하: 0.8 },
    공사성격: { 신설: 1.0, 확장: 1.1 },
    지역특성: { 지방: 1.0, 도시: 1.3 },
    차로수: { "2차로": 0.7, "4차로": 1.0, "6차로": 1.3, "8차로이상": 1.5 },
  },
  feasibility_basic: {
    도로등급: { 일반국도: 1.0, 고속국도: 1.3, 지방도이하: 0.8 },
    공사성격: { 신설: 1.0, 확장: 1.1 },
    지역특성: { 지방: 1.0, 도시: 1.3 },
    차로수: { "2차로": 0.7, "4차로": 1.0, "6차로": 1.3, "8차로이상": 1.5 },
  },
  detail: {
    도로등급: { 일반국도: 1.0, 고속국도: 1.3, 지방도이하: 0.8 }, // 실시설계 단독표 — 결합표(basic_detail)는 0.7로 다름(이미지 직접 확인)
    공사성격: { 신설: 1.0, 확장: 1.3, 단순확장: 0.6, 시설개량: 0.2 },
    지역특성: { 지방: 1.0, 도시: 1.4 },
    차로수: { "2차로": 0.6, "4차로": 1.0, "6차로": 1.3, "8차로이상": 1.5 },
  },
  basic_detail: {
    도로등급: { 일반국도: 1.0, 고속국도: 1.3, 지방도이하: 0.7 }, // 실시설계 단독표(detail)는 0.8 — 결합표는 0.7로 다름(이미지 직접 확인)
    공사성격: { 신설: 1.0, 확장: 1.3, 단순확장: 0.6, 시설개량: 0.2 },
    지역특성: { 지방: 1.0, 도시: 1.4 },
    차로수: { "2차로": 0.6, "4차로": 1.0, "6차로": 1.3, "8차로이상": 1.5 },
  },
};

function computeCorrectionFactors(variant, input) {
  const table = CORR_VALUES[variant];
  const out = {};
  for (const key of Object.keys(table)) {
    const selected = input[key];
    out[key] = table[key][selected] ?? 1.0;
  }
  return out;
}

// ── variant별 환산계수 코드 → 배율 계산 ────────────────────────────────────────────────
// 코드 숫자가 가리키는 의미는 variant마다 다르다(표마다 번호를 새로 매겼기 때문) — 절대
// road_detail의 숫자와 그대로 섞어 쓰면 안 된다. 각 resolve 함수가 "그 표의 번호 체계"로만 동작.

function resolveFeasibility(code, phase, input) {
  switch (code) {
    case 1: return factor1("feasibility", input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return flatCountFactor(input.교량개소, 0.8);
    case 4: return flatCountFactor(input.터널개소, 0.7);
    default: return 1; // 환산계수 없음(출입시설설계, 교량·터널 "연장" 행 등)
  }
}

function resolveBasic(code, phase, input) {
  switch (code) {
    case 1: return factor1("basic", input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return bridgeLengthFactor(input.교량연장 || {});
    case 4: return tunnelLengthFactor("basic", input.터널연장 || {});
    case 5: return factor_roadLength("basic", input.도로연장 ?? input.노선연장, phase);
    case 6: return bridgeCountFactor("basic", input.교량개소 || {});
    case 7: return tunnelCountFactor(input.터널개소 || {});
    default: return 1;
  }
}

function resolveFeasibilityBasic(code, phase, input) {
  switch (code) {
    case 1: return factor1("feasibility_basic", input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return bridgeLengthFactor(input.교량연장 || {});
    case 4: return tunnelLengthFactor("feasibility_basic", input.터널연장 || {});
    case 5: return factor_roadLength("feasibility_basic", input.도로연장 ?? input.노선연장, phase);
    case 6: return bridgeCountFactor("feasibility_basic", input.교량개소 || {});
    case 7: return tunnelCountFactor(input.터널개소 || {});
    default: return 1;
  }
}

// 실시설계(detail) — 병합 전 road_detail 모듈의 코드 체계를 그대로 옮긴 것. basic_detail과
// 코드 번호 의미(①~⑧)·공식 모양이 전부 동일하고 보정계수 도로등급 값만 다르다(위 CORR_VALUES.detail
// 참고) — 그래서 resolveBasicDetail과 구조가 똑같되 variant 문자열만 "detail"로 넘긴다.
function resolveDetail(code, phase, input) {
  switch (code) {
    case 1: return factor1("detail", input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return bridgeLengthFactor(input.교량연장 || {});
    case 4: return tunnelLengthFactor("detail", input.터널연장 || {});
    case 5: return factor_basicDetail_roadOrSoftGround(input.연약지반연장, phase);
    case 6: return factor_basicDetail_roadOrSoftGround(input.도로연장 ?? input.노선연장, phase);
    case 7: return bridgeCountFactor("detail", input.교량개소 || {});
    case 8: return tunnelCountFactor(input.터널개소 || {});
    default: return 1;
  }
}

function resolveBasicDetail(code, phase, input) {
  switch (code) {
    case 1: return factor1("basic_detail", input.노선연장, phase);
    case 2: return factor2_formula(input.노선연장);
    case 3: return bridgeLengthFactor(input.교량연장 || {});
    case 4: return tunnelLengthFactor("basic_detail", input.터널연장 || {});
    case 5: return factor_basicDetail_roadOrSoftGround(input.연약지반연장, phase);
    case 6: return factor_basicDetail_roadOrSoftGround(input.도로연장 ?? input.노선연장, phase);
    case 7: return bridgeCountFactor("basic_detail", input.교량개소 || {});
    case 8: return tunnelCountFactor(input.터널개소 || {});
    default: return 1;
  }
}

const RESOLVERS = {
  feasibility: resolveFeasibility,
  basic: resolveBasic,
  detail: resolveDetail,
  feasibility_basic: resolveFeasibilityBasic,
  basic_detail: resolveBasicDetail,
};

// 교량·터널 "전용" 코드(해당 구조물이 없으면 0으로 강제) — variant별 번호체계가 다르므로 각자 정의.
const BRIDGE_CODES = {
  feasibility: [3],
  basic: [3, 6],
  detail: [3, 7],
  feasibility_basic: [3, 6],
  basic_detail: [3, 7],
};
const TUNNEL_CODES = {
  feasibility: [4],
  basic: [4, 7],
  detail: [4, 8],
  feasibility_basic: [4, 7],
  basic_detail: [4, 8],
};

// 원본 표 자체의 번호 표기 이상(코드 불일치)은 이 파일에서 추측으로 고치지 않는다 — seed 데이터를
// 만드는 단계(scripts/buildRoadSeedData.js)에서 criteria 원본 JSON의 "환산계수" 값 자체를 명시적으로
// 치환하고 "_환산계수_비고"에 근거를 남긴다(basic/feasibility_basic의 "구조물계획 3)기타구조물" →
// 도로연장 코드, basic의 "터널해석보고서" → 터널개소 코드). 여기서는 criteria row에 이미 들어있는
// 환산계수 값을 그대로 신뢰해서 쓴다.

// ── criteriaRows × input → 등급별 "최종 인원수"(환산계수×보정계수, 차감표 반영) ──────────
function computeCriteriaResult(variant, criteriaRows, input, reductionRows = []) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = computeCorrectionFactors(variant, input);
  const resolver = RESOLVERS[variant];

  const 교량있음 = !!(input.교량연장 || input.교량개소);
  const 터널있음 = !!(input.터널연장 || input.터널개소);

  const reductionByLabel = {};
  reductionRows.forEach((r) => { reductionByLabel[r.업무구분] = r; });

  // BIM설계 적용 시에만 발생하는 전용 신설 업무(bimOnly) — BIM 미적용 과업에는 이 줄 자체가 없다.
  const effectiveRows = criteriaRows.filter((row) => !row.bimOnly || input.BIM적용);

  return effectiveRows.map((row) => {
    const baseGrades = input.BIM적용 && row.grades_bim ? row.grades_bim : row.grades;

    // 차감표 적용 — "기준인원수에서 다음 기준인원수를 감하여야 한다"를 곱셈 "전" 기준인원수에서
    // 빼는 것으로 해석(원문 비고, 발주기관 질의 전까지 유지하는 해석).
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
    if (code === "⑦⑧" || code === "⑥⑦") {
      // 복합 코드(구조및수리계산서 등 교량·터널·지하차도 전부에 걸림) — road_detail과 동일한
      // 단순화: 교량·터널·지하차도 중 하나라도 있으면 1.0(보정계수만 적용), 셋 다 없으면 0.
      const 지하차도있음 = !!input.지하차도포함;
      envFactor = 교량있음 || 터널있음 || 지하차도있음 ? 1 : 0;
      note = "교량·터널 중 하나라도 있으면 반영(가중치 미세분 — 추후 정교화 필요)";
    } else if (typeof code === "number" && code > 0) {
      envFactor = resolver(code, row.phase, input);
      // 교량·터널 전용 코드인데 해당 구조물 자체가 없는 과업이면 0으로 처리(road_detail과 동일
      // 원칙) — feasibility의 단일식(0.2+할인율×개소)처럼 count=0이어도 공식이 0을 내지 않는
      // 경우가 있어, 변환계수 공식 결과와 무관하게 명시적으로 0을 강제한다.
      const bridgeCodes = BRIDGE_CODES[variant] || [];
      const tunnelCodes = TUNNEL_CODES[variant] || [];
      if (bridgeCodes.includes(code) && !교량있음) envFactor = 0;
      if (tunnelCodes.includes(code) && !터널있음) envFactor = 0;
    } else {
      envFactor = 1; // 환산계수 없음
    }

    // row.보정계수는 입력데이터 필드명(어떤 보정항목이 이 품목에 해당하는지 담은 불린 객체) —
    // 계산된 최종 보정배율은 이름이 겹치지 않게 "보정계수값"으로 둔다.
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
};
