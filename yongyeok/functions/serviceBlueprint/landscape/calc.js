// 조경설계(기본설계/실시설계/기본및실시설계/BF예비인증) 대행비 산정 — 산업통상자원부 고시
// [24년 공표] 「조경 설계 표준품셈」 제2~5장을 코드로 옮긴 것(2026-12-13, 사용자가 산출근거
// 라이브러리에 직접 등재한 PDF를 전수 대조해 작성).
//
// 도로/road.js처럼 variant별 상수 테이블이 전부 다른 게 아니라, 반대로 기본설계·실시설계·
// 기본및실시설계 3개 variant가 환산계수 공식과 보정계수(성격·난이도) 테이블을 **완전히 공유**한다
// (세 장의 "마. 환산계수 및 보정계수" 페이지가 숫자까지 전부 동일함을 이미지로 직접 대조해 확인).
// 오직 BF예비인증만 보정계수 구조 자체가 다르다(성격 구분 없이 "공원유형" 하나 + 사업대상지
// 면적이 아닌 "시설면적" 구간표) — 그래서 이 파일 하나에서 variant를 "basic/detail/basic_detail"
// 그룹과 "bf" 그룹 둘로만 나눠 처리한다.
//
// criteria row마다 있는 "환산계수코드"(1|2|null)와 "보정계수적용"(boolean)은 품셈 원표의
// ①②/●표시를 그대로 옮긴 것 — road.js처럼 코드가 여러 개(①~⑧)라서 resolver를 따로 둘 필요가
// 없을 만큼 단순하다(①=면적 환산, ②=1.0 고정, BF는 코드 없이 전부 식 단위+보정계수만 적용).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "건설"; // 조경 전용 노임단가 컬럼이 고시에 없어, 다른 설계 바구니(도로·DFS)와 동일하게 "건설"로 지정(MVP 결정).

const VARIANTS = ["basic", "detail", "basic_detail", "bf"];
const BF_VARIANTS = ["bf"];
const AREA_VARIANTS = ["basic", "detail", "basic_detail"];

function collectionName(variant) {
  return `pumsem_landscape_criteria_${variant}`;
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

// ── 환산계수① "면적"(기본설계·실시설계·기본및실시설계 공용, 원문 "마" 표 그대로) ──────────
// A ≤ 5,000: (A/5,000)^0.7,  A > 5,000: (A/5,000)^0.4
function areaFactor(A) {
  const area = Number(A) || 0;
  const base = area / 5000;
  const exp = area <= 5000 ? 0.7 : 0.4;
  return round3(Math.pow(base, exp));
}

// ── 보정계수 ㉮(대상지 성격) × ㉯(업무난이도) — 기본설계·실시설계·기본및실시설계 공용 ──────
const SEONGGYEOK_COEF = {
  "도시공원": 1.0,
  "공동주택 및 대지의 조경": 1.1,
  "녹지 및 도시숲": 0.8,
  "주제형 사업": 1.2,
};
// 난이도 라벨은 성격마다 구성이 다르다(공동주택은 "단순"이 없음 등) — 원문 표 그대로.
const NANIDO_COEF = {
  "도시공원": { "단순": 0.9, "보통": 1.0, "복잡1": 1.1, "복잡2": 1.2 },
  "공동주택 및 대지의 조경": { "보통": 1.0, "복잡1": 1.1, "복잡2": 1.2 },
  "녹지 및 도시숲": { "단순": 0.9, "보통": 1.0, "복잡": 1.1 },
  "주제형 사업": { "단순": 0.9, "보통": 1.0, "복잡": 1.1 },
};

function computeCorrectionFactor(input) {
  const seonggyeok = SEONGGYEOK_COEF[input.성격] ?? 1.0;
  const nanidoMap = NANIDO_COEF[input.성격] || {};
  const nanido = nanidoMap[input.난이도] ?? 1.0;
  return round3(seonggyeok * nanido);
}

// ── BF예비인증 전용 보정계수 — ㉮ 업무난이도(=공원유형, 성격 구분 없음) × ㉯ 시설면적(구간표) ──
const BF_PARK_TYPE_COEF = {
  "단순(소공원·묘지공원 등)": 0.9,
  "보통(국가도시공원·근린공원 등)": 1.0,
  "복잡(어린이공원·문화공원 등)": 1.1,
  "복잡(도시공원 재생사업)": 1.2,
};
function bfFacilityAreaFactor(area) {
  const A = Number(area) || 0;
  if (A <= 900) return 0.8;
  if (A <= 4000) return 1.0;
  if (A <= 10000) return 1.2;
  if (A <= 20000) return 1.4;
  if (A <= 40000) return 1.6;
  return 1.8;
}
function computeBfCorrectionFactor(input) {
  const parkType = BF_PARK_TYPE_COEF[input.공원유형] ?? 1.0;
  const facilityArea = bfFacilityAreaFactor(input.시설면적);
  return round3(parkType * facilityArea);
}

// criteriaRows × input → 등급별 "최종 인원수"(환산계수×보정계수 적용) 배열.
function computeCriteriaResult(variant, criteriaRows, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const isBf = BF_VARIANTS.includes(variant);
  const corr = isBf ? computeBfCorrectionFactor(input) : computeCorrectionFactor(input);

  return criteriaRows.map((row) => {
    let envFactor = 1;
    if (!isBf) {
      if (row.환산계수코드 === 1) envFactor = areaFactor(input.면적);
      else envFactor = 1; // 코드 2 또는 없음 = 식 단위 고정값
    }
    const 보정계수값 = row.보정계수적용 ? corr : 1;
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(row.grades[g]) || 0;
      grades[g] = round2(base * multiplier);
    });

    // 환산계수/보정계수는 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      업무구분: row.업무구분,
      단위: row.단위,
      grades,
      환산계수: envFactor,
      보정계수: 보정계수값,
      적용배율: multiplier,
      비고: row.보정계수적용 ? (isBf ? "업무난이도·시설면적 보정 적용" : "성격·난이도 보정 적용") : "보정 없음",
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

function formatArea(area) {
  return `${Number(area).toLocaleString("ko-KR")}㎡`;
}

module.exports = {
  GRADES,
  WAGE_FIELD,
  VARIANTS,
  AREA_VARIANTS,
  BF_VARIANTS,
  SEONGGYEOK_COEF,
  NANIDO_COEF,
  BF_PARK_TYPE_COEF,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  computeCorrectionFactor,
  computeBfCorrectionFactor,
  computeCriteriaResult,
  computeLaborCost,
  formatArea,
};
