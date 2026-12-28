// 철도시설 정밀진단 및 성능평가(전철전력분야) 대행비 산정 —
// 산업통상부 2026년 공표 「철도시설 정밀진단 및 성능평가(전철전력분야) 표준품셈」을 포팅한 것.
// 산출근거 라이브러리 "69. (정보통신) 철도시설 정밀진단 및 성능평가[전철전력분야]" 폴더의 PDF를
// PyMuPDF 단어좌표(bbox) 기반으로 직접 파싱 + 표 이미지 육안 대조(2026-12-25)로 작성했다.
//
// 소분류(variant) 2개 — 품셈 목차(제2장/제3장) 기준, "확인 필요" 없이 명확:
//   - diagnosis   : 제2장 철도시설 정밀진단 (297개 세부항목, 5등급, 환산계수①~54 + 보정계수㉮)
//   - performance : 제3장 철도시설 성능평가 (7개 세부항목, 4등급만 존재, 환산계수①~③, 보정계수 없음)
//
// ⚠ 노임단가 분야(WAGE_FIELD) = "전기" — 사용자가 명시적으로 확정 지시(라이브러리 폴더 분류상의
//   "정보통신"과는 다름. 전철전력설비 진단이라 전기 분야 노임단가를 쓰는 것이 맞다는 사용자 판단).
//
// ⚠ 등급 체계가 variant마다 다르다(확인 필요 — 표에 실제로 그렇게 인쇄돼 있음, 추측 아님):
//   - diagnosis   : 특급기술자/고급기술자/중급기술자/초급기술자/초급숙련기술자 (5등급)
//   - performance : 특급기술자/고급기술자/중급기술자/초급기술자 (4등급, 초급숙련기술자 칸 자체가
//                   표에 없음 — page30 헤더에 "초급숙련기술자" 열이 존재하지 않음을 이미지로 확인)
//
// ⚠ "고급기술자 칸이 통째로 비어 있는" 행들(모터카 이동/이동식작업대차 이동/도보 이동 등 반복
//   작업)은 추측이 아니라 PDF 단어 좌표(x0)를 열 구간과 직접 대조해서 확정한 값이다. 예)
//   "3.2.1.6 R-BAR 23) 도보 이동": 특급=0.166, 고급=0(칸 자체 없음), 중급=0.166, 초급=0.249,
//   초급숙련=0(명시적 공백마커). 이 패턴은 "이동" 계열 반복행에서 자주 나타나며, 전부 좌표 대조로
//   개별 확정했다(인접행 숫자 패턴 유추가 아님 — 사용자 확인·정정 반영, 2026-12-25).

const GRADES_BY_VARIANT = {
  diagnosis: ["특급기술자", "고급기술자", "중급기술자", "초급기술자", "초급숙련기술자"],
  performance: ["특급기술자", "고급기술자", "중급기술자", "초급기술자"],
};
const VARIANTS = ["diagnosis", "performance"];

// 노임단가 분야 — 사용자 명시 확정(잠정 아님).
const WAGE_FIELD = "전기";

function gradesOf(variant) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  return GRADES_BY_VARIANT[variant];
}

function collectionName(variant) {
  return `pumsem_railway_diagnosis_power_criteria_${variant}`;
}

// 2026-12-19 전수 통일 규칙: 화이트리스트 금지, 문서 전체를 펼쳐 담는다.
async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    return {
      ...data,
      단위: data.단위 || "",
      grades: data.grades || {},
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
// 품셈 원문 "소수점 넷째자리에서 반올림" 규정 — 환산계수 자체는 4자리까지 보존.
function round4(x) {
  return Math.round(x * 10000) / 10000;
}

// ────────────────────────────────────────────────────────────────────────
// diagnosis(제2장) 환산계수 ①~54 — "마. 환산계수 및 보정계수"(p.19~23) 표를 이미지로 직접 대조해
// 옮겼다(텍스트 추출만으로는 분수·첨자 수식이 깨져서 나왔기 때문에 — 예: "N/100", "3.0×N3+N4" 같은
// 식이 텍스트 레이어에서는 "× NN" 식으로 뭉개짐. 반드시 이 주석대로 페이지 이미지와 대조할 것).
//
// 타입 설명:
//   fixed   : 상수
//   ratioL  : X / divisor
//   pow     : (X / divisor) ^ exponent
//   simple  : N (설비 대수를 그대로 사용 — 가장 흔한 패턴, 22~50번 등 다수)
//   weighted: a1*N1 + a2*N2 (+ a3*N3) — 설비를 세부 유형별로 나눠 입력해야 하는 항목(6개뿐:
//             6,7,11,16,17,18). N_k는 "해당 유형 대수", 마지막 N은 항상 "그 외 설비" 대수.
const FACTOR_DEFS_DIAGNOSIS = {
  1: { type: "fixed", value: 1.0, desc: "진단계획 수립" },
  2: { type: "ratioL", divisor: 3, desc: "역사 수 — S/3 (S=대상구간 역사 수)" },
  3: { type: "pow", divisor: 100, exponent: 0.55, desc: "관련자료 검토 — (A/100)^0.55 (A=전체 정밀진단 대상설비 개수)" },
  4: { type: "simple", desc: "절연저항(송변전/전력설비)" },
  5: { type: "simple", desc: "코로나(송변전/전력설비)" },
  6: { type: "weighted", weights: [3.0, 1.0], desc: "열화상 — 3.0×N1(가공송전선로·R-C BANK 등)+N2(기타)" },
  7: { type: "weighted", weights: [8.0, 2.0, 1.0], desc: "동작상태 — 8.0×N1(가스절연개폐기)+2.0×N2(진공차단기/발전기_고압)+N3(기타)" },
  8: { type: "simple", desc: "유전정접" },
  9: { type: "simple", desc: "부분방전" },
  10: { type: "simple", desc: "SF6수분" },
  11: { type: "weighted", weights: [4.0, 1.0], desc: "절연유 가스분석 — 4.0×N1(급전용/단권변압기)+N2(기타)" },
  12: { type: "simple", desc: "누설전류" },
  13: { type: "simple", desc: "진공도" },
  14: { type: "simple", desc: "접촉저항" },
  15: { type: "simple", desc: "소음" },
  16: { type: "weighted", weights: [2.0, 1.0], desc: "주파수 응답 — 2.0×N1(변압기반)+N2(기타)" },
  17: { type: "weighted", weights: [8.0, 1.0], desc: "부식 균열 — 8.0×N1(수배전설비)+N2(기타)" },
  18: { type: "weighted", weights: [5.0, 1.0], desc: "누유 누기 — 5.0×N1(수배전설비)+N2(기타)" },
  19: { type: "simple", desc: "경사 침하" },
  20: { type: "simple", desc: "운전전류" },
  21: { type: "simple", desc: "입출력 전압, 전류" },
  // 22~50: 전차선로설비 각 장치의 설비 대수(단순 N) — 품목명은 criteria row의 세부항목 breadcrumb 참고.
  22: { type: "simple", desc: "전차선(섹션)" },
  23: { type: "simple", desc: "조가선(섹션)" },
  24: { type: "simple", desc: "드로퍼(행어이어)(km)" },
  25: { type: "simple", desc: "균압장치(개소)" },
  26: { type: "simple", desc: "흐름방지장치(개소)" },
  27: { type: "simple", desc: "R-BAR(섹션)" },
  28: { type: "simple", desc: "T-BAR(섹션)" },
  29: { type: "simple", desc: "급전선(나선)(개소)" },
  30: { type: "simple", desc: "급전선(케이블)(개소)" },
  31: { type: "simple", desc: "가공지선(개소)" },
  32: { type: "simple", desc: "애자형섹션(개소)" },
  33: { type: "simple", desc: "절연구분장치(개소)" },
  34: { type: "simple", desc: "건넘선장치(개소)" },
  35: { type: "simple", desc: "전차선로용애자(현수,장간,지지애자)(EA)" },
  36: { type: "simple", desc: "자동장력조정장치(활차식)(개소)" },
  37: { type: "simple", desc: "자동장력조정장치(도르래)(개소)" },
  38: { type: "simple", desc: "자동장력조정장치(스프링식)(개소)" },
  39: { type: "simple", desc: "인류장치(개소)" },
  40: { type: "simple", desc: "전철주(본)" },
  41: { type: "simple", desc: "고정빔(본)" },
  42: { type: "simple", desc: "하수강(본)" },
  43: { type: "simple", desc: "가동브래킷(본)" },
  44: { type: "simple", desc: "터널브래킷(R-bar브래킷)(본)" },
  45: { type: "simple", desc: "스펜선빔(개소)" },
  46: { type: "simple", desc: "단로기(전차선로)(개소)" },
  47: { type: "simple", desc: "부하개폐기(개소)" },
  48: { type: "simple", desc: "제어장치(개소)" },
  49: { type: "simple", desc: "전차선로용 피뢰기(개소)" },
  50: { type: "simple", desc: "접지단자함(개소)" },
  51: { type: "pow", divisor: 100, exponent: 0.55, desc: "정밀진단평가 — (A/100)^0.55 (A=전체 정밀진단 대상설비 개수, ③과 동일식)" },
  52: { type: "ratioL", divisor: 1, desc: "종합평가 — L (구간수, 그대로)" },
  53: { type: "pow", divisor: 10, exponent: 0.80, desc: "보수·보강 대책 — (M/10)^0.80 (M=정밀진단 대상설비(세분류) 종류수)" },
  54: { type: "fixed", value: 1.0, desc: "성과품 작성" },
};

// performance(제3장) 환산계수 ①~③ — "마. 환산계수"(p.27) 표 이미지 직접 대조.
const FACTOR_DEFS_PERFORMANCE = {
  "①": { type: "fixed", value: 1.0, desc: "식" },
  "②": { type: "ratioL", divisor: 100, desc: "시험 항목 수 — N/100 (N=전체 시험 항목 수)" },
  "③": { type: "ratioL", divisor: 1, desc: "구간 수 — L (그대로)" },
};

// 보정계수 ㉮ 시설특성 — diagnosis에만 존재(동작상태/부분방전/SF6수분 3개 항목에만 적용, p.23 표).
// 교류변전기기(가스절연개폐기) 전압등급에 따라 곱해진다. "그 외 설비"는 1.00(= 보정 없음과 동일).
const FACILITY_CORRECTION = {
  "가스절연개폐기_170kV": 1.0,
  "가스절연개폐기_72.5kV": 0.85,
  "가스절연개폐기_29kV_22.9kV": 0.70,
  "그외설비": 1.0,
};

/**
 * 환산계수 코드 하나를 수량 입력으로부터 실제 배수로 계산한다.
 * @param {string} variant
 * @param {number|string} code  criteriaRow.환산계수 값(숫자 or "①"같은 문자열)
 * @param {object} qty  해당 code에 대해 사용자가 입력한 수량.
 *   - fixed   : qty 불필요
 *   - ratioL  : qty.value (숫자 하나, 예: 역사수/구간수/시험항목수)
 *   - pow     : qty.value (숫자 하나, 예: 전체 설비개수/세분류 종류수)
 *   - simple  : qty.value (설비 대수 N)
 *   - weighted: qty.values = [n1, n2, (n3)] — 가중치 배열과 같은 길이로, 유형별 대수를 순서대로.
 */
function resolveFactor(variant, code, qty = {}) {
  const defs = variant === "performance" ? FACTOR_DEFS_PERFORMANCE : FACTOR_DEFS_DIAGNOSIS;
  const def = defs[code];
  if (!def) return 1; // 정의 안 된 코드(없어야 하지만 방어적으로 1 처리)
  switch (def.type) {
    case "fixed":
      return def.value;
    case "ratioL": {
      const v = Number(qty.value) || 0;
      return round4(v / def.divisor);
    }
    case "pow": {
      const v = Number(qty.value) || 0;
      return round4(Math.pow(v / def.divisor, def.exponent));
    }
    case "simple":
      return round4(Number(qty.value) || 0);
    case "weighted": {
      const values = qty.values || [];
      let sum = 0;
      def.weights.forEach((w, i) => {
        sum += w * (Number(values[i]) || 0);
      });
      return round4(sum);
    }
    default:
      return 1;
  }
}

/**
 * criteriaRows(한 variant 전체) × code별 수량입력(quantitiesByCode) × 보정계수선택(facilityByCode)
 * → 등급별 "최종 투입인원수" 산출.
 *
 * @param {string} variant
 * @param {Array} criteriaRows  fetchCriteriaRows() 결과
 * @param {object} quantitiesByCode  { [환산계수코드]: { value } 또는 { values:[...] } }
 *   같은 code를 공유하는 여러 세부항목(예: R-BAR 1)~23) 전부 환산계수=27)은 수량 입력을 한 번만
 *   받으면 된다 — code 단위로 설비 대수를 묻고, 그 설비에 속한 모든 세부 측정행에 동일하게 곱한다.
 * @param {object} facilityByCode  { [환산계수코드]: "가스절연개폐기_170kV" 등 FACILITY_CORRECTION 키 }
 *   보정계수_시설특성=true인 행(동작상태/부분방전/SF6수분)에만 사용. 미지정시 "그외설비"(=1.0) 처리.
 */
function computeCriteriaResult(variant, criteriaRows, quantitiesByCode = {}, facilityByCode = {}) {
  const GRADES = gradesOf(variant);
  return criteriaRows.map((row) => {
    const code = row.환산계수;
    const qty = quantitiesByCode[code] || {};
    const envFactor = code == null ? 1 : resolveFactor(variant, code, qty);

    let corrNote = "";
    let 보정계수값 = 1;
    if (row.보정계수_시설특성) {
      const key = facilityByCode[code] || "그외설비";
      const corr = FACILITY_CORRECTION[key] != null ? FACILITY_CORRECTION[key] : 1.0;
      보정계수값 = corr;
      corrNote = `시설특성(${key})×${corr}`;
    }
    const factor = round4(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number(row.grades[g]) || 0;
      grades[g] = base <= 0 ? 0 : round2(base * factor);
    });

    // 환산계수/보정계수는 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      업무구분: row.업무구분 || "",
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      환산계수: envFactor,
      보정계수: 보정계수값,
      적용배율: factor,
      환산계수코드: code,
      비고: [row.환산계수 != null ? `환산계수${row.환산계수}` : null, corrNote || null]
        .filter(Boolean)
        .join(", "),
      정의: row.정의 || "",
    };
  });
}

// criteriaResult × 노임단가(전기) × 기간(기본 1일) → 직접인건비. 다른 바구니와 동일 패턴.
function computeLaborCost(variant, criteriaResult, wageByGrade, periodByIndex = {}) {
  const GRADES = gradesOf(variant);
  let total = 0;
  const rows = criteriaResult.map((row, idx) => {
    const isTechnical = GRADES.some((g) => row.grades[g] > 0);
    const period = periodByIndex[idx] != null ? Number(periodByIndex[idx]) : 1;
    if (!isTechnical) return { ...row, 기간: 0, 계: 0 };
    const laborSum = GRADES.reduce((acc, g) => acc + (row.grades[g] || 0) * (wageByGrade[g] || 0), 0);
    const 계 = Math.round(laborSum * period * 100) / 100;
    total += 계;
    return { ...row, 기간: period, 계 };
  });
  return { rows, 직접인건비: Math.round(total) };
}

module.exports = {
  VARIANTS,
  GRADES_BY_VARIANT,
  gradesOf,
  WAGE_FIELD,
  FACTOR_DEFS_DIAGNOSIS,
  FACTOR_DEFS_PERFORMANCE,
  FACILITY_CORRECTION,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  resolveFactor,
  computeCriteriaResult,
  computeLaborCost,
};
