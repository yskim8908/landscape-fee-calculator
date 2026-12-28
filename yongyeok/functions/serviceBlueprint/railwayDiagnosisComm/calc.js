// 철도시설 정밀진단 및 성능평가(통신분야) 대행비 산정 —
// 「철도시설 정밀진단 및 성능평가(통신분야) 표준품셈」(2024년 공표, 산업통상자원부, 2025년 신규사업부터 적용)을
// 코드로 옮긴 것(2026-12-25, 산출근거 라이브러리 "70. (정보통신) 철도시설 정밀진단 및 성능평가[통신분야]" PDF
// 직접 대조 + 단어 좌표(bbox) 기반 열 정렬 검증).
//
// 소분류(variant) = 품셈 목차의 장(章) 구분 그대로 2개:
//   diagnosis   = 제2장 철도시설 정밀진단 (22개 환산계수 코드 ①~㉒, 보정계수 ㉮/㉯ 있음)
//   performance = 제3장 철도시설 성능평가 (4개 환산계수 코드 ①~④, 보정계수 없음)
//
// 노임단가 분야(WAGE_FIELD) = "정보통신"으로 확정(사용자 지시, 2026-12-25).
//
// 등급 체계가 기존 바구니들의 표준 5등급(고급/중급/초급/중급숙련/초급숙련)과 다르다 —
// 이 품셈은 "특급기술자/고급기술자/중급기술자/초급기술자/초급숙련기술자"를 쓴다(특급 있고 중급숙련 없음).
// 원문 표기 그대로 반영 — 확인 필요 목록 참고.
//
// 환산계수는 품목마다 다른 공식 중 하나를 가리키는 "코드 번호"로 저장한다(원문 ①=1, ②=2, ... ㉑=21, ㉒=22).
// diagnosis 코드별 의미:
//   1  식(① 식)                    = 1.0 고정
//   2  역사(② 역사)                 = S/5                         (S = 역사 개소수)
//   3  정밀진단 대상설비(③)          = (A/100)^0.55                (A = 전체 정밀진단 대상설비 개수) — 2.2/4.진단평가가 공유
//   4~20 (④~⑳)                    = 해당 항목 전용 수량(N1~N17)을 그대로 곱함(배율=N, 체감 없는 선형)
//   21 노선(㉑)                    = 1 + 0.8×[(R1-1) + R2] + 0.4×R3   (R1=본선 개수, R2=기지선 개수, R3=지선 개수)
//   22 정밀진단 대상설비 종류(㉒)     = (M/10)^0.8                   (M = 정밀진단 대상설비(세분류) 종류수)
// performance 코드별 의미(장이 다르면 같은 코드 번호라도 공식이 다르므로 variant별로 분리 해석):
//   1  식(①)                      = 1.0 고정
//   2  성능평가 대상설비(②)         = (A/100)^0.55                (A = 전체 성능평가 대상설비 개수)
//   3  노선(③)                     = 1 + 0.8×[(R1-1) + R2] + 0.4×R3
//   4  성능평가 대상설비 종류(④)     = (M/10)^0.8                   (M = 성능평가 대상설비(세분류) 종류수)
//
// 보정계수(diagnosis 전용, ㉮/㉯ 중 해당하는 축 하나만 곱한다 — 두 축이 함께 적용되는 품목은 원문에 없음):
//   ㉮ 케이블 코어/페어 수: 1C/1P=1.00, 2C/2P=1.80, 3C/3P=2.60, 4C/4P 이상=3.40
//   ㉯ 철도 종류          : 도시철도=1.00, 일반철도=1.25
// 원문 표에 ㉮/㉯ 표시가 "●" 하나만 찍혀 있어 텍스트 추출만으로는 어느 칼럼인지 모호했던 3개 행이 있다 —
// 내용 기반 판단으로 아래와 같이 확정해서 반영(사용자 확정, 2026-12-25):
//   "2.1 현장답사"       → ㉯(철도 종류) 적용   (철도 종류에 따라 현장답사 범위/난이도가 달라지는 업무 성격)
//   "3.4.1 동케이블"(절연저항) → ㉮(케이블 코어/페어 수) 적용 (측정 대상이 케이블 코어/페어 수에 비례)
//   "3.8 손실 측정"       → ㉮(케이블 코어/페어 수) 적용 (광케이블 코어 수에 비례하는 측정 업무)
//
// [부록] 설비별 정밀진단 항목(페이지 15~17)은 "본 부록은 표준품셈이 아니며, 의견 또는 질의의 대상이 아니다"라고
// 원문에 명시된 참고자료다 — 투입인원수·환산계수 체계가 아니므로 criteria 데이터/계산 로직에 포함하지 않았다
// (바구니빌더 SOP 0단계 4항 "본문 품셈표와 분리된 참고 섹션" 판단).

const GRADES = ["특급기술자", "고급기술자", "중급기술자", "초급기술자", "초급숙련기술자"];

const VARIANTS = ["diagnosis", "performance"];
const VARIANT_LABELS = {
  diagnosis: "철도시설 정밀진단",
  performance: "철도시설 성능평가",
};

// 노임단가 분야 — 사용자 확정(2026-12-25, 잠정 아님).
const WAGE_FIELD = "정보통신";

function collectionName(variant) {
  return `pumsem_railway_diagnosis_comm_criteria_${variant}`;
}

// 화이트리스트 금지 — 문서 전체를 펼쳐 담는다(2026-12-19 전수 통일 규칙).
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

// ── 보정계수(diagnosis 전용) ─────────────────────────────────────────────────
const CABLE_CORE_PAIR_TABLE = { "1C/1P": 1.00, "2C/2P": 1.80, "3C/3P": 2.60, "4C/4P 이상": 3.40 };
const RAILWAY_TYPE_TABLE = { "도시철도": 1.00, "일반철도": 1.25 };

const CORR_VALUES = {
  케이블코어페어수: CABLE_CORE_PAIR_TABLE,
  철도종류: RAILWAY_TYPE_TABLE,
};

function computeCorrectionFactors(input) {
  return {
    케이블코어페어수: CABLE_CORE_PAIR_TABLE[input.케이블코어페어수] ?? 1.0,
    철도종류: RAILWAY_TYPE_TABLE[input.철도종류] ?? 1.0,
  };
}

// ── 환산계수 ─────────────────────────────────────────────────────────────
// 노선 공식 — diagnosis㉑ / performance③가 공유.
function routeFactor(input) {
  const R1 = Math.max(Number(input.본선개수) || 0, 0);
  const R2 = Math.max(Number(input.기지선개수) || 0, 0);
  const R3 = Math.max(Number(input.지선개수) || 0, 0);
  return round3(1 + 0.8 * ((R1 > 0 ? R1 - 1 : 0) + R2) + 0.4 * R3);
}

// diagnosis 코드 해석. input의 각 수량 필드명은 품셈 원문 ※ 설명을 그대로 한글 변수명으로 옮긴 것이다.
function resolveDiagnosisCode(code, input) {
  switch (code) {
    case 1: return 1.0; // ① 식
    case 2: return round3((Number(input.역사개소수) || 0) / 5); // ② 역사: S/5
    case 3: return round3(Math.pow(Math.max(Number(input.정밀진단대상설비개수) || 0, 0) / 100, 0.55)); // ③
    case 4: return Number(input.모듈검사대수) || 0; // ④
    case 5: return Number(input.NMS_EMS대수) || 0; // ⑤
    case 6: return Number(input.BER측정회선수) || 0; // ⑥
    case 7: return Number(input.절연저항동케이블개소수) || 0; // ⑦
    case 8: return Number(input.절연저항UPS대수) || 0; // ⑧
    case 9: return Number(input.저항전압대수) || 0; // ⑨
    case 10: return Number(input.내부저항대수) || 0; // ⑩
    case 11: return Number(input.열상측정대수) || 0; // ⑪
    case 12: return Number(input.손실측정개소수) || 0; // ⑫
    case 13: return Number(input.영상확인대수) || 0; // ⑬
    case 14: return Number(input.전계강도측정대수) || 0; // ⑭ (케이블안테나·중계장치·RRU 제외)
    case 15: return Number(input.전계강도측정케이블안테나개소수) || 0; // ⑮
    case 16: return Number(input.전계강도측정중계장치대수) || 0; // ⑯
    case 17: return Number(input.전계강도측정RRU대수) || 0; // ⑰
    case 18: return Number(input.결합손실대수) || 0; // ⑱
    case 19: return Number(input.부식검사대수) || 0; // ⑲
    case 20: return Number(input.통화감도대수) || 0; // ⑳
    case 21: return routeFactor(input); // ㉑ 노선
    case 22: return round3(Math.pow(Math.max(Number(input.정밀진단대상설비세분류종류수) || 0, 0) / 10, 0.8)); // ㉒
    default: return 1.0;
  }
}

// performance 코드 해석(diagnosis와 코드 번호가 겹쳐도 의미가 다르므로 별도 함수로 분리).
function resolvePerformanceCode(code, input) {
  switch (code) {
    case 1: return 1.0; // ① 식
    case 2: return round3(Math.pow(Math.max(Number(input.성능평가대상설비개수) || 0, 0) / 100, 0.55)); // ②
    case 3: return routeFactor(input); // ③ 노선
    case 4: return round3(Math.pow(Math.max(Number(input.성능평가대상설비세분류종류수) || 0, 0) / 10, 0.8)); // ④
    default: return 1.0;
  }
}

function resolveCode(variant, code, input) {
  if (typeof code !== "number" || code <= 0) return 1.0;
  return variant === "diagnosis" ? resolveDiagnosisCode(code, input) : resolvePerformanceCode(code, input);
}

/**
 * variant: "diagnosis" | "performance"
 * criteriaRows: fetchCriteriaRows() 결과(문서 전체 펼침)
 * input: 환산계수 수량 필드(위 case 주석의 한글 변수명들) + diagnosis인 경우 보정계수 선택값
 *        (input.케이블코어페어수: "1C/1P"|"2C/2P"|"3C/3P"|"4C/4P 이상", input.철도종류: "도시철도"|"일반철도")
 */
function computeCriteriaResult(variant, criteriaRows, input) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const corr = variant === "diagnosis" ? computeCorrectionFactors(input) : {};

  return criteriaRows.map((row) => {
    const envFactor = resolveCode(variant, row.환산계수, input);

    let 보정계수값 = 1;
    Object.keys(row.보정계수 || {}).forEach((key) => {
      if (row.보정계수[key] && corr[key] != null) 보정계수값 *= corr[key];
    });
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      const base = Number((row.grades || {})[g]) || 0;
      grades[g] = base <= 0 ? 0 : round2(base * multiplier);
    });

    // 환산계수/보정계수값은 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return {
      업무구분: row.업무구분,
      세부항목: row.세부항목 || "",
      단위: row.단위,
      grades,
      환산계수: envFactor,
      보정계수: 보정계수값,
      적용배율: multiplier,
      비고: `환산계수 ${row.환산계수 || "없음"}`,
      정의: row.정의 || "",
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
};
