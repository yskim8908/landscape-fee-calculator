// 정보통신공사 감리 — 「정보통신공사 감리 표준품셈」(2025.01 공표, 산업통상자원부)을 그대로 코드로
// 옮긴 것. 목차(장 구분) 기준 소분류는 정확히 2개다(2026-12-25 PDF 목차 직접 확인):
//   general   = 제2장 정보통신공사 감리 (일반 정보통신공사)
//   apartment = 제3장 공동주택 정보통신공사 감리
//     — 책임감리원 표(주1~15)와 보조감리원 표(주16~30)를 같은 variant 안에 "역할" 필드로 합쳤다.
//       두 표가 기본업무/단위/환산계수 값이 완전히 동일하고, 보조감리원 표에만 보정계수
//       ㉮(공공주택특성)가 추가되는 차이뿐이라 별도 소분류로 더 쪼개지 않았다(목차에는 "2) 보조감리원"이
//       "1) 책임감리원"의 하위 항목으로만 있고, 별도 장 구분이 아니다). 보조감리원은 민간주택
//       900세대 초과 또는 공공주택 990세대 초과일 때만 투입된다(제3장 다. 주2) — filterApplicableRows()
//       에서 세대수로 걸러낸다.
//
// ── 이 바구니의 구조적 특이점(다른 바구니와 근본적으로 다른 지점, 전부 "확인 필요") ──
// 1) 등급 표기가 다른 바구니의 "~기술자"가 아니라 "~감리원"이다(기술사/특급감리원/고급감리원/
//    중급감리원/초급감리원 — 제1장 1-4 5)). 노임단가 공표표(Firestore pumsem_wage_rates)는
//    "~기술자" 키로만 존재하므로 GRADE_TO_WAGE_DOC으로 1:1 매핑해 조회한다(의미상 동일 등급이라고
//    가정 — 확인 필요, 틀리면 이 매핑 객체만 수정).
// 2) 제2장(general)은 "고급감리원" 기준으로만 기준인원수가 정의돼 있고, 거기에 환산계수·보정계수를
//    곱해 "고급감리원 환산 투입인원수"를 구한 다음, 그 사업의 실제 "책임감리원 등급"(정보통신공사업법
//    시행령 제8조의3에 따라 법적으로 정해짐 — 품셈 밖의 사람 판단 영역)으로 노임단가비를 곱해
//    환산한다(제2장 다. 주5). 즉 criteria 원본엔 등급별 고정 분배가 없다 — computeCriteriaResult()가
//    호출 시점에 wageByGrade와 선택된 등급(targetGrade)을 받아 그 변환을 수행한다.
// 3) 제3장(apartment)은 애초에 표 헤더가 "해당 책임/보조감리원 등급"이라고만 돼 있고, 제2장과 달리
//    "고급감리원 기준 환산식"이 전혀 없다 — 선택된 등급에 표의 숫자를 그대로(비율 변환 없이) 적용했다
//    (확인 필요: 원문에 명시적 환산식이 없어서 내린 추정 해석. 만약 실제로는 책임/보조감리원도
//    고급감리원 등 특정 기준등급으로 표가 작성된 거라면 이 부분을 다시 짜야 한다).
// 4) criteria JSON에 기존 바구니 공통 관례인 "grades" 객체(등급명→고정 기준인원수)를 두지 않고,
//    "기준인원수" 숫자 하나만 둔다 — 이 품셈은 한 품목에 여러 등급이 동시에 섞여 투입되는 구조가
//    아니라, 프로젝트 전체에서 "선택된 등급 하나"가 모든 품목에 똑같이 적용되는 구조라 grades 객체가
//    오히려 오해를 부른다고 판단했다(확인 필요 — 추후 index.js 연동 시 "4.일위대가" 탭 등과 맞춰보며
//    재검토 필요할 수 있음).
// 5) 환산계수③(공사일수, general 전용)에 쓰이는 α(한국엔지니어링협회 공표 "임금실태조사 결과의
//    월평균 근무일수")는 다른 바구니 어디에도 선례가 없는 상수다 — 코드베이스에 고시 테이블이 없어
//    호출부에서 input.월평균근무일수로 직접 입력받는다(확인 필요: 매년 갱신되는 고시값, 출처/최신
//    숫자 확정 필요 — 잠정 기본값을 두지 않았다. 값을 안 넣으면 환산계수③ 품목은 0이 된다).
// 6) 보정계수 ㉮(공사난이도)는 "각 항목별 보정계수값이 혼재된 경우 가중평균한 값을 적용한다"는 주석이
//    있으나(제2장 라. 하단 주), 이 1차 구현은 보정계수 축별 단일값 선택만 지원한다(사업 구간별로
//    공종분류·지역특성 등이 섞이는 혼재 케이스의 가중평균은 미구현 — 확인 필요/향후 과제).
// 7) 기술지원감리원(총 투입인원수의 10% 내외 별도 가산, 제2장 주3/제3장 주3), 학교 시설 40% 범위
//    감액(제2장 주2), 공동주택 준공 후 3개월 가산(제3장 주4), 공동주택 150세대 미만 시 제2장 적용
//    가능(제3장 주6), 보조감리원 3명 이상일 때 발주자 협의 조정(제3장 주3) 등은 전부 "~할 수 있다"는
//    발주자 재량의 선택적 조정이라 핵심 계산 로직에 넣지 않았다(향후 과제 — 품셈 해석상 틀린 게
//    아니라 범위 밖으로 둔 것).

const GRADES = ["기술사", "특급감리원", "고급감리원", "중급감리원", "초급감리원"];

// 확인 필요: "~감리원"(이 품셈의 등급명)과 노임단가 공표표의 "~기술자" 등급이 동일 등급이라는
// 가정으로 매핑한 것. 틀리면 이 객체만 수정하면 된다.
const GRADE_TO_WAGE_DOC = {
  기술사: "기술사",
  특급감리원: "특급기술자",
  고급감리원: "고급기술자",
  중급감리원: "중급기술자",
  초급감리원: "초급기술자",
};

const WAGE_FIELD = "정보통신"; // 사용자 확정(2026-12-25)

const VARIANTS = ["general", "apartment"];

function collectionName(variant) {
  return `pumsem_info_comm_supervision_criteria_${variant}`;
}

async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => d.data()); // 문서 통째로 반환(화이트리스트 금지 규칙 준수)
}

async function fetchWageByGrade(db) {
  const snap = await db.collection("pumsem_wage_rates").get();
  const byDocId = {};
  snap.docs.forEach((d) => {
    byDocId[d.id] = d.data();
  });
  const byGrade = {};
  GRADES.forEach((g) => {
    const doc = byDocId[GRADE_TO_WAGE_DOC[g]];
    byGrade[g] = doc ? Number(doc[WAGE_FIELD]) || 0 : 0;
  });
  return byGrade;
}

function round2(x) {
  return Math.round(x * 100) / 100;
}
function round3(x) {
  return Math.round(x * 1000) / 1000;
}

// 제3장 다. 주2 — 보조감리원은 민간주택 900세대 초과 또는 공공주택 990세대 초과일 때만 적용된다.
// input: { 주택유형: "민간" | "공공", 세대수: number, ... }
//
// 중요 — 반드시 이 함수(또는 이걸 거친 결과)만 아래쪽(index.js)에서 계속 재사용할 것(ruralMaintenance
// 바구니와 동일한 이유: 원본 criteriaRows와 필터링된 결과를 서로 다른 배열로 따로 들고 있으면 자리
// 번호가 밀려서 엉뚱한 품목끼리 짝지어진다).
function filterApplicableRows(variant, criteriaRows, input) {
  if (variant !== "apartment") return criteriaRows;
  const threshold = input.주택유형 === "공공" ? 990 : 900;
  const 보조적용 = (Number(input.세대수) || 0) > threshold;
  return criteriaRows.filter((row) => row.조건부 !== "보조감리원" || 보조적용);
}

// ── 제2장(general) 환산계수 ──

// Ms(표준 정보통신공사 기간, 개월) — 총공사비는 "억원" 단위.
function standardDurationGeneral(총공사비억) {
  const C = Math.max(Number(총공사비억) || 0, 0);
  let Ms;
  if (C <= 30) Ms = 20 * Math.pow(C / 30, 0.6);
  else if (C <= 100) Ms = 28 * Math.pow(C / 100, 0.28);
  else Ms = 39 * Math.pow(C / 500, 0.2);
  return round3(Ms); // 원문: 소수점 셋째 자리에서 반올림
}

function conversionFactorGeneral(code, input) {
  const Mp = Math.max(Number(input.공사기간Mp) || 0, 0);
  const Ms = standardDurationGeneral(input.총공사비억);
  if (code === 1) return 1.0;
  if (code === 2) return round3(0.3 * Mp + 0.7 * Ms);
  if (code === 3) {
    // 확인 필요: α(월평균 근무일수)는 매년 공표되는 값. 코드베이스에 고시 테이블이 없어 호출부
    // 입력(input.월평균근무일수)에 전적으로 의존한다. 비워서 호출하면 0 처리(해당 품목 0으로 빠짐).
    const alpha = Math.max(Number(input.월평균근무일수) || 0, 0);
    return round3(alpha * (0.3 * Mp + 0.7 * Ms));
  }
  return 1.0;
}

// ── 제2장(general) 보정계수 ──

// ㉮ 공사난이도 — 총공사비 억원.
function difficultyFactorGeneral(총공사비억) {
  const C = Math.max(Number(총공사비억) || 0, 0);
  let d;
  if (C <= 30) d = 0.55 * Math.pow(C / 30, 0.41);
  else if (C <= 100) d = 1.0 * Math.pow(C / 100, 0.48);
  else if (C <= 1000) d = 2.45 * Math.pow(C / 500, 0.55);
  else d = 3.59 * Math.pow(C / 1000, 0.4);
  return round3(d); // 원문: 소수점 셋째 자리에서 반올림
}

// ㉯ 공종분류 — 부록 표 2.2 참고해 사용자가 먼저 "단순/보통/복잡공종"을 판정해 넘겨야 한다.
function workCategoryFactorGeneral(공종분류) {
  if (공종분류 === "단순공종") return 0.9;
  if (공종분류 === "복잡공종") return 1.1;
  return 1.0; // 보통공종(기본값)
}

// ㉰ 공사성격 — 개량 중 "철도 운행선 차단 공정"은 1.3(그 외 개량은 1.2).
function constructionNatureFactorGeneral(공사성격, 철도운행선차단) {
  if (공사성격 === "증설") return 1.1;
  if (공사성격 === "개량") return 철도운행선차단 ? 1.3 : 1.2;
  return 1.0; // 신설(기본값)
}

// ㉱ 지역특성
function regionFactorGeneral(지역특성) {
  if (지역특성 === "도서지역") return 1.1;
  if (지역특성 === "항공및항만") return 1.2;
  return 1.0; // 일반지역(기본값)
}

// ㉲ 원거리특성 — Lp(해당 사업연장, km).
function distanceFactorGeneral(Lp) {
  const L = Math.max(Number(Lp) || 0, 0);
  if (L <= 30) return 1.0;
  return round2(Math.pow(L / 30, 0.2)); // 원문: 소수점 둘째 자리에서 반올림
}

// ㉳ 참여 공사업자수
function contractorCountFactorGeneral(N) {
  const n = Math.max(Number(N) || 0, 0);
  if (n <= 2) return 1.0;
  if (n <= 8) return 1.1;
  if (n <= 15) return 1.2;
  return 1.3;
}

function correctionFactorGeneral(code, input) {
  switch (code) {
    case "㉮":
      return difficultyFactorGeneral(input.총공사비억);
    case "㉯":
      return workCategoryFactorGeneral(input.공종분류);
    case "㉰":
      return constructionNatureFactorGeneral(input.공사성격, !!input.철도운행선차단);
    case "㉱":
      return regionFactorGeneral(input.지역특성);
    case "㉲":
      return distanceFactorGeneral(input.사업연장Lp);
    case "㉳":
      return contractorCountFactorGeneral(input.참여공사업자수);
    default:
      return 1.0;
  }
}

// ── 제3장(apartment) 환산계수 ──
// 환산계수①=Ma/28, ②=Ma. 원문엔 ②(공사개월)에 반올림 규정이 없지만, ①과의 일관성을 위해
// round3을 적용했다(확인 필요).
function conversionFactorApartment(code, input) {
  const Ma = Math.max(Number(input.공사기간Ma) || 0, 0);
  if (code === 1) return round3(Ma / 28);
  if (code === 2) return round3(Ma);
  return 1.0;
}

// ㉮ 공공주택 특성 — 세대수 초과분 비례. filterApplicableRows()를 거치면 이 보정계수가 쓰이는
// 보조감리원 행은 항상 세대수>임계치 상태이므로 결과가 음수/0이 될 일은 없다.
function publicHousingFactorApartment(input) {
  const Nh = Math.max(Number(input.세대수) || 0, 0);
  const threshold = input.주택유형 === "공공" ? 990 : 900;
  if (Nh <= threshold) return 1.0;
  return round3(Nh / threshold - 1.0);
}

function computeRow(variant, row, input) {
  let conv;
  let corr;
  let 비고;
  if (variant === "general") {
    conv = conversionFactorGeneral(row.환산계수, input);
    corr = 1;
    (row.보정계수 || []).forEach((code) => {
      corr *= correctionFactorGeneral(code, input);
    });
    비고 = `환산계수${row.환산계수}, 보정계수${(row.보정계수 || []).join("·") || "없음"}`;
  } else if (variant === "apartment") {
    conv = conversionFactorApartment(row.환산계수, input);
    corr = 1;
    (row.보정계수 || []).forEach((code) => {
      if (code === "㉮") corr *= publicHousingFactorApartment(input);
    });
    비고 = `환산계수${row.환산계수}${(row.보정계수 || []).length ? ", 보정계수㉮" : ""}`;
  } else {
    throw new Error(`알 수 없는 variant입니다: ${variant}`);
  }
  // multiplier는 원래 코드와 똑같이 "반올림 안 한 corr"로 계산한다(기존 투입인원수 값을
  // 한 글자도 안 바꾸려는 목적) — corr은 "환산계수/보정계수" 칸에 보여주기 위한 반올림본일 뿐,
  // 실제 배율 계산에는 안 쓴다.
  const multiplier = round3(conv * corr);
  corr = round3(corr);

  // 원문 제1장 1-4 5) — 각 기본업무별 투입인원수는 소수점 둘째 자리에서 반올림.
  const 기준등급환산투입인원 = round2((Number(row.기준인원수) || 0) * multiplier);
  return { conv, corr, multiplier, 기준등급환산투입인원, 비고 };
}

// 제2장 다. 주5 — "고급감리원"으로 산정된 투입인원수를 해당 사업의 "책임감리원 등급"으로
// 노임단가비를 이용해 환산한다: 대상등급 투입인원수 = 고급감리원 투입인원수 × (고급기술자 노임단가
// ÷ 대상등급 노임단가). 제3장(apartment)은 원문에 이런 환산식이 없어 그대로(비율 변환 없이) 쓴다
// (위 파일 상단 주석 3번 참고, 확인 필요).
function resolveGradeRatio(variant, targetGrade, wageByGrade) {
  if (variant === "apartment") return 1;
  if (targetGrade === "고급감리원") return 1;
  const 고급단가 = Number(wageByGrade && wageByGrade["고급감리원"]) || 0;
  const 대상단가 = Number(wageByGrade && wageByGrade[targetGrade]) || 0;
  if (!고급단가 || !대상단가) return 1; // 노임단가 미입력 시 환산 보류(원값 그대로)
  return 고급단가 / 대상단가;
}
function resolveGradeInvestment(variant, 기준등급환산투입인원, targetGrade, wageByGrade) {
  return round2(기준등급환산투입인원 * resolveGradeRatio(variant, targetGrade, wageByGrade));
}

/**
 * variant: "general" | "apartment"
 * criteriaRows: fetchCriteriaRows() 결과(필터 전)
 * input: 환산계수·보정계수 계산에 필요한 값 전부
 *   - 공통: 공사기간Mp(general) 또는 공사기간Ma(apartment), 총공사비억(general)
 *   - general 전용: 월평균근무일수(환산계수③), 공종분류/공사성격/철도운행선차단/지역특성/
 *     사업연장Lp/참여공사업자수(보정계수 ㉮~㉳)
 *   - apartment 전용: 주택유형("민간"|"공공"), 세대수(보조감리원 적용여부 + 보정계수㉮)
 * targetGrade: { 책임감리원등급, 보조감리원등급 } — GRADES 중 하나씩. general은 책임감리원등급만
 *   사용(제2장엔 보조감리원 개념이 없다).
 * wageByGrade: fetchWageByGrade() 결과(general의 등급 환산에 필요, apartment는 미사용)
 */
function computeCriteriaResult(variant, criteriaRows, input, targetGrade, wageByGrade) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const rows = filterApplicableRows(variant, criteriaRows, input);

  return rows.map((row) => {
    const { conv, corr, multiplier, 기준등급환산투입인원, 비고 } = computeRow(variant, row, input);
    const role = row.역할 || "책임감리원"; // general엔 역할 구분이 없어 책임감리원으로 통일
    const grade = role === "보조감리원" ? targetGrade.보조감리원등급 : targetGrade.책임감리원등급;
    const gradeRatio = resolveGradeRatio(variant, grade, wageByGrade);
    const 투입인원 = resolveGradeInvestment(variant, 기준등급환산투입인원, grade, wageByGrade);

    const grades = {};
    // "5.투입인원수 산정" 탭은 등급칸(기준치)×환산계수×보정계수를 한 번만 곱해서 투입인원을
    // 복원해야 하므로, "기준치" 칸엔 이미 배율이 다 적용된 최종값이 아니라 원본 기준인원수를
    // 넣는다(2026-12-27, 탭5가 criteriaResult.grades를 그대로 가져다 쓰면서 배율을 한 번 더
    // 곱하는 바람에 숫자가 제곱으로 틀어지던 버그를 같이 잡는다).
    const 기준grades = {};
    GRADES.forEach((g) => {
      grades[g] = g === grade ? 투입인원 : 0;
      기준grades[g] = g === grade ? Number(row.기준인원수) || 0 : 0;
    });

    return {
      업무구분: row.업무구분,
      단계: row.단계 || "",
      역할: role,
      단위: row.단위,
      grades,
      기준grades,
      환산계수: conv,
      // 보정계수 칸엔 "보정계수"뿐 아니라 등급환산비(고급감리원→대상등급 노임단가비)까지 묶어서
      // 넣는다 — 원문 공식 자체가 그 둘을 곱한 값이라, 둘을 나눠 봐야 의미가 더 쪼개지지 않는다.
      보정계수: round3(corr * gradeRatio),
      적용배율: multiplier,
      비고,
      정의: row.정의 || "",
    };
  });
}

// criteriaResult × 노임단가 × 기간(기본 1일) → 직접인건비. 다른 바구니와 동일 패턴.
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
  GRADE_TO_WAGE_DOC,
  WAGE_FIELD,
  VARIANTS,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  filterApplicableRows,
  standardDurationGeneral,
  difficultyFactorGeneral,
  workCategoryFactorGeneral,
  constructionNatureFactorGeneral,
  regionFactorGeneral,
  distanceFactorGeneral,
  contractorCountFactorGeneral,
  conversionFactorApartment,
  publicHousingFactorApartment,
  resolveGradeInvestment,
  computeCriteriaResult,
  computeLaborCost,
};
