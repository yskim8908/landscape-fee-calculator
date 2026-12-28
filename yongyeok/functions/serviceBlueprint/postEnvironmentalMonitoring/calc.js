// 사후환경영향조사 대행비 산정 — 「소규모 환경영향평가 및 사후환경영향조사 대행」 품셈 제3장
// (환경영향평가법 제36조, 같은 법 시행규칙 제19조)을 포팅한 것. 4개 변형(variant)이 있다:
// construction_area(공사중 면사업)/construction_linear(공사중 선사업)/
// operation_area(운영중 면사업)/operation_linear(운영중 선사업) — 업무정의(무엇을 조사하는지)는
// 4종 전부 동일하고, 투입인원수 기준표 숫자와 환산계수 공식(면적 vs 길이 기준)만 다르다(2026-12-08
// 전수 diff로 확인). computeStatement/formatPeriod 등 공용 함수는 environment/calc.js를 그대로 쓴다
// (traffic/pipecleaning/road_detail과 동일한 기존 관례).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];

const VARIANTS = ["construction_area", "construction_linear", "operation_area", "operation_linear"];
const AREA_VARIANTS = ["construction_area", "operation_area"];
const LINEAR_VARIANTS = ["construction_linear", "operation_linear"];

// 부록Ⅱ(환경영향평가 대상사업 기준규모, 환경영향평가법 시행령 [별표3])의 "항만 외곽시설" 코드 —
// 이 코드를 고른 사업은 환산계수②③ 전부 1.00 고정(거리와 무관, 품셈 원문의 별도 예외 규정).
const HARBOR_OUTER_FACILITY_CODES = ["04가1)", "04나1)", "04라1)", "04마1)", "04바1)"];

function collectionName(variant) {
  return `pumsem_post_eia_criteria_${variant}`;
}

async function fetchCriteriaRows(db, variant) {
  const snap = await db.collection(collectionName(variant)).orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    // 2026-12-19: 필드를 하나하나 골라 담다가 "정의"를 빠뜨렸던 버그 이후, 문서 전체를
    // 먼저 펼쳐 담고(앞으로 생길 필드도 자동 포함) 타입 변환이 필요한 것만 덮어쓰는 방식으로 변경.
    return {
      ...data,
      단위: data.단위 || "",
      grades: data.grades || {},
      환산계수: Number(data.환산계수) || 0,
      보정기간: !!data.보정기간,
      보정횟수: !!data.보정횟수,
      보정등급: !!data.보정등급,
    };
  });
}

// 노임단가 분야 컬럼은 전용 항목이 없어 "건설"로 지정 — 교통영향평가·상수도관망세척과 동일한 사유.
const WAGE_FIELD = "건설";
async function fetchWageByGrade(db) {
  const snap = await db.collection("pumsem_wage_rates").get();
  const byGrade = {};
  snap.docs.forEach((d) => {
    byGrade[d.id] = Number(d.data()[WAGE_FIELD]) || 0;
  });
  return byGrade;
}

// 부록Ⅱ(공통) — 업종코드별 기준면적(As)/기준길이(Ls). 환경·교통 바구니가 공유하는 common 폴더에 둔다.
async function fetchScaleThreshold(db, code) {
  const doc = await db.collection("pumsem_eia_scale_thresholds").doc(code.replace(/\//g, "·")).get();
  if (!doc.exists) throw new Error(`부록Ⅱ에 없는 업종코드입니다: ${code}`);
  const data = doc.data();
  return { value: Number(data.scale_value) || 0, unit: data.scale_unit || "", example: data.example || "" };
}

function round2(x) {
  return Math.round(x * 100) / 100;
}
function round3(x) {
  return Math.round(x * 1000) / 1000;
}

// 환산계수② — 면사업: A/As ≤20 → (A/As)^0.3, >20 → 2.46 / 선사업: 항만외곽시설=1.00 고정,
// 그 외 (L/Ls) ≤20 → (L/Ls)^0.4, >20 → 3.31.
function alpha2(variant, scale, thresholdValue, isHarborOuterFacility) {
  if (LINEAR_VARIANTS.includes(variant) && isHarborOuterFacility) return 1.0;
  const ratio = thresholdValue > 0 ? scale / thresholdValue : 0;
  if (AREA_VARIANTS.includes(variant)) {
    if (ratio <= 20) return round3(Math.pow(ratio, 0.3));
    return 2.46;
  }
  if (ratio <= 20) return round3(Math.pow(ratio, 0.4));
  return 3.31;
}

// 환산계수③(동ㆍ식물상) — 면사업: A≤100,000→0.52 / 100,000<A≤6,000,000→(A/300,000)^0.6 / >6,000,000→6.03
// 선사업: 항만외곽시설=1.00 고정, 그 외 L≤2→0.58 / 2<L≤100→(L/5)^0.6 / >100→6.03.
function alpha3(variant, scale, isHarborOuterFacility) {
  if (LINEAR_VARIANTS.includes(variant) && isHarborOuterFacility) return 1.0;
  if (AREA_VARIANTS.includes(variant)) {
    const A = Number(scale) || 0;
    if (A <= 100000) return 0.52;
    if (A <= 6000000) return round3(Math.pow(A / 300000, 0.6));
    return 6.03;
  }
  const L = Number(scale) || 0;
  if (L <= 2) return 0.58;
  if (L <= 100) return round3(Math.pow(L / 5, 0.6));
  return 6.03;
}

function alpha(rule, variant, scale, thresholdValue, isHarborOuterFacility) {
  if (rule === 1) return 1.0;
  if (rule === 2) return alpha2(variant, scale, thresholdValue, isHarborOuterFacility);
  if (rule === 3) return alpha3(variant, scale, isHarborOuterFacility);
  return 1.0; // 해양환경 등 "해양수산부 별도 기준 적용" 항목(환산계수 0으로 들어온 행) — grades가 전부 0이라 영향 없음.
}

/**
 * variant: VARIANTS 중 하나
 * scale: 면사업=대상면적(㎡), 선사업=L1+0.4×L2(㎞) 합산값(호출부에서 미리 계산해 넘김)
 * thresholdValue: 부록Ⅱ에서 조회한 As(면사업) 또는 Ls(선사업)
 * isHarborOuterFacility: 부록Ⅱ 업종코드가 항만 외곽시설 5종 중 하나인지
 * corrections: { 조사기간: number(Dy, 년), 조사횟수: number(Nap, 회/년), 등급: "1등급" | "2·3등급" }
 *   — ㉮㉯는 환경(소규모)의 보정계수와 달리 2택1 토글이 아니라 "입력한 수를 그대로 곱하는" 보정이다.
 */
function computeCriteriaResult(criteriaRows, variant, scale, thresholdValue, isHarborOuterFacility, corrections) {
  if (!VARIANTS.includes(variant)) throw new Error(`알 수 없는 variant입니다: ${variant}`);
  const factor등급 = corrections.등급 === "1등급" ? 1.2 : 1.0;
  const factor기간 = Math.max(Number(corrections.조사기간) || 1, 1);
  const factor횟수 = Math.max(Number(corrections.조사횟수) || 1, 1);

  return criteriaRows.map((row) => {
    const a = alpha(row.환산계수, variant, scale, thresholdValue, isHarborOuterFacility);
    let 보정계수 = 1;
    if (row.보정기간) 보정계수 *= factor기간;
    if (row.보정횟수) 보정계수 *= factor횟수;
    if (row.보정등급) 보정계수 *= factor등급;
    보정계수 = round3(보정계수);
    const 적용배율 = round3(a * 보정계수);

    const grades = {};
    for (const g of GRADES) {
      const base = Number(row.grades[g]) || 0;
      grades[g] = base <= 0 ? 0 : round2(base * 적용배율);
    }
    const 비고 = [
      `환산계수${row.환산계수 || "없음"}`,
      row.보정기간 ? `조사기간×${factor기간}` : null,
      row.보정횟수 ? `조사횟수×${factor횟수}` : null,
      row.보정등급 ? `등급×${factor등급}` : null,
    ].filter(Boolean).join(", ");
    // 환산계수/보정계수는 "5.투입인원수 산정" 탭 칸 분리용(2026-12-27 추가), 적용배율은 기존 호환용.
    return { 업무구분: row.업무구분, 단위: row.단위, grades, 환산계수: a, 보정계수, 적용배율, 비고 };
  });
}

// criteriaResult × 노임단가(건설) × 기간(기본 1일) → 직접인건비. 환경·교통·관로세척과 동일 패턴.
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

function formatScale(variant, scale) {
  const unit = AREA_VARIANTS.includes(variant) ? "㎡" : "㎞";
  return `${Number(scale).toLocaleString("ko-KR")}${unit}`;
}

module.exports = {
  GRADES,
  VARIANTS,
  AREA_VARIANTS,
  LINEAR_VARIANTS,
  WAGE_FIELD,
  HARBOR_OUTER_FACILITY_CODES,
  fetchCriteriaRows,
  fetchWageByGrade,
  fetchScaleThreshold,
  computeCriteriaResult,
  computeLaborCost,
  formatScale,
};
