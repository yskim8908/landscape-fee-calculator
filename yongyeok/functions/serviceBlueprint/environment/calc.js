// 소규모 환경영향평가 대행비 산정 — 엔지니어링사업대가기준 계열이 아니라 환경부가 별도로 정한
// 품셈(환경영향평가법 제43조 등)을 쓴다. 옛 Streamlit 견본(modules/environment.py)의 계산 로직을
// 그대로 포팅한 것 — 수치·공식은 그 파일과 1:1로 대응한다.
// 데이터(품셈 기준표·노임단가·보험요율)는 처음엔 구글시트 CSV에서 받아왔으나, 그건 개인 시트라
// 전문성·접근통제 면에서 적절치 않다는 판단으로 Firestore 컬렉션으로 옮겼다(2026-11-05):
// pumsem_environment_criteria / pumsem_wage_rates — 값 수정은
// Firebase 콘솔에서 문서를 직접 고치면 된다. 계산 로직 자체는 db를 인자로만 받고 firebase-admin을
// 직접 require하지 않는다(테스트·재사용을 쉽게 하려는 원래 의도를 유지).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];

async function fetchCriteriaRows(db) {
  const snap = await db.collection("pumsem_environment_criteria").orderBy("order").get();
  return snap.docs.map((d) => {
    const data = d.data();
    // 2026-12-19: 필드를 하나하나 골라 담다가 "정의"를 빠뜨렸던 버그 이후, 문서 전체를
    // 먼저 펼쳐 담고(앞으로 생길 필드도 자동 포함) 타입 변환이 필요한 것만 덮어쓰는 방식으로 변경.
    return {
      ...data,
      단위: data.단위 || "",
      grades: data.grades || {},
      환산계수: Number(data.환산계수) || 0,
      보정가: !!data.보정가,
      보정나: !!data.보정나,
      보정다: !!data.보정다,
      보정라: !!data.보정라,
    };
  });
}

async function fetchWageByGrade(db) {
  const snap = await db.collection("pumsem_wage_rates").get();
  const byGrade = {};
  snap.docs.forEach((d) => {
    byGrade[d.id] = Number(d.data().환경) || 0;
  });
  return byGrade;
}

// 노임단가 컬렉션을 "직종명 + 분야별 숫자" 행 목록 그대로 돌려준다 —
// 엑셀 산출내역서의 노임단가 참고 시트를 그대로 복제해 넣는 용도.
async function fetchWageTableRows(db) {
  const snap = await db.collection("pumsem_wage_rates").orderBy("order").get();
  return snap.docs.map((d) => ({ 직종명: d.id, ...d.data() }));
}

function round2(x) {
  return Math.round(x * 100) / 100;
}

// environment.py의 α1 산정 규칙(환산계수 1/2/3)과 1:1 대응.
function alpha1(rule, area) {
  const A = Number(area) || 0;
  if (rule === 1) return 1.0;
  if (rule === 2) {
    if (A <= 10000) return 0.25;
    if (A <= 100000) return Math.round(Math.pow(A / 100000, 0.6) * 1000) / 1000;
    if (A <= 1000000) return Math.round(Math.pow(A / 100000, 0.3) * 1000) / 1000;
    return 2.0;
  }
  if (rule === 3) {
    if (A <= 30000) return 0.49;
    if (A <= 1000000) return Math.round(Math.pow(A / 100000, 0.6) * 1000) / 1000;
    return 3.98;
  }
  return 1.0;
}

/**
 * corrections: { 가: "2·3등급권역" | "1등급권역및별도관리지역", 나: boolean(대상), 다: boolean(대상), 라: boolean(대상) }
 * (가)만 2지선다 질문이고 나머지 셋은 "대상/미대상" — environment.py의 selectbox 4개와 동일.
 */
function computeCriteriaResult(criteriaRows, area, corrections) {
  const factor가 = corrections.가 === "1등급권역및별도관리지역" ? 1.2 : 1.0;
  const factor나 = corrections.나 ? 2.0 : 1.0;
  const factor다 = corrections.다 ? 1.15 : 1.0;
  const factor라 = corrections.라 ? 1.4 : 1.0;

  return criteriaRows.map((row) => {
    const a1 = alpha1(row.환산계수, area);
    let 보정계수 = 1;
    if (row.보정가) 보정계수 *= factor가;
    if (row.보정나) 보정계수 *= factor나;
    if (row.보정다) 보정계수 *= factor다;
    if (row.보정라) 보정계수 *= factor라;
    보정계수 = Math.round(보정계수 * 1e6) / 1e6;
    const grades = {};
    for (const g of GRADES) {
      const base = row.grades[g];
      if (!base || base <= 0) {
        grades[g] = 0;
        continue;
      }
      grades[g] = round2(base * a1 * 보정계수);
    }
    // α1은 기존 호환용(적용계수 블록이 참조), 환산계수/보정계수는 "5.투입인원수 산정" 탭에
    // 칸을 분리해 보여주려고 추가(2026-12-27) — α1과 환산계수는 항상 같은 값이다.
    return { 업무구분: row.업무구분, 단위: row.단위, grades, α1: a1, 환산계수: a1, 보정계수 };
  });
}

// criteriaResult 각 행 × 노임단가(환경) × 기간(기본 1일) → 직접인건비 합계.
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

/**
 * rates: { 제경비율=110, 직접경비=5000000, 기술료율=20, 공제율=0.432, 부가세율=10 } (전부 % 단위, 직접경비는 원)
 */
function computeStatement(직접인건비, rates) {
  const 제경비율 = rates.제경비율 ?? 110;
  const 직접경비 = rates.직접경비 ?? 5000000;
  const 기술료율 = rates.기술료율 ?? 20;
  const 공제율 = rates.공제율 ?? 0.432;
  const 부가세율 = rates.부가세율 ?? 10;

  const 제경비 = 직접인건비 * 제경비율 / 100;
  const 기술료 = (직접인건비 + 제경비) * 기술료율 / 100;
  const 손해공제비 = (직접인건비 + 제경비 + 직접경비 + 기술료) * 공제율 / 100;
  const 부가세 = (직접인건비 + 제경비 + 직접경비 + 기술료 + 손해공제비) * 부가세율 / 100;
  const 도급예정액 = 직접인건비 + 제경비 + 직접경비 + 기술료 + 손해공제비 + 부가세;

  const round = (x) => Math.round(x);
  return {
    rates: { 제경비율, 직접경비, 기술료율, 공제율, 부가세율 },
    rows: [
      { 공종: "직접인건비", 금액: round(직접인건비) },
      { 공종: "제경비", 금액: round(제경비), 비고: `${제경비율}%` },
      { 공종: "직접경비", 금액: round(직접경비) },
      { 공종: "기술료", 금액: round(기술료), 비고: `${기술료율}%` },
      { 공종: "손해공제비", 금액: round(손해공제비), 비고: `${공제율}%` },
      { 공종: "부가가치세", 금액: round(부가세), 비고: `${부가세율}%` },
      { 공종: "도급예정액", 금액: round(도급예정액) },
    ],
    도급예정액: round(도급예정액),
  };
}

function formatArea(area) {
  return `${Number(area).toLocaleString("ko-KR")}㎡`;
}

function formatPeriod(days) {
  return `착수일로부터 ${Number(days).toLocaleString("ko-KR")}일`;
}

module.exports = {
  GRADES,
  fetchCriteriaRows,
  fetchWageByGrade,
  fetchWageTableRows,
  computeCriteriaResult,
  computeLaborCost,
  computeStatement,
  formatArea,
  formatPeriod,
};
