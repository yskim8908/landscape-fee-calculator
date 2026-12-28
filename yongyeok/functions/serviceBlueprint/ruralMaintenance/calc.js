// 농촌공간정비사업 대행비 산정 — 「농촌공간정비사업 표준품셈」(2024.01 공표, 산업통상자원부)을
// 그대로 코드로 옮긴 것. variant 없음(품셈 원문이 "기본계획" 한 종류만 다룸 — 실시설계는 "시설별
// 개발사업허가"로 넘어가 이 품셈 적용범위 밖). GRADES는 기술사/특급/고급/중급/초급 5등급으로
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] 계열(road/dam 등)과 동일.
//
// 이 바구니의 특징 — "이전지구" 조건부 품목: 1.3, 3.2.1~3.2.9 총 10개 품목은 원문에 "이전지구가
// 있는 경우 시행"이라고 명시돼 있다(제2장 주3). 다른 바구니의 "교량/터널 있을 때만 하위질문"과
// 달리, 여기는 아예 criteriaRows 자체에서 10개 행을 통째로 빼느냐 마느냐의 문제라 criteria JSON에
// `조건부: "이전지구"` 필드를 새로 넣어 표시했다(기존 바구니 어디에도 없던 필드 — 확인 필요).
// 이전지구 유무는 "이전지구면적"이 0보다 큰지로 판단한다(별도 bool 입력을 안 받아도 되게).
//
// 환산계수 ①은 정비지구ㆍ이전지구 면적을 0.7:3 비율로 가중합산하는 복합식이라 다른 바구니의
// 단일 면적식과 다르다. 보정계수는 3축(정비대상시설수/마을수/인구수)이 품목마다 0~3개 조합으로
// 곱해진다(criteria JSON의 보정시설수/보정마을수/보정인구수 불리언 플래그로 표시, dam 바구니의
// 다축 보정계수 패턴과 동일한 방식).

const GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const WAGE_FIELD = "기타"; // 농림분야 — 노임단가 공표표에서 "농림"은 "기타" 컬럼에 포함됨(2026-12-25 사용자 확인)

function collectionName() {
  return "pumsem_rural_maintenance_criteria";
}

async function fetchCriteriaRows(db) {
  const snap = await db.collection(collectionName()).orderBy("order").get();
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

// input: { 정비지구면적, 이전지구면적, 기술협의횟수, 정비대상시설수, 마을수, 인구수 }
function resolveFactor(code, input) {
  const A1 = Math.max(0, Number(input.정비지구면적) || 0);
  const A2 = Math.max(0, Number(input.이전지구면적) || 0);
  switch (code) {
    case 1:
      return round3(Math.pow((0.7 * A1 + 3 * A2) / 230000, 0.2));
    case 2:
      return round3(Math.pow(A1 / 200000, 0.2));
    case 3:
      return round3(Math.pow(A2 / 30000, 0.2));
    case 4: {
      const N1 = Math.max(0, Number(input.기술협의횟수) || 0);
      return N1 <= 4 ? 1 : round3(N1 / 4);
    }
    default:
      return 1;
  }
}

function facilityCountFactor(N) {
  if (N <= 8) return 1.0;
  if (N <= 15) return 1.2;
  return 1.4;
}
function villageCountFactor(N) {
  return N <= 2 ? 1.0 : 1.2;
}
function populationFactor(N) {
  if (N <= 300) return 1.0;
  if (N <= 1000) return 1.2;
  return 1.4;
}

function computeCorrectionFactors(input) {
  return {
    보정시설수: facilityCountFactor(Math.max(0, Number(input.정비대상시설수) || 0)),
    보정마을수: villageCountFactor(Math.max(0, Number(input.마을수) || 0)),
    보정인구수: populationFactor(Math.max(0, Number(input.인구수) || 0)),
  };
}

// 이전지구 없음("이전지구면적"=0)이면 "조건부:이전지구" 품목 10개를 통째로 뺀다.
//
// 중요 — 반드시 이 함수(또는 이걸 거친 결과)만 아래쪽(index.js)에서 계속 재사용할 것:
// index.js에서 "labor.rows[i]"와 "criteriaRows[i]"를 자리 번호로 짝짓는 코드(정의 필드 전달 등,
// 다른 바구니들의 기존 관행)가 있는데, 원본(37개, 필터 전) criteriaRows와 필터링된(27~37개)
// 결과를 서로 다른 배열로 따로 들고 있으면 자리 번호가 밀려서 엉뚱한 품목끼리 짝지어진다
// (2026-12-25, 바구니빌더 테스트 중 사용자 지적으로 설계 확정). index.js 핸들러는
// fetchCriteriaRows() 직후 이 filterApplicableRows()를 바로 호출해 그 결과를 "criteriaRows"로
// 덮어써서, 이후 계산·엑셀·정의 매칭 전부 같은 배열 하나만 쓰도록 할 것.
function filterApplicableRows(criteriaRows, input) {
  const 이전지구있음 = (Number(input.이전지구면적) || 0) > 0;
  return criteriaRows.filter((row) => row.조건부 !== "이전지구" || 이전지구있음);
}

function computeCriteriaResult(criteriaRows, input) {
  const corr = computeCorrectionFactors(input);
  const rows = filterApplicableRows(criteriaRows, input);

  return rows.map((row) => {
    const code = Number(row.환산계수) || 0;
    const envFactor = resolveFactor(code, input);
    let 보정계수값 = 1;
    if (row.보정시설수) 보정계수값 *= corr.보정시설수;
    if (row.보정마을수) 보정계수값 *= corr.보정마을수;
    if (row.보정인구수) 보정계수값 *= corr.보정인구수;
    보정계수값 = round3(보정계수값);
    const multiplier = round3(envFactor * 보정계수값);

    const grades = {};
    GRADES.forEach((g) => {
      grades[g] = round2((Number(row.grades[g]) || 0) * multiplier);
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
      비고: "",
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
  WAGE_FIELD,
  collectionName,
  fetchCriteriaRows,
  fetchWageByGrade,
  filterApplicableRows,
  resolveFactor,
  computeCorrectionFactors,
  computeCriteriaResult,
  computeLaborCost,
};
