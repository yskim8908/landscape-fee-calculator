// 교통 바구니 — 실제 운영 계산엔진(traffic/calc.js) + 품셈 25개를 그대로 돌려서 라이브러리에
// 꽂는 검증 스크립트. 환경·관로세척과 완전히 같은 탭 구성이다.
//
// 탭 순서: 1.설계표지 2.갑지 3.총괄 4.일위대가 5.투입인원수 산정 6.보정계수·환산계수 산출
//          7.경비 8.노임단가 9.엔지니어링공제비
//
// 교통만의 특이사항: GRADES에 "보조" 등급이 있는데, 공식 노임단가 고시에 없어서 운영 코드가
// "고급숙련기술자" 단가로 대신 쓴다(calc.js BOJO_WAGE_PROXY_GRADE) — wageKeyByGrade로 처리.
// 또, α×β는 사업 전체에 공통으로 걸리는 "단일" 배율이라(환경·관로세척처럼 과업마다 다른 게
// 아니라) "6.보정계수·환산계수 산출" 탭의 과업별 적용배율은 선택 제외 항목만 0이고 나머지는
// 전부 같은 값이다.

const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");

const lib = require("./excelLibrarySample.js");
const trafficCalc = require("../yongyeok/functions/serviceBlueprint/traffic/calc.js");
const envCalc = require("../yongyeok/functions/serviceBlueprint/environment/calc.js");

const TRAFFIC_SECTOR_COL = 5; // 노임단가표 "건설" 열 — calc.js의 WAGE_FIELD와 일치
const WAGE_KEY_BY_GRADE = { 보조: trafficCalc.BOJO_WAGE_PROXY_GRADE || "고급숙련기술자" };

const criteriaDir = path.join(__dirname, "..", "yongyeok", "functions", "serviceBlueprint", "traffic", "data", "criteria");
const criteriaRows = fs
  .readdirSync(criteriaDir)
  .filter((f) => f.endsWith(".json"))
  .sort()
  .map((f) => {
    const d = JSON.parse(fs.readFileSync(path.join(criteriaDir, f), "utf8"));
    return { 업무구분: d.업무구분, 세부항목: d.세부항목, grades: d.grades || {}, 선택: !!d.선택 };
  });

const WAGE_GRADE_ORDER = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자", "고급숙련기술자", "중급숙련기술자", "초급숙련기술자"];
const wageDir = path.join(__dirname, "..", "yongyeok", "functions", "serviceBlueprint", "common", "data", "wage_rates");
const wageTable = WAGE_GRADE_ORDER.map((g) => ({ 직종명: g, ...JSON.parse(fs.readFileSync(path.join(wageDir, `${g}.json`), "utf8")) }));
const rawWageByGrade = {};
WAGE_GRADE_ORDER.forEach((g) => (rawWageByGrade[g] = Number(JSON.parse(fs.readFileSync(path.join(wageDir, `${g}.json`), "utf8"))["건설"]) || 0));
const wageByGrade = {};
trafficCalc.GRADES.forEach((g) => (wageByGrade[g] = g === "보조" ? rawWageByGrade[WAGE_KEY_BY_GRADE.보조] : rawWageByGrade[g]));

const threshold = JSON.parse(
  fs.readFileSync(path.join(__dirname, "..", "yongyeok", "functions", "serviceBlueprint", "traffic", "data", "thresholds", "일반업무시설.json"), "utf8")
);

// ---- 가상의 실제 사업 조건(실제 사업 정보가 없어 예시로 정한 값) ----
const INPUT = {
  용도: "일반업무시설",
  사업규모: 50000,
  region: "도시교통정비지역",
  약식: false,
  용역명: "OO 업무시설 신축 교통영향평가 용역",
  발주기관명: "OO시청",
};

const Y = threshold[INPUT.region];
const α = trafficCalc.computeAlpha(INPUT.사업규모, Y);
const β = trafficCalc.computeBeta({ region: INPUT.region, 약식: INPUT.약식 });
const alphaBeta = α * β;

const criteriaResult = trafficCalc.computeCriteriaResult(criteriaRows, alphaBeta, {});
const labor = trafficCalc.computeLaborCost(criteriaResult, wageByGrade);

// ================= 6.보정계수·환산계수 산출 =================
// 교통은 모든 과업에 똑같은 α×β가 걸린다(환경·관로세척처럼 과업별로 다른 게 아니다) —
// 단, "선택" 항목인데 이번 사업에 포함 안 시킨 과업(criteriaResult[i].포함===false)은
// 적용배율을 0으로 보여준다(실제로 그 과업 전체가 빠졌다는 뜻).
const factorRows = criteriaRows.map((row, i) => {
  const included = criteriaResult[i].포함;
  const multiplier = included ? alphaBeta : 0;
  const notes = included ? [`공통배율 α×β = ${alphaBeta}`] : ["선택 항목 — 이번 사업에 미포함"];
  const entry = { 업무구분: `${row.업무구분} - ${row.세부항목}`, 적용배율: Math.round(multiplier * 1e6) / 1e6, 비고: notes.join("") };
  trafficCalc.GRADES.forEach((g) => {
    entry[`기준_${g}`] = row.grades[g] || "";
    entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
  });
  return entry;
});

const 사업조건 = [
  { 항목: "용도", 값: INPUT.용도 },
  { 항목: "사업규모(연면적)", 값: `${INPUT.사업규모.toLocaleString("ko-KR")}㎡` },
  { 항목: "지역구분", 값: INPUT.region },
  { 항목: "약식 교통영향평가 여부", 값: INPUT.약식 ? "약식" : "정식" },
];
const 적용계수 = [
  { 항목: "법정 대상규모 임계값 Y", 값: Y, 설명: `${INPUT.용도} × ${INPUT.region}` },
  { 항목: "α = (사업규모/Y)^(2/5)", 값: α, 설명: `(${INPUT.사업규모}/${Y})^0.4` },
  { 항목: "β (사업유형×지역×약식 가중치)", 값: β, 설명: `지역(${INPUT.region === "교통권역" ? 0.7 : 1.0}) × 약식(${INPUT.약식 ? 0.7 : 1.0})` },
  { 항목: "공통배율 α×β", 값: alphaBeta, 설명: "모든 과업에 동일하게 적용" },
];
const 과업별시작행 = lib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);
const FACTOR_SHEET = "6.보정계수·환산계수 산출";

// ================= 5.투입인원수 산정 =================
const laborItems = criteriaRows.map((row, i) => ({
  업무구분: `${row.업무구분} - ${row.세부항목}`,
  단위: "",
  기간: labor.rows[i].기간 || 1,
  counts: row.grades, // 기준치(원본)
  적용배율: lib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].적용배율),
}));
const { rows: trafficLaborRows, 직접인건비 } = lib.buildLaborRows(
  laborItems,
  trafficCalc.GRADES,
  wageByGrade,
  TRAFFIC_SECTOR_COL,
  3,
  WAGE_KEY_BY_GRADE
);
const trafficMoneyCol = lib.gradeColLetter(trafficCalc.GRADES.length + 3);
const laborRange = `${trafficMoneyCol}3:${trafficMoneyCol}${2 + laborItems.length}`;

// ================= 9.엔지니어링공제비 =================
const 엔지니어링공제비견적 = 920000;
const INSURANCE_SHEET = "9.엔지니어링공제비";

// ================= 3.총괄 =================
const 직접경비 = 5000000;
const 제경비 = 직접인건비 * 1.1;
const 기술료 = (직접인건비 + 제경비) * 0.2;
const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
const 손해공제비 = 엔지니어링공제비견적;
const 합계 = 소계 + 손해공제비;
const 부가세 = 합계 * 0.1;
const 총용역비 = 합계 + 부가세;

console.log(`사업규모=${INPUT.사업규모}㎡, 임계값(${INPUT.region})=${Y}㎡, α=${α}, β=${β}, α×β=${alphaBeta}`);
console.log("JS로 계산한 체인:", { 직접인건비, 제경비: Math.round(제경비), 기술료: Math.round(기술료), 소계: Math.round(소계), 손해공제비, 합계: Math.round(합계), 부가세: Math.round(부가세), 총용역비: Math.round(총용역비) });
console.log("(참고) 손해배상공제료가 엔지니어링공제비 견적값으로 바뀌어 총액은 production과 1:1로 같지 않다 — 의도된 차이. 직접인건비만 production과 대조 가능.");

async function main() {
  const wb = new ExcelJS.Workbook();

  lib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도: "2026년", 용역명: INPUT.용역명, 발주기관명: INPUT.발주기관명 });

  lib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명: INPUT.용역명,
    작성연월: "2026년 12월",
    사업위치: "OO시 OO구 OO동 일원",
    사업개요: [`용도 : ${INPUT.용도}`, `연면적 : ${INPUT.사업규모.toLocaleString("ko-KR")}㎡`, `구역 : ${INPUT.region}`],
    사업기간: "착수일로부터 4개월",
    총용역비: lib.formulaCell("'3.총괄'!I12", Math.round(총용역비)),
    순용역비: lib.formulaCell("'3.총괄'!I10", Math.round(합계)),
    부가가치세: lib.formulaCell("'3.총괄'!I11", Math.round(부가세)),
    발주기관명: INPUT.발주기관명,
  });

  lib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    rows: [
      { label: "1. 직접인건비", 노무비: lib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: lib.formulaCell("E3", 직접인건비) },
      { label: "2. 직접경비", 경비금액: lib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: lib.formulaCell("G4", 직접경비) },
      { label: "3. 제경비", 합계금액: lib.formulaCell("I3*110/100", 제경비), 비고: "직접인건비×110%" },
      { label: "4. 기술료", 합계금액: lib.formulaCell("(I3+I5)*20/100", 기술료), 비고: "(직접인건비+제경비)×20%" },
      { label: "소   계", 합계금액: lib.formulaCell("SUM(I3:I6)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: lib.formulaCell(`'${INSURANCE_SHEET}'!B5`, 손해공제비), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: lib.formulaCell("SUM(I7:I9)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: lib.formulaCell("I10*10/100", 부가세), 비고: "합계×10%" },
      { label: "총 용 역 비", 합계금액: lib.formulaCell("I10+I11", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} - ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: trafficCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  lib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: lib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, TRAFFIC_SECTOR_COL, 3, WAGE_KEY_BY_GRADE),
  });

  lib.buildLaborEstimateSheet(wb.addWorksheet("5.투입인원수 산정"), { GRADES: trafficCalc.GRADES, rows: trafficLaborRows });

  const factorSheetResult = lib.buildFactorSheet(wb.addWorksheet(FACTOR_SHEET), {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "적용배율", type: "qty", header: "적용배율" },
        { key: "비고", type: "note", header: "비 고" },
        ...trafficCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...trafficCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${FACTOR_SHEET}" 레이아웃(${factorSheetResult.과업별시작행})이 어긋났다.`);
  }

  lib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: [
      { 항목: "제출도서 인쇄비", 산출내역: "보고서 20부 × 150,000원", 수량: 1, 단위: "식", 단가: 3000000, 금액: 3000000 },
      { 항목: "홍보비", 산출내역: "주민공람 안내문 등", 수량: 1, 단위: "식", 단가: 1200000, 금액: 1200000 },
      { 항목: "현장조사 경비", 산출내역: "교통량조사 외주", 수량: 1, 단위: "식", 단가: 800000, 금액: 800000 },
    ],
    totalColumns: ["금액"],
  });

  lib.buildListSheet(wb.addWorksheet("8.노임단가"), {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });

  lib.buildEngineeringInsuranceSheet(wb.addWorksheet(INSURANCE_SHEET), { 견적액: 엔지니어링공제비견적 });

  const outPath = path.join(__dirname, "교통_실데이터_검증.xlsx");
  await wb.xlsx.writeFile(outPath);
  console.log("\n생성 완료:", outPath);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
