// 환경 바구니 — 실제 운영 계산엔진(environment/calc.js) + 품셈 46개를 그대로 돌려서
// 라이브러리에 꽂는 검증 스크립트. 관로세척(build_pipecleaning_real.js)과 완전히 같은
// 패턴·탭 구성이다.
//
// 탭 순서: 1.설계표지 2.갑지 3.총괄 4.일위대가 5.투입인원수 산정 6.보정계수·환산계수 산출
//          7.경비 8.노임단가 9.엔지니어링공제비
// · "5.투입인원수 산정"의 등급 칸엔 품셈 원본(기준치)만 넣고, 그 뒤 "적용배율" 칸이
//   "6.보정계수·환산계수 산출" 탭을 그대로 참조한다.
// · "9.엔지니어링공제비"는 공식(0.432%) 추정이 아니라 사람이 넣는 실제 견적값이고,
//   "3.총괄"의 손해배상공제료가 그 값을 그대로 받는다.

const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");

const lib = require("./excelLibrarySample.js");
const envCalc = require("../yongyeok/functions/serviceBlueprint/environment/calc.js");

const ENV_SECTOR_COL = 6; // 노임단가표 "환경" 열

const criteriaDir = path.join(__dirname, "..", "yongyeok", "functions", "serviceBlueprint", "environment", "data", "criteria");
const criteriaRows = fs
  .readdirSync(criteriaDir)
  .filter((f) => f.endsWith(".json"))
  .sort()
  .map((f) => {
    const d = JSON.parse(fs.readFileSync(path.join(criteriaDir, f), "utf8"));
    return {
      업무구분: d.업무구분,
      단위: d.단위 || "",
      grades: d.grades || {},
      환산계수: Number(d.환산계수) || 0,
      보정가: !!d.보정가,
      보정나: !!d.보정나,
      보정다: !!d.보정다,
      보정라: !!d.보정라,
    };
  });

const WAGE_GRADE_ORDER = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자", "고급숙련기술자", "중급숙련기술자", "초급숙련기술자"];
const wageDir = path.join(__dirname, "..", "yongyeok", "functions", "serviceBlueprint", "common", "data", "wage_rates");
const wageTable = WAGE_GRADE_ORDER.map((g) => ({ 직종명: g, ...JSON.parse(fs.readFileSync(path.join(wageDir, `${g}.json`), "utf8")) }));
const wageByGrade = {};
envCalc.GRADES.forEach((g) => (wageByGrade[g] = Number(JSON.parse(fs.readFileSync(path.join(wageDir, `${g}.json`), "utf8")).환경) || 0));

// ---- 가상의 실제 사업 조건(실제 사업 정보가 없어 예시로 정한 값) ----
const INPUT = {
  면적: 85000,
  corrections: { 가: "2·3등급권역", 나: false, 다: true, 라: false },
  용역명: "OO지구 환경영향평가 용역",
  발주기관명: "OO시청",
};

const criteriaResult = envCalc.computeCriteriaResult(criteriaRows, INPUT.면적, INPUT.corrections);
const labor = envCalc.computeLaborCost(criteriaResult, wageByGrade);

// ================= 6.보정계수·환산계수 산출 — 데이터 구성 =================
// α1은 criteriaResult[i].α1을 그대로 읽는다(environment/calc.js가 이미 계산해놓은 값).
// factor가/나/다/라는 calc.js 내부에서만 쓰는 상수라 export가 안 돼 있어, 소스에 적힌
// 그대로(가=1.2/1.0, 나=2.0/1.0, 다=1.15/1.0, 라=1.4/1.0) 적어뒀다 — 이 숫자가 실제로
// 맞는지는 criteriaResult의 최종값(그 계산은 calc.js가 함)과 직접인건비 일치로 검증한다.
const RULE_LABEL = { 0: "미적용(고정 1.0)", 1: "규칙1(고정 1.0)", 2: "규칙2(면적 함수)", 3: "규칙3(면적 함수)" };
const factor가 = INPUT.corrections.가 === "1등급권역및별도관리지역" ? 1.2 : 1.0;
const factor나 = INPUT.corrections.나 ? 2.0 : 1.0;
const factor다 = INPUT.corrections.다 ? 1.15 : 1.0;
const factor라 = INPUT.corrections.라 ? 1.4 : 1.0;

const factorRows = criteriaRows.map((row, i) => {
  const notes = [`환산계수 ${RULE_LABEL[row.환산계수] ?? row.환산계수}`];
  let multiplier = criteriaResult[i].α1;
  if (row.보정가) {
    notes.push(`가 보정×${factor가}`);
    multiplier *= factor가;
  }
  if (row.보정나) {
    notes.push(`나 보정×${factor나}`);
    multiplier *= factor나;
  }
  if (row.보정다) {
    notes.push(`다 보정×${factor다}`);
    multiplier *= factor다;
  }
  if (row.보정라) {
    notes.push(`라 보정×${factor라}`);
    multiplier *= factor라;
  }
  const entry = {
    업무구분: row.업무구분,
    적용배율: Math.round(multiplier * 1e6) / 1e6,
    비고: notes.join(" + "),
  };
  envCalc.GRADES.forEach((g) => {
    entry[`기준_${g}`] = row.grades[g] || "";
    entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
  });
  return entry;
});

const 사업조건 = [
  { 항목: "사업면적", 값: `${INPUT.면적.toLocaleString("ko-KR")}㎡` },
  { 항목: "등급권역(가)", 값: INPUT.corrections.가 },
  { 항목: "나 대상여부", 값: INPUT.corrections.나 ? "대상" : "미대상" },
  { 항목: "다 대상여부", 값: INPUT.corrections.다 ? "대상" : "미대상" },
  { 항목: "라 대상여부", 값: INPUT.corrections.라 ? "대상" : "미대상" },
];
const 적용계수 = [
  { 항목: "환산계수 규칙2 α1 (면적 85,000㎡ 기준)", 값: criteriaResult.find((r, i) => criteriaRows[i].환산계수 === 2)?.α1 ?? "", 설명: "면적 함수(알파1 규칙2)" },
  { 항목: "환산계수 규칙3 α1 (면적 85,000㎡ 기준)", 값: criteriaResult.find((r, i) => criteriaRows[i].환산계수 === 3)?.α1 ?? "", 설명: "면적 함수(알파1 규칙3)" },
  { 항목: "보정가 배율", 값: factor가, 설명: `등급권역: ${INPUT.corrections.가}` },
  { 항목: "보정나 배율", 값: factor나, 설명: INPUT.corrections.나 ? "대상" : "미대상 → 1.0" },
  { 항목: "보정다 배율", 값: factor다, 설명: INPUT.corrections.다 ? "대상" : "미대상 → 1.0" },
  { 항목: "보정라 배율", 값: factor라, 설명: INPUT.corrections.라 ? "대상" : "미대상 → 1.0" },
];
const 과업별시작행 = lib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);
const FACTOR_SHEET = "6.보정계수·환산계수 산출";

// ================= 5.투입인원수 산정 =================
const laborItems = criteriaRows.map((row, i) => ({
  업무구분: row.업무구분,
  단위: row.단위,
  기간: labor.rows[i].기간 || 1,
  counts: row.grades, // 기준치(원본)
  적용배율: lib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].적용배율),
}));
const { rows: envLaborRows, 직접인건비 } = lib.buildLaborRows(laborItems, envCalc.GRADES, wageByGrade, ENV_SECTOR_COL);
const envMoneyCol = lib.gradeColLetter(envCalc.GRADES.length + 3);
const laborRange = `${envMoneyCol}3:${envMoneyCol}${2 + laborItems.length}`;

// ================= 9.엔지니어링공제비 =================
const 엔지니어링공제비견적 = 880000;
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

console.log("JS로 계산한 체인:", { 직접인건비, 제경비: Math.round(제경비), 기술료: Math.round(기술료), 소계: Math.round(소계), 손해공제비, 합계: Math.round(합계), 부가세: Math.round(부가세), 총용역비: Math.round(총용역비) });
console.log("(참고) 손해배상공제료가 production의 0.432% 추정 대신 엔지니어링공제비 견적값을 쓰므로 총액은 더 이상 1:1로 같지 않다 — 의도된 차이. 직접인건비만 production과 대조 가능.");

async function main() {
  const wb = new ExcelJS.Workbook();

  lib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도: "2026년", 용역명: INPUT.용역명, 발주기관명: INPUT.발주기관명 });

  lib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명: INPUT.용역명,
    작성연월: "2026년 12월",
    사업위치: "OO시 OO구 OO동 일원",
    사업개요: [`사업면적 : ${INPUT.면적.toLocaleString("ko-KR")}㎡`, `등급권역 : ${INPUT.corrections.가}`],
    사업기간: "착수일로부터 6개월",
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
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: envCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  lib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: lib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, ENV_SECTOR_COL),
  });

  lib.buildLaborEstimateSheet(wb.addWorksheet("5.투입인원수 산정"), { GRADES: envCalc.GRADES, rows: envLaborRows });

  const factorSheetResult = lib.buildFactorSheet(wb.addWorksheet(FACTOR_SHEET), {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "적용배율", type: "qty", header: "적용배율" },
        { key: "비고", type: "note", header: "비 고" },
        ...envCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...envCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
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
      { 항목: "홍보비", 산출내역: "주민설명회 현수막·안내문 등", 수량: 1, 단위: "식", 단가: 1200000, 금액: 1200000 },
      { 항목: "현장조사 경비", 산출내역: "시료채취·분석 외주", 수량: 1, 단위: "식", 단가: 800000, 금액: 800000 },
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

  const outPath = path.join(__dirname, "환경_실데이터_검증.xlsx");
  await wb.xlsx.writeFile(outPath);
  console.log("\n생성 완료:", outPath);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
