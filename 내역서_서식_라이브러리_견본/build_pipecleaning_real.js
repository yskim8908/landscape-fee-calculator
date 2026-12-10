// 관로세척 바구니 — 실제 운영 계산엔진(pipecleaning/calc.js) 결과를 라이브러리에 꽂아보는
// 검증용 스크립트. excelLibrarySample.js의 빌더 함수를 그대로 재사용하고, 그 파일의
// main()(환경 예시)은 전혀 건드리지 않는다 — 완전히 별도의 결과 파일을 만든다.
//
// 2026-12-02 갱신 — 탭 순서/구성을 다시 정리:
//   1.설계표지 2.갑지 3.총괄 4.일위대가 5.투입인원수 산정 6.보정계수·환산계수 산출
//   7.경비 8.노임단가 9.엔지니어링공제비(신규)
// · "5.투입인원수 산정"은 이제 등급 칸에 품셈 원본(기준치)을 넣고, 그 뒤에 "적용배율" 칸을
//   추가해서 "6.보정계수·환산계수 산출" 탭을 그대로 참조한다 — 계산 과정이 5번 탭 안에서도
//   보이게 하자는 요청.
// · "9.엔지니어링공제비"는 공식(0.432%)으로 추정하지 않고, 사람이 실제 견적을 입력하는
//   칸을 두고 그 값이 "3.총괄"의 손해배상공제료에 그대로 반영되게 했다.
//
// 참고: 운영 코드(index.js의 buildPipeCleaningExcel)엔 VLOOKUP 열번호 버그(건설 대신 환경
// 참조)가 있다 — 이 스크립트는 그 버그를 재현하지 않고 올바른 분야(건설=5번째 열)로 수식을 건다.

const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");

const lib = require("./excelLibrarySample.js");
const pipeCalc = require("../yongyeok/functions/serviceBlueprint/pipecleaning/calc.js");
const envCalc = require("../yongyeok/functions/serviceBlueprint/environment/calc.js");

const PIPE_SECTOR_COL = 5; // 노임단가표에서 "건설" 열 번호(A=1부터 셀 때 E=5) — calc.js의 WAGE_FIELD와 일치

// ---- 운영 데이터 그대로 읽기 (Firestore 대신 로컬 JSON) ----
const criteriaDir = path.join(__dirname, "..", "yongyeok", "functions", "serviceBlueprint", "pipecleaning", "data", "criteria");
const criteriaRows = fs
  .readdirSync(criteriaDir)
  .filter((f) => f.endsWith(".json"))
  .sort()
  .map((f) => {
    const d = JSON.parse(fs.readFileSync(path.join(criteriaDir, f), "utf8"));
    return {
      업무구분: d.업무구분,
      세부항목: d.세부항목,
      단위: d.단위 || "",
      grades: d.grades || {},
      환산계수: Number(d.환산계수) || 1,
      보정관경: !!d.보정관경,
      보정플러싱: !!d.보정플러싱,
      보정피그맥동류: !!d.보정피그맥동류,
      보정기타공법: !!d.보정기타공법,
    };
  });

const WAGE_GRADE_ORDER = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자", "고급숙련기술자", "중급숙련기술자", "초급숙련기술자"];
const wageDir = path.join(__dirname, "..", "yongyeok", "functions", "serviceBlueprint", "common", "data", "wage_rates");
const wageTable = WAGE_GRADE_ORDER.map((g) => ({ 직종명: g, ...JSON.parse(fs.readFileSync(path.join(wageDir, `${g}.json`), "utf8")) }));
const wageByGrade = {};
pipeCalc.GRADES.forEach((g) => (wageByGrade[g] = Number(JSON.parse(fs.readFileSync(path.join(wageDir, `${g}.json`), "utf8"))[pipeCalc.WAGE_FIELD]) || 0));

// ---- 가상의 실제 사업 조건(실제 사업 정보가 없어 예시로 정한 값) ----
const INPUT = { 세척연장: 5000, 관경: 400, 적용공법: "피그및맥동류세척", 용역명: "OO시 상수도관망 관세척 용역", 발주기관명: "OO시청" };

const criteriaResult = pipeCalc.computeCriteriaResult(criteriaRows, INPUT.세척연장, INPUT.관경, INPUT.적용공법);
const labor = pipeCalc.computeLaborCost(criteriaResult, wageByGrade);

// ================= 6.보정계수·환산계수 산출 — 데이터 구성 (수식 주소 계산용으로 먼저 만든다) =================
// α는 criteriaResult[i].α를 그대로 읽어온다(calc.js가 이미 계산해놓은 값) — 여기서 다시
// 계산하지 않는다. diameterFactor/METHOD_FACTOR도 calc.js가 export해둔 걸 그대로 호출만 한다.
const RULE_LABEL = { 1: "규칙1 (L/300)", 2: "규칙2 ((L/300)^0.7)" };
const D = pipeCalc.diameterFactor(INPUT.관경);
const methodFactor = pipeCalc.METHOD_FACTOR[INPUT.적용공법];
const factorRows = criteriaRows.map((row, i) => {
  const notes = [`환산계수 ${RULE_LABEL[row.환산계수] || row.환산계수}`];
  let multiplier = criteriaResult[i].α;
  if (row.보정관경) {
    notes.push(`관경보정×${D}`);
    multiplier *= D;
  }
  const methodApplies =
    (INPUT.적용공법 === "플러싱" && row.보정플러싱) ||
    (INPUT.적용공법 === "피그및맥동류세척" && row.보정피그맥동류) ||
    (INPUT.적용공법 === "기타공법" && row.보정기타공법);
  if (methodApplies) {
    notes.push(`공법보정×${methodFactor}`);
    multiplier *= methodFactor;
  }
  // 화면엔 소수 2자리만 보이지만(열 서식), 속값은 더 정밀하게 둔다 — 여기서 많이 깎아
  // 반올림하면 11개 과업에 걸쳐 조금씩 쌓여서 직접인건비 총액이 원 단위로 밀린다(실제로
  // 1000분의 1까지만 반올림했을 때 5,500원 정도 어긋나는 걸 확인했다).
  const entry = {
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    적용배율: Math.round(multiplier * 1e6) / 1e6,
    비고: notes.join(" + "),
  };
  pipeCalc.GRADES.forEach((g) => {
    entry[`기준_${g}`] = row.grades[g] || "";
    entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
  });
  return entry;
});

const 사업조건 = [
  { 항목: "세척연장", 값: pipeCalc.formatLength(INPUT.세척연장) },
  { 항목: "관경", 값: `${INPUT.관경}mm` },
  { 항목: "적용공법", 값: INPUT.적용공법 },
];
const 적용계수 = [
  { 항목: "환산계수 규칙1 α (300m 단위)", 값: pipeCalc.computeAlpha(1, INPUT.세척연장), 설명: "L/300" },
  { 항목: "환산계수 규칙2 α (식 단위)", 값: pipeCalc.computeAlpha(2, INPUT.세척연장), 설명: "(L/300)^0.7" },
  { 항목: "관경보정계수 D", 값: D, 설명: "300<관경≤600 → 1.2" },
  { 항목: `공법보정계수(${INPUT.적용공법})`, 값: methodFactor, 설명: "해당 보정이 걸린 과업에만 곱함" },
];
// "5.투입인원수 산정"이 이 탭의 과업별 적용 내역 B열을 행 단위로 참조해야 해서, 시트를
// 실제로 그리기 전에 첫 데이터 행 번호를 먼저 계산해둔다.
const 과업별시작행 = lib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);
const FACTOR_SHEET = "6.보정계수·환산계수 산출";

// ================= 5.투입인원수 산정 — 등급 칸엔 품셈 "원본"(기준치)을 넣고, =================
// ================= 적용배율은 바로 위에서 만든 "6." 탭의 B열을 그대로 참조한다 =================
const laborItems = criteriaRows.map((row, i) => ({
  업무구분: `${row.업무구분.replace(/^\d+\.\s*/, "")} - ${row.세부항목}`,
  단위: row.단위,
  기간: labor.rows[i].기간 || 1,
  counts: row.grades, // 기준치(원본) — criteriaResult가 아니라 criteriaRows에서 가져온다
  적용배율: lib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].적용배율),
}));
const { rows: pipeLaborRows, 직접인건비 } = lib.buildLaborRows(laborItems, pipeCalc.GRADES, wageByGrade, PIPE_SECTOR_COL);
const pipeMoneyCol = lib.gradeColLetter(pipeCalc.GRADES.length + 3); // 등급(N)+적용배율+기간+계 다음 = 금액
const laborRange = `${pipeMoneyCol}3:${pipeMoneyCol}${2 + laborItems.length}`;

// ================= 9.엔지니어링공제비 — 공식 추정이 아니라 사람이 넣는 실제 견적값 =================
// 실제 견적이 아직 없어 예시 숫자를 넣어둔다 — 운영에서는 이 칸을 빈칸으로 두고 사용자가
// 엔지니어링공제조합 홈페이지에서 받은 견적으로 직접 채워야 한다.
const 엔지니어링공제비견적 = 950000;
const INSURANCE_SHEET = "9.엔지니어링공제비";

// ================= 3.총괄 =================
const 직접경비 = 5000000;
const 제경비 = 직접인건비 * 1.1;
const 기술료 = (직접인건비 + 제경비) * 0.2;
const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
const 손해공제비 = 엔지니어링공제비견적; // 더는 0.432% 추정이 아니라 실제 견적값
const 합계 = 소계 + 손해공제비;
const 부가세 = 합계 * 0.1;
const 총용역비 = 합계 + 부가세;

console.log("JS로 계산한 체인:", { 직접인건비, 제경비, 기술료, 소계, 손해공제비, 합계, 부가세, 총용역비 });
console.log("(참고) production computeStatement은 손해공제비를 0.432% 추정으로 계산하므로, 엔지니어링공제비를 실제 견적으로 바꾼 이 버전은 총액이 production과 더 이상 1:1로 같지 않다 — 의도된 차이다.");

async function main() {
  const wb = new ExcelJS.Workbook();

  lib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), {
    연도: "2026년",
    용역명: INPUT.용역명,
    발주기관명: INPUT.발주기관명,
  });

  lib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명: INPUT.용역명,
    작성연월: "2026년 12월",
    사업위치: "OO시 OO구 급수블록 일원",
    사업개요: [
      `세척연장 : ${pipeCalc.formatLength(INPUT.세척연장)}`,
      `관경 : ${INPUT.관경}mm`,
      `적용공법 : ${INPUT.적용공법}`,
    ],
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

  // 등급별 "인원"만 데이터로 넘기고, 단가(VLOOKUP)·금액(수량×단가)·합계(SUM)는
  // buildUnitPriceItems가 전부 수식으로 만들어준다 — 여긴 "최종값"(계수 적용 후)을 그대로
  // 보여주는 목적이라 criteriaResult(조정값)를 쓴다. "왜 그 계수가 곱해졌는지"는 6번 탭 몫.
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: pipeCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  lib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: lib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, PIPE_SECTOR_COL),
  });

  lib.buildLaborEstimateSheet(wb.addWorksheet("5.투입인원수 산정"), {
    GRADES: pipeCalc.GRADES,
    rows: pipeLaborRows,
  });

  const factorSheetResult = lib.buildFactorSheet(wb.addWorksheet(FACTOR_SHEET), {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "적용배율", type: "qty", header: "적용배율" },
        { key: "비고", type: "note", header: "비 고" },
        ...pipeCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...pipeCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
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
      { 항목: "홍보비", 산출내역: "관세척 수용가 공지·안내문 등", 수량: 1, 단위: "식", 단가: 1200000, 금액: 1200000 },
      { 항목: "현장조사 경비", 산출내역: "수질·수압 측정 외주", 수량: 1, 단위: "식", 단가: 800000, 금액: 800000 },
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

  lib.buildEngineeringInsuranceSheet(wb.addWorksheet(INSURANCE_SHEET), {
    견적액: 엔지니어링공제비견적,
  });

  const outPath = path.join(__dirname, "관로세척_실데이터_검증.xlsx");
  await wb.xlsx.writeFile(outPath);
  console.log("\n생성 완료:", outPath);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
