// 내역서 서식 라이브러리 — 견본 (실제 운영 코드와 분리된 프로토타입)
//
// 핵심 두 가지를 그대로 코드로 옮긴 것:
//   1) "한 줄 템플릿 복제" — 데이터 줄 수가 몇 개든 같은 스타일 객체를 반복해서 찍어낸다.
//      (지금 운영 파일처럼 "1000행 미리 그려두기"나 "쓰는 행만 그려두기" 같은 땜질이 필요 없다)
//   2) "스타일을 번호(=같은 객체)로 관리" — 색/글꼴/테두리를 칸마다 새로 정의하지 않고,
//      미리 정의한 스타일 객체 하나를 여러 칸이 똑같이 참조한다. 이 객체 하나만 고치면
//      그 스타일을 쓰는 모든 칸이 한꺼번에 바뀐다.
//
// 이 파일은 운영 코드(yongyeok/functions/index.js)를 전혀 건드리지 않는다 — 검토용 견본이다.
//
// 2026-12-01 갱신: 사용자가 준 실제 적산 파일("견본.xlsx")을 분석해 탭 8개 구성/순서를
// 확정했다. "내역서"라는 이름은 폐기 — 그 역할의 정식 이름은 "총괄"이었다.
//   1.설계표지 2.갑지 3.총괄 4.일위대가 5.투입인원수 산정 6.경비 7.수량산출 8.노임단가

const ExcelJS = require("exceljs");
const path = require("path");

// ====== 1층: 디자인 토큰 — "내용 종류"별 표준값 ======
// 주의: exceljs는 열 너비를 정확히 9로 주면 "기본값과 같다"고 보고 저장을 건너뛰어 버려서,
// 파일을 다시 열면 그 칸만 너비가 사라지는 결함이 있다(exceljs lib/doc/column.js의
// DEFAULT_COLUMN_WIDTH=9 처리). 그래서 qty 칸은 9 대신 9.1을 쓴다 — 눈으로는 차이가 안 보인다.
const COLW = { name: 40, spec: 20, qty: 9.1, unit: 8, amount: 15, note: 30, rate: 10 };
const NUMFMT = { qty: "0.00", amount: "#,##0", rate: "0.00" };

const FONT_TITLE = { name: "맑은 고딕", size: 13, bold: true, color: { argb: "FF15181E" } };
const FONT_HEADER = { name: "맑은 고딕", size: 10, bold: true, color: { argb: "FF1F2A44" } };
const FONT_BODY = { name: "맑은 고딕", size: 10, color: { argb: "FF15181E" } };
const FONT_TOTAL = { name: "맑은 고딕", size: 10, bold: true, color: { argb: "FF15181E" } };

const FILL_TITLE = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE1EAF8" } };
const FILL_HEADER = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEFF1F5" } };
const FILL_TOTAL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF7F8FA" } };

const THIN = { style: "thin", color: { argb: "FFC4C9D1" } };
const BORDER_ALL = { top: THIN, left: THIN, bottom: THIN, right: THIN };
const BORDER_TOTAL = { top: { style: "medium", color: { argb: "FF2454A6" } }, left: THIN, bottom: THIN, right: THIN };
const FRAME_BORDER = { style: "thick", color: { argb: "FF2454A6" } };

// 병합된 넓은 범위의 "바깥쪽 테두리"만 굵게 둘러준다(exceljs는 셀 하나하나에 테두리를
// 지정해야 하므로, 가장자리에 걸린 셀만 해당 방향 테두리를 준다).
function applyFrameBorder(ws, { top, left, bottom, right }, borderStyle) {
  for (let r = top; r <= bottom; r++) {
    for (let c = left; c <= right; c++) {
      const cell = ws.getCell(r, c);
      const border = { ...cell.border };
      if (r === top) border.top = borderStyle;
      if (r === bottom) border.bottom = borderStyle;
      if (c === left) border.left = borderStyle;
      if (c === right) border.right = borderStyle;
      cell.border = border;
    }
  }
}

// ---- "스타일 번호 관리" 부분: 이 객체들을 여러 칸이 똑같이 가져다 쓴다 ----
const STYLE = {
  title: { font: FONT_TITLE, fill: FILL_TITLE, alignment: { horizontal: "center", vertical: "middle" }, border: BORDER_ALL },
  header: { font: FONT_HEADER, fill: FILL_HEADER, alignment: { horizontal: "center", vertical: "middle", wrapText: true }, border: BORDER_ALL },
  label: { font: FONT_BODY, alignment: { horizontal: "left", vertical: "middle", indent: 1 }, border: BORDER_ALL },
  number: { font: FONT_BODY, alignment: { horizontal: "right", vertical: "middle" }, border: BORDER_ALL },
  center: { font: FONT_BODY, alignment: { horizontal: "center", vertical: "middle" }, border: BORDER_ALL },
  totalLabel: { font: FONT_TOTAL, fill: FILL_TOTAL, alignment: { horizontal: "left", vertical: "middle", indent: 1 }, border: BORDER_TOTAL },
  totalNumber: { font: FONT_TOTAL, fill: FILL_TOTAL, alignment: { horizontal: "right", vertical: "middle" }, border: BORDER_TOTAL },
};

function applyStyle(cell, style) {
  if (style.font) cell.font = style.font;
  if (style.fill) cell.fill = style.fill;
  if (style.alignment) cell.alignment = style.alignment;
  if (style.border) cell.border = style.border;
}

// 수식 칸 — exceljs는 {formula, result} 객체를 그냥 cell.value에 넣으면 수식으로 안다.
// result는 JS에서 미리 계산해둔 캐시값(엑셀이 열리자마자 재계산 전에도 숫자가 바로 보이게).
// 중요한 건, 이 객체를 받는 buildListSheet/buildOverallSheet/buildSummarySheet
// 쪽 코드는 한 글자도 안 고쳤다는 것 — 그 함수들은 row[key]가 숫자든 수식 객체든
// 신경 안 쓰고 그냥 cell.value에 넣을 뿐이다. "조립(3층)"만 바뀌었다.
function formulaCell(formula, result) {
  return { formula: formula.replace(/^=/, ""), result };
}
function gradeColLetter(i) {
  return String.fromCharCode("C".charCodeAt(0) + i); // C, D, E, …
}
function colLetter(n) {
  return String.fromCharCode(64 + n); // 1→A, 2→B, …
}

// ====== 2층: 공통 시트 빌더 ======

// ---- 1) 설계표지 — 결재란 없는 깨끗한 제목 페이지 ----
function buildCoverPageSheet(ws, { 연도, 용역명, 발주기관명 }) {
  const COLSPAN = 8;
  for (let i = 1; i <= COLSPAN; i++) ws.getColumn(i).width = 16;

  ws.mergeCells(4, 1, 4, COLSPAN);
  const yearCell = ws.getCell(4, 1);
  yearCell.value = 연도;
  yearCell.font = { name: "맑은 고딕", size: 14, bold: true };
  yearCell.alignment = { horizontal: "center", vertical: "middle" };

  ws.mergeCells(11, 1, 13, COLSPAN);
  const titleCell = ws.getCell(11, 1);
  titleCell.value = 용역명;
  titleCell.font = { name: "맑은 고딕", size: 26, bold: true };
  titleCell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
  [11, 12, 13].forEach((r) => (ws.getRow(r).height = 26));

  ws.mergeCells(26, 1, 26, COLSPAN);
  const orgCell = ws.getCell(26, 1);
  orgCell.value = 발주기관명;
  orgCell.font = { name: "맑은 고딕", size: 16, bold: true };
  orgCell.alignment = { horizontal: "center", vertical: "middle" };
}

// ---- 2) 갑지 — 결재 바 + 용역개요 + 금액표 ----
function buildSummarySheet(ws, {
  용역명,
  작성연월,
  결재란 = ["담당자", "검토자", "승인자"],
  사업위치,
  사업개요 = [],
  사업기간,
  총용역비,
  순용역비,
  부가가치세,
  발주기관명,
}) {
  const COLSPAN = 12;
  for (let i = 1; i <= COLSPAN; i++) ws.getColumn(i).width = 8;

  const dateSpan = 3;
  const signSpan = Math.floor((COLSPAN - dateSpan) / 결재란.length);
  결재란.forEach((label, i) => {
    const startCol = 1 + i * signSpan;
    ws.mergeCells(1, startCol, 1, startCol + signSpan - 1);
    const head = ws.getCell(1, startCol);
    head.value = label;
    applyStyle(head, STYLE.header);
    ws.mergeCells(2, startCol, 3, startCol + signSpan - 1);
    applyStyle(ws.getCell(2, startCol), STYLE.center);
  });
  ws.mergeCells(1, COLSPAN - dateSpan + 1, 3, COLSPAN);
  const dateCell = ws.getCell(1, COLSPAN - dateSpan + 1);
  dateCell.value = 작성연월;
  applyStyle(dateCell, STYLE.center);
  ws.getRow(2).height = 18;
  ws.getRow(3).height = 18;

  ws.mergeCells(5, 1, 5, COLSPAN);
  const titleCell = ws.getCell(5, 1);
  titleCell.value = 용역명;
  applyStyle(titleCell, STYLE.title);
  titleCell.font = { ...FONT_TITLE, size: 15 };
  ws.getRow(5).height = 24;

  let r = 7;
  const infoRow = (label, value) => {
    ws.mergeCells(r, 1, r, 2);
    const l = ws.getCell(r, 1);
    l.value = label;
    applyStyle(l, STYLE.header);
    ws.mergeCells(r, 3, r, COLSPAN);
    const v = ws.getCell(r, 3);
    v.value = value;
    applyStyle(v, STYLE.label);
    r += 1;
  };
  infoRow("사업위치", 사업위치);
  사업개요.forEach((line, i) => infoRow(`사업개요 ${i + 1}`, line));
  infoRow("사업기간", 사업기간);

  r += 1;
  const amountRow = (label, value, isTotal) => {
    ws.mergeCells(r, 1, r, COLSPAN - 4);
    const l = ws.getCell(r, 1);
    l.value = label;
    applyStyle(l, isTotal ? STYLE.totalLabel : STYLE.label);
    ws.mergeCells(r, COLSPAN - 3, r, COLSPAN);
    const v = ws.getCell(r, COLSPAN - 3);
    v.value = value;
    applyStyle(v, isTotal ? STYLE.totalNumber : STYLE.number);
    v.numFmt = NUMFMT.amount;
    r += 1;
  };
  amountRow("총 용 역 비", 총용역비, true);
  amountRow("순 용 역 비", 순용역비, false);
  amountRow("부 가 가 치 세", 부가가치세, false);

  r += 1;
  ws.mergeCells(r, 1, r, COLSPAN);
  const orgCell = ws.getCell(r, 1);
  orgCell.value = 발주기관명;
  orgCell.font = { name: "맑은 고딕", size: 12, bold: true };
  orgCell.alignment = { horizontal: "center", vertical: "middle" };
}

// ---- 공통 컴포넌트: 2행짜리 "공종표" 헤더 (총괄·일위대가가 함께 쓴다) ----
// 실제 견본파일의 "경비"/"합계" 그룹 상단 라벨 글자가 파일 노후화로 깨져 있어서(숫자
// 코드만 남음) 정확한 원래 글자는 복원하지 못했다. 적산 문서에서 통상 쓰는 이름으로
// 채웠고, 구조(단가·금액 두 칸짜리 그룹)는 원본 그대로다.
const COST_TABLE_COLUMNS = [
  { key: "공종", header: "공 종", vmerge: true, width: 22 },
  { key: "규격", header: "규 격", vmerge: true, width: 16 },
  { key: "수량", header: "수 량", vmerge: true, width: 9.1 }, // 9 그대로면 exceljs 버그로 폭이 사라진다
  { key: "단위", header: "단 위", vmerge: true, width: 8 },
  { key: "노무비", header: "노 무 비", sub: ["금액"], width: [14] },
  { key: "경비", header: "경 비", sub: ["단가", "금액"], width: [12, 14] },
  { key: "합계", header: "합 계", sub: ["단가", "금액"], width: [12, 14] },
  { key: "비고", header: "비 고", vmerge: true, width: 14 },
];

// 데이터를 채우는 함수들이 "몇 번째 열인지" 몰라도 되게, 키 이름 → 열 번호 지도를 돌려준다.
function writeCostTableHeader(ws) {
  let col = 1;
  const colMap = {};
  COST_TABLE_COLUMNS.forEach((c) => {
    colMap[c.key] = col;
    if (c.vmerge) {
      ws.mergeCells(1, col, 2, col);
      const h = ws.getCell(1, col);
      h.value = c.header;
      applyStyle(h, STYLE.header);
      ws.getColumn(col).width = c.width;
      col += 1;
    } else {
      const span = c.sub.length;
      ws.mergeCells(1, col, 1, col + span - 1);
      const h = ws.getCell(1, col);
      h.value = c.header;
      applyStyle(h, STYLE.header);
      c.sub.forEach((s, i) => {
        const sc = ws.getCell(2, col + i);
        sc.value = s;
        applyStyle(sc, STYLE.header);
        ws.getColumn(col + i).width = c.width[i];
      });
      col += span;
    }
  });
  ws.getRow(1).height = 18;
  ws.getRow(2).height = 18;
  return colMap;
}

// ---- 3) 총괄 — 고정 비용 항목(직접인건비→…→총용역비) + 최종 금액 ----
// "내역서"라고 부르던 탭의 정식 이름. 품목이 늘어나는 목록이 아니라, 항목 개수가
// 항상 고정인 "계산식 표"다 — 그래서 한 줄 복제가 아니라 이 전용 빌더를 쓴다.
function buildOverallSheet(ws, { rows }) {
  const colMap = writeCostTableHeader(ws);
  const amountCols = { 노무비: colMap["노무비"], 경비금액: colMap["경비"] + 1, 합계금액: colMap["합계"] + 1 };

  rows.forEach((row, ri) => {
    const r = 3 + ri;
    const labelStyle = row.bold ? STYLE.totalLabel : STYLE.label;
    const numStyle = row.bold ? STYLE.totalNumber : STYLE.number;

    ws.mergeCells(r, colMap["공종"], r, colMap["단위"]);
    const labelCell = ws.getCell(r, colMap["공종"]);
    labelCell.value = row.label;
    applyStyle(labelCell, labelStyle);

    Object.entries(amountCols).forEach(([key, col]) => {
      const cell = ws.getCell(r, col);
      cell.value = row[key] ?? "";
      applyStyle(cell, numStyle);
      if (row[key] != null) cell.numFmt = NUMFMT.amount;
    });

    // 비어 있는 칸(경비 단가/합계 단가/비고)도 테두리는 맞춰준다.
    [colMap["경비"], colMap["합계"], colMap["비고"]].forEach((col) => {
      const cell = ws.getCell(r, col);
      if (!cell.value) {
        cell.value = col === colMap["비고"] ? row.비고 ?? "" : "";
        applyStyle(cell, col === colMap["비고"] ? STYLE.center : numStyle);
      }
    });
  });
}

// ---- 4) 일위대가 — 품목(호표)별로 등급별 인원·단가·금액이 반복되는 표 ----
// "한 줄 복제"가 두 겹으로 쓰인다 — 품목 블록이 몇 개든, 블록 안의 등급 줄이 몇 개든
// 같은 방식으로 찍어낸다.
function buildUnitPriceListSheet(ws, { items }) {
  const colMap = writeCostTableHeader(ws);
  let r = 3;

  items.forEach((item) => {
    ws.mergeCells(r, colMap["공종"], r, colMap["단위"]);
    const head = ws.getCell(r, colMap["공종"]);
    head.value = item.품목명;
    applyStyle(head, STYLE.totalLabel);
    const headAmt = ws.getCell(r, colMap["합계"] + 1);
    headAmt.value = item.합계금액;
    applyStyle(headAmt, STYLE.totalNumber);
    headAmt.numFmt = NUMFMT.amount;
    r += 1;

    item.등급별.forEach((g) => {
      const nameCell = ws.getCell(r, colMap["공종"]);
      nameCell.value = g.등급;
      applyStyle(nameCell, STYLE.label);

      const qtyCell = ws.getCell(r, colMap["수량"]);
      qtyCell.value = g.인원;
      applyStyle(qtyCell, STYLE.number);
      qtyCell.numFmt = NUMFMT.qty;

      const unitCell = ws.getCell(r, colMap["단위"]);
      unitCell.value = "인";
      applyStyle(unitCell, STYLE.center);

      const rateCell = ws.getCell(r, colMap["노무비"]);
      rateCell.value = g.단가;
      applyStyle(rateCell, STYLE.number);
      rateCell.numFmt = NUMFMT.amount;

      const amtCell = ws.getCell(r, colMap["합계"] + 1);
      amtCell.value = g.금액;
      applyStyle(amtCell, STYLE.number);
      amtCell.numFmt = NUMFMT.amount;
      r += 1;
    });

    ws.mergeCells(r, colMap["공종"], r, colMap["단위"]);
    const sumLabel = ws.getCell(r, colMap["공종"]);
    sumLabel.value = "계";
    applyStyle(sumLabel, STYLE.totalLabel);
    const sumAmt = ws.getCell(r, colMap["합계"] + 1);
    sumAmt.value = item.합계금액;
    applyStyle(sumAmt, STYLE.totalNumber);
    sumAmt.numFmt = NUMFMT.amount;
    r += 2; // 품목 블록 사이 빈 줄 하나
  });
}

// ---- 5) 범용 목록 빌더 — 투입인원수 산정 / 경비 / 수량산출 / 노임단가 4개 탭이 전부 이거 하나다 ----
// 지난번 "내역서 견본"에 쓴 buildStatementSheet를 일반화한 것. 컬럼 구성만 다를 뿐,
// "제목 → 2행 헤더 → 한 줄 복제 → (선택) 합계 줄" 틀은 완전히 동일하다.
// startRow: 기본은 1(시트 맨 위)이지만, 한 시트에 여러 블록을 위아래로 쌓고 싶을 때
// (예: "사업조건" 블록 밑에 "적용계수" 블록, 그 밑에 과업별 표) 호출하는 쪽에서 이전
// 블록이 끝난 다음 행을 넘겨주면 된다 — 그래서 이 함수는 "자기가 마지막으로 쓴 행 번호"를
// 돌려준다. setColumnWidths=false로 주면 열 폭 지정을 건너뛴다(같은 시트에 여러 블록을
// 쌓을 때, 블록마다 열 폭을 다시 지정하면 서로 덮어써서 뒤에 그려지는 블록 폭으로
// 통일돼 버리므로 — 그 경우는 호출하는 쪽에서 시트 전체 폭을 한 번만 정해준다).
function buildListSheet(ws, { title, columns, rows, totalColumns = [], totalLabel = "합 계", startRow = 1, setColumnWidths = true }) {
  if (setColumnWidths) {
    columns.forEach((c, i) => {
      ws.getColumn(i + 1).width = c.width ?? COLW[c.type] ?? 14;
    });
  }

  const titleRow = startRow;
  const headerRow = startRow + 1;
  const firstDataRow = startRow + 2;

  ws.mergeCells(titleRow, 1, titleRow, columns.length);
  applyStyle(ws.getCell(titleRow, 1), STYLE.title);
  ws.getCell(titleRow, 1).value = title;
  ws.getRow(titleRow).height = 22;

  columns.forEach((c, i) => {
    const cell = ws.getCell(headerRow, i + 1);
    cell.value = c.header;
    applyStyle(cell, STYLE.header);
  });
  ws.getRow(headerRow).height = 20;

  const total = {};
  totalColumns.forEach((k) => (total[k] = 0));

  rows.forEach((row, ri) => {
    const r = firstDataRow + ri;
    columns.forEach((c, ci) => {
      const cell = ws.getCell(r, ci + 1);
      cell.value = row[c.key] ?? "";
      if (["name", "spec", "note"].includes(c.type)) applyStyle(cell, STYLE.label);
      else if (c.type === "amount") {
        applyStyle(cell, STYLE.number);
        cell.numFmt = NUMFMT.amount;
      } else if (c.type === "qty") {
        applyStyle(cell, STYLE.number);
        cell.numFmt = NUMFMT.qty;
      } else if (c.type === "rate") {
        applyStyle(cell, STYLE.number);
        cell.numFmt = NUMFMT.rate;
      } else applyStyle(cell, STYLE.center);
    });
    totalColumns.forEach((k) => (total[k] += Number(row[k]) || 0));
  });

  let lastRow = firstDataRow + rows.length - 1;
  if (totalColumns.length) {
    const r = firstDataRow + rows.length;
    columns.forEach((c, ci) => {
      const cell = ws.getCell(r, ci + 1);
      if (ci === 0) {
        cell.value = totalLabel;
        applyStyle(cell, STYLE.totalLabel);
      } else if (totalColumns.includes(c.key)) {
        cell.value = total[c.key];
        applyStyle(cell, STYLE.totalNumber);
        cell.numFmt = NUMFMT[c.type] ?? NUMFMT.amount;
      } else {
        cell.value = "";
        applyStyle(cell, STYLE.totalNumber);
      }
    });
    lastRow = r;
  }

  if (startRow === 1) ws.views = [{ state: "frozen", ySplit: headerRow }];
  return lastRow;
}

// "투입인원수 산정" 전용 포장 — "업무구분 + 단위 + 등급별 인원(기준치) + 적용배율 + 기간 +
// 계 + 금액" 모양은 바구니가 달라도 항상 같다. 등급 칸에는 품셈 원본(기준치)이 들어가고,
// 등급 칸 맨 뒤에 "적용배율"(환산계수×보정계수를 전부 곱한 값, "6.보정계수·환산계수" 탭을
// 참조)을 둬서 그 다음 계산(계·금액)이 이 칸을 곱해서 나오게 — 계산 과정이 이 탭 안에서도
// 보이게 한다.
function buildLaborEstimateSheet(ws, { GRADES, rows }) {
  buildListSheet(ws, {
    title: "투 입 인 원 수   산 정",
    columns: [
      { key: "업무구분", type: "name", header: "업 무 구 분" },
      { key: "단위", type: "unit", header: "단 위", width: 8 },
      ...GRADES.map((g) => ({ key: g, type: "qty", header: `${g}\n(기준치)`, width: 11 })),
      { key: "적용배율", type: "qty", header: "적용배율", width: 10 },
      { key: "기간", type: "qty", header: "기간", width: 8 },
      { key: "계", type: "qty", header: "계", width: 10 },
      { key: "금액", type: "amount", header: "금 액", width: 14 },
    ],
    rows,
    totalColumns: [],
  });
}

// ====== 3층: 바구니별 조립 — 여기서부터는 데이터만 다르다 ======

// 바구니마다 등급 이름·개수가 다르다 — 실제 운영 코드(environmentCalc.GRADES 등)에
// 이미 이렇게 바구니별로 따로 정의돼 있다.
const ENV_GRADES = ["기술사", "특급기술자", "고급기술자", "중급기술자", "초급기술자"];
const PIPECLEANING_GRADES = ["고급기술자", "중급기술자", "초급기술자", "중급숙련기술자", "초급숙련기술자"];

const WAGE_SHEET = "8.노임단가";
const WAGE_RANGE = "$A$3:$H$10"; // 노임단가표 8등급(기술사~초급숙련기술자) 전체 — 운영 코드와 동일한 범위
// "8.노임단가" 탭의 "환경" 열(F, VLOOKUP 열번호로는 6번째) 값과 반드시 같아야 한다 —
// 수식의 캐시값을 JS로도 똑같이 계산해두는 것이므로, 숫자가 어긋나면 엑셀에서 재계산되는
// 순간 화면에 보이던 숫자와 달라진다.
const ENV_WAGE_BY_GRADE = { 기술사: 467217, 특급기술자: 373353, 고급기술자: 310884, 중급기술자: 295138, 초급기술자: 235459 };
const ENV_SECTOR_COL = 6;

// "투입인원수 산정" 탭의 등급별 "기준치"(품셈 원본, 계수 적용 전)와 "적용배율"
// (환산계수×보정계수를 전부 곱한 값 — 숫자 그대로 줘도 되고, 다른 탭을 가리키는
// formulaCell을 줘도 된다)을 넣으면, 등급 칸 바로 뒤에 놓일 적용배율 칸까지 포함해서
// "계"(SUM×배율)와 "금액"(VLOOKUP×배율×기간) 수식을 셀 주소에 맞춰 만들어준다.
// 바구니가 몇 등급을 쓰든, 과업이 몇 줄이든 이 함수 하나로 전부 처리된다 — 그래서
// 직접인건비 총액(= 각 줄 금액의 합)도 여기서 그대로 계산해서 돌려준다.
function buildLaborRows(items, GRADES, wageByGrade, sectorColIdx, startRow = 3, wageKeyByGrade = {}) {
  const factorCol = gradeColLetter(GRADES.length); // 등급 칸 바로 다음 칸 = 적용배율
  const periodCol = gradeColLetter(GRADES.length + 1); // 적용배율 다음 칸 = 기간
  const wageKey = (g) => wageKeyByGrade[g] || g;
  let 직접인건비 = 0;
  const rows = items.map((item, idx) => {
    const r = startRow + idx;
    // 적용배율을 안 주면(과업별 계수가 없는 바구니) 1로 본다 — 엑셀 칸도 반드시 숫자를
    // 넣어둔다, 빈칸으로 두면 수식에서 0으로 취급돼 금액이 통째로 0이 돼 버린다.
    const 적용배율 = item.적용배율 ?? 1;
    const multiplier = typeof 적용배율 === "object" ? 적용배율.result : 적용배율;
    // 운영 계산엔진(calc.js)은 "기준치×배율"로 나온 등급별 인원수를 소수 2자리로 반올림한
    // 뒤에야 노임단가를 곱한다 — 그 반올림 지점을 그대로 맞춰야 한다. (등급칸 값을 그대로
    // SUM×배율 식으로 한 번에만 곱했더니, 과업이 많은 바구니에서 수천 원씩 어긋났다.)
    const adjustedByGrade = {};
    GRADES.forEach((g) => (adjustedByGrade[g] = Math.round((item.counts[g] || 0) * multiplier * 100) / 100));
    const sumCounts = GRADES.reduce((s, g) => s + adjustedByGrade[g], 0);
    const rawAmount = GRADES.reduce((s, g) => s + adjustedByGrade[g] * (wageByGrade[g] || 0), 0) * item.기간;
    // 운영 계산엔진(calc.js의 computeLaborCost)과 똑같이 "줄마다 소수 2자리로 반올림한 뒤"
    // 합산한다 — 반올림 없이 그대로 더하면 원 단위에서 1원씩 어긋나는 게 실제로 확인됐다.
    const amount = Math.round(rawAmount * 100) / 100;
    직접인건비 += amount;

    const sumFormula = GRADES.map((g, i) => `ROUND(${gradeColLetter(i)}${r}*${factorCol}${r},2)`).join("+");
    // wageKeyByGrade: 교통의 "보조" 등급처럼 노임단가표에 그 이름이 없어 다른 등급(고급숙련
    // 기술자) 단가를 대신 쓰는 경우를 위한 치환표 — 열 머리글(등급명)은 그대로 "보조"로 보이고,
    // VLOOKUP이 찾아보는 이름만 바뀐다. 각 등급칸×배율도 ROUND(...,2)로 먼저 끊어서,
    // 엑셀이 재계산해도 JS 캐시값과 같은 반올림 지점을 거치게 한다.
    const amtTerms = GRADES.map(
      (g, i) =>
        `ROUND(${gradeColLetter(i)}${r}*${factorCol}${r},2)*VLOOKUP("${wageKey(g)}",'${WAGE_SHEET}'!${WAGE_RANGE},${sectorColIdx},FALSE)`
    ).join("+");

    const row = { 업무구분: item.업무구분, 단위: item.단위, 기간: item.기간, 적용배율 };
    GRADES.forEach((g) => (row[g] = item.counts[g] ?? ""));
    row["계"] = formulaCell(sumFormula, sumCounts);
    // 캐시값(화면에 바로 보이는 숫자)은 반올림한 금액, 엑셀 수식 자체는 원본 그대로 둔다 —
    // 수식만 보존하면 엑셀이 재계산할 때도 결국 같은 소수점 자리에서 같은 값으로 모인다.
    row["금액"] = formulaCell(`ROUND((${amtTerms})*${periodCol}${r},2)`, amount);
    return row;
  });
  직접인건비 = Math.round(직접인건비);
  return { rows, 직접인건비 };
}

// "일위대가" 품목 블록도 "투입인원수 산정"과 숫자 출처가 똑같아야 한다 — 그래서 등급별
// "인원"만 입력받고, "단가"는 노임단가 탭 VLOOKUP, "금액"은 그 줄의 수량×단가, "합계"는
// 그 아래 깔리는 등급 줄들의 SUM으로 전부 수식으로 만든다. 숫자를 손으로 적어넣는 곳이
// 없다 — buildUnitPriceListSheet가 실제로 각 품목을 몇 번째 행에 그리는지와 똑같은 규칙
// (헤더 1행 + 등급 N행 + "계" 1행 + 빈 줄 1행)으로 미리 행 번호를 계산해서 수식 주소를 맞춘다.
// 공종표 헤더(COST_TABLE_COLUMNS)가 고정이라, 수량=C열·노무비=E열·합계금액=I열도 고정이다.
function buildUnitPriceItems(itemDefs, wageByGrade, sectorColIdx, startRow = 3, wageKeyByGrade = {}) {
  const wageKey = (g) => wageKeyByGrade[g] || g;
  let r = startRow;
  return itemDefs.map((def) => {
    const 기간 = def.기간 ?? 1;
    r += 1; // 품목 헤더 줄(합계금액이 들어갈 자리) 다음부터 등급 줄 시작
    const gradeRows = [];
    const 등급별 = def.등급별.map(({ 등급, 인원 }) => {
      const gr = r++;
      gradeRows.push(gr);
      const 단가 = wageByGrade[등급] || 0;
      const 금액 = Math.round(인원 * 단가 * 기간 * 100) / 100;
      return {
        등급,
        인원,
        단가: formulaCell(`VLOOKUP("${wageKey(등급)}",'${WAGE_SHEET}'!${WAGE_RANGE},${sectorColIdx},FALSE)`, 단가),
        금액: formulaCell(`ROUND(${colLetter(3)}${gr}*${colLetter(5)}${gr}*${기간},2)`, 금액),
      };
    });
    r += 1; // "계" 줄
    r += 1; // 품목 사이 빈 줄
    const 합계금액 = Math.round(등급별.reduce((s, g) => s + g.금액.result, 0) * 100) / 100;
    const sumFormula = gradeRows.length
      ? `SUM(${colLetter(9)}${gradeRows[0]}:${colLetter(9)}${gradeRows[gradeRows.length - 1]})`
      : "0";
    return { 품목명: def.품목명, 합계금액: formulaCell(sumFormula, 합계금액), 등급별 };
  });
}

// ---- 6) 환산계수·보정계수 산출 — "왜 이 숫자가 나왔는지" 보여주는 투명성 탭 ----
// 바구니마다 계수 공식 자체가 다르다(환경=면적함수, 교통=거듭제곱, 관로세척=길이/관경/공법).
// 그 공식을 여기서 다시 계산하지 않는다 — 각 바구니의 calc.js가 이미 정확히 계산해놓은
// 값(α, 보정계수 등)을 조립 코드가 세 블록(①사업조건 ②적용계수 ③과업별 적용 내역)
// 모양으로만 정리해서 넘기면, buildListSheet 하나를 세 번 쌓아서 그린다 — 새 서식
// 코드가 필요 없다. 블록마다 열 폭이 다르면 서로 덮어쓰므로, 폭은 여기서 한 번만 정한다.
// "③ 과업별 적용 내역" 표의 데이터 첫 행이 몇 번째 행인지는 블록1·블록2의 줄 수로 정해진다
// (제목1행+헤더1행+데이터N행, 블록 사이 빈 줄 2줄 — 이 규칙 그대로). "5.투입인원수 산정"이
// 이 탭을 셀 단위로 참조해야 해서, 실제로 시트를 그리기 전에도 미리 알 수 있게 분리해뒀다.
function factorSheetTaskStartRow(사업조건Count, 적용계수Count) {
  return 사업조건Count + 적용계수Count + 9;
}

function buildFactorSheet(ws, { 사업조건, 적용계수, 과업별적용 }) {
  const maxCols = Math.max(2, 3, 과업별적용.columns.length);
  ws.getColumn(1).width = 40;
  ws.getColumn(2).width = 24;
  ws.getColumn(3).width = 30;
  for (let i = 4; i <= maxCols; i++) ws.getColumn(i).width = 11;

  let r = buildListSheet(ws, {
    title: "① 사업 조건",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "값", type: "note", header: "값" },
    ],
    rows: 사업조건,
    startRow: 1,
    setColumnWidths: false,
  });
  r += 2;

  r = buildListSheet(ws, {
    title: "② 적용 계수",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "값", type: "qty", header: "값" },
      { key: "설명", type: "note", header: "설 명" },
    ],
    rows: 적용계수,
    startRow: r,
    setColumnWidths: false,
  });
  r += 2;

  const taskTitleRow = r;
  buildListSheet(ws, {
    title: "③ 과업별 적용 내역 (기준치 × 적용배율 = 최종값)",
    columns: 과업별적용.columns,
    rows: 과업별적용.rows,
    startRow: r,
    setColumnWidths: false,
  });

  // 호출 전에 factorSheetTaskStartRow로 미리 계산한 값과 실제로 그린 결과가 어긋나면
  // (이 함수 내부 레이아웃을 나중에 고치고 저 공식은 안 고치는 실수) 다른 탭의 참조가
  // 조용히 틀려버리니, 바로 여기서 어긋남을 잡아낸다.
  const expected = factorSheetTaskStartRow(사업조건.length, 적용계수.length);
  if (taskTitleRow + 2 !== expected) {
    throw new Error(`factorSheetTaskStartRow 공식이 실제 레이아웃과 어긋남: 계산값=${expected}, 실제=${taskTitleRow + 2}`);
  }
  return { 과업별시작행: taskTitleRow + 2 };
}

// 엔지니어링공제비 — 공식으로 추정하지 않고 엔지니어링공제조합 홈페이지에서 받은 실제
// 견적을 사람이 직접 입력하는 탭. 입력 칸은 항상 B5에 둔다(다른 탭이 이 주소를 그대로
// 참조하므로, 이 함수를 고칠 땐 호출하는 쪽의 참조 주소도 같이 맞춰야 한다).
const ENGINEERING_INSURANCE_QUOTE_URL = "https://www.egic.co.kr/web/wsv/WSVES05M01.html";

function buildEngineeringInsuranceSheet(
  ws,
  {
    안내문 = "이 내역서를 바탕으로 한국엔지니어링협회 엔지니어링공제조합 홈페이지에서 손해배상공제 견적을 신청하고,\n발급받은 견적액을 아래 칸에 입력하세요. ▶ 견적 신청 바로가기",
    견적액,
  }
) {
  ws.getColumn(1).width = 20;
  ws.getColumn(2).width = 20;
  for (let i = 3; i <= 6; i++) ws.getColumn(i).width = 14;

  ws.mergeCells(1, 1, 1, 6);
  applyStyle(ws.getCell(1, 1), STYLE.title);
  ws.getCell(1, 1).value = "엔 지 니 어 링 공 제 비";
  ws.getRow(1).height = 22;

  ws.mergeCells(3, 1, 3, 6);
  const noteCell = ws.getCell(3, 1);
  noteCell.value = { text: 안내문, hyperlink: ENGINEERING_INSURANCE_QUOTE_URL, tooltip: ENGINEERING_INSURANCE_QUOTE_URL };
  noteCell.font = { name: "맑은 고딕", size: 10, italic: true, underline: true, color: { argb: "FF2A6FB0" } };
  noteCell.alignment = { horizontal: "left", vertical: "middle", wrapText: true };
  ws.getRow(3).height = 34;

  const labelCell = ws.getCell(5, 1);
  labelCell.value = "공제비 견적액";
  applyStyle(labelCell, STYLE.header);

  // ---- 사용자가 직접 타이핑하는 칸: 나머지(수식) 칸과 구분되게 다른 배경색을 쓴다 ----
  const inputCell = ws.getCell(5, 2);
  inputCell.value = 견적액;
  applyStyle(inputCell, STYLE.number);
  inputCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF4CE" } };
  inputCell.numFmt = NUMFMT.amount;

  // ---- 공제 견적서 이미지(스캔/캡처)를 붙여넣을 액자. PDF→이미지 자동 변환은 하지 않음
  // (poppler/ghostscript 같은 외부 바이너리가 Functions 서버 환경에 없어 배포가 복잡해짐) —
  // 사용자가 이미지를 직접 붙여넣도록 틀만 굵은 테두리로 표시해둔다. ----
  const frame = { top: 7, left: 1, bottom: 40, right: 6 };
  ws.mergeCells(frame.top, frame.left, frame.bottom, frame.right);
  const frameCell = ws.getCell(frame.top, frame.left);
  frameCell.value = "여기에 공제 견적서 이미지를 붙여넣으세요\n(캡처 또는 이미지 파일 삽입)";
  frameCell.font = { name: "맑은 고딕", size: 11, italic: true, color: { argb: "FFB7BDC6" } };
  frameCell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
  applyFrameBorder(ws, frame, FRAME_BORDER);
}

async function main() {
  const wb = new ExcelJS.Workbook();

  // ---- 수치는 전부 여기서 먼저 계산해둔다 — 시트 생성 순서(1→8)와 계산 순서가
  // 같을 필요는 없다. 수식 문자열과 캐시값을 동시에 만들어서 아래에서 그대로 쓴다.
  const envLaborItems = [
    { 업무구분: "1. 사업의 개요", 단위: "식", 기간: 1, counts: { 기술사: 0.1, 특급기술자: 0.2, 고급기술자: 0.3, 중급기술자: 0.2, 초급기술자: 0.1 } },
    { 업무구분: "2. 지역 개황", 단위: "식", 기간: 1, counts: { 기술사: 0.1, 특급기술자: 0.3, 고급기술자: 0.4, 중급기술자: 0.3, 초급기술자: 0.2 } },
    { 업무구분: "3. 환경영향 예측·분석", 단위: "식", 기간: 1, counts: { 기술사: 0.3, 특급기술자: 1.2, 고급기술자: 2.1, 중급기술자: 1.5, 초급기술자: 1.0 } },
    { 업무구분: "4. 저감대책 수립", 단위: "식", 기간: 1, counts: { 기술사: 0.2, 특급기술자: 0.8, 고급기술자: 1.0, 중급기술자: 0.6, 초급기술자: 0.4 } },
  ];
  const { rows: envLaborRows, 직접인건비 } = buildLaborRows(envLaborItems, ENV_GRADES, ENV_WAGE_BY_GRADE, ENV_SECTOR_COL);
  // "5.투입인원수 산정"의 열 순서는 업무구분·단위·등급들(N개)·적용배율·기간·계·금액이라,
  // 금액 칸은 등급 개수에서 3칸을 더 간 글자다(gradeColLetter(0)이 등급 첫 칸이므로).
  const envMoneyCol = gradeColLetter(ENV_GRADES.length + 3);
  const laborRange = `${envMoneyCol}3:${envMoneyCol}${2 + envLaborItems.length}`;

  const 직접경비 = 5000000; // '6.경비' 탭 합계(F6)와 반드시 같은 값 — 거기서 그대로 끌어온다
  const 제경비 = 직접인건비 * 1.1;
  const 기술료 = (직접인건비 + 제경비) * 0.2;
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해배상공제료 = 소계 * 0.00432;
  const 소계공제합 = 소계 + 손해배상공제료;
  const 절사 = Math.floor(소계공제합 / 1000) * 1000 - 소계공제합;
  const 합계 = 소계 + 손해배상공제료 + 절사;
  const 부가가치세 = 합계 * 0.1;
  const 총용역비 = 합계 + 부가가치세;

  // 1. 설계표지
  buildCoverPageSheet(wb.addWorksheet("1.설계표지"), {
    연도: "2026년",
    용역명: "OO지구 환경영향평가 용역",
    발주기관명: "OO시청",
  });

  // 2. 갑지 — 금액 3칸은 전부 "3.총괄"의 결과를 그대로 당겨오는 수식이다.
  buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명: "OO지구 환경영향평가 용역",
    작성연월: "2026년 12월",
    사업위치: "OO시 OO구 OO동 123번지 일원",
    사업개요: ["사업면적 : 85,000㎡", "사업기간(공사) : 24개월", "주요시설 : 공동주택 6개동"],
    사업기간: "착수일로부터 6개월",
    총용역비: formulaCell("'3.총괄'!I12", 총용역비),
    순용역비: formulaCell("'3.총괄'!I10", 합계),
    부가가치세: formulaCell("'3.총괄'!I11", 부가가치세),
    발주기관명: "OO시청",
  });

  // 3. 총괄 — 직접인건비는 "5.투입인원수 산정"에서, 직접경비는 "6.경비"에서 끌어오고
  // 그 아래 제경비~총용역비는 전부 바로 위 줄을 참조하는 요율 수식으로 이어진다.
  buildOverallSheet(wb.addWorksheet("3.총괄"), {
    rows: [
      { label: "1. 직접인건비", 노무비: formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: formulaCell("E3", 직접인건비) },
      { label: "2. 직접경비", 경비금액: formulaCell("'6.경비'!F6", 직접경비), 합계금액: formulaCell("G4", 직접경비) },
      { label: "3. 제경비", 합계금액: formulaCell("I3*110/100", 제경비), 비고: "직접인건비×110%" },
      { label: "4. 기술료", 합계금액: formulaCell("(I3+I5)*20/100", 기술료), 비고: "(직접인건비+제경비)×20%" },
      { label: "소   계", 합계금액: formulaCell("SUM(I3:I6)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: formulaCell("I7*0.432/100", 손해배상공제료), 비고: "용역비×0.432%" },
      { label: "6. 절   사", 합계금액: formulaCell("FLOOR(I7+I8,1000)-(I7+I8)", 절사), 비고: "1,000원 단위 절사" },
      { label: "합   계", 합계금액: formulaCell("SUM(I7:I9)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: formulaCell("I10*10/100", 부가가치세), 비고: "합계×10%" },
      { label: "총 용 역 비", 합계금액: formulaCell("I10+I11", 총용역비), bold: true },
    ],
  });

  // 4. 일위대가
  buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: [
      {
        품목명: "1호표 자료수집 및 준비",
        합계금액: 8743737,
        등급별: [
          { 등급: "기술사", 인원: 1.23, 단가: 467217, 금액: 575144 },
          { 등급: "특급기술자", 인원: 4.89, 단가: 373353, 금액: 1824576 },
          { 등급: "고급기술자", 인원: 8.15, 단가: 310884, 금액: 2532150 },
          { 등급: "중급기술자", 인원: 6.1, 단가: 295138, 금액: 1800341 },
          { 등급: "초급기술자", 인원: 8.54, 단가: 235459, 금액: 2011526 },
        ],
      },
      {
        품목명: "2호표 현장시설물 현황조사",
        합계금액: 56378,
        등급별: [
          { 등급: "기술사", 인원: 0.02, 단가: 467217, 금액: 9344 },
          { 등급: "고급기술자", 인원: 0.15, 단가: 310884, 금액: 46633 },
        ],
      },
    ],
  });

  // 5. 투입인원수 산정 — 환경 바구니: 등급 5종 × 과업 4줄. "계"와 "금액"은 이제
  // 숫자를 직접 적어넣지 않고, 위에서 만든 수식(SUM/VLOOKUP) 그대로 들어간다.
  buildLaborEstimateSheet(wb.addWorksheet("5.투입인원수 산정"), {
    GRADES: ENV_GRADES,
    rows: envLaborRows,
  });

  // 5b. 투입인원수 산정 — 관로세척 바구니 증명용: 등급 이름이 전부 다르고(5종이지만
  // 겹치는 이름 없음), 과업도 2줄뿐이다. buildLaborEstimateSheet 코드는 한 글자도
  // 안 고쳤다 — GRADES와 rows만 바꿔서 호출했을 뿐이다.
  buildLaborEstimateSheet(wb.addWorksheet("5b.투입인원수 산정(관로세척 예시)"), {
    GRADES: PIPECLEANING_GRADES,
    rows: [
      { 업무구분: "1. 소블록 누수탐사", 단위: "블록", 고급기술자: 1.5, 중급기술자: 3.2, 초급기술자: 2.0, 중급숙련기술자: 4.1, 초급숙련기술자: 5.0, 계: 15.8 },
      { 업무구분: "2. 관망도 작성·보고서", 단위: "식", 고급기술자: 0.8, 중급기술자: 1.0, 초급기술자: 0.6, 중급숙련기술자: 0.0, 초급숙련기술자: 0.0, 계: 2.4 },
    ],
  });

  // 6. 경비 — 실제 견본파일의 "경비" 탭은 열이 16,384개까지 쓰이는 낡은 계산용 그리드라
  // 그대로 베낄 가치가 없다고 보고, 운영 코드의 "직접경비" 줄(제출도서 인쇄 등)과 같은
  // 성격의 깨끗한 단가산출 목록으로 만들었다.
  buildListSheet(wb.addWorksheet("6.경비"), {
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

  // 7. 수량산출
  buildListSheet(wb.addWorksheet("7.수량산출"), {
    title: "수 량 산 출 서 (총괄)",
    columns: [
      { key: "항목번호", type: "text", header: "항목번호", width: 9.1 },
      { key: "공종", type: "name", header: "공             종" },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "적용율", type: "rate", header: "적용율" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "적용기준", type: "note", header: "적 용 기 준" },
    ],
    rows: [
      { 항목번호: "1.", 공종: "작업준비 및 계획", 수량: "", 적용율: "", 단위: "", 적용기준: "" },
      { 항목번호: "가.", 공종: "자료수집 및 준비", 수량: 1, 적용율: 1, 단위: "블록", 적용기준: "대상지 자료수집 100% 적용" },
      { 항목번호: "나.", 공종: "현장시설물 현황조사", 수량: 1, 적용율: 0.2, 단위: "km", 적용기준: "대상 관로연장의 20%" },
      { 항목번호: "2.", 공종: "환경영향 조사·분석", 수량: 1, 적용율: 1, 단위: "회", 적용기준: "분기별 1회, 1년" },
    ],
    totalColumns: [],
  });

  // 8. 노임단가 — 운영 코드(index.js)의 노임단가 시트와 같은 열 구성을 그대로 따른다.
  buildListSheet(wb.addWorksheet("8.노임단가"), {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({
        key: f,
        type: "amount",
        header: f,
        width: 12,
      })),
    ],
    rows: [
      { 직종명: "기술사", 기계설비: 467217, 전기: 471028, 정보통신: 455190, 건설: 467217, 환경: 467217, 원자력: 489302, 기타: 467217 },
      { 직종명: "특급기술자", 기계설비: 373353, 전기: 376452, 정보통신: 364512, 건설: 373353, 환경: 373353, 원자력: 391230, 기타: 373353 },
      { 직종명: "고급기술자", 기계설비: 310884, 전기: 313447, 정보통신: 303570, 건설: 310884, 환경: 310884, 원자력: 325808, 기타: 310884 },
      { 직종명: "중급기술자", 기계설비: 295138, 전기: 297572, 정보통신: 288207, 건설: 295138, 환경: 295138, 원자력: 309318, 기타: 295138 },
      { 직종명: "초급기술자", 기계설비: 235459, 전기: 237402, 정보통신: 229929, 건설: 235459, 환경: 235459, 원자력: 246862, 기타: 235459 },
    ],
    totalColumns: [],
  });

  const outPath = path.join(__dirname, "견본_내역서_라이브러리.xlsx");
  await wb.xlsx.writeFile(outPath);
  console.log("생성 완료:", outPath);
}

// 다른 스크립트(관로세척 실데이터 검증 등)가 이 파일의 빌더 함수를 그대로 가져다 쓸 수
// 있게 내보낸다. require()만 했을 때 이 데모(환경 예시)가 매번 같이 재생성되지 않도록,
// "직접 실행됐을 때만" main()을 돌린다.
module.exports = {
  applyStyle,
  formulaCell,
  gradeColLetter,
  buildCoverPageSheet,
  buildSummarySheet,
  buildOverallSheet,
  buildUnitPriceListSheet,
  buildListSheet,
  buildLaborEstimateSheet,
  buildLaborRows,
  buildUnitPriceItems,
  buildFactorSheet,
  factorSheetTaskStartRow,
  buildEngineeringInsuranceSheet,
  writeCostTableHeader,
  colLetter,
  WAGE_SHEET,
  WAGE_RANGE,
};

if (require.main === module) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}
