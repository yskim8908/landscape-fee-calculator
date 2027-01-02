// 내역서 서식 라이브러리 — 운영 코드용.
//
// 핵심 두 가지를 그대로 코드로 옮긴 것:
//   1) "한 줄 템플릿 복제" — 데이터 줄 수가 몇 개든 같은 스타일 객체를 반복해서 찍어낸다.
//   2) "스타일을 번호(=같은 객체)로 관리" — 색/글꼴/테두리를 칸마다 새로 정의하지 않고,
//      미리 정의한 스타일 객체 하나를 여러 칸이 똑같이 참조한다.
//
// `내역서_서식_라이브러리_견본/excelLibrarySample.js`(2026-12-01/02 작업)에서 실데이터
// (환경/교통/관로세척 세 바구니)로 검증을 마친 빌더 함수들을 그대로 옮긴 것 — 데모용
// main()/하드코딩 예시 데이터만 제거했고, 로직은 한 글자도 바꾸지 않았다.
// 탭 구성: 1.설계표지 2.갑지 3.총괄 4.일위대가 5.투입인원수 산정 6.보정계수·환산계수 산출
//          7.경비 8.노임단가 9.엔지니어링공제비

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
// 사용자 요청으로 조정된 품목 칸 표시 — "9.엔지니어링공제비" 탭의 사용자 입력칸과 같은 색을
// 재사용한다(이미 쓰이던 "직접 손댄 칸" 색 규칙, 2026-12-16).
const FILL_ADJUSTED = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF4CE" } };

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
// 사용자가 챙겨온 실제 지자체 갑지 견본(견본.xlsx, 2026-12-24)의 xl/worksheets/sheet1.xml을
// 직접 열어서 열 너비·행 높이·병합 범위·셀 값을 그대로 읽어 옮긴 것이다(이미지만 보고 눈대중
// 으로 짐작했던 이전 버전과 달리, 원본 파일 구조를 그대로 복제) — 결재 바는 3줄이 아니라
// 68pt짜리 "한 줄"이고, 라벨 글자 사이 줄바꿈으로 세로로 쌓는 표현도 원본 방식 그대로다.
function buildSummarySheet(ws, {
  용역명,
  작성연월,
  사업위치,
  사업개요 = [],
  사업기간,
  총용역비,
  순용역비,
  부가가치세,
  발주기관명,
}) {
  const COLSPAN = 20;
  for (let i = 1; i <= COLSPAN; i++) ws.getColumn(i).width = 6.25;

  // "팀장"은 2글자라 3글자인 다른 라벨과 세로 길이를 맞추려 중간에 빈 줄 2개를 끼워 넣었다
  // — 임의로 보기 좋게 다듬은 게 아니라 견본 파일의 실제 표현.
  const ROLES = [
    { label: "설\n계\n자", labelCol: 1 },
    { label: "심\n사\n자", labelCol: 5 },
    { label: "팀\n\n\n장", labelCol: 9 },
    { label: "부\n서\n장", labelCol: 13 },
  ];
  ROLES.forEach(({ label, labelCol }) => {
    const head = ws.getCell(1, labelCol);
    head.value = label;
    applyStyle(head, STYLE.header);
    head.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    ws.mergeCells(1, labelCol + 1, 1, labelCol + 3);
    applyStyle(ws.getCell(1, labelCol + 1), STYLE.center);
  });
  const dateLabelCell = ws.getCell(1, 17);
  dateLabelCell.value = "설\n계\n년\n월\n일";
  applyStyle(dateLabelCell, STYLE.header);
  dateLabelCell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
  ws.mergeCells(1, 18, 1, COLSPAN);
  const dateValueCell = ws.getCell(1, 18);
  dateValueCell.value = `{${작성연월}}`;
  applyStyle(dateValueCell, STYLE.center);
  ws.getRow(1).height = 68;
  applyFrameBorder(ws, { top: 1, left: 1, bottom: 1, right: COLSPAN }, FRAME_BORDER);

  [2, 3, 4].forEach((r) => (ws.getRow(r).height = 20.1));

  ws.mergeCells(5, 1, 5, COLSPAN);
  const titleCell = ws.getCell(5, 1);
  titleCell.value = 용역명;
  applyStyle(titleCell, STYLE.title);
  titleCell.font = { ...FONT_TITLE, size: 15 };
  ws.getRow(5).height = 22.5;
  ws.mergeCells(6, 1, 6, COLSPAN);
  ws.getRow(6).height = 23.5;

  // 본문은 3번째 칸(C열)부터 — 체크박스(□/○/-)와 본문 글자를 서로 다른 칸에 둬서, 본문
  // 글자가 옆 빈 칸으로 자연스럽게 흘러넘치게 한다(칸을 억지로 병합하지 않는다). 원래 E열
  // 시작이었으나, 인쇄영역 오른쪽 끝(T열 부근)까지 거리가 짧아 사업개요처럼 긴 문장이 잘려
  // 보이는 문제가 있어 2칸 당겼다(2027-01-02).
  const BODY_COL = 3;
  const boxRow = (checkbox, text, r) => {
    const box = ws.getCell(r, BODY_COL);
    box.value = checkbox;
    applyStyle(box, STYLE.center);
    const body = ws.getCell(r, BODY_COL + 1);
    body.value = text;
    applyStyle(body, STYLE.label);
    ws.getRow(r).height = 20.1;
  };
  const blankRow = (r) => (ws.getRow(r).height = 20.1);

  boxRow("□", `사업위치 : ${사업위치}`, 7);
  blankRow(8);
  boxRow("□", "사업개요", 9);
  // 각 품셈이 넘기는 사업개요는 이미 "라벨 : 값" 형태로 합쳐진 문자열이라(바구니 20여 개가
  // 전부 이 형태로 호출 중), 원본 견본처럼 "개요1 / : / 값" 세 칸으로 다시 쪼개지는 않고
  // 한 칸에 그대로 보여준다 — 20개 바구니 호출부를 전부 바꾸는 건 범위 밖(2026-12-24).
  // 복합용역처럼 품목 하나의 사업조건이 많아서 한 줄(D~T열)에 다 안 들어가는 경우, 칸 밖으로
  // 흘러넘쳐 잘리는 대신 칸 안에서 줄바꿈되게 한다 — 그래서 셀을 D~T열로 병합하고 wrapText를
  // 켠 뒤, 필요한 줄 수만큼 행 높이를 늘린다. 행 번호 자체(10,11,12)는 그대로 두되, 앞 항목의
  // 행이 커지면 엑셀이 알아서 다음 행을 그만큼 아래로 내려서 그려주므로, 2번째·3번째 항목의
  // 위치도 자동으로 따라 내려간다(2027-01-02 사용자 보고로 발견한 잘림 문제의 해결책).
  const BODY_AVAIL_WIDTH_PX = (() => {
    let sum = 0;
    for (let c = BODY_COL + 1; c <= COLSPAN; c++) sum += colWidthPx(ws, c);
    return sum;
  })();
  사업개요.slice(0, 3).forEach((line, i) => {
    const r = 10 + i;
    ws.mergeCells(r, BODY_COL + 1, r, COLSPAN);
    const cell = ws.getCell(r, BODY_COL + 1);
    cell.value = `   ${line}`;
    applyStyle(cell, STYLE.label);
    cell.alignment = { ...cell.alignment, wrapText: true };
    const linesNeeded = Math.max(1, Math.ceil(estimateTextWidthPx(`   ${line}`) / BODY_AVAIL_WIDTH_PX));
    ws.getRow(r).height = 20.1 * linesNeeded;
  });
  blankRow(13);
  boxRow("□", `사업기간 : ${사업기간}`, 14);
  blankRow(15);

  const amountRow = (checkbox, label, value, r, isTotal) => {
    const style = isTotal ? STYLE.totalLabel : STYLE.label;
    const box = ws.getCell(r, BODY_COL);
    box.value = checkbox;
    applyStyle(box, style);
    ws.mergeCells(r, BODY_COL + 1, r, BODY_COL + 3);
    const labelCell = ws.getCell(r, BODY_COL + 1);
    labelCell.value = label;
    applyStyle(labelCell, style);
    const colon = ws.getCell(r, BODY_COL + 4);
    colon.value = ":";
    applyStyle(colon, style);
    ws.mergeCells(r, BODY_COL + 5, r, COLSPAN);
    const valueCell = ws.getCell(r, BODY_COL + 5);
    valueCell.value = value;
    applyStyle(valueCell, isTotal ? STYLE.totalNumber : STYLE.number);
    valueCell.numFmt = NUMFMT.amount;
    ws.getRow(r).height = 20.1;
  };
  amountRow("○", "총 용 역 비", 총용역비, 16, true);
  amountRow("-", "순 용 역 비", 순용역비, 17, false);
  amountRow("-", "부 가 가 치 세", 부가가치세, 18, false);

  ws.getRow(19).height = 23.1;
  ws.mergeCells(20, 1, 20, COLSPAN);
  const orgCell = ws.getCell(20, 1);
  orgCell.value = 발주기관명;
  orgCell.font = { name: "맑은 고딕", size: 12, bold: true };
  orgCell.alignment = { horizontal: "center", vertical: "middle" };
  ws.getRow(20).height = 23.1;
  ws.getRow(21).height = 14.3;
}

// ---- 공통 컴포넌트: 2행짜리 "공종표" 헤더 (총괄·일위대가가 함께 쓴다) ----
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

// "3.총괄" 전용 헤더 — 사용자가 챙겨온 실제 공문서 총괄표 견본(2026-12-24)을 반영해, 노무비도
// 단가 칸을 갖추고 재료비 칸(용역이라 항상 "-")을 더하고 "합계(단가·금액)"는 "총액" 한 칸으로
// 단순화했다. 일위대가 탭은 이 견본과 무관해 기존 COST_TABLE_COLUMNS를 그대로 쓴다 — 두 표가
// 서로 다른 열 배치를 쓰게 되므로 writeCostTableHeader에 열 구성을 넘기게 바꿨다.
// 열 너비는 사용자가 챙겨온 실제 견본 파일(견본.xlsx, 2026-12-24) xl/worksheets/sheet2.xml의
// <x:cols>를 그대로 읽어서 옮긴 값이다 — 추측이 아니라 원본 수치.
const OVERALL_COST_TABLE_COLUMNS = [
  { key: "공종", header: "공 종", vmerge: true, width: 22 },
  { key: "규격", header: "규 격", vmerge: true, width: 4.625 },
  { key: "수량", header: "수 량", vmerge: true, width: 7 },
  { key: "단위", header: "단 위", vmerge: true, width: 4.625 },
  { key: "노무비", header: "노   무   비", sub: ["단 가", "금    액"], width: [6.625, 17.25] },
  { key: "재료비", header: "재   료   비", sub: ["단 가", "금   액"], width: [6.625, 8.625] },
  { key: "경비", header: "경   비", sub: ["단 가", "금   액"], width: [6.625, 15.625] },
  { key: "총액", header: "총     액", vmerge: true, width: 22.5 },
  // 비고 칸은 원본 견본 수치(5.625)가 너무 좁아 문구가 옆 칸(M·N열)으로 길게 흘러넘쳐 보기
  // 안 좋았다 — 비고 칸을 넓히고, 그래도 넘치는 글자는 인쇄 영역 밖(화면 전용)으로 빠지게
  // 했다(2027-01-02 사용자 보고, applyCleanPrintFrame의 "3.총괄" 여유 없음 처리와 세트).
  { key: "비고", header: "비고", vmerge: true, width: 16 },
];

// 데이터를 채우는 함수들이 "몇 번째 열인지" 몰라도 되게, 키 이름 → 열 번호 지도를 돌려준다.
function writeCostTableHeader(ws, columns = COST_TABLE_COLUMNS) {
  let col = 1;
  const colMap = {};
  columns.forEach((c) => {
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
// index.js가 넘기는 row 데이터의 키 이름(노무비/경비금액/합계금액/비고)은 그대로 둔 채, 그
// 값을 OVERALL_COST_TABLE_COLUMNS가 정한 새 열 위치(합계금액 → "총액" 한 칸)로만 꽂아준다 —
// 바구니 20여 개의 호출부(rows 배열)를 하나도 고치지 않고 견본 서식을 적용하기 위한 설계.
// 3행에 "○ 용역명 총괄표" 제목줄(병합 없이 A3 한 칸 — 글자가 옆 빈 칸으로 흘러넘치게 두는 게
// 원본 견본 방식)을 끼워 넣고, 항목 행 사이사이에 빈 줄을 하나씩 두는 것까지 원본 그대로
// 반영했다(사용자 견본 반영, 2026-12-24) — 그래서 데이터 행은 4,6,8,10… 한 칸씩 건너뛴다.
// index.js의 수식 문자열(행 번호)도 전부 이 간격에 맞춰 다시 밀었다.
function buildOverallSheet(ws, { 용역명, rows }) {
  const colMap = writeCostTableHeader(ws, OVERALL_COST_TABLE_COLUMNS);
  const amountCols = { 노무비: colMap["노무비"] + 1, 경비금액: colMap["경비"] + 1, 합계금액: colMap["총액"] };
  // 용역(엔지니어링 서비스) 특성상 재료비·단가 항목은 구조적으로 값이 없다 — 빈칸이 아니라
  // "원래 없는 항목"이라는 뜻의 대시로 채워 공문서 관례에 맞춘다(2026-12-24, 견본 반영).
  const dashCols = [colMap["노무비"], colMap["재료비"], colMap["재료비"] + 1, colMap["경비"]];

  const titleCell = ws.getCell(3, colMap["공종"]);
  titleCell.value = `  ○ ${용역명} 총괄표`;
  titleCell.font = FONT_TOTAL;
  titleCell.alignment = { horizontal: "left", vertical: "middle" };
  ws.getRow(3).height = 27;

  rows.forEach((row, ri) => {
    const r = 4 + ri * 2;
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

    dashCols.forEach((col) => {
      const cell = ws.getCell(r, col);
      cell.value = "-";
      applyStyle(cell, numStyle);
    });

    const noteCell = ws.getCell(r, colMap["비고"]);
    noteCell.value = row.비고 ?? "";
    applyStyle(noteCell, STYLE.center);
  });
}

// ---- 4) 일위대가 — 품목(호표)별로 등급별 인원·단가·금액이 반복되는 표 ----
// ⚠ 새 바구니를 추가할 때 반드시 지킬 것: 이 탭의 등급별 "인원"(item.등급별[].인원)은
// 절대 숫자를 또 계산해서 넣지 말고, 반드시 "5.투입인원수 산정" 탭의 해당 셀을 가리키는
// formulaCell(index.js의 laborSheetCellRef 참고)로 넣어야 한다 — 두 탭이 각자 숫자를
// 독립적으로 들고 있으면 한쪽만 고쳤을 때(AI 조정이든 사람이 엑셀에서 직접 고치든) 서로
// 어긋나는 사고가 난다(2026-12-16, 실제로 8개 바구니 전부에서 발생했던 버그).
function buildUnitPriceListSheet(ws, { items }) {
  const colMap = writeCostTableHeader(ws);
  let r = 3;

  items.forEach((item) => {
    const itemStartRow = r;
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

    // 사용자 요청으로 조정된 품목이면 이 품목 블록(헤더~등급별 행~계 행) 전체를 노란색으로
    // 칠한다 — applyStyle이 이미 테두리·정렬을 다 정해뒀으니, 배경색만 덧씌운다(2026-12-16).
    if (item.조정됨) {
      for (let fr = itemStartRow; fr <= r; fr++) {
        for (let fc = 1; fc <= colMap["비고"]; fc++) {
          ws.getCell(fr, fc).fill = FILL_ADJUSTED;
        }
      }
    }
    r += 2; // 품목 블록 사이 빈 줄 하나
  });
}

// ---- 5) 범용 목록 빌더 — 투입인원수 산정 / 경비 / 수량산출 / 노임단가 4개 탭이 전부 이거 하나다 ----
// startRow: 기본은 1(시트 맨 위)이지만, 한 시트에 여러 블록을 위아래로 쌓고 싶을 때
// 호출하는 쪽에서 이전 블록이 끝난 다음 행을 넘겨주면 된다 — 이 함수는 "자기가 마지막으로
// 쓴 행 번호"를 돌려준다. setColumnWidths=false로 주면 열 폭 지정을 건너뛴다(같은 시트에
// 여러 블록을 쌓을 때, 블록마다 열 폭을 다시 지정하면 서로 덮어써 버리므로).
function buildListSheet(ws, { title, columns, rows, totalColumns = [], totalLabel = "합 계", startRow = 1, setColumnWidths = true, rowHeight, headerRowHeight = 20 }) {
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
  ws.getRow(headerRow).height = headerRowHeight;

  const total = {};
  totalColumns.forEach((k) => (total[k] = 0));

  rows.forEach((row, ri) => {
    const r = firstDataRow + ri;
    if (rowHeight) ws.getRow(r).height = rowHeight;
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
      // 사용자 요청으로 조정된 품목 행은 통째로 노란색으로 표시한다 — row.조정됨을 쓰는
      // 곳(지금은 "투입인원수 산정" 탭)에만 적용되고, 그 필드가 없는 경비·수량산출·노임단가
      // 탭은 그대로 영향이 없다(2026-12-16).
      if (row.조정됨) cell.fill = FILL_ADJUSTED;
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
        // 합계도 그냥 숫자를 박아넣지 않고 SUM() 수식으로 만든다 — 품목 한 줄을 고쳐도
        // 합계가 안 따라가던 지점이라, 이 탭을 참조하는 다른 탭(예: "3.총괄")까지 영향을
        // 받을 수 있다(2026-12-16, "일위대가↔투입인원수" 불일치와 같은 계열의 문제).
        const col = colLetter(ci + 1);
        cell.value = rows.length
          ? formulaCell(`SUM(${col}${firstDataRow}:${col}${firstDataRow + rows.length - 1})`, total[c.key])
          : total[c.key];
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
// 계 + 금액" 모양은 바구니가 달라도 항상 같다.
// splitFactors:true면 "적용배율" 한 칸 대신 "환산계수"·"보정계수" 두 칸으로 쪼개서 보여준다
// (2026-12-27, 환경영향평가·재해위험성 검토 시범 적용 — 사용자가 "적용배율"이라는 뭉뚱그린
// 숫자만 보고는 어떤 계수가 적용됐는지 알 수 없다고 지적해서 도입. 환산계수 개념이 없는
// 바구니는 그 칸에 1을 넣어 "적용 없음"을 나타낸다 — 빈칸으로 두면 곱셈 수식이 0이 돼버림).
function buildLaborEstimateSheet(ws, { GRADES, rows, splitFactors = false }) {
  const factorColumns = splitFactors
    ? [
        { key: "환산계수", type: "qty", header: "환산계수", width: 10 },
        { key: "보정계수", type: "qty", header: "보정계수", width: 10 },
      ]
    : [{ key: "적용배율", type: "qty", header: "적용배율", width: 10 }];
  buildListSheet(ws, {
    title: "투 입 인 원 수   산 정",
    columns: [
      { key: "업무구분", type: "name", header: "업 무 구 분" },
      { key: "단위", type: "unit", header: "단 위", width: 12 }, // 기존 8 → 1.5배(2027-01-02 사용자 보고)
      ...GRADES.map((g) => ({ key: g, type: "qty", header: `${g}\n(기준치)`, width: 11 })),
      ...factorColumns,
      { key: "기간", type: "qty", header: "기간", width: 8 },
      { key: "계", type: "qty", header: "계", width: 10 },
      { key: "금액", type: "amount", header: "금 액", width: 14 },
    ],
    rows,
    totalColumns: [],
    // 업무구분 행이 빽빽해 기술자 명단 글씨가 잘 안 보인다는 보고 — 기본 행 높이(15pt)의
    // 1.5배로 키운다(2027-01-02). buildListSheet의 다른 호출부(7.경비 등)는 rowHeight를
    // 안 넘기므로 영향 없음.
    rowHeight: 22.5,
    // 헤더 행(2번 행, 등급명 칸)도 같은 이유로 기본(20pt)의 1.5배인 30pt로 키운다(2027-01-02).
    headerRowHeight: 30,
  });
}

// ====== 3층: 바구니별 조립이 쓰는 공통 헬퍼 ======

const WAGE_SHEET = "8.노임단가";
const WAGE_RANGE = "$A$3:$H$10"; // 노임단가표 8등급(기술사~초급숙련기술자) 전체

// "투입인원수 산정" 탭의 등급별 "기준치"(품셈 원본, 계수 적용 전)와 "적용배율"
// (환산계수×보정계수를 전부 곱한 값 — 숫자 그대로 줘도 되고, 다른 탭을 가리키는
// formulaCell을 줘도 된다)을 넣으면, 등급 칸 바로 뒤에 놓일 적용배율 칸까지 포함해서
// "계"(SUM×배율)와 "금액"(VLOOKUP×배율×기간) 수식을 셀 주소에 맞춰 만들어준다.
// splitFactors:true면 item.적용배율 대신 item.환산계수·item.보정계수 두 값을 받아서
// 그 둘을 곱한 게 multiplier가 되고, 수식도 "등급칸×환산계수칸×보정계수칸"으로 3항 곱이 된다
// (buildLaborEstimateSheet의 splitFactors와 반드시 같이 켜야 칸 위치가 맞는다).
function buildLaborRows(items, GRADES, wageByGrade, sectorColIdx, startRow = 3, wageKeyByGrade = {}, { splitFactors = false } = {}) {
  const factorColCount = splitFactors ? 2 : 1;
  const factorCol = gradeColLetter(GRADES.length); // 등급 칸 바로 다음 칸 = 환산계수(또는 적용배율)
  const factor2Col = splitFactors ? gradeColLetter(GRADES.length + 1) : null; // 보정계수
  const periodCol = gradeColLetter(GRADES.length + factorColCount); // 계수 칸(들) 다음 칸 = 기간
  const wageKey = (g) => wageKeyByGrade[g] || g;
  let 직접인건비 = 0;
  const rows = items.map((item, idx) => {
    const r = startRow + idx;
    let multiplier;
    let 환산계수, 보정계수, 적용배율;
    if (splitFactors) {
      // 환산계수/보정계수를 안 주면(해당 바구니에 그 개념이 없으면) 1로 본다 — 엑셀 칸도
      // 반드시 숫자를 넣어둔다, 빈칸으로 두면 수식에서 0으로 취급돼 금액이 통째로 0이 돼 버린다.
      환산계수 = item.환산계수 ?? 1;
      보정계수 = item.보정계수 ?? 1;
      const 환산계수값 = typeof 환산계수 === "object" ? 환산계수.result : 환산계수;
      const 보정계수값 = typeof 보정계수 === "object" ? 보정계수.result : 보정계수;
      multiplier = 환산계수값 * 보정계수값;
    } else {
      적용배율 = item.적용배율 ?? 1;
      multiplier = typeof 적용배율 === "object" ? 적용배율.result : 적용배율;
    }
    // 운영 계산엔진(calc.js)은 "기준치×배율"로 나온 등급별 인원수를 소수 2자리로 반올림한
    // 뒤에야 노임단가를 곱한다 — 그 반올림 지점을 그대로 맞춰야 한다.
    const adjustedByGrade = {};
    GRADES.forEach((g) => (adjustedByGrade[g] = Math.round((item.counts[g] || 0) * multiplier * 100) / 100));
    const sumCounts = GRADES.reduce((s, g) => s + adjustedByGrade[g], 0);
    const rawAmount = GRADES.reduce((s, g) => s + adjustedByGrade[g] * (wageByGrade[g] || 0), 0) * item.기간;
    const amount = Math.round(rawAmount * 100) / 100;
    직접인건비 += amount;

    const factorTerm = (i) =>
      splitFactors ? `${gradeColLetter(i)}${r}*${factorCol}${r}*${factor2Col}${r}` : `${gradeColLetter(i)}${r}*${factorCol}${r}`;
    const sumFormula = GRADES.map((g, i) => `ROUND(${factorTerm(i)},2)`).join("+");
    const amtTerms = GRADES.map(
      (g, i) => `ROUND(${factorTerm(i)},2)*VLOOKUP("${wageKey(g)}",'${WAGE_SHEET}'!${WAGE_RANGE},${sectorColIdx},FALSE)`
    ).join("+");

    const row = { 업무구분: item.업무구분, 단위: item.단위, 기간: item.기간, 조정됨: item.조정됨 };
    if (splitFactors) {
      row["환산계수"] = 환산계수;
      row["보정계수"] = 보정계수;
    } else {
      row["적용배율"] = 적용배율;
    }
    GRADES.forEach((g) => (row[g] = item.counts[g] ?? ""));
    row["계"] = formulaCell(sumFormula, sumCounts);
    row["금액"] = formulaCell(`ROUND((${amtTerms})*${periodCol}${r},2)`, amount);
    return row;
  });
  직접인건비 = Math.round(직접인건비);
  return { rows, 직접인건비 };
}

// "일위대가" 품목 블록도 "투입인원수 산정"과 숫자 출처가 똑같아야 한다 — 등급별 "인원"만
// 입력받고, "단가"는 노임단가 탭 VLOOKUP, "금액"은 그 줄의 수량×단가, "합계"는 그 아래
// 깔리는 등급 줄들의 SUM으로 전부 수식으로 만든다.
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
      // 인원이 "5.투입인원수 산정"을 가리키는 수식 셀({formula,result})로 넘어오는 경우가
      // 있다(2026-12-16, 탭간 연동 수정 이후) — 그대로 곱하면 NaN이 돼서 이 금액 칸의 캐시값이
      // 비어버리고, 그 결과 엑셀이 열 때 빈칸으로 보였다가 셀을 다시 눌러야만 재계산되는
      // 증상이 생긴다. 셀에 표시할 값(인원)과 산수에 쓸 값(인원값)을 분리해야 한다.
      const 인원값 = typeof 인원 === "object" && 인원 !== null ? 인원.result : 인원;
      const 단가 = wageByGrade[등급] || 0;
      const 금액 = Math.round(인원값 * 단가 * 기간 * 100) / 100;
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
    return { 품목명: def.품목명, 합계금액: formulaCell(sumFormula, 합계금액), 등급별, 조정됨: def.조정됨 };
  });
}

// ---- 6) 환산계수·보정계수 산출 — "왜 이 숫자가 나왔는지" 보여주는 투명성 탭 ----
// 바구니마다 계수 공식 자체가 다르다(환경=면적함수, 교통=거듭제곱, 관로세척=길이/관경/공법).
// 그 공식을 여기서 다시 계산하지 않는다 — 각 바구니의 calc.js가 이미 정확히 계산해놓은
// 값(α, 보정계수 등)을 조립 코드가 세 블록(①사업조건 ②적용계수 ③과업별 적용 내역)
// 모양으로만 정리해서 넘기면 된다. "③ 과업별 적용 내역" 표의 데이터 첫 행이 몇 번째
// 행인지는 블록1·블록2의 줄 수로 정해진다(제목1행+헤더1행+데이터N행, 블록 사이 빈 줄 2줄).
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
  // 다른 탭의 참조가 조용히 틀려버리니, 바로 여기서 어긋남을 잡아낸다.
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

// 단일 품목 바구니의 "5.투입인원수 산정"·"6.보정계수·환산계수 산출"과, 복합용역(최대 3개
// 품목 결합)이 품목마다 따로 만드는 "5-N.투입인원수(라벨)"·"6-N.환산계수(라벨)"를 한 번에
// 판정한다. applyCleanPrintFrame(인쇄영역 여유)·nextFreeCol(이미지 시작 칸, index.js)·
// embedReferenceImages(이미지 사이 간격)가 전부 이 함수로 판정해야 복합용역도 단일 품목과
// 같은 서식을 받는다(2027-01-02 사용자 보고 — 이름이 정확히 안 맞아 복합용역만 빠졌었음).
function isLaborOrFactorSheet(name) {
  return (
    name === "5.투입인원수 산정" || name.startsWith("5-") ||
    name === "6.보정계수·환산계수 산출" || name.startsWith("6-")
  );
}

// "깔끔한 인쇄 범위"(아래 applyCleanPrintFrame)에서 여유 없이 표 끝에 바로 붙일 탭 판정.
function isZeroBufferSheet(name) {
  const FIXED_NAMES = new Set([
    "2.갑지", "3.총괄", "4.일위대가", "7.경비", "8.노임단가", "9.엔지니어링공제비",
  ]);
  return FIXED_NAMES.has(name) || isLaborOrFactorSheet(name);
}

// ---- 7) "깔끔한 인쇄 범위" — 내용이 들어간 부분만 파란 테두리로 보이고 바깥은 회색으로
// 흐려지는 효과. 이건 셀 테두리·채우기를 수동으로 입히는 게 아니라, 엑셀의 내장 기능
// 두 가지(인쇄 영역 + 페이지 나누기 미리보기 보기모드)를 조합한 것 — 엑셀이 파일을 열 때
// 자동으로 그려준다. 마지막으로 값이 들어간 행/열에서 2칸씩 여유를 둔다(사용자 견본 기준,
// 2026-12-06). 시트 내용과 무관하게 항상 동작하도록, 각 빌더가 몇 행/열을 썼는지 몰라도
// exceljs의 lastRow/lastColumn으로 알아낸다 — 개별 빌더 함수는 전혀 안 건드려도 됨.
function applyCleanPrintFrame(ws) {
  const lastRow = (ws.lastRow && ws.lastRow.number) || 1;
  const lastCol = (ws.lastColumn && ws.lastColumn.number) || 1;
  // 탭마다 표가 끝나는 칸 기준으로 인쇄 영역 오른쪽 여유를 따로 둔다(기본은 2칸). 이름으로
  // 분기하기 때문에 바구니가 달라도(도로/상수도/철도…) 탭 이름만 같으면 그대로 적용된다.
  // 아래 탭들은 전부 "표의 마지막 칸이 곧 실제 내용의 오른쪽 끝"이라 여유 없이 바로 끝낸다 —
  // "8.노임단가"도 근거 이미지를 인쇄 영역 밖(화면 전용, I열부터)에 두기로 해서 다른 근거
  // 이미지 탭(5·6번)과 같은 취급으로 되돌렸다(2027-01-02 사용자 보고. 한때 이미지를 인쇄
  // 영역 안에 넣느라 L열까지 늘렸었는데, 사용자가 "다른 탭과 마찬가지로" 화면 전용이면
  // 된다고 정정함).
  // "5-N.투입인원수(품목라벨)"·"6-N.환산계수(품목라벨)"는 복합용역(최대 3개 품목 결합)이
  // 품목마다 따로 만드는 투입인원수·환산계수 탭이다 — 이름이 정확히 "5.투입인원수 산정"과
  // 같지 않아 예전엔 이 분기를 못 타고 그대로 2칸 여유가 남아있었다(2027-01-02 사용자 보고로
  // 발견). "5-"/"6-"로 시작하면 몇 번째 품목이든 같이 잡히게 isLaborOrFactorSheet로 판정한다.
  const colBuffer = isZeroBufferSheet(ws.name) ? 0 : 2;
  const endCell = `${colLetter(lastCol + colBuffer)}${lastRow + 2}`;
  // 가로로는 반드시 한 페이지 안에 들어오게 강제한다(fitToWidth:1). 세로는 내용이 길면
  // 여러 페이지로 넘어가도 무방하므로 제한하지 않는다(fitToHeight:0=무제한). 이게 없으면
  // 인쇄 영역(파란 실선)은 맞게 잡혀도 엑셀 기본 배율(100%) 기준 자동 페이지 나누기(파란
  // 점선)가 내용 중간에서 칸을 잘라버린다(2027-01-02 사용자 보고).
  ws.pageSetup = {
    ...(ws.pageSetup || {}),
    printArea: `A1:${endCell}`,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
  };
  // 기존에 frozen pane(헤더 고정) 설정이 있었다면 그대로 유지하면서 style만 추가한다 —
  // WorksheetViewFrozen도 style:"pageBreakPreview"를 같이 받을 수 있다.
  const existingView = (ws.views && ws.views[0]) || { state: "normal" };
  ws.views = [{ ...existingView, style: "pageBreakPreview" }];
}

// ---- 8) 산출근거 이미지 삽입 — 인쇄 영역(파란 테두리) 바로 옆 열에, 그 근거가 된 공문·
// 품셈표를 이미지로 붙여넣는다. 인쇄 영역 밖이라 출력에는 안 나오고 화면에서만 보인다.
// buffer는 호출하는 쪽(index.js)이 fs로 미리 읽어서 넘긴다 — 이 라이브러리는 exceljs와
// 마찬가지로 파일시스템을 직접 안 건드리는 원칙을 유지(재사용·테스트 용이성).
function embedReferenceImage(workbook, ws, { buffer, extension = "png", col, row, width, height }) {
  const imageId = workbook.addImage({ buffer, extension });
  ws.addImage(imageId, { tl: { col, row }, ext: { width, height } });
}

// Excel 열 너비(문자 단위)를 픽셀로 환산 — Calibri 11pt 기준 공식(MDW=7).
// (exceljs 자체는 이 변환을 안 해줘서, 이미지가 몇 번째 열까지 걸치는지 직접 계산해야 한다.)
function colWidthPx(ws, colIndex) {
  const col = ws.getColumn(colIndex);
  const widthUnits = (col && col.width) || 8.43;
  return Math.round(((256 * widthUnits + Math.floor(128 / 7)) / 256) * 7);
}

// 본문 글자(맑은 고딕 10pt)의 실제 렌더링 폭은 exceljs가 알려주지 않는다 — 글자 종류별 평균
// 폭으로 어림잡는다(한글 13.5px, 공백 3.2px, 그 외 영문·숫자·기호 6.2px, 2027-01-02 점검 때
// 쓴 값 그대로). 정확한 폰트 메트릭은 아니지만, "몇 줄로 줄바꿈해야 안 잘리는지" 행 높이를
// 정하는 데는 이 정도 어림으로 충분하다.
function estimateTextWidthPx(text) {
  let w = 0;
  for (const ch of String(text)) {
    if (/[ㄱ-힝]/.test(ch)) w += 13.5;
    else if (ch === " ") w += 3.2;
    else w += 6.2;
  }
  return w;
}

// Excel 행 높이(포인트)를 픽셀로 환산(96dpi 기준 1pt=4/3px). 커스텀 행높이가 없으면 기본 15pt.
function rowHeightPx(ws, rowNumber) {
  const r = ws.getRow(rowNumber);
  const heightPt = (r && r.height) || 15;
  return Math.round((heightPt * 4) / 3);
}

// 품셈 근거 이미지가 여러 장일 때, 겹치지 않도록 왼쪽부터 오른쪽으로 나란히 배치한다 —
// 각 이미지가 실제로 차지하는 열 폭(픽셀)을 셀 너비 누적으로 계산해 다음 이미지의 시작 열을
// 정한다(열 너비가 바구니마다 달라도 안전하게 동작). gapPx는 이미지 사이 여백.
// note를 주면 이미지들(전부 height가 같다고 가정) 바로 아래 행에 한 줄짜리 안내문을 적는다 —
// 원본 품셈표 자체의 특이사항(오기로 추정되는 표기 등)을 밝혀둘 때 쓴다.
// "5.투입인원수 산정"(복합용역의 "5-N.투입인원수(라벨)" 포함)은 기본 여백(24px)을 쓰면 칸
// 너비가 픽셀 단위로 딱 안 맞아 올림되면서 이미지 사이가 한 칸 정도 붕 떠 보인다는 지적이라,
// 여백을 0으로 둔다 — 이미지 몇 장이 와도 칸 폭 올림 오차(1칸 미만)만 남아 "간격 2칸 이내"를
// 항상 만족한다(2027-01-02 사용자 보고). "6.보정계수·환산계수 산출" 계열은 이미지 사이 간격은
// 그대로 두고(첫 이미지가 인쇄영역에 바로 붙는 것만 고쳤다 — nextFreeCol 쪽), 여기선 손 안 댐.
function embedReferenceImages(workbook, ws, { buffers, extension = "png", startCol, row, width, height, gapPx = 24, note }) {
  const effectiveGapPx = (ws.name === "5.투입인원수 산정" || ws.name.startsWith("5-")) ? 0 : gapPx;
  let col = startCol;
  buffers.forEach((buffer) => {
    const imageId = workbook.addImage({ buffer, extension });
    ws.addImage(imageId, { tl: { col, row }, ext: { width, height } });
    let remaining = width + effectiveGapPx;
    while (remaining > 0) {
      col += 1;
      remaining -= colWidthPx(ws, col);
    }
  });
  if (note) {
    let remainingH = height + rowHeightPx(ws, row + 1); // 이미지 높이 + 한 줄 여백
    let rowNumber = row + 1; // addImage의 tl.row는 0-based, getCell/getRow는 1-based
    while (remainingH > 0) {
      remainingH -= rowHeightPx(ws, rowNumber);
      rowNumber += 1;
    }
    // 좁은 칸 하나에 몰아넣으면 세로로 길게 눌려 보이니, 이미지 폭만큼 열을 병합해 캡션처럼 보이게 한다.
    const firstCol = startCol + 1; // tl.col도 0-based → 1-based 보정
    let spanW = width;
    let lastCol = firstCol;
    while (spanW > 0) {
      spanW -= colWidthPx(ws, lastCol);
      lastCol += 1;
    }
    const noteRows = 3;
    ws.mergeCells(rowNumber, firstCol, rowNumber + noteRows - 1, lastCol - 1);
    const cell = ws.getCell(rowNumber, firstCol);
    cell.value = note;
    cell.font = { name: "맑은 고딕", size: 9, italic: true, color: { argb: "FF8A8A8A" } };
    cell.alignment = { wrapText: true, vertical: "top", horizontal: "left" };
  }
}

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
  applyCleanPrintFrame,
  embedReferenceImage,
  embedReferenceImages,
  isLaborOrFactorSheet,
  writeCostTableHeader,
  colLetter,
  WAGE_SHEET,
  WAGE_RANGE,
};
