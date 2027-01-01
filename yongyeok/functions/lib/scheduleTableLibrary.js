// hwpx 과업지시서의 "예정공정표(Ⅳ)" 표를 만드는 공용 모듈.
// 막대 구간은 과업기간(일수) 입력값에 따라 매 생성 시점에 달라지므로, 표 XML 자체를 템플릿
// 파일에 미리 박아둘 수 없다 — 매번 이 모듈로 다시 계산해서 끼워넣는다. 날짜·배율 계산은 전부
// 결정적 로직(AI 없음), 이 원칙은 산출내역서 계산 로직과 동일하게 유지한다.
// 2026-12-29: 주간(7일) 단위는 과업기간이 길어지면(예: 1년 이상) 칸이 수십 개로 늘어나 표가
// 지나치게 빽빽해지는 문제가 있어, 월간(30일) 단위로 전환했다 — 모든 바구니가 이 모듈을
// 공유하므로 전 바구니에 동일하게 적용된다.

// 중구분(업무구분) 목록과 가중치(합이 1이 아니어도 비율로 정규화됨)로 월별 막대 구간을 계산한다.
// 이전 막대와 겹치면 그 다음 개월부터 시작하도록 밀어서 겹침을 방지한다.
function buildScheduleRows(categories, totalDays, weights) {
  const monthsCount = Math.max(1, Math.ceil(Number(totalDays) / 30));
  const w = Array.isArray(weights) && weights.length === categories.length
    ? weights
    : categories.map(() => 1);
  const sum = w.reduce((a, b) => a + b, 0);
  let cum = 0;
  const rows = categories.map((label, i) => {
    const start = Math.max(1, Math.round(cum * monthsCount) + 1);
    cum += w[i] / sum;
    let end = Math.max(start, Math.round(cum * monthsCount));
    if (end > monthsCount) end = monthsCount;
    return { label, start, end };
  });
  for (let i = 1; i < rows.length; i++) {
    if (rows[i].start <= rows[i - 1].end) rows[i].start = Math.min(monthsCount, rows[i - 1].end + 1);
    if (rows[i].end < rows[i].start) rows[i].end = rows[i].start;
  }
  return { monthsCount, rows };
}

function escapeXml(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// hwpx <hp:tbl> 표 XML(문단으로 감싼 전체 블록)을 만든다. emptyBorderFillIDRef/filledBorderFillIDRef는
// 대상 템플릿의 header.xml에 이미 정의돼 있어야 하는 borderFill id — 새 서식을 함부로 추가하지
// 않고, 템플릿별로 미리 준비해둔 id를 그대로 재사용한다는 원칙을 따른다.
function buildScheduleTableXml({
  categories, totalDays, weights,
  usableWidth, labelWidth = 9000,
  emptyBorderFillIDRef, filledBorderFillIDRef, tblBorderFillIDRef,
  paraPrIDRef = "1", charPrIDRef = "1", styleIDRef = "0",
  rowHeight = 420, tblId = "987654321",
  // rows/monthsCount를 미리 계산해서 넘기면 그걸 그대로 쓴다(buildMultiScheduleTableXml 전용 —
  // 여러 품목의 행을 이어붙인 뒤 한 번에 그리기 위함). 안 넘기면 기존처럼 categories/weights로 계산.
  rows: precomputedRows, monthsCount: precomputedMonthsCount,
}) {
  const { monthsCount, rows } = precomputedRows
    ? { monthsCount: precomputedMonthsCount, rows: precomputedRows }
    : buildScheduleRows(categories, totalDays, weights);
  const colCount = 1 + monthsCount;
  const gridWidth = Math.max(100, usableWidth - labelWidth);
  const monthWidth = Math.floor(gridWidth / monthsCount);
  // 나머지는 마지막 개월 칸에 몰아서, 칸 폭 합계가 usableWidth와 정확히 일치하게 한다.
  const lastMonthWidth = gridWidth - monthWidth * (monthsCount - 1);
  const colWidths = [labelWidth].concat(
    Array.from({ length: monthsCount }, (_, i) => (i === monthsCount - 1 ? lastMonthWidth : monthWidth))
  );
  const totalWidth = colWidths.reduce((a, b) => a + b, 0);
  const totalHeight = rowHeight * (rows.length + 1);

  function cellXml({ colAddr, rowAddr, width, borderFillIDRef, text }) {
    const runInner = text ? `<hp:t>${escapeXml(text)}</hp:t>` : "";
    return (
      `<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="${borderFillIDRef}">` +
      `<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">` +
      `<hp:p id="0" paraPrIDRef="${paraPrIDRef}" styleIDRef="${styleIDRef}" pageBreak="0" columnBreak="0" merged="0">` +
      `<hp:run charPrIDRef="${charPrIDRef}">${runInner}</hp:run></hp:p></hp:subList>` +
      `<hp:cellAddr colAddr="${colAddr}" rowAddr="${rowAddr}"/><hp:cellSpan colSpan="1" rowSpan="1"/>` +
      `<hp:cellSz width="${width}" height="${rowHeight}"/>` +
      `<hp:cellMargin left="100" right="100" top="60" bottom="60"/></hp:tc>`
    );
  }

  const trs = [];
  let headerCells = cellXml({ colAddr: 0, rowAddr: 0, width: colWidths[0], borderFillIDRef: emptyBorderFillIDRef, text: "업무구분/개월" });
  for (let m = 1; m <= monthsCount; m++) {
    headerCells += cellXml({ colAddr: m, rowAddr: 0, width: colWidths[m], borderFillIDRef: emptyBorderFillIDRef, text: String(m) });
  }
  trs.push(`<hp:tr>${headerCells}</hp:tr>`);

  rows.forEach((r, i) => {
    const rowAddr = i + 1;
    let cells = cellXml({ colAddr: 0, rowAddr, width: colWidths[0], borderFillIDRef: emptyBorderFillIDRef, text: r.label });
    for (let m = 1; m <= monthsCount; m++) {
      const filled = m >= r.start && m <= r.end;
      cells += cellXml({ colAddr: m, rowAddr, width: colWidths[m], borderFillIDRef: filled ? filledBorderFillIDRef : emptyBorderFillIDRef, text: "" });
    }
    trs.push(`<hp:tr>${cells}</hp:tr>`);
  });

  const tbl =
    `<hp:tbl id="${tblId}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" rowCnt="${rows.length + 1}" colCnt="${colCount}" cellSpacing="0" borderFillIDRef="${tblBorderFillIDRef}" noAdjust="0">` +
    `<hp:sz width="${totalWidth}" widthRelTo="ABSOLUTE" height="${totalHeight}" heightRelTo="ABSOLUTE" protect="0"/>` +
    `<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>` +
    `<hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:inMargin left="140" right="140" top="140" bottom="140"/>` +
    trs.join("") +
    `</hp:tbl>`;

  const xml = `<hp:p id="0" paraPrIDRef="2" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="1">${tbl}</hp:run></hp:p>`;

  return { xml, monthsCount, rows };
}

// 복합 용역(품목 2~3개 묶음, 2026-12-30)의 예정공정표 — 품목마다 자기 중구분(업무구분) 행을
// 전체 개월 축(공유) 위에 그대로 쌓는다. 품목별 세부 중구분·가중치를 전부 들고 있으면 이상적이지만,
// 바구니마다 변수명·구조가 제각각이라(단일 상수/variant별 객체/variant별 함수 등) 그걸 범용으로
// 다시 끌어오면 바구니 쪽 상수가 바뀔 때마다 여기도 손대야 하는 "따로 노는 사본"이 생긴다 — 그래서
// 품목별 세부 중구분 대신, 전 바구니가 공유하는 가장 흔한 4단계(조사/계획/설계/성과품 작성) 분해를
// 모든 품목에 똑같이 적용한다. 세부 중구분 개수가 다른 바구니(상수도관망세척 등)의 정밀도는
// 떨어지지만, "품목별 진도율을 한눈에 비교"라는 목적엔 충분하다고 판단.
function buildMultiScheduleTableXml({
  groups, totalDays,
  usableWidth, labelWidth = 9000,
  emptyBorderFillIDRef, filledBorderFillIDRef, tblBorderFillIDRef,
  tblId = "987654322",
}) {
  const monthsCount = Math.max(1, Math.ceil(Number(totalDays) / 30));
  const CIRCLED = ["①", "②", "③"];
  // 품목마다 실제 label(용역명)을 그 블록의 첫 줄에만 적어준다(2027-01-02) — 예전엔 label을
  // 받아놓고도 전혀 안 써서, 모든 품목이 "1.조사/2.계획/3.설계/4.성과품작성" 같은 문구만 찍혀
  // 어느 블록이 어느 품목인지 구분이 안 됐다(①/②처럼 작은 기호 하나뿐이라 같은 내용이 중복
  // 들어간 것처럼 보임). 둘째 줄부터는 기존처럼 중구분만 적어 중복 표기를 피한다.
  const rows = groups.flatMap((g, gi) => {
    const { rows: groupRows } = buildScheduleRows(g.categories, totalDays, g.weights);
    const prefix = CIRCLED[gi] || `${gi + 1}.`;
    return groupRows.map((r, ri) => ({
      ...r,
      label: ri === 0 ? `${prefix} ${g.label} - ${r.label}` : r.label,
    }));
  });
  return buildScheduleTableXml({
    usableWidth, labelWidth, emptyBorderFillIDRef, filledBorderFillIDRef, tblBorderFillIDRef, tblId,
    rows, monthsCount,
  });
}

module.exports = { buildScheduleRows, buildScheduleTableXml, buildMultiScheduleTableXml };
