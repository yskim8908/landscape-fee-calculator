// hwpx 과업지시서의 "예정공정표(Ⅳ)" 표를 만드는 공용 모듈.
// 막대 구간은 과업기간(일수) 입력값에 따라 매 생성 시점에 달라지므로, 표 XML 자체를 템플릿
// 파일에 미리 박아둘 수 없다 — 매번 이 모듈로 다시 계산해서 끼워넣는다. 날짜·배율 계산은 전부
// 결정적 로직(AI 없음), 이 원칙은 산출내역서 계산 로직과 동일하게 유지한다.

// 중구분(업무구분) 목록과 가중치(합이 1이 아니어도 비율로 정규화됨)로 주차별 막대 구간을 계산한다.
// 이전 막대와 겹치면 그 다음 주차부터 시작하도록 밀어서 겹침을 방지한다.
function buildScheduleRows(categories, totalDays, weights) {
  const weeksCount = Math.max(1, Math.ceil(Number(totalDays) / 7));
  const w = Array.isArray(weights) && weights.length === categories.length
    ? weights
    : categories.map(() => 1);
  const sum = w.reduce((a, b) => a + b, 0);
  let cum = 0;
  const rows = categories.map((label, i) => {
    const start = Math.max(1, Math.round(cum * weeksCount) + 1);
    cum += w[i] / sum;
    let end = Math.max(start, Math.round(cum * weeksCount));
    if (end > weeksCount) end = weeksCount;
    return { label, start, end };
  });
  for (let i = 1; i < rows.length; i++) {
    if (rows[i].start <= rows[i - 1].end) rows[i].start = Math.min(weeksCount, rows[i - 1].end + 1);
    if (rows[i].end < rows[i].start) rows[i].end = rows[i].start;
  }
  return { weeksCount, rows };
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
}) {
  const { weeksCount, rows } = buildScheduleRows(categories, totalDays, weights);
  const colCount = 1 + weeksCount;
  const gridWidth = Math.max(100, usableWidth - labelWidth);
  const weekWidth = Math.floor(gridWidth / weeksCount);
  // 나머지는 마지막 주차 칸에 몰아서, 칸 폭 합계가 usableWidth와 정확히 일치하게 한다.
  const lastWeekWidth = gridWidth - weekWidth * (weeksCount - 1);
  const colWidths = [labelWidth].concat(
    Array.from({ length: weeksCount }, (_, i) => (i === weeksCount - 1 ? lastWeekWidth : weekWidth))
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
  let headerCells = cellXml({ colAddr: 0, rowAddr: 0, width: colWidths[0], borderFillIDRef: emptyBorderFillIDRef, text: "업무구분/주차" });
  for (let w = 1; w <= weeksCount; w++) {
    headerCells += cellXml({ colAddr: w, rowAddr: 0, width: colWidths[w], borderFillIDRef: emptyBorderFillIDRef, text: String(w) });
  }
  trs.push(`<hp:tr>${headerCells}</hp:tr>`);

  rows.forEach((r, i) => {
    const rowAddr = i + 1;
    let cells = cellXml({ colAddr: 0, rowAddr, width: colWidths[0], borderFillIDRef: emptyBorderFillIDRef, text: r.label });
    for (let w = 1; w <= weeksCount; w++) {
      const filled = w >= r.start && w <= r.end;
      cells += cellXml({ colAddr: w, rowAddr, width: colWidths[w], borderFillIDRef: filled ? filledBorderFillIDRef : emptyBorderFillIDRef, text: "" });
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

  return { xml, weeksCount, rows };
}

module.exports = { buildScheduleRows, buildScheduleTableXml };
