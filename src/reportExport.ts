import ExcelJS from 'exceljs';
import JSZip from 'jszip';

export type ReportRow = {
  room: string;
  guest: string;
  start: string;
  end: string;
  nights: number;
  source: string;
  note: string;
};

export type RoomInfo = { name: string };

const DETAIL_SHEET = 'Детализация';
const SUMMARY_SHEET = 'Сводка';
const MONTH_RE = /^\d{4}-\d{2}$/;

const MONTH_NAMES = ['янв', 'фев', 'мар', 'апр', 'май', 'июн', 'июл', 'авг', 'сен', 'окт', 'ноя', 'дек'];

const HEADERS = ['Квартира', 'Гость', 'Заезд', 'Выезд', 'Ночей', 'Источник', 'Примечание'];

function monthLabel(month: string): string {
  const m = Number(month.slice(5, 7));
  return `${MONTH_NAMES[m - 1] ?? month.slice(5, 7)} ${month.slice(0, 4)}`;
}

function escapeXml(value: string): string {
  return value.replace(/[<>&'"]/g, (ch) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', "'": '&apos;', '"': '&quot;' }[ch] as string));
}

export async function buildReportWorkbook(
  rows: ReportRow[],
  rooms: RoomInfo[],
  months: string[]
): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();

  const detail = workbook.addWorksheet(DETAIL_SHEET);
  detail.addTable({
    name: 'BookingsTable',
    ref: 'A1',
    headerRow: true,
    totalsRow: true,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: [
      { name: HEADERS[0], filterButton: true, totalsRowLabel: 'Итого:', totalsRowFunction: 'none' },
      { name: HEADERS[1], filterButton: true, totalsRowFunction: 'none' },
      { name: HEADERS[2], filterButton: true, totalsRowFunction: 'none' },
      { name: HEADERS[3], filterButton: true, totalsRowFunction: 'none' },
      { name: HEADERS[4], filterButton: true, totalsRowFunction: 'sum' },
      { name: HEADERS[5], filterButton: true, totalsRowFunction: 'none' },
      { name: HEADERS[6], filterButton: true, totalsRowFunction: 'none' },
    ],
    rows: rows.map((r) => [
      r.room,
      r.guest,
      new Date(`${r.start}T00:00:00`),
      new Date(`${r.end}T00:00:00`),
      r.nights,
      r.source,
      r.note || '',
    ]),
  });
  detail.getColumn(3).numFmt = 'yyyy-mm-dd';
  detail.getColumn(4).numFmt = 'yyyy-mm-dd';
  detail.getColumn(5).alignment = { horizontal: 'right' };
  detail.getRow(1).font = { bold: true };
  const detailLens = [
    { len: rows.reduce((m, r) => Math.max(m, r.room.length), 0), header: HEADERS[0].length },
    { len: rows.reduce((m, r) => Math.max(m, r.guest.length), 0), header: HEADERS[1].length },
    { len: 10, header: HEADERS[2].length },
    { len: 10, header: HEADERS[3].length },
    { len: rows.reduce((m, r) => Math.max(m, String(r.nights).length), 0), header: HEADERS[4].length },
    { len: rows.reduce((m, r) => Math.max(m, r.source.length), 0), header: HEADERS[5].length },
    { len: rows.reduce((m, r) => Math.max(m, (r.note || '').length), 0), header: HEADERS[6].length },
  ];
  detail.columns.forEach((col, i) => {
    const lens = detailLens[i];
    if (lens) col.width = Math.min(Math.max(lens.len, lens.header, 6) + 4, 60);
  });

  const summary = workbook.addWorksheet(SUMMARY_SHEET);
  const roomNames = rooms.map((room) => room.name);
  const sources = ['ручная', 'iCal'];
  const monthList = [...months].filter((m) => MONTH_RE.test(m)).sort();

  const roomTableStart = 1;
  summary.addTable({
    name: 'RoomsSummaryTable',
    ref: `A${roomTableStart}`,
    headerRow: true,
    totalsRow: true,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: [
      { name: 'Квартира', filterButton: true, totalsRowLabel: 'Итого:', totalsRowFunction: 'none' },
      { name: 'Кол-во бронирований', filterButton: true, totalsRowFunction: 'sum' },
      { name: 'Всего ночей', filterButton: true, totalsRowFunction: 'sum' },
    ],
    rows: roomNames.map((name, i) => {
      const labelCell = `A${roomTableStart + 1 + i}`;
      return [
        name,
        { formula: `COUNTIF('Детализация'!$A:$A,${labelCell})` },
        { formula: `SUMIF('Детализация'!$A:$A,${labelCell},'Детализация'!$E:$E)` },
      ];
    }),
  });

  const sourceTableStart = roomTableStart + roomNames.length + 4;
  summary.addTable({
    name: 'SourcesSummaryTable',
    ref: `A${sourceTableStart}`,
    headerRow: true,
    totalsRow: true,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: [
      { name: 'Источник', filterButton: true, totalsRowLabel: 'Итого:', totalsRowFunction: 'none' },
      { name: 'Кол-во бронирований', filterButton: true, totalsRowFunction: 'sum' },
      { name: 'Всего ночей', filterButton: true, totalsRowFunction: 'sum' },
    ],
    rows: sources.map((source, i) => {
      const labelCell = `A${sourceTableStart + 1 + i}`;
      return [
        source,
        { formula: `COUNTIF('Детализация'!$F:$F,${labelCell})` },
        { formula: `SUMIF('Детализация'!$F:$F,${labelCell},'Детализация'!$E:$E)` },
      ];
    }),
  });

  const monthTableStart = sourceTableStart + sources.length + 4;
  const hasMonths = monthList.length > 0 && rows.length > 0;
  const lastDetailRow = 1 + rows.length;
  const roomCol = (letter: string) => `'Детализация'!$${letter}$2:$${letter}$${lastDetailRow}`;

  // Nights of a booking row inside a month [ms, me): MIN(end, me) - MAX(start, ms).
  // ms lives in hidden column E, me (EDATE) in hidden column F of the summary sheet.
  const nightsInMonthExpr = (ms: string, me: string) =>
    `((${roomCol('D')}<=${me})*${roomCol('D')}+(${roomCol('D')}>${me})*${me}-(${roomCol('C')}>=${ms})*${roomCol('C')}-(${roomCol('C')}<${ms})*${ms})`;
  const overlapExpr = (ms: string, me: string) => `(${roomCol('D')}>${ms})*(${roomCol('C')}<${me})`;

  if (hasMonths) {
    const monthRows: (string | number | Date | { formula: string })[][] = monthList.map((month, i) => {
      const row = monthTableStart + 1 + i;
      const ms = `$E${row}`;
      const me = `$F${row}`;
      return [
        monthLabel(month),
        { formula: `SUMPRODUCT(${overlapExpr(ms, me)})` },
        { formula: `SUMPRODUCT(${overlapExpr(ms, me)}*${nightsInMonthExpr(ms, me)})` },
      ];
    });
    summary.addTable({
      name: 'MonthsSummaryTable',
      ref: `A${monthTableStart}`,
      headerRow: true,
      totalsRow: true,
      style: { theme: 'TableStyleMedium2', showRowStripes: true },
      columns: [
        { name: 'Месяц', filterButton: true, totalsRowLabel: 'Итого:', totalsRowFunction: 'none' },
        { name: 'Кол-во бронирований', filterButton: true, totalsRowFunction: 'sum' },
        { name: 'Всего ночей', filterButton: true, totalsRowFunction: 'sum' },
      ],
      rows: monthRows,
    });

    monthList.forEach((month, i) => {
      const row = monthTableStart + 1 + i;
      const [y, m] = month.split('-').map(Number);
      const msCell = summary.getCell(`E${row}`);
      msCell.value = new Date(y, m - 1, 1);
      msCell.numFmt = 'yyyy-mm-dd';
      summary.getCell(`F${row}`).value = { formula: `EDATE(E${row},1)` };

      // Hidden matrix: one column per room, nights of that room in this month.
      roomNames.forEach((name, roomIdx) => {
        const colLetter = String.fromCharCode(71 + roomIdx);
        const ms = `$E${row}`;
        const me = `$F${row}`;
        summary.getCell(`${colLetter}${row}`).value = {
          formula: `SUMPRODUCT((${roomCol('A')}=${colLetter}${monthTableStart})*${overlapExpr(ms, me)}*${nightsInMonthExpr(ms, me)})`,
        };
      });
    });
    roomNames.forEach((name, roomIdx) => {
      const colLetter = String.fromCharCode(71 + roomIdx);
      summary.getCell(`${colLetter}${monthTableStart}`).value = name;
    });

    summary.getColumn(5).hidden = true;
    summary.getColumn(6).hidden = true;
    roomNames.forEach((_, roomIdx) => {
      summary.getColumn(7 + roomIdx).hidden = true;
    });
  }

  summary.getRow(roomTableStart).font = { bold: true };
  summary.getRow(sourceTableStart).font = { bold: true };
  summary.getRow(monthTableStart).font = { bold: true };
  summary.getColumn(2).alignment = { horizontal: 'right' };
  summary.getColumn(3).alignment = { horizontal: 'right' };
  const summaryWidths = [
    Math.max('Квартира'.length, 'Источник'.length, 'Месяц'.length, 14) + 4,
    'Кол-во бронирований'.length + 4,
    'Всего ночей'.length + 4,
  ];
  summary.columns.forEach((col, i) => {
    col.width = summaryWidths[i] ?? 14;
  });

  const buffer = await workbook.xlsx.writeBuffer();
  if (hasMonths) {
    const zip = await JSZip.loadAsync(buffer as ArrayBuffer);
    await injectChart(zip, {
      monthTableStart,
      monthCount: monthList.length,
      roomNames,
    });
    const out = await zip.generateAsync({ type: 'uint8array' });
    return out;
  }
  return new Uint8Array(buffer as ArrayBuffer);
}

// ExcelJS cannot create charts, so a native Excel chart is injected into the
// xlsx package by hand: a drawing anchored on the summary sheet referencing a
// stacked bar chart whose series read the hidden per-room matrix on «Сводка».
async function injectChart(
  zip: JSZip,
  ctx: { monthTableStart: number; monthCount: number; roomNames: string[] }
) {
  const summaryPath = 'xl/worksheets/sheet2.xml';
  const summaryXmlFile = zip.file(summaryPath);
  if (!summaryXmlFile) return;
  let summaryXml = await summaryXmlFile.async('string');

  zip.file('xl/charts/chart1.xml', buildChartXml(ctx));
  zip.file('xl/drawings/drawing1.xml', buildDrawingXml(ctx.monthCount));
  zip.file('xl/drawings/_rels/drawing1.xml.rels', buildDrawingRelsXml());

  const drawingTag = '<drawing r:id="rIdDraw1"/>';
  if (!summaryXml.includes('<drawing ')) {
    const tablePartsIdx = summaryXml.indexOf('<tableParts');
    if (tablePartsIdx !== -1) {
      summaryXml = summaryXml.slice(0, tablePartsIdx) + drawingTag + summaryXml.slice(tablePartsIdx);
    } else {
      summaryXml = summaryXml.replace('</worksheet>', `${drawingTag}</worksheet>`);
    }
    zip.file(summaryPath, summaryXml);
  }

  const sheetRelsPath = 'xl/worksheets/_rels/sheet2.xml.rels';
  const drawingRel = '<Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>';
  const existingRels = zip.file(sheetRelsPath);
  if (existingRels) {
    const rels = await existingRels.async('string');
    zip.file(sheetRelsPath, rels.replace('</Relationships>', `${drawingRel}</Relationships>`));
  } else {
    zip.file(sheetRelsPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drawingRel}</Relationships>`);
  }

  const contentTypes = zip.file('[Content_Types].xml');
  if (contentTypes) {
    let ct = await contentTypes.async('string');
    const overrides = [
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    ].filter((o) => !ct.includes(o));
    if (overrides.length > 0) {
      ct = ct.replace('</Types>', `${overrides.join('')}</Types>`);
      zip.file('[Content_Types].xml', ct);
    }
  }
}

function buildDrawingXml(monthCount: number): string {
  const endRow = Math.max(22, monthCount + 6);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:twoCellAnchor editAs="oneCell">
<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
<xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${endRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:graphicFrame macro="">
<xdr:nvGraphicFramePr>
<xdr:cNvPr id="2" name="Ночей по месяцам и квартирам"/>
<xdr:cNvGraphicFramePr/>
</xdr:nvGraphicFramePr>
<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
<a:graphic>
<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>
</a:graphicData>
</a:graphic>
</xdr:graphicFrame>
<xdr:clientData/>
</xdr:twoCellAnchor>
</xdr:wsDr>`;
}

function buildDrawingRelsXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`;
}

function buildChartXml(ctx: { monthTableStart: number; monthCount: number; roomNames: string[] }): string {
  const mStart = ctx.monthTableStart + 1;
  const mEnd = ctx.monthTableStart + ctx.monthCount;
  const catRef = `'${SUMMARY_SHEET}'!$A$${mStart}:$A$${mEnd}`;
  const colors = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '264478', '9E480E'];

  const series = ctx.roomNames
    .map((_, i) => {
      const colLetter = String.fromCharCode(71 + i);
      const color = colors[i % colors.length];
      return `<c:ser>
<c:idx val="${i}"/>
<c:order val="${i}"/>
<c:tx><c:strRef><c:f>${escapeXml(`'${SUMMARY_SHEET}'!$${colLetter}$${ctx.monthTableStart}`)}</c:f></c:strRef></c:tx>
<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>
<c:cat><c:strRef><c:f>${escapeXml(catRef)}</c:f></c:strRef></c:cat>
<c:val><c:numRef><c:f>${escapeXml(`'${SUMMARY_SHEET}'!$${colLetter}$${mStart}:$${colLetter}$${mEnd}`)}</c:f></c:numRef></c:val>
</c:ser>`;
    })
    .join('\n');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<c:chart>
<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Ночей по месяцам и квартирам</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>
<c:autoTitleDeleted val="0"/>
<c:plotArea>
<c:layout/>
<c:barChart>
<c:barDir val="col"/>
<c:grouping val="stacked"/>
<c:varyColors val="0"/>
${series}
<c:gapWidth val="60"/>
<c:overlap val="100"/>
<c:axId val="111111111"/>
<c:axId val="222222222"/>
</c:barChart>
<c:catAx>
<c:axId val="111111111"/>
<c:scaling><c:orientation val="minMax"/></c:scaling>
<c:delete val="0"/>
<c:axPos val="b"/>
<c:crossAx val="222222222"/>
</c:catAx>
<c:valAx>
<c:axId val="222222222"/>
<c:scaling><c:orientation val="minMax"/></c:scaling>
<c:delete val="0"/>
<c:axPos val="l"/>
<c:majorGridlines/>
<c:crossAx val="111111111"/>
</c:valAx>
</c:plotArea>
<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>
<c:plotVisOnly val="1"/>
<c:dispBlanksAs val="gap"/>
</c:chart>
</c:chartSpace>`;
}
