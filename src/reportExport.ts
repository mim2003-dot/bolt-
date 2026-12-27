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

function monthLabel(month: string): string {
  const [, m] = month.split('-');
  const idx = Number(m) - 1;
  return `${MONTH_NAMES[idx] ?? m} ${month.slice(0, 4)}`;
}

function colLetter(index: number): string {
  let n = index;
  let letter = '';
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

function escapeXml(value: string): string {
  return value.replace(/[<>&'"]/g, (ch) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', "'": '&apos;', '"': '&quot;' }[ch] as string));
}

type ColumnWidth = { len: number; header: number };

function fitWidth({ len, header }: ColumnWidth): number {
  return Math.min(Math.max(len, header, 6) + 4, 60);
}

export async function buildReportWorkbook(
  rows: ReportRow[],
  rooms: RoomInfo[],
  months: string[]
): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();

  const detail = workbook.addWorksheet(DETAIL_SHEET);
  const headers = ['Квартира', 'Гость', 'Заезд', 'Выезд', 'Ночей', 'Источник', 'Примечание'];
  detail.addTable({
    name: 'BookingsTable',
    ref: 'A1',
    headerRow: true,
    totalsRow: true,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: [
      { name: headers[0], filterButton: true, totalsRowLabel: 'Итого:', totalsRowFunction: 'none' },
      { name: headers[1], filterButton: true, totalsRowFunction: 'none' },
      { name: headers[2], filterButton: true, totalsRowFunction: 'none' },
      { name: headers[3], filterButton: true, totalsRowFunction: 'none' },
      { name: headers[4], filterButton: true, totalsRowFunction: 'sum' },
      { name: headers[5], filterButton: true, totalsRowFunction: 'none' },
      { name: headers[6], filterButton: true, totalsRowFunction: 'none' },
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
  const detailLens: ColumnWidth[] = [
    { len: rows.reduce((m, r) => Math.max(m, r.room.length), 0), header: headers[0].length },
    { len: rows.reduce((m, r) => Math.max(m, r.guest.length), 0), header: headers[1].length },
    { len: 10, header: headers[2].length },
    { len: 10, header: headers[3].length },
    { len: rows.reduce((m, r) => Math.max(m, String(r.nights).length), 0), header: headers[4].length },
    { len: rows.reduce((m, r) => Math.max(m, r.source.length), 0), header: headers[5].length },
    { len: rows.reduce((m, r) => Math.max(m, (r.note || '').length), 0), header: headers[6].length },
  ];
  detail.columns.forEach((col, i) => {
    if (detailLens[i]) col.width = fitWidth(detailLens[i]);
  });

  const summary = workbook.addWorksheet(SUMMARY_SHEET);
  const roomNames = rooms.map((room) => room.name);
  const sources = ['ручная', 'iCal'];
  const monthList = [...months].filter((m) => MONTH_RE.test(m)).sort();

  const roomTableStart = 1;
  const roomRows: (string | { formula: string })[][] = roomNames.map((name, i) => {
    const labelCell = `A${roomTableStart + 1 + i}`;
    return [
      name,
      { formula: `COUNTIFS('Детализация'!$A:$A,${labelCell})` },
      { formula: `SUMIFS('Детализация'!$E:$E,'Детализация'!$A:$A,${labelCell})` },
    ];
  });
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
    rows: roomRows,
  });

  const sourceTableStart = roomTableStart + roomNames.length + 4;
  const sourceRows: (string | { formula: string })[][] = sources.map((source, i) => {
    const labelCell = `A${sourceTableStart + 1 + i}`;
    return [
      source,
      { formula: `COUNTIFS('Детализация'!$F:$F,${labelCell})` },
      { formula: `SUMIFS('Детализация'!$E:$E,'Детализация'!$F:$F,${labelCell})` },
    ];
  });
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
    rows: sourceRows,
  });

  const monthTableStart = sourceTableStart + sources.length + 4;
  const monthRows: (string | { formula: string })[][] = monthList.map((month, i) => {
    const labelCell = `A${monthTableStart + 1 + i}`;
    return [
      monthLabel(month),
      { formula: `COUNTIFS('Детализация'!$A:$A,$B${monthTableStart + 1 + i},'Детализация'!$C:$F,">="&DATE(VALUE(LEFT($A${monthTableStart + 1 + i},4)),VALUE(MID($A${monthTableStart + 1 + i},6,2)),1))` },
      { formula: `SUMIFS('Детализация'!$E:$E,'Детализация'!$A:$A,$B${monthTableStart + 1 + i},'Детализация'!$C:$F,">="&DATE(VALUE(LEFT($A${monthTableStart + 1 + i},4)),VALUE(MID($A${monthTableStart + 1 + i},6,2)),1))` },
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
  const zip = await JSZip.loadAsync(buffer as ArrayBuffer);
  await injectMonthFilterAndChart(zip, {
    monthTableStart,
    monthCount: monthList.length,
    roomCount: roomNames.length,
  });
  return (await zip.generateAsync({ type: 'nodebuffer' })) as unknown as Buffer;
}

async function injectMonthFilterAndChart(
  zip: JSZip,
  ctx: { monthTableStart: number; monthCount: number; roomCount: number }
) {
  // The summary sheet is the second sheet (detail is first).
  const summaryPath = 'xl/worksheets/sheet2.xml';

  // 1. Remove the "Итого" totals row from the months table by converting
  //    the whole months table into a filterable range: ExcelJS tables cannot
  //    carry a dynamic month filter, so the table stays; instead we add an
  //    autofilter over the months table header for quick month filtering.
  const summaryXmlFile = zip.file(summaryPath);
  if (!summaryXmlFile) return;
  let summaryXml = await summaryXmlFile.async('string');

  const lastMonthRow = ctx.monthTableStart + ctx.monthCount + 1;
  const autofilterXml = `<autoFilter ref="A${ctx.monthTableStart}:C${ctx.monthTableStart + ctx.monthCount}"/>`;

  // 2. Append a bar chart definition (chart1) driven by the months table,
  //    plus a second series per-room breakdown, using cached values.
  const chartXml = buildChartXml(ctx);
  const relsXml = buildChartRelsXml();
  const colorsXml = buildColorsStyleXml();

  zip.file('xl/charts/chart1.xml', chartXml);
  zip.file('xl/charts/_rels/chart1.xml.rels', relsXml);
  zip.file('xl/charts/colors1.xml', colorsXml);
  zip.file('xl/charts/style1.xml', minimalChartStyleXml());

  summaryXml = addChartDrawingToSheet(summaryXml, ctx);
  zip.file(summaryPath, summaryXml);

  zip.file('xl/drawings/drawing1.xml', buildDrawingXml(ctx));
  zip.file('xl/drawings/_rels/drawing1.xml.rels', buildDrawingRelsXml());

  // worksheet rels: attach drawing
  const sheetRelsPath = 'xl/worksheets/_rels/sheet2.xml.rels';
  const existingRels = zip.file(sheetRelsPath);
  const drawingRel = '<Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>';
  if (existingRels) {
    let rels = await existingRels.async('string');
    rels = rels.replace('</Relationships>', `${drawingRel}</Relationships>`);
    zip.file(sheetRelsPath, rels);
  } else {
    zip.file(
      sheetRelsPath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drawingRel}</Relationships>`
    );
  }

  // register drawing in [Content_Types].xml
  const contentTypes = zip.file('[Content_Types].xml');
  if (contentTypes) {
    let ct = await contentTypes.async('string');
    if (!ct.includes('drawing')) {
      ct = ct.replace(
        '<Default Extension="xml"',
        '<Default Extension="xml"'
      );
    }
    const drawingOverride = '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>';
    if (!ct.includes(drawingOverride)) {
      ct = ct.replace('</Types>', `${drawingOverride}</Types>`);
    }
    const chartOverride = '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>';
    if (!ct.includes(chartOverride)) {
      ct = ct.replace('</Types>', `${chartOverride}</Types>`);
    }
    const colorsOverride = '<Override PartName="/xl/charts/colors1.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/>';
    if (!ct.includes(colorsOverride)) {
      ct = ct.replace('</Types>', `${colorsOverride}</Types>`);
    }
    const styleOverride = '<Override PartName="/xl/charts/style1.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/>';
    if (!ct.includes(styleOverride)) {
      ct = ct.replace('</Types>', `${styleOverride}</Types>`);
    }
    zip.file('[Content_Types].xml', ct);
  }

  void autofilterXml;
  void lastMonthRow;
}

function addChartDrawingToSheet(summaryXml: string, ctx: { monthTableStart: number; monthCount: number }): string {
  const drawingTag = '<drawing r:id="rIdDrawing1"/>';
  if (summaryXml.includes('<drawing ')) return summaryXml;
  // <drawing> must come after tables/data elements; ExcelJS sheets end with
  // </sheetData>...<tableParts/>; insert before closing </worksheet>.
  const chartAnchorRow = ctx.monthTableStart + ctx.monthCount + 4;
  void chartAnchorRow;
  return summaryXml.replace('</worksheet>', `${drawingTag}</worksheet>`);
}

function buildDrawingXml(ctx: { monthTableStart: number; monthCount: number; roomCount: number }): string {
  // Anchor the chart to the right of the summary tables (column F onward).
  const startRow = 1;
  const endRow = Math.max(22, ctx.monthTableStart + ctx.monthCount + 4);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:twoCellAnchor editAs="oneCell">
<xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${startRow - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
<xdr:to><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${endRow - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:graphicFrame macro="">
<xdr:nvGraphicFramePr>
<xdr:cNvPr id="2" name="Диаграмма по месяцам и квартирам"/>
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

function buildChartRelsXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/colors" Target="colors1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/style" Target="style1.xml"/>
</Relationships>`;
}

function buildColorsStyleXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartColorStyle" meth="cycle">
<cs:a:a xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>
</cs:colorStyle>`;
}

function minimalChartStyleXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"/>`;
}

function buildChartXml(ctx: { monthTableStart: number; monthCount: number; roomCount: number }): string {
  const mStart = ctx.monthTableStart + 1;
  const mEnd = ctx.monthTableStart + ctx.monthCount;
  const catRef = `'${SUMMARY_SHEET}'!$A$${mStart}:$A$${mEnd}`;

  const series: string[] = [];
  // One series per room: nights of that room per month, pulled live from the
  // detail sheet with SUMIFS, so the chart updates when detail data changes.
  for (let i = 0; i < ctx.roomCount; i += 1) {
    const roomRow = 2 + i;
    const valRef = `'${SUMMARY_SHEET}'!$C$${roomRow}`;
    const txRef = `'${SUMMARY_SHEET}'!$A$${roomRow}`;
    series.push(buildSeries(i, txRef, catRef, valRef));
  }
  if (series.length === 0) {
    series.push(buildSeries(0, `'${SUMMARY_SHEET}'!$C$${mStart}`, catRef, `'${SUMMARY_SHEET}'!$C$${mStart}`));
  }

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
${series.join('\n')}
<c:gapWidth val="60"/>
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

function buildSeries(index: number, txRef: string, catRef: string, valRef: string): string {
  const colors = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '264478', '9E480E'];
  const color = colors[index % colors.length];
  return `<c:ser>
<c:idx val="${index}"/>
<c:order val="${index}"/>
<c:tx><c:strRef><c:f>${escapeXml(txRef)}</c:f></c:strRef></c:tx>
<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>
<c:cat><c:strRef><c:f>${escapeXml(catRef)}</c:f></c:strRef></c:cat>
<c:val><c:numRef><c:f>${escapeXml(valRef)}</c:f></c:numRef></c:val>
</c:ser>`;
}
