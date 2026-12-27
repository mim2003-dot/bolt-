import ExcelJS from 'exceljs';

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
const MONTH_RE = /^\d{4}-\d{2}$/;

const MONTH_NAMES = ['янв', 'фев', 'мар', 'апр', 'май', 'июн', 'июл', 'авг', 'сен', 'окт', 'ноя', 'дек'];

const HEADERS = ['Квартира', 'Гость', 'Заезд', 'Выезд', 'Ночей', 'Источник', 'Примечание'];

function monthLabel(month: string): string {
  const m = Number(month.slice(5, 7));
  return `${MONTH_NAMES[m - 1] ?? month.slice(5, 7)} ${month.slice(0, 4)}`;
}

export async function buildReportWorkbook(
  rows: ReportRow[],
  rooms: RoomInfo[],
  months: string[]
): Promise<Uint8Array> {
  const workbook = new ExcelJS.Workbook();
  workbook.calcProperties.fullCalcOnLoad = true;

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
      new Date(`${r.start}T00:00:00Z`),
      new Date(`${r.end}T00:00:00Z`),
      r.nights,
      r.source,
      r.note || '',
    ]),
  });
  detail.getColumn(3).numFmt = 'yyyy-mm-dd';
  detail.getColumn(4).numFmt = 'yyyy-mm-dd';
  detail.getColumn(5).alignment = { horizontal: 'right' };
  detail.getColumn(5).numFmt = '0';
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

  const summary = workbook.addWorksheet('Сводка');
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
  if (monthList.length > 0 && rows.length > 0) {
    const lastDetailRow = 1 + rows.length;
    const dateCol = (letter: string) => `'Детализация'!$${letter}$2:$${letter}$${lastDetailRow}`;

    // Nights of a booking row inside month [ms, me): MIN(end, me) - MAX(start, ms),
    // where ms lives in hidden column E and me (EDATE) in hidden column F.
    const startDates = `INT(${dateCol('C')})`;
    const endDates = `INT(${dateCol('D')})`;
    const nightsInMonthExpr = (ms: string, me: string) =>
      `((${endDates}<=${me})*${endDates}+(${endDates}>${me})*${me}-(${startDates}>=${ms})*${startDates}-(${startDates}<${ms})*${ms})`;
    const overlapExpr = (ms: string, me: string) => `(${endDates}>${ms})*(${startDates}<${me})`;

    const monthRows: (string | { formula: string })[][] = monthList.map((month, i) => {
      const row = monthTableStart + 1 + i;
      const ms = `$E${row}`;
      const me = `$F${row}`;
      return [
        monthLabel(month),
        { formula: `SUMPRODUCT(${overlapExpr(ms, me)})` },
        { formula: `ROUND(SUMPRODUCT(${overlapExpr(ms, me)}*${nightsInMonthExpr(ms, me)}),0)` },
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
    });
    summary.getColumn(5).hidden = true;
    summary.getColumn(6).hidden = true;
  }

  summary.getRow(roomTableStart).font = { bold: true };
  summary.getRow(sourceTableStart).font = { bold: true };
  summary.getRow(monthTableStart).font = { bold: true };
  summary.getColumn(2).alignment = { horizontal: 'right' };
  summary.getColumn(3).alignment = { horizontal: 'right' };
  summary.getColumn(3).numFmt = '0';
  const summaryWidths = [
    Math.max('Квартира'.length, 'Источник'.length, 'Месяц'.length, 14) + 4,
    'Кол-во бронирований'.length + 4,
    'Всего ночей'.length + 4,
  ];
  summary.columns.forEach((col, i) => {
    col.width = summaryWidths[i] ?? 14;
  });

  const buffer = await workbook.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}
