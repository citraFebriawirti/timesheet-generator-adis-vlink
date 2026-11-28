/**
 * Builds a library-agnostic description of the timesheet worksheet
 * (cells, merges, styles, images). lib/excel.ts turns it into an .xlsx with ExcelJS.
 * Format ADIS (Summary di atas, kolom Daily Work Status). Format Vlink ada di lib/sheetSpecVlink.ts.
 */
import {
  DayRow, Summary, TimesheetMeta, STATUS_FILL, formatIdDate, periodLabel,
} from "./timesheet";

export interface CellStyle {
  bold?: boolean;
  size?: number;
  h?: "left" | "center" | "right";
  v?: "top" | "middle" | "bottom";
  wrap?: boolean;
  fill?: string; // ARGB
  border?: boolean;
  numFmt?: string;
}
export type CellValue = string | number | { date: string } | null;
export interface CellSpec { row: number; col: number; value: CellValue; style: CellStyle }
export interface MergeSpec { r1: number; c1: number; r2: number; c2: number }
export interface ImageSpec {
  key: "logo" | "signature";
  col: number;
  row: number;
  width: number;
  height: number;
  colOff?: number; // fraction of a column to shift right (default 0.15)
  rowOff?: number; // fraction of a row to shift down (default 0.05)
  colOffPx?: number; // exact pixel offset inside the column (overrides colOff)
}
export interface SheetSpec {
  colWidths: number[];
  rowHeights: Record<number, number>;
  cells: CellSpec[];
  merges: MergeSpec[];
  images: ImageSpec[];
  lastRow: number;
  sheetName?: string;
  orientation?: "portrait" | "landscape";
  margins?: { left: number; right: number; top: number; bottom: number; header: number; footer: number };
  freezeRows?: number; // rows 1..n stay visible when scrolling
}

// Column indexes (1-based)
const A = 1, B = 2, C = 3, D = 4, E = 5, F = 6, G = 7, H = 8, I = 9, J = 10, K = 11, L = 12;

export const COL_WIDTHS = [4.29, 19.86, 11.43, 10, 9.14, 13, 10, 17.14, 40, 11, 9.14, 12];

export function colLetter(c: number): string {
  let s = "";
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

/** Rough row height so wrapped text in merged cells is visible (Excel can't autofit merges). */
function estimateHeight(desc: string, project: string): number {
  const descChars = (COL_WIDTHS[H - 1] + COL_WIDTHS[I - 1]) * 1.05;
  const projChars = (COL_WIDTHS[J - 1] + COL_WIDTHS[K - 1]) * 1.05;
  const lines = Math.max(1, Math.ceil(desc.length / descChars), Math.ceil(project.length / projChars));
  return lines === 1 ? 17.25 : 15 * lines + 2;
}

export function buildSheetSpec(
  meta: TimesheetMeta,
  days: DayRow[],
  summary: Summary,
  opts: { hasLogo: boolean; hasSignature: boolean }
): SheetSpec {
  const cells: CellSpec[] = [];
  const merges: MergeSpec[] = [];
  const rowHeights: Record<number, number> = {};
  const images: ImageSpec[] = [];

  const range = (r1: number, c1: number, r2: number, c2: number, value: CellValue, style: CellStyle = {}) => {
    for (let r = r1; r <= r2; r++)
      for (let c = c1; c <= c2; c++)
        cells.push({ row: r, col: c, value: r === r1 && c === c1 ? value : null, style });
    if (r1 !== r2 || c1 !== c2) merges.push({ r1, c1, r2, c2 });
  };
  const cell = (r: number, c: number, value: CellValue, style: CellStyle = {}) => range(r, c, r, c, value, style);

  const box: CellStyle = { border: true, v: "middle" };
  const centerBox: CellStyle = { ...box, h: "center" };

  // ---- Title -------------------------------------------------------------
  rowHeights[1] = 39;
  range(1, A, 1, B, null);
  range(1, C, 1, H, "TIMESHEET", { bold: true, size: 30, h: "center", v: "middle" });
  range(1, I, 1, L, null);
  if (opts.hasLogo) images.push({ key: "logo", col: A, row: 1, width: 150, height: 50 });
  range(2, A, 2, L, null);

  // ---- Summary box + identity -------------------------------------------
  const dash = (n: number) => `: ${n === 0 ? "-" : n}`;
  range(3, A, 3, D, "Summary", box);
  const summaryRows: [string, string][] = [
    ["Present", dash(summary.present)],
    ["Sakit", dash(summary.sakit)],
    ["Izin/Cuti", dash(summary.izinCuti)],
    ["Hari kerja kalender", dash(summary.workingDays)],
  ];
  summaryRows.forEach(([label, val], i) => {
    range(4 + i, A, 4 + i, B, label, box);
    range(4 + i, C, 4 + i, D, val, { ...box, h: "left" });
  });
  const ident: [string, string][] = [
    ["Name", meta.consultantName],
    ["Role", meta.role],
    ["Company", meta.vendor],
    ["Period", meta.periodStart && meta.periodEnd ? periodLabel(meta.periodStart, meta.periodEnd) : ""],
  ];
  ident.forEach(([label, val], i) => {
    range(3 + i, E, 3 + i, F, null);
    cell(3 + i, G, label);
    range(3 + i, H, 3 + i, K, `: ${val}`);
  });
  range(7, E, 7, F, null);
  range(7, H, 7, L, null);

  // ---- Table header -------------------------------------------------------
  range(9, A, 10, A, "No", centerBox);
  range(9, B, 10, C, "Date", centerBox);
  range(9, D, 10, E, "Daily Work Status", centerBox);
  range(9, F, 9, G, "Working Time", centerBox);
  cell(10, F, "Start Time", centerBox);
  cell(10, G, "End Time", centerBox);
  range(9, H, 10, I, "Daily Activity Description", centerBox);
  range(9, J, 10, K, "Project", centerBox);
  range(9, L, 10, L, "Remarks", centerBox);

  // ---- Day blocks ---------------------------------------------------------
  let r = 11;
  for (const day of days) {
    const n = Math.max(1, day.entries.length);
    const r2 = r + n - 1;
    range(r, A, r2, A, day.no, centerBox);
    range(r, B, r2, C, { date: day.date }, { ...centerBox, numFmt: "yyyy-mm-dd" });
    range(r, D, r2, E, day.status || null, { ...centerBox, fill: STATUS_FILL[day.status] });
    range(r, L, r2, L, day.remark || null, { ...box, h: "center", wrap: true });

    if (day.entries.length) {
      day.entries.forEach((e, i) => {
        const rr = r + i;
        cell(rr, F, e.start, { ...centerBox, wrap: true });
        cell(rr, G, e.end, { ...centerBox, wrap: true });
        range(rr, H, rr, I, e.description, { ...box, h: "left", wrap: true });
        range(rr, J, rr, K, e.project || null, { ...centerBox, wrap: true });
        rowHeights[rr] = estimateHeight(e.description, e.project);
      });
    } else {
      cell(r, F, null, centerBox);
      cell(r, G, null, centerBox);
      range(r, H, r, I, null, box);
      range(r, J, r, K, null, centerBox);
    }
    r = r2 + 1;
  }
  const lastDataRow = r - 1;

  // ---- Footer / signatures -----------------------------------------------
  const f = lastDataRow + 5;
  const reviewers = meta.reviewers.filter((x) => x.trim());
  const revRanges: [number, number][] =
    reviewers.length <= 1 ? [[D, I]]
    : reviewers.length === 2 ? [[D, H], [I, I]]
    : reviewers.length === 3 ? [[D, F], [G, H], [I, I]]
    : reviewers.map((_, i) => {
        const span = 6 / reviewers.length;
        const c1 = D + Math.floor(i * span);
        const c2 = D + Math.floor((i + 1) * span) - 1;
        return [c1, Math.max(c1, c2)] as [number, number];
      });
  const signDate = meta.signDate ? `Date: ${formatIdDate(meta.signDate)}` : "Date:";

  range(f, A, f, C, "Prepared By", centerBox);
  range(f, D, f, I, "Reviewed By", centerBox);
  range(f, J, f, L, "Acknowledged by", centerBox);

  rowHeights[f + 2] = 60;
  const blocks: [number, number, string][] = [
    [A, C, meta.preparedBy],
    ...revRanges.map(([c1, c2], i) => [c1, c2, reviewers[i] ?? ""] as [number, number, string]),
    [J, L, meta.acknowledgedBy],
  ];
  for (const [c1, c2, name] of blocks) {
    range(f + 1, c1, f + 1, c2, name || null, centerBox);
    range(f + 2, c1, f + 2, c2, null, box);
    range(f + 3, c1, f + 3, c2, signDate, { ...box, h: "left" });
  }
  if (opts.hasSignature) images.push({ key: "signature", col: B, row: f + 2, width: 130, height: 74 });

  return { colWidths: COL_WIDTHS, rowHeights, cells, merges, images, lastRow: f + 3 };
}
