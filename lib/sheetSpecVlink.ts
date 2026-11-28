/**
 * Format Vlink: landscape A4, 6 kolom (DATE | Project name | Task | START | END | REMARK),
 * tanggal panjang di-merge per hari, hari tanpa entry jadi satu baris berlabel (Weekend / libur / PRESENT / CUTI),
 * Summary + Notes + tanda tangan di bawah.
 * Mengikuti template "Format Adis Dimension Footwear Timesheet <bulan> - <nama>.xlsx".
 */
import {
  DayRow, Summary, TimesheetMeta, STATUS_FILL, formatIdDate, formatIdDateLong,
} from "./timesheet";
import type { CellSpec, CellStyle, CellValue, ImageSpec, MergeSpec, SheetSpec } from "./sheetSpec";

const A = 1, B = 2, C = 3, D = 4, E = 5, F = 6;

export const VLINK_COL_WIDTHS = [28, 20, 58, 12, 19.55, 20.66];
export const VLINK_HEADER_FILL = "FFF3F4F6";
export const VLINK_OFF_FILL = "FFFCA5A5";
export const VLINK_NOTES = "Notes: Mohon cantumkan tanggal weekend / hari libur di dalam timesheet";

export function vlinkPeriod(start: string, end: string): string {
  return start && end ? `${formatIdDate(start)} - ${formatIdDate(end)}` : "";
}

/** Label + warna untuk hari tanpa entry (dipakai juga oleh preview). */
export function vlinkDayLabel(day: DayRow): { text: string; fill?: string } {
  if (day.status === "Day-off") {
    if (day.holiday)
      return {
        text: day.holiday.isCutiBersama ? `Cuti Bersama: ${day.holiday.name}` : day.holiday.name,
        fill: VLINK_OFF_FILL,
      };
    return { text: day.isWeekend ? "Weekend" : "DAY-OFF", fill: VLINK_OFF_FILL };
  }
  if (day.status === "Present") return { text: "PRESENT" };
  if (day.status) return { text: day.status.toUpperCase(), fill: STATUS_FILL[day.status] };
  return { text: "" };
}

/** Kolom reviewer: 1 reviewer → E, 2 → D & E, lebih → digabung di E. */
export function vlinkReviewerCols(reviewers: string[]): { col: number; name: string }[] {
  if (reviewers.length >= 2) return [{ col: D, name: reviewers[0] }, { col: E, name: reviewers.slice(1).join(", ") }];
  return [{ col: E, name: reviewers[0] ?? "" }];
}

function estimateHeight(desc: string, project: string): number | undefined {
  const lines = Math.max(
    1,
    Math.ceil(desc.length / (VLINK_COL_WIDTHS[C - 1] * 1.1)),
    Math.ceil(project.length / (VLINK_COL_WIDTHS[B - 1] * 1.1))
  );
  return lines === 1 ? undefined : 14.4 * lines;
}

export function buildVlinkSheetSpec(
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
  const center: CellStyle = { ...box, h: "center" };
  const wrapLeft: CellStyle = { ...box, h: "left", wrap: true };
  const wrapCenter: CellStyle = { ...box, h: "center", wrap: true };

  // ---- Logo + title -------------------------------------------------------
  [1, 2, 3].forEach((r) => (rowHeights[r] = 18));
  range(1, C, 3, E, null);
  // Posisi sama dengan template: di kolom C, ±242px dari kiri (tengah area C:E), 72px tinggi.
  if (opts.hasLogo) images.push({ key: "logo", col: C, row: 1, width: 192, height: 72, colOffPx: 242, rowOff: 0 });
  rowHeights[4] = 22.05;
  range(4, C, 4, E, "TIMESHEET", { bold: true, size: 12, h: "center", v: "middle" });

  // ---- Identity -----------------------------------------------------------
  const small: CellStyle = { size: 10 };
  cell(5, A, `Vendor Name: ${meta.vendor}`, small);
  cell(5, E, `Supervisor Name: ${meta.supervisor}`, small);
  cell(6, A, `Consultant name: ${meta.consultantName}`, small);
  cell(6, E, `Period: ${vlinkPeriod(meta.periodStart, meta.periodEnd)}`, small);
  cell(7, A, `Consultant role: ${meta.role}`, small);

  // ---- Header -------------------------------------------------------------
  const HEADER_ROW = 9;
  rowHeights[HEADER_ROW] = 22.05;
  const head: CellStyle = { ...center, bold: true, size: 10, fill: VLINK_HEADER_FILL };
  ["DATE", "Project name", "Task / Activity / Ticket no.", "START TIME", "END TIME", "REMARK"].forEach((t, i) =>
    cell(HEADER_ROW, A + i, t, head)
  );

  // ---- Days ---------------------------------------------------------------
  let r = HEADER_ROW + 1;
  for (const day of days) {
    const dateLabel = formatIdDateLong(day.date);
    if (day.entries.length) {
      const r2 = r + day.entries.length - 1;
      range(r, A, r2, A, dateLabel, { ...wrapLeft, bold: true });
      day.entries.forEach((e, i) => {
        const rr = r + i;
        cell(rr, B, e.project || "", wrapLeft);
        cell(rr, C, e.description, wrapLeft);
        cell(rr, D, e.start, wrapCenter);
        cell(rr, E, e.end, wrapCenter);
        cell(rr, F, i === 0 && (day.isWeekend || day.holiday) ? day.remark : "", wrapCenter);
        const h = estimateHeight(e.description, e.project);
        if (h) rowHeights[rr] = h;
      });
      r = r2 + 1;
    } else {
      const { text, fill } = vlinkDayLabel(day);
      cell(r, A, dateLabel, { ...wrapCenter, bold: true });
      cell(r, B, null, { ...box, fill });
      range(r, C, r, F, text || null, { ...center, bold: true, fill });
      r++;
    }
  }
  const lastDataRow = r - 1;

  // ---- Summary + notes ----------------------------------------------------
  const s = lastDataRow + 3;
  range(s, A, s, F, "Summary", { border: true, bold: true });
  rowHeights[s + 1] = 58.05;
  range(
    s + 1, A, s + 1, F,
    `Hadir : ${summary.present}\nCuti : ${summary.izinCuti}\nSakit : ${summary.sakit}\nHari Kerja dalam kalender : ${summary.workingDays}`,
    { border: true, v: "top", wrap: true }
  );
  range(s + 2, A, s + 2, F, VLINK_NOTES, { bold: true });

  // ---- Signatures ---------------------------------------------------------
  const f = s + 5;
  const reviewerCols = vlinkReviewerCols(meta.reviewers.filter((x) => x.trim()));
  const signDate = meta.signDate ? `Date : ${formatIdDate(meta.signDate)}` : "Date :";

  range(f, A, f, C, "Prepared by", center);
  range(f + 1, A, f + 1, C, meta.preparedBy || null, center);
  rowHeights[f + 2] = 36;
  rowHeights[f + 3] = 36;
  range(f + 2, A, f + 3, C, null, wrapCenter);
  range(f + 4, A, f + 4, C, signDate, box);

  // Satu header "Reviewed by" yang di-merge di atas semua kolom reviewer.
  range(f, reviewerCols[0].col, f, reviewerCols[reviewerCols.length - 1].col, "Reviewed by", center);
  for (const { col, name } of reviewerCols) {
    cell(f + 1, col, name || null, center);
    range(f + 2, col, f + 3, col, "Approved By Email", wrapCenter);
    cell(f + 4, col, "Date :", box);
  }

  cell(f, F, "Acknowledged by", center);
  cell(f + 1, F, meta.acknowledgedBy || null, center);
  range(f + 2, F, f + 3, F, "Approved By Email", wrapCenter);
  cell(f + 4, F, "Date :", box);

  if (opts.hasSignature)
    images.push({ key: "signature", col: C, row: f + 2, width: 150, height: 90, colOff: 0.02, rowOff: 0.05 });

  return {
    colWidths: VLINK_COL_WIDTHS,
    rowHeights,
    cells,
    merges,
    images,
    lastRow: f + 4,
    sheetName: "Timesheet",
    orientation: "landscape",
    margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
    freezeRows: HEADER_ROW,
  };
}
