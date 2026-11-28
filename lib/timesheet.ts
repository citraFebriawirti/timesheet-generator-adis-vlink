import type { TimeEntry } from "./clockify";

export interface Holiday {
  date: string; // YYYY-MM-DD
  name: string;
  isCutiBersama: boolean;
}

export type DayStatus = "Present" | "Day-off" | "Cuti" | "Izin" | "Sakit" | "";
export const STATUS_OPTIONS: DayStatus[] = ["Present", "Day-off", "Cuti", "Izin", "Sakit", ""];

export interface DayRow {
  no: number;
  date: string;
  isWeekend: boolean;
  holiday?: Holiday;
  entries: TimeEntry[];
  status: DayStatus;
  defaultStatus: DayStatus;
  remark: string;
}

export interface Summary {
  present: number;
  sakit: number;
  izinCuti: number;
  workingDays: number;
}

/** adis = format lama (Summary di atas, kolom status). vlink = format landscape 6 kolom. */
export type TimesheetFormat = "adis" | "vlink";

export interface TimesheetMeta {
  format: TimesheetFormat;
  supervisor: string; // dipakai format Vlink ("Supervisor Name")
  fileNo: string; // nomor urut di depan nama file Vlink, mis. "38"
  vendor: string;
  consultantName: string;
  role: string;
  periodStart: string;
  periodEnd: string;
  preparedBy: string;
  reviewers: string[];
  acknowledgedBy: string;
  signDate: string;
}

export const MONTHS_ID = [
  "Januari", "Februari", "Maret", "April", "Mei", "Juni",
  "Juli", "Agustus", "September", "Oktober", "November", "Desember",
];

const pad = (n: number) => String(n).padStart(2, "0");
export const isoOf = (d: Date) => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
export const parseIso = (s: string) => {
  const [y, m, d] = s.split("-").map(Number);
  return new Date(Date.UTC(y, m - 1, d));
};
export const addDays = (s: string, n: number) => {
  const d = parseIso(s);
  d.setUTCDate(d.getUTCDate() + n);
  return isoOf(d);
};

export function eachDate(start: string, end: string): string[] {
  const out: string[] = [];
  if (!start || !end || start > end) return out;
  for (let d = start; d <= end && out.length < 400; d = addDays(d, 1)) out.push(d);
  return out;
}

/** Default period = full calendar month of the earliest entry. */
export function defaultPeriod(entries: TimeEntry[]): { start: string; end: string } | null {
  if (!entries.length) return null;
  const first = parseIso(entries[0].date);
  const y = first.getUTCFullYear();
  const m = first.getUTCMonth();
  return { start: isoOf(new Date(Date.UTC(y, m, 1))), end: isoOf(new Date(Date.UTC(y, m + 1, 0))) };
}

export function formatIdDate(iso: string): string {
  const d = parseIso(iso);
  return `${d.getUTCDate()} ${MONTHS_ID[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
}

export const DAYS_ID = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];

/** "Senin, 2 November 2026" */
export function formatIdDateLong(iso: string): string {
  return `${DAYS_ID[parseIso(iso).getUTCDay()]}, ${formatIdDate(iso)}`;
}

export function periodLabel(start: string, end: string): string {
  const a = parseIso(start);
  const b = parseIso(end);
  if (a.getUTCFullYear() === b.getUTCFullYear() && a.getUTCMonth() === b.getUTCMonth()) {
    return `${a.getUTCDate()} - ${b.getUTCDate()} ${MONTHS_ID[b.getUTCMonth()]} ${b.getUTCFullYear()}`;
  }
  return `${formatIdDate(start)} - ${formatIdDate(end)}`;
}

export interface BuildOptions {
  overrides: Record<string, DayStatus>;
  hideShortSec: number; // drop entries shorter than this (0 = keep all)
}

export function buildDays(
  entries: TimeEntry[],
  periodStart: string,
  periodEnd: string,
  holidays: Holiday[],
  opts: BuildOptions
): DayRow[] {
  const byDate = new Map<string, TimeEntry[]>();
  for (const e of entries) {
    if (opts.hideShortSec && e.durationSec < opts.hideShortSec) continue;
    const list = byDate.get(e.date) ?? [];
    list.push(e);
    byDate.set(e.date, list);
  }
  const holidayMap = new Map<string, Holiday>();
  for (const h of holidays) {
    const prev = holidayMap.get(h.date);
    // Prefer the national holiday name over cuti bersama on the same date.
    if (!prev || (prev.isCutiBersama && !h.isCutiBersama)) holidayMap.set(h.date, h);
  }
  const lastEntryDate = entries.length ? entries[entries.length - 1].date : "";

  return eachDate(periodStart, periodEnd).map((date, i) => {
    const dow = parseIso(date).getUTCDay();
    const isWeekend = dow === 0 || dow === 6;
    const holiday = holidayMap.get(date);
    const dayEntries = byDate.get(date) ?? [];

    let defaultStatus: DayStatus;
    if (dayEntries.length) defaultStatus = "Present";
    else if (isWeekend || holiday) defaultStatus = "Day-off";
    else if (date <= lastEntryDate) defaultStatus = "Cuti";
    else defaultStatus = ""; // belum terjadi / belum ada data

    const remark = holiday
      ? holiday.isCutiBersama
        ? `Cuti Bersama: ${holiday.name}`
        : holiday.name
      : isWeekend
      ? "Weekend"
      : "";

    const status = date in opts.overrides ? opts.overrides[date] : defaultStatus;
    return { no: i + 1, date, isWeekend, holiday, entries: dayEntries, status, defaultStatus, remark };
  });
}

export function summarize(days: DayRow[]): Summary {
  let present = 0, sakit = 0, izinCuti = 0, workingDays = 0;
  for (const d of days) {
    if (d.status === "Present") present++;
    if (d.status === "Sakit") sakit++;
    if (d.status === "Izin" || d.status === "Cuti") izinCuti++;
    if (!d.isWeekend && !d.holiday) workingDays++;
  }
  return { present, sakit, izinCuti, workingDays };
}

export const STATUS_FILL: Record<string, string> = {
  Present: "FFCBFFEA",
  "Day-off": "FFF6DADA",
  Cuti: "FFFFF2CC",
  Izin: "FFFFF2CC",
  Sakit: "FFFCE4D6",
};
