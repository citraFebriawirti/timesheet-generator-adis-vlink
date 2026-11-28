import { parseCsv } from "./csv";

export interface TimeEntry {
  date: string; // YYYY-MM-DD (start date)
  start: string; // HH:MM:SS
  end: string; // HH:MM:SS
  description: string;
  project: string;
  durationSec: number;
}

export interface ParseResult {
  entries: TimeEntry[];
  skipped: number;
  warnings: string[];
}

const norm = (s: string) => s.trim().toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();

function findCol(header: string[], ...names: string[]): number {
  const h = header.map(norm);
  for (const n of names) {
    const i = h.indexOf(norm(n));
    if (i >= 0) return i;
  }
  return -1;
}

type DateOrder = "ymd" | "dmy" | "mdy";

function splitDate(raw: string): [number, number, number] | null {
  const m = raw.trim().match(/^(\d{1,4})[-/.](\d{1,2})[-/.](\d{1,4})/);
  if (!m) return null;
  return [Number(m[1]), Number(m[2]), Number(m[3])];
}

/** Decide dd/mm vs mm/dd from the whole column (Clockify follows the user's locale). */
function detectOrder(samples: string[]): DateOrder {
  let dmy = 0;
  let mdy = 0;
  for (const s of samples) {
    const p = splitDate(s);
    if (!p) continue;
    if (p[0] > 31) return "ymd";
    if (p[0] > 12) dmy++;
    if (p[1] > 12) mdy++;
  }
  return mdy > dmy ? "mdy" : "dmy";
}

function toIsoDate(raw: string, order: DateOrder): string | null {
  const p = splitDate(raw);
  if (!p) return null;
  let y: number, m: number, d: number;
  if (p[0] > 31 || order === "ymd") [y, m, d] = p;
  else if (order === "mdy") [m, d, y] = p;
  else [d, m, y] = p;
  if (y < 100) y += 2000;
  if (m < 1 || m > 12 || d < 1 || d > 31) return null;
  return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
}

function toTime(raw: string): string | null {
  const m = raw.trim().match(/(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?\s*$/);
  if (!m) return null;
  let h = Number(m[1]);
  const ampm = m[4]?.toLowerCase();
  if (ampm === "pm" && h < 12) h += 12;
  if (ampm === "am" && h === 12) h = 0;
  return `${String(h).padStart(2, "0")}:${m[2]}:${m[3] ?? "00"}`;
}

export const timeToSec = (t: string) => {
  const [h, m, s] = t.split(":").map(Number);
  return h * 3600 + m * 60 + (s || 0);
};

export function parseClockifyCsv(text: string): ParseResult {
  const rows = parseCsv(text);
  if (rows.length < 2) throw new Error("File CSV kosong atau tidak memiliki data.");
  const header = rows[0];
  const body = rows.slice(1);

  const cDesc = findCol(header, "Description");
  const cTask = findCol(header, "Task");
  const cProject = findCol(header, "Project");
  const cStartDate = findCol(header, "Start Date");
  const cStartTime = findCol(header, "Start Time");
  const cEndDate = findCol(header, "End Date");
  const cEndTime = findCol(header, "End Time");
  const cStart = findCol(header, "Start");
  const cEnd = findCol(header, "End");

  const combined = cStartDate < 0 && cStart >= 0;
  if (!combined && (cStartDate < 0 || cStartTime < 0 || cEndTime < 0)) {
    throw new Error(
      "Kolom waktu tidak ditemukan. Pastikan CSV export Clockify memiliki kolom Start/End atau Start Date/Start Time/End Time."
    );
  }

  const dateCol = combined ? cStart : cStartDate;
  const order = detectOrder(body.map((r) => r[dateCol] ?? ""));
  const warnings: string[] = [];
  const entries: TimeEntry[] = [];
  let skipped = 0;

  for (const r of body) {
    const get = (i: number) => (i >= 0 ? (r[i] ?? "").trim() : "");
    const startRaw = combined ? get(cStart) : `${get(cStartDate)} ${get(cStartTime)}`;
    const endRaw = combined ? get(cEnd) : `${get(cEndDate) || get(cStartDate)} ${get(cEndTime)}`;

    const date = toIsoDate(startRaw, order);
    const start = toTime(startRaw);
    const end = toTime(endRaw);
    if (!date || !start || !end) {
      skipped++;
      continue;
    }
    const description = get(cDesc) || get(cTask) || "-";
    let dur = timeToSec(end) - timeToSec(start);
    if (dur < 0) dur += 86400;
    entries.push({ date, start, end, description, project: get(cProject), durationSec: dur });
  }

  if (skipped) warnings.push(`${skipped} baris dilewati karena format tanggal/jam tidak terbaca.`);
  entries.sort((a, b) => (a.date === b.date ? timeToSec(a.start) - timeToSec(b.start) : a.date < b.date ? -1 : 1));
  return { entries, skipped, warnings };
}
