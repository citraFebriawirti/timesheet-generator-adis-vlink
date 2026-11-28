import { NextResponse } from "next/server";

/**
 * GET /api/holidays?year=2026
 * Mengambil hari libur nasional + cuti bersama Indonesia dari beberapa API publik
 * (dicoba berurutan; kalau satu down, pakai berikutnya). Hasil di-cache 1 hari di Vercel.
 */

export const revalidate = 86400;

interface Holiday {
  date: string;
  name: string;
  isCutiBersama: boolean;
}

function normDate(raw: unknown): string | null {
  if (typeof raw !== "string") return null;
  const m = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (!m) return null;
  return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
}

const isCuti = (name: string) => /cuti\s*bersama/i.test(name);

type Source = { name: string; url: (y: number) => string; map: (row: Record<string, unknown>) => Holiday | null };

const SOURCES: Source[] = [
  {
    // https://api-hari-libur.pages.dev — [{ name, date, is_national_holiday }]
    name: "api-hari-libur",
    url: (y) => `https://api-hari-libur.pages.dev/api?year=${y}`,
    map: (r) => {
      const date = normDate(r.date);
      const name = String(r.name ?? "");
      if (!date || !name) return null;
      return { date, name, isCutiBersama: r.is_national_holiday === false || isCuti(name) };
    },
  },
  {
    // https://dayoffapi.vercel.app — [{ tanggal, keterangan, is_cuti }]
    name: "dayoffapi",
    url: (y) => `https://dayoffapi.vercel.app/api?year=${y}`,
    map: (r) => {
      const date = normDate(r.tanggal);
      const name = String(r.keterangan ?? "");
      if (!date || !name) return null;
      return { date, name, isCutiBersama: r.is_cuti === true || isCuti(name) };
    },
  },
  {
    // Nager.Date — [{ date, localName, name }] (tanpa cuti bersama)
    name: "nager.date",
    url: (y) => `https://date.nager.at/api/v3/PublicHolidays/${y}/ID`,
    map: (r) => {
      const date = normDate(r.date);
      const name = String(r.localName ?? r.name ?? "");
      if (!date || !name) return null;
      return { date, name, isCutiBersama: false };
    },
  },
];

export async function GET(req: Request) {
  const year = Number(new URL(req.url).searchParams.get("year"));
  if (!Number.isInteger(year) || year < 2000 || year > 2100) {
    return NextResponse.json({ error: "Parameter year tidak valid" }, { status: 400 });
  }

  const errors: string[] = [];
  for (const src of SOURCES) {
    try {
      const res = await fetch(src.url(year), {
        next: { revalidate: 86400 },
        signal: AbortSignal.timeout(8000),
        headers: { Accept: "application/json" },
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      const list: unknown[] = Array.isArray(json) ? json : Array.isArray(json?.data) ? json.data : [];
      const holidays = list
        .map((r) => (r && typeof r === "object" ? src.map(r as Record<string, unknown>) : null))
        .filter((h): h is Holiday => !!h && h.date.startsWith(String(year)));
      if (!holidays.length) throw new Error("data kosong");
      holidays.sort((a, b) => a.date.localeCompare(b.date));
      return NextResponse.json({ year, source: src.name, holidays });
    } catch (e) {
      errors.push(`${src.name}: ${(e as Error).message}`);
    }
  }
  return NextResponse.json(
    { year, source: null, holidays: [], error: `Semua sumber gagal (${errors.join("; ")})` },
    { status: 502 }
  );
}
