"use client";

import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { parseClockifyCsv, type TimeEntry } from "@/lib/clockify";
import {
  addDays, buildDays, defaultPeriod, formatIdDate, periodLabel, summarize, MONTHS_ID,
  STATUS_FILL, type DayStatus, type Holiday, type TimesheetFormat, type TimesheetMeta,
} from "@/lib/timesheet";
import { buildSheetSpec } from "@/lib/sheetSpec";
import { buildVlinkSheetSpec } from "@/lib/sheetSpecVlink";
import type { ImageData } from "@/lib/excel";
import StatusSelect from "./StatusSelect";
import VlinkSheet from "./VlinkSheet";

const STORAGE_KEY = "timesheet-generator:v1";
const VLINK_LOGO_URL = "/logo-adf.png";

const FORMATS: { id: TimesheetFormat; name: string; desc: string }[] = [
  { id: "adis", name: "ADIS", desc: "Portrait · Summary di atas · tanpa logo" },
  { id: "vlink", name: "Vlink", desc: "Landscape · Summary di bawah · logo ADF" },
];

const EMPTY_META: TimesheetMeta = {
  format: "adis",
  supervisor: "",
  fileNo: "38",
  vendor: "PT Vlink Indonesia",
  consultantName: "",
  role: "Full-Stack Developer",
  periodStart: "",
  periodEnd: "",
  preparedBy: "",
  reviewers: [""],
  acknowledgedBy: "",
  signDate: "",
};

const argbToCss = (argb?: string) => (argb ? `#${argb.slice(2)}` : undefined);

function readImage(file: File): Promise<ImageData> {
  return new Promise((resolve, reject) => {
    if (!/^image\/(png|jpe?g)$/.test(file.type)) return reject(new Error("Gunakan file PNG atau JPEG."));
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = String(reader.result);
      const img = new Image();
      img.onload = () => resolve({ dataUrl, width: img.naturalWidth, height: img.naturalHeight });
      img.onerror = () => reject(new Error("Gambar tidak bisa dibaca."));
      img.src = dataUrl;
    };
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
}

function DropZone(props: {
  accept: string;
  title: string;
  hint: string;
  onFile: (f: File) => void;
  compact?: boolean;
  children?: ReactNode;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [over, setOver] = useState(false);
  return (
    <div
      className={`dropzone ${over ? "over" : ""} ${props.compact ? "compact" : ""} ${props.children ? "filled" : ""}`}
      onClick={() => inputRef.current?.click()}
      onDragOver={(e) => {
        e.preventDefault();
        setOver(true);
      }}
      onDragLeave={() => setOver(false)}
      onDrop={(e) => {
        e.preventDefault();
        setOver(false);
        const f = e.dataTransfer.files?.[0];
        if (f) props.onFile(f);
      }}
    >
      <input
        ref={inputRef}
        type="file"
        accept={props.accept}
        hidden
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) props.onFile(f);
          e.target.value = "";
        }}
      />
      {props.children ?? (
        <>
          <span className="dz-icon">
            <Icon name="upload" />
          </span>
          <strong>{props.title}</strong>
          <span className="muted tiny">{props.hint}</span>
          <span className="link tiny">atau seret &amp; lepas file ke area ini</span>
        </>
      )}
    </div>
  );
}

const ICONS: Record<string, ReactNode> = {
  upload: (
    <>
      <path d="M12 15V4" />
      <path d="m7 9 5-5 5 5" />
      <path d="M4 15v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3" />
    </>
  ),
  check: <path d="m5 12 5 5 9-10" />,
  file: (
    <>
      <path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z" />
      <path d="M14 3v5h5" />
      <path d="M9 13h6M9 17h4" />
    </>
  ),
  pdf: (
    <>
      <path d="M6 9V3h12v6" />
      <rect x="4" y="9" width="16" height="8" rx="2" />
      <path d="M7 17v4h10v-4" />
    </>
  ),
  sheet: (
    <>
      <rect x="4" y="3" width="16" height="18" rx="2" />
      <path d="M4 9h16M4 15h16M10 3v18" />
    </>
  ),
  x: <path d="M6 6l12 12M18 6 6 18" />,
  plus: <path d="M12 5v14M5 12h14" />,
  calendar: (
    <>
      <rect x="4" y="5" width="16" height="16" rx="2" />
      <path d="M4 10h16M9 3v4M15 3v4" />
    </>
  ),
};

function Icon({ name, size = 18 }: { name: keyof typeof ICONS; size?: number }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={2}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {ICONS[name]}
    </svg>
  );
}

function CardHead(props: { step?: number; done?: boolean; title: string; sub?: string; action?: ReactNode }) {
  return (
    <div className="card-head">
      {props.step !== undefined && (
        <span className={`step-badge ${props.done ? "done" : ""}`}>
          {props.done ? <Icon name="check" size={14} /> : props.step}
        </span>
      )}
      <div className="grow">
        <h2>{props.title}</h2>
        {props.sub && <p className="muted small">{props.sub}</p>}
      </div>
      {props.action}
    </div>
  );
}

export default function TimesheetApp() {
  const [meta, setMeta] = useState<TimesheetMeta>(EMPTY_META);
  const [entries, setEntries] = useState<TimeEntry[]>([]);
  const [fileName, setFileName] = useState("");
  const [parseWarnings, setParseWarnings] = useState<string[]>([]);
  const [error, setError] = useState("");
  const [apiHolidays, setApiHolidays] = useState<Holiday[]>([]);
  const [manualHolidays, setManualHolidays] = useState<Holiday[]>([]);
  const [holidayStatus, setHolidayStatus] = useState<{ loading: boolean; source: string; error: string }>({
    loading: false, source: "", error: "",
  });
  const [overrides, setOverrides] = useState<Record<string, DayStatus>>({});
  const [signature, setSignature] = useState<ImageData | null>(null);
  const [vlinkLogo, setVlinkLogo] = useState<ImageData | null>(null);

  // Logo tetap untuk format Vlink (public/logo-adf.png). Format ADIS tidak memakai logo.
  useEffect(() => {
    fetch(VLINK_LOGO_URL)
      .then((r) => (r.ok ? r.blob() : Promise.reject(new Error(`HTTP ${r.status}`))))
      .then((b) => readImage(new File([b], "logo-adf.png", { type: b.type || "image/png" })))
      .then(setVlinkLogo)
      .catch(() => setVlinkLogo(null));
  }, []);
  const [exporting, setExporting] = useState(false);
  const [newHoliday, setNewHoliday] = useState({ date: "", name: "" });

  // Load saved consultant/footer data (tanpa periode & gambar).
  useEffect(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const saved = JSON.parse(raw) as Partial<TimesheetMeta>;
        setMeta((m) => ({
          ...m,
          ...saved,
          fileNo: saved.fileNo || m.fileNo, // kosong → pakai default "38"
          periodStart: "",
          periodEnd: "",
          signDate: "",
        }));
      }
    } catch {
      /* ignore */
    }
  }, []);

  const set = <K extends keyof TimesheetMeta>(k: K, v: TimesheetMeta[K]) => setMeta((m) => ({ ...m, [k]: v }));

  // Fetch holidays for every year the period touches.
  useEffect(() => {
    if (!meta.periodStart || !meta.periodEnd || meta.periodStart > meta.periodEnd) return;
    const y1 = Number(meta.periodStart.slice(0, 4));
    const y2 = Number(meta.periodEnd.slice(0, 4));
    const years = Array.from({ length: Math.min(y2 - y1 + 1, 3) }, (_, i) => y1 + i);
    let cancelled = false;
    setHolidayStatus({ loading: true, source: "", error: "" });
    Promise.all(
      years.map((y) =>
        fetch(`/api/holidays?year=${y}`).then(async (r) => {
          const j = await r.json();
          if (!r.ok) throw new Error(j.error ?? `HTTP ${r.status}`);
          return j as { source: string; holidays: Holiday[] };
        })
      )
    )
      .then((res) => {
        if (cancelled) return;
        setApiHolidays(res.flatMap((r) => r.holidays));
        setHolidayStatus({ loading: false, source: Array.from(new Set(res.map((r) => r.source))).join(", "), error: "" });
      })
      .catch((e: Error) => {
        if (cancelled) return;
        setApiHolidays([]);
        setHolidayStatus({ loading: false, source: "", error: e.message });
      });
    return () => {
      cancelled = true;
    };
  }, [meta.periodStart, meta.periodEnd]);

  const onCsv = useCallback(async (file: File) => {
    setError("");
    try {
      const text = await file.text();
      const res = parseClockifyCsv(text);
      if (!res.entries.length) throw new Error("Tidak ada time entry yang bisa dibaca dari file ini.");
      setEntries(res.entries);
      setParseWarnings(res.warnings);
      setFileName(file.name);
      setOverrides({});
      const p = defaultPeriod(res.entries);
      if (p) setMeta((m) => ({ ...m, periodStart: p.start, periodEnd: p.end, signDate: addDays(p.end, 1) }));
    } catch (e) {
      setError((e as Error).message);
    }
  }, []);

  const holidays = useMemo(() => [...apiHolidays, ...manualHolidays], [apiHolidays, manualHolidays]);
  const holidaysInPeriod = useMemo(
    () => holidays.filter((h) => h.date >= meta.periodStart && h.date <= meta.periodEnd),
    [holidays, meta.periodStart, meta.periodEnd]
  );

  const days = useMemo(
    () =>
      entries.length && meta.periodStart && meta.periodEnd
        ? buildDays(entries, meta.periodStart, meta.periodEnd, holidays, { overrides, hideShortSec: 0 })
        : [],
    [entries, meta.periodStart, meta.periodEnd, holidays, overrides]
  );
  const summary = useMemo(() => summarize(days), [days]);

  const outside = useMemo(
    () => entries.filter((e) => e.date < meta.periodStart || e.date > meta.periodEnd).length,
    [entries, meta.periodStart, meta.periodEnd]
  );
  const needsReview = days.filter((d) => !d.isWeekend && !d.holiday && d.entries.length === 0);
  const workedOnOff = days.filter((d) => d.entries.length && (d.isWeekend || d.holiday));

  const requiredMissing = [
    !meta.consultantName && "Consultant name",
    !meta.vendor && "Vendor name",
    !meta.periodStart && "Period start",
    !meta.periodEnd && "Period end",
  ].filter(Boolean) as string[];
  const ready = entries.length > 0 && requiredMissing.length === 0 && !holidayStatus.loading;

  const monthYear = meta.periodStart ? formatIdDate(meta.periodStart).split(" ").slice(1).join(" ") : "";
  const isVlink = meta.format === "vlink";
  const logo = isVlink ? vlinkLogo : null;
  const fileBase = isVlink
    ? // "38. Format Adis Dimension Footwear Timesheet Nov 2026 - Citra Febriawirti"
      `${meta.fileNo.trim() ? `${meta.fileNo.trim()}. ` : ""}Format Adis Dimension Footwear Timesheet ${
        meta.periodStart
          ? `${MONTHS_ID[Number(meta.periodStart.slice(5, 7)) - 1].slice(0, 3)} ${meta.periodStart.slice(0, 4)}`
          : ""
      } - ${meta.consultantName || "Consultant"}`.replace(/\s+/g, " ")
    : `Timesheet Report - ${meta.consultantName || "Consultant"} - ${
        meta.vendor.replace(/^PT\.?\s*/i, "").split(" ")[0] || "Vendor"
      } - ${monthYear}`.trim();

  const persist = () => {
    try {
      const { periodStart, periodEnd, signDate, ...rest } = meta;
      void periodStart; void periodEnd; void signDate;
      localStorage.setItem(STORAGE_KEY, JSON.stringify(rest));
    } catch {
      /* ignore */
    }
  };

  const exportExcel = async () => {
    if (!ready) return;
    setExporting(true);
    setError("");
    try {
      const { generateXlsx } = await import("@/lib/excel");
      const cleanMeta = { ...meta, reviewers: meta.reviewers.filter((r) => r.trim()) };
      const build = isVlink ? buildVlinkSheetSpec : buildSheetSpec;
      const spec = build(cleanMeta, days, summary, { hasLogo: !!logo, hasSignature: !!signature });
      const blob = await generateXlsx(spec, {
        ...(logo ? { logo } : {}),
        ...(signature ? { signature } : {}),
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${fileBase}.xlsx`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(url), 2000);
      persist();
    } catch (e) {
      setError(`Gagal membuat Excel: ${(e as Error).message}`);
    } finally {
      setExporting(false);
    }
  };

  const exportPdf = () => {
    if (!ready) return;
    const prev = document.title;
    document.title = fileBase;
    persist();
    window.print();
    document.title = prev;
  };

  const reviewers = meta.reviewers.filter((r) => r.trim());

  const steps = [
    { label: "Upload CSV", done: entries.length > 0 },
    { label: "Data consultant", done: !!(meta.vendor && meta.consultantName && meta.periodStart && meta.periodEnd) },
    { label: "Footer", done: !!(meta.preparedBy && meta.acknowledgedBy) },
    { label: "Export", done: ready },
  ];
  const checklist = [
    { label: "File CSV Clockify", done: entries.length > 0 },
    { label: "Vendor name", done: !!meta.vendor },
    { label: "Consultant name", done: !!meta.consultantName },
    { label: "Period start & end", done: !!(meta.periodStart && meta.periodEnd) },
  ];

  return (
    <main className="page">
      <header className="topbar no-print">
        <div className="brand">
          <span className="brand-mark">
            <Icon name="sheet" size={20} />
          </span>
          <div>
            <strong>Timesheet Generator</strong>
            <span className="muted tiny">Clockify → Excel &amp; PDF</span>
          </div>
        </div>
        <div className="topbar-actions">
          <span className={`status-chip ${ready ? "ok" : ""}`}>
            <span className="dot" />
            {ready ? "Siap di-export" : holidayStatus.loading ? "Memuat libur…" : "Belum lengkap"}
          </span>
          <button className="btn outline" disabled={!ready} onClick={exportPdf}>
            <Icon name="pdf" size={16} /> Export PDF
          </button>
          <button className="btn primary" disabled={!ready || exporting} onClick={exportExcel}>
            <Icon name="sheet" size={16} /> {exporting ? "Membuat..." : "Export Excel"}
          </button>
        </div>
      </header>

      <section className="hero no-print">
        <div>
          <span className="pill">TIMESHEET GENERATOR</span>
          <h1>Convert raw Clockify ke format timesheet Excel</h1>
          <p className="muted">
            Upload CSV Clockify, isi data consultant, lalu sistem otomatis mendeteksi hari libur nasional Indonesia,
            libur Sabtu/Minggu, dan menandai hari kerja kosong sebagai cuti.
          </p>
        </div>
        <ol className="stepper">
          {steps.map((s, i) => (
            <li key={s.label} className={s.done ? "done" : ""}>
              <span className="step-badge">{s.done ? <Icon name="check" size={14} /> : i + 1}</span>
              {s.label}
            </li>
          ))}
        </ol>
      </section>

      {error && (
        <div className="alert error no-print">
          <span>{error}</span>
          <button className="icon-btn" onClick={() => setError("")} aria-label="Tutup">
            <Icon name="x" size={16} />
          </button>
        </div>
      )}

      <div className="layout">
        {/* ------------------------------ Left: form ------------------------------ */}
        <aside className="col-left no-print">
          <section className="card">
            <CardHead title="Format timesheet" sub="Cara input sama, hanya tampilan Excel/PDF yang berbeda." />
            <div className="format-picker" role="radiogroup">
              {FORMATS.map((f) => (
                <button
                  key={f.id}
                  role="radio"
                  aria-checked={meta.format === f.id}
                  className={`format-option ${meta.format === f.id ? "active" : ""}`}
                  onClick={() => set("format", f.id)}
                >
                  <span className="radio-dot" />
                  <span className="grow">
                    <strong>{f.name}</strong>
                    <span className="muted tiny">{f.desc}</span>
                  </span>
                </button>
              ))}
            </div>
          </section>

          <section className="card">
            <CardHead
              step={1}
              done={steps[0].done}
              title="Raw Clockify"
              sub="Reports → Detailed → Export CSV. Dibaca: tanggal, jam mulai/selesai, description & project."
            />
            <DropZone
              accept=".csv,text/csv"
              title="Klik atau seret file CSV Clockify"
              hint="Start/End atau Start Date, Start Time, End Date, End Time, Description, Task, Project."
              onFile={onCsv}
            >
              {fileName ? (
                <div className="file-chip">
                  <span className="file-icon">
                    <Icon name="file" />
                  </span>
                  <div className="grow">
                    <strong>{fileName}</strong>
                    <span className="muted tiny">{entries.length} entry terbaca · klik untuk ganti file</span>
                  </div>
                </div>
              ) : undefined}
            </DropZone>
            <div className="grid2 stats">
              <div className="stat">
                <span>Total entry</span>
                <b>{entries.length}</b>
              </div>
              <div className="stat">
                <span>Libur nasional</span>
                <b>{holidayStatus.loading ? "…" : holidaysInPeriod.length}</b>
              </div>
            </div>
          </section>

          <section className="card">
            <CardHead step={2} done={steps[1].done} title="Data consultant" sub="Identitas yang tampil di header timesheet." />
            <label>
              Vendor name <span className="req">*</span>
            </label>
            <input value={meta.vendor} placeholder="PT ..." onChange={(e) => set("vendor", e.target.value)} />
            <label>
              Consultant name <span className="req">*</span>
            </label>
            <input
              placeholder="Nama lengkap"
              value={meta.consultantName}
              onChange={(e) => {
                const v = e.target.value;
                // Prepared by ikut otomatis, kecuali sudah diubah manual jadi nama lain.
                setMeta((m) => ({
                  ...m,
                  consultantName: v,
                  preparedBy: !m.preparedBy || m.preparedBy === m.consultantName ? v : m.preparedBy,
                }));
              }}
            />
            <label>Consultant role</label>
            <input value={meta.role} placeholder="mis. Full-Stack Developer" onChange={(e) => set("role", e.target.value)} />
            {isVlink && (
              <>
                <label>
                  Supervisor name <span className="muted tiny">· otomatis jadi Acknowledged by</span>
                </label>
                <input
                  placeholder="Nama supervisor"
                  value={meta.supervisor}
                  onChange={(e) => {
                    const v = e.target.value;
                    setMeta((m) => ({
                      ...m,
                      supervisor: v,
                      acknowledgedBy: !m.acknowledgedBy || m.acknowledgedBy === m.supervisor ? v : m.acknowledgedBy,
                    }));
                  }}
                />
                <label>
                  No. urut file <span className="muted tiny">· opsional, di depan nama file</span>
                </label>
                <input
                  inputMode="numeric"
                  placeholder="mis. 38"
                  value={meta.fileNo}
                  onChange={(e) => set("fileNo", e.target.value.replace(/[^\w-]/g, ""))}
                />
                <p className="muted tiny hint">
                  Nama file: <b>{fileBase}.xlsx</b>
                </p>
              </>
            )}
            <div className="grid2">
              <div>
                <label>
                  Period start <span className="req">*</span>
                </label>
                <input type="date" value={meta.periodStart} onChange={(e) => set("periodStart", e.target.value)} />
              </div>
              <div>
                <label>
                  Period end <span className="req">*</span>
                </label>
                <input
                  type="date"
                  value={meta.periodEnd}
                  onChange={(e) => {
                    set("periodEnd", e.target.value);
                    if (e.target.value) set("signDate", addDays(e.target.value, 1));
                  }}
                />
              </div>
            </div>
            <p className="muted tiny hint">Periode terisi otomatis dari tanggal pertama &amp; terakhir di CSV.</p>
          </section>

          <section className="card">
            <CardHead
              step={3}
              done={steps[2].done}
              title="Footer & tanda tangan"
              sub="Ditampilkan di paling bawah preview, PDF, dan Excel."
            />

            <label>
              Prepared by <span className="muted tiny">· otomatis dari consultant name</span>
            </label>
            <input value={meta.preparedBy} onChange={(e) => set("preparedBy", e.target.value)} />

            <div className="subcard">
              <strong className="small">Tanda tangan (Prepared by)</strong>
              <p className="muted tiny">PNG atau JPEG. Hanya dipakai di sesi ini; tidak disimpan di server/browser.</p>
              <DropZone
                compact
                accept="image/png,image/jpeg"
                title="Klik atau seret gambar tanda tangan"
                hint="PNG atau JPEG"
                onFile={(f) => readImage(f).then(setSignature).catch((e: Error) => setError(e.message))}
              >
                {signature ? (
                  <div className="sig-preview">
                    {/* eslint-disable-next-line @next/next/no-img-element */}
                    <img src={signature.dataUrl} alt="Tanda tangan" />
                    <button
                      className="btn ghost small"
                      onClick={(e) => {
                        e.stopPropagation();
                        setSignature(null);
                      }}
                    >
                      Hapus
                    </button>
                  </div>
                ) : undefined}
              </DropZone>
            </div>

            <label>
              Reviewed by <span className="muted tiny">· bisa lebih dari satu</span>
            </label>
            {meta.reviewers.map((r, i) => (
              <div className="inline" key={i}>
                <input
                  placeholder={`Reviewer ${i + 1}`}
                  value={r}
                  onChange={(e) => set("reviewers", meta.reviewers.map((x, j) => (j === i ? e.target.value : x)))}
                />
                <button
                  className="icon-btn"
                  aria-label="Hapus reviewer"
                  title="Hapus reviewer"
                  onClick={() => set("reviewers", meta.reviewers.filter((_, j) => j !== i))}
                  disabled={meta.reviewers.length === 1}
                >
                  <Icon name="x" size={16} />
                </button>
              </div>
            ))}
            <button className="add-btn" onClick={() => set("reviewers", [...meta.reviewers, ""])}>
              <Icon name="plus" size={14} /> Tambah reviewer
            </button>

            <div className="grid2">
              <div>
                <label>Acknowledged by</label>
                <input value={meta.acknowledgedBy} onChange={(e) => set("acknowledgedBy", e.target.value)} />
              </div>
              <div>
                <label>Tanggal tanda tangan</label>
                <input type="date" value={meta.signDate} onChange={(e) => set("signDate", e.target.value)} />
              </div>
            </div>
          </section>


          <p className="muted tiny save-note">
            Setelah export, data consultant &amp; footer disimpan di browser (tanpa periode &amp; gambar tanda tangan)
            supaya bisa dipakai lagi bulan depan.
          </p>
        </aside>

        {/* ------------------------------ Right: review + preview ------------------------------ */}
        <section className="col-right">
          {!entries.length || requiredMissing.length ? (
            <div className="card empty no-print">
              <span className="empty-icon">
                <Icon name="sheet" size={30} />
              </span>
              <h2>Preview belum tersedia</h2>
              <p className="muted small">
                Lengkapi item di bawah ini, lalu preview timesheet dan panel review akan muncul di sini.
              </p>
              <ul className="checklist">
                {checklist.map((c) => (
                  <li key={c.label} className={c.done ? "done" : ""}>
                    <span className="tick">{c.done && <Icon name="check" size={12} />}</span>
                    {c.label}
                  </li>
                ))}
              </ul>
            </div>
          ) : (
            <>
              <div className="kpis no-print">
                <div className="kpi">
                  <span>Present</span>
                  <b>{summary.present}</b>
                </div>
                <div className="kpi">
                  <span>Sakit</span>
                  <b>{summary.sakit}</b>
                </div>
                <div className="kpi">
                  <span>Izin / Cuti</span>
                  <b>{summary.izinCuti}</b>
                </div>
                <div className="kpi">
                  <span>Hari kerja</span>
                  <b>{summary.workingDays}</b>
                </div>
              </div>

              <div className="card no-print">
                <CardHead title="Review" sub={periodLabel(meta.periodStart, meta.periodEnd)} />

                <div className="review-grid">
                  <div>
                    <h3>Hari libur di periode ini</h3>
                    {holidayStatus.loading && <p className="muted small">Memuat data libur nasional…</p>}
                    {holidayStatus.error && (
                      <p className="warn small">
                        Gagal memuat API libur nasional ({holidayStatus.error}). Tambahkan libur secara manual di bawah.
                      </p>
                    )}
                    {!holidayStatus.loading && !holidaysInPeriod.length && !holidayStatus.error && (
                      <p className="muted small">Tidak ada libur nasional di periode ini.</p>
                    )}
                    <ul className="list">
                      {holidaysInPeriod.map((h) => (
                        <li key={h.date + h.name}>
                          <b>{h.date}</b> {h.name}
                          {h.isCutiBersama && <em> (cuti bersama)</em>}
                          {manualHolidays.includes(h) && (
                            <button
                              className="link-btn"
                              onClick={() => setManualHolidays((l) => l.filter((x) => x !== h))}
                            >
                              hapus
                            </button>
                          )}
                        </li>
                      ))}
                    </ul>
                    <div className="inline">
                      <input
                        type="date"
                        value={newHoliday.date}
                        onChange={(e) => setNewHoliday((n) => ({ ...n, date: e.target.value }))}
                      />
                      <input
                        placeholder="Nama libur"
                        value={newHoliday.name}
                        onChange={(e) => setNewHoliday((n) => ({ ...n, name: e.target.value }))}
                      />
                      <button
                        className="btn ghost"
                        disabled={!newHoliday.date || !newHoliday.name}
                        onClick={() => {
                          setManualHolidays((l) => [...l, { ...newHoliday, isCutiBersama: false }]);
                          setNewHoliday({ date: "", name: "" });
                        }}
                      >
                        Tambah
                      </button>
                    </div>
                    {holidayStatus.source && <p className="muted tiny">Sumber: {holidayStatus.source}</p>}
                  </div>

                  <div>
                    <h3>Hari kerja tanpa entry ({needsReview.length})</h3>
                    <p className="muted tiny">
                      Default: hari kosong sebelum entry terakhir = Cuti, setelahnya dikosongkan. Ubah statusnya di sini
                      atau langsung di kolom status preview.
                    </p>
                    <ul className="list">
                      {needsReview.map((d) => (
                        <li key={d.date} className="inline">
                          <span className="grow">{formatIdDate(d.date)}</span>
                          <StatusSelect
                            value={d.status}
                            onChange={(v) => setOverrides((o) => ({ ...o, [d.date]: v }))}
                          />
                        </li>
                      ))}
                    </ul>
                    {workedOnOff.length > 0 && (
                      <p className="muted tiny">
                        Ada entry di hari libur/weekend: {workedOnOff.map((d) => d.date.slice(8)).join(", ")} (ditandai
                        Present).
                      </p>
                    )}
                    {outside > 0 && <p className="warn small">{outside} entry di luar periode tidak ikut ditampilkan.</p>}
                    {parseWarnings.map((w) => (
                      <p key={w} className="warn small">
                        {w}
                      </p>
                    ))}
                  </div>
                </div>
              </div>

              {/* --------- Sheet preview (also what gets printed to PDF) --------- */}
              <div className="card sheet-wrap">
                {isVlink ? (
                  <VlinkSheet
                    meta={meta}
                    days={days}
                    summary={summary}
                    logo={logo}
                    signature={signature}
                    onStatus={(date, v) => setOverrides((o) => ({ ...o, [date]: v }))}
                  />
                ) : (
                <div className="sheet">
                  <div className="sheet-title">
                    <div className="logo-slot">
                      {/* eslint-disable-next-line @next/next/no-img-element */}
                      {logo && <img src={logo.dataUrl} alt="Logo" />}
                    </div>
                    <h1>TIMESHEET</h1>
                    <div className="logo-slot" />
                  </div>

                  <div className="sheet-head">
                    <table className="summary">
                      <tbody>
                        <tr>
                          <td colSpan={2}>Summary</td>
                        </tr>
                        <tr><td>Present</td><td>: {summary.present || "-"}</td></tr>
                        <tr><td>Sakit</td><td>: {summary.sakit || "-"}</td></tr>
                        <tr><td>Izin/Cuti</td><td>: {summary.izinCuti || "-"}</td></tr>
                        <tr><td>Hari kerja kalender</td><td>: {summary.workingDays || "-"}</td></tr>
                      </tbody>
                    </table>
                    <table className="ident">
                      <tbody>
                        <tr><td>Name</td><td>: {meta.consultantName}</td></tr>
                        <tr><td>Role</td><td>: {meta.role}</td></tr>
                        <tr><td>Company</td><td>: {meta.vendor}</td></tr>
                        <tr><td>Period</td><td>: {periodLabel(meta.periodStart, meta.periodEnd)}</td></tr>
                      </tbody>
                    </table>
                  </div>

                  <table className="grid">
                    <colgroup>
                      <col style={{ width: "4%" }} />
                      <col style={{ width: "12%" }} />
                      <col style={{ width: "11%" }} />
                      <col style={{ width: "8%" }} />
                      <col style={{ width: "8%" }} />
                      <col style={{ width: "39%" }} />
                      <col style={{ width: "11%" }} />
                      <col style={{ width: "7%" }} />
                    </colgroup>
                    <thead>
                      <tr>
                        <th rowSpan={2}>No</th>
                        <th rowSpan={2}>Date</th>
                        <th rowSpan={2}>Daily Work Status</th>
                        <th colSpan={2}>Working Time</th>
                        <th rowSpan={2}>Daily Activity Description</th>
                        <th rowSpan={2}>Project</th>
                        <th rowSpan={2}>Remarks</th>
                      </tr>
                      <tr>
                        <th>Start Time</th>
                        <th>End Time</th>
                      </tr>
                    </thead>
                    <tbody>
                      {days.map((d) => {
                        const n = Math.max(1, d.entries.length);
                        const rows = d.entries.length ? d.entries : [null];
                        return rows.map((e, i) => (
                          <tr key={`${d.date}-${i}`} className={i === 0 ? "day-start" : ""}>
                            {i === 0 && (
                              <>
                                <td rowSpan={n} className="c">{d.no}</td>
                                <td rowSpan={n} className="c">{d.date}</td>
                                <td
                                  rowSpan={n}
                                  className="c status"
                                  style={{ background: argbToCss(STATUS_FILL[d.status]) }}
                                >
                                  <span className="print-only">{d.status}</span>
                                  <StatusSelect
                                    className="no-print"
                                    value={d.status}
                                    onChange={(v) => setOverrides((o) => ({ ...o, [d.date]: v }))}
                                  />
                                </td>
                              </>
                            )}
                            <td className="c">{e?.start}</td>
                            <td className="c">{e?.end}</td>
                            <td>{e?.description}</td>
                            <td className="c">{e?.project}</td>
                            {i === 0 && (
                              <td rowSpan={n} className="c small">
                                {d.remark}
                              </td>
                            )}
                          </tr>
                        ));
                      })}
                    </tbody>
                  </table>

                  <table className="footer">
                    <tbody>
                      <tr>
                        <td>Prepared By</td>
                        <td colSpan={Math.max(1, reviewers.length)}>Reviewed By</td>
                        <td>Acknowledged by</td>
                      </tr>
                      <tr>
                        <td>{meta.preparedBy}</td>
                        {(reviewers.length ? reviewers : [""]).map((r, i) => (
                          <td key={i}>{r}</td>
                        ))}
                        <td>{meta.acknowledgedBy}</td>
                      </tr>
                      <tr className="sig-row">
                        <td>
                          {/* eslint-disable-next-line @next/next/no-img-element */}
                          {signature && <img src={signature.dataUrl} alt="Tanda tangan" />}
                        </td>
                        {(reviewers.length ? reviewers : [""]).map((_, i) => (
                          <td key={i} />
                        ))}
                        <td />
                      </tr>
                      <tr>
                        <td className="l">Date: {meta.signDate && formatIdDate(meta.signDate)}</td>
                        {(reviewers.length ? reviewers : [""]).map((_, i) => (
                          <td key={i} className="l">
                            Date: {meta.signDate && formatIdDate(meta.signDate)}
                          </td>
                        ))}
                        <td className="l">Date: {meta.signDate && formatIdDate(meta.signDate)}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>
                )}
              </div>
            </>
          )}
        </section>
      </div>
    </main>
  );
}
