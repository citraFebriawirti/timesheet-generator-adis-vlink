"use client";

import type { ImageData } from "@/lib/excel";
import {
  formatIdDate, formatIdDateLong, type DayRow, type DayStatus, type Summary, type TimesheetMeta,
} from "@/lib/timesheet";
import {
  VLINK_COL_WIDTHS, VLINK_NOTES, vlinkDayLabel, vlinkPeriod, vlinkReviewerCols,
} from "@/lib/sheetSpecVlink";
import StatusSelect from "./StatusSelect";

const argbToCss = (argb?: string) => (argb ? `#${argb.slice(2)}` : undefined);
const totalWidth = VLINK_COL_WIDTHS.reduce((a, b) => a + b, 0);

/** HTML preview of the Vlink format (also what gets printed to PDF). */
export default function VlinkSheet(props: {
  meta: TimesheetMeta;
  days: DayRow[];
  summary: Summary;
  logo: ImageData | null;
  signature: ImageData | null;
  onStatus: (date: string, v: DayStatus) => void;
}) {
  const { meta, days, summary, logo, signature } = props;
  const reviewerCols = vlinkReviewerCols(meta.reviewers.filter((x) => x.trim()));
  const hasD = reviewerCols.some((c) => c.col === 4);
  const signDate = meta.signDate ? `Date : ${formatIdDate(meta.signDate)}` : "Date :";

  const cols = (
    <colgroup>
      {VLINK_COL_WIDTHS.map((w, i) => (
        <col key={i} style={{ width: `${(w / totalWidth) * 100}%` }} />
      ))}
    </colgroup>
  );

  return (
    <div className="sheet vsheet">
      <style>{`@media print { @page { size: A4 landscape; margin: 8mm; } }`}</style>

      <div className="v-title">
        {/* eslint-disable-next-line @next/next/no-img-element */}
        <div className="v-logo">{logo && <img src={logo.dataUrl} alt="Logo" />}</div>
        <h1>TIMESHEET</h1>
      </div>

      <div className="v-ident">
        <div>
          <div>Vendor Name: {meta.vendor}</div>
          <div>Consultant name: {meta.consultantName}</div>
          <div>Consultant role: {meta.role}</div>
        </div>
        <div>
          <div>Supervisor Name: {meta.supervisor}</div>
          <div>Period: {vlinkPeriod(meta.periodStart, meta.periodEnd)}</div>
        </div>
      </div>

      <table className="v-grid">
        {cols}
        <thead>
          <tr>
            <th>DATE</th>
            <th>Project name</th>
            <th>Task / Activity / Ticket no.</th>
            <th>START TIME</th>
            <th>END TIME</th>
            <th>REMARK</th>
          </tr>
        </thead>
        <tbody>
          {days.map((d) => {
            const label = formatIdDateLong(d.date);
            if (!d.entries.length) {
              const { text, fill } = vlinkDayLabel(d);
              return (
                <tr key={d.date}>
                  <td className="c b">{label}</td>
                  <td style={{ background: argbToCss(fill) }} />
                  <td colSpan={4} className="c b status" style={{ background: argbToCss(fill) }}>
                    <span className="print-only">{text}</span>
                    <span className="no-print v-status">
                      <span>{text || "—"}</span>
                      <StatusSelect value={d.status} onChange={(v) => props.onStatus(d.date, v)} />
                    </span>
                  </td>
                </tr>
              );
            }
            return d.entries.map((e, i) => (
              <tr key={`${d.date}-${i}`}>
                {i === 0 && (
                  <td rowSpan={d.entries.length} className="b">
                    {label}
                  </td>
                )}
                <td>{e.project}</td>
                <td>{e.description}</td>
                <td className="c">{e.start}</td>
                <td className="c">{e.end}</td>
                <td className="c">{i === 0 && (d.isWeekend || d.holiday) ? d.remark : ""}</td>
              </tr>
            ));
          })}
        </tbody>
      </table>

      <table className="v-box">
        <tbody>
          <tr>
            <td className="b">Summary</td>
          </tr>
          <tr>
            <td className="v-summary">
              Hadir : {summary.present}
              <br />
              Cuti : {summary.izinCuti}
              <br />
              Sakit : {summary.sakit}
              <br />
              Hari Kerja dalam kalender : {summary.workingDays}
            </td>
          </tr>
        </tbody>
      </table>
      <p className="v-notes">{VLINK_NOTES}</p>

      <table className="v-footer">
        {cols}
        <tbody>
          <tr>
            <td colSpan={3}>Prepared by</td>
            {hasD ? <td colSpan={2}>Reviewed by</td> : (
              <>
                <td className="blank" />
                <td>Reviewed by</td>
              </>
            )}
            <td>Acknowledged by</td>
          </tr>
          <tr>
            <td colSpan={3}>{meta.preparedBy}</td>
            {hasD ? <td>{reviewerCols[0].name}</td> : <td className="blank" />}
            <td>{reviewerCols[reviewerCols.length - 1].name}</td>
            <td>{meta.acknowledgedBy}</td>
          </tr>
          <tr className="sig-row">
            <td colSpan={3}>
              {/* eslint-disable-next-line @next/next/no-img-element */}
              {signature && <img src={signature.dataUrl} alt="Tanda tangan" />}
            </td>
            {hasD ? <td>Approved By Email</td> : <td className="blank" />}
            <td>Approved By Email</td>
            <td>Approved By Email</td>
          </tr>
          <tr>
            <td colSpan={3} className="l">
              {signDate}
            </td>
            {hasD ? <td className="l">Date :</td> : <td className="blank" />}
            <td className="l">Date :</td>
            <td className="l">Date :</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}
