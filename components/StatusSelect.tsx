"use client";

import { STATUS_OPTIONS, type DayStatus } from "@/lib/timesheet";

export default function StatusSelect(props: { value: DayStatus; onChange: (v: DayStatus) => void; className?: string }) {
  return (
    <select
      className={`status-select ${props.className ?? ""}`}
      value={props.value}
      onChange={(e) => props.onChange(e.target.value as DayStatus)}
    >
      {STATUS_OPTIONS.map((s) => (
        <option key={s || "empty"} value={s}>
          {s || "— kosong —"}
        </option>
      ))}
    </select>
  );
}
