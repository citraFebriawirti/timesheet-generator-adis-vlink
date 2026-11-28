import type { Metadata } from "next";
import type { ReactNode } from "react";
import "./globals.css";

export const metadata: Metadata = {
  title: "Timesheet Generator — Clockify ke Excel",
  description: "Convert CSV Clockify ke format timesheet Excel dengan deteksi hari libur nasional Indonesia.",
};

export default function RootLayout({ children }: { children: ReactNode }) {
  return (
    <html lang="id">
      <body>{children}</body>
    </html>
  );
}
