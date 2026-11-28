import { colLetter, type SheetSpec } from "./sheetSpec";

export interface ImageData {
  dataUrl: string; // data:image/png;base64,...
  width: number; // natural size, used to keep aspect ratio
  height: number;
}

const thin = { style: "thin" as const, color: { argb: "FF000000" } };

export async function generateXlsx(
  spec: SheetSpec,
  images: Partial<Record<"logo" | "signature", ImageData>>
): Promise<Blob> {
  const mod = await import("exceljs");
  const ExcelJS = (mod as unknown as { default?: typeof mod }).default ?? mod;

  const wb = new ExcelJS.Workbook();
  wb.creator = "Timesheet Generator";
  const ws = wb.addWorksheet(spec.sheetName ?? "Worksheet", {
    pageSetup: {
      paperSize: 9, // A4
      orientation: spec.orientation ?? "portrait",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: spec.margins ?? { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
    },
    views: [
      spec.freezeRows
        ? { state: "frozen", ySplit: spec.freezeRows, xSplit: 0, showGridLines: true }
        : { showGridLines: true },
    ],
  });

  spec.colWidths.forEach((w, i) => {
    ws.getColumn(i + 1).width = w;
  });
  for (const [r, h] of Object.entries(spec.rowHeights)) ws.getRow(Number(r)).height = h;

  for (const c of spec.cells) {
    const cell = ws.getCell(c.row, c.col);
    const v = c.value;
    if (v !== null) {
      if (typeof v === "object") {
        const [y, m, d] = v.date.split("-").map(Number);
        cell.value = new Date(Date.UTC(y, m - 1, d));
      } else cell.value = v;
    }
    const s = c.style;
    cell.font = { name: "Calibri", size: s.size ?? 11, bold: !!s.bold, color: { argb: "FF000000" } };
    if (s.h || s.v || s.wrap) {
      cell.alignment = { horizontal: s.h, vertical: s.v ?? "middle", wrapText: !!s.wrap };
    }
    if (s.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: s.fill } };
    if (s.border) cell.border = { top: thin, left: thin, bottom: thin, right: thin };
    if (s.numFmt) cell.numFmt = s.numFmt;
  }

  for (const m of spec.merges) ws.mergeCells(m.r1, m.c1, m.r2, m.c2);

  for (const img of spec.images) {
    const data = images[img.key];
    if (!data) continue;
    const match = data.dataUrl.match(/^data:image\/(png|jpe?g);base64,(.+)$/);
    if (!match) continue;
    const extension = match[1] === "png" ? "png" : "jpeg";
    const id = wb.addImage({ base64: match[2], extension });
    const scale = Math.min(img.width / (data.width || img.width), img.height / (data.height || img.height));
    ws.addImage(id, {
      tl: (img.colOffPx !== undefined
        ? {
            nativeCol: img.col - 1,
            nativeColOff: Math.round(img.colOffPx * 9525), // px → EMU
            nativeRow: img.row - 1,
            nativeRowOff: Math.round((img.rowOff ?? 0) * 20 * 9525),
          }
        : { col: img.col - 1 + (img.colOff ?? 0.15), row: img.row - 1 + (img.rowOff ?? 0.05) }) as never,
      ext: { width: Math.round((data.width || img.width) * scale), height: Math.round((data.height || img.height) * scale) },
      editAs: "oneCell",
    });
  }

  ws.pageSetup.printArea = `A1:${colLetter(spec.colWidths.length)}${spec.lastRow}`;

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
