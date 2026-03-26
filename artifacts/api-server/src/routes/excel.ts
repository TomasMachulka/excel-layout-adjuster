import { Router, type IRouter, type Request, type Response } from "express";
import multer from "multer";
import ExcelJS from "exceljs";
import { v4 as uuidv4 } from "uuid";

const router: IRouter = Router();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024 } });
const sessions = new Map<string, { buffer: Buffer }>();

// ─── Helpers ──────────────────────────────────────────────────────────────────

function detectType(values: string[]): "date" | "number" | "text" | "long_text" {
  const nonEmpty = values.filter((v) => v && v.trim() !== "");
  if (nonEmpty.length === 0) return "text";
  const datePatterns = [
    /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}:\d{2})?/,
    /^\d{2}[\/\-\.]\d{2}[\/\-\.]\d{4}/,
    /^[A-Z][a-z]{2}\s+\d{1,2},?\s+\d{4}/,
  ];
  if (nonEmpty.filter((v) => datePatterns.some((p) => p.test(v))).length / nonEmpty.length > 0.6) return "date";
  if (nonEmpty.filter((v) => !isNaN(Number(v.replace(/[,\s]/g, "")))).length / nonEmpty.length > 0.7) return "number";
  if (nonEmpty.filter((v) => v.length > 60).length / nonEmpty.length > 0.3) return "long_text";
  return "text";
}

function formatCellValue(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return "";
  if (val instanceof Date) return val.toISOString().split("T")[0];
  if (typeof val === "object" && "result" in (val as ExcelJS.CellFormulaValue))
    return String((val as ExcelJS.CellFormulaValue).result ?? "");
  if (typeof val === "object" && "richText" in (val as ExcelJS.CellRichTextValue))
    return (val as ExcelJS.CellRichTextValue).richText?.map((r) => r.text).join("") ?? "";
  if (typeof val === "object" && "error" in (val as ExcelJS.CellErrorValue)) return "";
  return String(val);
}

function applyDateFormat(value: string, format: string): string {
  if (!value || value.trim() === "") return value;
  const date = new Date(value);
  if (isNaN(date.getTime())) return value;
  const months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const dd = String(date.getDate()).padStart(2, "0");
  const mm = String(date.getMonth() + 1).padStart(2, "0");
  const mmm = months[date.getMonth()];
  const yyyy = String(date.getFullYear());
  switch (format) {
    case "DD-Mmm-YYYY": return `${dd}-${mmm}-${yyyy}`;
    case "DD/MM/YYYY":  return `${dd}/${mm}/${yyyy}`;
    case "MM/DD/YYYY":  return `${mm}/${dd}/${yyyy}`;
    case "YYYY-MM-DD":  return `${yyyy}-${mm}-${dd}`;
    default:            return `${dd}-${mmm}-${yyyy}`;
  }
}

function hexToArgb(hex: string): string {
  const h = hex.replace("#", "");
  return `FF${h.toUpperCase().padStart(6, "0")}`;
}

// ─── Row height calculation ───────────────────────────────────────────────────

const LINE_PTS  = 12.75; // Calibri 9pt: ~12.75pt per line
const HDR_H     = 16;    // fixed header row height
const MIN_DATA_H = 15;   // minimum data row height
const MAX_ROW_H  = 409;  // Excel maximum row height (points)
const CELL_PAD   = 3;    // top+bottom cell padding (points)

/**
 * Estimate the row height needed to show all text given each cell's column
 * width in characters. Takes the maximum across all cells in the row.
 * @param cells  array of { text, widthChars, wrap }
 */
function calcRowHeight(cells: Array<{ text: string; widthChars: number; wrap: boolean }>): number {
  let maxLines = 1;
  for (const { text, widthChars, wrap } of cells) {
    if (!text) continue;
    const paragraphs = text.split(/\r?\n/);
    let lines = 0;
    for (const p of paragraphs) {
      if (wrap && widthChars > 1) {
        lines += Math.max(1, Math.ceil(p.length / Math.max(1, widthChars - 1)));
      } else {
        lines += 1;
      }
    }
    maxLines = Math.max(maxLines, lines);
  }
  return Math.min(MAX_ROW_H, Math.max(MIN_DATA_H, Math.round(maxLines * LINE_PTS + CELL_PAD)));
}

// Border style objects
const THIN: Partial<ExcelJS.Border> = { style: "thin", color: { argb: "FFD1D5DB" } };
const PANEL: Partial<ExcelJS.Border> = { style: "medium", color: { argb: "FF1E3A5F" } };

function innerBorder(
  isFirstRowOfPanel: boolean,
  isLastRowOfPanel: boolean,
  isFirstCol: boolean,
  isLastCol: boolean
): Partial<ExcelJS.Borders> {
  return {
    top:    isFirstRowOfPanel ? PANEL : THIN,
    bottom: isLastRowOfPanel  ? PANEL : THIN,
    left:   isFirstCol        ? PANEL : THIN,
    right:  isLastCol         ? PANEL : THIN,
  };
}

// ─── Parse route ──────────────────────────────────────────────────────────────

router.post("/parse", upload.single("file"), async (req: Request, res: Response) => {
  try {
    if (!req.file) { res.status(400).json({ error: "No file uploaded" }); return; }
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(req.file.buffer);
    const worksheet = workbook.worksheets[0];
    if (!worksheet) { res.status(400).json({ error: "No worksheet found" }); return; }

    const headers: string[] = [];
    worksheet.getRow(1).eachCell({ includeEmpty: true }, (cell, col) => {
      headers[col - 1] = formatCellValue(cell) || `Column ${col}`;
    });

    const allRows: string[][] = [];
    worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      const rowData: string[] = [];
      row.eachCell({ includeEmpty: true }, (cell, col) => { rowData[col - 1] = formatCellValue(cell); });
      while (rowData.length < headers.length) rowData.push("");
      allRows.push(rowData);
    });

    const columns = headers.map((header, idx) => {
      const sampleValues = allRows.slice(0, 10).map((r) => r[idx] ?? "");
      return { key: String(idx), header, sampleValues, detectedType: detectType(sampleValues) };
    });

    const previewRows = allRows.slice(0, 5).map((row) => {
      const obj: Record<string, string> = {};
      headers.forEach((_, i) => { obj[String(i)] = row[i] ?? ""; });
      return obj;
    });

    const sessionId = uuidv4();
    sessions.set(sessionId, { buffer: req.file.buffer });
    if (sessions.size > 50) { const k = sessions.keys().next().value; if (k) sessions.delete(k); }

    res.json({ columns, totalRows: allRows.length, previewRows, sessionId });
  } catch (err) {
    console.error("Parse error:", err);
    res.status(400).json({ error: String(err) });
  }
});

// ─── Generate route ───────────────────────────────────────────────────────────

type ColDef = {
  key: string;
  header: string;
  dateFormat?: string;
  maxWidth?: number;
  wrapText?: boolean;
  span?: number;
};

type LevelDef = {
  columns: ColDef[];
  showHeader?: boolean;
  headerBgColor?: string;
  headerFontColor?: string;
  orientation?: "horizontal" | "vertical";
  labelWidthPct?: number;
};

/**
 * Estimate total row height (in Excel points) for one data record panel
 * across all levels — used for page-break decisions before writing cells.
 */
function estimatePanelHeight(
  dataRow: string[],
  activeLevels: LevelDef[],
  colWidths: number[],
  P: number
): number {
  let total = 0;

  activeLevels.forEach((level, li) => {
    const isParent = li === 0;

    if (level.orientation === "vertical") {
      const labelPct = typeof level.labelWidthPct === "number" ? level.labelWidthPct : 35;
      const labelSlots = Math.max(1, Math.min(P - 1, Math.round(P * labelPct / 100)));
      const valueWidth = colWidths.slice(labelSlots).reduce((a, b) => a + b, 0);

      for (const col of level.columns) {
        const text = dataRow[parseInt(col.key)] ?? "";
        total += calcRowHeight([{ text, widthChars: valueWidth, wrap: col.wrapText ?? false }]);
      }
    } else {
      if (level.showHeader !== false) total += HDR_H;

      if (isParent) {
        const cells = level.columns.map((col, ci) => ({
          text: dataRow[parseInt(col.key)] ?? "",
          widthChars: colWidths[ci] ?? 10,
          wrap: col.wrapText ?? false,
        }));
        total += calcRowHeight(cells);
      } else {
        let sc = 0;
        const cells = level.columns.map((col) => {
          const span = col.span ?? 1;
          const start = sc;
          const end = Math.min(sc + span - 1, P - 1);
          sc += span;
          const w = colWidths.slice(start, end + 1).reduce((a, b) => a + b, 0);
          return { text: dataRow[parseInt(col.key)] ?? "", widthChars: w, wrap: col.wrapText ?? false };
        });
        total += calcRowHeight(cells);
      }
    }
  });

  return total;
}

router.post("/generate", async (req: Request, res: Response) => {
  try {
    const { sessionId, orientation, subTables } = req.body as {
      sessionId: string;
      orientation: "portrait" | "landscape";
      subTables: LevelDef[];
    };
    if (!sessionId || !orientation || !subTables?.length) {
      res.status(400).json({ error: "Missing required fields" }); return;
    }

    const session = sessions.get(sessionId);
    if (!session) { res.status(400).json({ error: "Session not found. Please re-upload the file." }); return; }

    // Load source data
    const srcWorkbook = new ExcelJS.Workbook();
    await srcWorkbook.xlsx.load(session.buffer);
    const srcSheet = srcWorkbook.worksheets[0];
    const srcHeaders: string[] = [];
    srcSheet.getRow(1).eachCell({ includeEmpty: true }, (cell, col) => { srcHeaders[col - 1] = formatCellValue(cell); });
    const dataRows: string[][] = [];
    srcSheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      const rowData: string[] = [];
      row.eachCell({ includeEmpty: true }, (cell, col) => { rowData[col - 1] = formatCellValue(cell); });
      while (rowData.length < srcHeaders.length) rowData.push("");
      dataRows.push(rowData);
    });

    const activeLevels = subTables.filter((l) => l.columns.length > 0);
    if (activeLevels.length === 0) { res.status(400).json({ error: "No columns configured" }); return; }

    const parentLevel = activeLevels[0];
    const P = parentLevel.columns.length;
    const maxPrintWidth = orientation === "landscape" ? 120 : 72;

    // Column widths (characters) from parent level
    const rawWidths = parentLevel.columns.map((col) => {
      const headerLen = col.header.length;
      const maxSample = Math.max(0, ...dataRows.slice(0, 20).map((r) => (r[parseInt(col.key)] ?? "").length));
      return Math.max(8, Math.min(col.maxWidth ?? 40, Math.max(headerLen + 2, maxSample + 2)));
    });
    const totalRaw = rawWidths.reduce((a, b) => a + b, 0);
    const scale = totalRaw > maxPrintWidth ? maxPrintWidth / totalRaw : 1;
    const colWidths = rawWidths.map((w) => Math.max(6, Math.floor(w * scale)));

    // ── Page height budget (printable area in points) ──────────────────────────
    // A4 portrait: 297mm = 841.89pt; landscape: 210mm = 595.28pt
    // margins top+footer = (0.6+0.2)*72 = 57.6pt each side → total 115.2pt
    const PAGE_HEIGHT_PTS = orientation === "landscape" ? 480 : 726;
    let pageHeightUsed = 0;

    // Create output workbook
    const outWorkbook = new ExcelJS.Workbook();
    outWorkbook.creator = "Excel Layout Adjuster";
    const outSheet = outWorkbook.addWorksheet("Formatted", {
      pageSetup: {
        paperSize: 9,
        orientation: orientation === "landscape" ? "landscape" : "portrait",
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.2, footer: 0.2 },
      },
    });

    colWidths.forEach((w, ci) => { outSheet.getColumn(ci + 1).width = w; });

    const dataFont: Partial<ExcelJS.Font>   = { size: 9, name: "Calibri" };
    const headerFont: Partial<ExcelJS.Font> = { size: 9, name: "Calibri", bold: true };

    let currentRow = 1;

    // ── Write each source data row as a panel ──────────────────────────────────
    for (const dataRow of dataRows) {

      // Estimate panel height and decide whether to insert a page break.
      // Only break if something is already on the current page (pageHeightUsed > 0)
      // so we never insert a break before an oversized panel on an empty page.
      const panelEst = estimatePanelHeight(dataRow, activeLevels, colWidths, P);
      if (currentRow > 1 && pageHeightUsed > 0 && pageHeightUsed + panelEst + 4 > PAGE_HEIGHT_PTS) {
        outSheet.getRow(currentRow - 1).addPageBreak();
        pageHeightUsed = 0;
      }

      const panelStartRow = currentRow;

      // Pre-calculate panelEndRow (needed for border decisions)
      let panelHeight = 0;
      for (const level of activeLevels) {
        if (level.orientation === "vertical") {
          panelHeight += level.columns.length;
        } else {
          if (level.showHeader !== false) panelHeight++;
          panelHeight++;
        }
      }
      const panelEndRow = panelStartRow + panelHeight - 1;

      let rowCursor = panelStartRow;
      let panelActualHeight = 0;

      activeLevels.forEach((level, levelIdx) => {
        const isParent = levelIdx === 0;
        const showHeader = level.showHeader !== false;
        const hasBg = !!(level.headerBgColor && level.headerBgColor !== "");
        const hBgArgb = hasBg ? hexToArgb(level.headerBgColor!) : "FFF1F5F9";
        const hFgArgb = level.headerFontColor ? hexToArgb(level.headerFontColor) : (hasBg ? "FFFFFFFF" : "FF1E293B");

        // ── VERTICAL level ────────────────────────────────────────────────────
        if (level.orientation === "vertical") {
          const labelPct = typeof level.labelWidthPct === "number" ? level.labelWidthPct : 35;
          const labelSlots = Math.max(1, Math.min(P - 1, Math.round(P * labelPct / 100)));
          const valueSlots = P - labelSlots;
          const valueWidth = colWidths.slice(labelSlots).reduce((a, b) => a + b, 0);

          for (const col of level.columns) {
            const isFirstPanel = rowCursor === panelStartRow;
            const isLastPanel  = rowCursor === panelEndRow;
            const rawVal    = dataRow[parseInt(col.key)] ?? "";
            const displayVal = col.dateFormat && rawVal ? applyDateFormat(rawVal, col.dateFormat) : rawVal;

            const rowH = calcRowHeight([{ text: displayVal, widthChars: valueWidth, wrap: col.wrapText ?? false }]);
            const vRow = outSheet.getRow(rowCursor);
            vRow.height = rowH;
            panelActualHeight += rowH;

            // Label cell
            const labelCell = vRow.getCell(1);
            labelCell.value = col.header;
            labelCell.font = { ...headerFont, color: { argb: hasBg ? hFgArgb : "FF475569" } };
            labelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: hasBg ? hBgArgb : "FFF8FAFC" } };
            labelCell.alignment = { vertical: "middle", horizontal: "right" };
            labelCell.border = innerBorder(isFirstPanel, isLastPanel, true, labelSlots === P);
            if (labelSlots > 1) outSheet.mergeCells(rowCursor, 1, rowCursor, labelSlots);
            for (let c = 2; c <= labelSlots; c++) {
              vRow.getCell(c).border = innerBorder(isFirstPanel, isLastPanel, false, c === P);
            }

            // Value cell
            const valueCell = vRow.getCell(labelSlots + 1);
            valueCell.value = displayVal;
            valueCell.font = dataFont;
            valueCell.alignment = { vertical: "top", horizontal: "left", wrapText: col.wrapText ?? false };
            valueCell.border = innerBorder(isFirstPanel, isLastPanel, labelSlots === 0, true);
            if (valueSlots > 1) outSheet.mergeCells(rowCursor, labelSlots + 1, rowCursor, P);
            for (let c = labelSlots + 2; c <= P; c++) {
              vRow.getCell(c).border = innerBorder(isFirstPanel, isLastPanel, false, true);
            }

            rowCursor++;
          }

        // ── PARENT (horizontal) level ─────────────────────────────────────────
        } else if (isParent) {
          if (showHeader) {
            const hRow = outSheet.getRow(rowCursor);
            hRow.height = HDR_H;
            panelActualHeight += HDR_H;
            parentLevel.columns.forEach((col, ci) => {
              const isFirst = ci === 0;
              const isLast  = ci === P - 1;
              const isFirstPanel = rowCursor === panelStartRow;
              const isLastPanel  = rowCursor === panelEndRow;
              const cell = hRow.getCell(ci + 1);
              cell.value = col.header;
              cell.font = { ...headerFont, color: { argb: hFgArgb } };
              cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: hBgArgb } };
              cell.alignment = { vertical: "middle", horizontal: "center" };
              cell.border = innerBorder(isFirstPanel, isLastPanel, isFirst, isLast);
            });
            rowCursor++;
          }

          // Parent data row
          const cells = parentLevel.columns.map((col, ci) => ({
            text: dataRow[parseInt(col.key)] ?? "",
            widthChars: colWidths[ci] ?? 10,
            wrap: col.wrapText ?? false,
          }));
          const rowH = calcRowHeight(cells);
          const dRow = outSheet.getRow(rowCursor);
          dRow.height = rowH;
          panelActualHeight += rowH;

          parentLevel.columns.forEach((col, ci) => {
            const isFirst = ci === 0;
            const isLast  = ci === P - 1;
            const isFirstPanel = rowCursor === panelStartRow;
            const isLastPanel  = rowCursor === panelEndRow;
            const rawVal    = dataRow[parseInt(col.key)] ?? "";
            const displayVal = col.dateFormat && rawVal ? applyDateFormat(rawVal, col.dateFormat) : rawVal;
            const cell = dRow.getCell(ci + 1);
            cell.value = displayVal;
            cell.font = dataFont;
            cell.alignment = { vertical: "top", horizontal: "left", wrapText: col.wrapText ?? false };
            cell.border = innerBorder(isFirstPanel, isLastPanel, isFirst, isLast);
          });
          rowCursor++;

        // ── CHILD horizontal level ────────────────────────────────────────────
        } else {
          let slotCursor = 0;
          const groups = level.columns.map((col) => {
            const span  = col.span || 1;
            const start = slotCursor;
            const end   = Math.min(slotCursor + span - 1, P - 1);
            slotCursor += span;
            return { col, start, end };
          }).filter((g) => g.start < P);

          if (showHeader) {
            const hRow = outSheet.getRow(rowCursor);
            hRow.height = HDR_H;
            panelActualHeight += HDR_H;
            groups.forEach(({ col, start, end }) => {
              const isFirstPanel = rowCursor === panelStartRow;
              const isLastPanel  = rowCursor === panelEndRow;
              const masterCell = hRow.getCell(start + 1);
              masterCell.value = col.header;
              masterCell.font = { ...headerFont, color: { argb: hFgArgb } };
              masterCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: hBgArgb } };
              masterCell.alignment = { vertical: "middle", horizontal: "center" };
              masterCell.border = innerBorder(isFirstPanel, isLastPanel, start === 0, end === P - 1);
              if (start < end) outSheet.mergeCells(rowCursor, start + 1, rowCursor, end + 1);
              for (let c = start + 1; c <= end; c++) {
                hRow.getCell(c + 1).border = innerBorder(isFirstPanel, isLastPanel, false, c === P - 1);
              }
            });
            rowCursor++;
          }

          // Child data row — compute height from all merged cells
          const dataCells = groups.map(({ col, start, end }) => ({
            text: dataRow[parseInt(col.key)] ?? "",
            widthChars: colWidths.slice(start, end + 1).reduce((a, b) => a + b, 0),
            wrap: col.wrapText ?? false,
          }));
          const rowH = calcRowHeight(dataCells);
          const dRow = outSheet.getRow(rowCursor);
          dRow.height = rowH;
          panelActualHeight += rowH;

          groups.forEach(({ col, start, end }) => {
            const isFirstPanel = rowCursor === panelStartRow;
            const isLastPanel  = rowCursor === panelEndRow;
            const rawVal    = dataRow[parseInt(col.key)] ?? "";
            const displayVal = col.dateFormat && rawVal ? applyDateFormat(rawVal, col.dateFormat) : rawVal;
            const masterCell = dRow.getCell(start + 1);
            masterCell.value = displayVal;
            masterCell.font = dataFont;
            masterCell.alignment = { vertical: "top", horizontal: "left", wrapText: col.wrapText ?? false };
            masterCell.border = innerBorder(isFirstPanel, isLastPanel, start === 0, end === P - 1);
            if (start < end) outSheet.mergeCells(rowCursor, start + 1, rowCursor, end + 1);
            for (let c = start + 1; c <= end; c++) {
              dRow.getCell(c + 1).border = innerBorder(isFirstPanel, isLastPanel, false, c === P - 1);
            }
          });
          rowCursor++;
        }
      });

      // Gap row between records (no content, no border, 4pt)
      const gapRow = outSheet.getRow(rowCursor);
      gapRow.height = 4;
      for (let c = 1; c <= P; c++) gapRow.getCell(c).border = {};
      currentRow = rowCursor + 1;

      // Accumulate page height
      pageHeightUsed += panelActualHeight + 4;
    }

    const buffer = (await outWorkbook.xlsx.writeBuffer()) as Buffer;
    res.json({
      fileBase64: buffer.toString("base64"),
      filename: `formatted_${orientation}_${Date.now()}.xlsx`,
    });
  } catch (err) {
    console.error("Generate error:", err);
    res.status(400).json({ error: String(err) });
  }
});

export default router;
