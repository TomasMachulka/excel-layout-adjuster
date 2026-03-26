import { AppColumn } from "@/components/ColumnCard";

const MAX_LEVELS = 4;

export function estimateColWidth(col: AppColumn): number {
  const headerLen = (col.headerOverride || col.header).length;
  const maxSample = Math.max(0, ...col.sampleValues.map((v) => v.length));
  if (col.detectedType === "long_text") return 9999;
  return Math.max(8, Math.min(40, Math.max(headerLen + 2, maxSample + 2)));
}

export function suggestLevels(columns: AppColumn[], orientation: "portrait" | "landscape"): AppColumn[] {
  const maxWidth = orientation === "landscape" ? 118 : 70;
  const buckets: AppColumn[][] = [];
  let current: AppColumn[] = [];
  let currentWidth = 0;

  for (const col of columns) {
    const w = estimateColWidth(col);
    if (col.detectedType === "long_text") {
      if (current.length > 0) { buckets.push(current); current = []; currentWidth = 0; }
      buckets.push([col]);
      continue;
    }
    if (currentWidth + w > maxWidth && current.length > 0) {
      buckets.push(current); current = []; currentWidth = 0;
    }
    current.push(col);
    currentWidth += w;
  }
  if (current.length > 0) buckets.push(current);

  // Merge excess buckets into last level so we never exceed MAX_LEVELS
  while (buckets.length > MAX_LEVELS) {
    const last = buckets.pop()!;
    buckets[buckets.length - 1].push(...last);
  }

  return buckets.flatMap((levelCols, idx) =>
    levelCols.map((col) => ({ ...col, levelId: `level-${idx}`, span: 1 }))
  );
}
