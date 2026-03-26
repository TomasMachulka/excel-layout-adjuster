import React, { useState, useRef, useCallback, useEffect } from "react";
import { cn } from "@/lib/utils";
import {
  DndContext,
  pointerWithin,
  KeyboardSensor,
  PointerSensor,
  useSensor,
  useSensors,
  DragEndEvent,
  useDroppable,
} from "@dnd-kit/core";
import {
  SortableContext,
  useSortable,
  arrayMove,
  horizontalListSortingStrategy,
  verticalListSortingStrategy,
} from "@dnd-kit/sortable";
import { CSS } from "@dnd-kit/utilities";
import {
  Plus, Settings2, Download, Layers, Loader2, Sparkles, Trash2,
  Eye, EyeOff, Table2, LayoutGrid, List, GripVertical,
} from "lucide-react";
import { motion, AnimatePresence } from "framer-motion";
import { AppColumn, ColumnCard } from "./ColumnCard";
import { suggestLevels, estimateColWidth } from "@/lib/suggestLevels";
import { useGenerateExcel } from "@workspace/api-client-react";
import { useToast } from "@/hooks/use-toast";

// ─── Color Palette ─────────────────────────────────────────────────────────────

const COLOR_PALETTE: { bg: string; fg: string; label: string }[] = [
  { bg: "#0F172A", fg: "#FFFFFF", label: "Midnight" },
  { bg: "#1E3A5F", fg: "#FFFFFF", label: "Navy" },
  { bg: "#1D4ED8", fg: "#FFFFFF", label: "Royal Blue" },
  { bg: "#0369A1", fg: "#FFFFFF", label: "Steel Blue" },
  { bg: "#0891B2", fg: "#FFFFFF", label: "Cyan" },
  { bg: "#0D9488", fg: "#FFFFFF", label: "Teal" },
  { bg: "#14532D", fg: "#FFFFFF", label: "Forest" },
  { bg: "#15803D", fg: "#FFFFFF", label: "Green" },
  { bg: "#4D7C0F", fg: "#FFFFFF", label: "Olive" },
  { bg: "#65A30D", fg: "#FFFFFF", label: "Lime" },
  { bg: "#CA8A04", fg: "#FFFFFF", label: "Amber" },
  { bg: "#EA580C", fg: "#FFFFFF", label: "Orange" },
  { bg: "#7F1D1D", fg: "#FFFFFF", label: "Dark Red" },
  { bg: "#7C1E3A", fg: "#FFFFFF", label: "Wine" },
  { bg: "#BE185D", fg: "#FFFFFF", label: "Rose" },
  { bg: "#DB2777", fg: "#FFFFFF", label: "Pink" },
  { bg: "#4C1D95", fg: "#FFFFFF", label: "Indigo" },
  { bg: "#7C3AED", fg: "#FFFFFF", label: "Purple" },
  { bg: "#1E293B", fg: "#FFFFFF", label: "Charcoal" },
  { bg: "#475569", fg: "#FFFFFF", label: "Slate" },
  { bg: "#78350F", fg: "#FFFFFF", label: "Brown" },
  { bg: "#92400E", fg: "#FFFFFF", label: "Rust" },
  { bg: "#94A3B8", fg: "#1E293B", label: "Silver" },
  { bg: "",        fg: "#1E293B", label: "None" },
];

// ─── Types ─────────────────────────────────────────────────────────────────────

export interface LevelConfig {
  id: string;
  showHeader: boolean;
  headerBgColor: string;
  headerFontColor: string;
  orientation: "horizontal" | "vertical";
  labelWidthPct: number;
}

// ─── Helpers ───────────────────────────────────────────────────────────────────

function makeLevel(idx: number, id: string, orientation: "horizontal" | "vertical" = "horizontal"): LevelConfig {
  return {
    id,
    showHeader: true,
    headerBgColor: idx === 0 ? "#1E3A5F" : "",
    headerFontColor: idx === 0 ? "#FFFFFF" : "#1E293B",
    orientation,
    labelWidthPct: 35,
  };
}

function buildLevels(ids: string[]): LevelConfig[] {
  return ids.map((id, idx) => makeLevel(idx, id));
}

function autoFillGaps(items: AppColumn[], levels: LevelConfig[], parentSlotCount: number): AppColumn[] {
  if (parentSlotCount === 0) return items;
  let result = [...items];
  for (let li = 1; li < levels.length; li++) {
    const level = levels[li];
    if (level.orientation === "vertical") continue;
    const levelCols = result.filter((c) => c.levelId === level.id);
    if (levelCols.length === 0) continue;
    const usedSpan = levelCols.reduce((s, c) => s + (c.span || 1), 0);
    const remaining = parentSlotCount - usedSpan;
    if (remaining > 0) {
      const lastKey = levelCols[levelCols.length - 1].key;
      result = result.map((c) => c.key === lastKey ? { ...c, span: (c.span || 1) + remaining } : c);
    }
  }
  return result;
}

// ─── ColorPicker ───────────────────────────────────────────────────────────────

function ColorPicker({ color, onChange }: { color: string; onChange: (bg: string, fg: string) => void }) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const handler = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) setOpen(false);
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, [open]);

  const current = COLOR_PALETTE.find((c) => c.bg === color);

  return (
    <div className="relative flex-shrink-0" ref={ref}>
      <button
        onClick={() => setOpen((o) => !o)}
        title={current?.label || "No fill"}
        className={cn(
          "w-5 h-5 rounded border-2 border-white/80 shadow-sm transition-transform hover:scale-110",
          !color && "bg-white border-slate-300"
        )}
        style={color ? { backgroundColor: color } : {}}
      />
      {open && (
        <div className="absolute top-7 right-0 z-50 bg-white border border-border rounded-xl shadow-xl p-2 grid grid-cols-6 gap-1 w-[156px]">
          {COLOR_PALETTE.map((cp) => (
            <button
              key={cp.label}
              title={cp.label}
              onClick={() => { onChange(cp.bg, cp.fg); setOpen(false); }}
              className={cn(
                "w-5 h-5 rounded border transition-transform hover:scale-110",
                cp.bg === "" ? "bg-white border-slate-300 text-slate-400 text-[8px] font-bold" : "border-transparent",
                color === cp.bg && "ring-2 ring-primary ring-offset-1 scale-110"
              )}
              style={cp.bg ? { backgroundColor: cp.bg } : {}}
            >
              {cp.bg === "" ? "∅" : ""}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── Droppable Containers ─────────────────────────────────────────────────────

function LevelDropZone({ id, children }: { id: string; children: React.ReactNode }) {
  const { setNodeRef, isOver } = useDroppable({ id, data: { type: "level", levelId: id } });
  return (
    <div ref={setNodeRef} className={cn("transition-colors rounded-xl", isOver && "ring-2 ring-primary/30 bg-primary/5")}>
      {children}
    </div>
  );
}

function AvailableDropZone({ children }: { children: React.ReactNode }) {
  const { setNodeRef, isOver } = useDroppable({ id: "available", data: { type: "container" } });
  return (
    <div ref={setNodeRef} className={cn("min-h-[60px] rounded-xl transition-colors", isOver && "ring-2 ring-primary/30 bg-primary/5")}>
      {children}
    </div>
  );
}

// ─── SortableLevel ────────────────────────────────────────────────────────────
// Wraps each level card so the entire level can be drag-reordered.
// A grip handle inside the header activates the drag via the exposed listeners.

interface SortableLevelHandle {
  listeners: Record<string, unknown>;
  attributes: Record<string, unknown>;
  isDragging: boolean;
}

function SortableLevel({
  level,
  children,
}: {
  level: LevelConfig;
  children: (handle: SortableLevelHandle) => React.ReactNode;
}) {
  const { attributes, listeners, setNodeRef, transform, transition, isDragging } = useSortable({
    id: `level-card-${level.id}`,
    data: { type: "level", levelId: level.id },
  });

  return (
    <div
      ref={setNodeRef}
      style={{ transform: CSS.Transform.toString(transform), transition }}
      className={cn(isDragging && "opacity-40 z-50 pointer-events-none")}
    >
      {children({
        listeners: (listeners ?? {}) as Record<string, unknown>,
        attributes: (attributes ?? {}) as Record<string, unknown>,
        isDragging,
      })}
    </div>
  );
}

// ─── InsertBetween ────────────────────────────────────────────────────────────
// Thin divider between levels that reveals "insert horizontal / vertical" buttons on hover.

function InsertBetween({ onInsert }: { onInsert: (o: "horizontal" | "vertical") => void }) {
  return (
    <div className="group/ins relative flex items-center justify-center h-7 -my-0.5">
      <div className="absolute inset-x-6 top-1/2 -translate-y-1/2 h-px bg-border/20 group-hover/ins:bg-primary/25 transition-colors" />
      <div className="relative opacity-0 group-hover/ins:opacity-100 transition-all flex items-center gap-1 bg-white border border-border shadow-sm rounded-full px-2.5 py-1 z-10">
        <button
          onClick={() => onInsert("horizontal")}
          className="flex items-center gap-0.5 text-[10px] font-semibold text-sky-600 hover:text-sky-800 transition-colors"
          title="Insert horizontal level here"
        >
          <Plus className="w-2.5 h-2.5" />
          <span>↔</span>
        </button>
        <div className="w-px h-3 bg-border/60 mx-0.5" />
        <button
          onClick={() => onInsert("vertical")}
          className="flex items-center gap-0.5 text-[10px] font-semibold text-violet-600 hover:text-violet-800 transition-colors"
          title="Insert vertical level here"
        >
          <Plus className="w-2.5 h-2.5" />
          <span>↕</span>
        </button>
      </div>
    </div>
  );
}

// ─── Preview Panel ─────────────────────────────────────────────────────────────

function PreviewPanel({
  levels, columns, previewRow,
}: {
  levels: LevelConfig[];
  columns: AppColumn[];
  previewRow?: Record<string, string>;
}) {
  const parentLevel = levels[0];
  if (!parentLevel) return <div className="text-center text-sm text-muted-foreground py-12">No levels configured yet.</div>;
  const parentCols = columns.filter((c) => c.levelId === parentLevel.id);
  const slotCount = parentCols.length;
  if (slotCount === 0) return <div className="text-center text-sm text-muted-foreground py-12">Assign columns to Level 0 to see a preview.</div>;

  const activeLevels = levels.filter((l) => columns.some((c) => c.levelId === l.id));

  return (
    <div className="space-y-4">
      <div className="flex items-center gap-2 text-xs text-muted-foreground">
        <Table2 className="w-3.5 h-3.5" />
        <span>Preview of <strong>one record</strong> — as it will appear in Excel</span>
      </div>
      <div className="overflow-x-auto rounded-xl border-2 border-[#1E3A5F] bg-white">
        <table className="w-full border-collapse text-xs min-w-[400px]">
          <colgroup>
            {Array.from({ length: slotCount }, (_, i) => (
              <col key={i} style={{ width: `${100 / slotCount}%` }} />
            ))}
          </colgroup>
          <tbody>
            {activeLevels.map((level, li) => {
              const levelCols = columns.filter((c) => c.levelId === level.id);
              if (levelCols.length === 0) return null;
              const hasBg = !!(level.headerBgColor && level.headerBgColor !== "");
              const hBg = hasBg ? level.headerBgColor : "#F1F5F9";
              const hFg = level.headerFontColor || (hasBg ? "#FFFFFF" : "#1E293B");

              if (level.orientation === "vertical") {
                const labelSlots = Math.max(1, Math.min(slotCount - 1, Math.round(slotCount * level.labelWidthPct / 100)));
                const valueSlots = slotCount - labelSlots;
                return (
                  <React.Fragment key={level.id}>
                    <tr>
                      <td colSpan={slotCount} className="px-2 py-0.5 text-[10px] font-semibold text-slate-400 bg-slate-50 border-t border-slate-200">
                        Level {li} — vertical (key : value)
                      </td>
                    </tr>
                    {levelCols.map((col) => (
                      <tr key={col.key}>
                        <td colSpan={labelSlots} className="border border-slate-300 px-2 py-1 font-bold text-right" style={{ backgroundColor: hBg, color: hFg }}>
                          {col.headerOverride || col.header}
                        </td>
                        <td colSpan={valueSlots} className="border border-slate-300 px-2 py-1.5 align-top">
                          {previewRow?.[col.key] ? (
                            <span className="line-clamp-2">{previewRow[col.key]}</span>
                          ) : (
                            <span className="text-slate-300 italic">—</span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </React.Fragment>
                );
              }

              const colsWithSpan = levelCols.map((col) => ({ col, span: li === 0 ? 1 : (col.span || 1) }));
              const usedSlots = colsWithSpan.reduce((s, c) => s + c.span, 0);
              return (
                <React.Fragment key={level.id}>
                  <tr>
                    <td colSpan={slotCount} className="px-2 py-0.5 text-[10px] font-semibold text-slate-400 bg-slate-50 border-t border-slate-200">
                      Level {li}
                    </td>
                  </tr>
                  {level.showHeader && (
                    <tr>
                      {colsWithSpan.map(({ col, span }) => (
                        <td key={col.key} colSpan={span} className="border border-slate-300 px-2 py-1 font-bold text-center" style={{ backgroundColor: hBg, color: hFg }}>
                          {col.headerOverride || col.header}
                        </td>
                      ))}
                      {usedSlots < slotCount && <td colSpan={slotCount - usedSlots} className="border border-slate-200 bg-slate-50" />}
                    </tr>
                  )}
                  <tr>
                    {colsWithSpan.map(({ col, span }) => (
                      <td key={col.key} colSpan={span} className="border border-slate-300 px-2 py-1.5 align-top">
                        {previewRow?.[col.key] ? <span className="line-clamp-2">{previewRow[col.key]}</span> : <span className="text-slate-300 italic">—</span>}
                      </td>
                    ))}
                    {usedSlots < slotCount && <td colSpan={slotCount - usedSlots} className="border border-slate-200" />}
                  </tr>
                </React.Fragment>
              );
            })}
          </tbody>
        </table>
      </div>
      <p className="text-[11px] text-muted-foreground/70">
        Each record will be wrapped in a bordered panel. Horizontal levels merge cells across parent slots; vertical levels show one row per field.
      </p>
    </div>
  );
}

// ─── Main Component ────────────────────────────────────────────────────────────

interface LayoutBuilderProps {
  sessionId: string;
  initialColumns: AppColumn[];
  previewRows?: Record<string, string>[];
}

export function LayoutBuilder({ sessionId, initialColumns, previewRows }: LayoutBuilderProps) {
  const { toast } = useToast();
  const { mutate: generateExcel, isPending: isGenerating } = useGenerateExcel();

  const [columns, setColumns] = useState<AppColumn[]>(initialColumns);
  const [orientation, setOrientation] = useState<"portrait" | "landscape">("portrait");
  const [mode, setMode] = useState<"editor" | "preview">("editor");

  const usedLevelIds = Array.from(
    new Set(initialColumns.filter((c) => c.levelId !== "available").map((c) => c.levelId))
  ).sort();
  const [levels, setLevels] = useState<LevelConfig[]>(() => buildLevels(usedLevelIds));

  const availableColumns = columns.filter((c) => c.levelId === "available");
  const parentSlotCount = levels[0] ? columns.filter((c) => c.levelId === levels[0].id).length : 0;

  const gridContainerRefs = useRef<Record<string, HTMLDivElement | null>>({});

  const sensors = useSensors(
    useSensor(PointerSensor, { activationConstraint: { distance: 6 } }),
    useSensor(KeyboardSensor)
  );

  // ── Column & level mutators ───────────────────────────────────────────────

  const updateColumn = useCallback((key: string, updates: Partial<AppColumn>) => {
    setColumns((prev) => prev.map((c) => (c.key === key ? { ...c, ...updates } : c)));
  }, []);

  const updateLevel = useCallback((id: string, updates: Partial<LevelConfig>) => {
    setLevels((prev) => prev.map((l) => (l.id === id ? { ...l, ...updates } : l)));
  }, []);

  const addLevel = (orientation: "horizontal" | "vertical" = "horizontal") => {
    const newId = `level-${Date.now()}`;
    setLevels((prev) => [...prev, makeLevel(prev.length, newId, orientation)]);
  };

  const insertLevelAfter = useCallback((afterId: string, newOrientation: "horizontal" | "vertical" = "horizontal") => {
    setLevels((prev) => {
      const idx = prev.findIndex((l) => l.id === afterId);
      if (idx === -1) return prev;
      const newId = `level-${Date.now()}`;
      const newLevel = makeLevel(idx + 1, newId, newOrientation);
      return [...prev.slice(0, idx + 1), newLevel, ...prev.slice(idx + 1)];
    });
  }, []);

  const removeLevel = (id: string) => {
    setColumns((prev) => prev.map((c) => (c.levelId === id ? { ...c, levelId: "available", span: 1 } : c)));
    setLevels((prev) => prev.filter((l) => l.id !== id));
  };

  // ── Remove a column from a level back to Available ────────────────────────

  const removeColumnFromLevel = useCallback((colKey: string) => {
    setColumns((prev) => {
      const updated = prev.map((c) => c.key === colKey ? { ...c, levelId: "available", span: 1 } : c);
      return autoFillGaps(updated, levels, parentSlotCount);
    });
  }, [levels, parentSlotCount]);

  // ── Resize drag (pointer-capture based) ──────────────────────────────────

  const handleResizeStart = useCallback((
    e: React.PointerEvent<HTMLDivElement>,
    colKey: string,
    levelId: string,
  ) => {
    e.stopPropagation();
    e.preventDefault();
    e.currentTarget.setPointerCapture(e.pointerId);

    const container = gridContainerRefs.current[levelId];
    if (!container) return;

    const containerWidth = container.getBoundingClientRect().width;
    const slotWidth = containerWidth / parentSlotCount;
    const startX = e.clientX;

    setColumns((currentItems) => {
      const col = currentItems.find((c) => c.key === colKey);
      if (!col) return currentItems;
      const startSpan = col.span || 1;
      const levelCols = currentItems.filter((c) => c.levelId === levelId);
      const usedSpan = levelCols.reduce((s, c) => s + (c.span || 1), 0);
      const maxSpan = startSpan + (parentSlotCount - usedSpan);
      let lastAppliedSpan = startSpan;

      const handleMove = (me: PointerEvent) => {
        const delta = me.clientX - startX;
        const newSpan = Math.max(1, Math.min(maxSpan, Math.round(startSpan + delta / slotWidth)));
        if (newSpan !== lastAppliedSpan) {
          lastAppliedSpan = newSpan;
          setColumns((prev) => prev.map((c) => c.key === colKey ? { ...c, span: newSpan } : c));
        }
      };

      const handleUp = () => {
        document.removeEventListener("pointermove", handleMove);
        document.removeEventListener("pointerup", handleUp);
      };

      document.addEventListener("pointermove", handleMove);
      document.addEventListener("pointerup", handleUp);

      return currentItems;
    });
  }, [parentSlotCount]);

  // ── Auto-suggest ─────────────────────────────────────────────────────────

  const handleAutoSuggest = () => {
    const all = columns.map((c) => ({ ...c, levelId: "available", span: 1 }));
    const suggested = suggestLevels(all, orientation);
    const newIds = Array.from(new Set(suggested.map((c) => c.levelId))).sort();

    const parentColCount = newIds[0] ? suggested.filter((c) => c.levelId === newIds[0]).length : 0;

    const newLevels = newIds.map((id, idx) => {
      const childColCount = suggested.filter((c) => c.levelId === id).length;
      // Auto-switch child level to vertical when it has more fields than parent slots
      const autoVertical = idx > 0 && childColCount > parentColCount;
      return makeLevel(idx, id, autoVertical ? "vertical" : "horizontal");
    });

    const filled = autoFillGaps(suggested, newLevels, parentColCount);
    setColumns(filled);
    setLevels(newLevels);
    toast({ title: "Layout suggested", description: `${newIds.length} level(s) created to fit ${orientation} A4.` });
  };

  // ── DnD ──────────────────────────────────────────────────────────────────

  const handleDragEnd = (event: DragEndEvent) => {
    const { active, over } = event;
    if (!over) return;
    const activeId = String(active.id);
    const overId = String(over.id);

    // ── Level reorder ────────────────────────────────────────────────────────
    if (active.data.current?.type === "level") {
      const activeLevelId = active.data.current.levelId as string;

      // Resolve target level from the `over` droppable
      let targetLevelId: string | undefined;
      const overType = over.data.current?.type as string | undefined;

      if (overType === "level") {
        // Over a LevelDropZone or SortableLevel header
        targetLevelId = over.data.current?.levelId as string | undefined;
      } else if (overType === "column") {
        // Over a column card — find which level it belongs to
        targetLevelId = columns.find((c) => c.key === overId)?.levelId;
        if (targetLevelId === "available") targetLevelId = undefined;
      }

      if (!targetLevelId || targetLevelId === activeLevelId) return;

      setLevels((prev) => {
        const oldIdx = prev.findIndex((l) => l.id === activeLevelId);
        const newIdx = prev.findIndex((l) => l.id === targetLevelId);
        if (oldIdx === -1 || newIdx === -1 || oldIdx === newIdx) return prev;
        return arrayMove(prev, oldIdx, newIdx);
      });
      return;
    }

    // ── Column move ──────────────────────────────────────────────────────────
    setColumns((items) => {
      const activeCol = items.find((c) => c.key === activeId);
      if (!activeCol) return items;

      const validContainerIds = ["available", ...levels.map((l) => l.id)];
      const sortableContainerId = over.data.current?.sortable?.containerId as string | undefined;
      let targetContainer: string;

      if (sortableContainerId && validContainerIds.includes(sortableContainerId)) {
        targetContainer = sortableContainerId;
      } else if (validContainerIds.includes(overId)) {
        targetContainer = overId;
      } else if (over.data.current?.type === "level" && over.data.current?.levelId) {
        // Column dragged over a level sortable handle area
        const lvlId = over.data.current.levelId as string;
        targetContainer = validContainerIds.includes(lvlId) ? lvlId : activeCol.levelId;
      } else {
        const overCol = items.find((c) => c.key === overId);
        targetContainer = overCol ? overCol.levelId : activeCol.levelId;
      }

      if (activeCol.levelId !== targetContainer) {
        const newItems = items.map((c) =>
          c.key === activeId ? { ...c, levelId: targetContainer, span: 1 } : c
        );
        return autoFillGaps(newItems, levels, parentSlotCount);
      }

      // Same-container reorder
      if (activeId !== overId) {
        const overCol = items.find((c) => c.key === overId);
        if (overCol && overCol.levelId === activeCol.levelId) {
          const group = items.filter((i) => i.levelId === activeCol.levelId);
          const oldIdx = group.findIndex((i) => i.key === activeId);
          const newIdx = group.findIndex((i) => i.key === overId);
          if (oldIdx !== -1 && newIdx !== -1 && oldIdx !== newIdx) {
            const sorted = arrayMove(group, oldIdx, newIdx);
            const reordered = items.map((item) =>
              item.levelId === activeCol.levelId
                ? (sorted.find((s) => s.key === item.key) ?? item)
                : item
            );
            return autoFillGaps(reordered, levels, parentSlotCount);
          }
        }
      }

      return items;
    });
  };

  // ── Generate ─────────────────────────────────────────────────────────────

  const handleGenerate = () => {
    const subTables = levels
      .map((level) => ({
        columns: columns
          .filter((c) => c.levelId === level.id)
          .map((c) => ({
            key: c.key,
            header: c.headerOverride || c.header,
            dateFormat: c.dateFormat,
            maxWidth: c.maxWidth,
            wrapText: c.wrapText ?? true,
            span: c.span || 1,
          })),
        showHeader: level.showHeader,
        headerBgColor: level.headerBgColor,
        headerFontColor: level.headerFontColor,
        orientation: level.orientation,
        labelWidthPct: level.labelWidthPct,
      }))
      .filter((st) => st.columns.length > 0);

    if (subTables.length === 0) {
      toast({ title: "No columns assigned", variant: "destructive" }); return;
    }

    generateExcel({ data: { sessionId, orientation, subTables } }, {
      onSuccess: (data) => {
        try {
          const bytes = Uint8Array.from(atob(data.fileBase64), (c) => c.charCodeAt(0));
          const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
          const url = URL.createObjectURL(blob);
          const a = document.createElement("a");
          a.href = url; a.download = data.filename || "output.xlsx";
          document.body.appendChild(a); a.click();
          document.body.removeChild(a); URL.revokeObjectURL(url);
          toast({ title: "Downloaded!", description: "Your formatted Excel file is ready." });
        } catch {
          toast({ title: "Download failed", variant: "destructive" });
        }
      },
      onError: (err) => toast({ title: "Error", description: err.message, variant: "destructive" }),
    });
  };

  // ── Render ───────────────────────────────────────────────────────────────

  return (
    <div className="w-full max-w-7xl mx-auto space-y-4">

      {/* ── Top bar ── */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 p-4 bg-card rounded-2xl shadow-sm border border-border">
        <div className="flex items-center gap-3">
          <div className="p-2 bg-primary/10 rounded-xl">
            <Settings2 className="w-4 h-4 text-primary" />
          </div>
          <div>
            <h2 className="text-sm font-semibold">Configure Print Levels</h2>
            <p className="text-[11px] text-muted-foreground">
              Level 0 = parent (columns) · child levels: horizontal (grid) or vertical (key : value rows)
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center bg-secondary p-0.5 rounded-xl">
            {(["editor", "preview"] as const).map((m) => (
              <button key={m} onClick={() => setMode(m)}
                className={cn(
                  "flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg transition-all capitalize",
                  mode === m ? "bg-white shadow-sm text-foreground" : "text-muted-foreground hover:text-foreground"
                )}
              >
                {m === "editor" ? <LayoutGrid className="w-3 h-3" /> : <Table2 className="w-3 h-3" />}
                {m}
              </button>
            ))}
          </div>

          <div className="flex items-center bg-secondary p-0.5 rounded-xl">
            {(["portrait", "landscape"] as const).map((o) => (
              <button key={o} onClick={() => setOrientation(o)}
                className={cn(
                  "px-3 py-1.5 text-xs font-semibold rounded-lg transition-all capitalize",
                  orientation === o ? "bg-white shadow-sm text-foreground" : "text-muted-foreground hover:text-foreground"
                )}
              >{o}</button>
            ))}
          </div>

          <button onClick={handleAutoSuggest}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-amber-50 hover:bg-amber-100 text-amber-700 border border-amber-200 rounded-xl text-xs font-semibold transition-all"
          >
            <Sparkles className="w-3.5 h-3.5" />
            Auto-suggest
          </button>

          <button onClick={handleGenerate} disabled={isGenerating}
            className="flex items-center gap-2 px-4 py-1.5 bg-primary hover:bg-primary/90 text-white rounded-xl text-sm font-semibold shadow-sm transition-all active:scale-95 disabled:opacity-50"
          >
            {isGenerating ? <Loader2 className="w-4 h-4 animate-spin" /> : <Download className="w-4 h-4" />}
            Generate Excel
          </button>
        </div>
      </div>

      <DndContext sensors={sensors} collisionDetection={pointerWithin} onDragEnd={handleDragEnd}>
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">

          {/* ── Available panel ── */}
          <div className="lg:col-span-3 sticky top-20">
            <div className="bg-slate-50 border border-border/60 rounded-2xl p-3">
              <div className="flex items-center gap-2 mb-3">
                <Layers className="w-3.5 h-3.5 text-muted-foreground" />
                <span className="font-semibold text-sm">Available</span>
                <span className="ml-auto text-xs font-bold bg-white px-2 py-0.5 rounded-full shadow-sm border border-border">
                  {availableColumns.length}
                </span>
              </div>
              <SortableContext id="available" items={availableColumns.map((c) => c.key)} strategy={verticalListSortingStrategy}>
                <AvailableDropZone>
                  <div className="space-y-1.5 max-h-[calc(100vh-220px)] overflow-y-auto pr-0.5">
                    {availableColumns.map((col) => (
                      <ColumnCard key={col.key} column={col} updateColumn={updateColumn} isAvailable compact />
                    ))}
                    {availableColumns.length === 0 && (
                      <div className="h-12 flex items-center justify-center border-2 border-dashed border-border rounded-xl">
                        <p className="text-xs text-muted-foreground">All assigned</p>
                      </div>
                    )}
                  </div>
                </AvailableDropZone>
              </SortableContext>
            </div>
          </div>

          {/* ── Editor / Preview ── */}
          <div className="lg:col-span-9 space-y-3">
            <AnimatePresence mode="wait">
              {mode === "preview" ? (
                <motion.div key="preview" initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0 }} className="bg-card rounded-2xl border border-border p-5">
                  <PreviewPanel levels={levels} columns={columns} previewRow={previewRows?.[0]} />
                </motion.div>
              ) : (
                <motion.div key="editor" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }} className="space-y-1">

                  {/* ── Levels list — sortable by drag ── */}
                  <SortableContext
                    items={levels.map((l) => `level-card-${l.id}`)}
                    strategy={verticalListSortingStrategy}
                  >
                    {levels.map((level, idx) => {
                      const isParent = idx === 0;
                      const levelCols = columns.filter((c) => c.levelId === level.id);
                      const hasBg = !!(level.headerBgColor && level.headerBgColor !== "");
                      const slotCount = isParent ? levelCols.length : parentSlotCount;
                      const usedSpan = isParent ? levelCols.length : levelCols.reduce((s, c) => s + (c.span || 1), 0);
                      const remainingSlots = Math.max(0, slotCount - usedSpan);
                      const isVertical = level.orientation === "vertical";

                      return (
                        <React.Fragment key={level.id}>
                          <SortableLevel level={level}>
                            {({ listeners: levelListeners, attributes: levelAttrs, isDragging }) => (
                              <motion.div
                                layout
                                initial={{ opacity: 0, y: 10 }}
                                animate={{ opacity: isDragging ? 0.5 : 1, y: 0 }}
                                exit={{ opacity: 0, y: -6 }}
                                transition={{ duration: 0.18 }}
                                className={cn(
                                  "rounded-2xl border overflow-visible shadow-sm",
                                  isParent ? "border-primary/30 bg-card" : "border-border bg-slate-50/50 ml-3"
                                )}
                              >
                                {/* Level header bar */}
                                <div className={cn(
                                  "flex items-center gap-2 px-3 py-2 border-b border-border/50 flex-wrap",
                                  isParent ? "bg-primary/5" : "bg-slate-100/60"
                                )}>
                                  {/* Level drag handle */}
                                  <button
                                    {...(levelListeners as React.HTMLAttributes<HTMLButtonElement>)}
                                    {...(levelAttrs as React.HTMLAttributes<HTMLButtonElement>)}
                                    className="flex-shrink-0 cursor-grab active:cursor-grabbing text-muted-foreground/30 hover:text-muted-foreground transition-colors touch-none"
                                    title="Drag to reorder level"
                                    onPointerDown={(e) => e.stopPropagation()}
                                  >
                                    <GripVertical className="w-3.5 h-3.5" />
                                  </button>

                                  <div className={cn(
                                    "w-5 h-5 rounded-full flex items-center justify-center text-[10px] font-bold flex-shrink-0",
                                    isParent ? "bg-primary text-white" : "bg-slate-400 text-white"
                                  )}>
                                    {idx}
                                  </div>

                                  <span className={cn("text-xs font-bold flex-shrink-0", isParent ? "text-primary" : "text-slate-500")}>
                                    Level {idx}
                                  </span>

                                  {/* Orientation badge */}
                                  {!isParent && (
                                    <span className={cn(
                                      "text-[10px] px-1.5 py-0.5 rounded-md font-semibold flex-shrink-0",
                                      isVertical ? "bg-violet-100 text-violet-700" : "bg-sky-100 text-sky-700"
                                    )}>
                                      {isVertical ? "↕ vertical" : "↔ horizontal"}
                                    </span>
                                  )}

                                  <span className="text-[11px] text-muted-foreground hidden sm:block">
                                    {levelCols.length} col{levelCols.length !== 1 ? "s" : ""}
                                    {!isParent && !isVertical && parentSlotCount > 0 && ` · spans ${usedSpan}/${parentSlotCount} slots`}
                                  </span>

                                  {/* Width indicator (parent only) */}
                                  {isParent && levelCols.length > 0 && (() => {
                                    const tw = levelCols.reduce((s, c) => s + estimateColWidth(c), 0);
                                    const maxW = orientation === "landscape" ? 118 : 70;
                                    const pct = Math.min(100, Math.round(tw / maxW * 100));
                                    const bar = pct > 95 ? "bg-red-400" : pct > 75 ? "bg-amber-400" : "bg-emerald-400";
                                    return (
                                      <div className="hidden sm:flex items-center gap-1.5 ml-auto">
                                        <div className="w-16 h-1.5 bg-secondary rounded-full overflow-hidden">
                                          <div className={cn("h-full rounded-full transition-all", bar)} style={{ width: `${pct}%` }} />
                                        </div>
                                        <span className="text-[10px] text-muted-foreground">{pct}%</span>
                                      </div>
                                    );
                                  })()}
                                  {!isParent && <div className="flex-1" />}

                                  {/* Orientation toggle (child levels only) */}
                                  {!isParent && (
                                    <div className="flex items-center bg-white border border-border rounded-lg p-0.5 flex-shrink-0" title="Toggle level orientation">
                                      <button
                                        onClick={() => updateLevel(level.id, { orientation: "horizontal" })}
                                        className={cn("p-1 rounded transition-colors", !isVertical ? "bg-sky-100 text-sky-700" : "text-muted-foreground hover:text-foreground")}
                                        title="Horizontal (grid columns)"
                                      >
                                        <LayoutGrid className="w-3 h-3" />
                                      </button>
                                      <button
                                        onClick={() => updateLevel(level.id, { orientation: "vertical" })}
                                        className={cn("p-1 rounded transition-colors", isVertical ? "bg-violet-100 text-violet-700" : "text-muted-foreground hover:text-foreground")}
                                        title="Vertical (key : value rows)"
                                      >
                                        <List className="w-3 h-3" />
                                      </button>
                                    </div>
                                  )}

                                  {/* Show/hide header */}
                                  {!isVertical && (
                                    <button
                                      onClick={() => updateLevel(level.id, { showHeader: !level.showHeader })}
                                      title={level.showHeader ? "Hide header row" : "Show header row"}
                                      className={cn("p-1 rounded-lg transition-colors flex-shrink-0",
                                        level.showHeader ? "text-primary bg-primary/10" : "text-muted-foreground hover:bg-secondary"
                                      )}
                                    >
                                      {level.showHeader ? <Eye className="w-3.5 h-3.5" /> : <EyeOff className="w-3.5 h-3.5" />}
                                    </button>
                                  )}

                                  {/* Color picker */}
                                  {(level.showHeader || isVertical) && (
                                    <ColorPicker
                                      color={level.headerBgColor}
                                      onChange={(bg, fg) => updateLevel(level.id, { headerBgColor: bg, headerFontColor: fg })}
                                    />
                                  )}

                                  {/* Label width slider (vertical levels) */}
                                  {isVertical && (
                                    <div className="flex items-center gap-1 flex-shrink-0" title="Label column width %">
                                      <span className="text-[10px] text-muted-foreground">label</span>
                                      <input
                                        type="range" min={15} max={60} step={5}
                                        value={level.labelWidthPct}
                                        onChange={(e) => updateLevel(level.id, { labelWidthPct: Number(e.target.value) })}
                                        className="w-14 accent-violet-500"
                                        onPointerDown={(e) => e.stopPropagation()}
                                      />
                                      <span className="text-[10px] font-bold text-violet-600 w-6">{level.labelWidthPct}%</span>
                                    </div>
                                  )}

                                  {/* Remove level */}
                                  {levels.length > 1 && (
                                    <button onClick={() => removeLevel(level.id)} title="Remove level"
                                      className="p-1 rounded-lg text-muted-foreground hover:text-destructive hover:bg-destructive/10 transition-colors flex-shrink-0"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                    </button>
                                  )}
                                </div>

                                {/* Header preview strip (horizontal only) */}
                                {!isVertical && level.showHeader && levelCols.length > 0 && slotCount > 0 && (
                                  <div className="mx-3 mt-2 rounded overflow-hidden border border-border/30 h-5"
                                    style={{ display: "grid", gridTemplateColumns: `repeat(${slotCount}, 1fr)` }}
                                  >
                                    {levelCols.map((col) => {
                                      const span = isParent ? 1 : (col.span || 1);
                                      return (
                                        <div key={col.key}
                                          style={{
                                            gridColumn: `span ${span}`,
                                            backgroundColor: hasBg ? level.headerBgColor : "#F1F5F9",
                                            color: level.headerFontColor || "#1E293B",
                                          }}
                                          className="flex items-center justify-center text-[9px] font-bold truncate px-1 border-r border-white/20 last:border-r-0"
                                          title={col.headerOverride || col.header}
                                        >
                                          {col.headerOverride || col.header}
                                        </div>
                                      );
                                    })}
                                    {remainingSlots > 0 && (
                                      <div style={{ gridColumn: `span ${remainingSlots}` }}
                                        className="bg-slate-100 flex items-center justify-center text-[9px] text-slate-400">
                                        empty
                                      </div>
                                    )}
                                  </div>
                                )}

                                {/* ── Body ── */}
                                <LevelDropZone id={level.id}>

                                  {/* VERTICAL level */}
                                  {isVertical ? (
                                    <SortableContext id={level.id} items={levelCols.map((c) => c.key)} strategy={verticalListSortingStrategy}>
                                      <div className="p-3 space-y-1.5">
                                        {levelCols.map((col) => {
                                          const hasBgV = !!(level.headerBgColor && level.headerBgColor !== "");
                                          return (
                                            <div key={col.key} className="flex items-stretch gap-0 rounded-lg overflow-hidden border border-border/50 bg-white shadow-sm">
                                              <div
                                                className="flex-shrink-0 flex items-center justify-end px-2 py-1 text-[10px] font-bold border-r border-border/30"
                                                style={{
                                                  width: `${level.labelWidthPct}%`,
                                                  backgroundColor: hasBgV ? level.headerBgColor : "#F1F5F9",
                                                  color: level.headerFontColor || "#1E293B",
                                                }}
                                              >
                                                {col.headerOverride || col.header}
                                              </div>
                                              <div className="flex-1 min-w-0">
                                                <ColumnCard
                                                  column={col}
                                                  updateColumn={updateColumn}
                                                  compact
                                                  onRemove={() => removeColumnFromLevel(col.key)}
                                                />
                                              </div>
                                            </div>
                                          );
                                        })}
                                        {levelCols.length === 0 && (
                                          <div className="h-12 flex items-center justify-center border-2 border-dashed border-border/50 rounded-xl">
                                            <p className="text-xs text-muted-foreground">Drag columns here (↕ key : value rows in Excel)</p>
                                          </div>
                                        )}
                                      </div>
                                    </SortableContext>

                                  ) : (
                                    /* HORIZONTAL level */
                                    <SortableContext id={level.id} items={levelCols.map((c) => c.key)} strategy={horizontalListSortingStrategy}>
                                      <div
                                        ref={(el) => { gridContainerRefs.current[level.id] = el; }}
                                        className="p-3 pt-2"
                                        style={slotCount > 0 ? {
                                          display: "grid",
                                          gridTemplateColumns: `repeat(${slotCount}, 1fr)`,
                                          gap: "6px",
                                          alignItems: "start",
                                        } : {}}
                                      >
                                        {levelCols.map((col) => {
                                          const span = isParent ? 1 : (col.span || 1);
                                          const levelUsedSpan = levelCols.reduce((s, c) => s + (c.span || 1), 0);
                                          const maxSpan = span + (parentSlotCount - levelUsedSpan);
                                          return (
                                            <div key={col.key} style={{ gridColumn: `span ${span}` }} className="min-w-0 relative group/col">
                                              <ColumnCard
                                                column={col}
                                                updateColumn={updateColumn}
                                                onRemove={() => removeColumnFromLevel(col.key)}
                                              />
                                              {/* Resize handle — child levels only */}
                                              {!isParent && (
                                                <div
                                                  className="absolute right-0 top-0 bottom-0 w-3 cursor-col-resize z-10 flex items-center justify-end"
                                                  onPointerDown={(e) => handleResizeStart(e, col.key, level.id)}
                                                >
                                                  <div className="h-8 w-1 rounded-full bg-slate-200 group-hover/col:bg-primary/40 transition-colors" />
                                                </div>
                                              )}
                                            </div>
                                          );
                                        })}

                                        {/* Empty remaining slots */}
                                        {slotCount > 0 && remainingSlots > 0 && (
                                          <div
                                            style={{ gridColumn: `span ${remainingSlots}` }}
                                            className="min-h-[64px] flex items-center justify-center border-2 border-dashed border-border/40 rounded-xl bg-white/60 text-xs text-muted-foreground/60"
                                          >
                                            {remainingSlots} empty slot{remainingSlots > 1 ? "s" : ""}
                                          </div>
                                        )}

                                        {/* Empty level */}
                                        {slotCount === 0 && levelCols.length === 0 && (
                                          <div className="h-14 flex items-center justify-center border-2 border-dashed border-border/50 rounded-xl bg-white/50">
                                            <p className="text-xs text-muted-foreground">Drag columns here</p>
                                          </div>
                                        )}
                                      </div>
                                    </SortableContext>
                                  )}

                                </LevelDropZone>
                              </motion.div>
                            )}
                          </SortableLevel>

                          {/* Insert between divider (not after the last level) */}
                          {idx < levels.length - 1 && (
                            <InsertBetween onInsert={(o) => insertLevelAfter(level.id, o)} />
                          )}
                        </React.Fragment>
                      );
                    })}
                  </SortableContext>

                  {/* ── Add level buttons (appended at the bottom) ── */}
                  <div className="flex items-center gap-2 pt-2 flex-wrap">
                    <button onClick={() => addLevel("horizontal")}
                      className="flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-dashed border-border hover:border-primary/50 hover:bg-primary/5 text-xs text-muted-foreground hover:text-primary transition-all"
                    >
                      <Plus className="w-3 h-3" />
                      <LayoutGrid className="w-3 h-3" />
                      Add horizontal level
                    </button>
                    <button onClick={() => addLevel("vertical")}
                      className="flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-dashed border-violet-200 hover:border-violet-400 hover:bg-violet-50 text-xs text-muted-foreground hover:text-violet-700 transition-all"
                    >
                      <Plus className="w-3 h-3" />
                      <List className="w-3 h-3" />
                      Add vertical level
                    </button>
                  </div>

                </motion.div>
              )}
            </AnimatePresence>
          </div>
        </div>
      </DndContext>
    </div>
  );
}
