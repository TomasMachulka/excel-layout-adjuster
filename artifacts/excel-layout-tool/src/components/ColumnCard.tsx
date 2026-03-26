import React from "react";
import { useSortable } from "@dnd-kit/sortable";
import { CSS } from "@dnd-kit/utilities";
import { GripVertical, Calendar, Hash, AlignLeft, Text, X } from "lucide-react";
import { cn } from "@/lib/utils";
import type { ColumnInfo } from "@workspace/api-client-react";

export type AppColumn = ColumnInfo & {
  levelId: string;
  headerOverride: string;
  dateFormat?: string;
  maxWidth?: number;
  wrapText?: boolean;
  span?: number;
};

interface ColumnCardProps {
  column: AppColumn;
  updateColumn: (key: string, updates: Partial<AppColumn>) => void;
  isAvailable?: boolean;
  compact?: boolean;
  onRemove?: () => void;
}

const TYPE_ICONS = {
  date: Calendar,
  number: Hash,
  text: AlignLeft,
  long_text: Text,
};

const TYPE_COLORS: Record<string, string> = {
  date: "bg-blue-100 text-blue-700",
  number: "bg-amber-100 text-amber-700",
  text: "bg-slate-100 text-slate-600",
  long_text: "bg-violet-100 text-violet-700",
};

export function ColumnCard({ column, updateColumn, isAvailable, compact, onRemove }: ColumnCardProps) {
  const { attributes, listeners, setNodeRef, transform, transition, isDragging } = useSortable({
    id: column.key,
    data: { type: "column" },
  });

  const style = { transform: CSS.Transform.toString(transform), transition };
  const Icon = TYPE_ICONS[column.detectedType as keyof typeof TYPE_ICONS] || AlignLeft;
  const typeColor = TYPE_COLORS[column.detectedType] || TYPE_COLORS.text;

  return (
    <div
      ref={setNodeRef}
      style={style}
      className={cn(
        "group relative flex flex-col gap-1.5 rounded-xl border bg-card shadow-sm transition-all select-none",
        compact ? "p-2" : "p-2.5",
        isDragging && "opacity-40 shadow-2xl scale-105 z-50 ring-2 ring-primary/60 border-transparent",
        !isDragging && "hover:shadow-md hover:border-primary/30"
      )}
    >
      <div className="flex items-center gap-1.5">
        <button
          {...attributes}
          {...listeners}
          className="flex-shrink-0 cursor-grab active:cursor-grabbing text-muted-foreground/40 hover:text-muted-foreground transition-colors touch-none"
          title="Drag to move"
        >
          <GripVertical className="w-3.5 h-3.5" />
        </button>

        <div className={cn("p-1 rounded flex-shrink-0", typeColor)} title={column.detectedType}>
          <Icon className="h-2.5 w-2.5" />
        </div>

        <div className="flex-1 min-w-0">
          {isAvailable ? (
            <span className="font-medium truncate block text-xs">{column.header}</span>
          ) : (
            <input
              type="text"
              value={column.headerOverride}
              onChange={(e) => updateColumn(column.key, { headerOverride: e.target.value })}
              onClick={(e) => e.stopPropagation()}
              onPointerDown={(e) => e.stopPropagation()}
              className="w-full bg-transparent border-b border-dashed border-transparent hover:border-border focus:border-primary focus:outline-none font-medium text-xs transition-colors"
              placeholder="Rename…"
            />
          )}
        </div>

        {!isAvailable && column.detectedType === "date" && !compact && (
          <select
            value={column.dateFormat || "DD-Mmm-YYYY"}
            onChange={(e) => updateColumn(column.key, { dateFormat: e.target.value })}
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => e.stopPropagation()}
            className="appearance-none bg-blue-50 border border-blue-200 text-[10px] rounded px-1.5 py-0.5 focus:outline-none cursor-pointer flex-shrink-0"
          >
            <option value="DD-Mmm-YYYY">01-Jan-2024</option>
            <option value="DD/MM/YYYY">DD/MM/YYYY</option>
            <option value="MM/DD/YYYY">MM/DD/YYYY</option>
            <option value="YYYY-MM-DD">YYYY-MM-DD</option>
          </select>
        )}

        {/* Remove from level — only when assigned, not in Available */}
        {onRemove && (
          <button
            onClick={(e) => { e.stopPropagation(); onRemove(); }}
            onPointerDown={(e) => e.stopPropagation()}
            className="flex-shrink-0 p-0.5 rounded text-muted-foreground/25 hover:text-destructive hover:bg-destructive/8 transition-colors opacity-0 group-hover:opacity-100"
            title="Return to Available"
          >
            <X className="w-3 h-3" />
          </button>
        )}
      </div>

      {!compact && column.sampleValues.filter(Boolean).length > 0 && (
        <p className="text-[10px] text-muted-foreground/60 truncate pl-6">
          {column.sampleValues.filter(Boolean).slice(0, 2).join(" · ")}
        </p>
      )}

      {!isAvailable && column.detectedType === "long_text" && !compact && (
        <div className="flex items-center gap-1.5 pl-6 pt-1 border-t border-border/30">
          <input
            type="number"
            placeholder="Max width"
            value={column.maxWidth || ""}
            onChange={(e) => updateColumn(column.key, { maxWidth: e.target.value ? Number(e.target.value) : undefined })}
            onPointerDown={(e) => e.stopPropagation()}
            className="w-20 bg-violet-50 border border-violet-200 text-[10px] rounded px-1.5 py-0.5 focus:outline-none"
          />
          <label className="flex items-center gap-1 text-[10px] text-muted-foreground cursor-pointer" onPointerDown={(e) => e.stopPropagation()}>
            <input
              type="checkbox"
              checked={column.wrapText ?? true}
              onChange={(e) => updateColumn(column.key, { wrapText: e.target.checked })}
              className="rounded border-border h-2.5 w-2.5"
            />
            Wrap
          </label>
        </div>
      )}
    </div>
  );
}
