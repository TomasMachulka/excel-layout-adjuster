import React, { useState } from "react";
import { UploadZone } from "@/components/UploadZone";
import { LayoutBuilder } from "@/components/LayoutBuilder";
import { suggestLevels } from "@/lib/suggestLevels";
import { ParsedExcel } from "@workspace/api-client-react";
import { AppColumn } from "@/components/ColumnCard";
import { FileSpreadsheet, ArrowLeft } from "lucide-react";
import { motion, AnimatePresence } from "framer-motion";

export default function Home() {
  const [parsedData, setParsedData] = useState<ParsedExcel | null>(null);
  const [initialColumns, setInitialColumns] = useState<AppColumn[]>([]);

  const handleUploadSuccess = (data: ParsedExcel) => {
    // Build AppColumns first (all in "available" temporarily)
    const base: AppColumn[] = data.columns.map((col) => ({
      ...col,
      levelId: "available",
      headerOverride: col.header,
      wrapText: true,
      dateFormat: col.detectedType === "date" ? "DD-Mmm-YYYY" : undefined,
    }));

    // Run smart suggest at portrait width by default
    const suggested = suggestLevels(base, "portrait");
    setInitialColumns(suggested);
    setParsedData(data);
  };

  const handleReset = () => {
    setParsedData(null);
    setInitialColumns([]);
  };

  return (
    <div className="min-h-screen bg-background relative overflow-x-hidden selection:bg-primary/20">
      <div className="fixed top-[-10%] left-[-10%] w-[40%] h-[40%] rounded-full bg-primary/5 blur-[120px] pointer-events-none" />
      <div className="fixed bottom-[-10%] right-[-10%] w-[30%] h-[30%] rounded-full bg-accent/5 blur-[100px] pointer-events-none" />

      {/* Header */}
      <header className="sticky top-0 z-50 bg-background/80 backdrop-blur-xl border-b border-border">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-14 flex items-center gap-3">
          <div className="p-1.5 bg-gradient-to-br from-primary to-accent rounded-xl shadow-sm">
            <FileSpreadsheet className="w-4 h-4 text-white" />
          </div>
          <h1 className="text-base font-bold text-foreground">Excel Layout Adjuster</h1>

          {parsedData && (
            <button
              onClick={handleReset}
              className="ml-auto flex items-center gap-1.5 text-xs text-muted-foreground hover:text-foreground transition-colors"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              Upload new file
            </button>
          )}
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-10 relative z-10">
        <AnimatePresence mode="wait">
          {!parsedData ? (
            <motion.div
              key="upload"
              initial={{ opacity: 0, scale: 0.97 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, y: -16, scale: 0.97 }}
              transition={{ duration: 0.25 }}
              className="flex flex-col items-center pt-8"
            >
              <div className="text-center space-y-3 mb-10">
                <h2 className="text-4xl md:text-5xl font-bold text-foreground leading-tight">
                  Format Excel for A4 Printing
                </h2>
                <p className="text-base text-muted-foreground max-w-xl mx-auto">
                  Upload a spreadsheet, then group columns into print levels — each level becomes a header+data row per record, perfectly sized for A4.
                </p>
              </div>
              <UploadZone onSuccess={handleUploadSuccess} onError={(err) => alert(err)} />
            </motion.div>
          ) : (
            <motion.div
              key="builder"
              initial={{ opacity: 0, y: 16 }}
              animate={{ opacity: 1, y: 0 }}
              transition={{ duration: 0.3 }}
            >
              <LayoutBuilder sessionId={parsedData.sessionId} initialColumns={initialColumns} previewRows={parsedData.previewRows} />
            </motion.div>
          )}
        </AnimatePresence>
      </main>
    </div>
  );
}
