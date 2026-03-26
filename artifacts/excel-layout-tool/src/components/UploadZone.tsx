import React, { useCallback } from "react";
import { useDropzone } from "react-dropzone";
import { FileSpreadsheet, UploadCloud, Loader2 } from "lucide-react";
import { motion } from "framer-motion";
import { cn } from "@/lib/utils";
import { useParseExcel } from "@workspace/api-client-react";

interface UploadZoneProps {
  onSuccess: (data: any) => void;
  onError: (error: string) => void;
}

export function UploadZone({ onSuccess, onError }: UploadZoneProps) {
  const { mutate: parseExcel, isPending } = useParseExcel();

  const onDrop = useCallback(
    (acceptedFiles: File[]) => {
      const file = acceptedFiles[0];
      if (!file) return;

      if (
        !file.name.endsWith(".xlsx") &&
        !file.name.endsWith(".xls") &&
        file.type !== "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" &&
        file.type !== "application/vnd.ms-excel"
      ) {
        onError("Please upload a valid Excel file (.xlsx or .xls)");
        return;
      }

      parseExcel(
        { data: { file } },
        {
          onSuccess: (data) => onSuccess(data),
          onError: (err: any) => onError(err.message || "Failed to parse file"),
        }
      );
    },
    [parseExcel, onSuccess, onError]
  );

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: {
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
      "application/vnd.ms-excel": [".xls"],
    },
    maxFiles: 1,
    disabled: isPending,
  });

  return (
    <motion.div
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      className="w-full max-w-2xl mx-auto mt-12"
    >
      <div
        {...getRootProps()}
        className={cn(
          "relative group cursor-pointer overflow-hidden rounded-3xl border-3 border-dashed p-12 text-center transition-all duration-300 ease-out",
          isDragActive
            ? "border-primary bg-primary/5 scale-[1.02]"
            : "border-border hover:border-primary/50 hover:bg-white bg-card shadow-sm hover:shadow-xl",
          isPending && "opacity-70 pointer-events-none"
        )}
      >
        <input {...getInputProps()} />
        
        <div className="absolute inset-0 bg-gradient-to-br from-primary/5 to-accent/5 opacity-0 group-hover:opacity-100 transition-opacity duration-500" />

        <div className="relative z-10 flex flex-col items-center justify-center space-y-6">
          <div className="relative">
            <div className="absolute inset-0 bg-primary/20 blur-2xl rounded-full scale-150 opacity-0 group-hover:opacity-100 transition-opacity duration-500" />
            <div className={cn(
              "p-5 rounded-2xl bg-gradient-to-b from-white to-gray-50 shadow-lg border border-gray-100 transition-transform duration-300",
              isDragActive ? "scale-110" : "group-hover:-translate-y-2"
            )}>
              {isPending ? (
                <Loader2 className="w-10 h-10 text-primary animate-spin" />
              ) : isDragActive ? (
                <UploadCloud className="w-10 h-10 text-primary" />
              ) : (
                <FileSpreadsheet className="w-10 h-10 text-slate-700" />
              )}
            </div>
          </div>

          <div className="space-y-2">
            <h3 className="text-2xl font-display font-bold text-foreground">
              {isPending ? "Analyzing Excel File..." : "Upload your Excel File"}
            </h3>
            <p className="text-muted-foreground max-w-sm mx-auto">
              {isDragActive
                ? "Drop it here to start processing"
                : "Drag & drop your .xlsx or .xls file here, or click to browse your computer."}
            </p>
          </div>
          
          {!isPending && (
            <div className="inline-flex items-center px-4 py-2 rounded-full bg-primary/10 text-primary text-sm font-semibold tracking-wide">
              Supports .xlsx & .xls
            </div>
          )}
        </div>
      </div>
    </motion.div>
  );
}
