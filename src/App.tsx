/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { 
  Upload, 
  FileSpreadsheet, 
  Table as TableIcon, 
  BrainCircuit, 
  Download, 
  X,
  ChevronRight,
  Info,
  Loader2,
  Copy as CopyIcon,
  Check as CheckIcon,
  Settings2 as SettingsIcon,
  ArrowRight as ArrowIcon,
  Plus as PlusIcon,
  Trash2 as TrashIcon,
  Zap as ZapIcon
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { analyzeExcelData } from './services/aiService';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

interface ExcelSheet {
  name: string;
  headers: string[];
  rows: any[];
}

interface ExcelData {
  sheets: ExcelSheet[];
  activeSheetIndex: number;
  fileInfo: {
    name: string;
    type: string;
    size: number;
  };
}

export default function App() {
  const [data, setData] = useState<ExcelData | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [analysis, setAnalysis] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [isCopying, setIsCopying] = useState(false);
  const [findText, setFindText] = useState("");
  const [replaceText, setReplaceText] = useState("");
  const [referenceName, setReferenceName] = useState("");
  const [rules, setRules] = useState<{find: string, replace: string}[]>(() => {
    try {
      const saved = localStorage.getItem('excel_rules');
      return saved ? JSON.parse(saved) : [];
    } catch (e) {
      console.error("Error loading rules from localStorage:", e);
      return [];
    }
  });

  const saveRules = (newRules: {find: string, replace: string}[]) => {
    setRules(newRules);
    localStorage.setItem('excel_rules', JSON.stringify(newRules));
  };

  const handleFileUpload = useCallback((file: File) => {
    console.log("File selected:", file.name, file.type, file.size);
    setLoading(true);
    const reader = new FileReader();
    
    reader.onerror = (err) => {
      console.error("FileReader error:", err);
      alert("Error al leer el archivo. Por favor, inténtalo de nuevo.");
      setLoading(false);
    };

    reader.onload = (e) => {
      try {
        const arrayBuffer = e.target?.result;
        if (!arrayBuffer) throw new Error("No array buffer");
        
        // Use array type for better compatibility with modern browsers
        const wb = XLSX.read(arrayBuffer, { 
          type: 'array',
          cellDates: true,
          cellNF: true,
          cellText: true
        });
        
        if (!wb.SheetNames || wb.SheetNames.length === 0) {
          throw new Error("El archivo no tiene hojas");
        }

        const sheets: ExcelSheet[] = wb.SheetNames.map(name => {
          const ws = wb.Sheets[name];
          // Try to get headers and rows more reliably
          const jsonData = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
          return {
            name,
            headers: (jsonData[0] as string[]) || [],
            rows: jsonData.slice(1)
          };
        }).filter(s => s.headers.length > 0);

        if (sheets.length > 0) {
          setData({
            sheets,
            activeSheetIndex: 0,
            fileInfo: {
              name: file.name,
              type: file.name.split('.').pop()?.toUpperCase() || 'EXCEL',
              size: file.size
            }
          });
        } else {
          alert("El archivo parece estar vacío o no tiene un formato tabular reconocido.");
        }
      } catch (error) {
        console.error("Error parsing Excel:", error);
        alert(`No se pudo procesar el archivo: ${error instanceof Error ? error.message : 'Error desconocido'}. Asegúrate de que sea un Excel (.xlsx, .xls) o CSV válido.`);
      } finally {
        setLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const loadSampleData = () => {
    const sampleSheets: ExcelSheet[] = [
      {
        name: "Ventas 2024",
        headers: ["ID", "Producto", "Categoría", "Precio", "Cantidad", "Fecha", "Región"],
        rows: [
          [1, "Laptop Pro", "Electrónica", 1200, 5, "2024-01-15", "Norte"],
          [2, "Monitor 4K", "Electrónica", 450, 12, "2024-01-16", "Sur"],
          [3, "Silla Ergonómica", "Muebles", 280, 8, "2024-01-17", "Este"],
          [4, "Teclado Mecánico", "Accesorios", 120, 25, "2024-01-18", "Oeste"],
          [5, "Mouse Inalámbrico", "Accesorios", 45, 40, "2024-01-19", "Norte"],
          [6, "Escritorio Elevable", "Muebles", 550, 3, "2024-01-20", "Sur"],
        ]
      },
      {
        name: "Inventario",
        headers: ["SKU", "Stock", "Proveedor", "Estado"],
        rows: [
          ["LP-001", 15, "TechCorp", "Disponible"],
          ["MN-002", 4, "VisionPlus", "Bajo Stock"],
          ["CH-003", 22, "OfficeDesign", "Disponible"],
        ]
      }
    ];
    setData({
      sheets: sampleSheets,
      activeSheetIndex: 0,
      fileInfo: {
        name: "ejemplo_ventas.xlsx",
        type: "XLSX",
        size: 15420
      }
    });
  };

  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) {
      const fileName = file.name.toLowerCase();
      if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls') || fileName.endsWith('.csv')) {
        handleFileUpload(file);
      } else {
        alert("Formato de archivo no soportado. Por favor, sube un archivo .xlsx, .xls o .csv");
      }
    }
  }, [handleFileUpload]);

  const onFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const fileName = file.name.toLowerCase();
      if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls') || fileName.endsWith('.csv')) {
        handleFileUpload(file);
      } else {
        alert("Formato de archivo no soportado. Por favor, selecciona un archivo .xlsx, .xls o .csv");
      }
      // Reset input value so the same file can be selected again
      e.target.value = '';
    }
  };

  const activeSheet = data?.sheets[data.activeSheetIndex];

  const handleAddRule = () => {
    if (!findText.trim()) return;
    const newRules = [...rules, { find: findText.trim(), replace: replaceText.trim() }];
    saveRules(newRules);
    setFindText("");
    setReplaceText("");
    setReferenceName("");
  };

  const handleRemoveRule = (index: number) => {
    const newRules = rules.filter((_, i) => i !== index);
    saveRules(newRules);
  };

  const handleApplyAllRules = () => {
    if (!data || !activeSheet || rules.length === 0) {
      alert("No hay reglas definidas para aplicar.");
      return;
    }

    const updatedSheets = data.sheets.map((sheet, idx) => {
      if (idx !== data.activeSheetIndex) return sheet;

      const updatedRows = sheet.rows.map(row => {
        const newRow = [...row];
        rules.forEach(rule => {
          // Check Column A (0) and Column I (8)
          if (String(newRow[0]).trim() === rule.find.trim()) {
            newRow[0] = rule.replace;
          }
          if (String(newRow[8]).trim() === rule.find.trim()) {
            newRow[8] = rule.replace;
          }
        });
        return newRow;
      });

      return { ...sheet, rows: updatedRows };
    });

    setData({ ...data, sheets: updatedSheets });
    alert(`Se han aplicado ${rules.length} reglas de reemplazo automáticamente.`);
  };

  const handleApplyRule = () => {
    if (!data || !activeSheet || !findText.trim()) return;

    const updatedSheets = data.sheets.map((sheet, idx) => {
      if (idx !== data.activeSheetIndex) return sheet;

      const updatedRows = sheet.rows.map(row => {
        const newRow = [...row];
        // Check Column A (0) and Column I (8)
        if (String(newRow[0]).trim() === findText.trim()) {
          newRow[0] = replaceText;
        }
        if (String(newRow[8]).trim() === findText.trim()) {
          newRow[8] = replaceText;
        }
        return newRow;
      });

      return { ...sheet, rows: updatedRows };
    });

    setData({ ...data, sheets: updatedSheets });
    alert(`Regla aplicada: Se ha reemplazado "${findText}" por "${replaceText}" en las columnas de código.`);
    setFindText("");
    setReplaceText("");
  };

  const handleCopySpecificData = async () => {
    if (!activeSheet) return;
    
    // We want to create a table with 2 columns: "Código" and "Cantidad"
    // Pair 1: Column A (0) and Column G (6)
    // Pair 2: Column I (8) and Column Q (16)
    const resultRows: string[][] = [];

    const isHeader = (val: string) => {
      const v = val.toUpperCase().trim();
      return v === "CÓDIGO" || v === "CODIGO" || v === "PEDIDO" || v === "CANTIDAD";
    };

    activeSheet.rows.forEach(row => {
      // Check Pair 1 (A and G)
      const codeA = row[0] ? String(row[0]).trim() : "";
      const qtyG = row[6] ? String(row[6]).trim() : "";
      if (codeA !== "" && qtyG !== "" && !isHeader(codeA) && !isHeader(qtyG)) {
        resultRows.push([codeA, qtyG]);
      }

      // Check Pair 2 (I and Q)
      const codeI = row[8] ? String(row[8]).trim() : "";
      const qtyQ = row[16] ? String(row[16]).trim() : "";
      if (codeI !== "" && qtyQ !== "" && !isHeader(codeI) && !isHeader(qtyQ)) {
        resultRows.push([codeI, qtyQ]);
      }
    });

    if (resultRows.length === 0) {
      alert("No se encontraron pares de código y cantidad válidos.");
      return;
    }

    // Format for clipboard (Tab separated for Excel) - No header line as requested
    const textToCopy = resultRows.map(row => row.join("\t")).join("\n");

    try {
      await navigator.clipboard.writeText(textToCopy);
      setIsCopying(true);
      setTimeout(() => setIsCopying(false), 2000);
    } catch (err) {
      console.error("Failed to copy:", err);
      alert("Error al copiar al portapapeles.");
    }
  };

  const handleAnalyze = async () => {
    if (!activeSheet || !data) return;
    setIsAnalyzing(true);
    const result = await analyzeExcelData(activeSheet.rows, data.fileInfo);
    setAnalysis(result || "No se pudo generar el análisis.");
    setIsAnalyzing(false);
  };

  const reset = () => {
    setData(null);
    setAnalysis(null);
  };

  return (
    <div className="min-h-screen bg-[#E4E3E0] text-[#141414] font-sans selection:bg-[#141414] selection:text-[#E4E3E0]">
      {/* Header */}
      <header className="border-b border-[#141414] p-6 flex justify-between items-center sticky top-0 bg-[#E4E3E0]/80 backdrop-blur-md z-50">
        <div className="flex items-center gap-3">
          <FileSpreadsheet className="w-8 h-8" />
          <h1 className="text-2xl font-serif italic font-semibold tracking-tight">Excel Intelligence</h1>
        </div>
        {data && (
          <button 
            onClick={reset}
            className="flex items-center gap-2 px-4 py-2 border border-[#141414] hover:bg-[#141414] hover:text-[#E4E3E0] transition-colors text-sm font-mono uppercase tracking-wider"
          >
            <X size={16} /> Nuevo Archivo
          </button>
        )}
      </header>

      <main className="max-w-7xl mx-auto p-6 md:p-12">
        <AnimatePresence mode="wait">
          {!data ? (
            <motion.div 
              key="upload"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="flex flex-col items-center justify-center min-h-[60vh]"
            >
              <div className="max-w-2xl w-full text-center space-y-8">
                <div className="space-y-4">
                  <h2 className="text-6xl font-serif italic leading-tight">
                    Transforma tus datos en <span className="underline decoration-1 underline-offset-8">conocimiento</span>.
                  </h2>
                  <p className="text-lg opacity-70 font-sans max-w-lg mx-auto">
                    Sube tu archivo Excel o CSV para visualizarlo al instante y obtener análisis profundos con Inteligencia Artificial.
                  </p>
                </div>

                <div 
                  onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
                  onDragLeave={() => setIsDragging(false)}
                  onDrop={onDrop}
                  className={cn(
                    "relative group border-2 border-dashed border-[#141414] p-16 transition-all duration-300 cursor-pointer",
                    isDragging ? "bg-[#141414] text-[#E4E3E0]" : "hover:bg-[#141414]/5"
                  )}
                >
                  <input 
                    type="file" 
                    onChange={onFileChange}
                    accept=".xlsx, .xls, .csv"
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                  />
                  <div className="flex flex-col items-center gap-4">
                    {loading ? (
                      <Loader2 className="w-12 h-12 animate-spin" />
                    ) : (
                      <Upload className={cn("w-12 h-12 transition-transform group-hover:-translate-y-1", isDragging && "animate-bounce")} />
                    )}
                    <div className="space-y-1">
                      <p className="text-xl font-medium">Arrastra tu archivo aquí</p>
                      <p className="text-sm opacity-60 font-mono uppercase">o haz clic para seleccionar</p>
                    </div>
                  </div>
                </div>

                <div className="flex flex-col items-center gap-6">
                  <button 
                    onClick={loadSampleData}
                    className="text-sm font-mono uppercase tracking-widest border-b border-[#141414] pb-1 hover:opacity-60 transition-opacity"
                  >
                    ¿No tienes un archivo? Cargar ejemplo
                  </button>
                  
                  <div className="flex justify-center gap-8 text-xs font-mono uppercase opacity-50">
                    <span className="flex items-center gap-2"><Info size={14} /> Soporta .XLSX, .XLS, .CSV</span>
                    <span className="flex items-center gap-2"><BrainCircuit size={14} /> Análisis IA Incluido</span>
                  </div>
                </div>
              </div>
            </motion.div>
          ) : (
            <motion.div 
              key="data"
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              className="space-y-12"
            >
              {/* Sheet Tabs - Removed from top */}

              {/* Stats / Info Bar */}
              <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
                <div className="border border-[#141414] p-6 bg-white/50 backdrop-blur-sm">
                  <p className="text-xs font-mono uppercase opacity-50 mb-1">Archivo</p>
                  <p className="text-xl font-serif italic truncate" title={data.fileInfo.name}>{data.fileInfo.name}</p>
                  <p className="text-[10px] font-mono opacity-40 mt-1">{data.fileInfo.type} • {(data.fileInfo.size / 1024).toFixed(1)} KB</p>
                </div>
                <div className="border border-[#141414] p-6 bg-white/50 backdrop-blur-sm">
                  <p className="text-xs font-mono uppercase opacity-50 mb-1">Hoja Actual</p>
                  <p className="text-2xl font-serif italic">{activeSheet?.name}</p>
                </div>
                <div className="border border-[#141414] p-6 bg-white/50 backdrop-blur-sm">
                  <p className="text-xs font-mono uppercase opacity-50 mb-1">Total de Filas</p>
                  <p className="text-2xl font-serif italic">{activeSheet?.rows.length}</p>
                </div>
                <div className="border border-[#141414] p-6 bg-white/50 backdrop-blur-sm">
                  <p className="text-xs font-mono uppercase opacity-50 mb-1">Columnas</p>
                  <p className="text-2xl font-serif italic">{activeSheet?.headers.length}</p>
                </div>
              </div>

              {/* Actions */}
              <div className="flex flex-wrap gap-4">
                <button 
                  onClick={handleAnalyze}
                  disabled={isAnalyzing}
                  className="flex items-center gap-3 px-8 py-4 bg-[#141414] text-[#E4E3E0] hover:opacity-90 transition-all disabled:opacity-50 font-medium text-lg group"
                >
                  {isAnalyzing ? (
                    <Loader2 className="w-5 h-5 animate-spin" />
                  ) : (
                    <BrainCircuit className="w-5 h-5 group-hover:scale-110 transition-transform" />
                  )}
                  {isAnalyzing ? "Analizando..." : "Generar Análisis con IA"}
                </button>
                
                <button 
                  className="flex items-center gap-3 px-8 py-4 border border-[#141414] hover:bg-[#141414] hover:text-[#E4E3E0] transition-all font-medium text-lg"
                  onClick={() => {
                    if (!activeSheet) return;
                    const ws = XLSX.utils.aoa_to_sheet([activeSheet.headers, ...activeSheet.rows]);
                    const wb = XLSX.utils.book_new();
                    XLSX.utils.book_append_sheet(wb, ws, activeSheet.name);
                    XLSX.writeFile(wb, `export_${activeSheet.name}.xlsx`);
                  }}
                >
                  <Download className="w-5 h-5" /> Exportar Copia
                </button>

                <button 
                  onClick={handleCopySpecificData}
                  className={cn(
                    "flex items-center gap-3 px-8 py-4 border border-[#217346] text-[#217346] hover:bg-[#217346] hover:text-white transition-all font-medium text-lg",
                    isCopying && "bg-[#217346] text-white"
                  )}
                >
                  {isCopying ? (
                    <CheckIcon className="w-5 h-5" />
                  ) : (
                    <CopyIcon className="w-5 h-5" />
                  )}
                  {isCopying ? "¡Copiado!" : "Copiar Códigos y Cantidades (A,I,G,Q)"}
                </button>
              </div>

              {/* Rule Manager */}
              <div className="border border-[#141414] bg-white p-8 shadow-lg space-y-8">
                <div className="flex items-center justify-between">
                  <div className="flex items-center gap-3">
                    <SettingsIcon className="w-6 h-6" />
                    <h3 className="text-xl font-serif italic font-bold">Diccionario de Reglas Automáticas</h3>
                  </div>
                  {rules.length > 0 && (
                    <button 
                      onClick={handleApplyAllRules}
                      className="flex items-center gap-2 px-6 py-3 bg-[#217346] text-white hover:opacity-90 transition-all font-bold text-sm uppercase tracking-widest shadow-lg animate-pulse hover:animate-none"
                    >
                      <ZapIcon size={16} /> Aplicar Todas las Reglas ({rules.length})
                    </button>
                  )}
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-2 gap-12">
                  {/* Add Rule Form */}
                  <div className="space-y-6">
                    <p className="text-sm opacity-60 font-sans">
                      Añade reglas al diccionario. El sistema las recordará incluso si cierras la aplicación.
                    </p>
                    <div className="flex flex-col gap-4">
                      <div className="space-y-2">
                        <label className="text-[10px] font-mono uppercase opacity-50">Código Original</label>
                        <input 
                          type="text" 
                          value={findText}
                          onChange={(e) => {
                            setFindText(e.target.value);
                            if (e.target.value === "") setReferenceName("");
                          }}
                          placeholder="Ej: COD-123"
                          className="w-full p-3 border border-[#CCC] font-mono text-sm focus:outline-none focus:border-[#141414]"
                        />
                        {referenceName && (
                          <div className="bg-[#E9F1FD] border border-[#B8D4F2] p-3 text-sm font-sans text-[#141414]">
                            <span className="font-bold text-[#217346] uppercase text-[10px] tracking-widest block mb-1">Referencia (Nombre)</span>
                            {referenceName}
                          </div>
                        )}
                      </div>
                      <div className="space-y-2">
                        <label className="text-[10px] font-mono uppercase opacity-50">Nuevo Código</label>
                        <input 
                          type="text" 
                          value={replaceText}
                          onChange={(e) => setReplaceText(e.target.value)}
                          placeholder="Ej: COD-NUEVO"
                          className="w-full p-3 border border-[#CCC] font-mono text-sm focus:outline-none focus:border-[#141414]"
                        />
                      </div>
                      <button 
                        onClick={handleAddRule}
                        disabled={!findText.trim()}
                        className="flex items-center justify-center gap-2 w-full py-4 bg-[#141414] text-[#E4E3E0] hover:opacity-90 transition-all disabled:opacity-30 font-bold uppercase text-xs tracking-widest"
                      >
                        <PlusIcon size={16} /> Añadir al Diccionario
                      </button>
                    </div>
                  </div>

                  {/* Rules List */}
                  <div className="space-y-4">
                    <p className="text-[10px] font-mono uppercase opacity-50">Reglas Guardadas</p>
                    <div className="border border-[#CCC] max-h-[300px] overflow-auto divide-y divide-[#CCC]">
                      {rules.length === 0 ? (
                        <div className="p-8 text-center opacity-30 italic text-sm">
                          No hay reglas guardadas aún.
                        </div>
                      ) : (
                        rules.map((rule, i) => (
                          <div key={i} className="flex items-center justify-between p-4 hover:bg-[#F9F9F9] group">
                            <div className="flex items-center gap-4 font-mono text-sm">
                              <span className="text-[#666]">{rule.find}</span>
                              <ArrowIcon size={14} className="opacity-30" />
                              <span className="font-bold text-[#217346]">{rule.replace}</span>
                            </div>
                            <button 
                              onClick={() => handleRemoveRule(i)}
                              className="p-2 text-red-500 opacity-0 group-hover:opacity-100 hover:bg-red-50 transition-all rounded"
                            >
                              <TrashIcon size={16} />
                            </button>
                          </div>
                        ))
                      )}
                    </div>
                  </div>
                </div>
              </div>

              {/* Analysis Section */}
              {analysis && (
                <motion.div 
                  initial={{ opacity: 0, height: 0 }}
                  animate={{ opacity: 1, height: 'auto' }}
                  className="border-l-4 border-[#141414] bg-white p-8 shadow-xl"
                >
                  <div className="flex items-center gap-3 mb-6">
                    <BrainCircuit className="w-6 h-6" />
                    <h3 className="text-xl font-serif italic font-bold">Análisis de Inteligencia Artificial</h3>
                  </div>
                  <div className="prose prose-slate max-w-none font-sans leading-relaxed whitespace-pre-wrap text-lg">
                    {analysis}
                  </div>
                </motion.div>
              )}

              {/* Data Table */}
              <div className="space-y-4">
                <div className="flex items-center justify-between">
                  <div className="flex items-center gap-2">
                    <TableIcon size={20} />
                    <h3 className="text-sm font-mono uppercase tracking-widest">Vista Previa (Estilo Excel)</h3>
                  </div>
                  <p className="text-[10px] font-mono opacity-50">MÁXIMO 100 FILAS EN VISTA PREVIA</p>
                </div>
                
                <div className="relative border border-[#141414] shadow-2xl bg-[#F3F3F3] overflow-hidden group">
                  <div className="overflow-auto max-h-[600px] scrollbar-thin scrollbar-thumb-[#141414] scrollbar-track-transparent">
                    <table className="w-full text-left border-collapse table-auto bg-white">
                      <thead className="sticky top-0 z-30">
                        {/* Column Letters Row (Excel Style) */}
                        <tr className="bg-[#E6E6E6] text-[#444] h-8">
                          <th className="border border-[#CCC] w-12 bg-[#E6E6E6] sticky left-0 z-40"></th>
                          {activeSheet?.headers.map((_, i) => (
                            <th key={i} className="border border-[#CCC] text-[10px] font-mono text-center min-w-[100px] font-normal">
                              {String.fromCharCode(65 + (i % 26)) + (i >= 26 ? Math.floor(i / 26) : '')}
                            </th>
                          ))}
                        </tr>
                        {/* Headers Row */}
                        <tr className="bg-[#F2F2F2] text-[#141414] h-10">
                          <th className="border border-[#CCC] w-12 text-center text-[10px] font-mono sticky left-0 z-40 bg-[#F2F2F2]">0</th>
                          {activeSheet?.headers.map((header, i) => (
                            <th key={i} className="p-2 border border-[#CCC] text-xs font-bold bg-[#F2F2F2] whitespace-nowrap">
                              {header || `Columna ${i + 1}`}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {activeSheet?.rows.slice(0, 100).map((row, rowIndex) => (
                          <tr key={rowIndex} className="h-8 hover:bg-[#E9F1FD] transition-colors group/row">
                            <td className="border border-[#CCC] text-[10px] font-mono text-center bg-[#E6E6E6] sticky left-0 z-20 text-[#666]">
                              {rowIndex + 1}
                            </td>
                            {activeSheet.headers.map((_, colIndex) => (
                              <td 
                                key={colIndex} 
                                onClick={() => {
                                  if (row[colIndex] !== undefined) {
                                    setFindText(String(row[colIndex]).trim());
                                    
                                    // Set reference name based on column
                                    let refName = "";
                                    if (colIndex === 0 && row[2] !== undefined) { // Col 1 (A) -> Col 3 (C)
                                      refName = String(row[2]).trim();
                                    } else if (colIndex === 8 && row[11] !== undefined) { // Col 9 (I) -> Col 12 (L)
                                      refName = String(row[11]).trim();
                                    }
                                    setReferenceName(refName);

                                    // Scroll to the rule manager
                                    window.scrollTo({ top: 0, behavior: 'smooth' });
                                  }
                                }}
                                className="p-2 border border-[#CCC] text-xs font-sans focus:bg-white focus:outline-2 focus:outline-[#217346] relative break-words min-w-[100px] max-w-[500px] cursor-pointer hover:bg-[#D4E4F7]"
                                tabIndex={0}
                                title="Clic para añadir al diccionario"
                              >
                                {row[colIndex] !== undefined ? String(row[colIndex]) : ''}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* Sheet Tabs at Bottom (Excel Style) */}
                {data.sheets.length > 1 && (
                  <div className="flex bg-[#E6E6E6] border border-[#141414] border-t-0 overflow-x-auto no-scrollbar">
                    <div className="flex items-center px-4 border-r border-[#CCC] bg-[#F3F3F3]">
                      <ChevronRight size={14} className="rotate-180 opacity-30" />
                      <ChevronRight size={14} className="opacity-30" />
                    </div>
                    {data.sheets.map((sheet, i) => (
                      <button
                        key={i}
                        onClick={() => setData({ ...data, activeSheetIndex: i })}
                        className={cn(
                          "px-6 py-2 text-xs font-sans transition-all whitespace-nowrap border-r border-[#CCC] relative",
                          data.activeSheetIndex === i 
                            ? "bg-white text-[#217346] font-bold after:absolute after:bottom-0 after:left-0 after:right-0 after:h-[3px] after:bg-[#217346]" 
                            : "hover:bg-white/50 text-[#444]"
                        )}
                      >
                        {sheet.name}
                      </button>
                    ))}
                  </div>
                )}

                {activeSheet && activeSheet.rows.length > 100 && (
                  <div className="p-4 text-center border border-[#141414] border-t-0 bg-[#141414]/5">
                    <p className="text-[10px] font-mono uppercase opacity-60">
                      Mostrando las primeras 100 filas de {activeSheet.rows.length}
                    </p>
                  </div>
                )}
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Footer */}
      <footer className="mt-24 border-t border-[#141414] p-12 text-center space-y-4">
        <p className="text-sm font-mono uppercase tracking-widest opacity-40">Excel Intelligence Engine v1.0</p>
        <div className="flex justify-center gap-6">
          <a href="#" className="hover:underline text-xs font-mono uppercase opacity-60">Documentación</a>
          <a href="#" className="hover:underline text-xs font-mono uppercase opacity-60">Privacidad</a>
          <a href="#" className="hover:underline text-xs font-mono uppercase opacity-60">Soporte</a>
        </div>
      </footer>
    </div>
  );
}
