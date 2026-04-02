/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useCallback } from 'react';
import { 
  Upload, 
  FileText, 
  Trash2, 
  Download, 
  BarChart3, 
  Table as TableIcon, 
  Loader2, 
  CheckCircle2,
  AlertCircle,
  ChevronRight,
  FileSpreadsheet
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import { GoogleGenAI } from "@google/genai";
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  Legend, 
  ResponsiveContainer,
  LineChart,
  Line
} from 'recharts';
import { cn } from './lib/utils';
import { PayrollData, MONTHS, CATEGORIES } from './types';

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

export default function App() {
  const [files, setFiles] = useState<{ file: File; status: 'idle' | 'processing' | 'done' | 'error'; data?: PayrollData[] }[]>([]);
  const [extractedData, setExtractedData] = useState<PayrollData[]>([]);
  const [activeTab, setActiveTab] = useState<'upload' | 'data' | 'dashboard'>('upload');
  const [isProcessingAll, setIsProcessingAll] = useState(false);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      const newFiles = Array.from(e.target.files).map(file => ({
        file,
        status: 'idle' as const
      }));
      setFiles(prev => [...prev, ...newFiles]);
    }
  };

  const processFile = async (fileIndex: number) => {
    const fileObj = files[fileIndex];
    if (!fileObj || fileObj.status === 'processing') return;

    setFiles(prev => prev.map((f, i) => i === fileIndex ? { ...f, status: 'processing' } : f));

    try {
      const file = fileObj.file;
      const reader = new FileReader();
      
      const fileData = await new Promise<string | ArrayBuffer>((resolve, reject) => {
        reader.onload = () => resolve(reader.result!);
        reader.onerror = reject;
        if (file.type.includes('image')) {
          reader.readAsDataURL(file);
        } else {
          reader.readAsArrayBuffer(file);
        }
      });

      let results: PayrollData[] = [];

      if (file.type.includes('image')) {
        // Process image with Gemini
        const base64Data = (fileData as string).split(',')[1];
        const response = await ai.models.generateContent({
          model: "gemini-3-flash-preview",
          contents: [
            {
              inlineData: {
                mimeType: file.type,
                data: base64Data
              }
            },
            {
              text: `Extrae los totales de esta nómina. 
              Identifica:
              1. Mes y Quincena (1ra o 2da).
              2. Categoría (Administrativo, Asignatura o PTC).
              3. Total Bruto (Honorarios/Pago/Total a Pagar).
              4. Retención ISR.
              5. Neto a Pagar.
              
              Responde estrictamente en formato JSON:
              {
                "month": "Nombre del mes",
                "fortnight": "1ra" o "2da",
                "category": "Administrativo" | "Asignatura" | "PTC",
                "totalGross": número,
                "totalISR": número,
                "totalNet": número
              }`
            }
          ]
        });

        const text = response.text || '';
        const jsonMatch = text.match(/\{[\s\S]*\}/);
        if (jsonMatch) {
          const parsed = JSON.parse(jsonMatch[0]);
          results.push({
            id: Math.random().toString(36).substr(2, 9),
            fileName: file.name,
            ...parsed,
            timestamp: Date.now()
          });
        }
      } else {
        // Process Excel
        const workbook = XLSX.read(fileData as ArrayBuffer, { type: 'buffer' });
        
        for (const sheetName of workbook.SheetNames) {
          const worksheet = workbook.Sheets[sheetName];
          const csv = XLSX.utils.sheet_to_csv(worksheet);
          
          const response = await ai.models.generateContent({
            model: "gemini-3-flash-preview",
            contents: `Analiza este CSV de una hoja de nómina llamada "${sheetName}" y extrae los totales finales.
            Archivo: ${file.name}
            
            CSV:
            ${csv.substring(0, 10000)} // Limit to avoid token issues
            
            Busca la fila de TOTALES. 
            Identifica:
            1. Mes y Quincena (del nombre del archivo o contenido).
            2. Categoría (Administrativo, Asignatura o PTC).
            3. Total Bruto.
            4. Retención ISR.
            5. Neto a Pagar.
            
            Responde estrictamente en formato JSON:
            {
              "month": "Nombre del mes",
              "fortnight": "1ra" o "2da",
              "category": "Administrativo" | "Asignatura" | "PTC",
              "totalGross": número,
              "totalISR": número,
              "totalNet": número
            }`
          });

          const text = response.text || '';
          const jsonMatch = text.match(/\{[\s\S]*\}/);
          if (jsonMatch) {
            const parsed = JSON.parse(jsonMatch[0]);
            results.push({
              id: Math.random().toString(36).substr(2, 9),
              fileName: `${file.name} (${sheetName})`,
              ...parsed,
              timestamp: Date.now()
            });
          }
        }
      }

      setFiles(prev => prev.map((f, i) => i === fileIndex ? { ...f, status: 'done', data: results } : f));
      setExtractedData(prev => [...prev, ...results]);
    } catch (error) {
      console.error("Error processing file:", error);
      setFiles(prev => prev.map((f, i) => i === fileIndex ? { ...f, status: 'error' } : f));
    }
  };

  const processAll = async () => {
    setIsProcessingAll(true);
    for (let i = 0; i < files.length; i++) {
      if (files[i].status === 'idle') {
        await processFile(i);
      }
    }
    setIsProcessingAll(false);
  };

  const removeFile = (index: number) => {
    const fileToRemove = files[index];
    if (fileToRemove.data) {
      const idsToRemove = fileToRemove.data.map(d => d.id);
      setExtractedData(prev => prev.filter(d => !idsToRemove.includes(d.id)));
    }
    setFiles(prev => prev.filter((_, i) => i !== index));
  };

  const exportToExcel = () => {
    const worksheet = XLSX.utils.json_to_sheet(extractedData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Nóminas Consolidadas");
    XLSX.writeFile(workbook, "Consolidado_Nominas_Anual.xlsx");
  };

  const chartData = useMemo(() => {
    const dataByMonth = MONTHS.map(month => {
      const monthData = extractedData.filter(d => d.month.toLowerCase().includes(month.toLowerCase()));
      return {
        name: month,
        Bruto: monthData.reduce((sum, d) => sum + d.totalGross, 0),
        ISR: monthData.reduce((sum, d) => sum + d.totalISR, 0),
        Neto: monthData.reduce((sum, d) => sum + d.totalNet, 0),
      };
    });
    return dataByMonth;
  }, [extractedData]);

  const categoryData = useMemo(() => {
    return CATEGORIES.map(cat => ({
      name: cat,
      value: extractedData.filter(d => d.category === cat).reduce((sum, d) => sum + d.totalNet, 0)
    }));
  }, [extractedData]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-indigo-600 p-2 rounded-lg">
              <FileSpreadsheet className="text-white w-6 h-6" />
            </div>
            <div>
              <h1 className="font-bold text-lg tracking-tight">Extractor de Nóminas IA</h1>
              <p className="text-xs text-slate-500 font-medium">Consolidación Anual Inteligente</p>
            </div>
          </div>
          
          <nav className="flex bg-slate-100 p-1 rounded-xl">
            <button 
              onClick={() => setActiveTab('upload')}
              className={cn(
                "px-4 py-1.5 rounded-lg text-sm font-medium transition-all flex items-center gap-2",
                activeTab === 'upload' ? "bg-white text-indigo-600 shadow-sm" : "text-slate-600 hover:text-slate-900"
              )}
            >
              <Upload size={16} /> Subir
            </button>
            <button 
              onClick={() => setActiveTab('data')}
              className={cn(
                "px-4 py-1.5 rounded-lg text-sm font-medium transition-all flex items-center gap-2",
                activeTab === 'data' ? "bg-white text-indigo-600 shadow-sm" : "text-slate-600 hover:text-slate-900"
              )}
            >
              <TableIcon size={16} /> Datos
            </button>
            <button 
              onClick={() => setActiveTab('dashboard')}
              className={cn(
                "px-4 py-1.5 rounded-lg text-sm font-medium transition-all flex items-center gap-2",
                activeTab === 'dashboard' ? "bg-white text-indigo-600 shadow-sm" : "text-slate-600 hover:text-slate-900"
              )}
            >
              <BarChart3 size={16} /> Dashboard
            </button>
          </nav>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 py-8">
        <AnimatePresence mode="wait">
          {activeTab === 'upload' && (
            <motion.div 
              key="upload"
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="space-y-8"
            >
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                {/* Upload Zone */}
                <div className="lg:col-span-1 space-y-6">
                  <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                    <h2 className="text-lg font-semibold mb-4">Cargar Archivos</h2>
                    <label className="group relative flex flex-col items-center justify-center w-full h-48 border-2 border-dashed border-slate-300 rounded-xl hover:border-indigo-400 hover:bg-indigo-50/30 transition-all cursor-pointer">
                      <div className="flex flex-col items-center justify-center pt-5 pb-6">
                        <div className="bg-indigo-100 p-3 rounded-full mb-3 group-hover:scale-110 transition-transform">
                          <Upload className="w-6 h-6 text-indigo-600" />
                        </div>
                        <p className="mb-2 text-sm text-slate-700 font-medium">
                          <span className="text-indigo-600">Haz clic</span> o arrastra
                        </p>
                        <p className="text-xs text-slate-500">Excel (.xlsx, .xls) o Imágenes</p>
                      </div>
                      <input type="file" className="hidden" multiple onChange={handleFileUpload} accept=".xlsx,.xls,image/*" />
                    </label>
                    
                    {files.length > 0 && (
                      <button 
                        onClick={processAll}
                        disabled={isProcessingAll || files.every(f => f.status === 'done')}
                        className="w-full mt-6 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-300 text-white py-3 rounded-xl font-semibold flex items-center justify-center gap-2 transition-all shadow-md shadow-indigo-200"
                      >
                        {isProcessingAll ? <Loader2 className="animate-spin" /> : <CheckCircle2 size={20} />}
                        {isProcessingAll ? 'Procesando...' : 'Procesar Todos'}
                      </button>
                    )}
                  </div>

                  <div className="bg-indigo-900 text-white p-6 rounded-2xl shadow-xl">
                    <h3 className="font-bold mb-2 flex items-center gap-2">
                      <AlertCircle size={18} /> Guía de Uso
                    </h3>
                    <ul className="text-sm text-indigo-100 space-y-3">
                      <li className="flex gap-2">
                        <span className="bg-indigo-700 w-5 h-5 rounded-full flex items-center justify-center text-xs shrink-0">1</span>
                        Sube las 24 nóminas del año (2 por mes).
                      </li>
                      <li className="flex gap-2">
                        <span className="bg-indigo-700 w-5 h-5 rounded-full flex items-center justify-center text-xs shrink-0">2</span>
                        La IA detectará automáticamente las hojas (Administrativo, Asignatura, PTC).
                      </li>
                      <li className="flex gap-2">
                        <span className="bg-indigo-700 w-5 h-5 rounded-full flex items-center justify-center text-xs shrink-0">3</span>
                        Revisa los totales extraídos en la pestaña "Datos".
                      </li>
                      <li className="flex gap-2">
                        <span className="bg-indigo-700 w-5 h-5 rounded-full flex items-center justify-center text-xs shrink-0">4</span>
                        Exporta el concentrado anual a Excel.
                      </li>
                    </ul>
                  </div>
                </div>

                {/* File List */}
                <div className="lg:col-span-2">
                  <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                    <div className="p-4 border-b border-slate-100 bg-slate-50/50 flex items-center justify-between">
                      <h2 className="font-semibold">Cola de Procesamiento ({files.length})</h2>
                      {files.length > 0 && (
                        <button 
                          onClick={() => setFiles([])}
                          className="text-xs text-red-500 hover:text-red-600 font-medium"
                        >
                          Limpiar Lista
                        </button>
                      )}
                    </div>
                    <div className="divide-y divide-slate-100 max-h-[600px] overflow-y-auto">
                      {files.length === 0 ? (
                        <div className="p-12 text-center">
                          <FileText className="w-12 h-12 text-slate-200 mx-auto mb-4" />
                          <p className="text-slate-400">No hay archivos seleccionados</p>
                        </div>
                      ) : (
                        files.map((f, i) => (
                          <div key={i} className="p-4 flex items-center justify-between hover:bg-slate-50 transition-colors">
                            <div className="flex items-center gap-3">
                              <div className={cn(
                                "p-2 rounded-lg",
                                f.file.type.includes('image') ? "bg-amber-100 text-amber-600" : "bg-emerald-100 text-emerald-600"
                              )}>
                                {f.file.type.includes('image') ? <Upload size={18} /> : <FileSpreadsheet size={18} />}
                              </div>
                              <div>
                                <p className="text-sm font-medium text-slate-800 truncate max-w-[200px] md:max-w-md">{f.file.name}</p>
                                <p className="text-xs text-slate-500">{(f.file.size / 1024).toFixed(1)} KB</p>
                              </div>
                            </div>
                            <div className="flex items-center gap-4">
                              {f.status === 'idle' && (
                                <button 
                                  onClick={() => processFile(i)}
                                  className="text-xs font-semibold text-indigo-600 hover:text-indigo-700 bg-indigo-50 px-3 py-1.5 rounded-lg"
                                >
                                  Procesar
                                </button>
                              )}
                              {f.status === 'processing' && (
                                <div className="flex items-center gap-2 text-xs text-indigo-600 font-medium">
                                  <Loader2 className="animate-spin w-4 h-4" /> Analizando...
                                </div>
                              )}
                              {f.status === 'done' && (
                                <div className="flex items-center gap-1 text-xs text-emerald-600 font-bold bg-emerald-50 px-2 py-1 rounded-lg">
                                  <CheckCircle2 size={14} /> Listo
                                </div>
                              )}
                              {f.status === 'error' && (
                                <div className="flex items-center gap-1 text-xs text-red-600 font-bold bg-red-50 px-2 py-1 rounded-lg">
                                  <AlertCircle size={14} /> Error
                                </div>
                              )}
                              <button 
                                onClick={() => removeFile(i)}
                                className="text-slate-400 hover:text-red-500 transition-colors"
                              >
                                <Trash2 size={18} />
                              </button>
                            </div>
                          </div>
                        ))
                      )}
                    </div>
                  </div>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'data' && (
            <motion.div 
              key="data"
              initial={{ opacity: 0, scale: 0.98 }}
              animate={{ opacity: 1, scale: 1 }}
              className="space-y-6"
            >
              <div className="flex items-center justify-between">
                <div>
                  <h2 className="text-2xl font-bold">Datos Extraídos</h2>
                  <p className="text-slate-500">Listado detallado de todas las extracciones realizadas.</p>
                </div>
                <button 
                  onClick={exportToExcel}
                  disabled={extractedData.length === 0}
                  className="bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-300 text-white px-6 py-2.5 rounded-xl font-semibold flex items-center gap-2 transition-all shadow-lg shadow-emerald-100"
                >
                  <Download size={18} /> Exportar Concentrado
                </button>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50 border-b border-slate-200">
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Mes / Quincena</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Categoría</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Total Bruto</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Retención ISR</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Neto a Pagar</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Archivo Origen</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {extractedData.length === 0 ? (
                        <tr>
                          <td colSpan={6} className="px-6 py-12 text-center text-slate-400">
                            No hay datos procesados aún.
                          </td>
                        </tr>
                      ) : (
                        extractedData.sort((a, b) => b.timestamp - a.timestamp).map((data) => (
                          <tr key={data.id} className="hover:bg-slate-50/50 transition-colors">
                            <td className="px-6 py-4">
                              <div className="flex items-center gap-2">
                                <span className="font-bold text-slate-900">{data.month}</span>
                                <span className="text-xs bg-slate-100 px-2 py-0.5 rounded-full text-slate-600">{data.fortnight}</span>
                              </div>
                            </td>
                            <td className="px-6 py-4">
                              <span className={cn(
                                "text-xs font-bold px-2.5 py-1 rounded-lg",
                                data.category === 'Administrativo' ? "bg-blue-100 text-blue-700" :
                                data.category === 'Asignatura' ? "bg-purple-100 text-purple-700" :
                                "bg-orange-100 text-orange-700"
                              )}>
                                {data.category}
                              </span>
                            </td>
                            <td className="px-6 py-4 font-mono text-sm">${data.totalGross.toLocaleString('es-MX', { minimumFractionDigits: 2 })}</td>
                            <td className="px-6 py-4 font-mono text-sm text-red-600">-${data.totalISR.toLocaleString('es-MX', { minimumFractionDigits: 2 })}</td>
                            <td className="px-6 py-4 font-mono text-sm font-bold text-emerald-600">${data.totalNet.toLocaleString('es-MX', { minimumFractionDigits: 2 })}</td>
                            <td className="px-6 py-4 text-xs text-slate-400 truncate max-w-[150px]">{data.fileName}</td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </motion.div>
          )}

          {activeTab === 'dashboard' && (
            <motion.div 
              key="dashboard"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="space-y-8"
            >
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                  <p className="text-sm font-medium text-slate-500 mb-1">Total Neto Anual</p>
                  <h3 className="text-3xl font-bold text-indigo-600">
                    ${extractedData.reduce((sum, d) => sum + d.totalNet, 0).toLocaleString('es-MX', { minimumFractionDigits: 2 })}
                  </h3>
                  <p className="text-xs text-slate-400 mt-2">Basado en {extractedData.length} registros</p>
                </div>
                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                  <p className="text-sm font-medium text-slate-500 mb-1">Retención Total ISR</p>
                  <h3 className="text-3xl font-bold text-red-500">
                    ${extractedData.reduce((sum, d) => sum + d.totalISR, 0).toLocaleString('es-MX', { minimumFractionDigits: 2 })}
                  </h3>
                  <p className="text-xs text-slate-400 mt-2">Impuestos acumulados</p>
                </div>
                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                  <p className="text-sm font-medium text-slate-500 mb-1">Promedio por Nómina</p>
                  <h3 className="text-3xl font-bold text-slate-800">
                    ${(extractedData.length > 0 ? extractedData.reduce((sum, d) => sum + d.totalNet, 0) / extractedData.length : 0).toLocaleString('es-MX', { minimumFractionDigits: 2 })}
                  </h3>
                  <p className="text-xs text-slate-400 mt-2">Costo promedio operativo</p>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                  <h3 className="font-bold mb-6 flex items-center gap-2">
                    <BarChart3 size={18} className="text-indigo-600" /> Tendencia Mensual (Neto)
                  </h3>
                  <div className="h-[300px] w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={chartData}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                        <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} />
                        <YAxis axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} />
                        <Tooltip 
                          contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                          formatter={(value: number) => [`$${value.toLocaleString()}`, '']}
                        />
                        <Bar dataKey="Neto" fill="#4f46e5" radius={[4, 4, 0, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm">
                  <h3 className="font-bold mb-6 flex items-center gap-2">
                    <ChevronRight size={18} className="text-indigo-600" /> Distribución por Categoría
                  </h3>
                  <div className="h-[300px] w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={categoryData} layout="vertical">
                        <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#f1f5f9" />
                        <XAxis type="number" hide />
                        <YAxis dataKey="name" type="category" axisLine={false} tickLine={false} tick={{ fontSize: 12, fill: '#64748b' }} />
                        <Tooltip 
                          contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                          formatter={(value: number) => [`$${value.toLocaleString()}`, 'Neto']}
                        />
                        <Bar dataKey="value" fill="#8b5cf6" radius={[0, 4, 4, 0]} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      <footer className="mt-12 py-8 border-t border-slate-200 bg-white">
        <div className="max-w-7xl mx-auto px-4 text-center">
          <p className="text-sm text-slate-500">© 2026 Extractor de Nóminas IA - Universidad Politécnica del Centro</p>
          <p className="text-xs text-slate-400 mt-1">Desarrollado con Inteligencia Artificial para optimización administrativa.</p>
        </div>
      </footer>
    </div>
  );
}
