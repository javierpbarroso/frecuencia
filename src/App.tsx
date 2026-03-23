import React, { useState, useRef, useCallback } from 'react';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, 
  LineChart, Line, AreaChart, Area, PieChart, Pie, Cell, LabelList
} from 'recharts';
import { 
  LayoutDashboard, 
  Activity, 
  Clock, 
  ChevronRight, 
  Menu, 
  X, 
  TrendingUp, 
  AlertCircle, 
  Users,
  Search,
  Bell,
  User,
  Download
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

import * as XLSX from 'xlsx';
import { toJpeg } from 'html-to-image';

// --- Utility ---
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

// --- Mock Data ---
const dataDia = [
  { name: 'Lun', valor: 45 },
  { name: 'Mar', valor: 52 },
  { name: 'Mie', valor: 38 },
  { name: 'Jue', valor: 65 },
  { name: 'Vie', valor: 48 },
  { name: 'Sab', valor: 25 },
  { name: 'Dom', valor: 15 },
];

const dataGEE = [
  { gee: 'GEE-001', invalida: 120, total: 1500 },
  { gee: 'GEE-002', invalida: 85, total: 1200 },
  { gee: 'GEE-003', invalida: 210, total: 1800 },
  { gee: 'GEE-004', invalida: 45, total: 900 },
  { gee: 'GEE-005', invalida: 150, total: 1600 },
];

const dataTiempo = [
  { gee: 'GEE-001', horas: 160 },
  { gee: 'GEE-002', horas: 145 },
  { gee: 'GEE-003', horas: 180 },
  { gee: 'GEE-004', horas: 120 },
  { gee: 'GEE-005', horas: 155 },
];

interface DataPunto {
  name: string;
  valor: number;
}

interface DataTiempoGEE {
  gee: string;
  horas: number;
}

interface InvalidFreqPoint {
  timestamp: Date;
  value: number;
}

interface GEERuntimePoint {
  sistema: string;
  start: Date;
  end: Date;
}

interface CoincidencePoint {
  timestamp: string;
  sistema: string;
  value: number;
}

// --- Components ---

const FileUploadTiempo = ({ onDataLoaded }: { onDataLoaded: (data: DataTiempoGEE[]) => void }) => {
  const [isDragging, setIsDragging] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);

  const processFile = async (file: File) => {
    setLoading(true);
    setError(null);
    
    try {
      if (!file || file.size === 0) {
        throw new Error("El archivo está vacío.");
      }

      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
      
      if (!workbook.SheetNames.length) {
        throw new Error("El archivo no contiene hojas.");
      }

      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet) as any[];

      if (jsonData.length === 0) {
        setError("El archivo está vacío o no tiene el formato correcto");
        setLoading(false);
        return;
      }

      const firstRow = jsonData[0];
      const keys = Object.keys(firstRow);
      
      const sistemaKey = keys.find(k => /sistema|gee|equipo|unit/i.test(k));
      const startKey = keys.find(k => /inicio|start|comienzo|desde/i.test(k));
      const endKey = keys.find(k => /fin|end|termino|hasta/i.test(k));

      if (!sistemaKey || !startKey || !endKey) {
        setError("No se encontraron las columnas necesarias. Asegúrate de tener: 'Sistema', 'Comienzo' y 'Fin'.");
        setLoading(false);
        return;
      }

      const groupedData: Record<string, number> = {};
      
      jsonData.forEach(row => {
        const sistema = row[sistemaKey];
        const start = new Date(row[startKey]);
        const end = new Date(row[endKey]);
        
        if (sistema && !isNaN(start.getTime()) && !isNaN(end.getTime())) {
          const diffMs = end.getTime() - start.getTime();
          const diffHours = diffMs / (1000 * 60 * 60);
          
          if (diffHours > 0) {
            groupedData[sistema] = (groupedData[sistema] || 0) + diffHours;
          }
        }
      });

      const chartData = Object.entries(groupedData).map(([gee, horas]) => ({
        gee,
        horas: parseFloat(horas.toFixed(2))
      }));

      if (chartData.length > 0) {
        onDataLoaded(chartData);
      } else {
        setError("No se pudieron calcular las horas. Verifica el formato de las fechas.");
      }
    } catch (err: any) {
      console.error(err);
      setError(err.message || "Error al procesar el archivo Excel.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="space-y-4">
      <div 
        onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={(e) => {
          e.preventDefault();
          setIsDragging(false);
          if (e.dataTransfer.files && e.dataTransfer.files[0]) {
            processFile(e.dataTransfer.files[0]);
          }
        }}
        className={cn(
          "border-2 border-dashed rounded-2xl p-8 transition-all flex flex-col items-center justify-center gap-4 cursor-pointer relative overflow-hidden",
          isDragging ? "border-indigo-500 bg-indigo-50" : "border-slate-200 bg-white hover:border-indigo-300",
          loading && "opacity-50 cursor-wait"
        )}
        onClick={() => !loading && document.getElementById('file-upload-tiempo')?.click()}
      >
        <input 
          id="file-upload-tiempo" 
          type="file" 
          className="hidden" 
          accept=".xlsx, .xls, .csv" 
          onChange={(e) => e.target.files && processFile(e.target.files[0])}
          disabled={loading}
        />
        
        {loading ? (
          <div className="flex flex-col items-center gap-2">
            <div className="w-8 h-8 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin"></div>
            <p className="text-sm font-medium text-slate-600">Procesando archivo...</p>
          </div>
        ) : (
          <>
            <div className="p-4 bg-emerald-50 rounded-full text-emerald-600">
              <Clock className="w-8 h-8" />
            </div>
            <div className="text-center">
              <p className="text-sm font-semibold text-slate-900">Cargar Tiempos de Funcionamiento</p>
              <p className="text-xs text-slate-500 mt-1">Columnas: Sistema, Comienzo, Fin</p>
            </div>
          </>
        )}
      </div>

      {error && (
        <motion.div 
          initial={{ opacity: 0, y: -10 }}
          animate={{ opacity: 1, y: 0 }}
          className="p-4 bg-rose-50 border border-rose-100 rounded-xl flex items-start gap-3 text-rose-700 text-sm"
        >
          <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
          <p>{error}</p>
        </motion.div>
      )}
    </div>
  );
};

const StatCard = ({ title, value, icon: Icon, trend }: { title: string, value: string, icon: any, trend?: string }) => (
  <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm hover:shadow-md transition-shadow">
    <div className="flex justify-between items-start mb-4">
      <div className="p-2 bg-slate-50 rounded-lg">
        <Icon className="w-5 h-5 text-slate-600" />
      </div>
      {trend && (
        <span className={cn(
          "text-xs font-medium px-2 py-1 rounded-full",
          trend.startsWith('+') ? "bg-emerald-50 text-emerald-600" : "bg-rose-50 text-rose-600"
        )}>
          {trend}
        </span>
      )}
    </div>
    <h3 className="text-slate-500 text-sm font-medium">{title}</h3>
    <p className="text-2xl font-bold text-slate-900 mt-1">{value}</p>
  </div>
);

const FileUpload = ({ onDataLoaded }: { onDataLoaded: (data: DataPunto[]) => void }) => {
  const [isDragging, setIsDragging] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);

  const processFile = async (file: File) => {
    setLoading(true);
    setError(null);
    
    try {
      if (!file || file.size === 0) {
        throw new Error("El archivo está vacío.");
      }

      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
      
      if (!workbook.SheetNames.length) {
        throw new Error("El archivo no contiene hojas.");
      }

      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet) as any[];

      if (jsonData.length === 0) {
        setError("El archivo está vacío o no tiene el formato correcto");
        setLoading(false);
        return;
      }

      // Detectar columnas dinámicamente
      const firstRow = jsonData[0];
      const keys = Object.keys(firstRow);
      
      // Priorizar 'Arrived On' como columna de fecha
      const dateKey = keys.find(k => /arrived\s*on/i.test(k)) || 
                      keys.find(k => /fecha|date|dia|day|time|hora/i.test(k));
      
      const valueKey = keys.find(k => 
        /frecuencia|valor|value|monto|total|count|cantidad/i.test(k)
      );

      if (!dateKey) {
        setError("No se encontró la columna 'Arrived On' o una columna de 'Fecha'. Asegúrate de que tu Excel tenga una columna llamada 'Arrived On'.");
        setLoading(false);
        return;
      }

      const groupedData: Record<string, number> = {};
      
      jsonData.forEach(row => {
        const rawDate = row[dateKey];
        const value = parseFloat(row[valueKey || ''] || 1);
        
        if (rawDate) {
          let dateStr = '';
          if (rawDate instanceof Date) {
            dateStr = `${rawDate.getDate()}/${rawDate.getMonth() + 1}`;
          } else if (typeof rawDate === 'number') {
            const date = XLSX.SSF.parse_date_code(rawDate);
            dateStr = `${date.d}/${date.m}`;
          } else {
            // Intentar limpiar la cadena si es algo como "2024-01-01 10:00:00"
            dateStr = rawDate.toString().split(' ')[0].split('T')[0];
            // Si el formato es DD/MM/YYYY o similar, intentar extraer DD/MM
            if (dateStr.includes('/')) {
              const parts = dateStr.split('/');
              if (parts.length >= 2) dateStr = `${parts[0]}/${parts[1]}`;
            } else if (dateStr.includes('-')) {
              const parts = dateStr.split('-');
              if (parts.length >= 3) dateStr = `${parts[2]}/${parts[1]}`; // YYYY-MM-DD -> DD/MM
            }
          }
          
          groupedData[dateStr] = (groupedData[dateStr] || 0) + value;
        }
      });

      const chartData = Object.entries(groupedData).map(([name, valor]) => ({
        name,
        valor
      }));

      // Ordenar por fecha si es posible (esto es básico, asume DD/MM)
      chartData.sort((a, b) => {
        const [da, ma] = a.name.split('/').map(Number);
        const [db, mb] = b.name.split('/').map(Number);
        if (ma !== mb) return ma - mb;
        return da - db;
      });

      if (chartData.length > 0) {
        onDataLoaded(chartData);
      } else {
        setError("No se pudieron procesar los datos. Verifica el formato de las fechas.");
      }
    } catch (err: any) {
      console.error(err);
      setError(err.message || "Error al procesar el archivo Excel.");
    } finally {
      setLoading(false);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      processFile(e.target.files[0]);
    }
  };

  return (
    <div className="space-y-4">
      <div 
        onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={(e) => {
          e.preventDefault();
          setIsDragging(false);
          if (e.dataTransfer.files && e.dataTransfer.files[0]) {
            processFile(e.dataTransfer.files[0]);
          }
        }}
        className={cn(
          "border-2 border-dashed rounded-2xl p-8 transition-all flex flex-col items-center justify-center gap-4 cursor-pointer relative overflow-hidden",
          isDragging ? "border-indigo-500 bg-indigo-50" : "border-slate-200 bg-white hover:border-indigo-300",
          loading && "opacity-50 cursor-wait"
        )}
        onClick={() => !loading && document.getElementById('file-upload')?.click()}
      >
        <input 
          id="file-upload" 
          type="file" 
          className="hidden" 
          accept=".xlsx, .xls, .csv" 
          onChange={handleFileChange}
          disabled={loading}
        />
        
        {loading ? (
          <div className="flex flex-col items-center gap-2">
            <div className="w-8 h-8 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin"></div>
            <p className="text-sm font-medium text-slate-600">Procesando archivo...</p>
          </div>
        ) : (
          <>
            <div className="p-4 bg-indigo-50 rounded-full text-indigo-600">
              <Activity className="w-8 h-8" />
            </div>
            <div className="text-center">
              <p className="text-sm font-semibold text-slate-900">Haz clic o arrastra tu archivo Excel</p>
              <p className="text-xs text-slate-500 mt-1">Soporta .xlsx, .xls y .csv</p>
            </div>
          </>
        )}
      </div>

      {error && (
        <motion.div 
          initial={{ opacity: 0, y: -10 }}
          animate={{ opacity: 1, y: 0 }}
          className="p-4 bg-rose-50 border border-rose-100 rounded-xl flex items-start gap-3 text-rose-700 text-sm"
        >
          <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
          <p>{error}</p>
        </motion.div>
      )}
    </div>
  );
};

const FrecuenciaInvalidaDia = ({ data, onDataUpdate }: { data: DataPunto[], onDataUpdate: (data: DataPunto[]) => void }) => {
  const totalInvalida = data.reduce((acc, curr) => acc + curr.valor, 0);
  const promedio = (totalInvalida / (data.length || 1)).toFixed(1);
  const maxVal = Math.max(...data.map(d => d.valor), 0);
  const chartRef = useRef<HTMLDivElement>(null);
  const [showConfirm, setShowConfirm] = useState(false);

  const exportAsJpeg = useCallback(() => {
    if (chartRef.current === null) {
      return;
    }

    toJpeg(chartRef.current, { backgroundColor: '#ffffff', quality: 0.95 })
      .then((dataUrl) => {
        const link = document.createElement('a');
        link.download = `analisis-frecuencia-${new Date().toISOString().split('T')[0]}.jpg`;
        link.href = dataUrl;
        link.click();
        setShowConfirm(false);
      })
      .catch((err) => {
        console.error('Error al exportar imagen:', err);
        setShowConfirm(false);
      });
  }, [chartRef]);

  return (
    <motion.div 
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      className="space-y-6"
    >
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <StatCard title="Total Invalida (Periodo)" value={totalInvalida.toString()} icon={AlertCircle} />
        <StatCard title="Promedio Diario" value={promedio} icon={TrendingUp} />
        <StatCard title="Pico Máximo" value={maxVal.toString()} icon={Activity} />
      </div>

      <FileUpload onDataLoaded={onDataUpdate} />
      
      <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
        <div className="flex justify-between items-center mb-6">
          <h2 className="text-lg font-semibold text-slate-900">Análisis de Frecuencia Invalida por Día</h2>
          <button 
            onClick={() => setShowConfirm(true)}
            className="flex items-center gap-2 px-4 py-2 bg-indigo-50 text-indigo-700 rounded-lg text-sm font-semibold hover:bg-indigo-100 transition-colors"
          >
            <Download className="w-4 h-4" />
            Exportar JPG
          </button>
        </div>
        <div ref={chartRef} className="h-[400px] w-full bg-white p-4">
          <ResponsiveContainer width="100%" height="100%">
            <LineChart data={data}>
              <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
              <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} />
              <YAxis axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} />
              <Tooltip 
                contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
              />
              <Line 
                type="monotone" 
                dataKey="valor" 
                name="Frecuencia Invalida" 
                stroke="#3b82f6" 
                strokeWidth={3} 
                dot={{ r: 6, fill: '#3b82f6', strokeWidth: 2, stroke: '#fff' }} 
                activeDot={{ r: 8, strokeWidth: 2, stroke: '#fff' }} 
              >
                <LabelList dataKey="valor" position="top" offset={10} style={{ fill: '#3b82f6', fontSize: 12, fontWeight: 'bold' }} />
              </Line>
            </LineChart>
          </ResponsiveContainer>
        </div>
      </div>

      <AnimatePresence>
        {showConfirm && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm">
            <motion.div 
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl p-6 max-w-sm w-full shadow-2xl border border-slate-100"
            >
              <div className="flex items-center gap-3 mb-4 text-indigo-600">
                <div className="p-2 bg-indigo-50 rounded-lg">
                  <Download className="w-6 h-6" />
                </div>
                <h3 className="text-lg font-bold text-slate-900">Confirmar Exportación</h3>
              </div>
              <p className="text-slate-600 text-sm mb-6">
                ¿Estás seguro de que deseas exportar el gráfico de Análisis de Frecuencia Invalida por Día como una imagen JPG?
              </p>
              <div className="flex gap-3">
                <button 
                  onClick={() => setShowConfirm(false)}
                  className="flex-1 px-4 py-2 bg-slate-100 text-slate-700 rounded-xl text-sm font-semibold hover:bg-slate-200 transition-colors"
                >
                  Cancelar
                </button>
                <button 
                  onClick={exportAsJpeg}
                  className="flex-1 px-4 py-2 bg-indigo-600 text-white rounded-xl text-sm font-semibold hover:bg-indigo-700 transition-colors shadow-lg shadow-indigo-200"
                >
                  Confirmar
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </motion.div>
  );
};

const FileUploadCombined = ({ onAnalysisComplete }: { onAnalysisComplete: (data: CoincidencePoint[]) => void }) => {
  const [fileFreq, setFileFreq] = useState<File | null>(null);
  const [fileTime, setFileTime] = useState<File | null>(null);
  const [startDate, setStartDate] = useState<string>('');
  const [endDate, setEndDate] = useState<string>('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const performAnalysis = async () => {
    if (!fileFreq || !fileTime) return;
    setLoading(true);
    setError(null);

    try {
      const readExcel = async (file: File): Promise<any[]> => {
        try {
          if (!file || file.size === 0) {
            throw new Error(`El archivo "${file.name}" está vacío o es inválido.`);
          }
          
          const buffer = await file.arrayBuffer();
          const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
          
          if (!workbook.SheetNames.length) {
            throw new Error(`El archivo "${file.name}" no contiene hojas de cálculo.`);
          }
          
          const worksheet = workbook.Sheets[workbook.SheetNames[0]];
          const data = XLSX.utils.sheet_to_json(worksheet);
          
          if (!data || data.length === 0) {
            throw new Error(`No se encontraron datos en la primera hoja de "${file.name}".`);
          }
          
          return data;
        } catch (err: any) {
          console.error("Error leyendo Excel:", err);
          throw new Error(err.message || `Error al leer el archivo "${file.name}". Asegúrate de que no esté abierto en otro programa.`);
        }
      };

      const [freqData, timeData] = await Promise.all([readExcel(fileFreq), readExcel(fileTime)]);

      const parseDate = (val: any): Date | null => {
        if (val instanceof Date) return val;
        if (typeof val === 'number') {
          // Excel serial date
          const d = XLSX.SSF.parse_date_code(val);
          return new Date(d.y, d.m - 1, d.d, d.H, d.M, d.S);
        }
        if (typeof val === 'string') {
          const d = new Date(val);
          return isNaN(d.getTime()) ? null : d;
        }
        return null;
      };

      const filterStart = startDate ? new Date(startDate) : null;
      const filterEnd = endDate ? new Date(endDate) : null;
      if (filterEnd) filterEnd.setHours(23, 59, 59, 999);

      // Parse Frequencies
      const invalidFreqs: InvalidFreqPoint[] = [];
      freqData.forEach((row, index) => {
        const keys = Object.keys(row);
        const dateKey = keys.find(k => /arrived\s*on/i.test(k)) || keys.find(k => /fecha|date/i.test(k));
        
        if (dateKey && row[dateKey]) {
          const timestamp = parseDate(row[dateKey]);
          if (timestamp) {
            // Apply filter
            if (filterStart && timestamp < filterStart) return;
            if (filterEnd && timestamp > filterEnd) return;

            invalidFreqs.push({
              timestamp,
              value: 1 // Cada fila de 'Arrived On' cuenta como 1 evento de frecuencia inválida
            });
          }
        }
      });

      if (invalidFreqs.length === 0) {
        throw new Error("No se pudieron encontrar fechas válidas en el archivo de Frecuencias (dentro del rango seleccionado). Verifica la columna 'Arrived On'.");
      }

      // Parse Runtimes
      const runtimes: GEERuntimePoint[] = [];
      timeData.forEach((row, index) => {
        const keys = Object.keys(row);
        const sistemaKey = keys.find(k => /sistema|gee|equipo/i.test(k));
        const startKey = keys.find(k => /inicio|start|comienzo/i.test(k));
        const endKey = keys.find(k => /fin|end/i.test(k));

        if (sistemaKey && startKey && endKey) {
          const start = parseDate(row[startKey]);
          const end = parseDate(row[endKey]);
          if (row[sistemaKey] && start && end) {
            // Apply filter
            // Si el periodo de trabajo se solapa con el rango seleccionado, lo incluimos
            if (filterStart && end < filterStart) return;
            if (filterEnd && start > filterEnd) return;

            runtimes.push({
              sistema: row[sistemaKey].toString(),
              start,
              end
            });
          }
        }
      });

      if (runtimes.length === 0) {
        throw new Error("No se pudieron encontrar datos válidos en el archivo de Tiempos (dentro del rango seleccionado). Verifica las columnas 'Sistema', 'Comienzo' y 'Fin'.");
      }

      // Cross-reference
      const coincidences: CoincidencePoint[] = [];
      invalidFreqs.forEach(freq => {
        runtimes.forEach(run => {
          if (freq.timestamp >= run.start && freq.timestamp <= run.end) {
            coincidences.push({
              timestamp: freq.timestamp.toLocaleString(),
              sistema: run.sistema,
              value: freq.value
            });
          }
        });
      });

      if (coincidences.length === 0) {
        setError("Análisis completado: No se encontraron coincidencias en el periodo seleccionado.");
      } else {
        onAnalysisComplete(coincidences);
      }
    } catch (err: any) {
      console.error(err);
      setError(err.message || "Error desconocido al procesar los archivos.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm space-y-6">
      <h3 className="text-lg font-semibold text-slate-900">Carga de Archivos para Análisis Cruzado</h3>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
        <div className="space-y-2">
          <label className="text-sm font-medium text-slate-700">Fecha Inicio (Opcional)</label>
          <input 
            type="date" 
            value={startDate}
            onChange={(e) => setStartDate(e.target.value)}
            className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-sm focus:ring-2 focus:ring-indigo-500"
          />
        </div>
        <div className="space-y-2">
          <label className="text-sm font-medium text-slate-700">Fecha Fin (Opcional)</label>
          <input 
            type="date" 
            value={endDate}
            onChange={(e) => setEndDate(e.target.value)}
            className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-sm focus:ring-2 focus:ring-indigo-500"
          />
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
        <div className="space-y-2">
          <label className="text-sm font-medium text-slate-700">1. Frecuencias Inválidas (ArrivedOn)</label>
          <div className={cn(
            "border-2 border-dashed rounded-xl p-4 text-center cursor-pointer transition-colors",
            fileFreq ? "border-indigo-500 bg-indigo-50" : "border-slate-200 hover:border-indigo-300"
          )} onClick={() => document.getElementById('input-freq')?.click()}>
            <input id="input-freq" type="file" className="hidden" accept=".xlsx,.xls,.csv" onChange={(e) => setFileFreq(e.target.files?.[0] || null)} />
            <Activity className={cn("w-6 h-6 mx-auto mb-2", fileFreq ? "text-indigo-600" : "text-slate-400")} />
            <p className="text-xs font-medium truncate">{fileFreq ? fileFreq.name : "Seleccionar archivo"}</p>
          </div>
        </div>
        <div className="space-y-2">
          <label className="text-sm font-medium text-slate-700">2. Tiempos Funcionamiento (Sistema, Comienzo, Fin)</label>
          <div className={cn(
            "border-2 border-dashed rounded-xl p-4 text-center cursor-pointer transition-colors",
            fileTime ? "border-emerald-500 bg-emerald-50" : "border-slate-200 hover:border-emerald-300"
          )} onClick={() => document.getElementById('input-time')?.click()}>
            <input id="input-time" type="file" className="hidden" accept=".xlsx,.xls,.csv" onChange={(e) => setFileTime(e.target.files?.[0] || null)} />
            <Clock className={cn("w-6 h-6 mx-auto mb-2", fileTime ? "text-emerald-600" : "text-slate-400")} />
            <p className="text-xs font-medium truncate">{fileTime ? fileTime.name : "Seleccionar archivo"}</p>
          </div>
        </div>
      </div>
      
      <button 
        disabled={!fileFreq || !fileTime || loading}
        onClick={performAnalysis}
        className="w-full py-3 bg-indigo-600 text-white rounded-xl font-semibold shadow-lg shadow-indigo-200 hover:bg-indigo-700 disabled:opacity-50 disabled:shadow-none transition-all flex items-center justify-center gap-2"
      >
        {loading ? <div className="w-5 h-5 border-2 border-white border-t-transparent rounded-full animate-spin" /> : <TrendingUp className="w-5 h-5" />}
        Iniciar Análisis Cruzado
      </button>

      {error && (
        <div className="p-4 bg-rose-50 border border-rose-100 rounded-xl flex items-start gap-3 text-rose-700 text-sm">
          <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
          <p>{error}</p>
        </div>
      )}
    </div>
  );
};

const FrecuenciaInvalidaGEE = ({ coincidences, onAnalysisComplete }: { coincidences: CoincidencePoint[], onAnalysisComplete: (data: CoincidencePoint[]) => void }) => {
  const totalCoincidences = coincidences.length;
  
  // Agrupar por sistema para el gráfico
  const groupedBySystem = coincidences.reduce((acc, curr) => {
    acc[curr.sistema] = (acc[curr.sistema] || 0) + 1;
    return acc;
  }, {} as Record<string, number>);

  const chartData = Object.entries(groupedBySystem).map(([name, value]) => ({ name, value }));

  return (
    <motion.div 
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      className="space-y-6"
    >
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <StatCard title="Coincidencias Totales" value={totalCoincidences.toString()} icon={AlertCircle} />
        <StatCard title="Sistemas Afectados" value={Object.keys(groupedBySystem).length.toString()} icon={Users} />
        <StatCard title="Estado Análisis" value={totalCoincidences > 0 ? "Completado" : "Pendiente"} icon={Activity} />
      </div>

      <FileUploadCombined onAnalysisComplete={onAnalysisComplete} />

      {coincidences.length > 0 && (
        <>
          <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
            <h2 className="text-lg font-semibold text-slate-900 mb-6">Distribución de Coincidencias por GEE</h2>
            <div className="h-[400px] w-full">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie
                    data={chartData}
                    cx="50%"
                    cy="50%"
                    labelLine={true}
                    label={({ name, value, percent }) => `${name}: ${value} (${(percent * 100).toFixed(0)}%)`}
                    outerRadius={120}
                    fill="#8884d8"
                    dataKey="value"
                    paddingAngle={5}
                  >
                    {chartData.map((entry, index) => (
                      <Cell key={`cell-${index}`} fill={['#ef4444', '#f59e0b', '#10b981', '#3b82f6', '#8b5cf6', '#ec4899', '#06b6d4'][index % 7]} />
                    ))}
                  </Pie>
                  <Tooltip 
                    contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                  />
                  <Legend verticalAlign="bottom" height={36}/>
                </PieChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="bg-white rounded-2xl border border-slate-100 shadow-sm overflow-hidden">
            <div className="p-6 border-b border-slate-100 flex justify-between items-center">
              <h2 className="text-lg font-semibold text-slate-900">Detalle de Coincidencias (Fecha y Hora)</h2>
              <button 
                onClick={() => {
                  const ws = XLSX.utils.json_to_sheet(coincidences);
                  const wb = XLSX.utils.book_new();
                  XLSX.utils.book_append_sheet(wb, ws, "Coincidencias");
                  XLSX.writeFile(wb, "analisis_coincidencias_gee.xlsx");
                }}
                className="flex items-center gap-2 px-4 py-2 bg-emerald-50 text-emerald-700 rounded-lg text-sm font-semibold hover:bg-emerald-100 transition-colors"
              >
                <LayoutDashboard className="w-4 h-4" />
                Exportar Excel
              </button>
            </div>
            <div className="overflow-x-auto max-h-[500px]">
              <table className="w-full text-left border-collapse sticky-header">
                <thead>
                  <tr className="bg-slate-50 sticky top-0 z-10">
                    <th className="px-6 py-4 text-xs font-semibold text-slate-500 uppercase tracking-wider bg-slate-50">Fecha y Hora</th>
                    <th className="px-6 py-4 text-xs font-semibold text-slate-500 uppercase tracking-wider bg-slate-50">Sistema (GEE)</th>
                    <th className="px-6 py-4 text-xs font-semibold text-slate-500 uppercase tracking-wider bg-slate-50">Valor Frecuencia</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {coincidences.map((coin, idx) => (
                    <tr key={idx} className="hover:bg-slate-50 transition-colors">
                      <td className="px-6 py-4 text-sm text-slate-600 font-medium">{coin.timestamp}</td>
                      <td className="px-6 py-4">
                        <span className="px-3 py-1 bg-indigo-50 text-indigo-700 rounded-full text-xs font-bold">
                          {coin.sistema}
                        </span>
                      </td>
                      <td className="px-6 py-4 text-sm text-slate-600 font-mono">{coin.value}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </motion.div>
  );
};

const CHART_COLORS = ['#10b981', '#3b82f6', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#ec4899', '#f97316'];

const TiempoTrabajadoGEE = ({ data, onDataUpdate }: { data: DataTiempoGEE[], onDataUpdate: (data: DataTiempoGEE[]) => void }) => {
  const totalHoras = data.reduce((acc, curr) => acc + curr.horas, 0);
  const promedio = (totalHoras / (data.length || 1)).toFixed(1);

  return (
    <motion.div 
      initial={{ opacity: 0, y: 20 }}
      animate={{ opacity: 1, y: 0 }}
      className="space-y-6"
    >
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <StatCard title="Horas Totales" value={`${totalHoras.toFixed(1)}h`} icon={Clock} />
        <StatCard title="Promedio x GEE" value={`${promedio}h`} icon={TrendingUp} />
        <StatCard title="GEE Analizados" value={data.length.toString()} icon={Activity} />
      </div>

      <FileUploadTiempo onDataLoaded={onDataUpdate} />

      <div className="bg-white p-6 rounded-2xl border border-slate-100 shadow-sm">
        <h2 className="text-lg font-semibold text-slate-900 mb-6">Tiempo Trabajado por GEE (Horas)</h2>
        <div className="h-[400px] w-full">
          <ResponsiveContainer width="100%" height="100%">
            <PieChart>
              <Pie
                data={data}
                cx="50%"
                cy="50%"
                labelLine={true}
                label={({ gee, horas, percent }) => `${gee}: ${horas}h (${(percent * 100).toFixed(0)}%)`}
                outerRadius={120}
                fill="#10b981"
                dataKey="horas"
                nameKey="gee"
                paddingAngle={5}
              >
                {data.map((entry, index) => (
                  <Cell key={`cell-${index}`} fill={['#10b981', '#3b82f6', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#06b6d4'][index % 7]} />
                ))}
              </Pie>
              <Tooltip 
                contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
              />
              <Legend verticalAlign="bottom" height={36}/>
            </PieChart>
          </ResponsiveContainer>
        </div>
      </div>
    </motion.div>
  );
};

export default function App() {
  const [activeTab, setActiveTab] = useState('dia');
  const [isSidebarOpen, setIsSidebarOpen] = useState(true);
  const [dataDiaState, setDataDiaState] = useState<DataPunto[]>(dataDia);
  const [dataTiempoState, setDataTiempoState] = useState<DataTiempoGEE[]>(dataTiempo);
  const [coincidencesState, setCoincidencesState] = useState<CoincidencePoint[]>([]);

  const menuItems = [
    { id: 'dia', label: 'Frecuencia Invalida x Dia', icon: Activity },
    { id: 'gee', label: 'Frecuencia Invalida con GEE', icon: AlertCircle },
    { id: 'tiempo', label: 'Tiempo Trabajado x GEE', icon: Clock },
  ];

  return (
    <div className="min-h-screen bg-slate-50 flex font-sans text-slate-900">
      {/* Sidebar */}
      <aside className={cn(
        "fixed inset-y-0 left-0 z-50 w-72 bg-white border-r border-slate-200 transition-transform duration-300 lg:relative lg:translate-x-0",
        !isSidebarOpen && "-translate-x-full lg:hidden"
      )}>
        <div className="p-6">
          <h1 className="font-bold text-xl tracking-tight leading-tight text-slate-900">
            Herramienta del <span className="text-indigo-600">CRD</span>
          </h1>
        </div>

        <nav className="mt-6 px-4 space-y-2">
          {menuItems.map((item) => (
            <button
              key={item.id}
              onClick={() => setActiveTab(item.id)}
              className={cn(
                "w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium transition-all",
                activeTab === item.id 
                  ? "bg-indigo-50 text-indigo-700 shadow-sm" 
                  : "text-slate-500 hover:bg-slate-50 hover:text-slate-900"
              )}
            >
              <item.icon className={cn("w-5 h-5", activeTab === item.id ? "text-indigo-600" : "text-slate-400")} />
              {item.label}
              {activeTab === item.id && (
                <motion.div layoutId="active-pill" className="ml-auto">
                  <ChevronRight className="w-4 h-4" />
                </motion.div>
              )}
            </button>
          ))}
        </nav>

        <div className="absolute bottom-0 left-0 right-0 p-6 border-t border-slate-100">
          <div className="flex items-center gap-3 p-3 rounded-xl bg-slate-50">
            <div className="w-10 h-10 rounded-full bg-indigo-100 flex items-center justify-center text-indigo-600">
              <User className="w-5 h-5" />
            </div>
            <div className="flex-1 min-w-0">
              <p className="text-sm font-semibold truncate">Analista ETECSA</p>
              <p className="text-xs text-slate-500 truncate">analista@etecsa.cu</p>
            </div>
          </div>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col min-w-0 overflow-hidden">
        {/* Header */}
        <header className="h-16 bg-white border-b border-slate-200 flex items-center justify-between px-6 sticky top-0 z-40">
          <div className="flex items-center gap-4">
            <button 
              onClick={() => setIsSidebarOpen(!isSidebarOpen)}
              className="p-2 hover:bg-slate-100 rounded-lg lg:hidden"
            >
              <Menu className="w-5 h-5" />
            </button>
            <h2 className="text-lg font-semibold text-slate-800">
              {menuItems.find(i => i.id === activeTab)?.label}
            </h2>
          </div>

          <div className="flex items-center gap-4">
            <div className="relative hidden md:block">
              <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
              <input 
                type="text" 
                placeholder="Buscar datos..." 
                className="pl-10 pr-4 py-2 bg-slate-50 border-none rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 w-64"
              />
            </div>
            <button className="p-2 hover:bg-slate-100 rounded-lg relative">
              <Bell className="w-5 h-5 text-slate-600" />
              <span className="absolute top-2 right-2 w-2 h-2 bg-rose-500 rounded-full border-2 border-white"></span>
            </button>
          </div>
        </header>

        {/* Content Area */}
        <div className="flex-1 overflow-y-auto p-6 md:p-10">
          <div className="max-w-6xl mx-auto">
            <AnimatePresence mode="wait">
              {activeTab === 'dia' && (
                <FrecuenciaInvalidaDia 
                  data={dataDiaState} 
                  onDataUpdate={setDataDiaState} 
                />
              )}
              {activeTab === 'gee' && (
                <FrecuenciaInvalidaGEE 
                  coincidences={coincidencesState} 
                  onAnalysisComplete={setCoincidencesState} 
                />
              )}
              {activeTab === 'tiempo' && (
                <TiempoTrabajadoGEE 
                  data={dataTiempoState} 
                  onDataUpdate={setDataTiempoState} 
                />
              )}
            </AnimatePresence>
          </div>
        </div>
      </main>
    </div>
  );
}

