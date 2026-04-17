import React, { useState, useMemo, useRef, useEffect } from 'react';
import { Upload, FileText, AlertTriangle, Download, Monitor, HardDrive, RefreshCw, FileSpreadsheet, Loader2 } from 'lucide-react';

export default function App() {
  const [data, setData] = useState(null);
  const [fileName, setFileName] = useState('');
  const [groupBy, setGroupBy] = useState('');
  const [headers, setHeaders] = useState([]);
  const [isScriptLoaded, setIsScriptLoaded] = useState(false);
  const fileInputRef = useRef(null);

  // Cargar librería SheetJS dinámicamente para poder leer archivos de Excel nativos
  useEffect(() => {
    if (window.XLSX) {
      setIsScriptLoaded(true);
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
    script.async = true;
    script.onload = () => setIsScriptLoaded(true);
    document.body.appendChild(script);
  }, []);

  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (!file || !isScriptLoaded) return;
    
    setFileName(file.name);
    const reader = new FileReader();
    
    reader.onload = (e) => {
      // Leer el archivo como un ArrayBuffer para que XLSX pueda procesarlo
      const buffer = new Uint8Array(e.target.result);
      const workbook = window.XLSX.read(buffer, { type: 'array' });
      
      // Obtener la primera hoja de trabajo
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      
      // Convertir a JSON
      const jsonData = window.XLSX.utils.sheet_to_json(worksheet, { defval: "" });
      
      if (jsonData.length > 0) {
        // Extraer todos los nombres de columnas dinámicamente
        const allKeys = new Set();
        jsonData.forEach(row => Object.keys(row).forEach(k => allKeys.add(k)));
        const extractedHeaders = Array.from(allKeys);
        
        setHeaders(extractedHeaders);
        setData(jsonData);
        
        // Intentar buscar automáticamente la columna de número de serie
        const defaultGroup = extractedHeaders.find(h => 
          h.toLowerCase().includes('serial') || h.toLowerCase().includes('serie')
        ) || extractedHeaders[0];
        
        setGroupBy(defaultGroup);
      } else {
        setData([]);
        setHeaders([]);
      }
    };
    
    reader.readAsArrayBuffer(file);
  };

  const triggerFileInput = () => {
    if (isScriptLoaded) fileInputRef.current.click();
  };

  // Procesamiento y agrupación dinámica
  const report = useMemo(() => {
    if (!data || data.length === 0 || !groupBy) return null;

    const groups = {};
    let totalValidRecords = 0;

    data.forEach(row => {
      let key = row[groupBy];
      
      // Ignorar valores genéricos o vacíos para evitar agrupar "falsos repetidos"
      if (typeof key === 'string') {
        const lowerKey = key.trim().toLowerCase();
        if (!lowerKey || lowerKey.includes('o.e.m') || lowerKey === 'default string' || lowerKey.includes('to be filled')) {
          return; 
        }
      } else if (key === null || key === undefined || key === '') {
        return;
      }

      totalValidRecords++;
      const groupKey = String(key).trim();
      
      if (!groups[groupKey]) groups[groupKey] = [];
      groups[groupKey].push(row);
    });

    const duplicateGroups = Object.entries(groups)
      .filter(([key, items]) => items.length > 1)
      .map(([key, items]) => ({ key, items }))
      .sort((a, b) => b.items.length - a.items.length);

    let extraLicenses = 0;
    duplicateGroups.forEach(group => {
      extraLicenses += (group.items.length - 1);
    });

    return { 
      duplicateGroups, 
      extraLicenses, 
      totalRecords: data.length,
      totalDuplicates: duplicateGroups.length
    };
  }, [data, groupBy]);

  const exportToExcel = () => {
    if (!report || report.duplicateGroups.length === 0 || !window.XLSX) return;
    
    const exportData = [];
    
    // Aplanar los datos y agregar un separador visual entre grupos
    report.duplicateGroups.forEach(group => {
      group.items.forEach(item => exportData.push(item));
      // Fila vacía para separar grupos en el Excel
      const emptyRow = {};
      headers.forEach(h => emptyRow[h] = "");
      exportData.push(emptyRow);
    });

    const ws = window.XLSX.utils.json_to_sheet(exportData, { header: headers });
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Duplicados");
    window.XLSX.writeFile(wb, `Auditoria_Duplicados.xlsx`);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 font-sans p-6">
      <div className="max-w-7xl mx-auto space-y-6">
        
        {/* Header */}
        <div className="flex flex-col md:flex-row justify-between items-start md:items-center bg-white p-6 rounded-xl shadow-sm border border-slate-200">
          <div>
            <h1 className="text-2xl font-bold text-slate-900 flex items-center gap-2">
              <Monitor className="text-blue-600" />
              Auditoría Universal de Licencias
            </h1>
            <p className="text-slate-500 mt-1">
              Identifica máquinas duplicadas en cualquier archivo (Excel/CSV) y sistema operativo.
            </p>
          </div>
          
          <div className="mt-4 md:mt-0 flex gap-3">
            <input 
              type="file" 
              accept=".csv, .xlsx, .xls" 
              className="hidden" 
              ref={fileInputRef} 
              onChange={handleFileUpload} 
            />
            <button 
              onClick={triggerFileInput}
              disabled={!isScriptLoaded}
              className="flex items-center gap-2 px-4 py-2 bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white rounded-lg transition-colors font-medium shadow-sm"
            >
              {!isScriptLoaded ? (
                <><Loader2 size={18} className="animate-spin" /> Preparando motor...</>
              ) : (
                <><Upload size={18} /> {fileName ? 'Cambiar Archivo' : 'Subir Excel / CSV'}</>
              )}
            </button>
          </div>
        </div>

        {!data && (
          <div className="bg-white border-2 border-dashed border-slate-300 rounded-xl p-16 text-center flex flex-col items-center justify-center text-slate-500">
            <FileSpreadsheet size={48} className="text-slate-300 mb-4" />
            <h3 className="text-xl font-semibold text-slate-700 mb-2">Sube tu reporte para comenzar</h3>
            <p className="max-w-md">Selecciona un archivo <strong>Excel (.xlsx, .xls)</strong> o CSV. La herramienta detectará automáticamente las columnas disponibles para el análisis.</p>
            <button 
              onClick={triggerFileInput}
              disabled={!isScriptLoaded}
              className="mt-6 flex items-center gap-2 px-6 py-2.5 bg-white border border-slate-300 hover:bg-slate-50 disabled:bg-slate-100 disabled:cursor-not-allowed text-slate-700 rounded-lg transition-colors font-medium shadow-sm"
            >
              Seleccionar Archivo Local
            </button>
          </div>
        )}

        {data && report && (
          <div className="space-y-6 animate-in fade-in duration-500">
            
            {/* Controles y Resumen */}
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <div className="bg-white p-5 rounded-xl shadow-sm border border-slate-200 flex flex-col justify-center">
                <span className="text-sm font-semibold text-slate-500 uppercase tracking-wider mb-2 flex items-center gap-1"><RefreshCw size={14}/> Criterio de Búsqueda</span>
                <select 
                  value={groupBy} 
                  onChange={(e) => setGroupBy(e.target.value)}
                  className="w-full bg-slate-50 border border-slate-300 text-slate-900 rounded-lg focus:ring-blue-500 focus:border-blue-500 block p-2.5 outline-none transition-colors"
                >
                  {headers.map(header => (
                    <option key={header} value={header}>{header}</option>
                  ))}
                </select>
              </div>

              <div className="bg-white p-5 rounded-xl shadow-sm border border-slate-200">
                <div className="flex items-center gap-3">
                  <div className="p-3 bg-blue-100 text-blue-600 rounded-lg">
                    <HardDrive size={24} />
                  </div>
                  <div>
                    <p className="text-sm text-slate-500 font-medium">Total Registros</p>
                    <p className="text-2xl font-bold text-slate-900">{report.totalRecords}</p>
                  </div>
                </div>
              </div>

              <div className="bg-white p-5 rounded-xl shadow-sm border border-slate-200">
                <div className="flex items-center gap-3">
                  <div className="p-3 bg-orange-100 text-orange-600 rounded-lg">
                    <Monitor size={24} />
                  </div>
                  <div>
                    <p className="text-sm text-slate-500 font-medium">Grupos Repetidos</p>
                    <p className="text-2xl font-bold text-slate-900">{report.totalDuplicates}</p>
                  </div>
                </div>
              </div>

              <div className="bg-rose-500 p-5 rounded-xl shadow-sm border border-rose-600 text-white relative overflow-hidden">
                <div className="absolute -right-4 -top-4 opacity-20">
                  <AlertTriangle size={100} />
                </div>
                <div className="relative z-10">
                  <p className="text-sm text-rose-100 font-medium">Licencias Extra Consumidas</p>
                  <p className="text-4xl font-black mt-1">{report.extraLicenses}</p>
                </div>
              </div>
            </div>

            {/* Lista de Duplicados */}
            <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden">
              <div className="p-5 border-b border-slate-200 flex justify-between items-center bg-slate-50">
                <h2 className="text-lg font-bold text-slate-800">Detalle de Conflictos</h2>
                <button 
                  onClick={exportToExcel}
                  disabled={report.duplicateGroups.length === 0}
                  className="flex items-center gap-2 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white rounded-lg transition-colors font-medium text-sm shadow-sm"
                >
                  <Download size={16} />
                  Exportar a Excel
                </button>
              </div>

              {report.duplicateGroups.length === 0 ? (
                <div className="p-12 text-center text-slate-500">
                  <div className="inline-flex items-center justify-center w-16 h-16 rounded-full bg-emerald-100 text-emerald-600 mb-4">
                    <svg className="w-8 h-8" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M5 13l4 4L19 7" /></svg>
                  </div>
                  <h3 className="text-lg font-medium text-slate-700">¡Todo en orden!</h3>
                  <p>No se encontraron máquinas duplicadas agrupando por el campo <strong>"{groupBy}"</strong>.</p>
                </div>
              ) : (
                <div className="divide-y divide-slate-200">
                  {report.duplicateGroups.map((group, index) => (
                    <div key={index} className="p-5 hover:bg-slate-50 transition-colors">
                      <div className="flex items-center justify-between mb-4">
                        <div className="flex items-center gap-2">
                          <span className="bg-rose-100 text-rose-700 text-xs font-bold px-2.5 py-1 rounded-full uppercase tracking-wide">
                            {group.items.length} Instalaciones
                          </span>
                          <span className="text-slate-600 font-medium">
                            {groupBy}: <span className="text-slate-900 font-bold">{group.key}</span>
                          </span>
                        </div>
                      </div>
                      
                      <div className="overflow-x-auto rounded-lg border border-slate-200">
                        {/* Tabla Dinámica: Se muestran todas las columnas que el archivo original posea */}
                        <table className="w-full text-left text-sm text-slate-600 whitespace-nowrap">
                          <thead className="bg-slate-100 text-xs uppercase text-slate-500">
                            <tr>
                              {headers.map(header => (
                                <th key={header} className="px-4 py-3 font-semibold">{header}</th>
                              ))}
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200 bg-white">
                            {group.items.map((item, idx) => (
                              <tr key={idx} className="hover:bg-slate-50">
                                {headers.map(header => (
                                  <td key={header} className="px-4 py-3">
                                    {item[header] !== undefined && item[header] !== null ? String(item[header]) : ''}
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}

      </div>
    </div>
  );
}
