import React, { useState, useMemo, useRef, useEffect } from 'react';
import { 
  Upload, FileText, AlertTriangle, Download, Monitor, 
  HardDrive, RefreshCw, FileSpreadsheet, Loader2, Info, 
  Sun, Moon, Heart 
} from 'lucide-react';

export default function App() {
  const [data, setData] = useState(null);
  const [fileName, setFileName] = useState('');
  const [groupBy, setGroupBy] = useState('');
  const [headers, setHeaders] = useState([]);
  const [isScriptLoaded, setIsScriptLoaded] = useState(false);
  const [darkMode, setDarkMode] = useState(false);
  const fileInputRef = useRef(null);

  // Cargar librería SheetJS dinámicamente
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
      const buffer = new Uint8Array(e.target.result);
      const workbook = window.XLSX.read(buffer, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const jsonData = window.XLSX.utils.sheet_to_json(worksheet, { defval: "" });
      
      if (jsonData.length > 0) {
        const allKeys = new Set();
        jsonData.forEach(row => Object.keys(row).forEach(k => allKeys.add(k)));
        const extractedHeaders = Array.from(allKeys);
        
        setHeaders(extractedHeaders);
        setData(jsonData);
        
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

  const report = useMemo(() => {
    if (!data || data.length === 0 || !groupBy) return null;

    const groups = {};
    data.forEach(row => {
      let key = row[groupBy];
      if (typeof key === 'string') {
        const lowerKey = key.trim().toLowerCase();
        if (!lowerKey || lowerKey.includes('o.e.m') || lowerKey === 'default string' || lowerKey.includes('to be filled')) {
          return; 
        }
      } else if (key === null || key === undefined || key === '') {
        return;
      }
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
    report.duplicateGroups.forEach(group => {
      group.items.forEach(item => exportData.push(item));
      const emptyRow = {};
      headers.forEach(h => emptyRow[h] = "");
      exportData.push(emptyRow);
    });
    const ws = window.XLSX.utils.json_to_sheet(exportData, { header: headers });
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Duplicados");
    window.XLSX.writeFile(wb, `Auditoria_Duplicados.xlsx`);
  };

  const themeClasses = {
    bg: darkMode ? 'bg-slate-900' : 'bg-slate-50',
    card: darkMode ? 'bg-slate-800 border-slate-700' : 'bg-white border-slate-200',
    text: darkMode ? 'text-slate-100' : 'text-slate-800',
    textMuted: darkMode ? 'text-slate-400' : 'text-slate-500',
    input: darkMode ? 'bg-slate-700 border-slate-600 text-white' : 'bg-slate-50 border-slate-300 text-slate-900',
    tableHead: darkMode ? 'bg-slate-700/50 text-slate-300' : 'bg-slate-100 text-slate-500',
    tableBorder: darkMode ? 'border-slate-700' : 'border-slate-200',
    hover: darkMode ? 'hover:bg-slate-700/30' : 'hover:bg-slate-50'
  };

  return (
    <div className={`min-h-screen transition-colors duration-300 ${themeClasses.bg} ${themeClasses.text} font-sans p-6`}>
      <div className="max-w-7xl mx-auto space-y-6 flex flex-col min-h-[90vh]">
        
        {/* Header */}
        <div className={`flex flex-col md:flex-row justify-between items-start md:items-center p-6 rounded-xl shadow-sm border ${themeClasses.card}`}>
          <div>
            <h1 className={`text-2xl font-bold flex items-center gap-2 ${darkMode ? 'text-white' : 'text-slate-900'}`}>
              <Monitor className="text-blue-500" />
              Auditoría Universal de Licencias
            </h1>
            <p className={`${themeClasses.textMuted} mt-1`}>
              Identifica máquinas duplicadas en cualquier reporte de inventario.
            </p>
          </div>
          
          <div className="mt-4 md:mt-0 flex items-center gap-3">
            <button 
              onClick={() => setDarkMode(!darkMode)}
              className={`p-2.5 rounded-lg border transition-colors ${themeClasses.card} hover:bg-blue-500 hover:text-white`}
              title="Cambiar tema"
            >
              {darkMode ? <Sun size={20} /> : <Moon size={20} />}
            </button>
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
              className="flex items-center gap-2 px-4 py-2 bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white rounded-lg transition-colors font-medium shadow-md shadow-blue-500/20"
            >
              {!isScriptLoaded ? (
                <><Loader2 size={18} className="animate-spin" /> Cargando...</>
              ) : (
                <><Upload size={18} /> {fileName ? 'Cambiar Archivo' : 'Subir Excel / CSV'}</>
              )}
            </button>
          </div>
        </div>

        {!data && (
          <div className={`border-2 border-dashed rounded-xl p-16 text-center flex flex-col items-center justify-center ${darkMode ? 'border-slate-700 text-slate-500' : 'border-slate-300 text-slate-500'} flex-grow`}>
            <FileSpreadsheet size={48} className="opacity-20 mb-4" />
            <h3 className="text-xl font-semibold mb-2">Sube tu reporte para comenzar</h3>
            <p className="max-w-md">La herramienta detectará automáticamente las columnas y buscará registros repetidos por Hardware ID o Serial.</p>
            <button 
              onClick={triggerFileInput}
              className={`mt-6 flex items-center gap-2 px-6 py-2.5 rounded-lg border transition-colors font-medium shadow-sm ${themeClasses.card} hover:bg-blue-600 hover:text-white hover:border-blue-600`}
            >
              Seleccionar Archivo Local
            </button>
          </div>
        )}

        {data && report && (
          <div className="space-y-6 animate-in fade-in duration-500 flex-grow">
            
            {/* Controles y Resumen */}
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <div className={`p-5 rounded-xl shadow-sm border flex flex-col justify-center ${themeClasses.card}`}>
                <span className={`text-xs font-semibold uppercase tracking-wider mb-2 flex items-center gap-1 ${themeClasses.textMuted}`}><RefreshCw size={14}/> Agrupar por</span>
                <select 
                  value={groupBy} 
                  onChange={(e) => setGroupBy(e.target.value)}
                  className={`w-full border rounded-lg p-2.5 outline-none transition-colors ${themeClasses.input}`}
                >
                  {headers.map(header => (
                    <option key={header} value={header}>{header}</option>
                  ))}
                </select>
              </div>

              <div className={`p-5 rounded-xl shadow-sm border ${themeClasses.card}`}>
                <div className="flex items-center gap-3">
                  <div className="p-3 bg-blue-500/10 text-blue-500 rounded-lg"><HardDrive size={24} /></div>
                  <div>
                    <p className={`text-sm font-medium ${themeClasses.textMuted}`}>Total Registros</p>
                    <p className="text-2xl font-bold">{report.totalRecords}</p>
                  </div>
                </div>
              </div>

              <div className={`p-5 rounded-xl shadow-sm border ${themeClasses.card}`}>
                <div className="flex items-center gap-3">
                  <div className="p-3 bg-orange-500/10 text-orange-500 rounded-lg"><Monitor size={24} /></div>
                  <div>
                    <p className={`text-sm font-medium ${themeClasses.textMuted}`}>Grupos Repetidos</p>
                    <p className="text-2xl font-bold">{report.totalDuplicates}</p>
                  </div>
                </div>
              </div>

              <div className="bg-rose-600 p-5 rounded-xl shadow-lg border border-rose-700 text-white relative overflow-hidden">
                <div className="absolute -right-4 -top-4 opacity-20"><AlertTriangle size={100} /></div>
                <div className="relative z-10">
                  <p className="text-sm text-rose-100 font-medium">Licencias Extra Consumidas</p>
                  <p className="text-4xl font-black mt-1">{report.extraLicenses}</p>
                  <p className="text-xs text-rose-100/80 mt-1 italic flex items-center gap-1">
                    <Info size={12} /> (Exceso acumulado)
                  </p>
                </div>
              </div>
            </div>

            {/* Lista de Duplicados */}
            <div className={`rounded-xl shadow-sm border overflow-hidden ${themeClasses.card}`}>
              <div className={`p-5 border-b flex justify-between items-center ${darkMode ? 'bg-slate-700/30' : 'bg-slate-50'}`}>
                <h2 className="text-lg font-bold">Detalle de Conflictos</h2>
                <button 
                  onClick={exportToExcel}
                  disabled={report.duplicateGroups.length === 0}
                  className="flex items-center gap-2 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:bg-slate-400 text-white rounded-lg transition-colors font-medium text-sm shadow-md shadow-emerald-500/20"
                >
                  <Download size={16} /> Exportar Excel
                </button>
              </div>

              {report.duplicateGroups.length === 0 ? (
                <div className={`p-12 text-center ${themeClasses.textMuted}`}>
                  <h3 className="text-lg font-medium">¡Sin duplicados!</h3>
                  <p>No se encontraron máquinas repetidas bajo el criterio "{groupBy}".</p>
                </div>
              ) : (
                <div className="divide-y divide-slate-700/50">
                  {report.duplicateGroups.map((group, index) => (
                    <div key={index} className={`p-5 transition-colors ${themeClasses.hover}`}>
                      <div className="flex items-center justify-between mb-4">
                        <div className="flex items-center gap-2">
                          <span className="bg-rose-500 text-white text-xs font-bold px-2.5 py-1 rounded-full uppercase">
                            {group.items.length} Instalaciones
                          </span>
                          <span className={`font-medium ${themeClasses.textMuted}`}>
                            {groupBy}: <span className={darkMode ? 'text-white' : 'text-slate-900'}>{group.key}</span>
                          </span>
                        </div>
                      </div>
                      
                      <div className={`overflow-x-auto rounded-lg border ${themeClasses.tableBorder}`}>
                        <table className="w-full text-left text-sm whitespace-nowrap">
                          <thead className={`text-xs uppercase ${themeClasses.tableHead}`}>
                            <tr>
                              {headers.map(header => (
                                <th key={header} className="px-4 py-3 font-semibold">{header}</th>
                              ))}
                            </tr>
                          </thead>
                          <tbody className={`divide-y ${themeClasses.tableBorder}`}>
                            {group.items.map((item, idx) => (
                              <tr key={idx} className={themeClasses.hover}>
                                {headers.map(header => (
                                  <td key={header} className="px-4 py-3 opacity-90">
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

        {/* Footer */}
        <footer className={`mt-auto py-8 text-center border-t border-transparent ${themeClasses.textMuted}`}>
          <div className="flex items-center justify-center gap-2 text-sm">
            <span>App creada por Stiven Cuevas</span>
            <Heart size={14} className="text-rose-500 fill-rose-500" />
            <span>• 2024</span>
          </div>
        </footer>

      </div>
    </div>
  );
}
