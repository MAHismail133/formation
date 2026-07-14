import React, { useState, useEffect, useMemo, useRef } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import {
  Plus,
  Trash2,
  Download,
  Printer,
  Search,
  FileSpreadsheet,
  Upload,
  RefreshCw,
  FileCode,
  CheckCircle,
  AlertCircle,
  Calendar,
  Coffee,
  Utensils,
  BookOpen,
  User,
  Users,
  Grid,
  FileUp,
  X,
  Sparkles
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { SAMPLE_ROWS } from './samples';
import { PlanningRow, COLUMN_CONFIGS } from './types';

export default function App() {
  // --- States ---
  const [rows, setRows] = useState<PlanningRow[]>(() => {
    const saved = localStorage.getItem('itcomp_planning_rows');
    if (saved) {
      try {
        return JSON.parse(saved);
      } catch (e) {
        console.error('Failed to parse saved planning rows', e);
      }
    }
    return SAMPLE_ROWS;
  });

  const [codeAcces, setCodeAcces] = useState<string>(() => {
    return localStorage.getItem('itcomp_code_acces') || 'IT-2026-CONF';
  });

  const [searchQuery, setSearchQuery] = useState<string>('');
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'info' | 'error' } | null>(null);
  const [dragActive, setDragActive] = useState<boolean>(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [systemTime, setSystemTime] = useState<string>(() => {
    return new Date().toISOString().replace('T', ' ').slice(0, 19) + ' GMT+1';
  });

  // --- Live Clock ---
  useEffect(() => {
    const interval = setInterval(() => {
      setSystemTime(new Date().toISOString().replace('T', ' ').slice(0, 19) + ' GMT+1');
    }, 1000);
    return () => clearInterval(interval);
  }, []);

  // --- Persistence ---
  useEffect(() => {
    localStorage.setItem('itcomp_planning_rows', JSON.stringify(rows));
  }, [rows]);

  useEffect(() => {
    localStorage.setItem('itcomp_code_acces', codeAcces);
  }, [codeAcces]);

  // --- Toast helper ---
  const showToast = (message: string, type: 'success' | 'info' | 'error' = 'success') => {
    setToast({ message, type });
    setTimeout(() => {
      setToast(null);
    }, 4000);
  };

  // --- Search Filtering ---
  const filteredRows = useMemo(() => {
    if (!searchQuery.trim()) return rows;
    const q = searchQuery.toLowerCase();
    return rows.filter(row =>
      row.salle.toLowerCase().includes(q) ||
      row.code.toLowerCase().includes(q) ||
      row.formateur.toLowerCase().includes(q) ||
      row.client.toLowerCase().includes(q) ||
      row.jours.toLowerCase().includes(q) ||
      row.date.toLowerCase().includes(q)
    );
  }, [rows, searchQuery]);

  // --- Stats Calculations ---
  const stats = useMemo(() => {
    const totalCourses = rows.filter(r => r.code.trim() !== '').length;
    
    const uniqueTrainers = new Set(
      rows
        .map(r => r.formateur.trim())
        .filter(name => name !== '')
    ).size;

    const uniqueClients = new Set(
      rows
        .map(r => r.client.trim())
        .filter(client => client !== '')
    ).size;

    const totalDays = rows.reduce((sum, r) => {
      const val = parseInt(r.jours);
      return isNaN(val) ? sum : sum + val;
    }, 0);

    return { totalCourses, uniqueTrainers, uniqueClients, totalDays };
  }, [rows]);

  // --- Row Manipulation ---
  const handleCellChange = (id: string, key: keyof Omit<PlanningRow, 'id'>, value: string) => {
    setRows(prev =>
      prev.map(row => (row.id === id ? { ...row, [key]: value } : row))
    );
  };

  const addRow = () => {
    const newId = `row-${Date.now()}`;
    const newRow: PlanningRow = {
      id: newId,
      salle: '',
      code: '',
      formateur: '',
      client: '',
      jours: '',
      date: '',
      pauseCafe: '10h00 & 15h30',
      pauseDejeuner: '12h30 - 14h00'
    };
    setRows(prev => [...prev, newRow]);
    showToast('Nouvelle ligne ajoutée au planning');
  };

  const removeRow = (id: string) => {
    setRows(prev => prev.filter(row => row.id !== id));
    showToast('Ligne supprimée', 'info');
  };

  const clearAll = () => {
    if (window.confirm('Êtes-vous sûr de vouloir vider tout le planning ?')) {
      setRows([]);
      showToast('Planning vidé', 'info');
    }
  };

  const resetToSamples = () => {
    if (window.confirm('Réinitialiser le planning avec les exemples d\'ITComp ?')) {
      setRows(SAMPLE_ROWS);
      showToast('Planning réinitialisé aux valeurs d\'exemples');
    }
  };

  // --- Autofill standard times ---
  const autofillBreaks = () => {
    setRows(prev =>
      prev.map(row => ({
        ...row,
        pauseCafe: row.pauseCafe.trim() ? row.pauseCafe : '10h15 & 15h45',
        pauseDejeuner: row.pauseDejeuner.trim() ? row.pauseDejeuner : '12h30 - 14h00'
      }))
    );
    showToast('Pauses café & déjeuner préremplies pour les cellules vides');
  };

  // --- Import Excel/CSV Logic ---
  const handleFileImport = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        if (!data) return;
        const workbook = XLSX.read(data, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        
        // Convert to array of arrays
        const json: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        if (json.length < 2) {
          showToast('Le fichier importé semble vide ou non structuré.', 'error');
          return;
        }

        // Detect if there's a header and map keys
        // Expect headers matching our cols or similar French names
        const rowsImported: PlanningRow[] = [];
        
        // Skip the first title row if it doesn't match standard headers
        let startIdx = 1;
        const firstRow = json[0].map(s => String(s).toLowerCase().trim());
        
        // If first row has some keywords, we assume it is the header
        const isHeader = firstRow.some(cell => 
          cell.includes('salle') || 
          cell.includes('code') || 
          cell.includes('formateur') || 
          cell.includes('client') ||
          cell.includes('jours') ||
          cell.includes('date')
        );

        if (!isHeader) {
          // If no obvious headers, try rows from index 0
          startIdx = 0;
        }

        for (let i = startIdx; i < json.length; i++) {
          const r = json[i];
          if (!r || r.length === 0) continue;
          
          // Skip if the line represents Code Acces metadata
          if (String(r[0]).includes("Code D'accès") || String(r[0]).includes("Code d'accès")) {
            if (r[1]) setCodeAcces(String(r[1]));
            continue;
          }

          // Skip completely empty lines
          if (r.every(val => val === undefined || val === null || val === '')) continue;

          rowsImported.push({
            id: `imported-${Date.now()}-${i}`,
            salle: r[0] !== undefined ? String(r[0]) : '',
            code: r[1] !== undefined ? String(r[1]) : '',
            formateur: r[2] !== undefined ? String(r[2]) : '',
            client: r[3] !== undefined ? String(r[3]) : '',
            jours: r[4] !== undefined ? String(r[4]) : '',
            date: r[5] !== undefined ? String(r[5]) : '',
            pauseCafe: r[6] !== undefined ? String(r[6]) : '',
            pauseDejeuner: r[7] !== undefined ? String(r[7]) : ''
          });
        }

        if (rowsImported.length > 0) {
          setRows(rowsImported);
          showToast(`${rowsImported.length} lignes importées avec succès !`);
        } else {
          showToast('Aucune ligne valide trouvée dans le fichier.', 'error');
        }
      } catch (err) {
        console.error(err);
        showToast('Erreur lors de la lecture du fichier Excel/CSV.', 'error');
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleDrag = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") {
      setDragActive(true);
    } else if (e.type === "dragleave") {
      setDragActive(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileImport(e.dataTransfer.files[0]);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      handleFileImport(e.target.files[0]);
    }
  };

  const triggerFileInput = () => {
    fileInputRef.current?.click();
  };

  // --- Export Excel Logic ---
  const exportExcel = () => {
    try {
      const data = [
        ['SALLE', 'Code & Intitulé de Formation', 'Nom Formateur', 'Client', 'Nombre de jours', 'Date de début', 'Pause Café', 'Pause Déjeuner'],
        ...rows.map(r => [r.salle, r.code, r.formateur, r.client, r.jours, r.date, r.pauseCafe, r.pauseDejeuner]),
        [],
        ["Code D'accès :", codeAcces],
        ["Généré le :", new Date().toLocaleString('fr-FR')]
      ];
      const ws = XLSX.utils.aoa_to_sheet(data);
      ws['!cols'] = [
        { wch: 10 }, // Salle
        { wch: 45 }, // Code / Title
        { wch: 22 }, // Formateur
        { wch: 22 }, // Client
        { wch: 14 }, // Jours
        { wch: 15 }, // Date
        { wch: 16 }, // Café
        { wch: 18 }  // Déjeuner
      ];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Planning Formations');
      
      const fileDate = new Date().toISOString().slice(0, 10);
      XLSX.writeFile(wb, `planning-formations-${fileDate}.xlsx`);
      showToast('Export Excel réussi !');
    } catch (err) {
      console.error(err);
      showToast('Échec de l\'export Excel', 'error');
    }
  };

  // --- Export HTML Logic ---
  const exportHtml = () => {
    try {
      const esc = (s: string) => (s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
      
      const htmlContent = `<!DOCTYPE html>
<html lang="fr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>ITComp - Planning Formations</title>
  <style>
    body { font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; margin: 0; padding: 40px 24px; background: #f8fafc; color: #0f172a; }
    .container { max-width: 1400px; margin: 0 auto; }
    .header { display: flex; justify-content: space-between; align-items: center; border-bottom: 3px solid #1e3a8a; padding-bottom: 16px; margin-bottom: 24px; }
    h1 { color: #1e3a8a; margin: 0; font-size: 28px; font-weight: 700; }
    .subtitle { color: #64748b; font-size: 14px; margin-top: 4px; }
    table { width: 100%; border-collapse: collapse; background: #ffffff; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.1); border-radius: 8px; overflow: hidden; margin-bottom: 30px; }
    th { background: #1e3a8a; color: #ffffff; padding: 14px 10px; border: 1px solid #3b5bdb; text-align: left; font-size: 13px; font-weight: 600; letter-spacing: 0.5px; }
    td { border: 1px solid #93c5fd; padding: 12px 10px; font-size: 13.5px; color: #334155; }
    tr:nth-child(even) { background-color: #f1f5f9; }
    .footer-bar { background: #1e3a8a; color: #ffffff; padding: 16px 24px; display: flex; justify-content: space-between; align-items: center; border-radius: 6px; margin-top: 20px; }
    .code-info { font-weight: 600; font-size: 15px; }
    .brand { font-weight: bold; font-size: 18px; letter-spacing: 1px; }
    .brand small { font-size: 10px; font-weight: normal; margin-left: 6px; opacity: 0.8; }
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <div>
        <h1>Planning des Formations</h1>
        <div class="subtitle">Document de planification généré par ITComp</div>
      </div>
      <div style="text-align: right; color: #64748b; font-size: 12px;">
        Généré le ${new Date().toLocaleDateString('fr-FR')} à ${new Date().toLocaleTimeString('fr-FR')}
      </div>
    </div>
    
    <table>
      <thead>
        <tr>
          <th style="width: 80px">SALLE</th>
          <th>Code &amp; Intitulé de Formation</th>
          <th style="width: 180px">Nom Formateur</th>
          <th style="width: 160px">Client</th>
          <th style="width: 80px">Nb Jours</th>
          <th style="width: 120px">Date de début</th>
          <th style="width: 130px">☕ Pause Café</th>
          <th style="width: 140px">🍽 Pause Déjeuner</th>
        </tr>
      </thead>
      <tbody>
        ${rows.map(r => `<tr>
          <td><strong>${esc(r.salle)}</strong></td>
          <td>${esc(r.code)}</td>
          <td>${esc(r.formateur)}</td>
          <td>${esc(r.client)}</td>
          <td style="text-align: center;">${esc(r.jours)}</td>
          <td>${esc(r.date)}</td>
          <td>${esc(r.pauseCafe)}</td>
          <td>${esc(r.pauseDejeuner)}</td>
        </tr>`).join('')}
      </tbody>
    </table>

    <div class="footer-bar">
      <div class="code-info">
        <span>👆 Code d'accès : <strong>${esc(codeAcces)}</strong></span>
      </div>
      <div class="brand">itcomp<sup>®</sup><small>INFORMATION TECHNOLOGY COMPANY</small></div>
    </div>
  </div>
</body>
</html>`;

      const blob = new Blob([htmlContent], { type: 'text/html;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const fileDate = new Date().toISOString().slice(0, 10);
      a.download = `planning-formations-${fileDate}.html`;
      a.click();
      URL.revokeObjectURL(url);
      showToast('Export HTML réussi !');
    } catch (err) {
      console.error(err);
      showToast('Échec de l\'export HTML', 'error');
    }
  };

  const triggerPrint = () => {
    window.print();
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased selection:bg-blue-100 pb-8 flex flex-col">
      {/* Top Navigation / Brand Bar */}
      <header className="bg-[#1e3a8a] text-white px-6 py-3 flex flex-col sm:flex-row justify-between items-center shrink-0 border-b border-blue-900 gap-4 no-print">
        <div className="flex flex-col sm:flex-row items-baseline gap-2 text-center sm:text-left">
          <span className="text-2xl font-bold tracking-tight uppercase">itcomp<sup>®</sup></span>
          <span className="text-[10px] opacity-70 uppercase tracking-widest sm:border-l sm:border-white/20 sm:pl-2">
            Information Technology Company
          </span>
        </div>
        <div className="flex items-center gap-4 text-xs font-medium">
          <div className="flex items-center gap-2 bg-blue-800/50 px-3 py-1.5 rounded border border-blue-700">
            <span className="opacity-70 text-[10px]">DASHBOARD:</span>
            <span className="font-mono text-xs font-bold">v4.2.1-PRO</span>
          </div>
          <div className="text-right leading-none hidden md:block">
            <div className="text-[10px] opacity-60 font-bold">LOGGED AS</div>
            <div className="font-bold text-blue-100">SALIM MILK (salimmilk5@gmail.com)</div>
          </div>
        </div>
      </header>

      {/* Action Bar */}
      <div className="bg-white border-b border-slate-200 px-6 py-4 flex flex-col lg:flex-row justify-between items-start lg:items-center shrink-0 shadow-sm gap-4 no-print">
        <div>
          <h1 className="text-xl font-bold text-slate-800">Planning des Formations</h1>
          <p className="text-xs text-slate-500">Gestion du calendrier pédagogique et logistique hebdomadaire</p>
        </div>
        <div className="flex flex-wrap gap-2 w-full lg:w-auto">
          <button
            onClick={addRow}
            className="flex-1 sm:flex-initial flex items-center justify-center gap-2 bg-[#1e3a8a] hover:bg-blue-800 text-white px-4 py-2 rounded text-xs font-semibold transition-colors shadow-sm cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>NOUVELLE LIGNE</span>
          </button>
          
          <button
            onClick={autofillBreaks}
            className="flex-1 sm:flex-initial flex items-center justify-center gap-2 bg-amber-50 text-amber-800 border border-amber-200 hover:bg-amber-100 px-4 py-2 rounded text-xs font-semibold transition-colors shadow-sm cursor-pointer"
            title="Préremplit les pauses vides"
          >
            <Sparkles className="w-3.5 h-3.5" />
            <span>AUTOFILL PAUSES</span>
          </button>

          <button
            onClick={exportExcel}
            className="flex-1 sm:flex-initial flex items-center justify-center gap-2 bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-2 rounded text-xs font-semibold transition-colors shadow-sm cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>EXCEL (XLSX)</span>
          </button>
          
          <button
            onClick={exportHtml}
            className="flex-1 sm:flex-initial flex items-center justify-center gap-2 bg-orange-600 hover:bg-orange-700 text-white px-4 py-2 rounded text-xs font-semibold transition-colors shadow-sm cursor-pointer"
          >
            <FileCode className="w-3.5 h-3.5" />
            <span>HTML EXPORT</span>
          </button>
          
          <button
            onClick={triggerPrint}
            className="flex-1 sm:flex-initial flex items-center justify-center gap-2 bg-violet-600 hover:bg-violet-700 text-white px-4 py-2 rounded text-xs font-semibold transition-colors shadow-sm cursor-pointer"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>IMPRIMER</span>
          </button>

          <button
            onClick={resetToSamples}
            className="flex-1 sm:flex-initial flex items-center justify-center gap-1 bg-slate-100 hover:bg-slate-200 text-slate-700 px-3 py-2 rounded text-xs font-semibold transition-colors cursor-pointer"
            title="Réinitialiser"
          >
            <RefreshCw className="w-3.5 h-3.5" />
          </button>

          <button
            onClick={clearAll}
            className="flex-1 sm:flex-initial flex items-center justify-center gap-1 bg-red-50 hover:bg-red-100 text-red-600 px-3 py-2 rounded text-xs font-semibold transition-colors cursor-pointer"
            title="Vider la table"
          >
            <Trash2 className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      <main className="flex-1 mt-2 space-y-4">
        {/* --- Metric Overview --- */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-4 no-print px-6 mt-4">
          <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs flex items-center gap-4">
            <div className="p-2.5 bg-blue-50 text-blue-900 rounded-lg">
              <BookOpen className="w-5 h-5" />
            </div>
            <div>
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">Sessions Actives</span>
              <span className="text-xl font-black text-slate-800 block leading-tight">{stats.totalCourses}</span>
            </div>
          </div>

          <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs flex items-center gap-4">
            <div className="p-2.5 bg-purple-50 text-purple-700 rounded-lg">
              <User className="w-5 h-5" />
            </div>
            <div>
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">Formateurs</span>
              <span className="text-xl font-black text-slate-800 block leading-tight">{stats.uniqueTrainers}</span>
            </div>
          </div>

          <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs flex items-center gap-4">
            <div className="p-2.5 bg-emerald-50 text-emerald-700 rounded-lg">
              <Users className="w-5 h-5" />
            </div>
            <div>
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">Clients Distincts</span>
              <span className="text-xl font-black text-slate-800 block leading-tight">{stats.uniqueClients}</span>
            </div>
          </div>

          <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs flex items-center gap-4">
            <div className="p-2.5 bg-amber-50 text-amber-700 rounded-lg">
              <Calendar className="w-5 h-5" />
            </div>
            <div>
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">Total Jours</span>
              <span className="text-xl font-black text-slate-800 block leading-tight">
                {stats.totalDays} <span className="text-xs text-slate-500 font-normal">jrs</span>
              </span>
            </div>
          </div>
        </div>

        {/* --- Search & Drag Drop Section --- */}
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-4 no-print px-6">
          {/* Real-time search */}
          <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs lg:col-span-1 flex flex-col justify-center">
            <label className="text-[10px] font-bold text-slate-500 block mb-1.5 uppercase tracking-wide">RECHERCHER DANS LE PLANNING</label>
            <div className="relative">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                placeholder="Salle, formateur, intitulé, client, date..."
                value={searchQuery}
                onChange={e => setSearchQuery(e.target.value)}
                className="w-full bg-slate-50 border border-slate-200 hover:border-slate-300 focus:border-blue-500 focus:bg-white text-xs py-2.5 pl-9 pr-8 rounded-lg outline-none transition duration-150 text-slate-800"
              />
              {searchQuery && (
                <button
                  onClick={() => setSearchQuery('')}
                  className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          </div>

          {/* Drag & Drop Import */}
          <div className="lg:col-span-2">
            <div
              onDragEnter={handleDrag}
              onDragLeave={handleDrag}
              onDragOver={handleDrag}
              onDrop={handleDrop}
              onClick={triggerFileInput}
              className={`border-2 border-dashed rounded-xl p-4 text-center flex flex-col sm:flex-row items-center justify-between gap-4 cursor-pointer transition duration-150 bg-white ${
                dragActive
                  ? 'border-blue-500 bg-blue-50/50'
                  : 'border-slate-200 hover:border-slate-300'
              }`}
            >
              <input
                type="file"
                ref={fileInputRef}
                onChange={handleFileChange}
                accept=".xlsx,.xls,.csv"
                className="hidden"
              />
              <div className="flex items-center gap-3 text-left">
                <div className="p-2 bg-slate-50 text-slate-500 rounded-lg border border-slate-100 flex-shrink-0">
                  <FileUp className="w-4 h-4 text-[#1e3a8a]" />
                </div>
                <div>
                  <h3 className="text-xs font-bold text-slate-800">Glissez-déposez un fichier Excel / CSV</h3>
                  <p className="text-[10px] text-slate-400 mt-0.5">Glissez ou cliquez pour charger votre planning existant.</p>
                </div>
              </div>
              <button
                type="button"
                className="bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold px-3.5 py-2 rounded-lg transition duration-150 flex items-center gap-1.5 flex-shrink-0 cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Parcourir</span>
              </button>
            </div>
          </div>
        </div>

        {/* --- Main Table Container --- */}
        <div className="px-6 flex flex-col">
          <div className="bg-white rounded-xl border-2 border-[#1e3a8a] shadow-xl flex flex-col overflow-hidden card-print-container">
            
            {/* Table Action Header */}
            <div className="no-print bg-slate-50/75 border-b border-slate-200 px-4 py-3 flex flex-col sm:flex-row justify-between items-center gap-2">
              <div className="flex items-center gap-2">
                <Grid className="w-4 h-4 text-[#1e3a8a]" />
                <span className="font-bold text-[10px] text-[#1e3a8a] uppercase tracking-wider">
                  Grille des sessions actives ({filteredRows.length})
                </span>
              </div>
              {searchQuery && (
                <span className="text-[10px] text-amber-700 bg-amber-50 px-2.5 py-1 rounded-md border border-amber-100 font-semibold">
                  Filtre actif : "{searchQuery}"
                </span>
              )}
            </div>

            {/* Desktop Table View */}
            <div className="overflow-x-auto">
              {filteredRows.length === 0 ? (
                <div className="text-center py-16 px-4 no-print bg-slate-50/20">
                  <div className="max-w-md mx-auto">
                    <div className="w-12 h-12 bg-slate-100 text-slate-400 rounded-full flex items-center justify-center mx-auto mb-3">
                      <Search className="w-5 h-5" />
                    </div>
                    <h3 className="text-xs font-bold text-slate-800">Aucune formation trouvée</h3>
                    <p className="text-[11px] text-slate-500 mt-0.5">
                      {searchQuery ? "Ajustez vos mots clés ou effacez la recherche." : "Ajoutez une ligne de planning."}
                    </p>
                    {searchQuery && (
                      <button
                        onClick={() => setSearchQuery('')}
                        className="mt-3 text-xs font-bold text-blue-900 hover:underline cursor-pointer"
                      >
                        Effacer la recherche
                      </button>
                    )}
                  </div>
                </div>
              ) : (
                <table className="w-full border-collapse table-fixed text-xs" id="planning">
                  <thead>
                    <tr className="bg-[#1e3a8a] text-white">
                      <th className="w-[80px] p-3 text-center border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Salle</th>
                      <th className="p-3 text-left border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Formation (Code &amp; Intitulé)</th>
                      <th className="w-[150px] p-3 text-left border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Formateur</th>
                      <th className="w-[150px] p-3 text-left border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Client</th>
                      <th className="w-[70px] p-3 text-center border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Jours</th>
                      <th className="w-[110px] p-3 text-center border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Début</th>
                      <th className="w-[100px] p-3 text-center border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Pause Café</th>
                      <th className="w-[100px] p-3 text-center border-r border-blue-400/30 uppercase tracking-tighter text-[11px] font-bold">Déjeuner</th>
                      <th className="w-[45px] p-3 text-center uppercase tracking-tighter text-[11px] font-bold no-print"></th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    <AnimatePresence initial={false}>
                      {filteredRows.map((row, idx) => {
                        const isComplete = row.salle && row.code && row.formateur && row.client && row.jours && row.date;
                        return (
                          <motion.tr
                            key={row.id}
                            initial={{ opacity: 0, y: 10 }}
                            animate={{ opacity: 1, y: 0 }}
                            exit={{ opacity: 0, scale: 0.95 }}
                            transition={{ duration: 0.12 }}
                            className={`hover:bg-blue-50/50 transition-colors group ${
                              idx % 2 === 1 ? 'bg-slate-50/50' : 'bg-white'
                            }`}
                          >
                            {/* SALLE */}
                            <td className="text-center font-mono font-bold text-[#1e3a8a] p-0 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.salle}
                                onChange={e => handleCellChange(row.id, 'salle', e.target.value)}
                                placeholder="S.01"
                                className="w-full h-12 text-center bg-transparent focus:bg-white text-xs font-mono font-bold text-[#1e3a8a] focus:outline-blue-500 outline-none border-0 px-1"
                              />
                            </td>

                            {/* CODE & INTITULÉ */}
                            <td className="p-0 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.code}
                                onChange={e => handleCellChange(row.id, 'code', e.target.value)}
                                placeholder="Code & Intitulé de formation..."
                                className="w-full h-12 px-3 bg-transparent focus:bg-white text-xs font-medium text-slate-800 focus:outline-blue-500 outline-none border-0"
                              />
                            </td>

                            {/* FORMATEUR */}
                            <td className="p-0 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.formateur}
                                onChange={e => handleCellChange(row.id, 'formateur', e.target.value)}
                                placeholder="Nom du formateur..."
                                className="w-full h-12 px-3 bg-transparent focus:bg-white text-xs text-slate-700 focus:outline-blue-500 outline-none border-0"
                              />
                            </td>

                            {/* CLIENT */}
                            <td className="p-0 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.client}
                                onChange={e => handleCellChange(row.id, 'client', e.target.value)}
                                placeholder="Nom du client..."
                                className="w-full h-12 px-3 bg-transparent focus:bg-white text-xs text-slate-700 focus:outline-blue-500 outline-none border-0"
                              />
                            </td>

                            {/* NB JOURS */}
                            <td className="p-0 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.jours}
                                onChange={e => handleCellChange(row.id, 'jours', e.target.value)}
                                placeholder="Jrs"
                                className="w-full h-12 text-center bg-transparent focus:bg-white text-xs text-slate-700 focus:outline-blue-500 outline-none border-0"
                              />
                            </td>

                            {/* DEBUT (Date picker) */}
                            <td className="p-0 border-r border-slate-200">
                              <input
                                type="date"
                                value={row.date}
                                onChange={e => handleCellChange(row.id, 'date', e.target.value)}
                                className="w-full h-12 text-center bg-transparent focus:bg-white text-xs text-slate-700 focus:outline-blue-500 outline-none border-0 px-1"
                              />
                            </td>

                            {/* PAUSE CAFÉ */}
                            <td className="p-0 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.pauseCafe}
                                onChange={e => handleCellChange(row.id, 'pauseCafe', e.target.value)}
                                placeholder="10h00 / 15h30"
                                className="w-full h-12 text-center bg-transparent focus:bg-white text-xs text-slate-600 focus:outline-blue-500 outline-none border-0 px-1"
                              />
                            </td>

                            {/* PAUSE DEJEUNER */}
                            <td className="p-0 border-r border-slate-200">
                              <input
                                type="text"
                                value={row.pauseDejeuner}
                                onChange={e => handleCellChange(row.id, 'pauseDejeuner', e.target.value)}
                                placeholder="12h30 - 14h00"
                                className="w-full h-12 text-center bg-transparent focus:bg-white text-xs text-slate-600 focus:outline-blue-500 outline-none border-0 px-1"
                              />
                            </td>

                            {/* DELETE BUTTON */}
                            <td className="p-0 text-center no-print align-middle">
                              <button
                                onClick={() => removeRow(row.id)}
                                className="p-1.5 text-slate-400 hover:text-red-600 rounded hover:bg-red-50 transition-colors inline-flex cursor-pointer"
                                title="Supprimer la ligne"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </td>
                          </motion.tr>
                        );
                      })}
                    </AnimatePresence>
                  </tbody>
                </table>
              )}
            </div>

            {/* Mobile View alternative (Matches the responsive bento design but high-density) */}
            <div className="no-print block xl:hidden bg-slate-50 border-t border-slate-200 p-4 space-y-4">
              <span className="text-[10px] font-bold text-slate-400 tracking-wider uppercase block mb-1">
                Aperçu adaptatif mobile
              </span>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                {filteredRows.map((row, idx) => (
                  <div key={`mob-${row.id}`} className="bg-white p-4 rounded-xl border border-slate-200 shadow-xs space-y-2 relative">
                    <div className="flex justify-between items-center border-b border-slate-100 pb-2 mb-2">
                      <span className="bg-[#1e3a8a] text-white text-[10px] font-black px-2 py-0.5 rounded">
                        {row.salle || `N°${idx + 1}`}
                      </span>
                      <button
                        onClick={() => removeRow(row.id)}
                        className="text-slate-400 hover:text-red-600 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                    <div className="space-y-1.5 text-xs">
                      <div>
                        <span className="text-slate-400 font-medium mr-1">Code &amp; Intitulé :</span>
                        <span className="text-slate-800 font-semibold">{row.code || '(Vide)'}</span>
                      </div>
                      <div className="grid grid-cols-2 gap-2 text-slate-600">
                        <div>
                          <span className="text-slate-400 block text-[10px]">Formateur</span>
                          <span className="font-medium text-slate-700">{row.formateur || '-'}</span>
                        </div>
                        <div>
                          <span className="text-slate-400 block text-[10px]">Client</span>
                          <span className="font-medium text-slate-700">{row.client || '-'}</span>
                        </div>
                      </div>
                      <div className="grid grid-cols-2 gap-2 text-slate-600">
                        <div>
                          <span className="text-slate-400 block text-[10px]">Date de début</span>
                          <span className="font-medium text-slate-700">{row.date || '-'}</span>
                        </div>
                        <div>
                          <span className="text-slate-400 block text-[10px]">Durée</span>
                          <span className="font-medium text-slate-700">{row.jours ? `${row.jours} jrs` : '-'}</span>
                        </div>
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            {/* Table Footer / Access Code Area */}
            <div className="bg-[#1e3a8a] text-white p-4 flex flex-col sm:flex-row justify-between items-center gap-4 shrink-0">
              <div className="flex items-center gap-4 w-full sm:w-auto">
                <label htmlFor="code" className="text-xs font-semibold tracking-wide flex items-center gap-1">
                  <span className="opacity-70">01.</span> CODE D'ACCÈS :
                </label>
                <input
                  id="code"
                  type="text"
                  value={codeAcces}
                  onChange={e => setCodeAcces(e.target.value)}
                  className="bg-white/10 border border-white/20 rounded px-3 py-1.5 text-xs font-mono focus:outline-none focus:bg-white/20 transition-all uppercase w-full sm:w-48 placeholder-white/40"
                  placeholder="CODE-ACCES"
                />
              </div>
              <div className="flex gap-4 sm:gap-6 text-[9px] uppercase tracking-widest font-bold">
                <span className="opacity-50 hover:opacity-100 cursor-pointer underline decoration-white/20 underline-offset-4 transition-opacity">Conditions d'utilisation</span>
                <span className="opacity-50 hover:opacity-100 cursor-pointer underline decoration-white/20 underline-offset-4 transition-opacity">Support Technique</span>
                <span className="opacity-50 hover:opacity-100 cursor-pointer underline decoration-white/20 underline-offset-4 transition-opacity">Confidentialité</span>
              </div>
            </div>

          </div>
        </div>

      </main>

      {/* Sticky Bottom Meta Footer */}
      <footer className="px-6 pb-4 pt-2 flex flex-col sm:flex-row justify-between items-center sm:items-end shrink-0 gap-4">
        <div className="text-[10px] text-slate-400 font-mono text-center sm:text-left">
          SYSTEM CLOCK: {systemTime} // SERVER STATUS: <span className="text-emerald-500 font-bold">ONLINE</span>
        </div>
        <div className="flex items-center gap-4 select-none">
          <div className="flex -space-x-2">
            <div className="w-6 h-6 rounded-full bg-slate-300 border-2 border-slate-50 flex items-center justify-center text-[8px] font-bold text-slate-800">JD</div>
            <div className="w-6 h-6 rounded-full bg-blue-300 border-2 border-slate-50 flex items-center justify-center text-[8px] font-bold text-slate-800 font-mono">SK</div>
            <div className="w-6 h-6 rounded-full bg-emerald-300 border-2 border-slate-50 flex items-center justify-center text-[8px] font-bold text-slate-800">+3</div>
          </div>
          <span className="text-[10px] font-bold text-slate-500 uppercase tracking-tighter">Collaborateurs actifs</span>
        </div>
      </footer>

      {/* --- Floating Notifications --- */}
      <AnimatePresence>
        {toast && (
          <motion.div
            initial={{ opacity: 0, y: 50, scale: 0.9 }}
            animate={{ opacity: 1, y: 0, scale: 1 }}
            exit={{ opacity: 0, y: 20, scale: 0.9 }}
            className="fixed bottom-6 right-6 z-50 flex items-center gap-3 bg-slate-900 text-white py-3 px-5 rounded-2xl shadow-xl border border-slate-800"
          >
            {toast.type === 'success' ? (
              <CheckCircle className="w-5 h-5 text-emerald-400 shrink-0" />
            ) : toast.type === 'error' ? (
              <AlertCircle className="w-5 h-5 text-red-400 shrink-0" />
            ) : (
              <CheckCircle className="w-5 h-5 text-blue-400 shrink-0" />
            )}
            <span className="text-xs font-semibold">{toast.message}</span>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}
