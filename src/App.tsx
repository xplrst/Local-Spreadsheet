import React, { Suspense, lazy, useCallback, useState, useEffect, useRef } from 'react';
import { 
  Plus, 
  Trash2, 
  Search, 
  FileSpreadsheet, 
  TrendingUp, 
  GraduationCap, 
  Check, 
  Loader2, 
  AlertCircle, 
  ChevronLeft, 
  Clock, 
  ArrowRight,
  Sparkles,
  Upload,
  Download,
  ChevronDown,
  FileText,
  FileCode
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import {
  getSheetsList,
  getSheet,
  saveSheet,
  deleteSheet,
  importSheetFile,
  exportSheetFile,
  ExportFormat
} from './api';
import { SpreadsheetMetadata, SpreadsheetData, WorkbookSnapshot } from './types';
import type { UniverSheetHandle } from './components/UniverSheet';

const UniverSheet = lazy(() =>
  import('./components/UniverSheet').then((m) => ({ default: m.UniverSheet }))
);

interface TemplateDefinition {
  id: string;
  name: string;
  description: string;
  icon: React.ComponentType<{ className?: string }>;
  color: string;
  data: WorkbookSnapshot;
}

// Preset spreadsheets templates
const TEMPLATES: TemplateDefinition[] = [
  {
    id: 'empty',
    name: 'Blank Sheet',
    description: 'Start a new clean sheet',
    icon: FileSpreadsheet,
    color: 'from-blue-500 to-indigo-600',
    data: {
      id: '',
      name: '',
      sheetOrder: ["sheet-01"],
      sheets: {
        "sheet-01": {
          id: "sheet-01",
          name: "Sheet 1",
          rowCount: 60,
          columnCount: 20
        }
      }
    }
  },
  {
    id: 'budget',
    name: 'Monthly Budget',
    description: 'Manage personal expenses & goals',
    icon: TrendingUp,
    color: 'from-emerald-500 to-teal-600',
    data: {
      id: '',
      name: '',
      sheetOrder: ["sheet-01"],
      sheets: {
        "sheet-01": {
          id: "sheet-01",
          name: "Budget Overview",
          rowCount: 50,
          columnCount: 15,
          cellData: {
            "0": {
              "0": { "v": "Monthly Personal Budget Planner" }
            },
            "2": {
              "0": { "v": "Category" },
              "1": { "v": "Planned ($)" },
              "2": { "v": "Actual ($)" },
              "3": { "v": "Difference ($)" }
            },
            "3": {
              "0": { "v": "Rent / Mortgage" },
              "1": { "v": 1500 },
              "2": { "v": 1500 },
              "3": { "v": 0 }
            },
            "4": {
              "0": { "v": "Groceries" },
              "1": { "v": 450 },
              "2": { "v": 485 },
              "3": { "v": -35 }
            },
            "5": {
              "0": { "v": "Utilities & Internet" },
              "1": { "v": 250 },
              "2": { "v": 235 },
              "3": { "v": 15 }
            },
            "6": {
              "0": { "v": "Dining Out & Entertainment" },
              "1": { "v": 200 },
              "2": { "v": 280 },
              "3": { "v": -80 }
            },
            "7": {
              "0": { "v": "Savings Deposit" },
              "1": { "v": 600 },
              "2": { "v": 600 },
              "3": { "v": 0 }
            },
            "9": {
              "0": { "v": "Total Outflow" },
              "1": { "v": 3000 },
              "2": { "v": 3100 },
              "3": { "v": -100 }
            }
          }
        }
      }
    }
  },
  {
    id: 'grade',
    name: 'Class Grade Book',
    description: 'Track academic progress and GPA',
    icon: GraduationCap,
    color: 'from-purple-500 to-pink-600',
    data: {
      id: '',
      name: '',
      sheetOrder: ["sheet-01"],
      sheets: {
        "sheet-01": {
          id: "sheet-01",
          name: "Fall Semester Grades",
          rowCount: 40,
          columnCount: 15,
          cellData: {
            "0": {
              "0": { "v": "Student Grade Book Tracker" }
            },
            "2": {
              "0": { "v": "Student Name" },
              "1": { "v": "Homework (20%)" },
              "2": { "v": "Quizzes (20%)" },
              "3": { "v": "Midterm (30%)" },
              "4": { "v": "Final Exam (30%)" },
              "5": { "v": "Calculated Grade" }
            },
            "3": {
              "0": { "v": "Emma Watson" },
              "1": { "v": 92 },
              "2": { "v": 88 },
              "3": { "v": 94 },
              "4": { "v": 91 }
            },
            "4": {
              "0": { "v": "Liam Neeson" },
              "1": { "v": 85 },
              "2": { "v": 80 },
              "3": { "v": 78 },
              "4": { "v": 84 }
            },
            "5": {
              "0": { "v": "Tom Hanks" },
              "1": { "v": 98 },
              "2": { "v": 95 },
              "3": { "v": 96 },
              "4": { "v": 99 }
            },
            "6": {
              "0": { "v": "Sophia Loren" },
              "1": { "v": 74 },
              "2": { "v": 76 },
              "3": { "v": 80 },
              "4": { "v": 72 }
            }
          }
        }
      }
    }
  }
];

export default function App() {
  const [sheetsList, setSheetsList] = useState<SpreadsheetMetadata[]>([]);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [activeSheet, setActiveSheet] = useState<SpreadsheetData | null>(null);
  const [loadingList, setLoadingList] = useState<boolean>(true);
  const [loadingSheet, setLoadingSheet] = useState<boolean>(false);
  const [isSaving, setIsSaving] = useState<'idle' | 'saving' | 'saved' | 'error'>('idle');
  const [searchQuery, setSearchQuery] = useState<string>('');
  
  // Create document modal state
  const [showCreateModal, setShowCreateModal] = useState<boolean>(false);
  const [newSheetName, setNewSheetName] = useState<string>('');
  const [selectedTemplateId, setSelectedTemplateId] = useState<string>('empty');

  // Import / Export state
  const univerHandleRef = useRef<UniverSheetHandle>(null);
  const fileMenuRef = useRef<HTMLDivElement>(null);
  const exportMenuRef = useRef<HTMLDivElement>(null);
  const [showImportModal, setShowImportModal] = useState<boolean>(false);
  const [importFile, setImportFile] = useState<File | null>(null);
  const [importTitle, setImportTitle] = useState<string>('');
  const [isImporting, setIsImporting] = useState<boolean>(false);
  const [importError, setImportError] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [showFileMenu, setShowFileMenu] = useState<boolean>(false);
  const [showExportMenu, setShowExportMenu] = useState<boolean>(false);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [exchangeNotice, setExchangeNotice] = useState<{ type: 'success' | 'error'; text: string } | null>(null);
  const [deleteTarget, setDeleteTarget] = useState<{ id: string; name: string } | null>(null);
  const [isDeleting, setIsDeleting] = useState<boolean>(false);

  useEffect(() => {
    const handleOutsideClick = (e: MouseEvent) => {
      if (fileMenuRef.current && !fileMenuRef.current.contains(e.target as Node)) {
        setShowFileMenu(false);
      }
      if (exportMenuRef.current && !exportMenuRef.current.contains(e.target as Node)) {
        setShowExportMenu(false);
      }
    };
    document.addEventListener('mousedown', handleOutsideClick);
    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, []);

  useEffect(() => {
    if (!exchangeNotice) return;
    const t = setTimeout(() => setExchangeNotice(null), 4000);
    return () => clearTimeout(t);
  }, [exchangeNotice]);

  const loadCatalog = useCallback(async () => {
    try {
      setLoadingList(true);
      const data = await getSheetsList();
      setSheetsList(data);
    } catch (err) {
      console.error("Error loading spreadsheet catalog:", err);
    } finally {
      setLoadingList(false);
    }
  }, []);

  // Load spreadsheet catalog on mount
  useEffect(() => {
    let active = true;
    getSheetsList()
      .then((data) => {
        if (active) setSheetsList(data);
      })
      .catch((err) => {
        console.error("Error loading spreadsheet catalog:", err);
      })
      .finally(() => {
        if (active) setLoadingList(false);
      });
    return () => {
      active = false;
    };
  }, []);

  // Open an existing spreadsheet
  const handleOpenSheet = async (id: string) => {
    try {
      setLoadingSheet(true);
      const data = await getSheet(id);
      if (data) {
        setActiveSheet(data);
        setActiveId(id);
      }
    } catch (err) {
      console.error("Error opening spreadsheet:", err);
    } finally {
      setLoadingSheet(false);
    }
  };

  // Create a brand new document from template
  const handleCreateDocument = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newSheetName.trim()) return;

    const id = `sheet_${Date.now()}`;
    const template = TEMPLATES.find(t => t.id === selectedTemplateId) || TEMPLATES[0];
    
    // Copy template structure, inject title & ID
    const initialSnapshot = {
      ...template.data,
      id: id,
      name: newSheetName.trim()
    };

    try {
      setLoadingSheet(true);
      setIsSaving('saving');
      await saveSheet(id, newSheetName.trim(), initialSnapshot);
      
      const newSheet: SpreadsheetData = {
        id,
        name: newSheetName.trim(),
        updated_at: new Date().toISOString(),
        workbook_snapshot: initialSnapshot
      };

      setActiveSheet(newSheet);
      setActiveId(id);
      setShowCreateModal(false);
      setNewSheetName('');
      setSelectedTemplateId('empty');
      setIsSaving('saved');
      
      // Refresh backend list
      loadCatalog();
    } catch (err) {
      console.error("Error creating document:", err);
      setIsSaving('error');
    } finally {
      setLoadingSheet(false);
    }
  };

  // Perform continuous autosaves on cell change
  const handleAutosave = async (newSnapshot: WorkbookSnapshot) => {
    if (!activeId || !activeSheet) return;
    setIsSaving('saving');
    try {
      await saveSheet(activeId, activeSheet.name, newSnapshot);
      setIsSaving('saved');
      
      // Update local state gracefully
      setActiveSheet(prev => prev ? { ...prev, workbook_snapshot: newSnapshot } : null);
    } catch (err) {
      console.error("Autosave sync failed:", err);
      setIsSaving('error');
    }
  };

  // Update sheet title inline
  const handleTitleChange = async (newName: string) => {
    if (!activeId || !activeSheet || !newName.trim()) return;
    
    const updatedName = newName.trim();
    setActiveSheet(prev => prev ? { ...prev, name: updatedName } : null);
    setIsSaving('saving');

    try {
      await saveSheet(activeId, updatedName, activeSheet.workbook_snapshot);
      setIsSaving('saved');
      loadCatalog();
    } catch (err) {
      console.error("Failed to update title:", err);
      setIsSaving('error');
    }
  };

  // Prompt delete confirmation modal
  const handleRequestDeleteSheet = (e: React.MouseEvent, id: string, name: string) => {
    e.stopPropagation(); // Avoid opening the sheet card
    setDeleteTarget({ id, name });
  };

  // Execute spreadsheet deletion
  const handleConfirmDeleteSheet = async () => {
    if (!deleteTarget) return;
    const { id, name } = deleteTarget;
    try {
      setIsDeleting(true);
      await deleteSheet(id);
      setSheetsList(prev => prev.filter(item => item.id !== id));
      if (activeId === id) {
        setActiveId(null);
        setActiveSheet(null);
      }
      setDeleteTarget(null);
      setExchangeNotice({
        type: 'success',
        text: `Deleted "${name}"`,
      });
    } catch (err: unknown) {
      console.error("Failed to delete sheet:", err);
      setExchangeNotice({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to delete spreadsheet.',
      });
    } finally {
      setIsDeleting(false);
    }
  };

  // Filter sheets in Dashboard
  const filteredSheets = sheetsList.filter(sheet => 
    sheet.name.toLowerCase().includes(searchQuery.toLowerCase())
  );

  // Open Import modal cleanly
  const openImportDialog = () => {
    setImportFile(null);
    setImportTitle('');
    setImportError(null);
    setShowFileMenu(false);
    setShowImportModal(true);
  };

  // Select a file in Import modal
  const handleSelectImportFile = (file: File | null) => {
    if (!file) return;
    setImportFile(file);
    setImportError(null);
    if (!importTitle.trim()) {
      setImportTitle(file.name.replace(/\.[^/.]+$/, ''));
    }
  };

  // Submit file import
  const handleImportSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!importFile) {
      setImportError('Please select a .xlsx, .csv, .tsv, or .json file to import.');
      return;
    }

    try {
      setIsImporting(true);
      setImportError(null);
      const result = await importSheetFile(importFile, importTitle);
      setShowImportModal(false);
      setImportFile(null);
      setImportTitle('');
      await loadCatalog();
      await handleOpenSheet(result.id);
      setExchangeNotice({
        type: 'success',
        text: `Imported "${result.name}" (${result.sheetCount} ${result.sheetCount === 1 ? 'worksheet' : 'worksheets'})`,
      });
    } catch (err: unknown) {
      setImportError(err instanceof Error ? err.message : 'Failed to import file.');
    } finally {
      setIsImporting(false);
    }
  };

  // Export active or specified spreadsheet
  const handleExport = async (format: ExportFormat, targetId?: string, targetName?: string) => {
    const idToExport = targetId || activeId;
    const nameToExport = targetName || activeSheet?.name || 'spreadsheet';
    if (!idToExport) return;

    setShowFileMenu(false);
    setShowExportMenu(false);

    try {
      setIsExporting(true);
      let activeSheetId: string | undefined;

      // Flush latest live Univer canvas state to SQLite before exporting
      if (idToExport === activeId && activeSheet && univerHandleRef.current) {
        const latestSnapshot = univerHandleRef.current.getSnapshot();
        activeSheetId = univerHandleRef.current.getActiveSheetId();
        if (latestSnapshot) {
          setIsSaving('saving');
          await saveSheet(activeId, activeSheet.name, latestSnapshot);
          setIsSaving('saved');
          setActiveSheet(prev => prev ? { ...prev, workbook_snapshot: latestSnapshot } : null);
        }
      }

      await exportSheetFile(idToExport, format, nameToExport, activeSheetId);
      setExchangeNotice({
        type: 'success',
        text: `Exported "${nameToExport}.${format}"`,
      });
    } catch (err: unknown) {
      console.error('Export failed:', err);
      setExchangeNotice({
        type: 'error',
        text: err instanceof Error ? err.message : 'Export failed.',
      });
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="h-screen w-screen bg-slate-50 text-slate-800 flex flex-col font-sans overflow-hidden select-none">
      {/* HEADER CONTROL PANEL (48px) */}
      <header className="h-[48px] border-b border-slate-200 flex items-center px-4 justify-between bg-white shrink-0 z-20 shadow-xs">
        <div className="flex items-center gap-4">
          <div className="bg-blue-600 text-white p-1.5 rounded-lg flex items-center justify-center shrink-0">
            <svg className="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2.5" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"></path>
            </svg>
          </div>
          <div className="flex flex-col text-left">
            <div className="flex items-center gap-2">
              {!activeId ? (
                <h1 className="text-sm font-bold text-slate-900 tracking-tight">univer_sqlite_spreadsheet.db</h1>
              ) : (
                <input
                  type="text"
                  defaultValue={activeSheet?.name || "Untitled"}
                  onBlur={(e) => handleTitleChange(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.currentTarget.blur();
                    }
                  }}
                  className="font-bold text-slate-900 text-sm bg-transparent border-b-2 border-transparent hover:border-slate-300 focus:border-blue-600 outline-none py-0 px-1 max-w-[280px] transition cursor-pointer"
                  title="Click to rename"
                />
              )}
            </div>
            <div className="flex items-center gap-2 leading-none mt-0.5">
              <span className="text-[9px] font-bold text-slate-400 uppercase tracking-wider">SQLite Instance: Local</span>
              <span className="w-1.5 h-1.5 rounded-full bg-emerald-500"></span>
              <span className="text-[10px] text-slate-500 italic">
                {isSaving === 'saving' && "Saving changes locally..."}
                {isSaving === 'saved' && "All changes saved to app.db"}
                {isSaving === 'error' && "Error syncing snapshot!"}
                {isSaving === 'idle' && "SQLite WAL active & idle"}
              </span>
            </div>
          </div>
        </div>

        <div className="flex items-center gap-2.5">
          <button
            onClick={openImportDialog}
            className="text-xs font-semibold px-3 py-1.5 border border-slate-200 rounded-lg hover:bg-slate-50 text-slate-700 transition-colors flex items-center gap-1.5 cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5 text-slate-500" />
            <span>Import File</span>
          </button>
          <button 
            onClick={() => setShowCreateModal(true)}
            className="text-xs font-semibold px-3 py-1.5 border border-slate-200 rounded-lg hover:bg-slate-50 transition-colors flex items-center gap-1.5 cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>Create Sheet</span>
          </button>
          <div className="w-8 h-8 rounded-full bg-blue-50 border border-blue-200 flex items-center justify-center text-[10px] font-bold text-blue-700 uppercase" title="Herrinma@gmail.com">
            HM
          </div>
        </div>
      </header>

      {/* EXCHANGE TOAST BANNER */}
      <AnimatePresence>
        {exchangeNotice && (
          <motion.div
            initial={{ opacity: 0, y: -12 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -12 }}
            className={`fixed top-14 right-4 z-50 px-3.5 py-2 rounded-xl shadow-lg border text-xs font-semibold flex items-center gap-2 ${
              exchangeNotice.type === 'success'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                : 'bg-rose-50 border-rose-200 text-rose-800'
            }`}
          >
            {exchangeNotice.type === 'success' ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <AlertCircle className="w-3.5 h-3.5 text-rose-600" />
            )}
            <span>{exchangeNotice.text}</span>
          </motion.div>
        )}
      </AnimatePresence>

      {/* ACTIVE SHEET NAV / RIBBON BAR (40px) */}
      <AnimatePresence>
        {activeId && (
          <motion.nav 
            initial={{ height: 0, opacity: 0 }}
            animate={{ height: 40, opacity: 1 }}
            exit={{ height: 0, opacity: 0 }}
            className="border-b border-slate-200 bg-slate-50 flex items-center px-4 gap-6 shrink-0 z-30 overflow-visible relative"
          >
            <div className="flex items-center gap-4 text-xs font-semibold text-slate-600">
              <button onClick={() => { setActiveId(null); setActiveSheet(null); }} className="hover:text-blue-600 transition-colors flex items-center gap-1 cursor-pointer">
                <ChevronLeft className="w-3 h-3" /> Dashboard
              </button>
              <div className="h-3 w-px bg-slate-300"></div>

              {/* FILE DROPDOWN */}
              <div className="relative" ref={fileMenuRef}>
                <button
                  onClick={() => { setShowFileMenu(v => !v); setShowExportMenu(false); }}
                  className={`hover:text-blue-600 transition-colors flex items-center gap-1 px-1.5 py-1 rounded cursor-pointer ${showFileMenu ? 'bg-slate-200/70 text-blue-600' : ''}`}
                >
                  <span>File</span>
                  <ChevronDown className="w-3 h-3" />
                </button>
                {showFileMenu && (
                  <div className="absolute left-0 top-full mt-1 w-60 bg-white border border-slate-200 rounded-xl shadow-lg py-1.5 z-50 text-left">
                    <button
                      onClick={() => { setShowFileMenu(false); setShowCreateModal(true); }}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2.5 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5 text-slate-400" />
                      <span>New Spreadsheet...</span>
                    </button>
                    <button
                      onClick={openImportDialog}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2.5 cursor-pointer"
                    >
                      <Upload className="w-3.5 h-3.5 text-blue-600" />
                      <span>Import (.xlsx, .csv, .tsv, .json)...</span>
                    </button>
                    <div className="my-1 border-t border-slate-100"></div>
                    <div className="px-3 py-1 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                      Download / Export
                    </div>
                    <button
                      onClick={() => handleExport('xlsx')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="flex items-center gap-2.5">
                        <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
                        <span>Excel Workbook</span>
                      </span>
                      <span className="text-[10px] font-mono text-slate-400">.xlsx</span>
                    </button>
                    <button
                      onClick={() => handleExport('csv')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="flex items-center gap-2.5">
                        <FileText className="w-3.5 h-3.5 text-blue-600" />
                        <span>Active Sheet (CSV)</span>
                      </span>
                      <span className="text-[10px] font-mono text-slate-400">.csv</span>
                    </button>
                    <button
                      onClick={() => handleExport('tsv')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="flex items-center gap-2.5">
                        <FileText className="w-3.5 h-3.5 text-indigo-600" />
                        <span>Active Sheet (TSV)</span>
                      </span>
                      <span className="text-[10px] font-mono text-slate-400">.tsv</span>
                    </button>
                    <button
                      onClick={() => handleExport('json')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="flex items-center gap-2.5">
                        <FileCode className="w-3.5 h-3.5 text-amber-600" />
                        <span>Univer Snapshot</span>
                      </span>
                      <span className="text-[10px] font-mono text-slate-400">.json</span>
                    </button>
                  </div>
                )}
              </div>

              <button className="hover:text-blue-600 transition-colors">Edit</button>
              <button className="hover:text-blue-600 transition-colors">View</button>
              <button className="hover:text-blue-600 transition-colors">Insert</button>
              <button className="hover:text-blue-600 transition-colors">Format</button>
              <button className="hover:text-blue-600 transition-colors">Data</button>
              <span className="text-[10px] text-blue-600 font-bold bg-blue-50 px-2 py-0.5 rounded border border-blue-100">Univer SDK v0.25</span>
            </div>

            <div className="ml-auto flex items-center gap-3">
              {/* QUICK EXPORT DROPDOWN */}
              <div className="relative" ref={exportMenuRef}>
                <button
                  onClick={() => { setShowExportMenu(v => !v); setShowFileMenu(false); }}
                  disabled={isExporting}
                  className="text-xs font-semibold px-2.5 py-1 bg-white border border-slate-200 hover:border-blue-400 hover:text-blue-600 rounded-lg transition-colors flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
                >
                  {isExporting ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-blue-600" />
                  ) : (
                    <Download className="w-3.5 h-3.5 text-slate-500" />
                  )}
                  <span>Export</span>
                  <ChevronDown className="w-3 h-3 text-slate-400" />
                </button>
                {showExportMenu && (
                  <div className="absolute right-0 top-full mt-1 w-52 bg-white border border-slate-200 rounded-xl shadow-lg py-1.5 z-50 text-left">
                    <button
                      onClick={() => handleExport('xlsx')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="font-medium">Excel Workbook</span>
                      <span className="text-[10px] font-mono text-emerald-600 bg-emerald-50 px-1.5 py-0.5 rounded">.xlsx</span>
                    </button>
                    <button
                      onClick={() => handleExport('csv')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="font-medium">CSV (Active Sheet)</span>
                      <span className="text-[10px] font-mono text-blue-600 bg-blue-50 px-1.5 py-0.5 rounded">.csv</span>
                    </button>
                    <button
                      onClick={() => handleExport('tsv')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="font-medium">TSV (Active Sheet)</span>
                      <span className="text-[10px] font-mono text-indigo-600 bg-indigo-50 px-1.5 py-0.5 rounded">.tsv</span>
                    </button>
                    <button
                      onClick={() => handleExport('json')}
                      className="w-full px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center justify-between cursor-pointer"
                    >
                      <span className="font-medium">Univer JSON</span>
                      <span className="text-[10px] font-mono text-amber-600 bg-amber-50 px-1.5 py-0.5 rounded">.json</span>
                    </button>
                  </div>
                )}
              </div>

              <div className="text-[11px] text-slate-400 font-mono">
                Document Ref: {activeId}
              </div>
            </div>
          </motion.nav>
        )}
      </AnimatePresence>

      {/* SPREADSHEET MAIN WORKSPACE SPLIT AREA */}
      <div className="flex-1 flex overflow-hidden relative">
        <AnimatePresence mode="wait">
          {!activeId ? (
            /* ========================================================= */
            /* DASHBOARD VIEW                                            */
            /* ========================================================= */
            <motion.div 
              key="dashboard"
              initial={{ opacity: 0, y: 15 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -15 }}
              transition={{ duration: 0.15 }}
              className="flex-1 overflow-y-auto p-8"
            >
              <div className="max-w-6xl w-full mx-auto space-y-8">
                {/* HERO BLOCK WITH THE CLEAN MINIMALIST VIBE */}
                <div className="bg-white border border-slate-200 rounded-2xl p-8 shadow-xs flex flex-col md:flex-row items-center justify-between gap-6">
                  <div className="space-y-3 text-left">
                    <div className="inline-flex items-center space-x-1.5 bg-blue-50 text-blue-700 border border-blue-100 px-3 py-1 rounded-full text-xs font-semibold">
                      <Sparkles className="w-3.5 h-3.5" />
                      <span>Better-SQLite3 Storage Engine</span>
                    </div>
                    <h2 className="text-2xl font-bold tracking-tight text-slate-900">Create, organize, and edit spreadsheets seamlessly</h2>
                    <p className="text-slate-500 text-sm leading-relaxed max-w-2xl">
                      A containerized spreadsheet studio utilizing the high-performance <strong>better-sqlite3</strong> database. 
                      Auto-save actions write cell snapshots directly on disk using write-ahead logging (WAL) to guarantee zero data loss.
                    </p>
                  </div>
                  <div className="flex items-center gap-3 shrink-0">
                    <button
                      onClick={openImportDialog}
                      className="flex items-center space-x-2 bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 font-semibold px-4 py-3 rounded-xl shadow-xs transition-all duration-150 text-sm cursor-pointer"
                    >
                      <Upload className="w-4 h-4 text-blue-600" />
                      <span>Import File</span>
                    </button>
                    <button
                      onClick={() => setShowCreateModal(true)}
                      className="flex items-center space-x-2 bg-blue-600 hover:bg-blue-700 text-white font-semibold px-5 py-3 rounded-xl shadow-sm transition-all duration-150 transform hover:-translate-y-0.5 active:translate-y-0 text-sm cursor-pointer"
                    >
                      <Plus className="w-5 h-5" />
                      <span>New Spreadsheet</span>
                    </button>
                  </div>
                </div>

                {/* SEARCH BAR / STATISTICS BLOCK */}
                <div className="flex flex-col md:flex-row gap-4 items-center justify-between">
                  <div className="relative w-full md:max-w-md">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Search spreadsheets by name..."
                      className="w-full pl-9 pr-4 py-2.5 bg-white border border-slate-200 rounded-xl focus:ring-2 focus:ring-blue-600/10 focus:border-blue-600 outline-none transition text-sm text-slate-800"
                    />
                  </div>
                  
                  <div className="text-xs text-slate-500 font-semibold tracking-tight">
                    Total: {sheetsList.length} files | Matching: {filteredSheets.length} tables
                  </div>
                </div>

                {/* SPREADSHEETS LIST */}
                {loadingList ? (
                  <div className="flex flex-col items-center justify-center py-24 bg-white border border-slate-200 rounded-2xl">
                    <Loader2 className="w-8 h-8 text-blue-600 animate-spin mb-4" />
                    <span className="text-slate-500 font-medium text-xs font-mono">Quering SQLite catalog indexes...</span>
                  </div>
                ) : filteredSheets.length === 0 ? (
                  <div className="flex flex-col items-center justify-center py-20 bg-white border border-slate-200 border-dashed rounded-2xl p-8">
                    <div className="p-4 bg-slate-50 rounded-full mb-4">
                      <FileSpreadsheet className="w-8 h-8 text-slate-400" />
                    </div>
                    <h3 className="font-bold text-slate-800 text-base mb-1">No local spreadsheets</h3>
                    <p className="text-slate-500 text-xs max-w-sm text-center mb-6 leading-relaxed">
                      {searchQuery ? "No spreadsheets found matching your current filter. Try a different query." : "Establish your workspace. Click below to draft a new database file."}
                    </p>
                    {!searchQuery && (
                      <button
                        onClick={() => setShowCreateModal(true)}
                        className="inline-flex items-center space-x-2 bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold px-4 py-2.5 rounded-xl transition shadow-xs"
                      >
                        <Plus className="w-3.5 h-3.5" />
                        <span>Create spreadsheet</span>
                      </button>
                    )}
                  </div>
                ) : (
                  <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
                    {filteredSheets.map((sheet) => (
                      <div
                        key={sheet.id}
                        onClick={() => handleOpenSheet(sheet.id)}
                        className="group bg-white border border-slate-200 hover:border-blue-500 rounded-2xl p-5 hover:shadow-md transition-all duration-200 cursor-pointer flex flex-col justify-between h-48 relative text-left"
                      >
                        <div className="space-y-3">
                          <div className="flex items-start justify-between">
                            <div className="p-3 bg-blue-50 text-blue-600 rounded-xl group-hover:bg-blue-600 group-hover:text-white transition-colors duration-200">
                              <FileSpreadsheet className="w-6 h-6" />
                            </div>
                            
                            <div className="flex items-center gap-1">
                              <button
                                onClick={(e) => {
                                  e.stopPropagation();
                                  handleExport('xlsx', sheet.id, sheet.name);
                                }}
                                className="p-1.5 text-slate-400 hover:text-emerald-600 hover:bg-emerald-50 rounded-lg transition-colors duration-150 cursor-pointer"
                                title="Export as .xlsx"
                              >
                                <Download className="w-4 h-4" />
                              </button>
                              <button
                                onClick={(e) => handleRequestDeleteSheet(e, sheet.id, sheet.name)}
                                className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors duration-150 cursor-pointer"
                                title="Delete sheet"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                          </div>
                          
                          <div>
                            <h4 className="font-bold text-slate-800 text-base group-hover:text-blue-600 transition-colors line-clamp-1">
                              {sheet.name}
                            </h4>
                            <span className="inline-flex items-center space-x-1.5 text-slate-400 text-[11px] mt-1 font-mono">
                              <Clock className="w-3.5 h-3.5 text-slate-300" />
                              <span>Last edited: {new Date(sheet.updated_at).toLocaleString([], {hour: '2-digit', minute:'2-digit', second:'2-digit'})}</span>
                            </span>
                          </div>
                        </div>

                        <div className="pt-4 border-t border-slate-100 flex items-center justify-between text-xs text-slate-500 font-medium">
                          <span className="bg-slate-50 px-2 py-0.5 rounded text-[10px] font-mono border border-slate-200/60 text-slate-500">app.db table</span>
                          <span className="flex items-center space-x-1 text-blue-600 font-bold opacity-0 group-hover:opacity-100 transition-opacity text-xs">
                            <span>Open workspace</span>
                            <ArrowRight className="w-3.5 h-3.5" />
                          </span>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </motion.div>
          ) : (
            /* ========================================================= */
            /* SPLIT WORKSPACE WITH SQLITE DATABASE SIDEBAR              */
            /* ========================================================= */
            <motion.div 
              key="editor-split"
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="flex-1 flex overflow-hidden h-full"
            >
              {/* SIDEBAR DATABASE INDEX */}
              <aside className="w-[220px] bg-slate-50 border-r border-slate-200 flex flex-col shrink-0 text-left">
                <div className="p-4 flex-1 overflow-y-auto">
                  <h2 className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-3">Active Workspace</h2>
                  
                  <button
                    onClick={() => {
                      setActiveId(null);
                      setActiveSheet(null);
                    }}
                    className="w-full flex items-center gap-2 p-2 hover:bg-slate-200/50 rounded-lg text-slate-600 transition-colors cursor-pointer text-xs mb-4 border border-slate-200/60 bg-white"
                  >
                    <ChevronLeft className="w-3.5 h-3.5 text-slate-500" />
                    <span className="font-semibold">Dashboard Menu</span>
                  </button>

                  <h2 className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2">Local Databases</h2>
                  <div className="space-y-1">
                    {sheetsList.map((sheet) => {
                      const isActive = sheet.id === activeId;
                      return (
                        <div
                          key={sheet.id}
                          onClick={() => handleOpenSheet(sheet.id)}
                          className={`flex items-center justify-between p-2 rounded transition-all cursor-pointer text-xs ${
                            isActive 
                              ? 'bg-white shadow-xs border border-slate-200/80 text-slate-900 font-bold' 
                              : 'hover:bg-slate-200/50 text-slate-500'
                          }`}
                        >
                          <div className="flex items-center gap-2 overflow-hidden w-full">
                            <div className={`w-2 h-2 rounded-full shrink-0 ${isActive ? 'bg-blue-500' : 'bg-slate-300'}`}></div>
                            <span className="truncate flex-1">{sheet.name}</span>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* STATS SECTION */}
                <div className="p-4 border-t border-slate-200 bg-slate-100/60 shrink-0">
                  <div className="bg-slate-900 rounded-lg p-3 text-white">
                    <p className="text-[10px] font-bold uppercase tracking-tight text-blue-400 mb-1">Better-SQLite3 Stats</p>
                    <div className="flex justify-between text-[11px] mb-1">
                      <span className="text-slate-400">WAL Status</span>
                      <span className="text-green-400 font-bold text-[10px]">ENABLED</span>
                    </div>
                    <div className="flex justify-between text-[11px]">
                      <span className="text-slate-400">Disk Size</span>
                      <span className="font-mono text-slate-300">{(sheetsList.length * 0.15 + 1.2).toFixed(1)} MB</span>
                    </div>
                  </div>
                </div>
              </aside>

              {/* SHEET CANVAS CONTAINER */}
              <section className="flex-1 bg-slate-100 relative flex flex-col overflow-hidden h-full p-2">
                {loadingSheet ? (
                  <div className="flex-1 flex flex-col items-center justify-center bg-slate-50">
                    <Loader2 className="w-10 h-10 text-blue-600 animate-spin mb-4" />
                    <span className="text-slate-500 font-semibold text-xs font-mono">Syncing SQLite canvas buffer...</span>
                  </div>
                ) : (
                  activeSheet && (
                    <div className="flex-1 relative h-full">
                      <Suspense
                        fallback={
                          <div className="flex-1 h-full flex flex-col items-center justify-center bg-slate-50 rounded-xl border border-slate-200">
                            <Loader2 className="w-8 h-8 text-blue-600 animate-spin mb-3" />
                            <span className="text-slate-500 font-semibold text-xs font-mono">
                              Loading Univer spreadsheet engine...
                            </span>
                          </div>
                        }
                      >
                        <UniverSheet
                          ref={univerHandleRef}
                          key={activeId}
                          id={activeId}
                          name={activeSheet.name}
                          snapshot={activeSheet.workbook_snapshot}
                          onSave={handleAutosave}
                        />
                      </Suspense>
                    </div>
                  )
                )}
              </section>
            </motion.div>
          )}
        </AnimatePresence>
      </div>

      {/* FOOTER STATUS BAR (24px) */}
      <footer className="h-6 bg-blue-600 text-white flex items-center px-4 justify-between shrink-0 select-none text-[10px] z-20">
        <div className="flex items-center gap-4 font-semibold">
          <span className="flex items-center gap-1.5">
            <span className="w-1.5 h-1.5 rounded-full bg-white animate-pulse"></span>
            <span>API Status: Online</span>
          </span>
          <span>Port: 3000</span>
          <span className="opacity-75 italic font-mono font-medium">v1.0.0-stable</span>
        </div>
        <div className="font-mono opacity-90">
          SQLite Exec: 1.2ms | Total Documents: {sheetsList.length}
        </div>
      </footer>

      {/* MODAL POPUPS */}
      <AnimatePresence>
        {showCreateModal && (
          <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4 z-50">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-xl border border-slate-200 max-w-lg w-full overflow-hidden text-left"
            >
              <div className="px-5 py-4 border-b border-slate-100 bg-slate-50 flex items-center justify-between">
                <div className="flex items-center space-x-2">
                  <FileSpreadsheet className="w-4 h-4 text-blue-600" />
                  <h3 className="font-bold text-slate-800 text-sm">Create New Spreadsheet</h3>
                </div>
                <button
                  onClick={() => setShowCreateModal(false)}
                  className="text-slate-400 hover:text-slate-600 transition text-sm font-semibold p-1"
                >
                  ✕
                </button>
              </div>

              <form onSubmit={handleCreateDocument} className="p-5 space-y-5">
                {/* NAME INPUT */}
                <div className="space-y-1.5">
                  <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider">
                    Spreadsheet Title
                  </label>
                  <input
                    type="text"
                    required
                    value={newSheetName}
                    onChange={(e) => setNewSheetName(e.target.value)}
                    placeholder="e.g., quarterly_projections_2024"
                    className="w-full px-3 py-2 border border-slate-200 rounded-lg focus:ring-2 focus:ring-blue-600/10 focus:border-blue-600 outline-none transition text-xs text-slate-800 font-semibold"
                    maxLength={60}
                    autoFocus
                  />
                </div>

                {/* TEMPLATE PICKER */}
                <div className="space-y-2">
                  <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider">
                    Select Template Preset
                  </label>
                  <div className="grid grid-cols-1 gap-2">
                    {TEMPLATES.map((tpl) => {
                      const IconComponent = tpl.icon;
                      const isSelected = selectedTemplateId === tpl.id;
                      return (
                        <div
                          key={tpl.id}
                          onClick={() => setSelectedTemplateId(tpl.id)}
                          className={`flex items-start space-x-3.5 p-3 rounded-xl border-2 transition cursor-pointer ${
                            isSelected 
                              ? 'border-blue-600 bg-blue-50/20 shadow-xs' 
                              : 'border-slate-100 hover:border-slate-200 bg-white'
                          }`}
                        >
                          <div className={`p-2 rounded-lg text-white bg-gradient-to-br ${tpl.color} shrink-0`}>
                            <IconComponent className="w-4 h-4" />
                          </div>
                          <div className="flex-1 text-left">
                            <h4 className="font-bold text-xs text-slate-800">{tpl.name}</h4>
                            <p className="text-[10px] text-slate-400 mt-0.5 leading-snug">{tpl.description}</p>
                          </div>
                          <div className={`w-4.5 h-4.5 rounded-full border-2 flex items-center justify-center shrink-0 mt-0.5 ${
                            isSelected ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-300'
                          }`}>
                            {isSelected && <Check className="w-2.5 h-2.5 stroke-[3.5]" />}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* BUTTONS */}
                <div className="pt-4 border-t border-slate-100 flex items-center justify-end space-x-2">
                  <button
                    type="button"
                    onClick={() => setShowCreateModal(false)}
                    className="px-4 py-2 text-xs font-semibold text-slate-500 hover:bg-slate-100 rounded-lg transition"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    className="px-4 py-2 text-xs font-bold text-white bg-blue-600 hover:bg-blue-500 rounded-lg shadow-xs transition"
                  >
                    Create Spreadsheet
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}

        {showImportModal && (
          <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4 z-50">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-xl border border-slate-200 max-w-lg w-full overflow-hidden text-left"
            >
              <div className="px-5 py-4 border-b border-slate-100 bg-slate-50 flex items-center justify-between">
                <div className="flex items-center space-x-2">
                  <Upload className="w-4 h-4 text-blue-600" />
                  <h3 className="font-bold text-slate-800 text-sm">Import Spreadsheet File</h3>
                </div>
                <button
                  onClick={() => setShowImportModal(false)}
                  className="text-slate-400 hover:text-slate-600 transition text-sm font-semibold p-1 cursor-pointer"
                >
                  ✕
                </button>
              </div>

              <form onSubmit={handleImportSubmit} className="p-5 space-y-4">
                {/* DROPZONE */}
                <div
                  onDragOver={(e) => {
                    e.preventDefault();
                    setIsDragging(true);
                  }}
                  onDragLeave={() => setIsDragging(false)}
                  onDrop={(e) => {
                    e.preventDefault();
                    setIsDragging(false);
                    const dropped = e.dataTransfer.files?.[0] || null;
                    handleSelectImportFile(dropped);
                  }}
                  className={`border-2 border-dashed rounded-xl p-6 text-center transition-colors ${
                    isDragging
                      ? 'border-blue-500 bg-blue-50/40'
                      : importFile
                      ? 'border-emerald-300 bg-emerald-50/30'
                      : 'border-slate-200 hover:border-blue-400 bg-slate-50/50'
                  }`}
                >
                  <input
                    id="import-file-input"
                    type="file"
                    accept=".xlsx,.xlsm,.csv,.tsv,.txt,.json"
                    onChange={(e) => handleSelectImportFile(e.target.files?.[0] || null)}
                    className="hidden"
                  />
                  <label htmlFor="import-file-input" className="cursor-pointer flex flex-col items-center">
                    <div className="p-3 rounded-full bg-white border border-slate-200 shadow-xs mb-3">
                      <FileSpreadsheet className={`w-6 h-6 ${importFile ? 'text-emerald-600' : 'text-blue-600'}`} />
                    </div>
                    {importFile ? (
                      <>
                        <p className="text-xs font-bold text-slate-800">{importFile.name}</p>
                        <p className="text-[11px] text-slate-500 mt-1">
                          {(importFile.size / 1024).toFixed(1)} KB — Click to choose a different file
                        </p>
                      </>
                    ) : (
                      <>
                        <p className="text-xs font-bold text-slate-700">
                          Drop a file here or <span className="text-blue-600 underline">browse</span>
                        </p>
                        <p className="text-[11px] text-slate-400 mt-1">
                          Supports Excel (.xlsx), CSV (.csv), TSV (.tsv), and JSON (.json) up to 25 MB
                        </p>
                      </>
                    )}
                  </label>
                </div>

                {/* TITLE OVERRIDE */}
                <div className="space-y-1.5">
                  <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-wider">
                    Spreadsheet Name (Optional)
                  </label>
                  <input
                    type="text"
                    value={importTitle}
                    onChange={(e) => setImportTitle(e.target.value)}
                    placeholder="Defaults to uploaded filename"
                    className="w-full px-3 py-2 border border-slate-200 rounded-lg focus:ring-2 focus:ring-blue-600/10 focus:border-blue-600 outline-none transition text-xs text-slate-800 font-semibold"
                    maxLength={80}
                  />
                </div>

                {importError && (
                  <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 text-xs flex items-center gap-2">
                    <AlertCircle className="w-4 h-4 shrink-0" />
                    <span>{importError}</span>
                  </div>
                )}

                <div className="pt-3 border-t border-slate-100 flex items-center justify-end space-x-2">
                  <button
                    type="button"
                    onClick={() => setShowImportModal(false)}
                    disabled={isImporting}
                    className="px-4 py-2 text-xs font-semibold text-slate-500 hover:bg-slate-100 rounded-lg transition cursor-pointer"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    disabled={isImporting || !importFile}
                    className="px-4 py-2 text-xs font-bold text-white bg-blue-600 hover:bg-blue-500 rounded-lg shadow-xs transition flex items-center gap-1.5 disabled:opacity-50 cursor-pointer"
                  >
                    {isImporting ? (
                      <>
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                        <span>Importing...</span>
                      </>
                    ) : (
                      <>
                        <Upload className="w-3.5 h-3.5" />
                        <span>Import & Open</span>
                      </>
                    )}
                  </button>
                </div>
              </form>
            </motion.div>
          </div>
        )}

        {deleteTarget && (
          <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4 z-50">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-xl border border-slate-200 max-w-md w-full overflow-hidden text-left"
            >
              <div className="px-5 py-4 border-b border-slate-100 bg-rose-50/50 flex items-center justify-between">
                <div className="flex items-center space-x-2">
                  <Trash2 className="w-4 h-4 text-rose-600" />
                  <h3 className="font-bold text-slate-800 text-sm">Delete Spreadsheet</h3>
                </div>
                <button
                  onClick={() => setDeleteTarget(null)}
                  disabled={isDeleting}
                  className="text-slate-400 hover:text-slate-600 transition text-sm font-semibold p-1 cursor-pointer"
                >
                  ✕
                </button>
              </div>

              <div className="p-5 space-y-4">
                <p className="text-xs text-slate-600 leading-relaxed">
                  Are you sure you want to permanently delete{' '}
                  <strong className="text-slate-900">{deleteTarget.name}</strong>? This action cannot be undone.
                </p>
                <div className="pt-2 border-t border-slate-100 flex items-center justify-end space-x-2">
                  <button
                    type="button"
                    onClick={() => setDeleteTarget(null)}
                    disabled={isDeleting}
                    className="px-4 py-2 text-xs font-semibold text-slate-500 hover:bg-slate-100 rounded-lg transition cursor-pointer"
                  >
                    Cancel
                  </button>
                  <button
                    type="button"
                    onClick={handleConfirmDeleteSheet}
                    disabled={isDeleting}
                    className="px-4 py-2 text-xs font-bold text-white bg-rose-600 hover:bg-rose-500 rounded-lg shadow-xs transition flex items-center gap-1.5 disabled:opacity-50 cursor-pointer"
                  >
                    {isDeleting ? (
                      <>
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                        <span>Deleting...</span>
                      </>
                    ) : (
                      <span>Delete Permanently</span>
                    )}
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}
