import React, { useState, useEffect, useMemo, useRef, useCallback } from 'react';
import * as XLSX from 'xlsx';
import {
  StickyNote,
  Calculator,
  Plus,
  Search,
  Pin,
  PinOff,
  Trash2,
  Copy,
  Check,
  Cloud,
  ArrowDownToLine,
  FileSpreadsheet,
  Delete,
  CornerDownLeft,
  ListPlus,
  X,
  CheckCircle2,
  AlertTriangle,
  RotateCcw,
} from 'lucide-react';
import { formatRupiah } from '../utils';
import {
  NoteItem,
  NoteCategory,
  NoteColor,
  NoteCalcItem,
  CalcOperator,
  NotesCalculatorStoreState,
  NOTES_CALCULATOR_STORAGE_KEY,
  NOTE_CATEGORIES,
  NOTE_COLOR_STYLES,
  NOTE_CATEGORY_BADGES,
  formatCalcNumber,
  getNoteCalcTotal,
  computeVerticalTapeTotal,
  parseTapeNumber,
} from '../utils/notesCalculatorData';
import {
  fetchNotesCalculatorFromSheet,
  saveNotesCalculatorToSheet,
} from '../sheetsService';

interface NotesCalculatorPageProps {
  spreadsheetId?: string | null;
  token?: string | null;
}

const getNowStamp = () => {
  const d = new Date();
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
};

const createEmptyNote = (): NoteItem => {
  const now = getNowStamp();
  return {
    id: `note-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    title: '',
    content: '',
    category: 'Umum',
    color: 'white',
    isPinned: false,
    calcItems: [],
    createdAt: now,
    updatedAt: now,
  };
};

const OP_CYCLE: CalcOperator[] = ['+', '-', '×', '÷'];

export default function NotesCalculatorPage({
  spreadsheetId,
  token,
}: NotesCalculatorPageProps) {
  const [storeState, setStoreState] = useState<NotesCalculatorStoreState>(() => {
    try {
      const raw = localStorage.getItem(NOTES_CALCULATOR_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.notes)) {
          return {
            notes: parsed.notes,
            updatedAt: Number(parsed.updatedAt) || 0,
          };
        }
      }
    } catch {}
    return { notes: [], updatedAt: 0 };
  });

  const [selectedNoteId, setSelectedNoteId] = useState<string | null>(() => {
    try {
      const raw = localStorage.getItem(NOTES_CALCULATOR_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed?.notes?.length > 0) return parsed.notes[0].id;
      }
    } catch {}
    return null;
  });

  // Filters
  const [searchQuery, setSearchQuery] = useState('');
  const [filterCategory, setFilterCategory] = useState<string>('ALL');
  const [onlyPinned, setOnlyPinned] = useState(false);

  // Sync UI state
  const [isSyncing, setIsSyncing] = useState(false);
  const [lastSyncTime, setLastSyncTime] = useState<string | null>(null);
  const [toast, setToast] = useState<{ msg: string; type: 'success' | 'error' } | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  // Vertical Scratchpad Calculator state (works standalone OR synced to active note)
  const [standaloneTape, setStandaloneTape] = useState<NoteCalcItem[]>([]);
  const [nextOp, setNextOp] = useState<CalcOperator>('+');
  const [inputNum, setInputNum] = useState('');
  const [inputLabel, setInputLabel] = useState('');
  const [editingLineId, setEditingLineId] = useState<string | null>(null);
  const [editingLineVal, setEditingLineVal] = useState('');
  const [copiedTotal, setCopiedTotal] = useState(false);
  const [showKeypad, setShowKeypad] = useState(true);

  const calcInputRef = useRef<HTMLInputElement>(null);
  const syncTimeoutRef = useRef<any>(null);
  const latestStateRef = useRef(storeState);
  latestStateRef.current = storeState;

  const showToast = useCallback((msg: string, type: 'success' | 'error' = 'success') => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 3500);
  }, []);

  // Persist to localStorage & debounced Cloud + Google Sheets sync
  const updateStore = useCallback(
    (updater: (prev: NotesCalculatorStoreState) => NotesCalculatorStoreState, immediate = false) => {
      setStoreState((prev) => {
        const next = updater(prev);
        const stamped: NotesCalculatorStoreState = {
          notes: next.notes,
          updatedAt: Date.now(),
        };
        latestStateRef.current = stamped;
        try {
          localStorage.setItem(NOTES_CALCULATOR_STORAGE_KEY, JSON.stringify(stamped));
        } catch {}

        if (syncTimeoutRef.current) clearTimeout(syncTimeoutRef.current);
        const runSync = async () => {
          setIsSyncing(true);
          try {
            await saveNotesCalculatorToSheet(spreadsheetId || '', latestStateRef.current, token || '');
            setLastSyncTime(new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }));
          } catch {}
          setIsSyncing(false);
        };

        if (immediate) {
          void runSync();
        } else {
          syncTimeoutRef.current = setTimeout(runSync, 900);
        }
        return stamped;
      });
    },
    [spreadsheetId, token]
  );

  // Pull from Cloud / Google Sheets on mount
  const handlePullFromSheet = useCallback(
    async (manual = false) => {
      setIsSyncing(true);
      try {
        const remote = await fetchNotesCalculatorFromSheet(spreadsheetId || '', token || '');
        if (remote && Array.isArray(remote.notes) && remote.notes.length > 0) {
          const localTs = latestStateRef.current.updatedAt || 0;
          const remoteTs = remote.updatedAt || 0;
          if (!manual && localTs > remoteTs && latestStateRef.current.notes.length > 0) {
            await saveNotesCalculatorToSheet(spreadsheetId || '', latestStateRef.current, token || '');
          } else {
            setStoreState(remote);
            latestStateRef.current = remote;
            try {
              localStorage.setItem(NOTES_CALCULATOR_STORAGE_KEY, JSON.stringify(remote));
            } catch {}
            setSelectedNoteId((cur) => cur || remote.notes[0]?.id || null);
          }
          setLastSyncTime(new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }));
          if (manual) showToast(`Berhasil menarik ${remote.notes.length} catatan dari Spreadsheet & Cloud.`);
        } else if (manual) {
          showToast('Belum ada catatan di Spreadsheet. Catatan lokal Anda siap disimpan.', 'error');
        }
      } catch {
        if (manual) showToast('Gagal menarik catatan dari Spreadsheet.', 'error');
      } finally {
        setIsSyncing(false);
      }
    },
    [spreadsheetId, token, showToast]
  );

  useEffect(() => {
    void handlePullFromSheet(false);
    return () => {
      if (syncTimeoutRef.current) clearTimeout(syncTimeoutRef.current);
    };
  }, [handlePullFromSheet]);

  const handleManualSaveToSheet = async () => {
    setIsSyncing(true);
    try {
      const res = await saveNotesCalculatorToSheet(spreadsheetId || '', latestStateRef.current, token || '');
      const t = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
      setLastSyncTime(t);
      if (res.sheetOk) {
        showToast(`${latestStateRef.current.notes.length} catatan berhasil disimpan ke Google Sheets (Tab 'Notes & Kalkulator') & Cloud!`);
      } else if (res.cloudOk) {
        showToast(`${latestStateRef.current.notes.length} catatan tersimpan ke Cloud! (Hubungkan Google OAuth untuk sync langsung ke tab Sheet).`);
      } else {
        showToast('Gagal menyimpan ke Cloud/Sheet. Cek koneksi internet.', 'error');
      }
    } catch {
      showToast('Gagal menyimpan ke Spreadsheet.', 'error');
    } finally {
      setIsSyncing(false);
    }
  };

  // Filtered & sorted notes
  const filteredNotes = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return [...storeState.notes]
      .filter((n) => {
        if (onlyPinned && !n.isPinned) return false;
        if (filterCategory !== 'ALL' && n.category !== filterCategory) return false;
        if (q) {
          const inTitle = (n.title || '').toLowerCase().includes(q);
          const inContent = (n.content || '').toLowerCase().includes(q);
          const inCalc = (n.calcItems || []).some(
            (c) => c.label.toLowerCase().includes(q) || c.expression.toLowerCase().includes(q)
          );
          if (!inTitle && !inContent && !inCalc) return false;
        }
        return true;
      })
      .sort((a, b) => {
        if (a.isPinned !== b.isPinned) return a.isPinned ? -1 : 1;
        return (b.updatedAt || '').localeCompare(a.updatedAt || '');
      });
  }, [storeState.notes, searchQuery, filterCategory, onlyPinned]);

  const activeNote = useMemo(
    () => storeState.notes.find((n) => n.id === selectedNoteId) || null,
    [storeState.notes, selectedNoteId]
  );

  // Active tape lines: directly bound to activeNote.calcItems when a note is selected!
  const tapeLines: NoteCalcItem[] = activeNote ? (activeNote.calcItems || []) : standaloneTape;

  const setTapeLines = useCallback(
    (updater: (prev: NoteCalcItem[]) => NoteCalcItem[]) => {
      if (activeNote) {
        const nextItems = updater(activeNote.calcItems || []);
        const now = getNowStamp();
        updateStore((prev) => ({
          ...prev,
          notes: prev.notes.map((n) =>
            n.id === activeNote.id ? { ...n, calcItems: nextItems, updatedAt: now } : n
          ),
        }));
      } else {
        setStandaloneTape(updater);
      }
    },
    [activeNote, updateStore]
  );

  const tapeTotal = useMemo(() => computeVerticalTapeTotal(tapeLines), [tapeLines]);

  // Note CRUD
  const handleCreateNote = () => {
    const fresh = createEmptyNote();
    if (!activeNote && standaloneTape.length > 0) {
      fresh.calcItems = standaloneTape;
      setStandaloneTape([]);
    }
    updateStore((prev) => ({ ...prev, notes: [fresh, ...prev.notes] }), true);
    setSelectedNoteId(fresh.id);
  };

  const handleUpdateActiveNote = (patch: Partial<NoteItem>) => {
    if (!selectedNoteId) return;
    const now = getNowStamp();
    updateStore((prev) => ({
      ...prev,
      notes: prev.notes.map((n) =>
        n.id === selectedNoteId ? { ...n, ...patch, updatedAt: now } : n
      ),
    }));
  };

  const handleTogglePin = (id: string, e?: React.MouseEvent) => {
    e?.stopPropagation();
    updateStore(
      (prev) => ({
        ...prev,
        notes: prev.notes.map((n) =>
          n.id === id ? { ...n, isPinned: !n.isPinned, updatedAt: getNowStamp() } : n
        ),
      }),
      true
    );
  };

  const handleDeleteNote = (id: string, e?: React.MouseEvent) => {
    e?.stopPropagation();
    const target = storeState.notes.find((n) => n.id === id);
    if (!window.confirm(`Hapus catatan "${target?.title || 'Tanpa Judul'}"?`)) return;
    updateStore(
      (prev) => ({
        ...prev,
        notes: prev.notes.filter((n) => n.id !== id),
      }),
      true
    );
    if (selectedNoteId === id) {
      const remaining = storeState.notes.filter((n) => n.id !== id);
      setSelectedNoteId(remaining[0]?.id || null);
    }
    showToast('Catatan dihapus.');
  };

  const formatTapeAsText = (lines: NoteCalcItem[]) => {
    const formatted = lines.map((l, idx) => {
      const op: CalcOperator = l.operator || (l.result < 0 ? '-' : '+');
      const val = l.amount !== undefined ? Math.abs(l.amount) : Math.abs(l.result);
      return `${idx + 1}. ${op} ${formatCalcNumber(val)}${l.label ? `  (${l.label})` : ''}`;
    });
    const total = computeVerticalTapeTotal(lines);
    const totalSign = total < 0 ? '-' : '+';
    return `${formatted.join('\n')}\n================\n${totalSign} ${formatCalcNumber(Math.abs(total))}`;
  };

  const handleCopyNoteText = (note: NoteItem) => {
    const parts: string[] = [];
    if (note.title) parts.push(note.title);
    if (note.content) parts.push(note.content);
    if (note.calcItems && note.calcItems.length > 0) {
      parts.push('\n' + formatTapeAsText(note.calcItems));
    }
    navigator.clipboard?.writeText(parts.join('\n')).catch(() => {});
    setCopiedId(note.id);
    setTimeout(() => setCopiedId(null), 1800);
    showToast('Isi catatan & hitungan disalin ke clipboard.');
  };

  // Vertical Scratchpad Calculator actions
  const commitTapeLine = (overrideOp?: CalcOperator, nextOpAfter?: CalcOperator) => {
    const raw = inputNum.trim();
    if (!raw) {
      if (overrideOp) setNextOp(overrideOp);
      return;
    }

    let opToUse: CalcOperator = overrideOp || nextOp;
    let numStr = raw;
    if (numStr.startsWith('+')) {
      opToUse = '+';
      numStr = numStr.slice(1);
    } else if (numStr.startsWith('-')) {
      opToUse = '-';
      numStr = numStr.slice(1);
    } else if (numStr.startsWith('*') || numStr.startsWith('×') || numStr.startsWith('x')) {
      opToUse = '×';
      numStr = numStr.slice(1);
    } else if (numStr.startsWith('/') || numStr.startsWith('÷')) {
      opToUse = '÷';
      numStr = numStr.slice(1);
    }

    const parsed = parseTapeNumber(numStr);
    if (isNaN(parsed)) return;

    const absVal = Math.abs(parsed);
    const newLine: NoteCalcItem = {
      id: `tape-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`,
      label: inputLabel.trim(),
      operator: opToUse,
      amount: absVal,
      expression: `${opToUse} ${formatCalcNumber(absVal)}`,
      result: opToUse === '-' ? -absVal : absVal,
    };

    setTapeLines((prev) => [...prev, newLine]);
    setInputNum('');
    setInputLabel('');
    if (nextOpAfter) setNextOp(nextOpAfter);
    calcInputRef.current?.focus();
  };

  const handleTapeKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      commitTapeLine();
    } else if (e.key === '+' && inputNum.trim().length > 0) {
      e.preventDefault();
      commitTapeLine(undefined, '+');
    } else if (e.key === '-' && inputNum.trim().length > 0) {
      e.preventDefault();
      commitTapeLine(undefined, '-');
    } else if ((e.key === '*' || e.key === 'x' || e.key === 'X') && inputNum.trim().length > 0) {
      e.preventDefault();
      commitTapeLine(undefined, '×');
    } else if (e.key === '/' && inputNum.trim().length > 0) {
      e.preventDefault();
      commitTapeLine(undefined, '÷');
    } else if (e.key === '+' && !inputNum.trim()) {
      e.preventDefault();
      setNextOp('+');
    } else if (e.key === '-' && !inputNum.trim()) {
      e.preventDefault();
      setNextOp('-');
    } else if ((e.key === '*' || e.key === 'x' || e.key === 'X') && !inputNum.trim()) {
      e.preventDefault();
      setNextOp('×');
    } else if (e.key === '/' && !inputNum.trim()) {
      e.preventDefault();
      setNextOp('÷');
    } else if (e.key === 'Escape') {
      setInputNum('');
      setInputLabel('');
    }
  };

  const handleCycleLineOperator = (lineId: string) => {
    setTapeLines((prev) =>
      prev.map((l) => {
        if (l.id !== lineId) return l;
        const curOp: CalcOperator = l.operator || (l.result < 0 ? '-' : '+');
        const nextOperator = OP_CYCLE[(OP_CYCLE.indexOf(curOp) + 1) % OP_CYCLE.length];
        const absVal = l.amount !== undefined ? Math.abs(l.amount) : Math.abs(l.result);
        return {
          ...l,
          operator: nextOperator,
          amount: absVal,
          expression: `${nextOperator} ${formatCalcNumber(absVal)}`,
          result: nextOperator === '-' ? -absVal : absVal,
        };
      })
    );
  };

  const handleSaveEditedLine = (lineId: string) => {
    const parsed = parseTapeNumber(editingLineVal);
    if (!isNaN(parsed)) {
      const absVal = Math.abs(parsed);
      setTapeLines((prev) =>
        prev.map((l) => {
          if (l.id !== lineId) return l;
          const op: CalcOperator = l.operator || (l.result < 0 ? '-' : '+');
          return {
            ...l,
            operator: op,
            amount: absVal,
            expression: `${op} ${formatCalcNumber(absVal)}`,
            result: op === '-' ? -absVal : absVal,
          };
        })
      );
    }
    setEditingLineId(null);
  };

  const handleDeleteTapeLine = (lineId: string) => {
    setTapeLines((prev) => prev.filter((l) => l.id !== lineId));
  };

  const handleUpdateLineLabel = (lineId: string, nextLabel: string) => {
    setTapeLines((prev) =>
      prev.map((l) => (l.id === lineId ? { ...l, label: nextLabel } : l))
    );
  };

  const handleClearTape = () => {
    if (tapeLines.length === 0) return;
    if (!window.confirm('Kosongkan semua baris di kalkulator kertas ini?')) return;
    setTapeLines(() => []);
    setNextOp('+');
    setInputNum('');
    setInputLabel('');
  };

  const handleCopyTotal = () => {
    navigator.clipboard?.writeText(formatCalcNumber(tapeTotal)).catch(() => {});
    setCopiedTotal(true);
    setTimeout(() => setCopiedTotal(false), 1500);
    showToast(`Total (${formatCalcNumber(tapeTotal)}) disalin!`);
  };

  const handleInsertTapeIntoNoteText = () => {
    if (tapeLines.length === 0) return;
    const textBlock = formatTapeAsText(tapeLines);
    if (!activeNote) {
      const fresh = createEmptyNote();
      fresh.title = `Hitungan ${new Date().toLocaleDateString('id-ID')}`;
      fresh.category = 'Keuangan';
      fresh.content = textBlock;
      fresh.calcItems = tapeLines;
      updateStore((prev) => ({ ...prev, notes: [fresh, ...prev.notes] }), true);
      setSelectedNoteId(fresh.id);
      setStandaloneTape([]);
      showToast('Catatan baru dibuat & hitungan kertas disimpan!');
    } else {
      handleUpdateActiveNote({
        content: activeNote.content ? `${activeNote.content}\n\n${textBlock}` : textBlock,
      });
      showToast('Rincian hitungan kertas disalin ke isi catatan!');
    }
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const rows = storeState.notes.map((n, idx) => ({
      No: idx + 1,
      Judul: n.title || 'Tanpa Judul',
      Kategori: n.category,
      Pin: n.isPinned ? 'Ya' : 'Tidak',
      'Isi Catatan': n.content,
      'Rincian Hitungan': (n.calcItems || [])
        .map((c) => `${c.operator || '+'} ${formatCalcNumber(c.amount ?? Math.abs(c.result))}${c.label ? ` (${c.label})` : ''}`)
        .join(' | '),
      'Total Hitungan': getNoteCalcTotal(n),
      Dibuat: n.createdAt,
      Diperbarui: n.updatedAt,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Notes & Kalkulator');
    XLSX.writeFile(wb, `Notes-Kalkulator-Basco-${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  return (
    <div className="space-y-4">
      {/* Toast */}
      {toast && (
        <div
          className={`fixed bottom-5 right-5 z-50 px-4 py-3 rounded-2xl shadow-lg border text-xs font-bold flex items-center gap-2 ${
            toast.type === 'success'
              ? 'bg-emerald-900 text-white border-emerald-700'
              : 'bg-rose-900 text-white border-rose-700'
          }`}
        >
          {toast.type === 'success' ? (
            <CheckCircle2 className="h-4 w-4 text-emerald-300" />
          ) : (
            <AlertTriangle className="h-4 w-4 text-rose-300" />
          )}
          <span>{toast.msg}</span>
        </div>
      )}

      {/* Header & Toolbar */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex items-center gap-2.5 flex-wrap">
          <StickyNote className="h-5 w-5 text-amber-600 shrink-0" />
          <span className="text-sm font-bold text-slate-900">{storeState.notes.length} Catatan</span>
          {lastSyncTime && (
            <span className="text-xs text-slate-400">
              • Sinkron {lastSyncTime}
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => void handlePullFromSheet(true)}
            disabled={isSyncing}
            className="px-3 py-1.5 text-xs font-bold bg-slate-50 text-slate-700 border border-slate-200 rounded-xl hover:bg-slate-100 transition flex items-center gap-1.5 cursor-pointer"
          >
            <ArrowDownToLine className="h-3.5 w-3.5" />
            <span>Tarik Sheet</span>
          </button>
          <button
            type="button"
            onClick={() => void handleManualSaveToSheet()}
            disabled={isSyncing}
            className="px-3 py-1.5 text-xs font-bold bg-emerald-600 text-white rounded-xl hover:bg-emerald-700 transition flex items-center gap-1.5 cursor-pointer"
          >
            <Cloud className="h-3.5 w-3.5" />
            <span>{isSyncing ? 'Menyimpan...' : 'Simpan ke Sheet'}</span>
          </button>
          <button
            type="button"
            onClick={handleExportExcel}
            className="px-3 py-1.5 text-xs font-bold bg-teal-50 text-teal-800 border border-teal-200 rounded-xl hover:bg-teal-100 transition flex items-center gap-1.5 cursor-pointer"
          >
            <FileSpreadsheet className="h-3.5 w-3.5" />
            <span>Export Excel</span>
          </button>
          <button
            type="button"
            onClick={handleCreateNote}
            className="px-3.5 py-1.5 text-xs font-black bg-amber-500 text-slate-950 rounded-xl hover:bg-amber-600 transition flex items-center gap-1.5 cursor-pointer"
          >
            <Plus className="h-4 w-4 stroke-[2.5]" />
            <span>Catatan Baru</span>
          </button>
        </div>
      </div>

      {/* Main 2-Column Workspace */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
        {/* LEFT COLUMN (6/12): Active Note Editor & Notes List */}
        <div className="lg:col-span-6 space-y-4">
          {activeNote ? (
            <div
              className={`rounded-2xl border p-4 sm:p-5 shadow-xs space-y-3 transition ${NOTE_COLOR_STYLES[activeNote.color].cardBg} ${NOTE_COLOR_STYLES[activeNote.color].border}`}
            >
              {/* Editor Top Row */}
              <div className="flex flex-wrap items-center justify-between gap-2 pb-2.5 border-b border-slate-200/70">
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={activeNote.category}
                    onChange={(e) => handleUpdateActiveNote({ category: e.target.value as NoteCategory })}
                    className="px-2.5 py-1 bg-white/90 border border-slate-200 rounded-lg text-xs font-bold text-slate-700 focus:outline-none focus:border-amber-500"
                  >
                    {NOTE_CATEGORIES.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>

                  <div className="flex items-center gap-1.5 bg-white/80 px-2 py-1 rounded-lg border border-slate-200/80">
                    {(Object.keys(NOTE_COLOR_STYLES) as NoteColor[]).map((col) => (
                      <button
                        key={col}
                        type="button"
                        onClick={() => handleUpdateActiveNote({ color: col })}
                        title={NOTE_COLOR_STYLES[col].label}
                        className={`w-4 h-4 rounded-full cursor-pointer transition ${NOTE_COLOR_STYLES[col].dot} ${
                          activeNote.color === col ? `ring-2 ring-offset-1 ${NOTE_COLOR_STYLES[col].activeRing}` : 'opacity-70 hover:opacity-100'
                        }`}
                      />
                    ))}
                  </div>
                </div>

                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => handleTogglePin(activeNote.id)}
                    className={`px-2.5 py-1 rounded-lg text-xs font-bold border flex items-center gap-1 cursor-pointer transition ${
                      activeNote.isPinned
                        ? 'bg-amber-500 text-slate-950 border-amber-500'
                        : 'bg-white/90 text-slate-600 border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    {activeNote.isPinned ? <PinOff className="h-3.5 w-3.5" /> : <Pin className="h-3.5 w-3.5" />}
                    <span>{activeNote.isPinned ? 'Tersemat' : 'Sematkan'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => handleCopyNoteText(activeNote)}
                    className="px-2.5 py-1 bg-white/90 text-slate-700 border border-slate-200 rounded-lg text-xs font-bold hover:bg-slate-50 flex items-center gap-1 cursor-pointer"
                  >
                    {copiedId === activeNote.id ? (
                      <Check className="h-3.5 w-3.5 text-emerald-600" />
                    ) : (
                      <Copy className="h-3.5 w-3.5" />
                    )}
                    <span>Salin</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => handleDeleteNote(activeNote.id)}
                    className="p-1.5 bg-white/90 text-slate-400 hover:text-rose-600 border border-slate-200 rounded-lg cursor-pointer"
                    title="Hapus catatan"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>

              <input
                type="text"
                value={activeNote.title}
                onChange={(e) => handleUpdateActiveNote({ title: e.target.value })}
                placeholder="Judul catatan... (misal: Belanja Mingguan, Hitung Kasir, dll)"
                className="w-full bg-transparent text-base sm:text-lg font-black text-slate-900 placeholder:text-slate-400 focus:outline-none"
              />

              <textarea
                value={activeNote.content}
                onChange={(e) => handleUpdateActiveNote({ content: e.target.value })}
                rows={8}
                placeholder="Tulis catatan Anda di sini... Hitungan pada Kalkulator Kertas di sebelah kanan otomatis tersimpan bersama catatan ini."
                className="w-full bg-white/75 border border-slate-200/80 rounded-xl p-3 text-xs sm:text-sm text-slate-800 leading-relaxed focus:bg-white focus:outline-none focus:border-amber-500 resize-y"
              />

              <div className="flex items-center justify-between text-[10.5px] text-slate-400 font-medium pt-0.5">
                <span>Dibuat: {activeNote.createdAt}</span>
                <span>Diperbarui: {activeNote.updatedAt} (Auto-sync aktif)</span>
              </div>
            </div>
          ) : (
            <div className="bg-white border border-dashed border-slate-300 rounded-2xl p-8 text-center space-y-3">
              <StickyNote className="h-10 w-10 text-amber-400 mx-auto" />
              <div>
                <h3 className="text-sm font-black text-slate-800">Belum Ada Catatan Dipilih</h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  Klik <strong>+ Catatan Baru</strong> untuk mulai menulis, atau langsung hitung di Kalkulator Kertas di sebelah kanan.
                </p>
              </div>
              <button
                type="button"
                onClick={handleCreateNote}
                className="px-4 py-2 bg-amber-500 hover:bg-amber-600 text-slate-950 font-black text-xs rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Plus className="h-4 w-4" />
                <span>Buat Catatan Pertama</span>
              </button>
            </div>
          )}

          {/* Notes List */}
          <div className="bg-white border border-slate-200/90 rounded-2xl p-4 shadow-xs space-y-3">
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative flex-1 min-w-[180px]">
                <Search className="h-3.5 w-3.5 absolute left-3 top-2.5 text-slate-400" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Cari judul, isi catatan, atau hitungan..."
                  className="w-full pl-8 pr-3 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-semibold focus:bg-white focus:outline-none focus:border-amber-500"
                />
              </div>
              <select
                value={filterCategory}
                onChange={(e) => setFilterCategory(e.target.value)}
                className="px-2.5 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-700"
              >
                <option value="ALL">Semua Kategori</option>
                {NOTE_CATEGORIES.map((c) => (
                  <option key={c} value={c}>
                    {c}
                  </option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => setOnlyPinned(!onlyPinned)}
                className={`px-2.5 py-1.5 rounded-xl text-xs font-bold border flex items-center gap-1 cursor-pointer transition ${
                  onlyPinned
                    ? 'bg-amber-100 text-amber-900 border-amber-300'
                    : 'bg-slate-50 text-slate-600 border-slate-200 hover:bg-slate-100'
                }`}
              >
                <Pin className="h-3.5 w-3.5" />
                <span>Disematkan</span>
              </button>
            </div>

            {filteredNotes.length === 0 ? (
              <div className="py-8 text-center text-xs text-slate-400">
                {storeState.notes.length === 0
                  ? 'Belum ada catatan tersimpan.'
                  : 'Tidak ada catatan yang cocok dengan pencarian/filter.'}
              </div>
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {filteredNotes.map((note) => {
                  const isSelected = note.id === selectedNoteId;
                  const calcTotal = getNoteCalcTotal(note);
                  const style = NOTE_COLOR_STYLES[note.color] || NOTE_COLOR_STYLES.white;
                  return (
                    <div
                      key={note.id}
                      onClick={() => setSelectedNoteId(note.id)}
                      className={`p-3 rounded-xl border cursor-pointer transition space-y-1.5 ${style.cardBg} ${
                        isSelected
                          ? 'border-amber-500 ring-2 ring-amber-400/40 shadow-xs'
                          : `${style.border} hover:border-slate-300`
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div className="font-black text-xs text-slate-900 line-clamp-1">
                          {note.title || 'Tanpa Judul'}
                        </div>
                        <div className="flex items-center gap-1 shrink-0">
                          <button
                            type="button"
                            onClick={(e) => handleTogglePin(note.id, e)}
                            className={`p-1 rounded cursor-pointer ${
                              note.isPinned ? 'text-amber-600' : 'text-slate-300 hover:text-slate-500'
                            }`}
                            title={note.isPinned ? 'Lepas sematan' : 'Sematkan'}
                          >
                            <Pin className="h-3 w-3" />
                          </button>
                          <button
                            type="button"
                            onClick={(e) => handleDeleteNote(note.id, e)}
                            className="p-1 text-slate-300 hover:text-rose-600 rounded cursor-pointer"
                            title="Hapus"
                          >
                            <Trash2 className="h-3 w-3" />
                          </button>
                        </div>
                      </div>

                      <p className="text-[11px] text-slate-600 line-clamp-2 whitespace-pre-line min-h-[28px]">
                        {note.content || 'Belum ada isi catatan...'}
                      </p>

                      <div className="flex items-center justify-between gap-2 pt-1">
                        <div className="flex items-center gap-1.5 flex-wrap">
                          <span
                            className={`px-1.5 py-0.5 rounded border text-[9.5px] font-bold ${
                              NOTE_CATEGORY_BADGES[note.category] || NOTE_CATEGORY_BADGES.Umum
                            }`}
                          >
                            {note.category}
                          </span>
                          {(note.calcItems?.length || 0) > 0 && (
                            <span
                              className={`px-1.5 py-0.5 rounded border text-[9.5px] font-mono font-bold ${
                                calcTotal < 0
                                  ? 'bg-rose-50 text-rose-700 border-rose-200'
                                  : 'bg-emerald-50 text-emerald-700 border-emerald-200'
                              }`}
                            >
                              {calcTotal < 0 ? '-' : '+'} {formatCalcNumber(Math.abs(calcTotal))}
                            </span>
                          )}
                        </div>
                        <span className="text-[9.5px] text-slate-400 font-mono">
                          {note.updatedAt.slice(5, 16)}
                        </span>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>

        {/* RIGHT COLUMN (6/12): Vertical Scratchpad Paper-Tape Calculator + Inline Notes */}
        <div className="lg:col-span-6 space-y-3 lg:sticky lg:top-20">
          <div className="bg-white border border-slate-200/90 rounded-2xl shadow-xs overflow-hidden">
            {/* Scratchpad Tab Header */}
            <div className="bg-slate-100/90 border-b border-slate-200 px-3.5 py-2.5 flex items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <div className="p-1.5 bg-white border border-slate-200 rounded-lg text-slate-800 shadow-2xs">
                  <Calculator className="h-3.5 w-3.5" />
                </div>
                <div>
                  <h3 className="text-xs font-black text-slate-900">Scratchpad (Kalkulator Kertas + Notes)</h3>
                  <p className="text-[10px] text-slate-500">
                    {activeNote
                      ? `Terhubung ke: ${activeNote.title || 'Catatan Aktif'}`
                      : 'Hitung ke bawah + catat keterangan langsung di samping angka'}
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => setShowKeypad(!showKeypad)}
                  className="px-2 py-1 text-[10px] font-bold bg-white border border-slate-200 text-slate-600 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  {showKeypad ? 'Tutup Keypad' : 'Keypad'}
                </button>
                {tapeLines.length > 0 && (
                  <button
                    type="button"
                    onClick={handleClearTape}
                    className="p-1.5 text-slate-400 hover:text-rose-600 bg-white border border-slate-200 rounded-lg cursor-pointer"
                    title="Kosongkan semua baris"
                  >
                    <RotateCcw className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>
            </div>

            {/* Paper Column Labels */}
            <div className="flex items-center h-7 bg-[#f2f4ee] border-b border-slate-200 text-[10px] font-extrabold uppercase tracking-wider text-slate-500">
              <div className="w-9 shrink-0 text-right pr-2 border-r-2 border-double border-emerald-500/50 h-full flex items-center justify-end">
                #
              </div>
              <div className="w-8 shrink-0 text-center">Op</div>
              <div className="w-28 sm:w-32 shrink-0 text-right pr-2.5 border-r border-slate-200/90 h-full flex items-center justify-end">
                Angka
              </div>
              <div className="flex-1 min-w-0 pl-2.5">Notes / Keterangan</div>
              <div className="w-7 shrink-0" />
            </div>

            {/* Ruled Paper Tape Area (Matches Scratchpad screenshot + Inline Notes Column) */}
            <div
              className="bg-[#f9faf7] font-mono text-sm min-h-[220px] max-h-[420px] overflow-y-auto"
              style={{
                backgroundImage:
                  'repeating-linear-gradient(to bottom, transparent, transparent 35px, #e5e7eb 35px, #e5e7eb 36px)',
              }}
            >
              {/* Existing Tape Rows */}
              {tapeLines.length === 0 ? (
                <div className="flex items-center h-[72px] px-4 text-xs font-sans text-slate-400">
                  Ketik angka di bawah lalu tekan <strong className="mx-1 text-slate-600">Enter</strong>, <strong className="mx-1 text-slate-600">+</strong>, atau <strong className="mx-1 text-rose-600">-</strong>
                </div>
              ) : (
                <div>
                  {tapeLines.map((line, idx) => {
                    const op: CalcOperator = line.operator || (line.result < 0 ? '-' : '+');
                    const absVal = line.amount !== undefined ? Math.abs(line.amount) : Math.abs(line.result);
                    const isMinus = op === '-';
                    const isEditing = editingLineId === line.id;

                    return (
                      <div
                        key={line.id}
                        className="group flex items-center h-[36px] hover:bg-amber-50/60 transition"
                      >
                        {/* Left Gutter: Line Number */}
                        <div className="w-9 shrink-0 text-right pr-2 text-xs font-semibold text-indigo-400 select-none border-r-2 border-double border-emerald-500/50 h-full flex items-center justify-end">
                          {idx + 1}
                        </div>

                        {/* Operator (Click to cycle +, -, ×, ÷) */}
                        <button
                          type="button"
                          onClick={() => handleCycleLineOperator(line.id)}
                          title="Klik untuk ubah tanda (+ / - / × / ÷)"
                          className={`w-8 shrink-0 text-center font-black text-base cursor-pointer hover:scale-110 transition ${
                            isMinus
                              ? 'text-rose-600'
                              : op === '+'
                              ? 'text-slate-900'
                              : 'text-indigo-600'
                          }`}
                        >
                          {op}
                        </button>

                        {/* Number (Click to edit inline) */}
                        <div className="w-28 sm:w-32 shrink-0 flex items-center justify-end pr-2.5 border-r border-slate-200/80 h-full">
                          {isEditing ? (
                            <input
                              type="text"
                              autoFocus
                              value={editingLineVal}
                              onChange={(e) => setEditingLineVal(e.target.value)}
                              onBlur={() => handleSaveEditedLine(line.id)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') handleSaveEditedLine(line.id);
                                if (e.key === 'Escape') setEditingLineId(null);
                              }}
                              className="w-24 text-right bg-white border border-amber-400 rounded px-1.5 py-0.5 text-sm font-bold text-slate-900 focus:outline-none"
                            />
                          ) : (
                            <button
                              type="button"
                              onClick={() => {
                                setEditingLineId(line.id);
                                setEditingLineVal(String(absVal));
                              }}
                              title="Klik untuk ubah angka"
                              className={`text-right font-bold text-[15px] tracking-wide cursor-pointer hover:underline truncate ${
                                isMinus ? 'text-rose-600' : 'text-slate-900'
                              }`}
                            >
                              {formatCalcNumber(absVal)}
                            </button>
                          )}
                        </div>

                        {/* Inline Editable Note beside the number */}
                        <div className="flex-1 min-w-0 h-full flex items-center pl-2.5 pr-1">
                          <input
                            type="text"
                            value={line.label || ''}
                            onChange={(e) => handleUpdateLineLabel(line.id, e.target.value)}
                            placeholder="Tulis catatan..."
                            className="w-full bg-transparent font-sans text-xs font-medium text-slate-700 placeholder:text-slate-300 focus:bg-white/90 focus:px-1.5 focus:py-0.5 focus:rounded focus:outline-none focus:ring-1 focus:ring-amber-400"
                          />
                        </div>

                        {/* Remove line button */}
                        <button
                          type="button"
                          onClick={() => handleDeleteTapeLine(line.id)}
                          className="w-7 shrink-0 flex items-center justify-center text-slate-300 hover:text-rose-500 opacity-0 group-hover:opacity-100 transition cursor-pointer"
                          title="Hapus baris"
                        >
                          <X className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    );
                  })}
                </div>
              )}

              {/* Active Input Line (Next row on the paper: Number + Inline Note) */}
              <div className="flex items-center h-[36px] bg-amber-50/50 border-t border-amber-200/60">
                <div className="w-9 shrink-0 text-right pr-2 text-xs font-bold text-amber-600 select-none border-r-2 border-double border-emerald-500/50 h-full flex items-center justify-end">
                  {tapeLines.length + 1}
                </div>
                <button
                  type="button"
                  onClick={() => setNextOp(OP_CYCLE[(OP_CYCLE.indexOf(nextOp) + 1) % OP_CYCLE.length])}
                  title="Klik untuk ganti operator (+ / - / × / ÷)"
                  className={`w-8 shrink-0 text-center font-black text-base cursor-pointer ${
                    nextOp === '-'
                      ? 'text-rose-600'
                      : nextOp === '+'
                      ? 'text-slate-900'
                      : 'text-indigo-600'
                  }`}
                >
                  {nextOp}
                </button>
                <div className="w-28 sm:w-32 shrink-0 border-r border-amber-200/70 h-full flex items-center">
                  <input
                    ref={calcInputRef}
                    type="text"
                    inputMode="decimal"
                    value={inputNum}
                    onChange={(e) => setInputNum(e.target.value)}
                    onKeyDown={handleTapeKeyDown}
                    placeholder="Angka..."
                    className={`w-full bg-transparent text-right pr-2.5 font-bold text-[15px] focus:outline-none placeholder:text-slate-300 placeholder:font-sans placeholder:text-xs ${
                      nextOp === '-' ? 'text-rose-600' : 'text-slate-900'
                    }`}
                  />
                </div>
                <div className="flex-1 min-w-0 h-full flex items-center pl-2.5 pr-1">
                  <input
                    type="text"
                    value={inputLabel}
                    onChange={(e) => setInputLabel(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && inputNum.trim()) {
                        e.preventDefault();
                        commitTapeLine();
                      }
                    }}
                    placeholder="Catatan baris (misal: makan, bensin)..."
                    className="w-full bg-transparent font-sans text-xs font-medium text-slate-700 placeholder:text-slate-400 focus:outline-none"
                  />
                </div>
                <button
                  type="button"
                  onClick={() => commitTapeLine()}
                  disabled={!inputNum.trim()}
                  className="w-7 shrink-0 flex items-center justify-center text-amber-600 hover:text-amber-800 disabled:opacity-25 cursor-pointer"
                  title="Tambah baris (Enter)"
                >
                  <CornerDownLeft className="h-3.5 w-3.5" />
                </button>
              </div>

              {/* Double Horizontal Line & Total Row (Just like Scratchpad!) */}
              <div className="flex items-center h-[42px] bg-[#f4f6f1] border-t-[3px] border-double border-slate-500">
                {/* Copy Total Icon in Left Gutter */}
                <div className="w-9 shrink-0 border-r-2 border-double border-emerald-500/50 h-full flex items-center justify-center">
                  <button
                    type="button"
                    onClick={handleCopyTotal}
                    title="Salin total"
                    className="p-1 text-slate-500 hover:text-emerald-700 cursor-pointer transition"
                  >
                    {copiedTotal ? (
                      <Check className="h-3.5 w-3.5 text-emerald-600" />
                    ) : (
                      <Copy className="h-3.5 w-3.5" />
                    )}
                  </button>
                </div>

                {/* Total Sign */}
                <div
                  className={`w-8 shrink-0 text-center font-black text-base ${
                    tapeTotal < 0 ? 'text-rose-600' : 'text-slate-950'
                  }`}
                >
                  {tapeTotal < 0 ? '-' : '+'}
                </div>

                {/* Bold Total Amount */}
                <div className="w-28 sm:w-32 shrink-0 text-right pr-2.5 border-r border-slate-300/70 h-full flex items-center justify-end">
                  <span
                    className={`font-black text-base sm:text-lg tracking-wide truncate ${
                      tapeTotal < 0 ? 'text-rose-600' : 'text-slate-950'
                    }`}
                  >
                    {formatCalcNumber(Math.abs(tapeTotal))}
                  </span>
                </div>
                <div className="flex-1 min-w-0 pl-2.5 font-sans text-[11px] font-extrabold text-slate-500 uppercase tracking-wider">
                  Total ({tapeLines.length} baris)
                </div>
                <div className="w-7 shrink-0" />
              </div>
            </div>

            {/* Insert to Text CTA + Keypad */}
            <div className="p-3 bg-white border-t border-slate-200 space-y-2.5">
              <div className="flex items-center justify-between gap-2">
                <span className="text-[10.5px] text-slate-500 font-medium">
                  Tips: Tekan <strong className="text-slate-700">Tab</strong> dari angka ke catatan, lalu <strong className="text-slate-700">Enter</strong>.
                </span>
                <button
                  type="button"
                  onClick={handleInsertTapeIntoNoteText}
                  disabled={tapeLines.length === 0}
                  className="px-2.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-40 text-white rounded-xl text-[11px] font-bold flex items-center gap-1 shrink-0 cursor-pointer transition"
                  title="Salin seluruh baris hitungan ke dalam teks catatan"
                >
                  <ListPlus className="h-3.5 w-3.5" />
                  <span>Salin ke Teks Note</span>
                </button>
              </div>

              {/* Compact Keypad for Mouse / Touchscreen */}
              {showKeypad && (
                <div className="grid grid-cols-4 gap-1.5 text-xs font-black pt-0.5">
                  <button
                    type="button"
                    onClick={() => commitTapeLine(undefined, '+')}
                    className={`py-2 rounded-xl border cursor-pointer text-sm ${
                      nextOp === '+' ? 'bg-slate-900 text-white border-slate-900' : 'bg-slate-100 hover:bg-slate-200 text-slate-800 border-slate-200'
                    }`}
                  >
                    +
                  </button>
                  <button
                    type="button"
                    onClick={() => commitTapeLine(undefined, '-')}
                    className={`py-2 rounded-xl border cursor-pointer text-sm ${
                      nextOp === '-' ? 'bg-rose-600 text-white border-rose-600' : 'bg-rose-50 hover:bg-rose-100 text-rose-700 border-rose-200'
                    }`}
                  >
                    −
                  </button>
                  <button
                    type="button"
                    onClick={() => commitTapeLine(undefined, '×')}
                    className={`py-2 rounded-xl border cursor-pointer text-sm ${
                      nextOp === '×' ? 'bg-indigo-600 text-white border-indigo-600' : 'bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border-indigo-200'
                    }`}
                  >
                    ×
                  </button>
                  <button
                    type="button"
                    onClick={() => commitTapeLine(undefined, '÷')}
                    className={`py-2 rounded-xl border cursor-pointer text-sm ${
                      nextOp === '÷' ? 'bg-indigo-600 text-white border-indigo-600' : 'bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border-indigo-200'
                    }`}
                  >
                    ÷
                  </button>

                  {['7', '8', '9'].map((n) => (
                    <button key={n} type="button" onClick={() => setInputNum((p) => p + n)} className="py-2 rounded-xl bg-slate-50 hover:bg-slate-100 text-slate-900 border border-slate-200 cursor-pointer text-sm">
                      {n}
                    </button>
                  ))}
                  <button type="button" onClick={() => setInputNum((p) => p.slice(0, -1))} className="py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 flex items-center justify-center cursor-pointer" title="Hapus 1 digit">
                    <Delete className="h-4 w-4" />
                  </button>

                  {['4', '5', '6'].map((n) => (
                    <button key={n} type="button" onClick={() => setInputNum((p) => p + n)} className="py-2 rounded-xl bg-slate-50 hover:bg-slate-100 text-slate-900 border border-slate-200 cursor-pointer text-sm">
                      {n}
                    </button>
                  ))}
                  <button type="button" onClick={() => setInputNum('')} className="py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 cursor-pointer">
                    C
                  </button>

                  {['1', '2', '3'].map((n) => (
                    <button key={n} type="button" onClick={() => setInputNum((p) => p + n)} className="py-2 rounded-xl bg-slate-50 hover:bg-slate-100 text-slate-900 border border-slate-200 cursor-pointer text-sm">
                      {n}
                    </button>
                  ))}
                  <button type="button" onClick={() => setInputNum((p) => p + '000')} className="py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 font-mono cursor-pointer">
                    000
                  </button>

                  <button type="button" onClick={() => setInputNum((p) => p + '0')} className="py-2 rounded-xl bg-slate-50 hover:bg-slate-100 text-slate-900 border border-slate-200 cursor-pointer text-sm">
                    0
                  </button>
                  <button type="button" onClick={() => setInputNum((p) => (p.includes(',') ? p : p + ','))} className="py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 cursor-pointer text-sm">
                    ,
                  </button>
                  <button
                    type="button"
                    onClick={() => commitTapeLine()}
                    className="col-span-2 py-2 rounded-xl bg-amber-500 hover:bg-amber-600 text-slate-950 cursor-pointer text-xs font-black flex items-center justify-center gap-1"
                  >
                    <span>Enter / Tambah</span>
                    <CornerDownLeft className="h-3.5 w-3.5" />
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
