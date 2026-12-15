import React, { useState, useMemo, useEffect, useCallback } from 'react';
import * as XLSX from 'xlsx';
import {
  Package,
  Plus,
  AlertTriangle,
  CheckCircle2,
  Search,
  RefreshCw,
  Cloud,
  FileSpreadsheet,
  Trash2,
  Edit3,
  X,
  ClipboardCheck,
  TrendingDown,
  Clock,
  History,
  ArrowDownToLine
} from 'lucide-react';
import { formatRupiah } from '../utils';
import { AppRole } from '../types';
import { STORAGE_KEYS, DEFAULT_BARISTAS } from '../utils/baristaScheduleData';
import {
  SnackFoodItem,
  SnackFoodLog,
  SnackFoodStoreState,
  SnackFoodCategory,
  SnackFoodLogType,
  SNACK_FOOD_STORAGE_KEY,
  DEFAULT_SNACK_FOOD_ITEMS,
  getExpiryStatus,
  computeSnackFoodAlerts
} from '../utils/snackFoodData';
import { fetchSnackFoodFromSheet, saveSnackFoodToSheet } from '../sheetsService';
import { loadCloudSlot, pullDailySalesFromCloud } from '../utils/cloudSync';

interface SnackFoodStockPageProps {
  spreadsheetId?: string | null;
  token?: string | null;
  userRole?: AppRole;
  onAlertsChange?: (alertCount: number) => void;
}

const LOG_TYPE_META: Record<SnackFoodLogType, { label: string; badge: string }> = {
  MASUK: { label: 'Barang Masuk', badge: 'bg-emerald-100 text-emerald-800 border-emerald-200' },
  TERJUAL: { label: 'Terjual Kasir', badge: 'bg-sky-100 text-sky-800 border-sky-200' },
  RUSAK_BASI: { label: 'Rusak / Basi', badge: 'bg-rose-100 text-rose-800 border-rose-200' },
  JATAH_STAF: { label: 'Jatah Staf', badge: 'bg-purple-100 text-purple-800 border-purple-200' },
  OPNAME: { label: 'Cek Fisik (Opname)', badge: 'bg-indigo-100 text-indigo-800 border-indigo-200' }
};

export default function SnackFoodStockPage({
  spreadsheetId,
  token,
  userRole = 'owner',
  onAlertsChange
}: SnackFoodStockPageProps) {
  const [storeState, setStoreState] = useState<SnackFoodStoreState>(() => {
    try {
      const raw = localStorage.getItem(SNACK_FOOD_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.items)) {
          return {
            items: parsed.items,
            logs: Array.isArray(parsed.logs) ? parsed.logs : [],
            syncedSalesKeys: Array.isArray(parsed.syncedSalesKeys) ? parsed.syncedSalesKeys : [],
            syncedIncomingIds: Array.isArray(parsed.syncedIncomingIds) ? parsed.syncedIncomingIds : [],
            updatedAt: parsed.updatedAt || Date.now()
          };
        }
      }
    } catch {
      // ignore
    }
    return {
      items: DEFAULT_SNACK_FOOD_ITEMS,
      logs: [],
      syncedSalesKeys: [],
      syncedIncomingIds: [],
      updatedAt: Date.now()
    };
  });

  // Catalog menus for auto-linking & importing Snack/Food items
  const [catalogMenus, setCatalogMenus] = useState<{ nama: string; kategori: string; hpp: number }[]>(() => {
    try {
      const raw = localStorage.getItem('aruskas_cogs_page_menu_catalog');
      const parsed = raw ? JSON.parse(raw) : [];
      if (Array.isArray(parsed)) {
        return parsed.map((m: any) => ({
          nama: String(m.nama || '').trim(),
          kategori: String(m.kategori || 'Minuman').trim(),
          hpp: Number(m.hpp) || 0
        })).filter(m => m.nama);
      }
    } catch {}
    return [];
  });

  useEffect(() => {
    loadCloudSlot<{ menus?: any[] }>('menu_catalog').then(res => {
      if (res?.menus && Array.isArray(res.menus) && res.menus.length > 0) {
        setCatalogMenus(res.menus.map((m: any) => ({
          nama: String(m.nama || '').trim(),
          kategori: String(m.kategori || 'Minuman').trim(),
          hpp: Number(m.hpp) || 0
        })).filter(m => m.nama));
      }
    }).catch(() => {});
  }, []);

  const [activeTab, setActiveTab] = useState<'stock' | 'incoming_history' | 'logs'>('stock');
  const [searchQuery, setSearchQuery] = useState('');
  const [filterCategory, setFilterCategory] = useState<string>('ALL');
  const [filterOnlyAlert, setFilterOnlyAlert] = useState(false);
  const [logTypeFilter, setLogTypeFilter] = useState<string>('ALL');

  // Period filter for Masuk & Terjual (Bulanan / Tahunan / Semua)
  const [periodMode, setPeriodMode] = useState<'monthly' | 'yearly' | 'all'>('monthly');
  const [selectedMonth, setSelectedMonth] = useState<string>(() => {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  });
  const [selectedYear, setSelectedYear] = useState<string>(() => String(new Date().getFullYear()));

  // Live daily sales records (matching Peringkat Menu Paling Laku)
  const [dailySalesRecords, setDailySalesRecords] = useState<any[]>(() => {
    try {
      const raw = localStorage.getItem('aruskas_cogs_page_daily_sales');
      const parsed = raw ? JSON.parse(raw) : [];
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  });

  const [isSyncing, setIsSyncing] = useState(false);
  const [syncNotice, setSyncNotice] = useState<{ msg: string; type: 'success' | 'error' } | null>(null);

  // Barista names for PIC dropdown
  const [baristaNames, setBaristaNames] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.BARISTAS);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed.filter((b: any) => b?.name && b.isActive !== false).map((b: any) => String(b.name).trim());
        }
      }
    } catch {}
    return DEFAULT_BARISTAS.filter(b => b.isActive !== false).map(b => b.name);
  });

  useEffect(() => {
    loadCloudSlot('barista_schedule').then(res => {
      if (res?.data?.baristas && Array.isArray(res.data.baristas)) {
        const names = res.data.baristas
          .filter((b: any) => b?.name && b.isActive !== false)
          .map((b: any) => String(b.name).trim());
        if (names.length > 0) setBaristaNames(names);
      }
    }).catch(() => {});
  }, []);

  const showToast = (msg: string, type: 'success' | 'error' = 'success') => {
    setSyncNotice({ msg, type });
    setTimeout(() => setSyncNotice(null), 4000);
  };

  const persistAndSync = useCallback((nextState: SnackFoodStoreState) => {
    const stamped = { ...nextState, updatedAt: Date.now() };
    setStoreState(stamped);
    try {
      localStorage.setItem(SNACK_FOOD_STORAGE_KEY, JSON.stringify(stamped));
    } catch {}
    saveSnackFoodToSheet(spreadsheetId || '', stamped, token || '').catch(() => {});
  }, [spreadsheetId, token]);

  // Pull from cloud / Google Sheet on mount
  const handlePullFromSheet = useCallback(async (manual = false) => {
    setIsSyncing(true);
    try {
      const remote = await fetchSnackFoodFromSheet(spreadsheetId || '', token || '');
      if (remote && Array.isArray(remote.items) && remote.items.length > 0) {
        setStoreState(prev => {
          if (!manual && (prev.updatedAt || 0) > (remote.updatedAt || 0)) {
            return prev;
          }
          localStorage.setItem(SNACK_FOOD_STORAGE_KEY, JSON.stringify(remote));
          return remote;
        });
        if (manual) showToast(`Berhasil menarik ${remote.items.length} item stok dari Google Sheets & Cloud.`);
      } else if (manual) {
        showToast('Belum ada data di Google Sheets. Data saat ini siap disimpan.', 'error');
      }
    } catch {
      if (manual) showToast('Gagal menarik data dari Google Sheets.', 'error');
    } finally {
      setIsSyncing(false);
    }
  }, [spreadsheetId, token]);

  const handlePushToSheet = async () => {
    setIsSyncing(true);
    try {
      await saveSnackFoodToSheet(spreadsheetId || '', storeState, token || '');
      showToast(`${storeState.items.length} item & ${storeState.logs.length} riwayat berhasil dibackup ke Google Sheets!`);
    } catch {
      showToast('Gagal menyimpan ke Google Sheets. Cek koneksi internet.', 'error');
    } finally {
      setIsSyncing(false);
    }
  };

  useEffect(() => {
    handlePullFromSheet(false);
  }, [handlePullFromSheet]);

  // Auto-sync daily sales (Pencatatan Harian) & Barang Masuk (incoming_batches)
  const handleSyncSalesAndIncoming = useCallback(async (silent = false) => {
    try {
      // 1. Gather daily sales from localStorage + Cloud
      let salesRecords: any[] = [];
      try {
        const rawSales = localStorage.getItem('aruskas_cogs_page_daily_sales');
        const parsed = rawSales ? JSON.parse(rawSales) : [];
        if (Array.isArray(parsed)) salesRecords = parsed;
      } catch {}

      try {
        const cloudSales = await pullDailySalesFromCloud();
        if (cloudSales?.recordsByDate) {
          const byDate = new Map<string, any>();
          salesRecords.forEach(r => {
            const d = r?.tanggal || r?.date;
            if (d) byDate.set(d, r);
          });
          Object.entries(cloudSales.recordsByDate).forEach(([tgl, rec]) => {
            if (rec && !byDate.has(tgl)) byDate.set(tgl, rec);
          });
          salesRecords = Array.from(byDate.values());
        }
      } catch {}

      setDailySalesRecords(salesRecords);

      // 2. Gather incoming batches from localStorage + Cloud
      let incomingBatches: any[] = [];
      try {
        const rawInc = localStorage.getItem('aruskas_cogs_incoming_batches');
        const parsedInc = rawInc ? JSON.parse(rawInc) : [];
        if (Array.isArray(parsedInc)) incomingBatches = parsedInc;
      } catch {}
      if (incomingBatches.length === 0) {
        try {
          const cloudInc = await loadCloudSlot<{ batches?: any[] }>('incoming_batches');
          if (cloudInc?.batches && Array.isArray(cloudInc.batches)) {
            incomingBatches = cloudInc.batches;
          }
        } catch {}
      }

      const syncedMap = new Map<string, number>();
      (storeState.syncedSalesKeys || []).forEach(k => {
        const parts = k.split('::');
        if (parts.length === 3) {
          syncedMap.set(`${parts[0]}::${parts[1]}`, Number(parts[2]) || 0);
        }
      });
      const syncedIncomingSet = new Set<string>(storeState.syncedIncomingIds || []);

      let updatedItems = [...storeState.items];
      const newLogs: SnackFoodLog[] = [];
      let salesSyncedCount = 0;
      let incomingSyncedCount = 0;

      // Sync Incoming Batches matching Snack/Food items
      incomingBatches.forEach((batch: any) => {
        const bId = String(batch?.id || '').trim();
        const bName = String(batch?.namaBahan || '').trim();
        const bQty = Number(batch?.berat ?? batch?.jumlah ?? 0);
        if (!bId || !bName || bQty <= 0 || syncedIncomingSet.has(bId)) return;

        const matchedIdx = updatedItems.findIndex(it => {
          const n1 = it.namaItem.trim().toLowerCase();
          const n2 = (it.linkedMenuName || '').trim().toLowerCase();
          const bn = bName.toLowerCase();
          return bn === n1 || (n2 && bn === n2) || bn.includes(n1) || n1.includes(bn);
        });
        if (matchedIdx === -1) return;

        const item = updatedItems[matchedIdx];
        const bUnit = String(batch?.satuan || '').trim().toLowerCase();
        const itemUnit = item.satuanMasuk.trim().toLowerCase();
        const addedPorsi = (bUnit === itemUnit || bUnit === 'pack' || bUnit === 'box' || bUnit === 'kg')
          ? bQty * item.konversiPorsi
          : bQty;

        syncedIncomingSet.add(bId);
        updatedItems[matchedIdx] = {
          ...item,
          stokSistemPorsi: item.stokSistemPorsi + addedPorsi,
          updatedAt: new Date().toISOString()
        };
        newLogs.push({
          id: `sf-inc-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          tanggalWaktu: `${batch?.tanggal || new Date().toISOString().split('T')[0]} 09:00`,
          jenis: 'MASUK',
          itemId: item.id,
          namaItem: item.namaItem,
          qtyPorsi: addedPorsi,
          nilaiModalRp: Number(batch?.harga ?? batch?.hargaBeli) || Math.round(addedPorsi * item.hppPerPorsi),
          catatan: `Auto-masuk dari Barang Masuk (${bName}: ${bQty} ${batch?.satuan || item.satuanMasuk})`,
          pic: 'Barang Masuk'
        });
        incomingSyncedCount += 1;
      });

      // Sync Daily Sales (Terjual + Jatah) — matching DailyMenuItemSale (nama, terjual, jatah)
      salesRecords.forEach((rec: any) => {
        const tgl = rec?.tanggal || rec?.date;
        if (!tgl || !Array.isArray(rec.menuSales)) return;

        rec.menuSales.forEach((ms: any) => {
          const soldQty = Number(ms?.terjual ?? ms?.sold ?? ms?.cups ?? 0);
          const jatahQty = Number(ms?.jatah ?? 0);
          const totalOut = soldQty + jatahQty;
          const menuName = String(ms?.nama || ms?.menuName || '').trim();
          if (!menuName || totalOut <= 0) return;

          const matchedIdx = updatedItems.findIndex(it => {
            const target = (it.linkedMenuName || it.namaItem).trim().toLowerCase();
            return target === menuName.toLowerCase();
          });
          if (matchedIdx === -1) return;

          const item = updatedItems[matchedIdx];
          const key = `${tgl}::${item.id}`;
          const prevSyncedQty = syncedMap.get(key) || 0;
          const delta = totalOut - prevSyncedQty;
          if (delta === 0) return;

          syncedMap.set(key, totalOut);
          updatedItems[matchedIdx] = {
            ...item,
            stokSistemPorsi: Math.max(0, item.stokSistemPorsi - delta),
            updatedAt: new Date().toISOString()
          };
          newLogs.push({
            id: `sf-sale-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
            tanggalWaktu: `${tgl} 23:59`,
            jenis: jatahQty > 0 && soldQty === 0 ? 'JATAH_STAF' : 'TERJUAL',
            itemId: item.id,
            namaItem: item.namaItem,
            qtyPorsi: delta,
            nilaiModalRp: Math.round(delta * (item.hppPerPorsi || 0)),
            catatan: `Auto-potong Pencatatan Harian (${menuName}: ${soldQty} terjual${jatahQty > 0 ? `, ${jatahQty} jatah` : ''})`,
            pic: 'Kasir / Sistem'
          });
          salesSyncedCount += 1;
        });
      });

      if (salesSyncedCount > 0 || incomingSyncedCount > 0) {
        const nextSyncedKeys = Array.from(syncedMap.entries()).map(([k, q]) => `${k}::${q}`);
        persistAndSync({
          ...storeState,
          items: updatedItems,
          logs: [...newLogs, ...storeState.logs],
          syncedSalesKeys: nextSyncedKeys,
          syncedIncomingIds: Array.from(syncedIncomingSet)
        });
        if (!silent) {
          showToast(`Sinkron selesai: ${incomingSyncedCount} barang masuk & ${salesSyncedCount} penjualan harian diperbarui.`);
        }
      } else if (!silent) {
        showToast('Stok freezer sudah sinkron dengan Barang Masuk & Pencatatan Harian.');
      }
    } catch {
      if (!silent) showToast('Gagal menyinkronkan data penjualan & barang masuk.', 'error');
    }
  }, [storeState, persistAndSync]);

  // Auto-sync once on mount when opening Stok Snack & Food
  const hasAutoSyncedRef = React.useRef(false);
  useEffect(() => {
    if (hasAutoSyncedRef.current) return;
    hasAutoSyncedRef.current = true;
    void handleSyncSalesAndIncoming(true);
  }, [handleSyncSalesAndIncoming]);

  // Import Snack & Makanan menus from Catalog Menu if missing
  const handleImportFromCatalog = () => {
    const snackFoodMenus = catalogMenus.filter(m =>
      m.kategori.toLowerCase() === 'snack' || m.kategori.toLowerCase() === 'makanan'
    );
    if (snackFoodMenus.length === 0) {
      showToast('Belum ada menu kategori Snack/Makanan di Katalog Menu.', 'error');
      return;
    }
    const existingNames = new Set(
      storeState.items.flatMap(it => [
        it.namaItem.toLowerCase(),
        (it.linkedMenuName || '').toLowerCase()
      ]).filter(Boolean)
    );
    const toAdd: SnackFoodItem[] = [];
    snackFoodMenus.forEach((m, idx) => {
      if (existingNames.has(m.nama.toLowerCase())) return;
      toAdd.push({
        id: `sf-cat-${Date.now()}-${idx}`,
        namaItem: m.nama,
        kategori: m.kategori.toLowerCase() === 'makanan' ? 'Food' : 'Snack',
        linkedMenuName: m.nama,
        satuanMasuk: 'Pack',
        konversiPorsi: 5,
        stokSistemPorsi: 0,
        minStokPorsi: 5,
        hppPerPorsi: m.hpp || 0,
        updatedAt: new Date().toISOString()
      });
    });
    if (toAdd.length === 0) {
      showToast('Semua menu Snack & Makanan dari Katalog sudah ada di daftar stok.');
      return;
    }
    persistAndSync({ ...storeState, items: [...storeState.items, ...toAdd] });
    showToast(`${toAdd.length} menu Snack/Makanan dari Katalog berhasil ditambahkan.`);
  };

  // Available Months & Years for Period Selector
  const { availableMonths, availableYears } = useMemo(() => {
    const monthsSet = new Set<string>();
    const yearsSet = new Set<string>();
    const now = new Date();
    monthsSet.add(`${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`);
    yearsSet.add(String(now.getFullYear()));

    dailySalesRecords.forEach((rec: any) => {
      const tgl = String(rec?.tanggal || rec?.date || '');
      if (/^\d{4}-\d{2}/.test(tgl)) {
        monthsSet.add(tgl.slice(0, 7));
        yearsSet.add(tgl.slice(0, 4));
      }
    });
    storeState.logs.forEach(l => {
      const tgl = String(l.tanggalWaktu || '');
      if (/^\d{4}-\d{2}/.test(tgl)) {
        monthsSet.add(tgl.slice(0, 7));
        yearsSet.add(tgl.slice(0, 4));
      }
    });

    return {
      availableMonths: Array.from(monthsSet).sort((a, b) => b.localeCompare(a)),
      availableYears: Array.from(yearsSet).sort((a, b) => b.localeCompare(a))
    };
  }, [dailySalesRecords, storeState.logs]);

  const formatMonthOpt = (ym: string) => {
    const [y, m] = ym.split('-').map(Number);
    if (!y || !m) return ym;
    return new Date(y, m - 1, 1).toLocaleDateString('id-ID', { month: 'long', year: 'numeric' });
  };

  const activePeriodKey =
    periodMode === 'monthly' ? selectedMonth : periodMode === 'yearly' ? selectedYear : 'ALL';

  // Inline edit states for Masuk & Stok Bulan Kemarin
  const [editingMasukItemId, setEditingMasukItemId] = useState<string | null>(null);
  const [editingMasukVal, setEditingMasukVal] = useState<string>('');
  const [editingAwalItemId, setEditingAwalItemId] = useState<string | null>(null);
  const [editingAwalVal, setEditingAwalVal] = useState<string>('');

  // Per-item Masuk & Terjual totals for selected period (Terjual reads directly from Menu Laku / dailySalesRecords)
  const itemTotalsMap = useMemo(() => {
    const map: Record<string, { awal: number; masuk: number; terjual: number; loss: number }> = {};
    storeState.items.forEach(it => {
      const awal = it.stokBulanKemarinByPeriod?.[activePeriodKey] ?? 0;
      map[it.id] = { awal, masuk: 0, terjual: 0, loss: 0 };
    });

    const matchesPeriod = (dateStr: string) => {
      if (periodMode === 'all') return true;
      if (periodMode === 'monthly') return dateStr.startsWith(selectedMonth);
      return dateStr.startsWith(selectedYear);
    };

    // 1. Masuk & Loss from logs
    storeState.logs.forEach(l => {
      if (!matchesPeriod(String(l.tanggalWaktu || ''))) return;
      if (!map[l.itemId]) map[l.itemId] = { awal: 0, masuk: 0, terjual: 0, loss: 0 };
      if (l.jenis === 'MASUK') map[l.itemId].masuk += Math.abs(l.qtyPorsi || 0);
      else if (l.jenis === 'RUSAK_BASI' || l.jenis === 'JATAH_STAF' || (l.jenis === 'OPNAME' && l.qtyPorsi < 0)) {
        map[l.itemId].loss += Math.abs(l.qtyPorsi || 0);
      }
    });

    // Apply manual Masuk override for active period if user edited Masuk directly
    storeState.items.forEach(it => {
      const manualMasuk = it.masukManualByPeriod?.[activePeriodKey];
      if (manualMasuk !== undefined && map[it.id]) {
        map[it.id].masuk = manualMasuk;
      }
    });

    // 2. Terjual directly from Peringkat Menu Paling Laku / dailySalesRecords
    dailySalesRecords.forEach((rec: any) => {
      const tgl = String(rec?.tanggal || rec?.date || '');
      if (!tgl || !matchesPeriod(tgl) || !Array.isArray(rec.menuSales)) return;
      rec.menuSales.forEach((ms: any) => {
        const qtyTerjual = Number(ms?.terjual ?? ms?.sold ?? ms?.cups ?? 0);
        const menuName = String(ms?.nama || ms?.menuName || '').trim().toLowerCase();
        if (!menuName || qtyTerjual <= 0) return;

        const matchedItem = storeState.items.find(it => {
          const target = (it.linkedMenuName || it.namaItem).trim().toLowerCase();
          return target === menuName;
        });
        if (matchedItem) {
          map[matchedItem.id].terjual += qtyTerjual;
        }
      });
    });

    return map;
  }, [storeState.items, storeState.logs, dailySalesRecords, periodMode, selectedMonth, selectedYear, activePeriodKey]);

  // Save inline Stok Bulan Kemarin for active period & adjust Stok Freezer by delta
  const handleSaveStokBulanKemarin = (item: SnackFoodItem, rawVal: string) => {
    const parsed = Math.max(0, Math.round((Number(rawVal.replace(',', '.')) || 0) * 100) / 100);
    const prevAwal = item.stokBulanKemarinByPeriod?.[activePeriodKey] ?? 0;
    const delta = parsed - prevAwal;
    if (delta === 0 && item.stokBulanKemarinByPeriod?.[activePeriodKey] !== undefined) {
      setEditingAwalItemId(null);
      return;
    }
    const updatedItems = storeState.items.map(it =>
      it.id === item.id
        ? {
            ...it,
            stokBulanKemarinByPeriod: {
              ...(it.stokBulanKemarinByPeriod || {}),
              [activePeriodKey]: parsed,
            },
            stokSistemPorsi: Math.max(0, Math.round((it.stokSistemPorsi + delta) * 100) / 100),
            updatedAt: new Date().toISOString(),
          }
        : it
    );
    persistAndSync({ ...storeState, items: updatedItems });
    setEditingAwalItemId(null);
    showToast(`Stok bulan kemarin "${item.namaItem}" diperbarui ke ${parsed} porsi.`);
  };

  // Save inline edited Masuk for active period & adjust Stok Freezer by delta
  const handleSaveEditedMasuk = (item: SnackFoodItem, rawVal: string) => {
    const parsed = Math.max(0, Math.round((Number(rawVal.replace(',', '.')) || 0) * 100) / 100);
    const prevMasuk = itemTotalsMap[item.id]?.masuk ?? 0;
    const delta = parsed - prevMasuk;
    const updatedItems = storeState.items.map(it =>
      it.id === item.id
        ? {
            ...it,
            masukManualByPeriod: {
              ...(it.masukManualByPeriod || {}),
              [activePeriodKey]: parsed,
            },
            stokSistemPorsi: Math.max(0, Math.round((it.stokSistemPorsi + delta) * 100) / 100),
            updatedAt: new Date().toISOString(),
          }
        : it
    );
    persistAndSync({ ...storeState, items: updatedItems });
    setEditingMasukItemId(null);
    showToast(`Stok masuk "${item.namaItem}" diperbarui menjadi +${parsed} porsi.`);
  };

  // Alert summary
  const alerts = useMemo(() => computeSnackFoodAlerts(storeState.items, storeState.logs), [storeState.items, storeState.logs]);

  useEffect(() => {
    if (onAlertsChange) onAlertsChange(alerts.totalAlertBadge);
  }, [alerts.totalAlertBadge, onAlertsChange]);

  // Filtered items
  const filteredItems = useMemo(() => {
    return storeState.items.filter(it => {
      if (filterCategory !== 'ALL' && it.kategori !== filterCategory) return false;
      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase();
        if (!it.namaItem.toLowerCase().includes(q) && !(it.linkedMenuName || '').toLowerCase().includes(q)) return false;
      }
      if (filterOnlyAlert) {
        const isLow = it.stokSistemPorsi <= it.minStokPorsi;
        const expSt = getExpiryStatus(it.expiredTerdekat);
        const hasNegLoss = (it.selisihTerakhir ?? 0) < 0;
        if (!isLow && expSt !== 'expired' && expSt !== 'soon' && !hasNegLoss) return false;
      }
      return true;
    });
  }, [storeState.items, filterCategory, searchQuery, filterOnlyAlert]);

  const filteredIncomingLogs = useMemo(() => {
    const matchesPeriod = (dateStr: string) => {
      if (periodMode === 'all') return true;
      if (periodMode === 'monthly') return dateStr.startsWith(selectedMonth);
      return dateStr.startsWith(selectedYear);
    };
    return storeState.logs
      .filter(l => {
        if (l.jenis !== 'MASUK') return false;
        if (!matchesPeriod(String(l.tanggalWaktu || ''))) return false;
        if (searchQuery.trim()) {
          const q = searchQuery.toLowerCase();
          if (
            !l.namaItem.toLowerCase().includes(q) &&
            !(l.catatan || '').toLowerCase().includes(q) &&
            !(l.pic || '').toLowerCase().includes(q)
          ) {
            return false;
          }
        }
        return true;
      })
      .sort((a, b) => String(b.tanggalWaktu || '').localeCompare(String(a.tanggalWaktu || '')));
  }, [storeState.logs, periodMode, selectedMonth, selectedYear, searchQuery]);

  const filteredLogs = useMemo(() => {
    const matchesPeriod = (dateStr: string) => {
      if (periodMode === 'all') return true;
      if (periodMode === 'monthly') return dateStr.startsWith(selectedMonth);
      return dateStr.startsWith(selectedYear);
    };
    return storeState.logs
      .filter(l => {
        if (!matchesPeriod(String(l.tanggalWaktu || ''))) return false;
        if (logTypeFilter !== 'ALL' && l.jenis !== logTypeFilter) return false;
        if (searchQuery.trim()) {
          const q = searchQuery.toLowerCase();
          if (!l.namaItem.toLowerCase().includes(q) && !(l.catatan || '').toLowerCase().includes(q) && !(l.pic || '').toLowerCase().includes(q)) {
            return false;
          }
        }
        return true;
      })
      .sort((a, b) => String(b.tanggalWaktu || '').localeCompare(String(a.tanggalWaktu || '')));
  }, [storeState.logs, periodMode, selectedMonth, selectedYear, logTypeFilter, searchQuery]);

  // --- MODALS STATE ---
  // 1. Add / Edit Master Item
  const [itemModalOpen, setItemModalOpen] = useState(false);
  const [editingItem, setEditingItem] = useState<SnackFoodItem | null>(null);
  const [formNama, setFormNama] = useState('');
  const [formKategori, setFormKategori] = useState<SnackFoodCategory>('Snack');
  const [formLinkedMenu, setFormLinkedMenu] = useState('');
  const [formSatuanMasuk, setFormSatuanMasuk] = useState('Pack');
  const [formKonversi, setFormKonversi] = useState('5');
  const [formStokAwal, setFormStokAwal] = useState('0');
  const [formMinStok, setFormMinStok] = useState('5');
  const [formHpp, setFormHpp] = useState('0');
  const [formExpired, setFormExpired] = useState('');

  // 2. Quick Action Modal ('MASUK' | 'LOSS' | 'OPNAME')
  const [actionModal, setActionModal] = useState<{ type: 'MASUK' | 'LOSS' | 'OPNAME'; item: SnackFoodItem } | null>(null);
  const [actUnitMode, setActUnitMode] = useState<'satuan' | 'porsi'>('satuan');
  const [actQty, setActQty] = useState('1');
  const [actLossKind, setActLossKind] = useState<'RUSAK_BASI' | 'JATAH_STAF'>('RUSAK_BASI');
  const [actTanggalMasuk, setActTanggalMasuk] = useState('');
  const [actExpired, setActExpired] = useState('');
  const [actCatatan, setActCatatan] = useState('');
  const [actPic, setActPic] = useState('');
  const [actPicManual, setActPicManual] = useState(false);
  const [actAdjustSystem, setActAdjustSystem] = useState(true);

  // 3. CRUD Modal for Riwayat Input Stok (Create / Edit Log)
  const [logModalOpen, setLogModalOpen] = useState(false);
  const [editingLog, setEditingLog] = useState<SnackFoodLog | null>(null);
  const [logItemId, setLogItemId] = useState('');
  const [logTanggal, setLogTanggal] = useState('');
  const [logUnitMode, setLogUnitMode] = useState<'satuan' | 'porsi'>('satuan');
  const [logQty, setLogQty] = useState('1');
  const [logExpired, setLogExpired] = useState('');
  const [logPic, setLogPic] = useState('');
  const [logPicManual, setLogPicManual] = useState(false);
  const [logCatatan, setLogCatatan] = useState('');

  const getTodayLocalStr = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  const openCreateIncomingLog = () => {
    setEditingLog(null);
    setLogItemId(storeState.items[0]?.id || '');
    setLogTanggal(getTodayLocalStr());
    setLogUnitMode('satuan');
    setLogQty('1');
    setLogExpired('');
    setLogPic('');
    setLogPicManual(false);
    setLogCatatan('');
    setLogModalOpen(true);
  };

  const openEditLog = (log: SnackFoodLog) => {
    setEditingLog(log);
    setLogItemId(log.itemId);
    setLogTanggal(String(log.tanggalWaktu || '').slice(0, 10) || getTodayLocalStr());
    setLogUnitMode('porsi');
    setLogQty(String(Math.abs(log.qtyPorsi || 0)));
    setLogExpired(log.tglExpired || '');
    const isKnownPic = baristaNames.includes(log.pic || '') || log.pic === 'Owner' || !log.pic;
    setLogPicManual(!isKnownPic);
    setLogPic(log.pic || '');
    setLogCatatan(log.catatan || '');
    setLogModalOpen(true);
  };

  const handleSaveLogCrud = (e: React.FormEvent) => {
    e.preventDefault();
    const targetItem = storeState.items.find(it => it.id === logItemId);
    if (!targetItem) return;
    const rawQty = Number(logQty) || 0;
    if (rawQty <= 0) return;

    const porsiQty = logUnitMode === 'satuan' ? rawQty * targetItem.konversiPorsi : rawQty;
    const dNow = new Date();
    const timeLocal = `${String(dNow.getHours()).padStart(2, '0')}:${String(dNow.getMinutes()).padStart(2, '0')}`;
    const chosenDate = logTanggal || getTodayLocalStr();
    const picVal = logPic.trim() || (userRole === 'owner' ? 'Owner' : 'Barista');

    if (editingLog) {
      const oldQty = Math.abs(editingLog.qtyPorsi || 0);
      const oldMonth = String(editingLog.tanggalWaktu || '').slice(0, 7);
      const oldYear = String(editingLog.tanggalWaktu || '').slice(0, 4);
      const newMonth = chosenDate.slice(0, 7);
      const newYear = chosenDate.slice(0, 4);
      const existingTime = String(editingLog.tanggalWaktu || '').slice(11, 16) || timeLocal;

      const updatedLogs = storeState.logs.map(l =>
        l.id === editingLog.id
          ? {
              ...l,
              itemId: targetItem.id,
              namaItem: targetItem.namaItem,
              tanggalWaktu: `${chosenDate} ${existingTime}`,
              qtyPorsi: porsiQty,
              nilaiModalRp: Math.round(porsiQty * targetItem.hppPerPorsi),
              tglExpired: logExpired || undefined,
              catatan: logCatatan.trim() || l.catatan,
              pic: picVal,
            }
          : l
      );

      // Keep stokSistemPorsi & any manual Masuk overrides in sync
      const updatedItems = storeState.items.map(it => {
        let nextStok = it.stokSistemPorsi;
        let nextManual = it.masukManualByPeriod ? { ...it.masukManualByPeriod } : undefined;
        let changed = false;

        if (editingLog.jenis === 'MASUK') {
          if (it.id === editingLog.itemId) {
            nextStok = Math.max(0, nextStok - oldQty);
            if (nextManual) {
              if (nextManual[oldMonth] !== undefined) nextManual[oldMonth] = Math.max(0, nextManual[oldMonth] - oldQty);
              if (nextManual[oldYear] !== undefined) nextManual[oldYear] = Math.max(0, nextManual[oldYear] - oldQty);
              if (nextManual['ALL'] !== undefined) nextManual['ALL'] = Math.max(0, nextManual['ALL'] - oldQty);
            }
            changed = true;
          }
          if (it.id === targetItem.id) {
            nextStok = nextStok + porsiQty;
            if (nextManual) {
              if (nextManual[newMonth] !== undefined) nextManual[newMonth] += porsiQty;
              if (nextManual[newYear] !== undefined) nextManual[newYear] += porsiQty;
              if (nextManual['ALL'] !== undefined) nextManual['ALL'] += porsiQty;
            }
            changed = true;
          }
        }

        if (!changed) return it;
        return {
          ...it,
          stokSistemPorsi: nextStok,
          masukManualByPeriod: nextManual,
          updatedAt: new Date().toISOString(),
        };
      });

      persistAndSync({ ...storeState, items: updatedItems, logs: updatedLogs });
      showToast(`Riwayat "${targetItem.namaItem}" berhasil diperbarui.`);
    } else {
      const masukMonthKey = chosenDate.slice(0, 7);
      const masukYearKey = chosenDate.slice(0, 4);
      const nextExpired = logExpired
        ? (!targetItem.expiredTerdekat || logExpired < targetItem.expiredTerdekat ? logExpired : targetItem.expiredTerdekat)
        : targetItem.expiredTerdekat;

      const newLog: SnackFoodLog = {
        id: `sf-log-${Date.now()}`,
        tanggalWaktu: `${chosenDate} ${timeLocal}`,
        jenis: 'MASUK',
        itemId: targetItem.id,
        namaItem: targetItem.namaItem,
        qtyPorsi: porsiQty,
        nilaiModalRp: Math.round(porsiQty * targetItem.hppPerPorsi),
        tglExpired: logExpired || undefined,
        catatan: logCatatan.trim() || `Masuk ${rawQty} ${logUnitMode === 'satuan' ? targetItem.satuanMasuk : 'Porsi'} ke freezer`,
        pic: picVal,
      };

      const updatedItems = storeState.items.map(it => {
        if (it.id !== targetItem.id) return it;
        let nextManual = it.masukManualByPeriod ? { ...it.masukManualByPeriod } : undefined;
        if (nextManual) {
          if (nextManual[masukMonthKey] !== undefined) nextManual[masukMonthKey] += porsiQty;
          if (nextManual[masukYearKey] !== undefined) nextManual[masukYearKey] += porsiQty;
          if (nextManual['ALL'] !== undefined) nextManual['ALL'] += porsiQty;
        }
        return {
          ...it,
          stokSistemPorsi: it.stokSistemPorsi + porsiQty,
          masukManualByPeriod: nextManual,
          expiredTerdekat: nextExpired,
          updatedAt: new Date().toISOString(),
        };
      });

      persistAndSync({ ...storeState, items: updatedItems, logs: [newLog, ...storeState.logs] });
      showToast(`+${porsiQty} porsi ${targetItem.namaItem} ditambahkan ke Riwayat Input Stok.`);
    }
    setLogModalOpen(false);
  };

  const handleDeleteLog = (log: SnackFoodLog) => {
    if (!window.confirm(`Hapus riwayat ${LOG_TYPE_META[log.jenis]?.label || log.jenis} "${log.namaItem}" (${log.qtyPorsi} porsi, ${log.tanggalWaktu})?`)) {
      return;
    }
    const oldQty = Math.abs(log.qtyPorsi || 0);
    const logMonth = String(log.tanggalWaktu || '').slice(0, 7);
    const logYear = String(log.tanggalWaktu || '').slice(0, 4);

    const updatedItems = storeState.items.map(it => {
      if (it.id !== log.itemId) return it;
      let nextStok = it.stokSistemPorsi;
      let nextManual = it.masukManualByPeriod ? { ...it.masukManualByPeriod } : undefined;
      if (log.jenis === 'MASUK') {
        nextStok = Math.max(0, nextStok - oldQty);
        if (nextManual) {
          if (nextManual[logMonth] !== undefined) nextManual[logMonth] = Math.max(0, nextManual[logMonth] - oldQty);
          if (nextManual[logYear] !== undefined) nextManual[logYear] = Math.max(0, nextManual[logYear] - oldQty);
          if (nextManual['ALL'] !== undefined) nextManual['ALL'] = Math.max(0, nextManual['ALL'] - oldQty);
        }
      } else if (log.jenis === 'RUSAK_BASI' || log.jenis === 'JATAH_STAF') {
        nextStok = nextStok + oldQty;
      }
      return {
        ...it,
        stokSistemPorsi: nextStok,
        masukManualByPeriod: nextManual,
        updatedAt: new Date().toISOString(),
      };
    });

    persistAndSync({
      ...storeState,
      items: updatedItems,
      logs: storeState.logs.filter(l => l.id !== log.id),
    });
    showToast(`Riwayat "${log.namaItem}" berhasil dihapus.`);
  };

  const openAddItem = () => {
    setEditingItem(null);
    setFormNama('');
    setFormKategori('Snack');
    setFormLinkedMenu('');
    setFormSatuanMasuk('Pack');
    setFormKonversi('5');
    setFormStokAwal('0');
    setFormMinStok('5');
    setFormHpp('0');
    setFormExpired('');
    setItemModalOpen(true);
  };

  const openEditItem = (it: SnackFoodItem) => {
    setEditingItem(it);
    setFormNama(it.namaItem);
    setFormKategori(it.kategori);
    setFormLinkedMenu(it.linkedMenuName || '');
    setFormSatuanMasuk(it.satuanMasuk);
    setFormKonversi(String(it.konversiPorsi));
    setFormStokAwal(String(it.stokSistemPorsi));
    setFormMinStok(String(it.minStokPorsi));
    setFormHpp(String(it.hppPerPorsi));
    setFormExpired(it.expiredTerdekat || '');
    setItemModalOpen(true);
  };

  const handleSaveItem = (e: React.FormEvent) => {
    e.preventDefault();
    if (!formNama.trim()) return;
    const konv = Math.max(1, Number(formKonversi) || 1);
    const minStok = Math.max(0, Number(formMinStok) || 0);
    const hpp = Math.max(0, Number(formHpp) || 0);
    const stok = Math.max(0, Number(formStokAwal) || 0);

    if (editingItem) {
      const updated = storeState.items.map(it =>
        it.id === editingItem.id
          ? {
              ...it,
              namaItem: formNama.trim(),
              kategori: formKategori,
              linkedMenuName: formLinkedMenu.trim() || undefined,
              satuanMasuk: formSatuanMasuk.trim() || 'Pack',
              konversiPorsi: konv,
              stokSistemPorsi: stok,
              minStokPorsi: minStok,
              hppPerPorsi: hpp,
              expiredTerdekat: formExpired || undefined,
              updatedAt: new Date().toISOString()
            }
          : it
      );
      persistAndSync({ ...storeState, items: updated });
      showToast(`Item "${formNama.trim()}" berhasil diperbarui.`);
    } else {
      const newItem: SnackFoodItem = {
        id: `sf-${Date.now()}`,
        namaItem: formNama.trim(),
        kategori: formKategori,
        linkedMenuName: formLinkedMenu.trim() || formNama.trim(),
        satuanMasuk: formSatuanMasuk.trim() || 'Pack',
        konversiPorsi: konv,
        stokSistemPorsi: stok,
        minStokPorsi: minStok,
        hppPerPorsi: hpp,
        expiredTerdekat: formExpired || undefined,
        updatedAt: new Date().toISOString()
      };
      const logs = [...storeState.logs];
      if (stok > 0) {
        logs.unshift({
          id: `sf-log-${Date.now()}`,
          tanggalWaktu: new Date().toISOString().slice(0, 16).replace('T', ' '),
          jenis: 'MASUK',
          itemId: newItem.id,
          namaItem: newItem.namaItem,
          qtyPorsi: stok,
          nilaiModalRp: Math.round(stok * hpp),
          tglExpired: formExpired || undefined,
          catatan: 'Stok awal item baru',
          pic: userRole === 'owner' ? 'Owner' : 'Staff'
        });
      }
      persistAndSync({ ...storeState, items: [newItem, ...storeState.items], logs });
      showToast(`Item "${newItem.namaItem}" berhasil ditambahkan ke Freezer.`);
    }
    setItemModalOpen(false);
  };

  const handleDeleteItem = (it: SnackFoodItem) => {
    if (!window.confirm(`Hapus "${it.namaItem}" dari daftar stok freezer?`)) return;
    persistAndSync({
      ...storeState,
      items: storeState.items.filter(i => i.id !== it.id)
    });
    showToast(`Item "${it.namaItem}" dihapus.`);
  };

  const openActionModal = (type: 'MASUK' | 'LOSS' | 'OPNAME', item: SnackFoodItem) => {
    const d = new Date();
    const todayLocal = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    const totals = itemTotalsMap[item.id];
    const sisaSeharusnya = totals
      ? Math.round((totals.awal + totals.masuk - totals.terjual) * 100) / 100
      : item.stokSistemPorsi;
    setActionModal({ type, item });
    setActUnitMode(type === 'MASUK' ? 'satuan' : 'porsi');
    setActQty(type === 'OPNAME' ? String(Math.max(0, sisaSeharusnya)) : '1');
    setActLossKind('RUSAK_BASI');
    setActTanggalMasuk(todayLocal);
    setActExpired(item.expiredTerdekat || '');
    setActCatatan('');
    setActPic('');
    setActPicManual(false);
    setActAdjustSystem(true);
  };

  const handleSaveAction = (e: React.FormEvent) => {
    e.preventDefault();
    if (!actionModal) return;
    const { type, item } = actionModal;
    const rawQty = Number(actQty) || 0;
    const nowStr = new Date().toISOString().slice(0, 16).replace('T', ' ');
    const picVal = actPic.trim() || (userRole === 'owner' ? 'Owner' : 'Barista');

    if (type === 'MASUK') {
      if (rawQty <= 0) return;
      const addedPorsi = actUnitMode === 'satuan' ? rawQty * item.konversiPorsi : rawQty;
      const nextExpired = actExpired
        ? (!item.expiredTerdekat || actExpired < item.expiredTerdekat ? actExpired : item.expiredTerdekat)
        : item.expiredTerdekat;
      const dNow = new Date();
      const pad2 = (n: number) => String(n).padStart(2, '0');
      const todayLocal = `${dNow.getFullYear()}-${pad2(dNow.getMonth() + 1)}-${pad2(dNow.getDate())}`;
      const timeLocal = `${pad2(dNow.getHours())}:${pad2(dNow.getMinutes())}`;
      const chosenDate = actTanggalMasuk || todayLocal;
      const masukTimestamp = `${chosenDate} ${timeLocal}`;
      const masukMonthKey = chosenDate.slice(0, 7);
      const masukYearKey = chosenDate.slice(0, 4);

      const updatedItems = storeState.items.map(it => {
        if (it.id !== item.id) return it;
        let nextManual = it.masukManualByPeriod;
        if (nextManual) {
          nextManual = { ...nextManual };
          if (nextManual[masukMonthKey] !== undefined) nextManual[masukMonthKey] += addedPorsi;
          if (nextManual[masukYearKey] !== undefined) nextManual[masukYearKey] += addedPorsi;
          if (nextManual['ALL'] !== undefined) nextManual['ALL'] += addedPorsi;
        }
        return {
          ...it,
          stokSistemPorsi: it.stokSistemPorsi + addedPorsi,
          masukManualByPeriod: nextManual,
          expiredTerdekat: nextExpired,
          updatedAt: new Date().toISOString()
        };
      });
      const newLog: SnackFoodLog = {
        id: `sf-log-${Date.now()}`,
        tanggalWaktu: masukTimestamp,
        jenis: 'MASUK',
        itemId: item.id,
        namaItem: item.namaItem,
        qtyPorsi: addedPorsi,
        nilaiModalRp: Math.round(addedPorsi * item.hppPerPorsi),
        tglExpired: actExpired || undefined,
        catatan: actCatatan.trim() || `Masuk ${rawQty} ${actUnitMode === 'satuan' ? item.satuanMasuk : 'Porsi'} ke freezer`,
        pic: picVal
      };
      persistAndSync({ ...storeState, items: updatedItems, logs: [newLog, ...storeState.logs] });
      showToast(`+${addedPorsi} porsi ${item.namaItem} masuk (${chosenDate}).`);
    } else if (type === 'LOSS') {
      if (rawQty <= 0) return;
      const updatedItems = storeState.items.map(it =>
        it.id === item.id
          ? {
              ...it,
              stokSistemPorsi: Math.max(0, it.stokSistemPorsi - rawQty),
              updatedAt: new Date().toISOString()
            }
          : it
      );
      const newLog: SnackFoodLog = {
        id: `sf-log-${Date.now()}`,
        tanggalWaktu: nowStr,
        jenis: actLossKind,
        itemId: item.id,
        namaItem: item.namaItem,
        qtyPorsi: rawQty,
        nilaiModalRp: Math.round(rawQty * item.hppPerPorsi),
        catatan: actCatatan.trim() || (actLossKind === 'RUSAK_BASI' ? 'Rusak / salah masak / basi' : 'Jatah barista / staf'),
        pic: picVal
      };
      persistAndSync({ ...storeState, items: updatedItems, logs: [newLog, ...storeState.logs] });
      showToast(`Dicatat ${rawQty} porsi ${item.namaItem} (${LOG_TYPE_META[actLossKind].label}).`);
    } else if (type === 'OPNAME') {
      const fisik = Math.max(0, rawQty);
      const totals = itemTotalsMap[item.id];
      const sisaSeharusnya = totals
        ? Math.round((totals.awal + totals.masuk - totals.terjual) * 100) / 100
        : item.stokSistemPorsi;
      const selisih = Math.round((fisik - sisaSeharusnya) * 100) / 100;
      const updatedItems = storeState.items.map(it =>
        it.id === item.id
          ? {
              ...it,
              stokFisikTerakhir: fisik,
              selisihTerakhir: selisih,
              stokSistemPorsi: actAdjustSystem ? fisik : it.stokSistemPorsi,
              lastOpnameAt: nowStr,
              updatedAt: new Date().toISOString()
            }
          : it
      );
      const newLog: SnackFoodLog = {
        id: `sf-log-${Date.now()}`,
        tanggalWaktu: nowStr,
        jenis: 'OPNAME',
        itemId: item.id,
        namaItem: item.namaItem,
        qtyPorsi: selisih,
        nilaiModalRp: Math.round(Math.abs(selisih) * item.hppPerPorsi),
        catatan:
          actCatatan.trim() ||
          `Cek fisik freezer: ${fisik} porsi (Seharusnya: ${sisaSeharusnya}, Selisih: ${selisih > 0 ? `+${selisih}` : selisih})`,
        pic: picVal
      };
      persistAndSync({ ...storeState, items: updatedItems, logs: [newLog, ...storeState.logs] });
      showToast(`Opname ${item.namaItem} tersimpan (Selisih: ${selisih > 0 ? `+${selisih}` : selisih} porsi).`);
    }

    setActionModal(null);
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const stockRows = storeState.items.map((it, idx) => ({
      No: idx + 1,
      'Nama Item': it.namaItem,
      Kategori: it.kategori,
      'Menu Kasir': it.linkedMenuName || '-',
      'Satuan Masuk': it.satuanMasuk,
      'Konversi (Porsi/Satuan)': it.konversiPorsi,
      'Stok Freezer (Porsi)': it.stokSistemPorsi,
      'Fisik Terakhir (Porsi)': it.stokFisikTerakhir ?? '-',
      'Selisih Terakhir': it.selisihTerakhir ?? 0,
      'Batas Min (Porsi)': it.minStokPorsi,
      'HPP / Porsi (Rp)': it.hppPerPorsi,
      'Expired Terdekat': it.expiredTerdekat || '-'
    }));
    const ws1 = XLSX.utils.json_to_sheet(stockRows);
    XLSX.utils.book_append_sheet(wb, ws1, 'Stok Freezer');

    const logRows = storeState.logs.map((l, idx) => ({
      No: idx + 1,
      'Tanggal & Waktu': l.tanggalWaktu,
      Jenis: LOG_TYPE_META[l.jenis]?.label || l.jenis,
      'Nama Item': l.namaItem,
      'Qty (Porsi)': l.qtyPorsi,
      'Nilai Modal (Rp)': l.nilaiModalRp,
      Expired: l.tglExpired || '-',
      Catatan: l.catatan || '',
      PIC: l.pic || '-'
    }));
    const ws2 = XLSX.utils.json_to_sheet(logRows);
    XLSX.utils.book_append_sheet(wb, ws2, 'Riwayat Mutasi & Loss');

    XLSX.writeFile(wb, `Stok-Snack-Food-${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  return (
    <div className="space-y-6">
      {/* Toast Notification */}
      {syncNotice && (
        <div
          className={`fixed bottom-5 right-5 z-50 px-4 py-3 rounded-2xl shadow-lg border text-xs font-bold flex items-center gap-2 ${
            syncNotice.type === 'success'
              ? 'bg-emerald-900 text-white border-emerald-700'
              : 'bg-rose-900 text-white border-rose-700'
          }`}
        >
          {syncNotice.type === 'success' ? <CheckCircle2 className="h-4 w-4 text-emerald-300" /> : <AlertTriangle className="h-4 w-4 text-rose-300" />}
          <span>{syncNotice.msg}</span>
        </div>
      )}

      {/* Header & Sync Toolbar */}
      <div className="bg-white border border-slate-200/90 rounded-2xl p-4 sm:p-5 shadow-xs space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <div className="p-2.5 bg-sky-100 text-sky-800 rounded-xl border border-sky-200 shrink-0">
              <Package className="h-6 w-6" />
            </div>
            <div>
              <h2 className="text-lg font-black text-slate-900">Stok Snack &amp; Food (Freezer)</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Alur: <strong>1. Input Masuk Freezer</strong> → <strong>2. Auto-Potong Penjualan Kasir</strong> → <strong>3. Catat Loss / Cek Fisik Tutup Shift</strong>
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => void handleSyncSalesAndIncoming(false)}
              className="px-3 py-1.5 text-xs font-bold bg-sky-50 text-sky-800 border border-sky-200 rounded-xl hover:bg-sky-100 transition flex items-center gap-1.5 cursor-pointer"
              title="Sinkronkan Barang Masuk dan Penjualan Harian (Kasir) ke stok freezer"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              <span>Sync Penjualan &amp; Masuk</span>
            </button>

            <button
              type="button"
              onClick={handleImportFromCatalog}
              className="px-3 py-1.5 text-xs font-bold bg-indigo-50 text-indigo-800 border border-indigo-200 rounded-xl hover:bg-indigo-100 transition flex items-center gap-1.5 cursor-pointer"
              title="Impor daftar menu Snack & Makanan dari Katalog Menu"
            >
              <Package className="h-3.5 w-3.5" />
              <span>Impor Menu Snack/Food</span>
            </button>

            <button
              type="button"
              onClick={() => handlePullFromSheet(true)}
              disabled={isSyncing}
              className="px-3 py-1.5 text-xs font-bold bg-slate-50 text-slate-700 border border-slate-200 rounded-xl hover:bg-slate-100 transition flex items-center gap-1.5 cursor-pointer"
            >
              <ArrowDownToLine className="h-3.5 w-3.5" />
              <span>Tarik dari Sheet</span>
            </button>

            <button
              type="button"
              onClick={handlePushToSheet}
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
              onClick={openAddItem}
              className="px-3.5 py-1.5 text-xs font-black bg-amber-500 text-slate-950 rounded-xl hover:bg-amber-600 transition flex items-center gap-1.5 cursor-pointer"
            >
              <Plus className="h-4 w-4 stroke-[2.5]" />
              <span>Tambah Item</span>
            </button>
          </div>
        </div>

        {/* 4 Summary Cards */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 pt-2">
          <div className="bg-sky-50/70 border border-sky-200/80 rounded-xl p-3.5">
            <span className="text-[10px] font-extrabold uppercase tracking-wider text-sky-800 block">
              Total Item Freezer
            </span>
            <span className="text-xl font-black text-sky-950 mt-1 block">
              {storeState.items.length} <span className="text-xs font-bold text-sky-700">Item</span>
            </span>
          </div>

          <div className={`border rounded-xl p-3.5 ${alerts.lowStockCount > 0 ? 'bg-rose-50/80 border-rose-200' : 'bg-emerald-50/70 border-emerald-200'}`}>
            <span className={`text-[10px] font-extrabold uppercase tracking-wider block ${alerts.lowStockCount > 0 ? 'text-rose-800' : 'text-emerald-800'}`}>
              Stok Menipis
            </span>
            <span className={`text-xl font-black mt-1 block ${alerts.lowStockCount > 0 ? 'text-rose-700' : 'text-emerald-900'}`}>
              {alerts.lowStockCount} <span className="text-xs font-bold">Item</span>
            </span>
          </div>

          <div className={`border rounded-xl p-3.5 ${alerts.expiredCount + alerts.expiringSoonCount > 0 ? 'bg-amber-50/90 border-amber-200' : 'bg-slate-50 border-slate-200'}`}>
            <span className="text-[10px] font-extrabold uppercase tracking-wider text-amber-900 block">
              Expired / H-7
            </span>
            <span className="text-xl font-black text-amber-950 mt-1 block">
              {alerts.expiredCount + alerts.expiringSoonCount} <span className="text-xs font-bold text-amber-700">Item</span>
            </span>
          </div>

          <div className="bg-rose-50/60 border border-rose-200/80 rounded-xl p-3.5">
            <span className="text-[10px] font-extrabold uppercase tracking-wider text-rose-900 block">
              Stock Loss Bulan Ini
            </span>
            <span className="text-xl font-black text-rose-700 mt-1 block font-mono truncate">
              {formatRupiah(alerts.monthlyLossRp)}
            </span>
            <span className="text-[10px] text-rose-700/80 font-semibold">
              {alerts.monthlyLossPorsi} porsi (rusak/basi/selisih)
            </span>
          </div>
        </div>
      </div>

      {/* Sub-Tabs & Filters */}
      <div className="bg-white border border-slate-200/90 rounded-2xl p-4 sm:p-5 shadow-xs space-y-3.5">
        {/* Row 1: Tabs & Period */}
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 border-b border-slate-100 pb-3">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setActiveTab('stock')}
              className={`px-3.5 py-1.5 rounded-xl text-xs font-bold flex items-center gap-1.5 transition cursor-pointer ${
                activeTab === 'stock' ? 'bg-amber-500 text-slate-950 shadow-xs' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
              }`}
            >
              <Package className="h-3.5 w-3.5" />
              <span>Stok Freezer ({storeState.items.length})</span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('incoming_history')}
              className={`px-3.5 py-1.5 rounded-xl text-xs font-bold flex items-center gap-1.5 transition cursor-pointer ${
                activeTab === 'incoming_history' ? 'bg-emerald-600 text-white shadow-xs' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
              }`}
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Riwayat Input Stok ({filteredIncomingLogs.length})</span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('logs')}
              className={`px-3.5 py-1.5 rounded-xl text-xs font-bold flex items-center gap-1.5 transition cursor-pointer ${
                activeTab === 'logs' ? 'bg-amber-500 text-slate-950 shadow-xs' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
              }`}
            >
              <History className="h-3.5 w-3.5" />
              <span>Semua Mutasi ({filteredLogs.length})</span>
            </button>
          </div>

          {/* Period Selector: Bulanan / Tahunan / Semua */}
          <div className="flex flex-wrap items-center gap-1 bg-amber-50/70 border border-amber-200/80 rounded-xl p-1 text-xs">
            <button
              type="button"
              onClick={() => setPeriodMode('monthly')}
              className={`px-2.5 py-1 rounded-lg font-bold cursor-pointer transition ${
                periodMode === 'monthly' ? 'bg-amber-500 text-slate-950' : 'text-amber-900 hover:bg-amber-100'
              }`}
            >
              Bulanan
            </button>
            <button
              type="button"
              onClick={() => setPeriodMode('yearly')}
              className={`px-2.5 py-1 rounded-lg font-bold cursor-pointer transition ${
                periodMode === 'yearly' ? 'bg-amber-500 text-slate-950' : 'text-amber-900 hover:bg-amber-100'
              }`}
            >
              Tahunan
            </button>
            <button
              type="button"
              onClick={() => setPeriodMode('all')}
              className={`px-2.5 py-1 rounded-lg font-bold cursor-pointer transition ${
                periodMode === 'all' ? 'bg-amber-500 text-slate-950' : 'text-amber-900 hover:bg-amber-100'
              }`}
            >
              Semua
            </button>
            {periodMode === 'monthly' && (
              <select
                value={selectedMonth}
                onChange={e => setSelectedMonth(e.target.value)}
                className="ml-1 px-2 py-1 bg-white border border-amber-300 rounded-lg font-bold text-slate-800 text-xs"
              >
                {availableMonths.map(ym => (
                  <option key={ym} value={ym}>{formatMonthOpt(ym)}</option>
                ))}
              </select>
            )}
            {periodMode === 'yearly' && (
              <select
                value={selectedYear}
                onChange={e => setSelectedYear(e.target.value)}
                className="ml-1 px-2 py-1 bg-white border border-amber-300 rounded-lg font-bold text-slate-800 text-xs"
              >
                {availableYears.map(yr => (
                  <option key={yr} value={yr}>Tahun {yr}</option>
                ))}
              </select>
            )}
          </div>
        </div>

        {/* Row 2: Search & Filter */}
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[200px] max-w-xs">
            <Search className="h-3.5 w-3.5 absolute left-3 top-2.5 text-slate-400" />
            <input
              type="text"
              value={searchQuery}
              onChange={e => setSearchQuery(e.target.value)}
              placeholder="Cari nama snack / food..."
              className="w-full pl-8 pr-3 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-semibold focus:bg-white focus:outline-none focus:border-amber-500"
            />
          </div>

          {activeTab === 'stock' ? (
            <>
              <select
                value={filterCategory}
                onChange={e => setFilterCategory(e.target.value)}
                className="px-2.5 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-700"
              >
                <option value="ALL">Semua Kategori</option>
                <option value="Snack">Snack</option>
                <option value="Food">Food</option>
                <option value="Pastry">Pastry</option>
                <option value="Titipan">Titipan</option>
              </select>
              <button
                type="button"
                onClick={() => setFilterOnlyAlert(!filterOnlyAlert)}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold border transition cursor-pointer ${
                  filterOnlyAlert ? 'bg-rose-50 text-rose-800 border-rose-300' : 'bg-slate-50 text-slate-600 border-slate-200 hover:bg-slate-100'
                }`}
              >
                ⚠ Hanya Menipis
              </button>
            </>
          ) : activeTab === 'incoming_history' ? (
            <button
              type="button"
              onClick={openCreateIncomingLog}
              className="px-3.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-black flex items-center gap-1.5 cursor-pointer transition"
            >
              <Plus className="h-3.5 w-3.5 stroke-[2.5]" />
              <span>Tambah Input Stok</span>
            </button>
          ) : (
            <select
              value={logTypeFilter}
              onChange={e => setLogTypeFilter(e.target.value)}
              className="px-2.5 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-xs font-bold text-slate-700"
            >
              <option value="ALL">Semua Jenis Mutasi</option>
              <option value="MASUK">Barang Masuk</option>
              <option value="TERJUAL">Terjual Kasir</option>
              <option value="RUSAK_BASI">Rusak / Basi</option>
              <option value="JATAH_STAF">Jatah Staf</option>
              <option value="OPNAME">Cek Fisik (Opname)</option>
            </select>
          )}
        </div>

        {/* TAB 1: STOCK FREEZER LIST */}
        {activeTab === 'stock' ? (
          filteredItems.length === 0 ? (
            <div className="py-12 text-center text-slate-400 text-xs">
              Belum ada item snack/food yang cocok dengan filter.
            </div>
          ) : (
            <>
              {/* Mobile Card View */}
              <div className="md:hidden space-y-3">
                {filteredItems.map(it => {
                  const mAwal = itemTotalsMap[it.id]?.awal || 0;
                  const mMasuk = itemTotalsMap[it.id]?.masuk || 0;
                  const mJual = itemTotalsMap[it.id]?.terjual || 0;
                  const sisaSeharusnya = Math.round((mAwal + mMasuk - mJual) * 100) / 100;
                  const isLow = sisaSeharusnya <= it.minStokPorsi;
                  const expStatus = getExpiryStatus(it.expiredTerdekat);
                  const packEstimate = it.konversiPorsi > 1 ? (sisaSeharusnya / it.konversiPorsi).toFixed(1) : null;
                  const showLinked = it.linkedMenuName && it.linkedMenuName.trim().toLowerCase() !== it.namaItem.trim().toLowerCase();
                  const selisihFisik = it.stokFisikTerakhir !== undefined
                    ? Math.round((it.stokFisikTerakhir - sisaSeharusnya) * 100) / 100
                    : null;
                  return (
                    <div
                      key={it.id}
                      className={`p-3.5 rounded-2xl border space-y-2.5 ${
                        isLow || expStatus === 'expired' ? 'bg-rose-50/40 border-rose-200' : 'bg-slate-50/40 border-slate-200'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div>
                          <div className="flex items-center gap-1.5">
                            <span className="font-black text-sm text-slate-900">{it.namaItem}</span>
                            <span className="text-[10px] font-bold px-1.5 py-0.5 rounded bg-slate-200/70 text-slate-700">
                              {it.kategori}
                            </span>
                          </div>
                          <div className="text-[10.5px] text-slate-500 mt-0.5">
                            1 {it.satuanMasuk} = {it.konversiPorsi} porsi
                            {showLinked && <span className="text-sky-700 font-semibold"> • Kasir: {it.linkedMenuName}</span>}
                          </div>
                        </div>
                        <div className="text-right">
                          <div className={`text-base font-black ${isLow ? 'text-rose-700' : 'text-slate-900'}`}>
                            {sisaSeharusnya} Porsi
                          </div>
                          {packEstimate && (
                            <div className="text-[10px] text-slate-500 font-mono">
                              ≈ {packEstimate} {it.satuanMasuk}
                            </div>
                          )}
                        </div>
                      </div>

                      <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                        {editingAwalItemId === it.id ? (
                          <div className="inline-flex items-center gap-1 bg-amber-50 border border-amber-400 rounded-lg px-1.5 py-0.5">
                            <span className="text-[10px] font-bold text-amber-800">Lalu:</span>
                            <input
                              type="number"
                              min="0"
                              step="any"
                              autoFocus
                              value={editingAwalVal}
                              onChange={e => setEditingAwalVal(e.target.value)}
                              onBlur={() => handleSaveStokBulanKemarin(it, editingAwalVal)}
                              onKeyDown={e => {
                                if (e.key === 'Enter') handleSaveStokBulanKemarin(it, editingAwalVal);
                                if (e.key === 'Escape') setEditingAwalItemId(null);
                              }}
                              className="w-12 bg-white border border-amber-300 rounded px-1 text-center font-mono font-bold text-slate-900 focus:outline-none"
                            />
                          </div>
                        ) : (
                          <button
                            type="button"
                            onClick={() => {
                              setEditingAwalItemId(it.id);
                              setEditingAwalVal(String(itemTotalsMap[it.id]?.awal || 0));
                            }}
                            className="px-2 py-0.5 rounded-lg bg-amber-50 text-amber-900 font-bold border border-amber-200 cursor-pointer"
                          >
                            Bln Lalu: {itemTotalsMap[it.id]?.awal || 0} ✎
                          </button>
                        )}
                        {editingMasukItemId === it.id ? (
                          <div className="inline-flex items-center gap-1 bg-emerald-50 border border-emerald-400 rounded-lg px-1.5 py-0.5">
                            <span className="text-[10px] font-bold text-emerald-800">Masuk:</span>
                            <input
                              type="number"
                              min="0"
                              step="any"
                              autoFocus
                              value={editingMasukVal}
                              onChange={e => setEditingMasukVal(e.target.value)}
                              onBlur={() => handleSaveEditedMasuk(it, editingMasukVal)}
                              onKeyDown={e => {
                                if (e.key === 'Enter') handleSaveEditedMasuk(it, editingMasukVal);
                                if (e.key === 'Escape') setEditingMasukItemId(null);
                              }}
                              className="w-12 bg-white border border-emerald-300 rounded px-1 text-center font-mono font-bold text-slate-900 focus:outline-none"
                            />
                          </div>
                        ) : (
                          <button
                            type="button"
                            onClick={() => {
                              setEditingMasukItemId(it.id);
                              setEditingMasukVal(String(itemTotalsMap[it.id]?.masuk || 0));
                            }}
                            className="px-2 py-0.5 rounded-lg bg-emerald-50 text-emerald-800 font-bold border border-emerald-200 cursor-pointer"
                          >
                            Masuk +{itemTotalsMap[it.id]?.masuk || 0} ✎
                          </button>
                        )}
                        <span className="px-2 py-0.5 rounded-lg bg-sky-50 text-sky-800 font-bold border border-sky-200">
                          Terjual -{itemTotalsMap[it.id]?.terjual || 0}
                        </span>
                        {isLow && (
                          <span className="px-2 py-0.5 rounded-full bg-rose-100 text-rose-800 font-bold">
                            Menipis
                          </span>
                        )}
                        {expStatus === 'expired' && (
                          <span className="px-2 py-0.5 rounded-full bg-rose-600 text-white font-bold">
                            Exp: {it.expiredTerdekat}
                          </span>
                        )}
                        {expStatus === 'soon' && (
                          <span className="px-2 py-0.5 rounded-full bg-amber-100 text-amber-900 font-bold">
                            Exp: {it.expiredTerdekat}
                          </span>
                        )}
                        {selisihFisik !== null && (
                          <span className={`px-2 py-0.5 rounded-full font-bold ${
                            selisihFisik < 0
                              ? 'bg-rose-100 text-rose-800'
                              : 'bg-emerald-100 text-emerald-800'
                          }`}>
                            Fisik {it.stokFisikTerakhir} ({selisihFisik === 0 ? 'Cocok' : selisihFisik < 0 ? `Loss ${selisihFisik}` : `+${selisihFisik}`})
                          </span>
                        )}
                      </div>

                      <div className="grid grid-cols-3 gap-1.5 pt-1">
                        <button
                          type="button"
                          onClick={() => openActionModal('MASUK', it)}
                          className="py-1.5 px-2 bg-emerald-600 text-white rounded-xl text-[11px] font-bold text-center cursor-pointer"
                        >
                          + Masuk
                        </button>
                        <button
                          type="button"
                          onClick={() => openActionModal('OPNAME', it)}
                          className="py-1.5 px-2 bg-indigo-50 text-indigo-800 border border-indigo-200 rounded-xl text-[11px] font-bold text-center cursor-pointer"
                        >
                          ✓ Cek Fisik
                        </button>
                        <button
                          type="button"
                          onClick={() => openActionModal('LOSS', it)}
                          className="py-1.5 px-2 bg-rose-50 text-rose-800 border border-rose-200 rounded-xl text-[11px] font-bold text-center cursor-pointer"
                        >
                          ⚠ Loss
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>

              {/* Desktop Table View — Simplified 5 Columns */}
              <div className="hidden md:block overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50/80 text-[10.5px] font-extrabold uppercase tracking-wider text-slate-500">
                      <th className="py-2.5 px-3">Nama Item</th>
                      <th className="py-2.5 px-3 text-center">
                        Stok Bln Kemarin, Masuk &amp; Terjual
                        <span className="block text-[9.5px] font-bold text-amber-700 normal-case">
                          {periodMode === 'monthly' ? formatMonthOpt(selectedMonth) : periodMode === 'yearly' ? `Tahun ${selectedYear}` : 'Semua Waktu'}
                        </span>
                      </th>
                      <th className="py-2.5 px-3">
                        Stok Freezer
                        <span className="block text-[9px] font-bold text-slate-400 normal-case">
                          Lalu + Masuk − Jual
                        </span>
                      </th>
                      <th className="py-2.5 px-3 text-center">
                        Cek Fisik &amp; Loss
                        <span className="block text-[9px] font-bold text-slate-400 normal-case">
                          Fisik − Stok Freezer
                        </span>
                      </th>
                      <th className="py-2.5 px-3 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredItems.map(it => {
                      const awalCount = itemTotalsMap[it.id]?.awal || 0;
                      const masukCount = itemTotalsMap[it.id]?.masuk || 0;
                      const terjualCount = itemTotalsMap[it.id]?.terjual || 0;
                      const sisaSeharusnya = Math.round((awalCount + masukCount - terjualCount) * 100) / 100;
                      const isLow = sisaSeharusnya <= it.minStokPorsi;
                      const isMinus = sisaSeharusnya < 0;
                      const expStatus = getExpiryStatus(it.expiredTerdekat);
                      const packEstimate = it.konversiPorsi > 1 ? (sisaSeharusnya / it.konversiPorsi).toFixed(1) : null;
                      const showLinked = it.linkedMenuName && it.linkedMenuName.trim().toLowerCase() !== it.namaItem.trim().toLowerCase();
                      const selisihFisik = it.stokFisikTerakhir !== undefined
                        ? Math.round((it.stokFisikTerakhir - sisaSeharusnya) * 100) / 100
                        : null;

                      return (
                        <tr key={it.id} className="hover:bg-slate-50/70 transition">
                          {/* 1. Nama Item */}
                          <td className="py-3 px-3">
                            <div className="flex items-center gap-2 flex-wrap">
                              <span className="font-bold text-slate-900 text-sm">{it.namaItem}</span>
                              <span className="px-1.5 py-0.5 bg-slate-100 rounded text-[10px] font-semibold text-slate-600">
                                {it.kategori}
                              </span>
                              {it.expiredTerdekat && (
                                <span
                                  className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                    expStatus === 'expired'
                                      ? 'bg-rose-600 text-white'
                                      : expStatus === 'soon'
                                      ? 'bg-amber-100 text-amber-900 border border-amber-300'
                                      : 'bg-slate-100 text-slate-600'
                                  }`}
                                  title="Tanggal Expired Terdekat"
                                >
                                  Exp {it.expiredTerdekat}
                                </span>
                              )}
                            </div>
                            <div className="flex items-center gap-2 mt-0.5 text-[11px] text-slate-500">
                              <span>1 {it.satuanMasuk} = {it.konversiPorsi} porsi</span>
                              {showLinked && (
                                <span className="text-sky-700 font-semibold">• Kasir: {it.linkedMenuName}</span>
                              )}
                            </div>
                          </td>

                          {/* 2. Stok Bulan Kemarin, Masuk (Editable) & Terjual */}
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            <div className="inline-flex items-center gap-1.5 text-[11px] font-semibold">
                              {/* Editable Stok Bulan Kemarin */}
                              {editingAwalItemId === it.id ? (
                                <div className="inline-flex items-center gap-1 bg-amber-50 border border-amber-400 rounded-lg px-1.5 py-0.5">
                                  <span className="text-[10px] font-bold text-amber-800">Lalu:</span>
                                  <input
                                    type="number"
                                    min="0"
                                    step="any"
                                    autoFocus
                                    value={editingAwalVal}
                                    onChange={e => setEditingAwalVal(e.target.value)}
                                    onBlur={() => handleSaveStokBulanKemarin(it, editingAwalVal)}
                                    onKeyDown={e => {
                                      if (e.key === 'Enter') handleSaveStokBulanKemarin(it, editingAwalVal);
                                      if (e.key === 'Escape') setEditingAwalItemId(null);
                                    }}
                                    className="w-12 bg-white border border-amber-300 rounded px-1 py-0.2 text-center font-mono font-bold text-slate-900 focus:outline-none"
                                  />
                                </div>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() => {
                                    setEditingAwalItemId(it.id);
                                    setEditingAwalVal(String(awalCount));
                                  }}
                                  title="Klik untuk input/ubah Stok Bulan Kemarin"
                                  className="px-2 py-0.5 rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-900 border border-amber-200/90 font-mono font-bold cursor-pointer transition inline-flex items-center gap-1"
                                >
                                  <span>Lalu {awalCount}</span>
                                  <Edit3 className="h-2.5 w-2.5 opacity-60" />
                                </button>
                              )}

                              {/* Editable Masuk */}
                              {editingMasukItemId === it.id ? (
                                <div className="inline-flex items-center gap-1 bg-emerald-50 border border-emerald-400 rounded-lg px-1.5 py-0.5">
                                  <span className="text-[10px] font-bold text-emerald-800">Masuk:</span>
                                  <input
                                    type="number"
                                    min="0"
                                    step="any"
                                    autoFocus
                                    value={editingMasukVal}
                                    onChange={e => setEditingMasukVal(e.target.value)}
                                    onBlur={() => handleSaveEditedMasuk(it, editingMasukVal)}
                                    onKeyDown={e => {
                                      if (e.key === 'Enter') handleSaveEditedMasuk(it, editingMasukVal);
                                      if (e.key === 'Escape') setEditingMasukItemId(null);
                                    }}
                                    className="w-12 bg-white border border-emerald-300 rounded px-1 py-0.2 text-center font-mono font-bold text-slate-900 focus:outline-none"
                                  />
                                </div>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() => {
                                    setEditingMasukItemId(it.id);
                                    setEditingMasukVal(String(masukCount));
                                  }}
                                  title="Klik untuk mengedit jumlah Masuk"
                                  className="px-2 py-0.5 rounded-lg bg-emerald-50 hover:bg-emerald-100 text-emerald-700 border border-emerald-200/90 font-mono font-bold cursor-pointer transition inline-flex items-center gap-1"
                                >
                                  <span>Masuk +{masukCount}</span>
                                  <Edit3 className="h-2.5 w-2.5 opacity-60" />
                                </button>
                              )}

                              {/* Terjual (from Menu Laku) */}
                              <span className="px-2 py-0.5 rounded-lg bg-sky-50 text-sky-700 border border-sky-200/80 font-mono font-bold">
                                Jual -{terjualCount}
                              </span>
                            </div>
                          </td>

                          {/* 3. Stok Freezer = Lalu + Masuk - Jual */}
                          <td className="py-3 px-3 whitespace-nowrap">
                            <div className="flex items-center gap-2">
                              <span
                                className={`font-black text-sm ${isLow ? 'text-rose-700' : 'text-slate-900'}`}
                                title={`Stok Seharusnya = Lalu (${awalCount}) + Masuk (${masukCount}) − Jual (${terjualCount}) = ${sisaSeharusnya}`}
                              >
                                {sisaSeharusnya} Porsi
                              </span>
                              {isMinus ? (
                                <span className="px-2 py-0.5 rounded-full bg-rose-100 text-rose-800 text-[10px] font-bold">
                                  Minus
                                </span>
                              ) : isLow ? (
                                <span className="px-2 py-0.5 rounded-full bg-rose-100 text-rose-800 text-[10px] font-bold">
                                  Menipis
                                </span>
                              ) : (
                                <span className="px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800 text-[10px] font-bold">
                                  Aman
                                </span>
                              )}
                            </div>
                            {packEstimate && (
                              <div className="text-[10.5px] text-slate-400 font-mono mt-0.5">
                                ≈ {packEstimate} {it.satuanMasuk}
                              </div>
                            )}
                          </td>

                          {/* 4. Cek Fisik & Selisih (Fisik - Stok Freezer) */}
                          <td className="py-3 px-3 text-center whitespace-nowrap">
                            {selisihFisik !== null ? (
                              <div className="inline-flex flex-col items-center gap-0.5">
                                <span className="font-mono font-bold text-slate-700 text-xs">
                                  Fisik {it.stokFisikTerakhir} porsi
                                </span>
                                {selisihFisik === 0 ? (
                                  <span
                                    className="px-2 py-0.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200 text-[10px] font-bold font-mono"
                                    title={`Cocok! Fisik (${it.stokFisikTerakhir}) = Stok Freezer (${sisaSeharusnya})`}
                                  >
                                    Cocok (0)
                                  </span>
                                ) : selisihFisik < 0 ? (
                                  <span
                                    className="px-2 py-0.5 rounded-full bg-rose-50 text-rose-700 border border-rose-200 text-[10px] font-bold font-mono"
                                    title={`Loss = Fisik (${it.stokFisikTerakhir}) − Stok Freezer (${sisaSeharusnya}) = ${selisihFisik}`}
                                  >
                                    Loss {selisihFisik}
                                  </span>
                                ) : (
                                  <span
                                    className="px-2 py-0.5 rounded-full bg-sky-50 text-sky-700 border border-sky-200 text-[10px] font-bold font-mono"
                                    title={`Lebih = Fisik (${it.stokFisikTerakhir}) − Stok Freezer (${sisaSeharusnya}) = +${selisihFisik}`}
                                  >
                                    Lebih +{selisihFisik}
                                  </span>
                                )}
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() => openActionModal('OPNAME', it)}
                                className="text-[11px] text-slate-400 hover:text-indigo-700 underline-offset-2 hover:underline cursor-pointer"
                              >
                                Belum dicek
                              </button>
                            )}
                          </td>

                          {/* 5. Aksi */}
                          <td className="py-3 px-3 text-right whitespace-nowrap">
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => openActionModal('MASUK', it)}
                                className="px-2.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-[11px] font-bold cursor-pointer transition"
                              >
                                + Masuk
                              </button>
                              <button
                                type="button"
                                onClick={() => openActionModal('OPNAME', it)}
                                className="px-2.5 py-1.5 bg-indigo-50 hover:bg-indigo-100 text-indigo-800 border border-indigo-200 rounded-lg text-[11px] font-bold cursor-pointer transition"
                              >
                                ✓ Cek Fisik
                              </button>
                              <button
                                type="button"
                                onClick={() => openActionModal('LOSS', it)}
                                className="px-2.5 py-1.5 bg-rose-50 hover:bg-rose-100 text-rose-800 border border-rose-200 rounded-lg text-[11px] font-bold cursor-pointer transition"
                              >
                                Loss
                              </button>
                              <button
                                type="button"
                                onClick={() => openEditItem(it)}
                                className="p-1.5 text-slate-400 hover:text-amber-600 rounded-lg cursor-pointer"
                                title="Edit Item"
                              >
                                <Edit3 className="h-3.5 w-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteItem(it)}
                                className="p-1.5 text-slate-400 hover:text-rose-600 rounded-lg cursor-pointer"
                                title="Hapus Item"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </>
          )
        ) : activeTab === 'incoming_history' ? (
          /* TAB 2: RIWAYAT INPUT STOK (CRUD) */
          filteredIncomingLogs.length === 0 ? (
            <div className="py-12 text-center space-y-3">
              <p className="text-slate-400 text-xs">
                Belum ada riwayat input stok masuk pada periode ini.
              </p>
              <button
                type="button"
                onClick={openCreateIncomingLog}
                className="px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-black rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>Tambah Input Stok Pertama</span>
              </button>
            </div>
          ) : (
            <div className="space-y-3">
              {/* Summary Strip */}
              <div className="flex flex-wrap items-center justify-between gap-2 bg-emerald-50/70 border border-emerald-200 rounded-xl px-3.5 py-2 text-xs">
                <span className="font-bold text-emerald-900">
                  Total {filteredIncomingLogs.length} transaksi input stok masuk ({periodMode === 'monthly' ? formatMonthOpt(selectedMonth) : periodMode === 'yearly' ? `Tahun ${selectedYear}` : 'Semua Waktu'})
                </span>
                <div className="flex items-center gap-3 font-mono font-black text-emerald-800">
                  <span>+{filteredIncomingLogs.reduce((s, l) => s + Math.abs(l.qtyPorsi || 0), 0)} porsi</span>
                  <span>•</span>
                  <span>{formatRupiah(filteredIncomingLogs.reduce((s, l) => s + (Number(l.nilaiModalRp) || 0), 0))}</span>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50/80 text-[10.5px] font-extrabold uppercase tracking-wider text-slate-500">
                      <th className="py-2.5 px-3">Tanggal Masuk</th>
                      <th className="py-2.5 px-3">Nama Item</th>
                      <th className="py-2.5 px-3 text-right">Jumlah Masuk</th>
                      <th className="py-2.5 px-3 text-right">Nilai Modal</th>
                      <th className="py-2.5 px-3">Expired</th>
                      <th className="py-2.5 px-3">PIC</th>
                      <th className="py-2.5 px-3">Catatan</th>
                      <th className="py-2.5 px-3 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredIncomingLogs.map(log => {
                      const itemRef = storeState.items.find(it => it.id === log.itemId);
                      const packStr =
                        itemRef && itemRef.konversiPorsi > 1
                          ? `≈ ${(Math.abs(log.qtyPorsi || 0) / itemRef.konversiPorsi).toFixed(1)} ${itemRef.satuanMasuk}`
                          : null;
                      return (
                        <tr key={log.id} className="hover:bg-slate-50/70">
                          <td className="py-2.5 px-3 font-mono text-[11px] font-bold text-slate-700 whitespace-nowrap">
                            {log.tanggalWaktu}
                          </td>
                          <td className="py-2.5 px-3 font-bold text-slate-900">{log.namaItem}</td>
                          <td className="py-2.5 px-3 text-right whitespace-nowrap">
                            <span className="font-mono font-black text-emerald-700">+{Math.abs(log.qtyPorsi || 0)} porsi</span>
                            {packStr && <span className="block text-[10px] font-mono text-slate-400">{packStr}</span>}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-semibold text-slate-700 whitespace-nowrap">
                            {formatRupiah(log.nilaiModalRp)}
                          </td>
                          <td className="py-2.5 px-3 font-mono text-[11px] text-slate-600 whitespace-nowrap">
                            {log.tglExpired || '-'}
                          </td>
                          <td className="py-2.5 px-3 font-semibold text-slate-700 whitespace-nowrap">
                            {log.pic || '-'}
                          </td>
                          <td className="py-2.5 px-3 text-slate-600 max-w-[220px] truncate" title={log.catatan}>
                            {log.catatan || '-'}
                          </td>
                          <td className="py-2.5 px-3 text-right whitespace-nowrap">
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => openEditLog(log)}
                                className="p-1.5 text-slate-500 hover:text-amber-600 hover:bg-amber-50 rounded-lg cursor-pointer"
                                title="Edit input stok"
                              >
                                <Edit3 className="h-3.5 w-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteLog(log)}
                                className="p-1.5 text-slate-500 hover:text-rose-600 hover:bg-rose-50 rounded-lg cursor-pointer"
                                title="Hapus input stok"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )
        ) : (
          /* TAB 3: SEMUA MUTASI & LOSS LOGS */
          filteredLogs.length === 0 ? (
            <div className="py-12 text-center text-slate-400 text-xs">
              Belum ada riwayat mutasi stok snack/food pada periode ini.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50/80 text-[10.5px] font-extrabold uppercase tracking-wider text-slate-500">
                    <th className="py-2.5 px-3">Waktu</th>
                    <th className="py-2.5 px-3">Jenis</th>
                    <th className="py-2.5 px-3">Nama Item</th>
                    <th className="py-2.5 px-3 text-right">Qty (Porsi)</th>
                    <th className="py-2.5 px-3 text-right">Nilai Modal</th>
                    <th className="py-2.5 px-3">Catatan / Alasan</th>
                    <th className="py-2.5 px-3">PIC</th>
                    <th className="py-2.5 px-3 text-right">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredLogs.map(log => {
                    const meta = LOG_TYPE_META[log.jenis] || LOG_TYPE_META.MASUK;
                    return (
                      <tr key={log.id} className="hover:bg-slate-50/70">
                        <td className="py-2.5 px-3 font-mono text-[11px] text-slate-600 whitespace-nowrap">{log.tanggalWaktu}</td>
                        <td className="py-2.5 px-3 whitespace-nowrap">
                          <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold border ${meta.badge}`}>
                            {meta.label}
                          </span>
                        </td>
                        <td className="py-2.5 px-3 font-bold text-slate-900">{log.namaItem}</td>
                        <td className="py-2.5 px-3 text-right font-mono font-bold">
                          {log.jenis === 'MASUK' ? `+${log.qtyPorsi}` : log.qtyPorsi}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono font-semibold text-slate-700">
                          {formatRupiah(log.nilaiModalRp)}
                        </td>
                        <td className="py-2.5 px-3 text-slate-600 max-w-[240px] truncate" title={log.catatan}>
                          {log.catatan || '-'}
                        </td>
                        <td className="py-2.5 px-3 font-semibold text-slate-700">{log.pic || '-'}</td>
                        <td className="py-2.5 px-3 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1">
                            {log.jenis === 'MASUK' && (
                              <button
                                type="button"
                                onClick={() => openEditLog(log)}
                                className="p-1.5 text-slate-400 hover:text-amber-600 rounded-lg cursor-pointer"
                                title="Edit"
                              >
                                <Edit3 className="h-3.5 w-3.5" />
                              </button>
                            )}
                            <button
                              type="button"
                              onClick={() => handleDeleteLog(log)}
                              className="p-1.5 text-slate-400 hover:text-rose-600 rounded-lg cursor-pointer"
                              title="Hapus"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )
        )}
      </div>

      {/* MODAL 1: ADD / EDIT ITEM */}
      {itemModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-xs">
          <div className="bg-white border border-slate-200 rounded-2xl w-full max-w-lg shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-amber-500 text-slate-950 flex items-center justify-between">
              <h3 className="font-black text-sm uppercase tracking-wider">
                {editingItem ? 'Edit Item Snack / Food' : 'Tambah Item Snack / Food Baru'}
              </h3>
              <button type="button" onClick={() => setItemModalOpen(false)} className="cursor-pointer">
                <X className="h-5 w-5" />
              </button>
            </div>
            <form onSubmit={handleSaveItem} className="p-5 space-y-3 text-xs">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Nama Snack / Food *</label>
                  <input
                    type="text"
                    required
                    value={formNama}
                    onChange={e => setFormNama(e.target.value)}
                    placeholder="Contoh: Dimsum Siomay Ayam"
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Kategori</label>
                  <select
                    value={formKategori}
                    onChange={e => setFormKategori(e.target.value as SnackFoodCategory)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                  >
                    <option value="Snack">Snack</option>
                    <option value="Food">Food</option>
                    <option value="Pastry">Pastry</option>
                    <option value="Titipan">Titipan</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block font-bold text-slate-700 mb-1">
                  Nama Menu di Kasir (untuk Auto-Potong saat Sync Penjualan Harian)
                </label>
                {catalogMenus.length > 0 && (
                  <select
                    value={catalogMenus.some(m => m.nama === formLinkedMenu) ? formLinkedMenu : '__CUSTOM__'}
                    onChange={e => {
                      const val = e.target.value;
                      if (val !== '__CUSTOM__') {
                        setFormLinkedMenu(val);
                        const found = catalogMenus.find(m => m.nama === val);
                        if (found && (!formHpp || formHpp === '0') && found.hpp > 0) {
                          setFormHpp(String(Math.round(found.hpp)));
                        }
                      }
                    }}
                    className="w-full px-3 py-2 mb-1.5 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                  >
                    <option value="__CUSTOM__">-- Pilih dari Katalog Menu atau ketik di bawah --</option>
                    {catalogMenus
                      .slice()
                      .sort((a, b) => {
                        const aIsSf = a.kategori.toLowerCase() === 'snack' || a.kategori.toLowerCase() === 'makanan' ? 0 : 1;
                        const bIsSf = b.kategori.toLowerCase() === 'snack' || b.kategori.toLowerCase() === 'makanan' ? 0 : 1;
                        if (aIsSf !== bIsSf) return aIsSf - bIsSf;
                        return a.nama.localeCompare(b.nama);
                      })
                      .map(m => (
                        <option key={m.nama} value={m.nama}>
                          [{m.kategori}] {m.nama}
                        </option>
                      ))}
                  </select>
                )}
                <input
                  type="text"
                  value={formLinkedMenu}
                  onChange={e => setFormLinkedMenu(e.target.value)}
                  placeholder="Samakan dengan Nama Menu di Pencatatan Harian (mis. Kentang)"
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                />
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Satuan Masuk</label>
                  <input
                    type="text"
                    value={formSatuanMasuk}
                    onChange={e => setFormSatuanMasuk(e.target.value)}
                    placeholder="Pack / Kg / Box"
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-700 mb-1">1 {formSatuanMasuk} = ? Porsi</label>
                  <input
                    type="number"
                    min={1}
                    value={formKonversi}
                    onChange={e => setFormKonversi(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-mono font-bold"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Stok Saat Ini (Porsi)</label>
                  <input
                    type="number"
                    min={0}
                    value={formStokAwal}
                    onChange={e => setFormStokAwal(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-mono font-bold"
                  />
                </div>
              </div>

              <div className="grid grid-cols-3 gap-3">
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Batas Min (Porsi)</label>
                  <input
                    type="number"
                    min={0}
                    value={formMinStok}
                    onChange={e => setFormMinStok(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-mono font-bold"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-700 mb-1">HPP / Porsi (Rp)</label>
                  <input
                    type="number"
                    min={0}
                    value={formHpp}
                    onChange={e => setFormHpp(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-mono font-bold"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Expired Terdekat</label>
                  <input
                    type="date"
                    value={formExpired}
                    onChange={e => setFormExpired(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                  />
                </div>
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setItemModalOpen(false)}
                  className="px-4 py-2 bg-slate-100 text-slate-700 font-bold rounded-xl cursor-pointer"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 bg-amber-500 hover:bg-amber-600 text-slate-950 font-black rounded-xl cursor-pointer"
                >
                  Simpan Item
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* MODAL 2: QUICK ACTION (MASUK / LOSS / OPNAME) */}
      {actionModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-xs">
          <div className="bg-white border border-slate-200 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden">
            <div
              className={`px-5 py-4 text-white flex items-center justify-between ${
                actionModal.type === 'MASUK'
                  ? 'bg-emerald-600'
                  : actionModal.type === 'LOSS'
                  ? 'bg-rose-600'
                  : 'bg-indigo-600'
              }`}
            >
              <div>
                <h3 className="font-black text-sm uppercase tracking-wider">
                  {actionModal.type === 'MASUK'
                    ? '+ Barang Masuk Freezer'
                    : actionModal.type === 'LOSS'
                    ? '⚠ Catat Rusak / Basi / Jatah'
                    : '✓ Cek Fisik Freezer (Opname)'}
                </h3>
                <p className="text-[11px] opacity-90 font-semibold">{actionModal.item.namaItem}</p>
              </div>
              <button type="button" onClick={() => setActionModal(null)} className="cursor-pointer">
                <X className="h-5 w-5" />
              </button>
            </div>

            <form onSubmit={handleSaveAction} className="p-5 space-y-3 text-xs">
              {actionModal.type === 'MASUK' && (
                <div className="flex gap-2 bg-slate-100 p-1 rounded-xl font-bold">
                  <button
                    type="button"
                    onClick={() => setActUnitMode('satuan')}
                    className={`flex-1 py-1.5 rounded-lg cursor-pointer ${actUnitMode === 'satuan' ? 'bg-white text-emerald-700 shadow-2xs' : 'text-slate-600'}`}
                  >
                    Input per {actionModal.item.satuanMasuk} (×{actionModal.item.konversiPorsi} porsi)
                  </button>
                  <button
                    type="button"
                    onClick={() => setActUnitMode('porsi')}
                    className={`flex-1 py-1.5 rounded-lg cursor-pointer ${actUnitMode === 'porsi' ? 'bg-white text-emerald-700 shadow-2xs' : 'text-slate-600'}`}
                  >
                    Input Langsung Porsi
                  </button>
                </div>
              )}

              {actionModal.type === 'LOSS' && (
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Jenis Loss / Pengurangan</label>
                  <select
                    value={actLossKind}
                    onChange={e => setActLossKind(e.target.value as 'RUSAK_BASI' | 'JATAH_STAF')}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-bold"
                  >
                    <option value="RUSAK_BASI">Rusak / Salah Goreng / Basi / Jatuh</option>
                    <option value="JATAH_STAF">Jatah Barista / Staf / Tester</option>
                  </select>
                </div>
              )}

              <div>
                <label className="block font-bold text-slate-700 mb-1">
                  {actionModal.type === 'OPNAME'
                    ? (() => {
                        const t = itemTotalsMap[actionModal.item.id];
                        const expected = t ? Math.round((t.awal + t.masuk - t.terjual) * 100) / 100 : actionModal.item.stokSistemPorsi;
                        return `Jumlah Fisik di Freezer Sekarang (Stok Freezer: ${expected} porsi)`;
                      })()
                    : `Jumlah (${actionModal.type === 'MASUK' && actUnitMode === 'satuan' ? actionModal.item.satuanMasuk : 'Porsi'})`}
                </label>
                <input
                  type="number"
                  min={0}
                  step={1}
                  required
                  value={actQty}
                  onChange={e => setActQty(e.target.value)}
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-base font-mono font-black text-slate-900"
                />
                {actionModal.type === 'OPNAME' && (
                  <div className="mt-1.5 flex items-center justify-between text-[11px] font-bold">
                    <span>Selisih:</span>
                    {(() => {
                      const t = itemTotalsMap[actionModal.item.id];
                      const expected = t ? Math.round((t.awal + t.masuk - t.terjual) * 100) / 100 : actionModal.item.stokSistemPorsi;
                      const diff = Math.round(((Number(actQty) || 0) - expected) * 100) / 100;
                      return (
                        <span className={diff < 0 ? 'text-rose-600' : diff > 0 ? 'text-emerald-600' : 'text-slate-600'}>
                          {diff > 0 ? `+${diff}` : diff} porsi ({formatRupiah(Math.abs(diff) * actionModal.item.hppPerPorsi)})
                        </span>
                      );
                    })()}
                  </div>
                )}
              </div>

              {actionModal.type === 'OPNAME' && (
                <label className="flex items-center gap-2 text-[11px] font-semibold text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={actAdjustSystem}
                    onChange={e => setActAdjustSystem(e.target.checked)}
                    className="rounded text-indigo-600"
                  />
                  <span>Sesuaikan stok sistem mengikuti hasil hitung fisik freezer</span>
                </label>
              )}

              {actionModal.type === 'MASUK' && (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block font-bold text-slate-700 mb-1">Tanggal Masuk</label>
                    <input
                      type="date"
                      required
                      value={actTanggalMasuk}
                      onChange={e => setActTanggalMasuk(e.target.value)}
                      className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                    />
                  </div>
                  <div>
                    <label className="block font-bold text-slate-700 mb-1">Tanggal Expired (Opsional)</label>
                    <input
                      type="date"
                      value={actExpired}
                      onChange={e => setActExpired(e.target.value)}
                      className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                    />
                  </div>
                </div>
              )}

              <div>
                <label className="block font-bold text-slate-700 mb-1">PIC / Petugas</label>
                <select
                  value={actPicManual ? '__MANUAL__' : actPic}
                  onChange={e => {
                    if (e.target.value === '__MANUAL__') {
                      setActPicManual(true);
                      setActPic('');
                    } else {
                      setActPicManual(false);
                      setActPic(e.target.value);
                    }
                  }}
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                >
                  <option value="">-- Pilih Barista / PIC --</option>
                  {baristaNames.map(n => (
                    <option key={n} value={n}>{n}</option>
                  ))}
                  <option value="__MANUAL__">+ Ketik Nama Manual...</option>
                </select>
                {actPicManual && (
                  <input
                    type="text"
                    value={actPic}
                    onChange={e => setActPic(e.target.value)}
                    placeholder="Nama PIC..."
                    className="mt-2 w-full px-3 py-2 bg-white border border-slate-300 rounded-xl font-semibold"
                  />
                )}
              </div>

              <div>
                <label className="block font-bold text-slate-700 mb-1">Catatan / Alasan (Opsional)</label>
                <input
                  type="text"
                  value={actCatatan}
                  onChange={e => setActCatatan(e.target.value)}
                  placeholder="Contoh: Belanja pagi / Salah goreng / Cek tutup shift malam"
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                />
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setActionModal(null)}
                  className="px-4 py-2 bg-slate-100 text-slate-700 font-bold rounded-xl cursor-pointer"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className={`px-5 py-2 text-white font-black rounded-xl cursor-pointer ${
                    actionModal.type === 'MASUK'
                      ? 'bg-emerald-600 hover:bg-emerald-700'
                      : actionModal.type === 'LOSS'
                      ? 'bg-rose-600 hover:bg-rose-700'
                      : 'bg-indigo-600 hover:bg-indigo-700'
                  }`}
                >
                  Simpan
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* MODAL 3: CRUD RIWAYAT INPUT STOK (TAMBAH / EDIT) */}
      {logModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-xs">
          <div className="bg-white border border-slate-200 rounded-2xl w-full max-w-md shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-emerald-600 text-white flex items-center justify-between">
              <div>
                <h3 className="font-black text-sm uppercase tracking-wider">
                  {editingLog ? 'Edit Riwayat Input Stok' : '+ Tambah Input Stok Masuk'}
                </h3>
                <p className="text-[11px] opacity-90 font-semibold">
                  Otomatis memperbarui Stok Freezer &amp; sinkron ke Google Sheets
                </p>
              </div>
              <button type="button" onClick={() => setLogModalOpen(false)} className="cursor-pointer">
                <X className="h-5 w-5" />
              </button>
            </div>

            <form onSubmit={handleSaveLogCrud} className="p-5 space-y-3 text-xs">
              <div>
                <label className="block font-bold text-slate-700 mb-1">Item Snack / Food *</label>
                <select
                  required
                  value={logItemId}
                  onChange={e => setLogItemId(e.target.value)}
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-bold text-slate-800"
                >
                  {storeState.items.map(it => (
                    <option key={it.id} value={it.id}>
                      {it.namaItem} (1 {it.satuanMasuk} = {it.konversiPorsi} porsi)
                    </option>
                  ))}
                </select>
              </div>

              {(() => {
                const selItem = storeState.items.find(it => it.id === logItemId);
                return (
                  <div className="flex gap-2 bg-slate-100 p-1 rounded-xl font-bold">
                    <button
                      type="button"
                      onClick={() => setLogUnitMode('satuan')}
                      className={`flex-1 py-1.5 rounded-lg cursor-pointer ${logUnitMode === 'satuan' ? 'bg-white text-emerald-700 shadow-2xs' : 'text-slate-600'}`}
                    >
                      Per {selItem?.satuanMasuk || 'Pack'} (×{selItem?.konversiPorsi || 1} porsi)
                    </button>
                    <button
                      type="button"
                      onClick={() => setLogUnitMode('porsi')}
                      className={`flex-1 py-1.5 rounded-lg cursor-pointer ${logUnitMode === 'porsi' ? 'bg-white text-emerald-700 shadow-2xs' : 'text-slate-600'}`}
                    >
                      Langsung Porsi
                    </button>
                  </div>
                );
              })()}

              <div>
                <label className="block font-bold text-slate-700 mb-1">
                  Jumlah ({logUnitMode === 'satuan' ? (storeState.items.find(it => it.id === logItemId)?.satuanMasuk || 'Pack') : 'Porsi'}) *
                </label>
                <input
                  type="number"
                  min={0.1}
                  step="any"
                  required
                  value={logQty}
                  onChange={e => setLogQty(e.target.value)}
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl text-base font-mono font-black text-slate-900"
                />
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Tanggal Masuk *</label>
                  <input
                    type="date"
                    required
                    value={logTanggal}
                    onChange={e => setLogTanggal(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                  />
                </div>
                <div>
                  <label className="block font-bold text-slate-700 mb-1">Tanggal Expired (Opsional)</label>
                  <input
                    type="date"
                    value={logExpired}
                    onChange={e => setLogExpired(e.target.value)}
                    className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                  />
                </div>
              </div>

              <div>
                <label className="block font-bold text-slate-700 mb-1">PIC / Petugas</label>
                <select
                  value={logPicManual ? '__MANUAL__' : logPic}
                  onChange={e => {
                    if (e.target.value === '__MANUAL__') {
                      setLogPicManual(true);
                      setLogPic('');
                    } else {
                      setLogPicManual(false);
                      setLogPic(e.target.value);
                    }
                  }}
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                >
                  <option value="">-- Pilih Barista / PIC --</option>
                  {baristaNames.map(n => (
                    <option key={n} value={n}>{n}</option>
                  ))}
                  <option value="Owner">Owner</option>
                  <option value="__MANUAL__">+ Ketik Nama Manual...</option>
                </select>
                {logPicManual && (
                  <input
                    type="text"
                    value={logPic}
                    onChange={e => setLogPic(e.target.value)}
                    placeholder="Nama PIC..."
                    className="mt-2 w-full px-3 py-2 bg-white border border-slate-300 rounded-xl font-semibold"
                  />
                )}
              </div>

              <div>
                <label className="block font-bold text-slate-700 mb-1">Catatan (Opsional)</label>
                <input
                  type="text"
                  value={logCatatan}
                  onChange={e => setLogCatatan(e.target.value)}
                  placeholder="Contoh: Belanja supplier / Restock pagi"
                  className="w-full px-3 py-2 bg-slate-50 border border-slate-200 rounded-xl font-semibold"
                />
              </div>

              <div className="flex justify-end gap-2 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setLogModalOpen(false)}
                  className="px-4 py-2 bg-slate-100 text-slate-700 font-bold rounded-xl cursor-pointer"
                >
                  Batal
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white font-black rounded-xl cursor-pointer"
                >
                  {editingLog ? 'Simpan Perubahan' : 'Simpan Input Stok'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
