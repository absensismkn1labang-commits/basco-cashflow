export type SnackFoodCategory = 'Snack' | 'Food' | 'Pastry' | 'Titipan';

export type SnackFoodLogType =
  | 'MASUK'
  | 'TERJUAL'
  | 'RUSAK_BASI'
  | 'JATAH_STAF'
  | 'OPNAME';

export interface SnackFoodItem {
  id: string;
  namaItem: string;
  kategori: SnackFoodCategory;
  linkedMenuName?: string;
  satuanMasuk: string;
  konversiPorsi: number;
  stokSistemPorsi: number;
  stokFisikTerakhir?: number;
  selisihTerakhir?: number;
  minStokPorsi: number;
  hppPerPorsi: number;
  expiredTerdekat?: string;
  lastOpnameAt?: string;
  stokBulanKemarinByPeriod?: Record<string, number>;
  masukManualByPeriod?: Record<string, number>;
  updatedAt: string;
}

export interface SnackFoodLog {
  id: string;
  tanggalWaktu: string;
  jenis: SnackFoodLogType;
  itemId: string;
  namaItem: string;
  qtyPorsi: number;
  nilaiModalRp: number;
  tglExpired?: string;
  catatan?: string;
  pic?: string;
}

export interface SnackFoodStoreState {
  items: SnackFoodItem[];
  logs: SnackFoodLog[];
  syncedSalesKeys?: string[];
  syncedIncomingIds?: string[];
  updatedAt: number;
}

export const SNACK_FOOD_STORAGE_KEY = 'aruskas_snack_food_freezer_v1';

export const DEFAULT_SNACK_FOOD_ITEMS: SnackFoodItem[] = [
  {
    id: 'sf-1',
    namaItem: 'Dimsum Siomay Ayam',
    kategori: 'Snack',
    linkedMenuName: 'Dimsum Siomay Ayam',
    satuanMasuk: 'Pack',
    konversiPorsi: 5,
    stokSistemPorsi: 15,
    minStokPorsi: 5,
    hppPerPorsi: 9000,
    updatedAt: new Date().toISOString()
  },
  {
    id: 'sf-2',
    namaItem: 'Dimsum Siomay Beef',
    kategori: 'Snack',
    linkedMenuName: 'Dimsum Siomay Beef',
    satuanMasuk: 'Pack',
    konversiPorsi: 5,
    stokSistemPorsi: 10,
    minStokPorsi: 5,
    hppPerPorsi: 10500,
    updatedAt: new Date().toISOString()
  },
  {
    id: 'sf-3',
    namaItem: 'Kentang Goreng',
    kategori: 'Snack',
    linkedMenuName: 'Kentang',
    satuanMasuk: 'Kg',
    konversiPorsi: 7,
    stokSistemPorsi: 14,
    minStokPorsi: 5,
    hppPerPorsi: 6500,
    updatedAt: new Date().toISOString()
  },
  {
    id: 'sf-4',
    namaItem: 'Lumpia Kulit Tahu',
    kategori: 'Snack',
    linkedMenuName: 'Lumpia Kulit Tahu',
    satuanMasuk: 'Pack',
    konversiPorsi: 5,
    stokSistemPorsi: 10,
    minStokPorsi: 4,
    hppPerPorsi: 8500,
    updatedAt: new Date().toISOString()
  },
  {
    id: 'sf-5',
    namaItem: 'Mie Basco',
    kategori: 'Food',
    linkedMenuName: 'Mie Basco',
    satuanMasuk: 'Pack',
    konversiPorsi: 1,
    stokSistemPorsi: 12,
    minStokPorsi: 5,
    hppPerPorsi: 8000,
    updatedAt: new Date().toISOString()
  }
];

export interface SnackFoodAlertSummary {
  lowStockCount: number;
  expiringSoonCount: number;
  expiredCount: number;
  monthlyLossPorsi: number;
  monthlyLossRp: number;
  totalAlertBadge: number;
}

export function getExpiryStatus(dateStr?: string): 'expired' | 'soon' | 'ok' | 'none' {
  if (!dateStr) return 'none';
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const exp = new Date(`${dateStr}T00:00:00`);
  if (isNaN(exp.getTime())) return 'none';
  const diffDays = Math.ceil((exp.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
  if (diffDays < 0) return 'expired';
  if (diffDays <= 7) return 'soon';
  return 'ok';
}

export function computeSnackFoodAlerts(
  items: SnackFoodItem[],
  logs: SnackFoodLog[]
): SnackFoodAlertSummary {
  let lowStockCount = 0;
  let expiringSoonCount = 0;
  let expiredCount = 0;

  items.forEach(item => {
    if (item.stokSistemPorsi <= item.minStokPorsi) {
      lowStockCount += 1;
    }
    const expStatus = getExpiryStatus(item.expiredTerdekat);
    if (expStatus === 'expired') expiredCount += 1;
    else if (expStatus === 'soon') expiringSoonCount += 1;
  });

  const now = new Date();
  const ymPrefix = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  let monthlyLossPorsi = 0;
  let monthlyLossRp = 0;

  logs.forEach(log => {
    if (!log.tanggalWaktu.startsWith(ymPrefix)) return;
    if (log.jenis === 'RUSAK_BASI' || log.jenis === 'JATAH_STAF') {
      monthlyLossPorsi += Math.abs(log.qtyPorsi || 0);
      monthlyLossRp += Math.abs(log.nilaiModalRp || 0);
    } else if (log.jenis === 'OPNAME' && log.qtyPorsi < 0) {
      monthlyLossPorsi += Math.abs(log.qtyPorsi);
      monthlyLossRp += Math.abs(log.nilaiModalRp || 0);
    }
  });

  return {
    lowStockCount,
    expiringSoonCount,
    expiredCount,
    monthlyLossPorsi,
    monthlyLossRp,
    totalAlertBadge: lowStockCount + expiredCount
  };
}
