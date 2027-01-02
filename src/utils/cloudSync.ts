// Universal Cross-Device Cloud Sync Engine (Firebase Firestore Primary + Auto-Migration + Google Sheets Backup)
// Persists input data across all devices (HP, Tablet, Laptop) and all roles (Barista, Manajer, Owner)
// directly via Firebase Firestore without requiring a Node.js backend server.
import { doc, getDoc, setDoc } from "firebase/firestore";
import { db } from "../firebase";

export const IS_STATIC_HOSTING = import.meta.env.VITE_RELATIVE_BASE === "true";

const FIRESTORE_COLLECTION = "basco_slots";
const FIRESTORE_CHUNK_THRESHOLD = 700_000; // bytes (~700 KB safe threshold below 1 MB Firestore doc limit)
const FIRESTORE_CHUNK_SIZE = 500_000; // chars per chunk
const FIRESTORE_READ_TIMEOUT_MS = 12_000;
const FIRESTORE_WRITE_TIMEOUT_MS = 20_000;

const KV_APP_KEY = "etem1g9b";
const KV_BASE_URL = `https://keyvalue.immanuel.co/api/KeyVal`;
const PASTE_BASE_URL = `https://api.pastes.dev`;

function withTimeout<T>(promise: Promise<T>, ms: number, label: string): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(`${label} timeout (${ms}ms)`)), ms);
    promise.then(
      (val) => { clearTimeout(timer); resolve(val); },
      (err) => { clearTimeout(timer); reject(err); }
    );
  });
}

function compactPayloadForCloud(slotName: string, payload: any): any {
  if (slotName === "daily_sales" && payload && typeof payload === "object" && payload.recordsByDate) {
    const compactRecords: Record<string, any> = {};
    Object.entries(payload.recordsByDate).forEach(([tgl, rec]: [string, any]) => {
      if (!rec || typeof rec !== "object") return;
      const compactMenuSales = Array.isArray(rec.menuSales)
        ? rec.menuSales.filter(
            (ms: any) => (Number(ms?.terjual) || 0) > 0 || (Number(ms?.jatah) || 0) > 0
          )
        : undefined;
      compactRecords[tgl] = {
        ...rec,
        ...(compactMenuSales !== undefined ? { menuSales: compactMenuSales } : {}),
      };
    });
    return {
      ...payload,
      recordsByDate: compactRecords,
    };
  }
  return payload;
}

async function saveSlotToFirestore(slotName: string, payloadWithTs: any): Promise<boolean> {
  try {
    // Compact large payloads (e.g. strip 0-sale/0-jatah rows in daily_sales) & strip undefined
    const compacted = compactPayloadForCloud(slotName, payloadWithTs);
    const jsonStr = JSON.stringify(compacted);
    const updatedAt = Number(compacted?.updatedAt || Date.now());
    const mainRef = doc(db, FIRESTORE_COLLECTION, slotName);

    if (jsonStr.length > FIRESTORE_CHUNK_THRESHOLD) {
      const chunks: string[] = [];
      for (let i = 0; i < jsonStr.length; i += FIRESTORE_CHUNK_SIZE) {
        chunks.push(jsonStr.slice(i, i + FIRESTORE_CHUNK_SIZE));
      }
      // Write chunks sequentially so WebChannel never drops a chunk
      for (let idx = 0; idx < chunks.length; idx++) {
        await withTimeout(
          setDoc(doc(db, FIRESTORE_COLLECTION, `${slotName}__chunk_${idx}`), {
            chunkIndex: idx,
            data: chunks[idx],
            updatedAt,
          }),
          FIRESTORE_WRITE_TIMEOUT_MS,
          `Firestore chunk ${idx} write`
        );
      }
      await withTimeout(
        setDoc(mainRef, {
          __chunked: true,
          chunkCount: chunks.length,
          updatedAt,
        }),
        FIRESTORE_WRITE_TIMEOUT_MS,
        "Firestore index write"
      );
    } else {
      const cleanObj = JSON.parse(jsonStr);
      await withTimeout(
        setDoc(mainRef, {
          __chunked: false,
          updatedAt,
          payload: cleanObj,
        }),
        FIRESTORE_WRITE_TIMEOUT_MS,
        "Firestore write"
      );
    }
    return true;
  } catch (err: any) {
    console.warn(
      `[CloudSync] Firestore gagal menulis slot "${slotName}":`,
      err?.code || err?.message || err
    );
    return false;
  }
}

async function loadSlotFromFirestore<T = any>(slotName: string): Promise<T | null> {
  try {
    const mainSnap = await withTimeout(
      getDoc(doc(db, FIRESTORE_COLLECTION, slotName)),
      FIRESTORE_READ_TIMEOUT_MS,
      `Firestore read (${slotName})`
    );
    if (!mainSnap.exists()) return null;

    const docData = mainSnap.data();
    if (!docData) return null;

    if (docData.__chunked && Number(docData.chunkCount) > 0) {
      const count = Number(docData.chunkCount);
      const chunkSnaps = await withTimeout(
        Promise.all(
          Array.from({ length: count }, (_, idx) =>
            getDoc(doc(db, FIRESTORE_COLLECTION, `${slotName}__chunk_${idx}`))
          )
        ),
        FIRESTORE_READ_TIMEOUT_MS,
        `Firestore chunk read (${slotName})`
      );
      if (chunkSnaps.some((s) => !s.exists())) return null;
      const fullJson = chunkSnaps.map((s) => String(s.data()?.data || "")).join("");
      return JSON.parse(fullJson) as T;
    }

    if (docData.payload !== undefined) {
      return docData.payload as T;
    }
    return docData as T;
  } catch (err: any) {
    console.warn(
      `[CloudSync] Firestore gagal membaca slot "${slotName}":`,
      err?.code || err?.message || err
    );
    return null;
  }
}

async function fetchWithRetry(
  url: string,
  init?: RequestInit,
  attempts = 3
): Promise<Response | null> {
  for (let i = 0; i < attempts; i++) {
    try {
      const res = await fetch(url, init);
      if (res.ok) return res;
      // Retry on 5xx or 429 rate-limit; stop immediately on 4xx client errors
      if (res.status >= 400 && res.status < 500 && res.status !== 429) {
        return res;
      }
    } catch {
      // transient network / TLS / connection reset -> retry
    }
    if (i < attempts - 1) {
      await new Promise((resolve) => setTimeout(resolve, 300 * (i + 1)));
    }
  }
  return null;
}

export interface SharedDailySalesState {
  updatedAt: number;
  lastSelectedDate: string | null;
  recordsByDate: Record<string, any>;
  deletedDates?: Record<string, number>;
}

const LOCAL_SALES_PATCH_KEY = "basco_cloud_sales_patch_v2";
const OFFLINE_PENDING_SLOTS_KEY = "basco_offline_pending_slots_v1";

const SLOT_LABELS: Record<string, string> = {
  daily_sales: "Penjualan Harian",
  menu_catalog: "Katalog Menu & Resep",
  incoming_batches: "Barang / Bahan Masuk",
  debts_records: "Pencatatan Hutang",
  shopping_list: "Bahan yang Harus Dibelanjakan",
  calendar_notes: "Catatan Kalender",
  barista_schedule: "Jadwal Operasional Barista",
  employee_tasks: "Tugas Karyawan",
  cafe_ratio_config: "Pengaturan Rasio Cafe",
  snack_food_stock: "Stok Snack & Food (Freezer)",
  notes_calculator: "Notes & Kalkulator",
  fixed_costs: "Biaya Tetap (Fixed Cost)",
};

interface OfflinePendingEntry {
  slotName: string;
  data: any;
  queuedAt: number;
}

function readOfflinePendingMap(): Record<string, OfflinePendingEntry> {
  try {
    const raw = localStorage.getItem(OFFLINE_PENDING_SLOTS_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch {
    return {};
  }
}

function writeOfflinePendingMap(map: Record<string, OfflinePendingEntry>): void {
  try {
    localStorage.setItem(OFFLINE_PENDING_SLOTS_KEY, JSON.stringify(map));
    if (typeof window !== "undefined") {
      window.dispatchEvent(
        new CustomEvent("basco:offline-queue-changed", {
          detail: { count: Object.keys(map).length },
        })
      );
    }
  } catch {
    // ignore quota errors
  }
}

export function queueOfflineSlot(slotName: string, data: any): void {
  const map = readOfflinePendingMap();
  map[slotName] = { slotName, data, queuedAt: Date.now() };
  writeOfflinePendingMap(map);
}

export function clearOfflineSlot(slotName: string): void {
  const map = readOfflinePendingMap();
  if (map[slotName]) {
    delete map[slotName];
    writeOfflinePendingMap(map);
  }
}

export function getPendingOfflineItems(): { slotName: string; label: string; queuedAt: number }[] {
  const map = readOfflinePendingMap();
  return Object.values(map).map((item) => ({
    slotName: item.slotName,
    label: SLOT_LABELS[item.slotName] || item.slotName,
    queuedAt: item.queuedAt,
  }));
}

export function getPendingOfflineCount(): number {
  let count = Object.keys(readOfflinePendingMap()).length;
  try {
    if (localStorage.getItem("aruskas_cogs_incoming_pending_sync") === "1") count += 1;
    if (localStorage.getItem("aruskas_debts_pending_sheet_sync") === "1") count += 1;
    if (localStorage.getItem("basco_shopping_pending_sync") === "1") count += 1;
  } catch {
    // ignore
  }
  return count;
}

export async function saveCloudSlot(slotName: string, data: any): Promise<boolean> {
  const payloadWithTs = {
    ...data,
    updatedAt: data?.updatedAt || Date.now(),
  };

  if (typeof navigator !== "undefined" && !navigator.onLine) {
    queueOfflineSlot(slotName, payloadWithTs);
    return false;
  }

  let firestoreSaved = false;
  let pasteKey = "";
  let legacyCloudSaved = false;
  let backendOk = false;

  // 1. PRIMARY: Save to Firebase Firestore (fast, reliable, auto-chunked if >700KB)
  firestoreSaved = await saveSlotToFirestore(slotName, payloadWithTs);

  // 2. FALLBACK: Only use legacy pastes.dev + keyvalue.immanuel.co if Firestore failed (e.g. not enabled yet)
  if (!firestoreSaved) {
    try {
      const postRes = await fetchWithRetry(`${PASTE_BASE_URL}/post`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify(payloadWithTs),
      });

      if (postRes?.ok) {
        const postJson = await postRes.json();
        if (postJson?.key) {
          pasteKey = String(postJson.key).trim();
          const kvRes = await fetchWithRetry(
            `${KV_BASE_URL}/UpdateValue/${KV_APP_KEY}/basco_v2_${slotName}/${encodeURIComponent(pasteKey)}`,
            { method: "POST" }
          );
          if (kvRes?.ok) {
            legacyCloudSaved = true;
          }
        }
      }
    } catch {
      // fallback to backend API / offline queue below
    }
  }

  // 3. Mirror to backend API (/api/cloud-sync/:slot) - skipped on static hosting (no Node backend)
  if (!IS_STATIC_HOSTING) {
    try {
      const backendRes = await fetch(`/api/cloud-sync/${encodeURIComponent(slotName)}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          pasteKey: pasteKey || undefined,
          data: payloadWithTs,
        }),
      });
      if (backendRes.ok) {
        backendOk = true;
      }
    } catch {
      // ignore if backend route is unreachable
    }
  }

  const saved = Boolean(firestoreSaved || legacyCloudSaved || backendOk);
  if (saved) {
    clearOfflineSlot(slotName);
  } else {
    queueOfflineSlot(slotName, payloadWithTs);
  }
  return saved;
}

export async function flushOfflineSyncQueue(
  onProgress?: (info: { current: number; total: number; label: string }) => void
): Promise<{ uploaded: number; remaining: number }> {
  if (typeof navigator !== "undefined" && !navigator.onLine) {
    return { uploaded: 0, remaining: getPendingOfflineCount() };
  }

  const map = readOfflinePendingMap();
  const entries = Object.values(map);
  if (entries.length === 0) {
    return { uploaded: 0, remaining: getPendingOfflineCount() };
  }

  let uploaded = 0;
  for (let i = 0; i < entries.length; i++) {
    const entry = entries[i];
    const label = SLOT_LABELS[entry.slotName] || entry.slotName;
    onProgress?.({ current: i + 1, total: entries.length, label });
    const ok = await saveCloudSlot(entry.slotName, entry.data);
    if (ok) {
      uploaded += 1;
    }
  }

  return { uploaded, remaining: getPendingOfflineCount() };
}

export async function loadCloudSlot<T = any>(slotName: string): Promise<T | null> {
  // 1. PRIMARY: Read directly from Firebase Firestore
  const firestoreData = await loadSlotFromFirestore<T>(slotName);
  if (firestoreData) {
    return firestoreData;
  }

  // 2. AUTO-MIGRATION FALLBACK: If slot does not exist in Firestore yet, read from legacy cloud
  //    (keyvalue.immanuel.co + api.pastes.dev) and automatically migrate it into Firestore!
  let legacyCloudData: any = null;
  let apiData: any = null;

  try {
    const ptrRes = await fetchWithRetry(
      `${KV_BASE_URL}/GetValue/${KV_APP_KEY}/basco_v2_${slotName}?_t=${Date.now()}`,
      { cache: "no-store" }
    );
    if (ptrRes?.ok) {
      const rawPtr = (await ptrRes.text()).replace(/"/g, "").trim();
      if (rawPtr && rawPtr !== "null" && rawPtr.length >= 4 && rawPtr.length <= 40 && !rawPtr.includes(" ")) {
        const pasteRes = await fetchWithRetry(`${PASTE_BASE_URL}/${encodeURIComponent(rawPtr)}`, {
          cache: "no-store",
        });
        if (pasteRes?.ok) {
          legacyCloudData = await pasteRes.json();
        }
      }
    }
  } catch {
    // fallback to backend API below
  }

  // 3. Also check backend mirror (/api/cloud-sync/:slot) - skipped on static hosting
  if (!IS_STATIC_HOSTING) {
    try {
      const apiRes = await fetch(`/api/cloud-sync/${encodeURIComponent(slotName)}?_t=${Date.now()}`, {
        cache: "no-store",
      });
      if (apiRes.ok) {
        const json = await apiRes.json();
        if (json?.data) {
          apiData = json.data;
        }
      }
    } catch {
      // ignore
    }
  }

  const migrated =
    legacyCloudData && apiData
      ? (legacyCloudData.updatedAt || 0) >= (apiData.updatedAt || 0)
        ? legacyCloudData
        : apiData
      : legacyCloudData || apiData || null;

  // Automatically copy legacy cloud data into Firestore in the background so future reads come straight from Firestore
  if (migrated) {
    saveSlotToFirestore(slotName, {
      ...migrated,
      updatedAt: migrated.updatedAt || Date.now(),
    }).catch(() => {});
  }

  return migrated;
}

// Helper for local patch cache of Daily Sales
function getLocalSalesPatch(): SharedDailySalesState {
  try {
    const raw = localStorage.getItem(LOCAL_SALES_PATCH_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === "object" && parsed.recordsByDate) {
        return parsed;
      }
    }
  } catch {}
  return {
    updatedAt: 0,
    lastSelectedDate: null,
    recordsByDate: {},
    deletedDates: {},
  };
}

function setLocalSalesPatch(state: SharedDailySalesState) {
  try {
    localStorage.setItem(LOCAL_SALES_PATCH_KEY, JSON.stringify(state));
  } catch {}
}

let salesSyncTimer: any = null;
let pendingSalesPush = false;

const sanitizeCups = (rec: any): number => {
  if (!rec) return 0;
  if (Array.isArray(rec.menuSales) && rec.menuSales.length > 0) {
    const calc = rec.menuSales.reduce((s: number, ms: any) => s + (Number(ms?.terjual) || 0), 0);
    if (calc > 0) return calc;
  }
  const raw = Number(rec.cups) || 0;
  return raw > 0 && raw < 50000 ? raw : 0;
};

export async function pushDailySalesToCloud(options: {
  record?: any;
  records?: any[];
  selectedDate?: string;
  deletedDate?: string;
  immediate?: boolean;
}): Promise<void> {
  const currentPatch = getLocalSalesPatch();
  const now = Date.now();

  if (options.selectedDate) {
    currentPatch.lastSelectedDate = options.selectedDate;
  }

  if (options.deletedDate) {
    currentPatch.deletedDates = currentPatch.deletedDates || {};
    currentPatch.deletedDates[options.deletedDate] = now;
    delete currentPatch.recordsByDate[options.deletedDate];
    currentPatch.updatedAt = now;
  }

  if (options.record && options.record.tanggal) {
    const tgl = options.record.tanggal;
    currentPatch.recordsByDate[tgl] = {
      ...options.record,
      cups: sanitizeCups(options.record),
      updatedAt: options.record.updatedAt || now,
    };
    if (currentPatch.deletedDates) {
      delete currentPatch.deletedDates[tgl];
    }
    currentPatch.updatedAt = now;
  }

  if (Array.isArray(options.records)) {
    options.records.forEach((r) => {
      if (!r || !r.tanggal) return;
      // Only include user-created / modified records or non-dummy records
      if (r.id === "ds-1" || r.id === "ds-2" || r.id === "ds-3") return;
      if (r.updatedAt || options.immediate) {
        currentPatch.recordsByDate[r.tanggal] = {
          ...r,
          cups: sanitizeCups(r),
          updatedAt: r.updatedAt || now,
        };
      }
    });
    currentPatch.updatedAt = now;
  }

  setLocalSalesPatch(currentPatch);

  // Also notify legacy endpoint & TiDB Cloud MySQL immediately (skipped on static hosting)
  if (!IS_STATIC_HOSTING) {
    try {
      fetch("/api/cogs/shared-sales", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          record: options.record,
          records: Object.values(currentPatch.recordsByDate),
          selectedDate: currentPatch.lastSelectedDate,
        }),
      }).catch(() => {});

      const mysqlRecordsToSave = options.record
        ? [{ ...options.record, cups: sanitizeCups(options.record) }]
        : Array.isArray(options.records) && options.records.length > 0
        ? options.records
            .filter((r) => r && r.tanggal && r.id !== "ds-1" && r.id !== "ds-2" && r.id !== "ds-3")
            .map((r) => ({ ...r, cups: sanitizeCups(r) }))
        : [];

      if (mysqlRecordsToSave.length > 0) {
        fetch("/api/mysql/daily-sales", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ records: mysqlRecordsToSave }),
        }).catch(() => {});
      }
    } catch {}
  }

  const executeCloudPush = async () => {
    pendingSalesPush = false;
    try {
      const remote = await loadCloudSlot<SharedDailySalesState>("daily_sales");
      const local = getLocalSalesPatch();

      const mergedRecords: Record<string, any> = {};
      const mergedDeleted: Record<string, number> = {
        ...(remote?.deletedDates || {}),
        ...(local.deletedDates || {}),
      };

      if (remote?.recordsByDate && typeof remote.recordsByDate === "object") {
        Object.entries(remote.recordsByDate).forEach(([tgl, rec]: [string, any]) => {
          const delTs = mergedDeleted[tgl] || 0;
          if ((rec?.updatedAt || 0) >= delTs) {
            mergedRecords[tgl] = { ...rec, cups: sanitizeCups(rec) };
          }
        });
      }

      Object.entries(local.recordsByDate || {}).forEach(([tgl, rec]: [string, any]) => {
        const existing = mergedRecords[tgl];
        const delTs = mergedDeleted[tgl] || 0;
        const recTs = rec?.updatedAt || now;
        if (recTs >= delTs && (!existing || recTs >= (existing.updatedAt || 0))) {
          mergedRecords[tgl] = { ...rec, cups: sanitizeCups(rec), updatedAt: recTs };
        }
      });

      const finalState: SharedDailySalesState = {
        updatedAt: Math.max(now, remote?.updatedAt || 0, local.updatedAt || 0),
        lastSelectedDate: local.lastSelectedDate || remote?.lastSelectedDate || null,
        recordsByDate: mergedRecords,
        deletedDates: mergedDeleted,
      };

      setLocalSalesPatch(finalState);
      await saveCloudSlot("daily_sales", finalState);
    } catch {
      // ignore network error
    }
  };

  if (options.immediate) {
    if (salesSyncTimer) clearTimeout(salesSyncTimer);
    await executeCloudPush();
  } else {
    pendingSalesPush = true;
    if (salesSyncTimer) clearTimeout(salesSyncTimer);
    salesSyncTimer = setTimeout(() => {
      if (pendingSalesPush) executeCloudPush();
    }, 600);
  }
}

export async function pullDailySalesFromCloud(): Promise<SharedDailySalesState | null> {
  try {
    const [cloudSlot, apiResp, mysqlResp] = await Promise.all([
      loadCloudSlot<SharedDailySalesState>("daily_sales"),
      fetch(`/api/cogs/shared-sales?_t=${Date.now()}`, { cache: "no-store" })
        .then((r) => (r.ok ? r.json() : null))
        .catch(() => null),
      fetch(`/api/mysql/daily-sales?_t=${Date.now()}`, { cache: "no-store" })
        .then((r) => (r.ok ? r.json() : null))
        .catch(() => null),
    ]);

    const mysqlByDate: Record<string, any> = {};
    if (Array.isArray(mysqlResp)) {
      mysqlResp.forEach((rec: any) => {
        if (rec && rec.tanggal) {
          mysqlByDate[rec.tanggal] = rec;
        }
      });
    }

    const local = getLocalSalesPatch();
    const mergedRecords: Record<string, any> = {};
    const mergedDeleted: Record<string, number> = {
      ...(cloudSlot?.deletedDates || {}),
      ...(local.deletedDates || {}),
    };

    const mergeSource = (srcRecords?: Record<string, any>) => {
      if (!srcRecords || typeof srcRecords !== "object") return;
      Object.entries(srcRecords).forEach(([tgl, rec]: [string, any]) => {
        if (!rec || !rec.tanggal) return;
        if (rec.id === "ds-1" || rec.id === "ds-2" || rec.id === "ds-3") return;
        const delTs = mergedDeleted[tgl] || 0;
        const recTs = rec.updatedAt || 1;
        if (recTs < delTs) return;
        const existing = mergedRecords[tgl];
        if (!existing || recTs >= (existing.updatedAt || 0)) {
          mergedRecords[tgl] = { ...rec, cups: sanitizeCups(rec) };
        }
      });
    };

    mergeSource(local.recordsByDate);
    mergeSource(apiResp?.recordsByDate);
    mergeSource(cloudSlot?.recordsByDate);
    mergeSource(mysqlByDate);

    // Determine latest selectedDate by comparing updatedAt
    let bestSelectedDate = local.lastSelectedDate;
    let bestTs = local.updatedAt || 0;

    if (apiResp?.lastSelectedDate && (apiResp.updatedAt || 0) >= bestTs) {
      bestSelectedDate = apiResp.lastSelectedDate;
      bestTs = apiResp.updatedAt || 0;
    }
    if (cloudSlot?.lastSelectedDate && (cloudSlot.updatedAt || 0) >= bestTs) {
      bestSelectedDate = cloudSlot.lastSelectedDate;
      bestTs = cloudSlot.updatedAt || 0;
    }

    const result: SharedDailySalesState = {
      updatedAt: Math.max(local.updatedAt || 0, apiResp?.updatedAt || 0, cloudSlot?.updatedAt || 0),
      lastSelectedDate: bestSelectedDate || cloudSlot?.lastSelectedDate || apiResp?.lastSelectedDate || null,
      recordsByDate: mergedRecords,
      deletedDates: mergedDeleted,
    };

    setLocalSalesPatch(result);
    return result;
  } catch {
    return getLocalSalesPatch();
  }
}
