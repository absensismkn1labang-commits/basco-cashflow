import { Transaction, Barista, ShiftMaster, BaristaScheduleEntry, BaristaRole, ShiftScheduleStatus, IncomingIngredientBatch, StockOpnameEntry, MonthlyStockOpnameReport } from './types';
import { CalendarNoteActivity, ActivityCategory, ActivityPriority } from './types/calendarNotes';
import { ShoppingIngredientItem, ShoppingUrgency, ShoppingStatus } from './types/shoppingList';
import { EmployeeTask } from './types/employeeTask';
import { SnackFoodItem, SnackFoodLog, SnackFoodStoreState, SnackFoodCategory, SnackFoodLogType } from './utils/snackFoodData';
import { NoteItem, NoteCategory, NoteColor, NoteCalcItem, NotesCalculatorStoreState, getNoteCalcTotal } from './utils/notesCalculatorData';
import { parseDateString } from './utils';
import { saveCloudSlot, loadCloudSlot, pushDailySalesToCloud, pullDailySalesFromCloud } from './utils/cloudSync';
import { DEFAULT_DEBTS, getStoredDebts, saveStoredDebts, CATEGORY_LABELS, DEBT_TYPE_LABELS } from './utils/debtUtils';
import { stripDummyEmployeeTasks } from './utils/employeeTaskData';
import { getAccessToken } from './firebase';

export const DEFAULT_SPREADSHEET_ID = '1RG8LIT_hzbNl3ru6mCbUSH_P3oqN6yaHqAhUotPSpUc';
export const DEBT_SHEET_TAB_NAME = 'Pencatatan Hutang';

export async function getValidSharedAuthToken(): Promise<string | null> {
  try {
    const localTok =
      localStorage.getItem('aruskas_google_access_token') ||
      localStorage.getItem('aruskas_access_token');
    if (localTok && !localTok.endsWith('-local-token')) {
      return localTok;
    }
  } catch {
    // ignore
  }
  try {
    const fbTok = await getAccessToken();
    if (fbTok && !fbTok.endsWith('-local-token')) {
      return fbTok;
    }
  } catch {
    // ignore
  }
  try {
    const [authSlot, sharedSlot] = await Promise.all([
      loadCloudSlot<{ accessToken?: string; token?: string; updatedAt?: number }>('auth_token'),
      loadCloudSlot<{ accessToken?: string; token?: string; updatedAt?: number }>('shared_auth'),
    ]);
    const cand =
      authSlot?.accessToken ||
      authSlot?.token ||
      sharedSlot?.accessToken ||
      sharedSlot?.token;
    if (cand && !cand.endsWith('-local-token')) {
      return cand;
    }
  } catch {
    // ignore
  }
  return null;
}

// Fetch the sheetId and properties for Sheet1 or other sheets
async function getSheetId(spreadsheetId: string, accessToken: string): Promise<number> {
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties`;
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${accessToken}` }
  });
  if (!res.ok) return 0;
  const data = await res.json();
  const sheets = data.sheets || [];
  if (sheets.length > 0) {
    return sheets[0].properties.sheetId || 0;
  }
  return 0;
}

// Extract clean spreadsheet ID from either a full URL or a raw ID
export function extractSpreadsheetId(input: string): string {
  if (!input) return '';
  const trimmed = input.trim();
  const match = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) {
    return match[1];
  }
  return trimmed;
}

// Fetch spreadsheet details (validates existence and permissions)
export async function getSpreadsheetDetails(spreadsheetIdOrUrl: string, accessToken: string): Promise<{ id: string; name: string; url: string }> {
  const cleanId = extractSpreadsheetId(spreadsheetIdOrUrl);
  if (!cleanId) {
    throw new Error('ID atau Link Google Spreadsheet tidak valid.');
  }

  const url = `https://sheets.googleapis.com/v4/spreadsheets/${cleanId}?fields=properties.title`;
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${accessToken}` }
  });

  if (!res.ok) {
    const errorText = await res.text();
    if (res.status === 404) {
      throw new Error('Google Spreadsheet tidak ditemukan. Periksa kembali ID atau Link yang dimasukkan.');
    } else if (res.status === 403 || res.status === 401) {
      if (errorText.includes('has not been used') || errorText.includes('disabled') || errorText.includes('SERVICE_DISABLED')) {
        throw new Error('Google Sheets API belum diaktifkan di project Firebase Anda. Aktifkan di: https://console.cloud.google.com/apis/library/sheets.googleapis.com?project=basco-cashflow');
      }
      throw new Error(`Izin akses ditolak (403). Pastikan akun yang login memiliki akses Editor pada file spreadsheet tersebut, serta centang izin Google Sheets & Drive saat login.`);
    }
    throw new Error(`Gagal membuka spreadsheet (${res.status}): ${errorText}`);
  }

  const data = await res.json();
  const name = data.properties?.title || 'Basco Cashflow';
  const spreadsheetUrl = `https://docs.google.com/spreadsheets/d/${cleanId}/edit`;

  return { id: cleanId, name, url: spreadsheetUrl };
}

// Find existing spreadsheet in user's Google Drive
export async function findExistingSpreadsheet(accessToken: string): Promise<{ id: string; name: string } | null> {
  try {
    const query = encodeURIComponent("(name = 'Dasbor Arus Kas Keuangan' or name = 'Basco Cashflow' or name contains 'Basco') and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false");
    const url = `https://www.googleapis.com/drive/v3/files?q=${query}&fields=files(id,name)&pageSize=5`;
    
    const res = await fetch(url, {
      headers: { Authorization: `Bearer ${accessToken}` }
    });
    
    if (!res.ok) {
      console.error('Failed to search Drive files:', await res.text());
      return null;
    }
    
    const data = await res.json();
    if (data.files && data.files.length > 0) {
      return { id: data.files[0].id, name: data.files[0].name };
    }
    return null;
  } catch (error) {
    console.error('Error finding spreadsheet:', error);
    return null;
  }
}

// Create a new spreadsheet with header and initial sample data
export async function createSpreadsheet(accessToken: string): Promise<{ id: string; url: string }> {
  // Create spreadsheet structure
  const res = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${accessToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      properties: {
        title: 'Basco Cashflow'
      }
    })
  });

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal membuat spreadsheet: ${err}`);
  }

  const spreadsheet = await res.json();
  const id = spreadsheet.spreadsheetId;
  const url = spreadsheet.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${id}/edit`;

  // Write headers and some sample financial transactions to make the dashboard active immediately
  const headers = ["Tanggal", "Debit", "Kredit", "Pengeluaran 1", "Jumlah Keterangan", "Keterangan", "Keterangan Detail", "Klasifikasi"];
  const initialData = [
    headers,
    ["2026-06-01", "24500000", "0", "-", "0", "-", "Pemasukan Penjualan Kasir POS (Minggu 1 Juni)", "-"],
    ["2026-06-03", "0", "4800000", "Bahan Baku & HPP (COGS)", "0", "-", "Susu Fresh Milk, Biji Kopi Blend, Sirup Karamel", "Operasional"],
    ["2026-06-05", "0", "1200000", "Operasional & Sewa Tempat", "0", "-", "Listrik & Wifi Cafe Kece", "Operasional"],
    ["2026-06-10", "28900000", "0", "-", "0", "-", "Pemasukan Penjualan Kasir POS (Minggu 2-3 Juni)", "-"],
    ["2026-06-12", "0", "450000", "Promosi & Marketing", "0", "-", "Sponsorship Event Musik Akustik & Selebaran", "Operasional"],
    ["2026-06-18", "0", "850000", "Peralatan & Inventaris", "0", "-", "Beli Gelas Latte, Sedotan Bambu, & Cup Sealer", "Operasional"],
    ["2026-06-25", "0", "7500000", "Gaji Karyawan & Barista", "0", "-", "Gaji 2 Barista & 1 Staff Dapur", "Manajemen"],
    ["2026-06-28", "21200500", "0", "-", "0", "-", "Pemasukan Penjualan Kasir POS (Minggu 4 Juni)", "-"],
    ["2026-07-01", "0", "3500000", "Bahan Baku & HPP (COGS)", "1500000", "Peralatan & Inventaris", "Bahan Baku Juli & Sewa Mesin Espresso La Marzocco", "Operasional"],
    ["2026-07-02", "12500000", "0", "-", "0", "-", "Sewa Lantai 2 untuk Event & Workshop Kopi", "-"],
    ["2026-07-02", "0", "450000", "Promosi & Marketing", "0", "-", "Iklan Instagram Ads & TikTok Promos", "Operasional"]
  ];

  await appendRows(id, "Sheet1!A1", initialData, accessToken);

  return { id, url };
}

// Append rows of data
export async function appendRows(spreadsheetId: string, range: string, values: string[][], accessToken: string): Promise<void> {
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(range)}:append?valueInputOption=USER_ENTERED`;
  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${accessToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      values
    })
  });

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal menulis data ke spreadsheet: ${err}`);
  }
}

// Parse RFC-4180 CSV text into 2D string array
function parseCsvToRows(csvText: string): string[][] {
  const rows: string[][] = [];
  let currentRow: string[] = [];
  let currentCell = '';
  let inQuotes = false;

  for (let i = 0; i < csvText.length; i++) {
    const ch = csvText[i];
    const next = csvText[i + 1];

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        currentCell += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        currentCell += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ',') {
        currentRow.push(currentCell);
        currentCell = '';
      } else if (ch === '\r' && next === '\n') {
        currentRow.push(currentCell);
        rows.push(currentRow);
        currentRow = [];
        currentCell = '';
        i++;
      } else if (ch === '\n' || ch === '\r') {
        currentRow.push(currentCell);
        rows.push(currentRow);
        currentRow = [];
        currentCell = '';
      } else {
        currentCell += ch;
      }
    }
  }

  if (currentCell.length > 0 || currentRow.length > 0) {
    currentRow.push(currentCell);
    rows.push(currentRow);
  }

  return rows;
}

// Fetch sheet rows via OAuth API first, and automatically fallback to public/link-shared Google Sheets CSV endpoint
export async function fetchSheetRowsWithFallback(
  spreadsheetId: string,
  sheetName: string,
  range: string,
  accessToken?: string | null
): Promise<string[][] | null> {
  if (!spreadsheetId || spreadsheetId.startsWith('local_')) return null;

  const hasValidOAuth = Boolean(accessToken && !accessToken.endsWith('-local-token'));

  if (hasValidOAuth) {
    try {
      const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(range)}`;
      const res = await fetch(url, {
        headers: { Authorization: `Bearer ${accessToken}` }
      });
      if (res.ok) {
        const data = await res.json();
        return data.values || [];
      }
      if (res.status === 400 || res.status === 404) {
        return null;
      }
    } catch {
      // Fall through to public CSV fallback
    }
  }

  // Public / Link-shared Google Sheets CSV fallback (works across all devices without OAuth token!)
  try {
    const isSheet1 = sheetName.trim().toLowerCase() === 'sheet1';
    const csvUrl = isSheet1
      ? `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv&gid=0`
      : `https://docs.google.com/spreadsheets/d/${spreadsheetId}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(sheetName)}`;
    let csvRes = await fetch(csvUrl);
    if (!csvRes.ok && isSheet1) {
      csvRes = await fetch(`https://docs.google.com/spreadsheets/d/${spreadsheetId}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(sheetName)}`);
    }
    if (!csvRes.ok) return null;
    const csvText = await csvRes.text();
    if (!csvText || csvText.trim().startsWith('<!DOCTYPE') || csvText.trim().startsWith('<html')) {
      return null;
    }
    const rows = parseCsvToRows(csvText);
    if (rows.length === 0) return [];

    // Google gviz falls back to Sheet1 (gid=0) if a requested sheetName does not exist.
    // Detect that case so non-existent tabs return null instead of Sheet1 rows.
    if (!isSheet1) {
      const r0 = rows[0] || [];
      if (
        r0[0]?.trim() === 'Tanggal' &&
        r0[1]?.trim() === 'Debit' &&
        r0[2]?.trim() === 'Kredit' &&
        r0[3]?.trim() === 'Pengeluaran 1'
      ) {
        return null;
      }
    }

    return rows;
  } catch (err) {
    console.warn(`Public fallback fetch failed for ${sheetName}:`, err);
    return null;
  }
}

// Fetch all transactions from spreadsheet
export async function fetchTransactions(spreadsheetId: string, accessToken: string): Promise<Transaction[]> {
  const range = "Sheet1!A1:H5000"; // Reading up to 5000 records
  const rows = await fetchSheetRowsWithFallback(spreadsheetId, "Sheet1", range, accessToken);

  if (!rows) {
    throw new Error(`Gagal mengambil data dari Google Sheets. Silakan periksa koneksi internet.`);
  }
  
  if (rows.length > 0 && accessToken && !accessToken.endsWith('-local-token')) {
    // Perform self-healing check for headers asynchronously so it doesn't block fetching
    const currentHeaders = rows[0];
    ensureCorrectHeaders(spreadsheetId, currentHeaders, accessToken).catch(err => {
      console.error("Gagal menyelaraskan header spreadsheet:", err);
    });
  }
  
  if (rows.length <= 1) {
    return []; // Only header or empty sheet
  }

  const transactions: Transaction[] = [];
  
  // Skip row 0 (headers)
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row || row.length === 0) continue;

    const rawTanggal = row[0] || "";
    // If the date column is blank or matches header, skip
    if (!rawTanggal || String(rawTanggal).trim().toLowerCase() === "tanggal") continue;

    const tanggal = normalizeDateString(rawTanggal) || String(rawTanggal).trim();
    const debit = parseSheetNumber(row[1]);
    const kredit = parseSheetNumber(row[2]);
    const jenisPengeluaran = (row[3] || "").trim() || "Lain-lain";
    const kredit2 = parseSheetNumber(row[4]);
    const rawCol5 = (row[5] || "").trim();
    const rawCol6 = (row[6] || "").trim();
    // In Sheet1, Header F is "Keterangan" and Header G is "Keterangan Detail".
    // If Column G is empty, Column F is the Keterangan (note) and the category is Column D (Pengeluaran 1).
    const jenisPengeluaran2 = rawCol6 ? (rawCol5 || "-") : "-";
    const keterangan = rawCol6 ? rawCol6 : rawCol5;
    const operasionalDanManajemen = (row[7] || "").trim() || "-";

    // Skip completely empty rows where debit, kredit, and kredit2 are all 0 and no category/note is present
    if (debit === 0 && kredit === 0 && kredit2 === 0 && jenisPengeluaran === "Lain-lain" && !keterangan) {
      continue;
    }

    transactions.push({
      id: String(i + 1), // Store row index (1-indexed, e.g. row 2 has id "2")
      tanggal,
      debit,
      kredit,
      kredit2,
      jenisPengeluaran,
      jenisPengeluaran2,
      keterangan,
      operasionalDanManajemen
    });
  }

  // Merge cross-device cloud delta (transactions added/edited/deleted via password login)
  let finalTransactions = transactions;
  try {
    const txDelta = await loadCloudSlot<{
      added?: Transaction[];
      edited?: Record<string, Omit<Transaction, 'id'>>;
      deletedIds?: string[];
    }>('tx_delta');
    if (txDelta) {
      const deletedSet = new Set(txDelta.deletedIds || []);
      finalTransactions = finalTransactions
        .filter(t => !deletedSet.has(t.id))
        .map(t => (txDelta.edited && txDelta.edited[t.id] ? { ...txDelta.edited[t.id], id: t.id } : t));

      if (Array.isArray(txDelta.added)) {
        txDelta.added.forEach(addTx => {
          if (!addTx || deletedSet.has(addTx.id)) return;
          const alreadyInSheet = finalTransactions.some(
            t =>
              t.id === addTx.id ||
              (t.tanggal === addTx.tanggal &&
                t.debit === addTx.debit &&
                t.kredit === addTx.kredit &&
                t.keterangan === addTx.keterangan)
          );
          if (!alreadyInSheet) {
            finalTransactions.push(
              txDelta.edited && txDelta.edited[addTx.id]
                ? { ...txDelta.edited[addTx.id], id: addTx.id }
                : addTx
            );
          }
        });
      }
    }
  } catch {
    // ignore delta error
  }

  // Sort: newest date first
  return finalTransactions.sort((a, b) => parseDateString(b.tanggal).getTime() - parseDateString(a.tanggal).getTime());
}

// Add a single transaction
export async function addTransaction(spreadsheetId: string, transaction: Omit<Transaction, 'id'>, accessToken: string): Promise<void> {
  const hasValidOAuth = Boolean(accessToken && !accessToken.endsWith('-local-token'));
  if (hasValidOAuth) {
    try {
      const row = [
        transaction.tanggal,
        String(transaction.debit),
        String(transaction.kredit),
        transaction.jenisPengeluaran,
        String(transaction.kredit2 || 0),
        transaction.jenisPengeluaran2 || "-",
        transaction.keterangan,
        transaction.operasionalDanManajemen || "-"
      ];
      await appendRows(spreadsheetId, "Sheet1!A:H", [row], accessToken);
      return;
    } catch {
      // fall through to cloud delta
    }
  }

  const currentDelta = (await loadCloudSlot<any>('tx_delta')) || { added: [], edited: {}, deletedIds: [] };
  const newTx: Transaction = { ...transaction, id: `cloud-tx-${Date.now()}` };
  currentDelta.added = [newTx, ...(currentDelta.added || [])];
  await saveCloudSlot('tx_delta', currentDelta);
}

// Edit a transaction by updating its specific row
export async function updateTransaction(
  spreadsheetId: string, 
  id: string, // Represents the spreadsheet row number (e.g., "5")
  transaction: Omit<Transaction, 'id'>, 
  accessToken: string
): Promise<void> {
  const hasValidOAuth = Boolean(accessToken && !accessToken.endsWith('-local-token') && !id.startsWith('cloud-tx-'));
  if (hasValidOAuth) {
    try {
      const range = `Sheet1!A${id}:H${id}`;
      const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(range)}?valueInputOption=USER_ENTERED`;
      
      const row = [
        transaction.tanggal,
        String(transaction.debit),
        String(transaction.kredit),
        transaction.jenisPengeluaran,
        String(transaction.kredit2 || 0),
        transaction.jenisPengeluaran2 || "-",
        transaction.keterangan,
        transaction.operasionalDanManajemen || "-"
      ];

      const res = await fetch(url, {
        method: 'PUT',
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          values: [row]
        })
      });

      if (res.ok) return;
    } catch {
      // fall through to cloud delta
    }
  }

  const currentDelta = (await loadCloudSlot<any>('tx_delta')) || { added: [], edited: {}, deletedIds: [] };
  currentDelta.edited = currentDelta.edited || {};
  currentDelta.edited[id] = transaction;
  await saveCloudSlot('tx_delta', currentDelta);
}

// Delete a transaction by deleting the sheet row dimension
export async function deleteTransaction(spreadsheetId: string, id: string, accessToken: string): Promise<void> {
  const hasValidOAuth = Boolean(accessToken && !accessToken.endsWith('-local-token') && !id.startsWith('cloud-tx-'));
  if (hasValidOAuth) {
    try {
      const rowIndex = parseInt(id) - 1; // 0-indexed index for sheet row deletion
      if (!isNaN(rowIndex) && rowIndex >= 1) {
        const sheetId = await getSheetId(spreadsheetId, accessToken);
        const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`;

        const res = await fetch(url, {
          method: 'POST',
          headers: {
            'Authorization': `Bearer ${accessToken}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({
            requests: [
              {
                deleteDimension: {
                  range: {
                    sheetId: sheetId,
                    dimension: "ROWS",
                    startIndex: rowIndex,
                    endIndex: rowIndex + 1
                  }
                }
              }
            ]
          })
        });

        if (res.ok) return;
      }
    } catch {
      // fall through to cloud delta
    }
  }

  const currentDelta = (await loadCloudSlot<any>('tx_delta')) || { added: [], edited: {}, deletedIds: [] };
  currentDelta.deletedIds = Array.from(new Set([...(currentDelta.deletedIds || []), id]));
  await saveCloudSlot('tx_delta', currentDelta);
}

// Fetch all categories from the 'Kategori' sheet
export async function fetchCategories(spreadsheetId: string, accessToken: string): Promise<string[] | null> {
  try {
    const rows = await fetchSheetRowsWithFallback(spreadsheetId, "Kategori", "Kategori!A1:A200", accessToken);
    if (!rows) {
      if (accessToken && !accessToken.endsWith('-local-token')) {
        // Worksheet 'Kategori' doesn't exist, we will create it!
        await createKategoriSheet(spreadsheetId, accessToken);
        const defaults = [
          "Makanan & Minuman",
          "Transportasi",
          "Kebutuhan Rumah",
          "Kesehatan",
          "Hiburan & Rekreasi",
          "Pendidikan",
          "Pekerjaan & Gaji",
          "Investasi",
          "Utilitas & Tagihan",
          "Lain-lain"
        ];
        await saveCategoriesToSheet(spreadsheetId, defaults, accessToken);
        return defaults;
      }
      return null;
    }

    const categories = rows
      .map(r => r[0])
      .filter(cat => cat && cat.trim() !== "");
    
    return categories.length > 0 ? categories : null;
  } catch (error) {
    console.error("Error fetching categories from sheet:", error);
    return null;
  }
}

// Clear and save the entire categories list to 'Kategori' sheet
export async function saveCategoriesToSheet(spreadsheetId: string, categories: string[], accessToken: string): Promise<void> {
  try {
    // First, clear Kategori!A1:A200 to remove old entries
    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/Kategori!A1:A200:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    // Then write the new categories
    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/Kategori!A1:A${categories.length}?valueInputOption=USER_ENTERED`;
    const values = categories.map(cat => [cat]);
    
    const res = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values })
    });

    if (!res.ok) {
      const err = await res.text();
      throw new Error(`Gagal menyimpan kategori ke spreadsheet: ${err}`);
    }
  } catch (error) {
    console.error("Error saving categories to sheet:", error);
    throw error;
  }
}

// Create the 'Kategori' worksheet/tab in the spreadsheet
async function createKategoriSheet(spreadsheetId: string, accessToken: string): Promise<void> {
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`;
  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${accessToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      requests: [
        {
          addSheet: {
            properties: {
              title: "Kategori"
            }
          }
        }
      ]
    })
  });

  if (!res.ok) {
    const err = await res.text();
    throw new Error(`Gagal membuat tab Kategori di spreadsheet: ${err}`);
  }
}

// Ensure columns on Sheet1 match the web application exactly (self-healing headers)
export async function ensureCorrectHeaders(
  spreadsheetId: string,
  currentHeaders: string[],
  accessToken: string
): Promise<void> {
  const expected = ["Tanggal", "Debit", "Kredit", "Pengeluaran 1", "Jumlah Keterangan", "Keterangan", "Keterangan Detail", "Klasifikasi"];
  
  let matches = true;
  if (!currentHeaders || currentHeaders.length < expected.length) {
    matches = false;
  } else {
    for (let i = 0; i < expected.length; i++) {
      if ((currentHeaders[i] || '').trim() !== expected[i]) {
        matches = false;
        break;
      }
    }
  }

  if (!matches) {
    console.log("Menyelaraskan header spreadsheet dengan aplikasi web...");
    const range = "Sheet1!A1:H1";
    const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(range)}?valueInputOption=USER_ENTERED`;
    
    const res = await fetch(url, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        values: [expected]
      })
    });

    if (!res.ok) {
      const err = await res.text();
      console.error("Gagal menyelaraskan header spreadsheet:", err);
    }
  }
}

// Ensure a specific sheet/tab exists in the spreadsheet
export async function createCustomSheetTab(spreadsheetId: string, title: string, accessToken: string): Promise<void> {
  try {
    const url = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}:batchUpdate`;
    const res = await fetch(url, {
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        requests: [
          {
            addSheet: {
              properties: {
                title: title
              }
            }
          }
        ]
      })
    });

    if (!res.ok) {
      const text = await res.text();
      if (!text.includes('already exists')) {
        console.warn(`Tab ${title} may already exist or error:`, text);
      }
    }
  } catch (err) {
    console.warn(`Could not create sheet tab "${title}":`, err);
  }
}

// --- MENU CATALOG SYNC ---
const readStoredMenuTombstones = (): { deletedIds: string[]; deletedNames: string[] } => {
  if (typeof window === 'undefined') return { deletedIds: [], deletedNames: [] };
  try {
    const rawIds = localStorage.getItem('aruskas_cogs_deleted_menu_ids');
    const rawNames = localStorage.getItem('aruskas_cogs_deleted_menu_names');
    const parsedIds = rawIds ? JSON.parse(rawIds) : [];
    const parsedNames = rawNames ? JSON.parse(rawNames) : [];
    return {
      deletedIds: Array.isArray(parsedIds) ? parsedIds.filter((x): x is string => typeof x === 'string' && x.length > 0) : [],
      deletedNames: Array.isArray(parsedNames) ? parsedNames.filter((x): x is string => typeof x === 'string' && x.length > 0) : [],
    };
  } catch {
    return { deletedIds: [], deletedNames: [] };
  }
};

export async function fetchMenuCatalogFromSheet(spreadsheetId: string, accessToken: string): Promise<any[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: any[]; deletedIds?: string[]; deletedNames?: string[]; updatedAt?: number }>('menu_catalog'),
      fetchSheetRowsWithFallback(spreadsheetId, "Catalog Menu", "'Catalog Menu'!A1:G2000", accessToken)
    ]);

    const items: any[] = [];
    if (rows && rows.length > 1) {
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        if (!row || !row[0]) continue;
        
        let recipe: any[] = [];
        if (row[6]) {
          try { recipe = JSON.parse(row[6]); } catch (e) { /* ignore */ }
        }

        items.push({
          id: row[0],
          nama: row[1] || 'Menu',
          kategori: row[2] || 'Minuman',
          hargaJual: parseSheetNumber(row[3]),
          hpp: parseSheetNumber(row[4]),
          defaultJatah: parseSheetNumber(row[5]),
          recipe
        });
      }
    }

    const remoteDeletedIds = new Set<string>(Array.isArray(cloudSlot?.deletedIds) ? cloudSlot!.deletedIds! : []);
    const remoteDeletedNames = new Set<string>(
      (Array.isArray(cloudSlot?.deletedNames) ? cloudSlot!.deletedNames! : []).map(n => n.trim().toLowerCase())
    );

    if (cloudSlot?.items && Array.isArray(cloudSlot.items)) {
      const hasTimestamp = Number(cloudSlot.updatedAt || 0) > 0;
      const isDefault8 = cloudSlot.items.length <= 8 && cloudSlot.items.some((m: any) => m.id === 'm-1') && remoteDeletedIds.size === 0;
      if ((cloudSlot.items.length > 0 || (hasTimestamp && remoteDeletedIds.size > 0)) && (!isDefault8 || items.length === 0)) {
        return cloudSlot.items;
      }
    }

    const filteredSheetItems = items.filter(
      it => !remoteDeletedIds.has(it.id) && !remoteDeletedNames.has(String(it.nama || '').trim().toLowerCase())
    );
    return filteredSheetItems.length > 0 ? filteredSheetItems : null;
  } catch (error) {
    console.error("Error fetching menu catalog from sheet:", error);
    return null;
  }
}

export async function saveMenuCatalogToSheet(
  spreadsheetId: string,
  menuItems: any[],
  accessToken: string,
  deletedIds?: string[],
  deletedNames?: string[]
): Promise<void> {
  try {
    const stored = readStoredMenuTombstones();
    const mergedDeletedIds = Array.from(new Set([...(deletedIds || []), ...stored.deletedIds]));
    const mergedDeletedNames = Array.from(new Set([...(deletedNames || []), ...stored.deletedNames]));

    await saveCloudSlot('menu_catalog', {
      items: menuItems,
      deletedIds: mergedDeletedIds,
      deletedNames: mergedDeletedNames,
      updatedAt: Date.now()
    });
    if (!spreadsheetId || !accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, "Catalog Menu", accessToken);

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Catalog Menu'!A1:G2000:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const headers = ["ID", "Nama Menu", "Kategori", "Harga Jual", "HPP", "Jatah Barista Default", "Recipe JSON"];
    const rows = [
      headers,
      ...menuItems.map(m => [
        m.id,
        m.nama,
        m.kategori,
        String(m.hargaJual),
        String(m.hpp),
        String(m.defaultJatah || 0),
        JSON.stringify(m.recipe || [])
      ])
    ];

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Catalog Menu'!A1:G${rows.length}?valueInputOption=USER_ENTERED`;
    const writeRes = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });
    if (!writeRes.ok) {
      console.warn('Warning saving menu catalog to sheet:', await writeRes.text());
    }
  } catch (error) {
    console.error("Error saving menu catalog to sheet:", error);
  }
}

// Helper to normalize date strings to standard YYYY-MM-DD
export function normalizeDateString(raw: any): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim();
  if (!str || str.startsWith('#')) return '';

  // 1. Check YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD
  const ymdMatch = str.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (ymdMatch) {
    const y = ymdMatch[1];
    const m = ymdMatch[2].padStart(2, '0');
    const d = ymdMatch[3].padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  // 2. Check DD/MM/YYYY or D/M/YYYY or DD-MM-YYYY or DD.MM.YYYY
  const dmyMatch = str.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (dmyMatch) {
    const d = dmyMatch[1].padStart(2, '0');
    const m = dmyMatch[2].padStart(2, '0');
    const y = dmyMatch[3];
    return `${y}-${m}-${d}`;
  }

  // 3. Check DD/MM/YY or D/M/YY
  const dmyShortMatch = str.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2})$/);
  if (dmyShortMatch) {
    const d = dmyShortMatch[1].padStart(2, '0');
    const m = dmyShortMatch[2].padStart(2, '0');
    const yearNum = parseInt(dmyShortMatch[3], 10);
    const y = yearNum < 50 ? `20${dmyShortMatch[3].padStart(2, '0')}` : `19${dmyShortMatch[3].padStart(2, '0')}`;
    return `${y}-${m}-${d}`;
  }

  // 4. Handle Excel/Google Sheet numeric serial date (e.g., 46200 for year 2026)
  if (/^\d{5}$/.test(str)) {
    const serial = parseInt(str, 10);
    const utcDays = serial - 25569;
    const dateObj = new Date(utcDays * 86400 * 1000);
    if (!isNaN(dateObj.getTime())) {
      const y = dateObj.getUTCFullYear();
      const m = String(dateObj.getUTCMonth() + 1).padStart(2, '0');
      const d = String(dateObj.getUTCDate()).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }
  }

  // 5. Try standard JS date parsing
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  return str;
}

// Helper to robustly parse numerical values from Google Sheets cells
function parseSheetNumber(val: any): number {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (!val || typeof val !== 'string') return 0;
  const str = val.trim();
  if (!str || str.startsWith('#')) return 0; // Ignore #REF!, #N/A, #VALUE! error cells

  // If string contains ID prefix like "ds-", "m-", "ing-", "in-", or starts with non-numeric text, return 0
  if (/^[a-zA-Z]+-/.test(str)) return 0;

  if (/^-?\d+(\.\d+)?$/.test(str)) {
    const num = parseFloat(str);
    return isNaN(num) ? 0 : num;
  }

  // Remove currency prefix like Rp, IDR
  const withoutCurrency = str.replace(/^(rp|idr)\.?\s*/i, '');
  if (/^[a-zA-Z]/.test(withoutCurrency)) return 0;

  const cleaned = withoutCurrency.replace(/[^0-9.,-]/g, '');
  if (!cleaned) return 0;

  if (cleaned.includes(',') && !cleaned.includes('.')) {
    const parts = cleaned.split(',');
    if (parts[1] && parts[1].length === 3) {
      return parseFloat(cleaned.replace(/,/g, ''));
    }
    return parseFloat(cleaned.replace(',', '.'));
  }
  if (cleaned.includes('.') && !cleaned.includes(',')) {
    const parts = cleaned.split('.');
    if (parts[1] && parts[1].length === 3 && parts[0].length <= 3) {
      return parseFloat(cleaned.replace(/\./g, ''));
    }
    return parseFloat(cleaned);
  }
  if (cleaned.includes('.') && cleaned.includes(',')) {
    return parseFloat(cleaned.replace(/\./g, '').replace(',', '.'));
  }

  const res = parseFloat(cleaned);
  return isNaN(res) ? 0 : res;
}

// --- DAILY SALES SYNC ---
export async function fetchDailySalesFromSheet(
  spreadsheetId: string, 
  accessToken: string,
  menuCatalog?: any[]
): Promise<any[] | null> {
  try {
    // Read saved Jatah Barista & Notes fallback from dedicated 'JATAH HARIAN', 'Jatah Barista', 'Input Jatah Barista', and 'Penjualan Harian' tabs
    const jatahFallbackMap: Record<string, { menuSales?: any[]; notes?: string }> = {};

    // 1. Try reading from dedicated tab 'JATAH HARIAN' (Form log absensi jatah per staf)
    try {
      const jhTab = "JATAH HARIAN";
      const jhRows = await fetchSheetRowsWithFallback(spreadsheetId, jhTab, `'${jhTab}'!A1:I2000`, accessToken);
      if (jhRows && jhRows.length > 1) {
        const headerRow = jhRows[0] || [];
        let dateIdx = -1;
        let namaIdx = -1;
        let ambilIdx = -1;
        let jatahMenuIdx = -1;
        let jmlIdx = -1;
        let ketIdx = -1;

        headerRow.forEach((h: string, idx: number) => {
          const hl = (h || '').toLowerCase().trim();
          if (hl.includes('tanggal') || hl.includes('date') || hl === 'tgl') dateIdx = idx;
          else if (hl.includes('nama') || hl.includes('barista')) namaIdx = idx;
          else if (hl.includes('ambil')) ambilIdx = idx;
          else if (hl === 'jatah' || hl.includes('menu')) jatahMenuIdx = idx;
          else if (hl.includes('jumlah') || hl.includes('porsi') || hl.includes('qty')) jmlIdx = idx;
          else if (hl.includes('keterangan') || hl.includes('catatan') || hl.includes('note')) ketIdx = idx;
        });

        if (dateIdx < 0) dateIdx = 2;
        if (namaIdx < 0) namaIdx = 3;
        if (ambilIdx < 0) ambilIdx = 5;
        if (jatahMenuIdx < 0) jatahMenuIdx = 6;
        if (jmlIdx < 0) jmlIdx = 7;
        if (ketIdx < 0) ketIdx = 8;

        const jatahByDateMenus: Record<string, { menuCount: Record<string, number>; notes: string[] }> = {};

        for (let i = 1; i < jhRows.length; i++) {
          const r = jhRows[i];
          if (!r) continue;
          const rawDate = (r[dateIdx] || '').trim();
          if (!rawDate) continue;
          const normDate = normalizeDateString(rawDate) || rawDate;

          const isAmbil = String(r[ambilIdx] || '').trim().toLowerCase();
          if (isAmbil === 'false' || isAmbil === 'tidak' || isAmbil === '0') continue;

          const menuRaw = (r[jatahMenuIdx] || '').trim();
          if (!menuRaw) continue;

          const qty = Number(r[jmlIdx]) || 1;
          const namaStaf = (r[namaIdx] || '').trim();
          const ket = (r[ketIdx] || '').trim();

          if (!jatahByDateMenus[normDate]) {
            jatahByDateMenus[normDate] = { menuCount: {}, notes: [] };
          }
          if (namaStaf) {
            const noteEntry = `${namaStaf}: ${menuRaw}${qty > 1 ? ` (x${qty})` : ''}${ket ? ` - ${ket}` : ''}`;
            jatahByDateMenus[normDate].notes.push(noteEntry);
          }

          const menuParts = menuRaw.split(',').map((s: string) => s.trim()).filter(Boolean);
          if (menuParts.length > 0) {
            const perItemQty = Math.max(1, Math.round(qty / menuParts.length));
            menuParts.forEach((mName: string) => {
              const cleanMName = mName.toLowerCase();
              jatahByDateMenus[normDate].menuCount[cleanMName] = (jatahByDateMenus[normDate].menuCount[cleanMName] || 0) + perItemQty;
            });
          }
        }

        Object.entries(jatahByDateMenus).forEach(([normDate, data]) => {
          const existing = jatahFallbackMap[normDate] || { menuSales: [], notes: '' };
          const msList = existing.menuSales ? [...existing.menuSales] : [];

          Object.entries(data.menuCount).forEach(([mNameLower, count]) => {
            const foundIdx = msList.findIndex((item: any) =>
              (item.nama || '').trim().toLowerCase() === mNameLower ||
              (item.menuNama || '').trim().toLowerCase() === mNameLower
            );
            if (foundIdx >= 0) {
              msList[foundIdx] = {
                ...msList[foundIdx],
                jatah: (Number(msList[foundIdx].jatah) || 0) + count
              };
            } else {
              msList.push({
                nama: mNameLower,
                terjual: 0,
                jatah: count
              });
            }
          });

          const combinedNotes = [existing.notes, data.notes.slice(0, 5).join('; ')].filter(Boolean).join(' | ');
          jatahFallbackMap[normDate] = {
            menuSales: msList,
            notes: combinedNotes
          };
        });
      }
    } catch (err) {
      console.warn("Could not parse dedicated tab 'JATAH HARIAN':", err);
    }

    // 2. Try reading from dedicated tabs 'Jatah Barista' & 'Input Jatah Barista'
    const jatahTabs = ["Jatah Barista", "Input Jatah Barista"];
    for (const jTab of jatahTabs) {
      try {
        const rangeJatah = `'${jTab}'!A1:ZZ1000`;
        const jRows = await fetchSheetRowsWithFallback(spreadsheetId, jTab, rangeJatah, accessToken);
        if (jRows && jRows.length > 1) {
          const headerRow = jRows[0] || [];
          let dateColIdx = 1;
          let notesColIdx = 3;
          let jsonColIdx = -1;

          for (let c = 0; c < headerRow.length; c++) {
            const h = (headerRow[c] || '').toLowerCase();
            if (h.includes('tanggal') || h.includes('date') || h === 'tgl') dateColIdx = c;
            if (h.includes('catatan') || h.includes('note')) notesColIdx = c;
            if (h.includes('json') || h.includes('detail')) jsonColIdx = c;
          }

          for (let i = 1; i < jRows.length; i++) {
            const r = jRows[i];
            if (r && r[dateColIdx]) {
              const rawTgl = r[dateColIdx].trim();
              const normTgl = normalizeDateString(rawTgl) || rawTgl;
              let ms: any[] = [];
              
              const jsonCell = jsonColIdx >= 0 ? r[jsonColIdx] : (r[4] || r[r.length - 2] || r[r.length - 1]);
              if (jsonCell) {
                try { ms = JSON.parse(jsonCell); } catch (e) { /* ignore */ }
              }

              if (!jatahFallbackMap[normTgl] || (ms && ms.length > 0)) {
                jatahFallbackMap[normTgl] = {
                  menuSales: ms,
                  notes: r[notesColIdx] || jatahFallbackMap[normTgl]?.notes || ''
                };
                if (rawTgl !== normTgl) {
                  jatahFallbackMap[rawTgl] = jatahFallbackMap[normTgl];
                }
              }
            }
          }
        }
      } catch (e) {
        console.warn(`Could not fetch from ${jTab}:`, e);
      }
    }

    // 2. Read saved fallback from 'Penjualan Harian' tab as secondary fallback
    try {
      const fallbackRange = "'Penjualan Harian'!A1:G1000";
      const fbRows = await fetchSheetRowsWithFallback(spreadsheetId, "Penjualan Harian", fallbackRange, accessToken);
      if (fbRows && fbRows.length > 1) {
        for (let i = 1; i < fbRows.length; i++) {
          const r = fbRows[i];
          if (r && r[1]) {
            const rawTgl = r[1].trim();
            const normTgl = normalizeDateString(rawTgl) || rawTgl;
            let ms: any[] = [];
            if (r[6]) {
              try { ms = JSON.parse(r[6]); } catch (e) { /* ignore */ }
            }
            if (!jatahFallbackMap[normTgl]) {
              jatahFallbackMap[normTgl] = {
                menuSales: ms,
                notes: r[5] || ''
              };
              if (rawTgl !== normTgl) {
                jatahFallbackMap[rawTgl] = jatahFallbackMap[normTgl];
              }
            }
          }
        }
      }
    } catch (e) {
      console.warn("Could not fetch jatah fallback from Penjualan Harian:", e);
    }

    // 3. Try fetching candidate tabs or auto-detect tabs from spreadsheet metadata
    const candidateTabs = ["Harian Penjualan Menu", "Laporan Harian Penjualan", "Penjualan Harian"];
    let sheetTitles: string[] = candidateTabs;

    if (accessToken && !accessToken.endsWith('-local-token')) {
      try {
        const metaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties.title`;
        const metaRes = await fetch(metaUrl, {
          headers: { Authorization: `Bearer ${accessToken}` }
        });
        if (metaRes.ok) {
          const metaData = await metaRes.json();
          const titlesFromSheet: string[] = (metaData.sheets || []).map((s: any) => s.properties?.title).filter(Boolean);
          if (titlesFromSheet.length > 0) {
            const combined = new Set<string>();
            candidateTabs.forEach(t => {
              const foundReal = titlesFromSheet.find(real => real.trim().toLowerCase() === t.toLowerCase());
              if (foundReal) combined.add(foundReal);
            });
            titlesFromSheet.forEach(t => combined.add(t));
            sheetTitles = Array.from(combined);
          }
        }
      } catch (e) {
        console.warn("Could not fetch spreadsheet metadata titles:", e);
      }
    }
    
    for (const tabName of sheetTitles) {
      const range = `'${tabName}'!A1:ZZ1000`;
      const rows = await fetchSheetRowsWithFallback(spreadsheetId, tabName, range, accessToken);
      if (!rows || rows.length <= 1) continue;

      // Find header row (row containing 'Tanggal', 'Date', or 'Tgl')
      let headerRowIdx = -1;
      for (let r = 0; r < Math.min(rows.length, 10); r++) {
        const rowCells = rows[r] || [];
        const hasDateHeader = rowCells.some(cell => {
          const cStr = String(cell || '').trim().toLowerCase();
          return cStr === 'tanggal' || cStr === 'date' || cStr === 'tgl' || cStr.includes('tanggal');
        });
        if (hasDateHeader) {
          headerRowIdx = r;
          break;
        }
      }

      if (headerRowIdx === -1) {
        headerRowIdx = 0;
      }

      const headerRow = rows[headerRowIdx] || [];
      let dateColIdx = 0;
      for (let i = 0; i < headerRow.length; i++) {
        const h = (headerRow[i] || '').trim().toLowerCase();
        if (h.includes('tanggal') || h.includes('date') || h === 'tgl') {
          dateColIdx = i;
          break;
        }
      }

      // Map out all sales columns and jatah columns in headerRow
      const salesColMap: Record<number, string> = {};
      const jatahColMap: Record<number, string> = {};

      for (let c = 0; c < headerRow.length; c++) {
        if (c === dateColIdx) continue;
        const rawHeader = (headerRow[c] || '').trim();
        const hLower = rawHeader.toLowerCase();

        if (!rawHeader || rawHeader.startsWith('#')) continue;
        if (hLower.includes('total') || hLower.includes('catatan') || hLower.includes('note') || hLower.includes('waktu') || hLower.includes('id') || hLower.includes('json') || hLower.includes('tanggal')) {
          continue;
        }

        if (hLower.startsWith('jatah') || hLower.includes('jatah -') || hLower.includes('jatah barista')) {
          const targetName = rawHeader
            .replace(/^jatah\s*-\s*/i, '')
            .replace(/^jatah\s*barista\s*/i, '')
            .replace(/^jatah\s*/i, '')
            .trim();
          if (targetName) {
            jatahColMap[c] = targetName.toLowerCase();
          }
        } else {
          salesColMap[c] = rawHeader;
        }
      }

      // Master Menu List: Combine provided menuCatalog with any new menu columns found in Sheet
      const masterMenuList: any[] = [];
      const seenNames = new Set<string>();

      if (menuCatalog && menuCatalog.length > 0) {
        menuCatalog.forEach(m => {
          const nLower = (m.nama || '').trim().toLowerCase();
          const aliasLowers = Array.isArray(m.aliases)
            ? m.aliases.map((a: string) => String(a || '').trim().toLowerCase()).filter(Boolean)
            : [];
          aliasLowers.forEach((a: string) => seenNames.add(a));
          if (nLower && !seenNames.has(nLower)) {
            seenNames.add(nLower);
            masterMenuList.push({
              id: m.id,
              nama: m.nama,
              aliases: aliasLowers,
              kategori: m.kategori || 'Minuman',
              hargaJual: m.hargaJual || 0,
              hpp: m.hpp || 0,
              defaultJatah: m.defaultJatah || 0
            });
          }
        });
      }

      Object.values(salesColMap).forEach(hName => {
        const nLower = hName.trim().toLowerCase();
        if (nLower && !seenNames.has(nLower)) {
          seenNames.add(nLower);
          masterMenuList.push({
            id: `menu-${nLower.replace(/[^a-z0-9]/g, '-')}`,
            nama: hName,
            kategori: 'Minuman',
            hargaJual: 0,
            hpp: 0,
            defaultJatah: 0
          });
        }
      });

      const records: any[] = [];

      for (let r = headerRowIdx + 1; r < rows.length; r++) {
        const row = rows[r];
        if (!row || !row[dateColIdx]) continue;
        const rawTgl = String(row[dateColIdx]).trim();
        if (!rawTgl || rawTgl.startsWith('#') || rawTgl.toLowerCase().includes('tanggal') || rawTgl.toLowerCase().includes('date')) continue;

        const normalizedTgl = normalizeDateString(rawTgl) || rawTgl;
        if (!normalizedTgl) continue;

        const fallbackInfo = jatahFallbackMap[normalizedTgl] || jatahFallbackMap[rawTgl];
        const menuSalesList: any[] = [];

        masterMenuList.forEach(m => {
          const mNameLower = m.nama.trim().toLowerCase();
          const mAliasSet = new Set<string>([mNameLower, ...(Array.isArray(m.aliases) ? m.aliases : [])]);
          let terjual = 0;
          let jatah = m.defaultJatah || 0;

          // Sum sales from matching columns in salesColMap
          Object.entries(salesColMap).forEach(([colIdxStr, colMenuName]) => {
            if (mAliasSet.has(colMenuName.trim().toLowerCase())) {
              const colIdx = Number(colIdxStr);
              terjual += parseSheetNumber(row[colIdx]);
            }
          });

          // Jatah fallback from saved tab
          if (fallbackInfo?.menuSales) {
            const fbItem = fallbackInfo.menuSales.find((s: any) =>
              s.menuId === m.id || (s.nama && mAliasSet.has(s.nama.trim().toLowerCase()))
            );
            if (fbItem && typeof fbItem.jatah === 'number') {
              jatah = fbItem.jatah;
            }
          }

          // Jatah column in sheet row override if present
          Object.entries(jatahColMap).forEach(([colIdxStr, targetName]) => {
            if (mAliasSet.has(targetName)) {
              const colIdx = Number(colIdxStr);
              const rawVal = row[colIdx];
              if (rawVal !== undefined && rawVal !== null && String(rawVal).trim() !== '') {
                jatah = parseSheetNumber(rawVal);
              }
            }
          });

          menuSalesList.push({
            menuId: m.id,
            nama: m.nama,
            kategori: m.kategori || 'Minuman',
            hargaJual: m.hargaJual || 0,
            hpp: m.hpp || 0,
            terjual,
            jatah
          });
        });

        const totCups = menuSalesList.reduce((s, ms) => s + ms.terjual, 0);
        const totOmset = menuSalesList.reduce((s, ms) => {
          const m = masterMenuList.find(item => item.id === ms.menuId);
          return s + (ms.terjual * (m?.hargaJual || 0));
        }, 0);
        const totHpp = menuSalesList.reduce((s, ms) => {
          const m = masterMenuList.find(item => item.id === ms.menuId);
          return s + ((ms.terjual + ms.jatah) * (m?.hpp || 0));
        }, 0);

        let notes = fallbackInfo?.notes || '';
        const notesIdx = headerRow.findIndex(h => (h || '').toLowerCase().includes('catatan') || (h || '').toLowerCase().includes('note'));
        if (notesIdx >= 0 && row[notesIdx]) {
          notes = row[notesIdx];
        }

        records.push({
          id: `ds-${normalizedTgl}`,
          tanggal: normalizedTgl,
          cups: Math.max(0, totCups),
          omset: Math.max(0, totOmset),
          hppTotal: Math.max(0, totHpp),
          notes,
          menuSales: menuSalesList
        });
      }

      if (records.length > 0) {
        try {
          const cloudSales = await pullDailySalesFromCloud();
          if (cloudSales?.recordsByDate && Object.keys(cloudSales.recordsByDate).length > 0) {
            const byDate = new Map<string, any>();
            records.forEach(r => {
              const calcC = (r.menuSales || []).reduce((s: number, ms: any) => s + (Number(ms.terjual) || 0), 0);
              const cVal = calcC > 0 ? calcC : (r.cups > 0 && r.cups < 50000 ? r.cups : 0);
              byDate.set(normalizeDateString(r.tanggal) || r.tanggal, { ...r, cups: cVal });
            });
            Object.entries(cloudSales.recordsByDate).forEach(([tgl, cRec]: [string, any]) => {
              const normTgl = normalizeDateString(tgl) || tgl;
              if (cRec && normTgl) {
                const existing = byDate.get(normTgl);
                const calcC = (cRec.menuSales || existing?.menuSales || []).reduce((s: number, ms: any) => s + (Number(ms.terjual) || 0), 0);
                const cVal = calcC > 0 ? calcC : (cRec.cups > 0 && cRec.cups < 50000 ? cRec.cups : (existing?.cups || 0));
                byDate.set(normTgl, { ...existing, ...cRec, tanggal: normTgl, cups: cVal });
              }
            });
            return Array.from(byDate.values()).sort((a, b) => (a.tanggal || '').localeCompare(b.tanggal || ''));
          }
        } catch {}
        return records;
      }
    }

    // Fallback: If 'Harian Penjualan Menu' is not available, try 'Penjualan Harian' tab
    const fallbackRange = "'Penjualan Harian'!A1:G1000";
    const fallbackRows = await fetchSheetRowsWithFallback(spreadsheetId, "Penjualan Harian", fallbackRange, accessToken);
    if (fallbackRows && fallbackRows.length > 1) {
      const records: any[] = [];
      for (let i = 1; i < fallbackRows.length; i++) {
        const row = fallbackRows[i];
        if (!row || !row[0] || !row[1]) continue;

        let menuSales: any[] = [];
        if (row[6]) {
          try { menuSales = JSON.parse(row[6]); } catch (e) { /* ignore */ }
        }

        const rawCups = parseSheetNumber(row[2]);
        const calcCups = menuSales.reduce((s, ms) => s + (Number(ms.terjual) || 0), 0);
        const validCups = calcCups > 0 ? calcCups : (rawCups > 0 && rawCups < 50000 ? rawCups : 0);

        records.push({
          id: row[0] && String(row[0]).startsWith('ds-') ? row[0] : `ds-${row[1]}`,
          tanggal: row[1],
          cups: validCups,
          omset: Math.max(0, parseSheetNumber(row[3])),
          hppTotal: Math.max(0, parseSheetNumber(row[4])),
          notes: row[5] || '',
          menuSales
        });
      }
      if (records.length > 0) {
        try {
          const cloudSales = await pullDailySalesFromCloud();
          if (cloudSales?.recordsByDate && Object.keys(cloudSales.recordsByDate).length > 0) {
            const byDate = new Map<string, any>();
            records.forEach(r => {
              const calcC = (r.menuSales || []).reduce((s: number, ms: any) => s + (Number(ms.terjual) || 0), 0);
              const cVal = calcC > 0 ? calcC : (r.cups > 0 && r.cups < 50000 ? r.cups : 0);
              byDate.set(normalizeDateString(r.tanggal) || r.tanggal, { ...r, cups: cVal });
            });
            Object.entries(cloudSales.recordsByDate).forEach(([tgl, cRec]: [string, any]) => {
              const normTgl = normalizeDateString(tgl) || tgl;
              if (cRec && normTgl) {
                const existing = byDate.get(normTgl);
                const calcC = (cRec.menuSales || existing?.menuSales || []).reduce((s: number, ms: any) => s + (Number(ms.terjual) || 0), 0);
                const cVal = calcC > 0 ? calcC : (cRec.cups > 0 && cRec.cups < 50000 ? cRec.cups : (existing?.cups || 0));
                byDate.set(normTgl, { ...existing, ...cRec, tanggal: normTgl, cups: cVal });
              }
            });
            return Array.from(byDate.values()).sort((a, b) => (a.tanggal || '').localeCompare(b.tanggal || ''));
          }
        } catch {}
        return records;
      }
      return null;
    }

    try {
      const cloudSales = await pullDailySalesFromCloud();
      if (cloudSales?.recordsByDate && Object.keys(cloudSales.recordsByDate).length > 0) {
        return Object.values(cloudSales.recordsByDate);
      }
    } catch {}
    return null;
  } catch (error) {
    console.error("Error fetching daily sales from sheet:", error);
    return null;
  }
}

export async function saveDailySalesToSheet(
  spreadsheetId: string, 
  dailySales: any[], 
  accessToken: string,
  menuCatalog?: any[]
): Promise<void> {
  try {
    await pushDailySalesToCloud({ records: dailySales });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    const activeMenuList = (menuCatalog && menuCatalog.length > 0) ? menuCatalog : [];
    const menuJatahHeaders = activeMenuList.map(m => `Jatah - ${m.nama}`);
    const menuTerjualHeaders = activeMenuList.map(m => m.nama);

    // 1. Create and save to dedicated sheet tab 'Jatah Barista' & 'Input Jatah Barista'
    const jatahTabsToSave = ["Jatah Barista", "Input Jatah Barista"];

    for (const tabTitle of jatahTabsToSave) {
      await createCustomSheetTab(spreadsheetId, tabTitle, accessToken);

      const clearUrlJatah = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabTitle}'!A1:ZZ1000:clear`;
      await fetch(clearUrlJatah, {
        method: 'POST',
        headers: { Authorization: `Bearer ${accessToken}` }
      });

      const jatahHeaders = [
        "ID", 
        "Tanggal", 
        ...menuJatahHeaders, 
        "Total Jatah Barista (Porsi)", 
        "Catatan", 
        "Detail Jatah Menu JSON", 
        "Waktu Sync"
      ];

      const jatahRows = [
        jatahHeaders,
        ...dailySales.map(d => {
          const jatahCols = activeMenuList.map(m => {
            const ms = d.menuSales?.find((s: any) => s.menuId === m.id || s.nama === m.nama);
            return String(ms ? (ms.jatah ?? 0) : (m.defaultJatah ?? 0));
          });

          const totJatah = d.menuSales 
            ? d.menuSales.reduce((s: number, ms: any) => s + (ms.jatah || 0), 0)
            : 0;

          return [
            d.id,
            d.tanggal,
            ...jatahCols,
            String(totJatah),
            d.notes || '',
            JSON.stringify(d.menuSales || []),
            new Date().toISOString()
          ];
        })
      ];

      const writeUrlJatah = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabTitle}'!A1:ZZ${jatahRows.length}?valueInputOption=USER_ENTERED`;
      await fetch(writeUrlJatah, {
        method: 'PUT',
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({ values: jatahRows })
      });
    }

    // 2. Save full daily sales records to tab 'Penjualan Harian' for backward compatibility
    await createCustomSheetTab(spreadsheetId, "Penjualan Harian", accessToken);

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Penjualan Harian'!A1:G1000:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const headers = ["ID", "Tanggal", "Total Cups Terjual", "Total Omset", "Total HPP (Sales+Jatah)", "Catatan", "Menu Sales JSON"];
    const rows = [
      headers,
      ...dailySales.map(d => [
        d.id,
        d.tanggal,
        String(d.cups),
        String(d.omset),
        String(d.hppTotal),
        d.notes || '',
        JSON.stringify(d.menuSales || [])
      ])
    ];

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Penjualan Harian'!A1:G${rows.length}?valueInputOption=USER_ENTERED`;
    await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });

    // 3. Save directly to sheet tab 'Harian Penjualan Menu'
    await createCustomSheetTab(spreadsheetId, "Harian Penjualan Menu", accessToken);

    // Check if 'Harian Penjualan Menu' contains existing formulas (e.g. IMPORTRANGE)
    let existingFormulas: string[][] = [];
    try {
      const formulaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Harian Penjualan Menu'!A1:ZZ1000?valueRenderOption=FORMULA`;
      const formulaRes = await fetch(formulaUrl, {
        headers: { Authorization: `Bearer ${accessToken}` }
      });
      if (formulaRes.ok) {
        const formulaData = await formulaRes.json();
        existingFormulas = formulaData.values || [];
      }
    } catch (e) {
      console.warn("Could not fetch formulas from Harian Penjualan Menu:", e);
    }

    const hasImportRange = existingFormulas.some(row => 
      row && row.some(cell => typeof cell === 'string' && cell.toUpperCase().includes('IMPORTRANGE'))
    );

    if (hasImportRange) {
      // If IMPORTRANGE exists, keep formulas intact
      const cleanGrid: string[][] = [];
      const numRowsToClean = Math.max(existingFormulas.length, 100);

      for (let r = 0; r < numRowsToClean; r++) {
        const rowFormulas = existingFormulas[r] || [];
        const cleanRow: string[] = [];

        for (let c = 0; c < Math.max(rowFormulas.length, 35); c++) {
          const cellVal = rowFormulas[c];
          if (typeof cellVal === 'string' && cellVal.startsWith('=')) {
            cleanRow.push(cellVal);
          } else if (r === 0 && cellVal) {
            cleanRow.push(cellVal);
          } else if (c === 0 && cellVal && !cellVal.startsWith('#')) {
            cleanRow.push(cellVal);
          } else {
            cleanRow.push("");
          }
        }
        cleanGrid.push(cleanRow);
      }

      const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Harian Penjualan Menu'!A1?valueInputOption=USER_ENTERED`;
      await fetch(writeUrl, {
        method: 'PUT',
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({ values: cleanGrid })
      });
    } else {
      // Standard sheet (no IMPORTRANGE): write full sales & jatah columns directly to 'Harian Penjualan Menu'
      const clearUrlHarian = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Harian Penjualan Menu'!A1:ZZ1000:clear`;
      await fetch(clearUrlHarian, {
        method: 'POST',
        headers: { Authorization: `Bearer ${accessToken}` }
      });

      const harianHeaders = [
        "Tanggal",
        ...menuTerjualHeaders,
        ...menuJatahHeaders,
        "Total Cups Terjual",
        "Total Jatah Barista",
        "Total Omset (Rp)",
        "Total HPP (Rp)",
        "Catatan"
      ];

      const harianRows = [
        harianHeaders,
        ...dailySales.map(d => {
          const terjualCols = activeMenuList.map(m => {
            const ms = d.menuSales?.find((s: any) => s.menuId === m.id || s.nama === m.nama);
            return String(ms ? (ms.terjual ?? 0) : 0);
          });

          const jatahCols = activeMenuList.map(m => {
            const ms = d.menuSales?.find((s: any) => s.menuId === m.id || s.nama === m.nama);
            return String(ms ? (ms.jatah ?? 0) : 0);
          });

          const totJatah = d.menuSales 
            ? d.menuSales.reduce((s: number, ms: any) => s + (ms.jatah || 0), 0)
            : 0;

          return [
            d.tanggal,
            ...terjualCols,
            ...jatahCols,
            String(d.cups),
            String(totJatah),
            String(d.omset),
            String(d.hppTotal),
            d.notes || ''
          ];
        })
      ];

      const writeUrlHarian = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Harian Penjualan Menu'!A1:ZZ${harianRows.length}?valueInputOption=USER_ENTERED`;
      await fetch(writeUrlHarian, {
        method: 'PUT',
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({ values: harianRows })
      });
    }
  } catch (error) {
    console.error("Error saving daily sales to sheet:", error);
  }
}

// --- INGREDIENTS (BAHAN BAKU RESEP) SYNC ---
export async function fetchIngredientsFromSheet(spreadsheetId: string, accessToken: string): Promise<any[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: any[] }>('ingredients'),
      fetchSheetRowsWithFallback(spreadsheetId, "Bahan Baku & Resep", "'Bahan Baku & Resep'!A1:F300", accessToken)
    ]);

    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      const isDefault = cloudSlot.items.length <= 12 && cloudSlot.items.some((i: any) => i.id === 'ing-1');
      if (!isDefault) return cloudSlot.items;
    }

    if (!rows || rows.length <= 1) return cloudSlot?.items || null;

    const items: any[] = [];
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[0] || !row[1]) continue;

      items.push({
        id: row[0],
        namaBahan: row[1],
        hargaBeli: parseSheetNumber(row[2]),
        satuanBeli: row[3] || '1000 gram',
        takaranPerCup: parseSheetNumber(row[4]) || 1,
        satuanTakaran: row[5] || 'gram'
      });
    }

    return items.length > 0 ? items : (cloudSlot?.items || null);
  } catch (error) {
    console.error("Error fetching ingredients from sheet:", error);
    return null;
  }
}

export async function saveIngredientsToSheet(spreadsheetId: string, ingredients: any[], accessToken: string): Promise<void> {
  try {
    await saveCloudSlot('ingredients', { items: ingredients });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, "Bahan Baku & Resep", accessToken);

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Bahan Baku & Resep'!A1:F300:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const headers = ["ID Bahan", "Nama Bahan Baku", "Harga Beli (Rp)", "Satuan Beli", "Takaran per Cup", "Satuan Takaran"];
    const rows = [
      headers,
      ...ingredients.map(ing => [
        ing.id,
        ing.namaBahan,
        String(ing.hargaBeli),
        ing.satuanBeli || '',
        String(ing.takaranPerCup),
        ing.satuanTakaran || ''
      ])
    ];

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Bahan Baku & Resep'!A1:F${rows.length}?valueInputOption=USER_ENTERED`;
    await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });
  } catch (error) {
    console.error("Error saving ingredients to sheet:", error);
  }
}

// --- BARANG / BAHAN MASUK (INCOMING INGREDIENTS / PURCHASES) SYNC ---
const DUMMY_INCOMING_IDS = new Set(['in-batch-1', 'in-batch-2', 'in-batch-3']);
const isSheet4AutoBatch = (b: any): boolean => {
  if (!b) return true;
  const kat = String(b.kategori || '').trim().toLowerCase();
  const ket = String(b.keterangan || '').trim().toLowerCase();
  return kat === 'sheet 4 (kolom c)' || ket.startsWith('dicatat dari daftar belanja sheet 4');
};

export async function fetchIncomingBatchesFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<IncomingIngredientBatch[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{
        items?: IncomingIngredientBatch[];
        deletedIds?: string[];
        updatedAt?: string;
      }>('incoming_batches'),
      spreadsheetId
        ? fetchSheetRowsWithFallback(
            spreadsheetId,
            'Barang Masuk & Pembelian',
            "'Barang Masuk & Pembelian'!A1:N3000",
            accessToken
          )
        : Promise.resolve(null),
    ]);

    const deletedSet = new Set<string>(Array.isArray(cloudSlot?.deletedIds) ? cloudSlot!.deletedIds! : []);
    const sheetItems: IncomingIngredientBatch[] = [];

    if (rows && rows.length > 1) {
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        if (!row) continue;
        const rawId = String(row[0] || '').trim();
        const rawName = String(row[2] || '').trim();
        if (!rawId && !rawName) continue;
        if (DUMMY_INCOMING_IDS.has(rawId)) continue;
        const itemId = rawId || `sheet-in-${i}`;
        if (deletedSet.has(itemId)) continue;
        if (isSheet4AutoBatch({ kategori: row[4], keterangan: row[11] })) continue;

        const berat = parseSheetNumber(row[5]);
        const harga = parseSheetNumber(row[7]);
        const parsedHargaSatuan = parseSheetNumber(row[8]);
        const normalizedDate = normalizeDateString(
          String(row[1] || '').trim() || new Date().toISOString().split('T')[0]
        );

        sheetItems.push({
          id: itemId,
          tanggal: normalizedDate,
          namaBahan: rawName || 'Bahan Baku',
          ingredientId: row[3] ? String(row[3]).trim() : undefined,
          kategori: String(row[4] || 'Minuman').trim(),
          berat: berat > 0 ? berat : 1,
          satuan: String(row[6] || 'gram').trim(),
          harga,
          hargaSatuan: parsedHargaSatuan > 0 ? parsedHargaSatuan : berat > 0 ? Math.round(harga / berat) : harga,
          statusPembayaran: ((row[9] ? String(row[9]).trim() : 'Lunas') as any) || 'Lunas',
          supplier: String(row[10] || '').trim(),
          keterangan: String(row[11] || '').trim(),
          nomorNota: String(row[12] || '').trim(),
          createdAt: row[13] ? String(row[13]).trim() : undefined,
        });
      }
    }

    const cloudItems = Array.isArray(cloudSlot?.items)
      ? cloudSlot!.items!.filter(
          (b) => b && b.id && !DUMMY_INCOMING_IDS.has(b.id) && !deletedSet.has(b.id) && !isSheet4AutoBatch(b)
        )
      : [];

    // Merge sheetItems (primary spreadsheet source of truth) with any newer/unsynced cloudItems
    if (sheetItems.length > 0) {
      const mergedMap = new Map<string, IncomingIngredientBatch>();
      for (const sItem of sheetItems) {
        mergedMap.set(sItem.id, sItem);
      }
      for (const cItem of cloudItems) {
        const normalizedCloud: IncomingIngredientBatch = {
          ...cItem,
          tanggal: normalizeDateString(cItem.tanggal || new Date().toISOString().split('T')[0]),
        };
        const existing = mergedMap.get(cItem.id);
        if (!existing) {
          // Only add cloud-only item if it was created via app (e.g. starts with 'in-' and not dummy)
          if (String(cItem.id).startsWith('in-') && !DUMMY_INCOMING_IDS.has(cItem.id)) {
            mergedMap.set(cItem.id, normalizedCloud);
          }
        } else {
          // If cloud item has a newer createdAt/updatedAt or status change (e.g. Belum Lunas -> Lunas), prefer the updated fields
          const cloudTime = cItem.createdAt ? new Date(cItem.createdAt).getTime() : 0;
          const sheetTime = existing.createdAt ? new Date(existing.createdAt).getTime() : 0;
          if (cloudTime > sheetTime) {
            mergedMap.set(cItem.id, normalizedCloud);
          }
        }
      }

      const finalList = Array.from(mergedMap.values()).sort((a, b) =>
        (b.tanggal || '').localeCompare(a.tanggal || '')
      );
      return finalList;
    }

    if (cloudItems.length > 0) {
      return cloudItems.map((c) => ({
        ...c,
        tanggal: normalizeDateString(c.tanggal || new Date().toISOString().split('T')[0]),
      }));
    }

    return null;
  } catch (error) {
    console.error('Error fetching incoming batches from sheet:', error);
    return null;
  }
}

const INCOMING_PENDING_SHEET_SYNC_KEY = 'aruskas_cogs_incoming_pending_sync';

export async function saveIncomingBatchesToSheet(
  spreadsheetId: string,
  batches: IncomingIngredientBatch[],
  accessToken: string,
  deletedIds?: string[]
): Promise<boolean> {
  try {
    const cleanBatches = (batches || [])
      .filter((b) => b && !DUMMY_INCOMING_IDS.has(b.id) && !isSheet4AutoBatch(b))
      .map((b) => ({
        ...b,
        tanggal: normalizeDateString(b.tanggal || new Date().toISOString().split('T')[0]),
      }));

    const existingCloud = await loadCloudSlot<{ deletedIds?: string[] }>('incoming_batches');
    const mergedDeletedIds = Array.from(
      new Set([...(existingCloud?.deletedIds || []), ...(deletedIds || [])])
    );

    await saveCloudSlot('incoming_batches', {
      items: cleanBatches,
      deletedIds: mergedDeletedIds,
      updatedAt: new Date().toISOString(),
    });

    let effectiveToken = accessToken;
    if (!effectiveToken || effectiveToken.endsWith('-local-token')) {
      const sharedToken = await getValidSharedAuthToken();
      if (sharedToken) effectiveToken = sharedToken;
    }
    if (!spreadsheetId || !effectiveToken || effectiveToken.endsWith('-local-token')) {
      try {
        localStorage.setItem(INCOMING_PENDING_SHEET_SYNC_KEY, '1');
      } catch {
        // ignore
      }
      return false;
    }

    await createCustomSheetTab(spreadsheetId, 'Barang Masuk & Pembelian', effectiveToken);

    const headers = [
      'ID Batch',
      'Tanggal Masuk',
      'Nama Barang / Bahan',
      'ID Master Bahan',
      'Kategori',
      'Berat / Jumlah',
      'Satuan',
      'Total Harga (Rp)',
      'Harga per Satuan (Rp)',
      'Status Pembayaran',
      'Supplier / Toko',
      'Keterangan / Catatan',
      'Nomor Nota / Invoice',
      'Waktu Input',
    ];

    const rows = [
      headers,
      ...cleanBatches.map((b) => [
        b.id,
        b.tanggal,
        b.namaBahan,
        b.ingredientId || '',
        b.kategori || 'Minuman',
        String(b.berat),
        b.satuan,
        String(b.harga),
        String(b.hargaSatuan || Math.round(b.berat > 0 ? b.harga / b.berat : 0)),
        b.statusPembayaran,
        b.supplier || '',
        b.keterangan || '',
        b.nomorNota || '',
        b.createdAt || new Date().toISOString(),
      ]),
    ];

    // Write rows FIRST before clearing any trailing rows so data is never wiped if write fails
    const writeRange = encodeURIComponent(`'Barang Masuk & Pembelian'!A1:N${rows.length}`);
    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${writeRange}?valueInputOption=USER_ENTERED`;
    const writeResp = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${effectiveToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ values: rows }),
    });

    if (!writeResp.ok) {
      const errText = await writeResp.text().catch(() => '');
      console.error('Failed writing incoming batches to sheet:', writeResp.status, errText);
      try {
        localStorage.setItem(INCOMING_PENDING_SHEET_SYNC_KEY, '1');
      } catch {
        // ignore
      }
      return false;
    }

    try {
      localStorage.removeItem(INCOMING_PENDING_SHEET_SYNC_KEY);
    } catch {
      // ignore
    }

    if (rows.length < 3000) {
      const clearRange = encodeURIComponent(`'Barang Masuk & Pembelian'!A${rows.length + 1}:N3000`);
      const clearTrailingUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${clearRange}:clear`;
      await fetch(clearTrailingUrl, {
        method: 'POST',
        headers: { Authorization: `Bearer ${effectiveToken}` },
      }).catch(() => {});
    }
    return true;
  } catch (error) {
    console.error('Error saving incoming batches to sheet:', error);
    try {
      localStorage.setItem(INCOMING_PENDING_SHEET_SYNC_KEY, '1');
    } catch {
      // ignore
    }
    return false;
  }
}

// --- PENCATATAN HUTANG & KEWAJIBAN REALTIME SPREADSHEET SYNC ---
const DUMMY_DEBT_IDS = new Set(['debt-1', 'debt-2', 'debt-3']);

function isIgnoredAutoDebtId(id: string): boolean {
  if (!id) return true;
  if (DUMMY_DEBT_IDS.has(id)) return true;
  if (id.startsWith('sheet-bm-') || id.startsWith('sheet-tx-')) return true;
  return false;
}

function parseDueDateFromTextAndStart(
  text: string,
  startDateStr: string
): { dueDay: number; nextDueDate: string } {
  const normStart = normalizeDateString(startDateStr || new Date().toISOString().split('T')[0]);
  const startParts = normStart.split('-');
  const startYear = parseInt(startParts[0], 10) || new Date().getFullYear();
  const startMonth = parseInt(startParts[1], 10) || new Date().getMonth() + 1;
  const startDay = parseInt(startParts[2], 10) || 1;

  const clean = (text || '').toLowerCase();

  // Pattern 1: "tanggal 5/11/2026" or "tgl 05-11-2026"
  const slashMatch = clean.match(/(?:tanggal|tgl|tempo)\s*(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{2,4}))?/i);
  if (slashMatch) {
    const d = Math.min(31, Math.max(1, parseInt(slashMatch[1], 10)));
    const m = Math.min(12, Math.max(1, parseInt(slashMatch[2], 10)));
    let y = slashMatch[3] ? parseInt(slashMatch[3], 10) : startYear;
    if (y < 100) y += 2000;
    return {
      dueDay: d,
      nextDueDate: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
    };
  }

  // Pattern 2: "tanggal 1 november"
  const monthNamesMap: Record<string, number> = {
    januari: 1,
    februari: 2,
    maret: 3,
    april: 4,
    mei: 5,
    juni: 6,
    juli: 7,
    agustus: 8,
    september: 9,
    oktober: 10,
    november: 11,
    desember: 11 + 1,
  };
  const wordMatch = clean.match(/(?:tanggal|tgl|tempo)\s*(\d{1,2})\s*([a-z]+)?/i);
  if (wordMatch) {
    const d = Math.min(31, Math.max(1, parseInt(wordMatch[1], 10)));
    const mWord = (wordMatch[2] || '').toLowerCase();
    const m = monthNamesMap[mWord] || startMonth;
    const y = m < startMonth ? startYear + 1 : startYear;
    return {
      dueDay: d,
      nextDueDate: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
    };
  }

  // Default: same day next month
  const nextM = startMonth === 12 ? 1 : startMonth + 1;
  const nextY = startMonth === 12 ? startYear + 1 : startYear;
  return {
    dueDay: startDay,
    nextDueDate: `${nextY}-${String(nextM).padStart(2, '0')}-${String(startDay).padStart(2, '0')}`,
  };
}

export function normalizeDebtItemRecord(raw: any): any {
  const principal = Number(raw.principalAmount ?? raw.totalPokok ?? 0);
  const remaining = Number(raw.remainingAmount ?? raw.sisaPokok ?? principal);
  const monthly = Number(raw.monthlyInstallment ?? raw.cicilanPerBulan ?? (remaining > 0 ? remaining : principal));
  const startDate = normalizeDateString(
    raw.startDate || raw.tanggalMulai || new Date().toISOString().split('T')[0]
  );
  const { dueDay, nextDueDate } = parseDueDateFromTextAndStart(
    `${raw.jatuhTempo || ''} ${raw.notes || raw.catatan || ''}`,
    startDate
  );

  const rawCat = String(raw.category || raw.kategori || 'supplier').toLowerCase();
  const validCategories = ['equipment', 'renovation', 'working_capital', 'supplier', 'bank_loan', 'other'];
  const category = validCategories.includes(rawCat)
    ? rawCat
    : rawCat.includes('alat') || rawCat.includes('mesin') || rawCat.includes('peralatan')
    ? 'equipment'
    : rawCat.includes('renov') || rawCat.includes('tempat')
    ? 'renovation'
    : rawCat.includes('modal') || rawCat.includes('kerja')
    ? 'working_capital'
    : rawCat.includes('bank') || rawCat.includes('kur')
    ? 'bank_loan'
    : rawCat.includes('supplier') || rawCat.includes('bahan')
    ? 'supplier'
    : 'other';

  const rawType = String(raw.debtType || raw.tipe || 'lump_sum').toLowerCase();
  const debtType =
    rawType === 'monthly' || rawType.includes('bulan')
      ? 'monthly'
      : rawType === 'annual' || rawType.includes('tahun')
      ? 'annual'
      : 'lump_sum';

  const isPaid =
    raw.status === 'paid_off' ||
    String(raw.status || '').toLowerCase() === 'lunas' ||
    remaining <= 0;

  const rawLogs = Array.isArray(raw.paymentLogs)
    ? raw.paymentLogs
    : Array.isArray(raw.riwayatBayar)
    ? raw.riwayatBayar.map((r: any) => ({
        id: r.id || `log-${Date.now()}`,
        paymentDate: r.paymentDate || r.tanggal || startDate,
        amountPaid: Number(r.amountPaid ?? r.nominal ?? 0),
        periodLabel: r.periodLabel || r.keterangan || 'Pembayaran',
        note: r.note || r.keterangan || '',
        createdAt: r.createdAt || new Date().toISOString(),
      }))
    : [];

  const parsedDueDay = Number(raw.dueDayOfMonth);
  const finalDueDay =
    Number.isFinite(parsedDueDay) && parsedDueDay >= 1 && parsedDueDay <= 31
      ? parsedDueDay
      : dueDay || 5;

  const rawNextDue = String(raw.nextDueDate || raw.jatuhTempo || '').trim();
  const normalizedNextDue = /^\d{4}-\d{2}-\d{2}$/.test(rawNextDue)
    ? rawNextDue
    : normalizeDateString(rawNextDue) && /^\d{4}-\d{2}-\d{2}$/.test(normalizeDateString(rawNextDue))
    ? normalizeDateString(rawNextDue)
    : nextDueDate;

  return {
    id: String(raw.id || `debt-${Date.now()}`),
    name: String(raw.name || raw.nama || 'Hutang Usaha'),
    lenderName: String(raw.lenderName || raw.kreditur || 'Kreditur / Supplier'),
    category,
    debtType,
    principalAmount: principal,
    remainingAmount: isPaid ? 0 : remaining,
    monthlyInstallment: monthly,
    annualInstallment: Number(raw.annualInstallment || (debtType === 'annual' ? principal : monthly * 12)),
    tenorMonths: Math.max(1, Number(raw.tenorMonths || 1)),
    paidMonths: Math.max(0, Number(raw.paidMonths ?? (isPaid ? 1 : 0))),
    dueDayOfMonth: finalDueDay,
    nextDueDate: normalizedNextDue,
    startDate,
    endDate: raw.endDate || normalizedNextDue,
    status: isPaid ? 'paid_off' : 'active',
    notes: String(raw.notes ?? raw.catatan ?? ''),
    paymentLogs: rawLogs,
    createdAt: raw.createdAt || '',
    updatedAt: raw.updatedAt || '',
    source: raw.source || 'sheet-hutang',
    batchId: raw.batchId,
    transactionId: raw.transactionId,
  };
}

export async function checkDebtSheetTabExists(
  spreadsheetId: string,
  accessToken?: string | null
): Promise<{ exists: boolean; gid: number | null; needsGoogleAuth: boolean }> {
  if (!spreadsheetId || spreadsheetId.startsWith('local_')) {
    return { exists: false, gid: null, needsGoogleAuth: true };
  }

  let effectiveToken = accessToken || '';
  if (!effectiveToken || effectiveToken.endsWith('-local-token')) {
    const shared = await getValidSharedAuthToken();
    if (shared) effectiveToken = shared;
  }

  let gid: number | null = null;
  let needsGoogleAuth = !effectiveToken || effectiveToken.endsWith('-local-token');

  if (!needsGoogleAuth) {
    try {
      const metaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties(title,sheetId)`;
      const res = await fetch(metaUrl, {
        headers: { Authorization: `Bearer ${effectiveToken}` },
      });
      if (res.status === 401 || res.status === 403) {
        needsGoogleAuth = true;
      } else if (res.ok) {
        const data = await res.json();
        const found = (data.sheets || []).find(
          (s: any) =>
            String(s.properties?.title || '').trim().toLowerCase() ===
            DEBT_SHEET_TAB_NAME.toLowerCase()
        );
        if (found && typeof found.properties?.sheetId === 'number') {
          gid = found.properties.sheetId;
          try {
            localStorage.setItem(`aruskas_debt_gid_${spreadsheetId}`, String(gid));
          } catch {}
          return { exists: true, gid, needsGoogleAuth: false };
        }
        return { exists: false, gid: null, needsGoogleAuth: false };
      }
    } catch {
      // fall through to public check
    }
  }

  // Fallback check via public gviz CSV endpoint
  try {
    const rows = await fetchSheetRowsWithFallback(
      spreadsheetId,
      DEBT_SHEET_TAB_NAME,
      `'${DEBT_SHEET_TAB_NAME}'!A1:B5`,
      null
    );
    const hasHeader =
      Array.isArray(rows) &&
      rows.length > 0 &&
      (String(rows[0]?.[0] || '').toLowerCase().includes('id') ||
        String(rows[0]?.[1] || '').toLowerCase().includes('nama'));
    if (hasHeader) {
      gid = await getDebtSheetGid(spreadsheetId, effectiveToken);
      return { exists: true, gid, needsGoogleAuth };
    }
  } catch {
    // ignore
  }

  return { exists: false, gid: null, needsGoogleAuth };
}

export async function getDebtSheetGid(
  spreadsheetId: string,
  accessToken?: string | null
): Promise<number | null> {
  try {
    const cached = localStorage.getItem(`aruskas_debt_gid_${spreadsheetId}`);
    if (cached && /^\d+$/.test(cached)) {
      return Number(cached);
    }
  } catch {
    // ignore
  }

  let effectiveToken = accessToken || '';
  if (!effectiveToken || effectiveToken.endsWith('-local-token')) {
    const shared = await getValidSharedAuthToken();
    if (shared) effectiveToken = shared;
  }

  if (effectiveToken && !effectiveToken.endsWith('-local-token')) {
    try {
      const metaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties(title,sheetId)`;
      const res = await fetch(metaUrl, {
        headers: { Authorization: `Bearer ${effectiveToken}` },
      });
      if (res.ok) {
        const data = await res.json();
        const found = (data.sheets || []).find(
          (s: any) =>
            String(s.properties?.title || '').trim().toLowerCase() ===
            DEBT_SHEET_TAB_NAME.toLowerCase()
        );
        if (found && typeof found.properties?.sheetId === 'number') {
          try {
            localStorage.setItem(
              `aruskas_debt_gid_${spreadsheetId}`,
              String(found.properties.sheetId)
            );
          } catch {}
          return found.properties.sheetId;
        }
      }
    } catch {
      // ignore
    }
  }
  return null;
}

export async function fetchDebtsFromSheet(
  spreadsheetId: string,
  accessToken: string,
  _transactions: Transaction[] = []
): Promise<any[]> {
  try {
    const [cloudSlot, debtTabRows] = await Promise.all([
      loadCloudSlot<{ items?: any[]; deletedIds?: string[]; updatedAt?: string }>('debts_records'),
      spreadsheetId
        ? fetchSheetRowsWithFallback(
            spreadsheetId,
            DEBT_SHEET_TAB_NAME,
            `'${DEBT_SHEET_TAB_NAME}'!A1:R1000`,
            accessToken
          )
        : Promise.resolve(null),
    ]);

    const deletedSet = new Set<string>(
      Array.isArray(cloudSlot?.deletedIds) ? cloudSlot!.deletedIds! : []
    );

    const hasValidDebtSheetTab =
      Array.isArray(debtTabRows) &&
      debtTabRows.length > 0 &&
      (String(debtTabRows[0]?.[0] || '').toLowerCase().includes('id') ||
        String(debtTabRows[0]?.[1] || '').toLowerCase().includes('nama') ||
        String(debtTabRows[0]?.[1] || '').toLowerCase().includes('pinjaman') ||
        String(debtTabRows[0]?.[1] || '').toLowerCase().includes('hutang'));

    const sheetItems: any[] = [];
    if (hasValidDebtSheetTab && debtTabRows!.length > 1) {
      const headerRow = (debtTabRows![0] || []).map((h) => String(h || '').toLowerCase());
      const is17ColLayout = headerRow.length >= 15 || headerRow.some((h) => h.includes('tenor'));

      for (let i = 1; i < debtTabRows!.length; i++) {
        const row = debtTabRows![i];
        if (!row || (!row[0] && !row[1])) continue;
        const id = String(row[0] || `debt-sheet-${i}`).trim();
        if (isIgnoredAutoDebtId(id) || deletedSet.has(id)) continue;

        if (is17ColLayout) {
          let parsedLogs: any[] = [];
          if (row[16]) {
            try {
              parsedLogs = JSON.parse(String(row[16]));
            } catch {
              parsedLogs = [];
            }
          }

          const totalPokok = parseSheetNumber(row[5]);
          const sisaPokok = row[6] !== undefined && String(row[6]).trim() !== '' ? parseSheetNumber(row[6]) : totalPokok;
          const cicilan = parseSheetNumber(row[7]) || sisaPokok || totalPokok;
          const bebanTahunan = parseSheetNumber(row[8]) || cicilan * 12;
          const tenorMonths = Math.max(1, parseSheetNumber(row[9]) || 1);
          const paidMonths = Math.max(0, parseSheetNumber(row[10]) || 0);
          const dueDayOfMonth = Math.min(31, Math.max(1, parseSheetNumber(row[11]) || 5));
          const nextDueDate = String(row[12] || '').trim();
          const startDate = normalizeDateString(
            String(row[13] || new Date().toISOString().split('T')[0]).trim()
          );
          const statusStr = String(row[14] || '').toLowerCase();
          const notes = String(row[15] || '').trim();

          sheetItems.push(
            normalizeDebtItemRecord({
              id,
              name: String(row[1] || 'Hutang Usaha').trim(),
              lenderName: String(row[2] || 'Kreditur / Supplier').trim(),
              category: String(row[3] || 'supplier').trim(),
              debtType: String(row[4] || 'monthly').trim(),
              principalAmount: totalPokok,
              remainingAmount: sisaPokok,
              monthlyInstallment: cicilan,
              annualInstallment: bebanTahunan,
              tenorMonths,
              paidMonths,
              dueDayOfMonth,
              nextDueDate,
              startDate,
              status: statusStr.includes('lunas') || sisaPokok <= 0 ? 'paid_off' : 'active',
              notes,
              paymentLogs: parsedLogs,
              updatedAt: row[17] ? String(row[17]).trim() : '',
              source: 'sheet-hutang',
            })
          );
        } else {
          // Legacy 13-col layout fallback
          let parsedLogs: any[] = [];
          if (row[12]) {
            try {
              parsedLogs = JSON.parse(String(row[12]));
            } catch {
              parsedLogs = [];
            }
          }
          const totalPokok = parseSheetNumber(row[5]);
          const sisaPokok = parseSheetNumber(row[6]);
          const cicilan = parseSheetNumber(row[7]) || sisaPokok || totalPokok;
          const dueStr = String(row[8] || '').trim();
          const startDate = normalizeDateString(
            String(row[9] || new Date().toISOString().split('T')[0]).trim()
          );

          sheetItems.push(
            normalizeDebtItemRecord({
              id,
              name: String(row[1] || 'Hutang Usaha').trim(),
              lenderName: String(row[2] || 'Kreditur / Supplier').trim(),
              category: String(row[3] || 'supplier').trim(),
              debtType: String(row[4] || 'monthly').trim(),
              principalAmount: totalPokok,
              remainingAmount: sisaPokok,
              monthlyInstallment: cicilan,
              nextDueDate: dueStr,
              jatuhTempo: dueStr,
              startDate,
              status:
                String(row[10] || '').toLowerCase().includes('lunas') || sisaPokok <= 0
                  ? 'paid_off'
                  : 'active',
              notes: String(row[11] || '').trim(),
              paymentLogs: parsedLogs,
              updatedAt: '',
              source: 'sheet-hutang',
            })
          );
        }
      }
    }

    const cloudItems = Array.isArray(cloudSlot?.items)
      ? cloudSlot!.items!
          .filter((item) => item && item.id && !isIgnoredAutoDebtId(String(item.id)) && !deletedSet.has(String(item.id)))
          .map((item) => normalizeDebtItemRecord(item))
      : [];

    let finalDebts: any[] = [];

    if (sheetItems.length > 0) {
      // Sheet "Pencatatan Hutang" has data -> merge with cloudItems, preferring newer Cloud edits/payments
      const mergedMap = new Map<string, any>();
      for (const sItem of sheetItems) {
        mergedMap.set(sItem.id, sItem);
      }
      for (const cItem of cloudItems) {
        const existing = mergedMap.get(cItem.id);
        if (!existing) {
          mergedMap.set(cItem.id, cItem);
        } else {
          const cloudTime = cItem.updatedAt ? new Date(cItem.updatedAt).getTime() : 0;
          const sheetTime = existing.updatedAt ? new Date(existing.updatedAt).getTime() : 0;
          const cloudLogs = Array.isArray(cItem.paymentLogs) ? cItem.paymentLogs.length : 0;
          const sheetLogs = Array.isArray(existing.paymentLogs) ? existing.paymentLogs.length : 0;
          const cloudPaid = Number(cItem.paidMonths) || 0;
          const sheetPaid = Number(existing.paidMonths) || 0;
          if (
            cloudTime > sheetTime ||
            (cloudTime === sheetTime && (cloudLogs > sheetLogs || cloudPaid > sheetPaid))
          ) {
            mergedMap.set(cItem.id, cItem);
          }
        }
      }
      finalDebts = Array.from(mergedMap.values());
    } else if (cloudItems.length > 0) {
      finalDebts = cloudItems;
    } else {
      const localStored = getStoredDebts().filter(
        (d) => d && d.id && !isIgnoredAutoDebtId(String(d.id)) && !deletedSet.has(String(d.id))
      );
      finalDebts = localStored.length > 0 ? localStored : [...DEFAULT_DEBTS];
    }

    // If the "Pencatatan Hutang" tab does not exist yet or is empty in Google Sheets,
    // automatically create and populate it right away!
    if (spreadsheetId && (!hasValidDebtSheetTab || sheetItems.length === 0) && finalDebts.length > 0) {
      saveDebtsToSheet(spreadsheetId, finalDebts, accessToken, Array.from(deletedSet)).catch((err) => {
        console.warn('Auto-initialize Pencatatan Hutang sheet deferred:', err);
      });
    }

    return finalDebts;
  } catch (error) {
    console.error('Error fetching debts from sheet:', error);
    return getStoredDebts();
  }
}

const DEBT_PENDING_SHEET_SYNC_KEY = 'aruskas_debts_pending_sheet_sync';

export async function saveDebtsToSheet(
  spreadsheetId: string,
  debts: any[],
  accessToken: string,
  deletedIds?: string[]
): Promise<{
  syncedToCloud: boolean;
  syncedToSheet: boolean;
  sheetGid?: number | null;
  needsGoogleAuth?: boolean;
}> {
  const markPending = () => {
    try {
      localStorage.setItem(DEBT_PENDING_SHEET_SYNC_KEY, '1');
    } catch {
      // ignore
    }
  };
  const clearPending = () => {
    try {
      localStorage.removeItem(DEBT_PENDING_SHEET_SYNC_KEY);
    } catch {
      // ignore
    }
  };

  try {
    const cleanDebts = (debts || [])
      .filter((d) => d && d.id && !isIgnoredAutoDebtId(String(d.id)))
      .map((d) => normalizeDebtItemRecord(d));

    const existingCloud = await loadCloudSlot<{ deletedIds?: string[] }>('debts_records');
    const mergedDeleted = Array.from(
      new Set([...(existingCloud?.deletedIds || []), ...(deletedIds || [])])
    );

    const syncedToCloud = await saveCloudSlot('debts_records', {
      items: cleanDebts,
      deletedIds: mergedDeleted,
      updatedAt: new Date().toISOString(),
    });

    let effectiveToken = accessToken;
    if (!effectiveToken || effectiveToken.endsWith('-local-token')) {
      const sharedToken = await getValidSharedAuthToken();
      if (sharedToken) effectiveToken = sharedToken;
    }
    if (!spreadsheetId || !effectiveToken || effectiveToken.endsWith('-local-token')) {
      markPending();
      return { syncedToCloud, syncedToSheet: false, needsGoogleAuth: true };
    }

    await createCustomSheetTab(spreadsheetId, DEBT_SHEET_TAB_NAME, effectiveToken);

    const headers = [
      'ID Hutang',
      'Nama Pinjaman / Barang',
      'Kreditur / Supplier',
      'Kategori',
      'Tipe Kewajiban',
      'Total Pokok (Rp)',
      'Sisa Pokok (Rp)',
      'Cicilan / Bulan (Rp)',
      'Beban Tahunan (Rp)',
      'Tenor (Bulan)',
      'Angsuran Terbayar (Bulan)',
      'Tgl Jatuh Tempo (1-31)',
      'Jatuh Tempo Berikutnya',
      'Tanggal Mulai',
      'Status',
      'Catatan',
      'Riwayat Pembayaran (JSON)',
      'Updated At',
    ];

    const rows = [
      headers,
      ...cleanDebts.map((d) => {
        const catLabel =
          CATEGORY_LABELS[d.category as keyof typeof CATEGORY_LABELS]?.label || d.category || 'Hutang Supplier';
        const typeLabel =
          DEBT_TYPE_LABELS[d.debtType as keyof typeof DEBT_TYPE_LABELS]?.short ||
          (d.debtType === 'monthly' ? 'Bulanan' : d.debtType === 'annual' ? 'Tahunan' : 'Tempo');
        return [
          d.id,
          d.name,
          d.lenderName,
          catLabel,
          typeLabel,
          String(d.principalAmount || 0),
          String(d.remainingAmount || 0),
          String(d.monthlyInstallment || 0),
          String(d.annualInstallment || (d.monthlyInstallment || 0) * 12),
          String(d.tenorMonths || 1),
          String(d.paidMonths || 0),
          String(d.dueDayOfMonth || 5),
          d.nextDueDate || '',
          d.startDate || new Date().toISOString().split('T')[0],
          d.status === 'paid_off' ? 'Lunas' : 'Aktif',
          d.notes || '',
          JSON.stringify(d.paymentLogs || []),
          d.updatedAt || new Date().toISOString(),
        ];
      }),
    ];

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${DEBT_SHEET_TAB_NAME}'!A1:R${rows.length}?valueInputOption=USER_ENTERED`;
    const writeRes = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${effectiveToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ values: rows }),
    });

    if (writeRes.status === 401 || writeRes.status === 403) {
      markPending();
      return { syncedToCloud, syncedToSheet: false, needsGoogleAuth: true };
    }

    if (writeRes.ok) {
      clearPending();
      if (rows.length < 1000) {
        const clearTrailingUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${DEBT_SHEET_TAB_NAME}'!A${rows.length + 1}:R1000:clear`;
        await fetch(clearTrailingUrl, {
          method: 'POST',
          headers: { Authorization: `Bearer ${effectiveToken}` },
        }).catch(() => {});
      }
    } else {
      markPending();
    }

    const sheetGid = await getDebtSheetGid(spreadsheetId, effectiveToken);
    return {
      syncedToCloud,
      syncedToSheet: writeRes.ok,
      sheetGid,
      needsGoogleAuth: false,
    };
  } catch (error) {
    console.error('Error saving debts to sheet:', error);
    markPending();
    return { syncedToCloud: false, syncedToSheet: false };
  }
}

export async function markIncomingBatchPaidInSheet(
  spreadsheetId: string,
  batchId: string,
  accessToken: string
): Promise<void> {
  try {
    const batches = await fetchIncomingBatchesFromSheet(spreadsheetId, accessToken);
    if (!batches || batches.length === 0) return;
    let updated = false;
    const nextBatches = batches.map((b) => {
      if (b.id === batchId && b.statusPembayaran !== 'Lunas') {
        updated = true;
        return {
          ...b,
          statusPembayaran: 'Lunas' as any,
          createdAt: new Date().toISOString(),
        };
      }
      return b;
    });
    if (updated) {
      localStorage.setItem('aruskas_cogs_incoming_batches', JSON.stringify(nextBatches));
      await saveIncomingBatchesToSheet(spreadsheetId, nextBatches, accessToken);
    }
  } catch (err) {
    console.error('Error marking incoming batch paid in sheet:', err);
  }
}

// --- BIAYA OPERASIONAL SYNC ---
export async function fetchBiayaListFromSheet(spreadsheetId: string, accessToken: string): Promise<any[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: any[] }>('biaya_list'),
      fetchSheetRowsWithFallback(spreadsheetId, "Biaya Operasional", "'Biaya Operasional'!A1:D100", accessToken)
    ]);

    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      return cloudSlot.items;
    }

    if (!rows || rows.length <= 1) return null;

    const items: any[] = [];
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[0] || !row[1]) continue;

      items.push({
        id: row[0],
        nama: row[1],
        jumlah: parseSheetNumber(row[2]),
        kategori: row[3] || 'Gaji'
      });
    }

    return items.length > 0 ? items : null;
  } catch (error) {
    console.error("Error fetching biaya list from sheet:", error);
    return null;
  }
}

export async function saveBiayaListToSheet(spreadsheetId: string, biayaList: any[], accessToken: string): Promise<void> {
  try {
    await saveCloudSlot('biaya_list', { items: biayaList });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, "Biaya Operasional", accessToken);

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Biaya Operasional'!A1:D100:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const headers = ["ID", "Nama Pengeluaran / Gaji", "Jumlah (Rp)", "Kategori Biaya"];
    const rows = [
      headers,
      ...biayaList.map(b => [
        b.id,
        b.nama,
        String(b.jumlah),
        b.kategori
      ])
    ];

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Biaya Operasional'!A1:D${rows.length}?valueInputOption=USER_ENTERED`;
    await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });
  } catch (error) {
    console.error("Error saving biaya list to sheet:", error);
  }
}

// --- STOCK OPNAME SYNC ---
export async function fetchStockOpnameFromSheet(
  spreadsheetId: string, 
  month: string, 
  accessToken: string
): Promise<{ entries: Record<string, StockOpnameEntry>; petugas?: string; updatedAt?: number } | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<any>('stock_opname'),
      spreadsheetId ? fetchSheetRowsWithFallback(spreadsheetId, "Laporan Stok Opname", "'Laporan Stok Opname'!A1:L5000", accessToken) : Promise.resolve(null)
    ]);

    if (cloudSlot?.monthlyMap && cloudSlot.monthlyMap[month]?.entries) {
      return {
        entries: cloudSlot.monthlyMap[month].entries,
        petugas: cloudSlot.monthlyMap[month].petugas,
        updatedAt: cloudSlot.monthlyMap[month].updatedAt || cloudSlot.updatedAt || 0
      };
    }

    if (!rows || rows.length <= 1) return null;

    const entries: Record<string, StockOpnameEntry> = {};
    let petugas = '';

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[0] || !row[2]) continue;

      const rowMonth = row[0].trim();
      if (rowMonth !== month) continue;

      if (row[1] && row[1].trim()) petugas = row[1].trim();
      const itemId = row[2].trim();

      entries[itemId] = {
        itemId,
        namaBahan: row[3] || '',
        stokAwal: parseSheetNumber(row[4]),
        stokMasuk: parseSheetNumber(row[5]),
        terpakai: parseSheetNumber(row[6]),
        sisaDiBar: parseSheetNumber(row[7]),
        wasteLoss: parseSheetNumber(row[8]),
        catatanLoss: row[9] || '',
        nilaiLoss: parseSheetNumber(row[10]),
        isAutoTerpakai: false
      };
    }

    return Object.keys(entries).length > 0 ? { entries, petugas } : null;
  } catch (error) {
    console.error("Error fetching stock opname from sheet:", error);
    return null;
  }
}

// Fetch all historical and active stock opname records from Google Sheets
export async function fetchAllStockOpnameReportsFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<{
  reports: MonthlyStockOpnameReport[];
  monthlyEntries: Record<string, { entries: Record<string, StockOpnameEntry>; petugas: string }>;
} | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<any>('stock_opname'),
      fetchSheetRowsWithFallback(spreadsheetId, "Laporan Stok Opname", "'Laporan Stok Opname'!A1:L5000", accessToken)
    ]);

    const monthlyMap: Record<string, { entries: Record<string, StockOpnameEntry>; petugas: string; lastUpdated: string }> = {};

    if (rows && rows.length > 1) {
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        if (!row || !row[0] || !row[2]) continue;

        const rowMonth = row[0].trim();
        const petugas = (row[1] || 'Barista Leader').trim();
        const itemId = row[2].trim();
        const namaBahan = row[3] || '';
        const lastUpdated = row[11] || '';

        if (!monthlyMap[rowMonth]) {
          monthlyMap[rowMonth] = {
            entries: {},
            petugas,
            lastUpdated
          };
        }

        if (row[1] && row[1].trim()) {
          monthlyMap[rowMonth].petugas = row[1].trim();
        }
        if (lastUpdated) {
          monthlyMap[rowMonth].lastUpdated = lastUpdated;
        }

        monthlyMap[rowMonth].entries[itemId] = {
          itemId,
          namaBahan,
          stokAwal: parseFloat(row[4]) || 0,
          stokMasuk: parseFloat(row[5]) || 0,
          terpakai: parseFloat(row[6]) || 0,
          sisaDiBar: parseFloat(row[7]) || 0,
          wasteLoss: parseFloat(row[8]) || 0,
          catatanLoss: row[9] || '',
          nilaiLoss: parseFloat(row[10]) || 0,
          isAutoTerpakai: false
        };
      }
    }

    if (cloudSlot?.monthlyMap && typeof cloudSlot.monthlyMap === 'object') {
      Object.entries(cloudSlot.monthlyMap).forEach(([m, val]: [string, any]) => {
        if (val && val.entries) {
          monthlyMap[m] = {
            entries: val.entries,
            petugas: val.petugas || 'Barista Leader',
            lastUpdated: val.lastUpdated || new Date().toISOString()
          };
        }
      });
    }

    if (Object.keys(monthlyMap).length === 0) return null;

    const monthNames = [
      'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
      'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
    ];

    const reports: MonthlyStockOpnameReport[] = Object.entries(monthlyMap).map(([m, val]) => {
      let namaPeriode = m;
      try {
        const [yr, mo] = m.split('-');
        const moIdx = parseInt(mo, 10) - 1;
        if (moIdx >= 0 && moIdx < 12) {
          namaPeriode = `${monthNames[moIdx]} ${yr}`;
        }
      } catch (e) { /* ignore */ }

      const tanggalOpname = val.lastUpdated ? val.lastUpdated.split('T')[0] : `${m}-01`;

      return {
        id: `opname-${m}`,
        periodeBulan: m,
        namaPeriode,
        tanggalOpname,
        petugasOpname: val.petugas,
        status: 'Finalized',
        entries: val.entries
      };
    });

    reports.sort((a, b) => b.periodeBulan.localeCompare(a.periodeBulan));

    return {
      reports,
      monthlyEntries: monthlyMap
    };
  } catch (error) {
    console.error("Error fetching all stock opname reports from sheet:", error);
    return null;
  }
}

export async function saveStockOpnameToSheet(
  spreadsheetId: string,
  month: string,
  entries: Record<string, any>,
  masterItems: any[],
  petugasOrToken: string,
  maybeToken?: string
): Promise<boolean> {
  const isSecondToken = maybeToken !== undefined;
  const petugas = isSecondToken 
    ? (petugasOrToken || 'Barista Leader') 
    : (petugasOrToken.startsWith('ya29.') ? 'Barista Leader' : (petugasOrToken || 'Barista Leader'));
  const accessToken = isSecondToken ? maybeToken : petugasOrToken;

  try {
    // Save to persistent cross-device cloud slot
    const existingCloud = (await loadCloudSlot<any>('stock_opname')) || { monthlyMap: {} };
    existingCloud.monthlyMap = existingCloud.monthlyMap || {};
    const nowMs = Date.now();
    existingCloud.updatedAt = nowMs;
    existingCloud.monthlyMap[month] = {
      entries,
      petugas: petugas || 'Barista Leader',
      lastUpdated: new Date(nowMs).toISOString(),
      updatedAt: nowMs
    };
    await saveCloudSlot('stock_opname', existingCloud);

    if (!spreadsheetId || !accessToken || accessToken.endsWith('-local-token')) {
      return true;
    }

    await createCustomSheetTab(spreadsheetId, "Laporan Stok Opname", accessToken);

    // Fetch existing records from other months so we preserve them
    let existingRows: string[][] = [];
    try {
      const readUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Laporan Stok Opname'!A1:L5000`;
      const readRes = await fetch(readUrl, {
        headers: { Authorization: `Bearer ${accessToken}` }
      });
      if (readRes.ok) {
        const d = await readRes.json();
        existingRows = d.values || [];
      }
    } catch (e) {
      console.warn("Could not read previous stock opname rows:", e);
    }

    const headers = [
      "Periode Bulan", 
      "Petugas Opname", 
      "ID Bahan", 
      "Nama Bahan Baku", 
      "Stok Awal", 
      "Pembelian/Masuk", 
      "Bahan Terpakai", 
      "Sisa di Bar", 
      "Waste / Loss", 
      "Catatan Loss", 
      "Nilai Loss (Rp)", 
      "Waktu Update"
    ];

    // Filter out rows for the current month
    const preservedRows = existingRows.length > 1 
      ? existingRows.slice(1).filter(r => r && r[0] && r[0].trim() !== month)
      : [];

    const processedIds = new Set<string>();

    const newMonthRows = masterItems.map(item => {
      processedIds.add(item.id);
      const entry = entries[item.id] || {
        stokAwal: 0,
        stokMasuk: 0,
        terpakai: 0,
        sisaDiBar: 0,
        wasteLoss: 0,
        catatanLoss: ''
      };

      const hargaSatuan = item.hargaSatuan || (item.hargaBeli && item.satuanBeli ? item.hargaBeli / (parseFloat(item.satuanBeli) || 1) : 0);
      const nilaiLoss = Math.round((entry.wasteLoss || 0) * (hargaSatuan || 0));

      return [
        month,
        petugas || 'Barista Leader',
        item.id,
        item.namaBahan,
        String(entry.stokAwal || 0),
        String(entry.stokMasuk || 0),
        String(entry.terpakai || 0),
        String(entry.sisaDiBar || 0),
        String(entry.wasteLoss || 0),
        entry.catatanLoss || '',
        String(nilaiLoss),
        new Date().toISOString()
      ];
    });

    // Also include any custom entries in `entries` that might not be in masterItems
    Object.entries(entries).forEach(([k, entry]: [string, any]) => {
      if (!processedIds.has(k) && entry) {
        newMonthRows.push([
          month,
          petugas || 'Barista Leader',
          k,
          entry.namaBahan || k,
          String(entry.stokAwal || 0),
          String(entry.stokMasuk || 0),
          String(entry.terpakai || 0),
          String(entry.sisaDiBar || 0),
          String(entry.wasteLoss || 0),
          entry.catatanLoss || '',
          String(entry.nilaiLoss || 0),
          new Date().toISOString()
        ]);
      }
    });

    const combinedRows = [headers, ...preservedRows, ...newMonthRows];

    // Clear and rewrite tab
    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Laporan Stok Opname'!A1:L5000:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Laporan Stok Opname'!A1:L${combinedRows.length}?valueInputOption=USER_ENTERED`;
    const writeRes = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: combinedRows })
    });

    if (!writeRes.ok) {
      console.error("Failed to write stock opname to sheet:", await writeRes.text());
      return false;
    }

    return true;
  } catch (error) {
    console.error("Error saving stock opname to sheet:", error);
    return false;
  }
}

// --- JADWAL BARISTA & TIM SYNC ---

// Fetch schedules from 'Jadwal Barista' sheet
export async function fetchBaristaScheduleFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<BaristaScheduleEntry[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: BaristaScheduleEntry[] }>('barista_schedule'),
      fetchSheetRowsWithFallback(spreadsheetId, "Jadwal Barista", "'Jadwal Barista'!A1:K4000", accessToken)
    ]);

    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      return cloudSlot.items;
    }

    if (!rows || rows.length <= 1) return null;

    const schedules: BaristaScheduleEntry[] = [];
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[1] || !row[3]) continue; // needs date and baristaId

      const rawDate = normalizeDateString(row[1]);
      if (!rawDate) continue;

      const baristaId = (row[3] || '').trim();
      const shiftId = (row[5] || '').trim();
      const rawStatus = (row[8] || 'scheduled').trim().toLowerCase();
      
      let status: ShiftScheduleStatus = 'scheduled';
      if (rawStatus === 'hadir') status = 'hadir';
      else if (rawStatus === 'libur' || rawStatus === 'off') status = 'libur';
      else if (rawStatus === 'izin') status = 'izin';
      else if (rawStatus === 'sakit') status = 'sakit';
      else if (rawStatus === 'lembur') status = 'lembur';

      const entryId = row[0] && row[0].trim() !== '' ? row[0].trim() : `sched-${baristaId}-${rawDate}`;

      schedules.push({
        id: entryId,
        date: rawDate,
        baristaId,
        shiftId: shiftId || 'shift-pagi',
        status,
        notes: row[9] || ''
      });
    }

    return schedules.length > 0 ? schedules : null;
  } catch (error) {
    console.error("Error fetching barista schedule from sheet:", error);
    return null;
  }
}

// Save schedules to 'Jadwal Barista' sheet
export async function saveBaristaScheduleToSheet(
  spreadsheetId: string,
  scheduleEntries: BaristaScheduleEntry[],
  baristas: Barista[],
  shifts: ShiftMaster[],
  accessToken: string
): Promise<void> {
  try {
    await saveCloudSlot('barista_schedule', { items: scheduleEntries });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, "Jadwal Barista", accessToken);

    const headers = ["ID Entry", "Tanggal", "Hari", "Barista ID", "Nama Barista", "Shift ID", "Nama Shift", "Jam Kerja", "Status Shift", "Catatan", "Waktu Sync"];
    const rows = [
      headers,
      ...scheduleEntries.map(e => {
        const b = baristas.find((bar: any) => bar.id === e.baristaId);
        const s = shifts.find((sh: any) => sh.id === e.shiftId);
        const jam = s ? `${s.startTime} - ${s.endTime}` : '-';

        return [
          e.id,
          e.date,
          '',
          e.baristaId,
          b ? b.name : '-',
          e.shiftId,
          s ? s.name : '-',
          jam,
          e.status || 'scheduled',
          e.notes || '',
          new Date().toISOString()
        ];
      })
    ];

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Jadwal Barista'!A1:K4000:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Jadwal Barista'!A1:K${rows.length}?valueInputOption=USER_ENTERED`;
    await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });
  } catch (error) {
    console.error("Error saving barista schedule to sheet:", error);
    throw error;
  }
}

// Fetch baristas list from 'Master Tim Barista' sheet
export async function fetchBaristasFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<Barista[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: Barista[] }>('baristas'),
      fetchSheetRowsWithFallback(spreadsheetId, "Master Tim Barista", "'Master Tim Barista'!A1:P200", accessToken)
    ]);

    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      return cloudSlot.items;
    }

    if (!rows || rows.length <= 1) return null;

    const baristas: Barista[] = [];
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[0] || !row[1]) continue;

      const rawRole = (row[3] || 'Barista').trim() as BaristaRole;
      const isActive = row[6] === undefined || row[6] === '' || row[6] === 'Aktif' || row[6] === 'true' || row[6] === '1';

      baristas.push({
        id: row[0].trim(),
        name: row[1].trim(),
        nickname: row[2] ? row[2].trim() : undefined,
        role: rawRole,
        phone: row[4] ? row[4].trim() : '',
        color: row[5] ? row[5].trim() : 'amber',
        isActive,
        joinDate: normalizeDateString(row[7]) || undefined,
        monthlySalary: parseSheetNumber(row[8]),
        positionAllowance: parseSheetNumber(row[9]),
        dailySalary: parseSheetNumber(row[10]),
        annualIncreaseType: (row[11] === 'percentage' || row[11] === '%' ? 'percentage' : 'fixed'),
        annualIncreaseValue: parseSheetNumber(row[12]),
        overtimeRatePerHour: parseSheetNumber(row[13]),
        notes: row[14] || ''
      });
    }

    return baristas.length > 0 ? baristas : null;
  } catch (error) {
    console.error("Error fetching baristas from sheet:", error);
    return null;
  }
}

// Save baristas list to 'Master Tim Barista' sheet
export async function saveBaristasToSheet(
  spreadsheetId: string,
  baristas: Barista[],
  accessToken: string
): Promise<void> {
  try {
    await saveCloudSlot('baristas', { items: baristas });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, "Master Tim Barista", accessToken);

    const headers = [
      "ID Barista", 
      "Nama Lengkap", 
      "Panggilan", 
      "Jabatan / Role", 
      "No. Telepon / WhatsApp", 
      "Warna Label", 
      "Status Aktif", 
      "Tanggal Mulai Kerja", 
      "Gaji Pokok (Rp)", 
      "Tunjangan Jabatan (Rp)", 
      "Uang Harian / Kehadiran (Rp)", 
      "Tipe Kenaikan Gaji", 
      "Nilai Kenaikan / Tahun", 
      "Tarif Lembur / Jam (Rp)", 
      "Catatan", 
      "Waktu Update"
    ];

    const rows = [
      headers,
      ...baristas.map(b => [
        b.id,
        b.name,
        b.nickname || '',
        b.role || 'Barista',
        b.phone || '',
        b.color || 'amber',
        b.isActive ? 'Aktif' : 'Non-Aktif',
        b.joinDate || '',
        String(b.monthlySalary || 0),
        String(b.positionAllowance || 0),
        String(b.dailySalary || 0),
        b.annualIncreaseType || 'fixed',
        String(b.annualIncreaseValue || 0),
        String(b.overtimeRatePerHour || 0),
        b.notes || '',
        new Date().toISOString()
      ])
    ];

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Master Tim Barista'!A1:P200:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Master Tim Barista'!A1:P${rows.length}?valueInputOption=USER_ENTERED`;
    await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });
  } catch (error) {
    console.error("Error saving baristas to sheet:", error);
    throw error;
  }
}

// Fetch shift masters from 'Master Jam Shift' sheet
export async function fetchShiftsFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<ShiftMaster[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: ShiftMaster[] }>('shifts'),
      fetchSheetRowsWithFallback(spreadsheetId, "Master Jam Shift", "'Master Jam Shift'!A1:J100", accessToken)
    ]);

    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      return cloudSlot.items;
    }

    if (!rows || rows.length <= 1) return null;

    const shifts: ShiftMaster[] = [];
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[0] || !row[1]) continue;

      const isOff = row[7] === 'true' || row[7] === 'Libur' || row[7] === '1';

      shifts.push({
        id: row[0].trim(),
        name: row[1].trim(),
        shortCode: row[2] ? row[2].trim() : 'SHIFT',
        startTime: row[3] ? row[3].trim() : '07:00',
        endTime: row[4] ? row[4].trim() : '15:00',
        durationHours: parseFloat(row[5]) || 8,
        color: row[6] ? row[6].trim() : 'emerald',
        isOff,
        description: row[8] || ''
      });
    }

    return shifts.length > 0 ? shifts : null;
  } catch (error) {
    console.error("Error fetching shifts from sheet:", error);
    return null;
  }
}

// Save shift masters to 'Master Jam Shift' sheet
export async function saveShiftsToSheet(
  spreadsheetId: string,
  shifts: ShiftMaster[],
  accessToken: string
): Promise<void> {
  try {
    await saveCloudSlot('shifts', { items: shifts });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, "Master Jam Shift", accessToken);

    const headers = [
      "ID Shift", 
      "Nama Shift", 
      "Kode Singkat", 
      "Jam Mulai", 
      "Jam Selesai", 
      "Durasi (Jam)", 
      "Warna Label", 
      "Status Libur / Off", 
      "Keterangan", 
      "Waktu Update"
    ];

    const rows = [
      headers,
      ...shifts.map(s => [
        s.id,
        s.name,
        s.shortCode,
        s.startTime,
        s.endTime,
        String(s.durationHours || 0),
        s.color || 'emerald',
        s.isOff ? 'Libur' : 'Masuk',
        s.description || '',
        new Date().toISOString()
      ])
    ];

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Master Jam Shift'!A1:J100:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Master Jam Shift'!A1:J${rows.length}?valueInputOption=USER_ENTERED`;
    await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });
  } catch (error) {
    console.error("Error saving shifts to sheet:", error);
    throw error;
  }
}

// Save all Barista Schedule, Team & Shifts to Google Sheets in parallel
export async function saveFullBaristaDataToSheet(
  spreadsheetId: string,
  schedules: BaristaScheduleEntry[],
  baristas: Barista[],
  shifts: ShiftMaster[],
  accessToken: string
): Promise<void> {
  await Promise.all([
    saveBaristaScheduleToSheet(spreadsheetId, schedules, baristas, shifts, accessToken),
    saveBaristasToSheet(spreadsheetId, baristas, accessToken),
    saveShiftsToSheet(spreadsheetId, shifts, accessToken)
  ]);
}

// Fetch all Barista Schedule, Team & Shifts from Google Sheets in parallel
export async function fetchFullBaristaDataFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<{
  schedules: BaristaScheduleEntry[] | null;
  baristas: Barista[] | null;
  shifts: ShiftMaster[] | null;
}> {
  const [schedules, baristas, shifts] = await Promise.all([
    fetchBaristaScheduleFromSheet(spreadsheetId, accessToken),
    fetchBaristasFromSheet(spreadsheetId, accessToken),
    fetchShiftsFromSheet(spreadsheetId, accessToken)
  ]);

  return { schedules, baristas, shifts };
}

// --- CATATAN & AGENDA KALENDER SYNC ---
export async function fetchCalendarNotesFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<CalendarNoteActivity[] | null> {
  if (!spreadsheetId) return null;

  try {
    const cloudSlot = await loadCloudSlot<{ items?: CalendarNoteActivity[] }>('calendar_notes');
    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      return cloudSlot.items;
    }

    // 1. Discover actual sheet titles from spreadsheet metadata if live OAuth token is present
    let detectedTab: string | null = null;
    const tabCandidates = ["Catatan & Agenda Kalender", "Catatan & Agenda", "Agenda Kalender", "Catatan Kalender", "Agenda"];

    if (accessToken && !accessToken.endsWith('-local-token')) {
      try {
        const metaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties.title`;
        const metaRes = await fetch(metaUrl, {
          headers: { Authorization: `Bearer ${accessToken}` }
        });
        if (metaRes.ok) {
          const metaData = await metaRes.json();
          const sheetList = (metaData.sheets || []).map((s: any) => s.properties?.title as string).filter(Boolean);
          for (const cand of tabCandidates) {
            const found = sheetList.find(t => t.trim().toLowerCase() === cand.toLowerCase());
            if (found) {
              detectedTab = found;
              break;
            }
          }
          if (!detectedTab) {
            const partialMatch = sheetList.find(t => /catatan|agenda|kalender/i.test(t));
            if (partialMatch) detectedTab = partialMatch;
          }
        }
      } catch (metaErr) {
        console.warn("Could not query spreadsheet metadata for calendar notes:", metaErr);
      }
    }

    const tabToQuery = detectedTab || "Catatan & Agenda Kalender";
    const range = `'${tabToQuery}'!A1:P2500`;
    const rows = await fetchSheetRowsWithFallback(spreadsheetId, tabToQuery, range, accessToken);
    if (!rows || rows.length <= 1) return null;

    const activities: CalendarNoteActivity[] = [];
    const validCategories: ActivityCategory[] = [
      'Operasional',
      'Maintenance & Alat',
      'Restock / Belanja',
      'Event & Acara Cafe',
      'Promo & Marketing',
      'Pembayaran & Tagihan',
      'Kebersihan & Sanitasi',
      'Rapat & Evaluasi',
      'Lain-lain'
    ];

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[1] && !row[2]) continue;

      const rawId = (row[0] || '').trim();
      const id = rawId && rawId.toLowerCase() !== 'id agenda' ? rawId : `act-sheet-${i}-${Date.now()}`;
      
      const rawDate = (row[1] || '').trim();
      const tanggal = normalizeDateString(rawDate) || rawDate;
      const judul = (row[2] || '').trim();
      if (!judul) continue;

      // Category
      const rawCat = (row[3] || '').trim();
      const matchedCat = validCategories.find(c => c.toLowerCase() === rawCat.toLowerCase());
      const kategori: ActivityCategory = matchedCat || 'Operasional';

      // Priority
      const rawPri = (row[4] || '').trim().toLowerCase();
      let prioritas: ActivityPriority = 'sedang';
      if (rawPri.includes('urgent') || rawPri.includes('mendesak')) prioritas = 'urgent';
      else if (rawPri.includes('tinggi') || rawPri.includes('high')) prioritas = 'tinggi';
      else if (rawPri.includes('rendah') || rawPri.includes('low')) prioritas = 'rendah';

      // Time
      const rawStart = (row[5] || '').trim();
      const waktuMulai = rawStart && rawStart !== '-' ? rawStart : undefined;
      const rawEnd = (row[6] || '').trim();
      const waktuSelesai = rawEnd && rawEnd !== '-' ? rawEnd : undefined;

      // PIC & Location
      const rawPic = (row[7] || '').trim();
      const penanggungJawab = rawPic && rawPic !== '-' ? rawPic : undefined;
      const rawLoc = (row[8] || '').trim();
      const lokasi = rawLoc && rawLoc !== '-' ? rawLoc : undefined;

      // Nominal Estimasi
      const nominalEstimasi = parseSheetNumber(row[9]);

      // Status
      const rawStatus = (row[10] || '').trim().toLowerCase();
      const isCompleted = rawStatus === 'selesai' || rawStatus === 'done' || rawStatus === 'yes' || rawStatus === 'true' || rawStatus === '1';

      // H-1 & Hari H
      const rawH1 = (row[11] || '').trim().toLowerCase();
      const ingatkanH1 = !(rawH1 === 'tidak' || rawH1 === 'no' || rawH1 === 'false' || rawH1 === '0');

      const rawHariH = (row[12] || '').trim().toLowerCase();
      const ingatkanHariH = !(rawHariH === 'tidak' || rawHariH === 'no' || rawHariH === 'false' || rawHariH === '0');

      // Notes & Timestamps
      const deskripsi = row[13] || '';
      const rawCompletedAt = (row[14] || '').trim();
      const completedAt = rawCompletedAt && rawCompletedAt !== '-' ? rawCompletedAt : undefined;
      const createdAt = (row[15] || '').trim() || new Date().toISOString();

      activities.push({
        id,
        tanggal,
        judul,
        kategori,
        prioritas,
        waktuMulai,
        waktuSelesai,
        penanggungJawab,
        lokasi,
        nominalEstimasi,
        isCompleted,
        ingatkanH1,
        ingatkanHariH,
        deskripsi,
        completedAt,
        createdAt
      });
    }

    return activities.length > 0 ? activities : null;
  } catch (error) {
    console.warn("Could not fetch calendar notes from sheet:", error);
    return null;
  }
}

export async function saveCalendarNotesToSheet(
  spreadsheetId: string,
  activities: CalendarNoteActivity[],
  accessToken: string
): Promise<void> {
  try {
    await saveCloudSlot('calendar_notes', { items: activities });
  } catch {}
  if (!spreadsheetId || !accessToken || accessToken.endsWith('-local-token')) return;

  try {
    await createCustomSheetTab(spreadsheetId, "Catatan & Agenda Kalender", accessToken);

    const headers = [
      "ID Agenda",
      "Tanggal",
      "Judul Catatan / Agenda",
      "Kategori",
      "Prioritas",
      "Jam Mulai",
      "Jam Selesai",
      "Penanggung Jawab / PIC",
      "Lokasi / Ruang",
      "Estimasi Biaya (Rp)",
      "Status Selesai",
      "Ingatkan H-1",
      "Ingatkan Hari H",
      "Deskripsi / Checklist Detail",
      "Waktu Selesai",
      "Dibuat Pada"
    ];

    const rows = [
      headers,
      ...activities.map(a => [
        a.id,
        a.tanggal,
        a.judul,
        a.kategori || 'Operasional',
        a.prioritas || 'sedang',
        a.waktuMulai || '-',
        a.waktuSelesai || '-',
        a.penanggungJawab || '-',
        a.lokasi || '-',
        String(a.nominalEstimasi || 0),
        a.isCompleted ? 'Selesai' : 'Belum Selesai',
        a.ingatkanH1 !== false ? 'Ya' : 'Tidak',
        a.ingatkanHariH !== false ? 'Ya' : 'Tidak',
        a.deskripsi || '',
        a.completedAt || '-',
        a.createdAt || new Date().toISOString()
      ])
    ];

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Catatan & Agenda Kalender'!A1:P2500:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    }).catch(() => null);

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'Catatan & Agenda Kalender'!A1:P${rows.length}?valueInputOption=USER_ENTERED`;
    const res = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });

    if (!res.ok) {
      const err = await res.text();
      console.warn(`Gagal menyimpan catatan & agenda ke spreadsheet: ${err}`);
    }
  } catch (error) {
    console.warn("Could not save calendar notes to sheet:", error);
  }
}

// Helper to convert 0-based column index to spreadsheet column letter (0 -> A, 1 -> B, ..., 25 -> Z, 26 -> AA)
export function columnIndexToLetter(colIndex: number): string {
  let temp = colIndex;
  let letter = '';
  while (temp >= 0) {
    letter = String.fromCharCode((temp % 26) + 65) + letter;
    temp = Math.floor(temp / 26) - 1;
  }
  return letter;
}

// --- BAHAN YANG HARUS DIBELANJAKAN (SHEET 4 / SHOPPING LIST) SYNC ---
export async function fetchShoppingListFromSheet4(
  spreadsheetId: string,
  accessToken: string
): Promise<{ items: ShoppingIngredientItem[]; actualTabName: string; statusColIndex?: number } | null> {
  try {
    // 1. Discover actual sheet titles from spreadsheet metadata if live OAuth token is present
    let detectedTab: string | null = null;
    const candidateTabNames = ["Sheet 4", "Sheet4", "sheet 4", "sheet4", "Bahan yang Harus Dibelanjakan", "Bahan Belanja", "Daftar Belanja"];

    const hasValidOAuth = Boolean(accessToken && !accessToken.endsWith('-local-token'));

    if (hasValidOAuth) {
      try {
        const metaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties.title`;
        const metaRes = await fetch(metaUrl, {
          headers: { Authorization: `Bearer ${accessToken}` }
        });
        if (metaRes.ok) {
          const metaData = await metaRes.json();
          const sheetList = (metaData.sheets || []).map((s: any) => s.properties?.title as string).filter(Boolean);
          
          // Check for exact / loose match with Sheet 4
          for (const cand of candidateTabNames) {
            const found = sheetList.find(t => t.trim().toLowerCase() === cand.toLowerCase());
            if (found) {
              detectedTab = found;
              break;
            }
          }

          // If not found yet, check if any tab has 'sheet 4' or 'sheet4' in its name
          if (!detectedTab) {
            const matchSheet4 = sheetList.find(t => /sheet\s*4/i.test(t));
            if (matchSheet4) detectedTab = matchSheet4;
          }

          // If still not found, check if 4th sheet exists (index 3) and user meant the 4th tab
          if (!detectedTab && sheetList.length >= 4) {
            const fourthSheet = sheetList[3];
            if (fourthSheet && !['Sheet1', 'Kategori', 'Catalog Menu', 'Bahan Baku & Resep'].includes(fourthSheet)) {
              detectedTab = fourthSheet;
            }
          }
        }
      } catch (e) {
        console.warn("Could not query spreadsheet metadata for Sheet 4:", e);
      }
    }

    const tabToQuery = detectedTab || "Sheet 4";
    const range = `'${tabToQuery}'!A1:Z1000`;

    // 2. Query values with fallback to public CSV if no OAuth token
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: ShoppingIngredientItem[]; actualTabName?: string; statusByName?: Record<string, ShoppingStatus> }>('shopping_list'),
      fetchSheetRowsWithFallback(spreadsheetId, tabToQuery, range, accessToken)
    ]);
    if (!rows || rows.length === 0) {
      if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
        return { items: cloudSlot.items, actualTabName: cloudSlot.actualTabName || tabToQuery };
      }
      return null;
    }

    let formulaRows: string[][] = [];
    if (hasValidOAuth) {
      try {
        const formulaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(range)}?valueRenderOption=FORMULA`;
        const formulaRes = await fetch(formulaUrl, { headers: { Authorization: `Bearer ${accessToken}` } }).catch(() => null);
        if (formulaRes && formulaRes.ok) {
          const fData = await formulaRes.json();
          formulaRows = fData.values || [];
        }
      } catch {}
    }

    // 3. Target Sheet 4 Kolom C (index 2) as primary ingredient/shopping column,
    // Kolom B (index 1) as Tanggal, and Kolom L (index 11) as Status
    const colTanggal = 1; // Kolom B
    const colNama = 2;    // Kolom C
    let colStatus = 11;   // Kolom L

    const headerRow = rows[0] || [];
    headerRow.forEach((rawH, idx) => {
      const h = (rawH || '').trim().toLowerCase();
      if (h && (h.includes('status') || h.includes('selesai'))) {
        colStatus = idx;
      }
    });

    const headerC = String(headerRow[colNama] || '').trim().toLowerCase();
    const firstRowIsHeader =
      headerC.includes('nama') ||
      headerC.includes('bahan') ||
      headerC.includes('barang') ||
      headerC.includes('daftar') ||
      headerC.includes('item');
    const startRowIndex = firstRowIsHeader ? 1 : 0;

    // Check if column Tanggal or Kolom C is driven by formulas (such as =IMPORTRANGE(...))
    let isFormulaDrivenCol = false;
    for (let r = 0; r < Math.min(formulaRows.length, 30); r++) {
      const fRow = formulaRows[r] || [];
      const fTgl = String(fRow[colTanggal] || '');
      const fNama = String(fRow[colNama] || '');
      if (fTgl.startsWith('=') || fNama.startsWith('=')) {
        isFormulaDrivenCol = true;
        break;
      }
    }

    const cloudStatusByRowOrName = new Map<string, ShoppingStatus>();
    if (cloudSlot?.items && Array.isArray(cloudSlot.items)) {
      cloudSlot.items.forEach(ci => {
        if (ci?.namaBahan && ci?.status) {
          cloudStatusByRowOrName.set(`${ci.tanggal || ''}::${ci.namaBahan.trim().toLowerCase()}`, ci.status);
        }
      });
    }

    const items: ShoppingIngredientItem[] = [];

    for (let i = startRowIndex; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.length === 0) continue;

      // Ambil data HANYA dari Sheet 4 Kolom C (index 2)
      const rawNama = String(row[colNama] || '').trim();
      if (!rawNama || rawNama === '-') continue;

      const lowerNama = rawNama.toLowerCase();
      if (
        lowerNama === 'nama bahan' ||
        lowerNama === 'nama barang' ||
        lowerNama.startsWith('tidak ada') ||
        lowerNama.includes('stok aman') ||
        lowerNama === 'aman' ||
        lowerNama === 'nihil' ||
        lowerNama === 'kosong'
      ) {
        continue;
      }

      // Tanggal dari Kolom B
      const rawTgl = String(row[colTanggal] || '').trim();
      const tanggal = normalizeDateString(rawTgl) || (rawTgl || new Date().toISOString().split('T')[0]);

      // Status dari Kolom L (index 11)
      const rawStat = String(row[colStatus] || '').trim().toLowerCase();
      let status: ShoppingStatus = 'perlu_dibeli';
      if (rawStat.includes('sudah') || rawStat.includes('selesai') || rawStat.includes('done') || rawStat.includes('lunas') || rawStat.includes('dibeli')) {
        status = 'sudah_dibeli';
      } else if (rawStat.includes('pesan') || rawStat.includes('order') || rawStat.includes('otw') || rawStat.includes('proses')) {
        status = 'sedang_dipesan';
      } else if (rawStat.includes('batal') || rawStat.includes('cancel')) {
        status = 'dibatalkan';
      } else {
        const cloudStat = cloudStatusByRowOrName.get(`${tanggal}::${lowerNama}`);
        if (cloudStat) status = cloudStat;
      }

      let prioritas: ShoppingUrgency = 'sedang';
      if (lowerNama.includes('habis') || lowerNama.includes('urgent') || lowerNama.includes('segera')) {
        prioritas = 'urgent';
      } else if (lowerNama.includes('sedikit') || lowerNama.includes('menipis') || lowerNama.includes('sisa')) {
        prioritas = 'tinggi';
      }

      items.push({
        id: `shop-row-${i + 1}`,
        tanggal,
        namaBahan: rawNama,
        kategori: 'Sheet 4 (Kolom C)',
        jumlah: 1,
        satuan: 'item',
        estimasiHarga: 0,
        estimasiTotal: 0,
        supplier: '',
        prioritas,
        status,
        catatan: '',
        checked: status === 'sudah_dibeli',
        sourceRowIndex: i + 1,
        statusColIndex: colStatus,
        isFormulaDriven: isFormulaDrivenCol
      });
    }

    // Urutkan baris terbaru (bawah sheet) di paling atas
    items.reverse();

    if (items.length > 0) {
      return { items, actualTabName: tabToQuery, statusColIndex: colStatus };
    }

    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      return { items: cloudSlot.items, actualTabName: cloudSlot.actualTabName || tabToQuery, statusColIndex: colStatus };
    }

    return { items, actualTabName: tabToQuery, statusColIndex: colStatus };
  } catch (error) {
    console.error("Error fetching shopping list from Sheet 4:", error);
    return null;
  }
}

// -------------------------------------------------------------
// UPDATE SINGLE SHOPPING ITEM STATUS DIRECTLY IN SHEET 4
// -------------------------------------------------------------
// CRITICAL: This targets ONLY the Status cell in the item's row.
// It NEVER modifies or clears Column Tanggal, Column Nama Bahan,
// or any =IMPORTRANGE(...) formula, ensuring zero data loss and
// keeping date and ingredient name 100% invariant when "Sudah Dibeli" is clicked.
export async function updateShoppingItemStatusInSheet4(
  spreadsheetId: string,
  item: ShoppingIngredientItem,
  newStatus: ShoppingStatus,
  accessToken: string,
  tabName = 'Sheet 4'
): Promise<boolean> {
  try {
    const existingCloud = await loadCloudSlot<{ items?: ShoppingIngredientItem[]; actualTabName?: string }>('shopping_list');
    if (existingCloud?.items && Array.isArray(existingCloud.items)) {
      const updatedItems = existingCloud.items.map(i =>
        (i.id === item.id || i.namaBahan === item.namaBahan)
          ? { ...i, status: newStatus, checked: newStatus === 'sudah_dibeli' }
          : i
      );
      await saveCloudSlot('shopping_list', { items: updatedItems, actualTabName: tabName });
    }
    if (!accessToken || accessToken.endsWith('-local-token')) {
      return true;
    }

    const statusText = newStatus === 'sudah_dibeli' ? 'Sudah Dibeli' : 
                       newStatus === 'sedang_dipesan' ? 'Sedang Dipesan' : 
                       newStatus === 'dibatalkan' ? 'Dibatalkan' : 'Perlu Dibeli';

    // 1. Discover actual sheet title from spreadsheet metadata
    let detectedTab = tabName;
    try {
      const metaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties.title`;
      const metaRes = await fetch(metaUrl, { headers: { Authorization: `Bearer ${accessToken}` } });
      if (metaRes.ok) {
        const metaData = await metaRes.json();
        const sheetList = (metaData.sheets || []).map((s: any) => s.properties?.title as string).filter(Boolean);
        const candidateTabNames = [tabName, "Sheet 4", "Sheet4", "sheet 4", "sheet4", "Bahan yang Harus Dibelanjakan", "Bahan Belanja", "Daftar Belanja"];
        for (const cand of candidateTabNames) {
          const found = sheetList.find(t => t.trim().toLowerCase() === cand.toLowerCase());
          if (found) {
            detectedTab = found;
            break;
          }
        }
      }
    } catch {}

    let targetRow = item.sourceRowIndex;
    let targetCol = item.statusColIndex;

    // 2. Query header row to locate or verify the Status column
    const headerRange = `'${detectedTab}'!A1:Z3`;
    const headerUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(headerRange)}?valueRenderOption=FORMATTED_VALUE`;
    const headerRes = await fetch(headerUrl, { headers: { Authorization: `Bearer ${accessToken}` } });
    
    let headerRow: string[] = [];
    if (headerRes.ok) {
      const hData = await headerRes.json();
      headerRow = hData.values?.[0] || [];
      const foundIdx = headerRow.findIndex((h: string) => {
        const s = (h || '').trim().toLowerCase();
        return s.includes('status') || s.includes('kondisi') || s.includes('selesai') || s.includes('keterangan status');
      });
      if (foundIdx >= 0) {
        targetCol = foundIdx;
      }
    }

    // 3. Fallback: If targetRow is unknown, match by namaBahan in the sheet
    if (!targetRow || targetRow < 1) {
      const scanRange = `'${detectedTab}'!A1:Z500`;
      const scanUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(scanRange)}`;
      const scanRes = await fetch(scanUrl, { headers: { Authorization: `Bearer ${accessToken}` } });
      if (scanRes.ok) {
        const sData = await scanRes.json();
        const sRows: string[][] = sData.values || [];
        for (let r = 0; r < sRows.length; r++) {
          const rowVals = sRows[r] || [];
          const matchesName = rowVals.some(v => v && v.toString().trim().toLowerCase() === item.namaBahan.trim().toLowerCase());
          if (matchesName) {
            targetRow = r + 1;
            break;
          }
        }
      }
    }

    if (!targetRow) {
      console.warn("Could not find matching row in Sheet 4 for item:", item.namaBahan);
      return false;
    }

    // If still no status column, create one at the end of the header row
    if (targetCol === undefined || targetCol < 0) {
      targetCol = Math.max(headerRow.length, 3);
      const colLet = columnIndexToLetter(targetCol);
      await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${encodeURIComponent(detectedTab)}'!${colLet}1?valueInputOption=USER_ENTERED`, {
        method: 'PUT',
        headers: { 'Authorization': `Bearer ${accessToken}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({ values: [['Status Belanja']] })
      });
    }

    // 4. Perform TARGETED single-cell update on the Status column cell
    // NEVER touches Column Tanggal or Column Nama Bahan or IMPORTRANGE formula!
    const colLetter = columnIndexToLetter(targetCol);
    const targetCell = `'${detectedTab}'!${colLetter}${targetRow}`;
    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(targetCell)}?valueInputOption=USER_ENTERED`;
    
    const updateRes = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: [[statusText]] })
    });

    if (!updateRes.ok) {
      const err = await updateRes.text();
      console.warn("Failed to update status cell in sheet:", err);
      return false;
    }

    return true;
  } catch (error) {
    console.error("Error updating shopping item status in Sheet 4:", error);
    return false;
  }
}

// -------------------------------------------------------------
// SAVE SHOPPING LIST TO SHEET 4 (SAFE & FORMULA-PRESERVING)
// -------------------------------------------------------------
// CRITICAL: NEVER calls :clear!
// Checks existing cells with valueRenderOption=FORMULA.
// Any cell with =IMPORTRANGE(...) or formula in Column Tanggal or
// Column Nama Bahan is preserved intact and NEVER overwritten with static values.
export async function saveShoppingListToSheet4(
  spreadsheetId: string,
  items: ShoppingIngredientItem[],
  accessToken: string,
  tabName = 'Sheet 4'
): Promise<void> {
  try {
    await saveCloudSlot('shopping_list', { items, actualTabName: tabName });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, tabName, accessToken);

    // Fetch existing values AND formulas to detect formulas and headers
    const range = `'${tabName}'!A1:Z1000`;
    const formulaUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(range)}?valueRenderOption=FORMULA`;
    let existingRows: string[][] = [];
    
    try {
      const fRes = await fetch(formulaUrl, { headers: { Authorization: `Bearer ${accessToken}` } });
      if (fRes.ok) {
        const fData = await fRes.json();
        existingRows = fData.values || [];
      }
    } catch {}

    // 1. IF SHEET IS COMPLETELY EMPTY: Initialize standard header and write items
    if (existingRows.length === 0) {
      const headers = [
        "ID",
        "Tanggal",
        "Nama Bahan / Barang",
        "Kategori",
        "Jumlah Butuh",
        "Satuan",
        "Sisa Stok Saat Ini",
        "Stok Minimum Aman",
        "Estimasi Total Biaya (Rp)",
        "Supplier / Toko Langganan",
        "Prioritas / Urgensi",
        "Status Belanja",
        "Catatan / Spesifikasi",
        "Waktu Terakhir Diperbarui"
      ];

      const rows = [
        headers,
        ...items.map(item => [
          item.id,
          item.tanggal || new Date().toISOString().split('T')[0],
          item.namaBahan,
          item.kategori || 'Minuman',
          String(item.jumlah || 1),
          item.satuan || 'pcs',
          item.sisaStok !== undefined ? String(item.sisaStok) : '-',
          item.stokMinimum !== undefined ? String(item.stokMinimum) : '-',
          String(item.estimasiTotal || 0),
          item.supplier || '',
          item.prioritas === 'urgent' ? 'Mendesak / Urgent' : item.prioritas === 'tinggi' ? 'Tinggi' : item.prioritas === 'sedang' ? 'Sedang' : 'Rendah',
          item.status === 'sudah_dibeli' ? 'Sudah Dibeli' : item.status === 'sedang_dipesan' ? 'Sedang Dipesan' : item.status === 'dibatalkan' ? 'Dibatalkan' : 'Perlu Dibeli',
          item.catatan || '',
          new Date().toISOString()
        ])
      ];

      const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabName}'!A1:N${rows.length}?valueInputOption=USER_ENTERED`;
      const res = await fetch(writeUrl, {
        method: 'PUT',
        headers: {
          'Authorization': `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({ values: rows })
      });

      if (!res.ok) {
        const err = await res.text();
        throw new Error(`Gagal menyimpan daftar belanja bahan ke ${tabName}: ${err}`);
      }
      return;
    }

    // 2. IF SHEET HAS EXISTING ROWS / HEADERS / FORMULAS:
    // DO NOT CLEAR THE SHEET! That was destroying the user's IMPORTRANGE formula.
    // Detect which columns have formulas
    const formulaColumns = new Set<number>();
    for (let r = 0; r < Math.min(existingRows.length, 50); r++) {
      const row = existingRows[r] || [];
      for (let c = 0; c < row.length; c++) {
        const val = String(row[c] || '');
        if (val.startsWith('=')) {
          formulaColumns.add(c);
        }
      }
    }

    // Detect column indices in existing header (row 0)
    const headerRow = existingRows[0] || [];
    let colStatus = -1;
    let colCatatan = -1;

    headerRow.forEach((rawH, idx) => {
      const h = (rawH || '').trim().toLowerCase();
      if (!h) return;
      if (colStatus === -1 && (h.includes('status') || h.includes('kondisi') || h.includes('selesai') || h.includes('keterangan status'))) colStatus = idx;
      if (colCatatan === -1 && (h.includes('catatan') || h.includes('keterangan') || h.includes('note'))) colCatatan = idx;
    });

    if (colStatus === -1) {
      colStatus = Math.max(headerRow.length, 3);
      const colLet = columnIndexToLetter(colStatus);
      await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabName}'!${colLet}1?valueInputOption=USER_ENTERED`, {
        method: 'PUT',
        headers: { 'Authorization': `Bearer ${accessToken}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({ values: [['Status Belanja']] })
      });
    }

    // Update row by row ONLY editable non-formula columns
    // Column Tanggal and Column Nama Bahan are 100% UNTOUCHED
    for (const item of items) {
      if (item.sourceRowIndex && item.sourceRowIndex > 0) {
        const rowIdx = item.sourceRowIndex;
        const statusText = item.status === 'sudah_dibeli' ? 'Sudah Dibeli' : 
                           item.status === 'sedang_dipesan' ? 'Sedang Dipesan' : 
                           item.status === 'dibatalkan' ? 'Dibatalkan' : 'Perlu Dibeli';
        
        // Update status cell in Google Sheets
        const statusLetter = columnIndexToLetter(colStatus);
        await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabName}'!${statusLetter}${rowIdx}?valueInputOption=USER_ENTERED`, {
          method: 'PUT',
          headers: { 'Authorization': `Bearer ${accessToken}`, 'Content-Type': 'application/json' },
          body: JSON.stringify({ values: [[statusText]] })
        });

        // If catatan is present and colCatatan is not formula-driven
        if (colCatatan >= 0 && !formulaColumns.has(colCatatan) && item.catatan !== undefined) {
          const catLetter = columnIndexToLetter(colCatatan);
          await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabName}'!${catLetter}${rowIdx}?valueInputOption=USER_ENTERED`, {
            method: 'PUT',
            headers: { 'Authorization': `Bearer ${accessToken}`, 'Content-Type': 'application/json' },
            body: JSON.stringify({ values: [[item.catatan || '']] })
          });
        }
      }
    }
  } catch (error) {
    console.error("Error saving shopping list to Sheet 4:", error);
    throw error;
  }
}

// =============================================================
// EMPLOYEE TASKS SYNC (TUGAS KARYAWAN)
// =============================================================

// Fetch employee tasks from 'Tugas Karyawan' tab in Google Sheets
export async function fetchEmployeeTasksFromSheet(
  spreadsheetId: string,
  accessToken: string,
  tabName = 'Tugas Karyawan'
): Promise<EmployeeTask[] | null> {
  try {
    const [cloudSlot, rows] = await Promise.all([
      loadCloudSlot<{ items?: EmployeeTask[] }>('employee_tasks'),
      fetchSheetRowsWithFallback(spreadsheetId, tabName, `'${tabName}'!A1:K1000`, accessToken)
    ]);

    if (cloudSlot?.items && Array.isArray(cloudSlot.items)) {
      const cleanedCloud = stripDummyEmployeeTasks(cloudSlot.items);
      if (cleanedCloud.length !== cloudSlot.items.length) {
        saveCloudSlot('employee_tasks', { items: cleanedCloud }).catch(() => {});
      }
      if (cleanedCloud.length > 0) {
        return cleanedCloud;
      }
    }

    if (!rows) {
      return null;
    }
    if (rows.length <= 1) {
      return [];
    }

    const tasks: EmployeeTask[] = [];

    // Header expected:
    // [0]: ID, [1]: Tanggal, [2]: Nama Karyawan, [3]: Tugas, [4]: Shift, [5]: Gaji, [6]: Status, [7]: Prioritas, [8]: PIC, [9]: Catatan, [10]: Waktu Update
    for (let r = 1; r < rows.length; r++) {
      const row = rows[r];
      if (!row || row.length === 0) continue;

      const id = row[0] || `task-${r}`;
      const rawTanggal = row[1] || '';
      const tanggalPelaksanaan = normalizeDateString(rawTanggal) || String(rawTanggal).trim();
      const nama = row[2] || '';
      const tugas = row[3] || '';

      // Skip empty ghost rows
      if (!nama && !tugas) continue;

      const shift = (row[4] as any) || 'Pagi';
      const gaji = parseSheetNumber(row[5]);
      
      const rawStatus = (row[6] || '').trim();
      let status: EmployeeTask['status'] = 'Belum Dikerjakan';
      if (rawStatus.toLowerCase().includes('selesai') || rawStatus.toLowerCase().includes('done')) {
        status = 'Selesai';
      } else if (rawStatus.toLowerCase().includes('sedang') || rawStatus.toLowerCase().includes('progress')) {
        status = 'Sedang Berjalan';
      } else if (rawStatus.toLowerCase().includes('tunda') || rawStatus.toLowerCase().includes('delay')) {
        status = 'Ditunda';
      }

      const rawPrioritas = (row[7] || '').trim();
      let prioritas: EmployeeTask['prioritas'] = 'Sedang';
      if (rawPrioritas.toLowerCase().includes('tinggi') || rawPrioritas.toLowerCase().includes('high')) {
        prioritas = 'Tinggi';
      } else if (rawPrioritas.toLowerCase().includes('urgent') || rawPrioritas.toLowerCase().includes('darurat')) {
        prioritas = 'Urgent';
      } else if (rawPrioritas.toLowerCase().includes('rendah') || rawPrioritas.toLowerCase().includes('low')) {
        prioritas = 'Rendah';
      }

      const penanggungJawab = row[8] || '-';
      const catatan = row[9] || '';
      const updatedAt = row[10] || new Date().toISOString();

      tasks.push({
        id,
        nama,
        gaji,
        tugas,
        tanggalPelaksanaan: tanggalPelaksanaan || new Date().toISOString().split('T')[0],
        shift,
        status,
        prioritas,
        penanggungJawab,
        catatan,
        updatedAt,
        sourceRowIndex: r + 1
      });
    }

    return stripDummyEmployeeTasks(tasks);
  } catch (error) {
    console.error("Error fetching employee tasks from sheet:", error);
    return null;
  }
}

// Save all employee tasks to 'Tugas Karyawan' tab in Google Sheets
export async function saveEmployeeTasksToSheet(
  spreadsheetId: string,
  tasks: EmployeeTask[],
  accessToken: string,
  tabName = 'Tugas Karyawan'
): Promise<void> {
  try {
    await saveCloudSlot('employee_tasks', { items: tasks });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, tabName, accessToken);

    const headers = [
      "ID",
      "Tanggal Pelaksanaan",
      "Nama Karyawan",
      "Tugas / Pekerjaan",
      "Shift / Waktu",
      "Gaji / Upah (Rp)",
      "Status",
      "Prioritas",
      "PIC / Penanggung Jawab",
      "Catatan / Evaluasi",
      "Waktu Terakhir Diperbarui"
    ];

    const rows = [
      headers,
      ...tasks.map(t => [
        t.id,
        t.tanggalPelaksanaan,
        t.nama,
        t.tugas,
        t.shift || '-',
        String(t.gaji || 0),
        t.status,
        t.prioritas || 'Sedang',
        t.penanggungJawab || '-',
        t.catatan || '',
        t.updatedAt || new Date().toISOString()
      ])
    ];

    // Clear range first to avoid leftover rows
    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabName}'!A1:K1000:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });

    const writeUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${tabName}'!A1:K${rows.length}?valueInputOption=USER_ENTERED`;
    const res = await fetch(writeUrl, {
      method: 'PUT',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: rows })
    });

    if (!res.ok) {
      const err = await res.text();
      throw new Error(`Gagal menyimpan data tugas karyawan ke ${tabName}: ${err}`);
    }
  } catch (error) {
    console.error("Error saving employee tasks to sheet:", error);
    throw error;
  }
}

// Append a single new task row to 'Tugas Karyawan'
export async function appendEmployeeTaskToSheet(
  spreadsheetId: string,
  task: EmployeeTask,
  accessToken: string,
  tabName = 'Tugas Karyawan'
): Promise<void> {
  try {
    const existing = await loadCloudSlot<{ items?: EmployeeTask[] }>('employee_tasks');
    const cleanedExisting = Array.isArray(existing?.items) ? stripDummyEmployeeTasks(existing.items) : [];
    const list = [...cleanedExisting, task];
    await saveCloudSlot('employee_tasks', { items: list });
    if (!accessToken || accessToken.endsWith('-local-token')) return;

    await createCustomSheetTab(spreadsheetId, tabName, accessToken);

    const row = [
      task.id,
      task.tanggalPelaksanaan,
      task.nama,
      task.tugas,
      task.shift || '-',
      String(task.gaji || 0),
      task.status,
      task.prioritas || 'Sedang',
      task.penanggungJawab || '-',
      task.catatan || '',
      task.updatedAt || new Date().toISOString()
    ];

    const appendUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${encodeURIComponent(tabName)}'!A:K:append?valueInputOption=USER_ENTERED`;
    const res = await fetch(appendUrl, {
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: [row] })
    });

    if (!res.ok) {
      const err = await res.text();
      console.warn("Failed to append task to sheet:", err);
    }
  } catch (err) {
    console.error("Error appending employee task to sheet:", err);
  }
}

// ==========================================
// GLOBAL PERFORMANCE & FINANCIAL EVALUATION
// ==========================================

export interface GlobalPerformanceSnapshot {
  id: string;
  timestamp: string;
  timeframeMode: 'harian' | 'bulanan' | 'tahunan';
  periodLabel: string;
  omsetPenjualan: number;
  cashInflow: number;
  cashOutflow: number;
  netCashflow: number;
  totalFixedCost: number;
  totalDebtInstallment: number;
  totalCogs: number;
  operatingProfit: number;
  netProfit: number;
  netMarginPct: number;
  fixedCostRatioPct: number;
  status: string;
  aiSummary: string;
}

export async function saveGlobalPerformanceToSheet(
  spreadsheetId: string | null | undefined,
  snapshot: GlobalPerformanceSnapshot,
  accessToken: string | null | undefined,
  tabName = 'Evaluasi Kinerja Global'
): Promise<{ success: boolean; message: string }> {
  try {
    // 1. Save to cloud slot for cross-device persistence
    const existing = await loadCloudSlot<{ items?: GlobalPerformanceSnapshot[] }>('global_performance_evaluations');
    const existingItems = Array.isArray(existing?.items) ? existing.items : [];
    const updatedItems = [snapshot, ...existingItems.filter(item => item.id !== snapshot.id)].slice(0, 60);
    await saveCloudSlot('global_performance_evaluations', { items: updatedItems });

    // 2. Persist to local storage
    try {
      localStorage.setItem('aruskas_global_performance_records', JSON.stringify(updatedItems));
    } catch {}

    // Resolve effective token
    let effectiveToken = accessToken;
    if (!effectiveToken || effectiveToken.endsWith('-local-token')) {
      const shared = await getValidSharedAuthToken();
      if (shared) effectiveToken = shared;
    }

    if (!spreadsheetId || !effectiveToken || effectiveToken.endsWith('-local-token')) {
      return {
        success: true,
        message: 'Snapshot evaluasi berhasil disimpan ke sistem & Cloud! Untuk menyinkronkan langsung ke Google Sheets, silakan login akun Google Anda di menu atas.'
      };
    }

    const headers = [
      "Waktu Simpan",
      "Mode Periode",
      "Label Periode",
      "Omset Penjualan (Rp)",
      "Arus Kas Masuk (Rp)",
      "Arus Kas Keluar (Rp)",
      "Arus Kas Bersih (Rp)",
      "Beban Biaya Tetap (Rp)",
      "Beban Cicilan Hutang (Rp)",
      "Estimasi HPP/COGS (Rp)",
      "Laba Bersih Setelah Beban (Rp)",
      "Margin Bersih (%)",
      "Rasio Beban Tetap (%)",
      "Status Kemampuan Kafe",
      "Ringkasan Analisis AI"
    ];

    const dataRow = [
      snapshot.timestamp,
      snapshot.timeframeMode.toUpperCase(),
      snapshot.periodLabel,
      String(snapshot.omsetPenjualan || 0),
      String(snapshot.cashInflow || 0),
      String(snapshot.cashOutflow || 0),
      String(snapshot.netCashflow || 0),
      String(snapshot.totalFixedCost || 0),
      String(snapshot.totalDebtInstallment || 0),
      String(snapshot.totalCogs || 0),
      String(snapshot.netProfit || 0),
      `${(snapshot.netMarginPct || 0).toFixed(1)}%`,
      `${(snapshot.fixedCostRatioPct || 0).toFixed(1)}%`,
      snapshot.status,
      (snapshot.aiSummary || '').replace(/\n+/g, ' ').slice(0, 500)
    ];

    // Attempt append with given token
    const attemptAppend = async (tok: string): Promise<{ ok: boolean; status: number; errorText?: string }> => {
      try {
        await createCustomSheetTab(spreadsheetId, tabName, tok);

        const checkUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${encodeURIComponent(tabName)}'!A1:O1`;
        let hasHeaders = false;
        try {
          const checkRes = await fetch(checkUrl, {
            headers: { Authorization: `Bearer ${tok}` }
          });
          if (checkRes.ok) {
            const checkData = await checkRes.json();
            hasHeaders = Array.isArray(checkData.values) && checkData.values.length > 0;
          } else if (checkRes.status === 401 || checkRes.status === 403) {
            return { ok: false, status: checkRes.status, errorText: 'Unauthorized' };
          }
        } catch {}

        const rowsToAppend = hasHeaders ? [dataRow] : [headers, dataRow];
        const appendUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/'${encodeURIComponent(tabName)}'!A:O:append?valueInputOption=USER_ENTERED`;
        const res = await fetch(appendUrl, {
          method: 'POST',
          headers: {
            'Authorization': `Bearer ${tok}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({ values: rowsToAppend })
        });

        if (!res.ok) {
          const err = await res.text();
          return { ok: false, status: res.status, errorText: err };
        }
        return { ok: true, status: 200 };
      } catch (e: any) {
        return { ok: false, status: 500, errorText: e?.message || 'Network error' };
      }
    };

    let result = await attemptAppend(effectiveToken);

    // If 401 / 403, attempt to resolve a refreshed token from shared server
    if (!result.ok && (result.status === 401 || result.status === 403)) {
      try {
        const freshTok = await getValidSharedAuthToken();
        if (freshTok && freshTok !== effectiveToken && !freshTok.endsWith('-local-token')) {
          result = await attemptAppend(freshTok);
        }
      } catch {}
    }

    if (!result.ok) {
      if (result.status === 401 || result.status === 403) {
        return {
          success: true,
          message: 'Snapshot evaluasi berhasil disimpan ke sistem & Cloud! Namun sesi login Google OAuth Anda telah kedaluwarsa (401). Silakan login ulang akun Google di menu atas untuk memperbarui sinkronisasi spreadsheet.'
        };
      }
      return {
        success: false,
        message: `Gagal menulis ke Google Sheets: ${result.errorText || 'Error API'}`
      };
    }

    return {
      success: true,
      message: `Evaluasi kinerja global berhasil disimpan ke tab Google Sheets '${tabName}'!`
    };
  } catch (err: any) {
    console.error("Error saving global performance to sheet:", err);
    return {
      success: false,
      message: err?.message || 'Gagal menyimpan snapshot ke Google Sheets.'
    };
  }
}

export async function fetchGlobalPerformanceFromSheet(
  _spreadsheetId?: string | null,
  _accessToken?: string | null
): Promise<GlobalPerformanceSnapshot[]> {
  try {
    const cloud = await loadCloudSlot<{ items?: GlobalPerformanceSnapshot[] }>('global_performance_evaluations');
    if (cloud?.items && Array.isArray(cloud.items) && cloud.items.length > 0) {
      return cloud.items;
    }
    const local = localStorage.getItem('aruskas_global_performance_records');
    if (local) {
      try {
        const parsed = JSON.parse(local);
        if (Array.isArray(parsed)) return parsed;
      } catch {}
    }
    return [];
  } catch {
    return [];
  }
}



// ============================================================================
// READ-ONLY REPORT: SHEET "JATAH HARIAN" (ABSENSI & JATAH BARISTA/STAF)
// ============================================================================
export interface JatahHarianRecord {
  id: string;
  timestamp: string;
  tanggal: string;       // Normalized YYYY-MM-DD
  tanggalRaw: string;    // Original DD/MM/YYYY
  nama: string;
  shift: string;         // Shift Pagi, Shift Sore, Manajemen, Tamu / Orang Lain, dll.
  ambilJatah: boolean;
  jatahMenu: string;     // Comma separated menu names or '-'
  jumlahPorsi: number;
  keterangan: string;
}

export async function fetchJatahHarianReportFromSheet(
  spreadsheetId: string,
  accessToken?: string | null
): Promise<JatahHarianRecord[]> {
  if (!spreadsheetId || spreadsheetId.startsWith('local_')) return [];

  try {
    const tabName = 'JATAH HARIAN';
    const rows = await fetchSheetRowsWithFallback(
      spreadsheetId,
      tabName,
      `'${tabName}'!A1:I3000`,
      accessToken
    );

    if (!rows || rows.length <= 1) return [];

    const headerRow = rows[0] || [];
    let idIdx = 0;
    let tsIdx = 1;
    let dateIdx = 2;
    let namaIdx = 3;
    let shiftIdx = 4;
    let ambilIdx = 5;
    let jatahIdx = 6;
    let porsiIdx = 7;
    let ketIdx = 8;

    headerRow.forEach((h: string, idx: number) => {
      const hl = (h || '').toLowerCase().trim();
      if (hl === 'id') idIdx = idx;
      else if (hl.includes('timestamp') || hl.includes('waktu')) tsIdx = idx;
      else if (hl.includes('tanggal') || hl.includes('date') || hl === 'tgl') dateIdx = idx;
      else if (hl.includes('nama') || hl.includes('barista')) namaIdx = idx;
      else if (hl.includes('shift') || hl.includes('absensi') || hl.includes('status')) shiftIdx = idx;
      else if (hl.includes('ambil')) ambilIdx = idx;
      else if (hl === 'jatah' || hl.includes('menu')) jatahIdx = idx;
      else if (hl.includes('jumlah') || hl.includes('porsi') || hl.includes('qty')) porsiIdx = idx;
      else if (hl.includes('keterangan') || hl.includes('catatan') || hl.includes('note')) ketIdx = idx;
    });

    const records: JatahHarianRecord[] = [];

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r || r.length === 0) continue;

      const tanggalRaw = (r[dateIdx] || '').trim();
      const nama = (r[namaIdx] || '').trim();
      if (!tanggalRaw && !nama) continue;

      const tanggal = normalizeDateString(tanggalRaw) || tanggalRaw;
      const ambilRaw = String(r[ambilIdx] || '').trim().toLowerCase();
      const ambilJatah = ambilRaw === 'true' || ambilRaw === 'ya' || ambilRaw === '1' || ambilRaw === 'yes';

      const jatahMenu = (r[jatahIdx] || '').trim();
      const jumlahPorsi = ambilJatah ? (Number(r[porsiIdx]) || (jatahMenu ? 1 : 0)) : 0;

      records.push({
        id: (r[idIdx] || `jh-${i}`).trim(),
        timestamp: (r[tsIdx] || '').trim(),
        tanggal,
        tanggalRaw,
        nama: nama || 'Tanpa Nama',
        shift: (r[shiftIdx] || '-').trim(),
        ambilJatah,
        jatahMenu: jatahMenu || (ambilJatah ? '-' : 'Tidak Ambil'),
        jumlahPorsi,
        keterangan: (r[ketIdx] || '').trim(),
      });
    }

    return records;
  } catch (error) {
    console.error('Error fetching JATAH HARIAN report from sheet:', error);
    return [];
  }
}

// --- STOK SNACK & FOOD (FREEZER) SYNC ---
const SNACK_FOOD_MASTER_TAB = 'Stok Snack & Food (Freezer)';
const SNACK_FOOD_LOG_TAB = 'Log Mutasi Snack & Food';

export async function fetchSnackFoodFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<SnackFoodStoreState | null> {
  if (!spreadsheetId) return null;

  try {
    const cloudSlot = await loadCloudSlot<SnackFoodStoreState>('snack_food_stock');
    if (cloudSlot?.items && Array.isArray(cloudSlot.items) && cloudSlot.items.length > 0) {
      return cloudSlot;
    }

    if (!accessToken || accessToken.endsWith('-local-token')) return null;

    const masterRows = await fetchSheetRowsWithFallback(spreadsheetId, SNACK_FOOD_MASTER_TAB, `'${SNACK_FOOD_MASTER_TAB}'!A1:L500`, accessToken);
    const items: SnackFoodItem[] = [];
    if (masterRows && masterRows.length > 1) {
      for (let i = 1; i < masterRows.length; i++) {
        const r = masterRows[i];
        if (!r || !r[1]) continue;
        items.push({
          id: (r[0] || `sf-${i}`).trim(),
          namaItem: String(r[1]).trim(),
          kategori: (['Snack', 'Food', 'Pastry', 'Titipan'].includes(String(r[2])) ? String(r[2]) : 'Snack') as SnackFoodCategory,
          linkedMenuName: r[3] ? String(r[3]).trim() : undefined,
          satuanMasuk: (r[4] || 'Pack').trim(),
          konversiPorsi: Number(r[5]) || 1,
          stokSistemPorsi: Number(r[6]) || 0,
          stokFisikTerakhir: r[7] !== '' && r[7] !== undefined ? Number(r[7]) : undefined,
          selisihTerakhir: r[8] !== '' && r[8] !== undefined ? Number(r[8]) : undefined,
          minStokPorsi: Number(r[9]) || 0,
          hppPerPorsi: Number(r[10]) || 0,
          expiredTerdekat: r[11] ? normalizeDateString(String(r[11])) || String(r[11]).trim() : undefined,
          updatedAt: new Date().toISOString()
        });
      }
    }

    const logRows = await fetchSheetRowsWithFallback(spreadsheetId, SNACK_FOOD_LOG_TAB, `'${SNACK_FOOD_LOG_TAB}'!A1:J1000`, accessToken);
    const logs: SnackFoodLog[] = [];
    if (logRows && logRows.length > 1) {
      for (let i = 1; i < logRows.length; i++) {
        const r = logRows[i];
        if (!r || !r[3]) continue;
        logs.push({
          id: (r[0] || `sf-log-${i}`).trim(),
          tanggalWaktu: String(r[1] || '').trim(),
          jenis: (['MASUK', 'TERJUAL', 'RUSAK_BASI', 'JATAH_STAF', 'OPNAME'].includes(String(r[2])) ? String(r[2]) : 'MASUK') as SnackFoodLogType,
          itemId: String(r[3] || '').trim(),
          namaItem: String(r[4] || '').trim(),
          qtyPorsi: Number(r[5]) || 0,
          nilaiModalRp: Number(r[6]) || 0,
          tglExpired: r[7] ? String(r[7]).trim() : undefined,
          catatan: r[8] ? String(r[8]).trim() : undefined,
          pic: r[9] ? String(r[9]).trim() : undefined
        });
      }
    }

    if (items.length === 0 && logs.length === 0) return null;
    return { items, logs, updatedAt: Date.now() };
  } catch (err) {
    console.warn('Gagal menarik Stok Snack & Food dari Google Sheets:', err);
    return null;
  }
}

export async function saveSnackFoodToSheet(
  spreadsheetId: string,
  state: SnackFoodStoreState,
  accessToken: string
): Promise<void> {
  try {
    await saveCloudSlot('snack_food_stock', state);
  } catch {}

  if (!spreadsheetId || !accessToken || accessToken.endsWith('-local-token')) return;

  try {
    await createCustomSheetTab(spreadsheetId, SNACK_FOOD_MASTER_TAB, accessToken);
    const masterHeaders = [
      'ID Item',
      'Nama Snack / Food',
      'Kategori',
      'Nama Menu Kasir (Auto Potong)',
      'Satuan Masuk',
      'Konversi (Porsi/Satuan)',
      'Stok Freezer (Porsi)',
      'Fisik Terakhir (Porsi)',
      'Selisih Terakhir',
      'Batas Min (Porsi)',
      'HPP / Porsi (Rp)',
      'Expired Terdekat'
    ];
    const masterRows = state.items.map(it => [
      it.id,
      it.namaItem,
      it.kategori,
      it.linkedMenuName || '',
      it.satuanMasuk,
      it.konversiPorsi,
      it.stokSistemPorsi,
      it.stokFisikTerakhir ?? '',
      it.selisihTerakhir ?? '',
      it.minStokPorsi,
      it.hppPerPorsi,
      it.expiredTerdekat || ''
    ]);
    await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(`'${SNACK_FOOD_MASTER_TAB}'!A1:L500`)}:clear`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });
    await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(`'${SNACK_FOOD_MASTER_TAB}'!A1`)}?valueInputOption=USER_ENTERED`, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: [masterHeaders, ...masterRows] })
    });

    await createCustomSheetTab(spreadsheetId, SNACK_FOOD_LOG_TAB, accessToken);
    const logHeaders = [
      'ID Log',
      'Tanggal & Waktu',
      'Jenis Mutasi',
      'ID Item',
      'Nama Snack / Food',
      'Qty (Porsi)',
      'Nilai Modal (Rp)',
      'Tgl Expired',
      'Catatan / Alasan',
      'PIC'
    ];
    const logRows = state.logs.slice(0, 800).map(l => [
      l.id,
      l.tanggalWaktu,
      l.jenis,
      l.itemId,
      l.namaItem,
      l.qtyPorsi,
      l.nilaiModalRp,
      l.tglExpired || '',
      l.catatan || '',
      l.pic || ''
    ]);
    await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(`'${SNACK_FOOD_LOG_TAB}'!A1:J1000`)}:clear`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` }
    });
    await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(`'${SNACK_FOOD_LOG_TAB}'!A1`)}?valueInputOption=USER_ENTERED`, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ values: [logHeaders, ...logRows] })
    });
  } catch (err) {
    console.warn('Gagal menyimpan Stok Snack & Food ke Google Sheets:', err);
  }
}

// --- FORM RESPONSES 2 (SISA STOK HARIAN VIA IMPORTRANGE) ---
export interface DailyRemainingStockRow {
  date: string; // YYYY-MM-DD
  values: Record<string, number>; // ingredient header -> remaining stock number
}

export async function fetchFormResponses2StockFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<{ tabName: string; headers: string[]; rows: DailyRemainingStockRow[] } | null> {
  if (!spreadsheetId) return null;

  let effectiveToken = accessToken;
  if (!effectiveToken || effectiveToken.endsWith('-local-token')) {
    const shared = await getValidSharedAuthToken();
    if (shared) effectiveToken = shared;
  }

  const tabCandidates = ['Form Responses 2', 'Sisa Stok Harian', 'Sisa Stok', 'Form Responses'];
  let detectedTab = 'Form Responses 2';

  if (effectiveToken && !effectiveToken.endsWith('-local-token')) {
    try {
      const metaRes = await fetch(
        `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}?fields=sheets.properties.title`,
        { headers: { Authorization: `Bearer ${effectiveToken}` } }
      );
      if (metaRes.ok) {
        const meta = await metaRes.json();
        const sheetList: string[] = (meta.sheets || []).map((s: any) => s.properties?.title).filter(Boolean);
        const exact = tabCandidates.find(c => sheetList.some(t => t.trim().toLowerCase() === c.toLowerCase()));
        if (exact) {
          detectedTab = sheetList.find(t => t.trim().toLowerCase() === exact.toLowerCase()) || exact;
        } else {
          const partial = sheetList.find(t => /form\s*responses\s*2|sisa\s*stok/i.test(t));
          if (partial) detectedTab = partial;
        }
      }
    } catch {
      // fallback to default tab name
    }
  }

  try {
    const values = await fetchSheetRowsWithFallback(
      spreadsheetId,
      detectedTab,
      `'${detectedTab}'!A1:AZ2000`,
      effectiveToken || ''
    );
    if (!values || values.length < 2) return null;

    const rawHeaders = values[0].map((h: any) => String(h || '').trim());
    // Prefer Timestamp (DD/MM/YYYY) over US-formatted Tanggal (M/D/YYYY)
    let dateIdx = rawHeaders.findIndex(h => /^timestamp$/i.test(h));
    if (dateIdx < 0) dateIdx = rawHeaders.findIndex(h => /^(tanggal|date|waktu)/i.test(h));
    if (dateIdx < 0) dateIdx = 0;

    // Check if sheet uses "Sisa <Nama Bahan>" columns (like Basco REPORT Form Responses 2)
    const hasSisaColumns = rawHeaders.some(h => /^sisa\s+/i.test(h) && !/^sisa\s+uang/i.test(h));
    const ignoredHeaderRegex = /^(no\.?|timestamp|tanggal|date|waktu|email|nama(\s+petugas|\s+barista)?|pic|petugas|shift|catatan|keterangan|status|omset|pengeluaran|pembayaran|uang\s+modal|dana\s+|upload\s+|nota\s+|laporan\s+|sisa\s+uang)/i;

    const ingredientCols: { idx: number; name: string }[] = [];
    rawHeaders.forEach((h, idx) => {
      if (idx === dateIdx || !h || ignoredHeaderRegex.test(h)) return;
      if (hasSisaColumns) {
        if (!/^sisa\s+/i.test(h)) return;
        const cleanName = h.replace(/^sisa\s+/i, '').trim();
        if (cleanName) ingredientCols.push({ idx, name: cleanName });
      } else {
        ingredientCols.push({ idx, name: h });
      }
    });

    const parseStockNum = (raw: any): number | null => {
      if (raw === undefined || raw === null) return null;
      const str = String(raw).trim();
      if (!str || str === '-') return null;
      const match = str.replace(/\./g, '').replace(',', '.').match(/-?\d+(\.\d+)?/);
      if (!match) return null;
      const num = parseFloat(match[0]);
      return isNaN(num) ? null : num;
    };

    const parseFormDate = (rawCell: any): string => {
      const s = String(rawCell || '').trim().split(' ')[0];
      if (!s) return '';
      // Handle DD/MM/YYYY vs M/D/YYYY safely
      const parts = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
      if (parts) {
        const p1 = parseInt(parts[1], 10);
        const p2 = parseInt(parts[2], 10);
        const y = parts[3];
        if (p1 > 12 && p2 <= 12) {
          return `${y}-${String(p2).padStart(2, '0')}-${String(p1).padStart(2, '0')}`;
        }
        if (p2 > 12 && p1 <= 12) {
          return `${y}-${String(p1).padStart(2, '0')}-${String(p2).padStart(2, '0')}`;
        }
        // Default DD/MM/YYYY (Indonesian Google Form Timestamp)
        return `${y}-${String(p2).padStart(2, '0')}-${String(p1).padStart(2, '0')}`;
      }
      return normalizeDateString(s);
    };

    const rows: DailyRemainingStockRow[] = [];
    for (let i = 1; i < values.length; i++) {
      const r = values[i];
      if (!r || r.length === 0) continue;
      const normDate = parseFormDate(r[dateIdx]);
      if (!normDate || !/^\d{4}-\d{2}-\d{2}$/.test(normDate)) continue;

      const rowVals: Record<string, number> = {};
      ingredientCols.forEach(col => {
        const val = parseStockNum(r[col.idx]);
        if (val !== null) {
          rowVals[col.name] = val;
        }
      });

      if (Object.keys(rowVals).length > 0) {
        rows.push({ date: normDate, values: rowVals });
      }
    }

    rows.sort((a, b) => a.date.localeCompare(b.date));
    return {
      tabName: detectedTab,
      headers: ingredientCols.map(c => c.name),
      rows
    };
  } catch (err) {
    console.warn('Gagal membaca Form Responses 2:', err);
    return null;
  }
}

// =========================================================================
// NOTES & KALKULATOR — GOOGLE SHEETS & CLOUD SYNC
// =========================================================================
export const NOTES_CALCULATOR_SHEET_TAB = 'Notes & Kalkulator';

export async function fetchNotesCalculatorFromSheet(
  spreadsheetId: string,
  accessToken: string
): Promise<NotesCalculatorStoreState | null> {
  try {
    const cloudSlot = await loadCloudSlot<NotesCalculatorStoreState>('notes_calculator');
    if (cloudSlot?.notes && Array.isArray(cloudSlot.notes) && cloudSlot.notes.length > 0) {
      return cloudSlot;
    }

    if (!spreadsheetId) return null;

    const rows = await fetchSheetRowsWithFallback(
      spreadsheetId,
      NOTES_CALCULATOR_SHEET_TAB,
      `'${NOTES_CALCULATOR_SHEET_TAB}'!A1:J1000`,
      accessToken
    );

    if (!rows || rows.length <= 1) return null;

    const validCats: NoteCategory[] = ['Umum', 'Belanja', 'Keuangan', 'Resep / HPP', 'Operasional', 'Ide'];
    const validColors: NoteColor[] = ['white', 'amber', 'emerald', 'sky', 'rose', 'violet'];
    const notes: NoteItem[] = [];

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r || (!r[1] && !r[5])) continue;
      let calcItems: NoteCalcItem[] = [];
      if (r[6]) {
        try {
          const parsed = JSON.parse(String(r[6]));
          if (Array.isArray(parsed)) calcItems = parsed;
        } catch {}
      }
      const cat = validCats.includes(String(r[2]) as NoteCategory) ? (String(r[2]) as NoteCategory) : 'Umum';
      const color = validColors.includes(String(r[3]) as NoteColor) ? (String(r[3]) as NoteColor) : 'white';
      const isPinned = String(r[4] || '').toLowerCase() === 'ya' || String(r[4] || '').toLowerCase() === 'true' || r[4] === '1';

      notes.push({
        id: (r[0] || `note-${i}`).trim(),
        title: String(r[1] || 'Tanpa Judul').trim(),
        category: cat,
        color,
        isPinned,
        content: String(r[5] || ''),
        calcItems,
        createdAt: String(r[8] || new Date().toISOString().slice(0, 16).replace('T', ' ')),
        updatedAt: String(r[9] || new Date().toISOString().slice(0, 16).replace('T', ' ')),
      });
    }

    return {
      notes,
      updatedAt: Date.now(),
    };
  } catch (err) {
    console.warn('Gagal mengambil Notes & Kalkulator dari Sheet/Cloud:', err);
    return null;
  }
}

export async function saveNotesCalculatorToSheet(
  spreadsheetId: string,
  state: NotesCalculatorStoreState,
  accessToken: string
): Promise<{ cloudOk: boolean; sheetOk: boolean }> {
  let cloudOk = false;
  let sheetOk = false;

  try {
    cloudOk = await saveCloudSlot('notes_calculator', state);
  } catch {}

  if (!spreadsheetId || !accessToken || accessToken.endsWith('-local-token')) {
    return { cloudOk, sheetOk };
  }

  try {
    await createCustomSheetTab(spreadsheetId, NOTES_CALCULATOR_SHEET_TAB, accessToken);
    const headers = [
      'ID',
      'Judul Catatan',
      'Kategori',
      'Warna',
      'Pin',
      'Isi Catatan',
      'Rincian Kalkulator (JSON)',
      'Total Hitungan (Rp)',
      'Dibuat',
      'Diperbarui',
    ];
    const dataRows = state.notes.map((n) => [
      n.id,
      n.title,
      n.category,
      n.color,
      n.isPinned ? 'Ya' : 'Tidak',
      n.content,
      n.calcItems && n.calcItems.length > 0 ? JSON.stringify(n.calcItems) : '',
      getNoteCalcTotal(n),
      n.createdAt,
      n.updatedAt,
    ]);

    const clearUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(`'${NOTES_CALCULATOR_SHEET_TAB}'!A1:J1000`)}:clear`;
    await fetch(clearUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` },
    });

    const putUrl = `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(`'${NOTES_CALCULATOR_SHEET_TAB}'!A1`)}?valueInputOption=USER_ENTERED`;
    const res = await fetch(putUrl, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ values: [headers, ...dataRows] }),
    });
    sheetOk = res.ok;
  } catch (err) {
    console.warn('Gagal menyimpan Notes & Kalkulator ke Google Sheets:', err);
  }

  return { cloudOk, sheetOk };
}
