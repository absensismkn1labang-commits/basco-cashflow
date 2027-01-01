import { AppFullBackupData, Transaction, Barista, ShiftMaster, BaristaScheduleEntry } from '../types';
import { STORAGE_KEYS, DEFAULT_BARISTAS, DEFAULT_SHIFTS } from './baristaScheduleData';
import { saveCloudSlot } from './cloudSync';
import { saveCalendarNotesToSheet, saveFullBaristaDataToSheet } from '../sheetsService';
import { SNACK_FOOD_STORAGE_KEY } from './snackFoodData';
import { NOTES_CALCULATOR_STORAGE_KEY } from './notesCalculatorData';
import { EMPLOYEE_TASKS_STORAGE_KEY } from './employeeTaskData';

function safeSetLocalStorage(key: string, value: string): boolean {
  try {
    localStorage.setItem(key, value);
    return true;
  } catch (err) {
    console.warn(`[BackupRestore] Gagal menyimpan kunci ${key} ke localStorage:`, err);
    return false;
  }
}

export function collectAllAppData(inMemoryTransactions?: Transaction[], inMemoryCategories?: string[]): AppFullBackupData {
  // 1. Transactions
  let txList: Transaction[] = inMemoryTransactions || [];
  if (!txList || txList.length === 0) {
    try {
      const savedTx = localStorage.getItem('aruskas_manager_transactions');
      if (savedTx) txList = JSON.parse(savedTx);
    } catch {
      txList = [];
    }
  }

  // 2. Categories
  let catList: string[] = inMemoryCategories || [];
  if (!catList || catList.length === 0) {
    try {
      const savedCat = localStorage.getItem('aruskas_categories');
      if (savedCat) catList = JSON.parse(savedCat);
    } catch {
      catList = [];
    }
  }

  // 3. Baristas
  let baristaList: Barista[] = [];
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.BARISTAS);
    baristaList = saved ? JSON.parse(saved) : DEFAULT_BARISTAS;
  } catch {
    baristaList = DEFAULT_BARISTAS;
  }

  // 4. Shifts
  let shiftList: ShiftMaster[] = [];
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.SHIFTS);
    shiftList = saved ? JSON.parse(saved) : DEFAULT_SHIFTS;
  } catch {
    shiftList = DEFAULT_SHIFTS;
  }

  // 5. Schedules
  let scheduleList: BaristaScheduleEntry[] = [];
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.SCHEDULES);
    scheduleList = saved ? JSON.parse(saved) : [];
  } catch {
    scheduleList = [];
  }

  // 6. COGS Daily Sales & Menus
  let menuCatalog: any[] = [];
  let ingredients: any[] = [];
  let dailySales: any[] = [];
  let biayaList: any[] = [];
  try {
    const m = localStorage.getItem('aruskas_cogs_page_menu_catalog');
    if (m) menuCatalog = JSON.parse(m);
    const ing = localStorage.getItem('aruskas_cogs_ingredients');
    if (ing) ingredients = JSON.parse(ing);
    const ds = localStorage.getItem('aruskas_cogs_page_daily_sales');
    if (ds) dailySales = JSON.parse(ds);
    const b = localStorage.getItem('aruskas_cogs_page_biaya');
    if (b) biayaList = JSON.parse(b);
  } catch (e) {
    console.error("Failed to read COGS items for backup", e);
  }

  // 6b. Incoming Ingredient Batches (Barang Masuk)
  let incomingBatches: any[] = [];
  try {
    const ib = localStorage.getItem('aruskas_cogs_incoming_batches');
    if (ib) incomingBatches = JSON.parse(ib);
  } catch {}

  // 7. Fixed Costs
  let fixedCosts: any[] = [];
  try {
    const fc = localStorage.getItem('aruskas_fixed_costs');
    if (fc) fixedCosts = JSON.parse(fc);
  } catch {}

  // 8. Stock Opname Drafts (all keys starting with basco_opname_draft_)
  const stockOpnameDrafts: Record<string, any> = {};
  try {
    for (let i = 0; i < localStorage.length; i++) {
      const key = localStorage.key(i);
      if (key && key.startsWith('basco_opname_draft_')) {
        const val = localStorage.getItem(key);
        if (val) stockOpnameDrafts[key] = JSON.parse(val);
      }
    }
  } catch {}

  // 9. Calendar Notes & Activities
  let calendarActivities: any[] = [];
  try {
    const ca = localStorage.getItem('basco_calendar_notes_activities');
    if (ca) calendarActivities = JSON.parse(ca);
  } catch {}

  // 10. Debts & Liabilities
  let debtList: any[] = [];
  try {
    const d = localStorage.getItem('aruskas_debt_records');
    if (d) debtList = JSON.parse(d);
  } catch {}

  // 11. Shopping List from Sheet 4
  let shoppingList: any[] = [];
  try {
    const sl = localStorage.getItem('basco_shopping_list_sheet4');
    if (sl) shoppingList = JSON.parse(sl);
  } catch {}

  // 12. Employee Tasks, Snack & Food Freezer, Notes & Kalkulator
  let employeeTasks: any[] = [];
  try {
    const et = localStorage.getItem(EMPLOYEE_TASKS_STORAGE_KEY);
    if (et) employeeTasks = JSON.parse(et);
  } catch {}

  let snackFoodStock: any = null;
  try {
    const sf = localStorage.getItem(SNACK_FOOD_STORAGE_KEY);
    if (sf) snackFoodStock = JSON.parse(sf);
  } catch {}

  let notesCalculator: any = null;
  try {
    const nc = localStorage.getItem(NOTES_CALCULATOR_STORAGE_KEY);
    if (nc) notesCalculator = JSON.parse(nc);
  } catch {}

  const backupData: AppFullBackupData = {
    appName: 'Basco Cashflow & Cafe Management',
    version: '2.6.0',
    exportedAt: new Date().toISOString(),
    transactions: txList,
    categories: catList,
    baristas: baristaList,
    shifts: shiftList,
    schedules: scheduleList,
    cogsMenuCatalog: menuCatalog,
    cogsIngredients: ingredients,
    cogsDailySales: dailySales,
    cogsBiaya: biayaList,
    cogsIncomingBatches: incomingBatches,
    calendarActivities: calendarActivities,
    stockOpnameDrafts: stockOpnameDrafts,
    fixedCosts: fixedCosts,
    debts: debtList,
    shoppingItems: shoppingList,
    employeeTasks: employeeTasks,
    snackFoodStock: snackFoodStock || undefined,
    notesCalculator: notesCalculator || undefined,
    notes: 'Full database snapshot including transactions, barista schedules, calendar activities, COGS recipes, debt records, Sheet 4 shopping list, employee tasks, snack/food stock, and notes & calculator.'
  };

  return backupData;
}

export function downloadJsonFile(filename: string, dataObj: any): void {
  const jsonStr = JSON.stringify(dataObj, null, 2);
  const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.setAttribute('download', filename);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

export interface RestoreSummary {
  transactionsCount: number;
  categoriesCount: number;
  baristasCount: number;
  shiftsCount: number;
  schedulesCount: number;
  menuCatalogCount: number;
  ingredientsCount: number;
  dailySalesCount: number;
  fixedCostsCount: number;
  stockOpnameMonthsCount: number;
  calendarActivitiesCount?: number;
  debtsCount?: number;
  exportedAt?: string;
  isValid: boolean;
  errorMessage?: string;
}

export function parseAndValidateBackupJson(jsonString: string): { data: AppFullBackupData | null; summary: RestoreSummary } {
  try {
    const parsed = JSON.parse(jsonString);
    if (!parsed || typeof parsed !== 'object') {
      return {
        data: null,
        summary: {
          transactionsCount: 0,
          categoriesCount: 0,
          baristasCount: 0,
          shiftsCount: 0,
          schedulesCount: 0,
          menuCatalogCount: 0,
          ingredientsCount: 0,
          dailySalesCount: 0,
          fixedCostsCount: 0,
          stockOpnameMonthsCount: 0,
          isValid: false,
          errorMessage: 'Format file JSON tidak valid.'
        }
      };
    }

    const txCount = Array.isArray(parsed.transactions) ? parsed.transactions.length : 0;
    const catCount = Array.isArray(parsed.categories) ? parsed.categories.length : 0;
    const baristasCount = Array.isArray(parsed.baristas) ? parsed.baristas.length : 0;
    const shiftsCount = Array.isArray(parsed.shifts) ? parsed.shifts.length : 0;
    const schedulesCount = Array.isArray(parsed.schedules) ? parsed.schedules.length : 0;
    const menuCount = Array.isArray(parsed.cogsMenuCatalog) ? parsed.cogsMenuCatalog.length : 0;
    const ingCount = Array.isArray(parsed.cogsIngredients) ? parsed.cogsIngredients.length : 0;
    const dsCount = Array.isArray(parsed.cogsDailySales) ? parsed.cogsDailySales.length : 0;
    const fcCount = Array.isArray(parsed.fixedCosts) ? parsed.fixedCosts.length : 0;
    const opnameCount = parsed.stockOpnameDrafts ? Object.keys(parsed.stockOpnameDrafts).length : 0;
    const caCount = Array.isArray(parsed.calendarActivities) ? parsed.calendarActivities.length : 0;
    const debtsCount = Array.isArray(parsed.debts) ? parsed.debts.length : 0;

    return {
      data: parsed as AppFullBackupData,
      summary: {
        transactionsCount: txCount,
        categoriesCount: catCount,
        baristasCount: baristasCount,
        shiftsCount: shiftsCount,
        schedulesCount: schedulesCount,
        menuCatalogCount: menuCount,
        ingredientsCount: ingCount,
        dailySalesCount: dsCount,
        fixedCostsCount: fcCount,
        stockOpnameMonthsCount: opnameCount,
        calendarActivitiesCount: caCount,
        debtsCount: debtsCount,
        exportedAt: parsed.exportedAt,
        isValid: true
      }
    };
  } catch (err: any) {
    return {
      data: null,
      summary: {
        transactionsCount: 0,
        categoriesCount: 0,
        baristasCount: 0,
        shiftsCount: 0,
        schedulesCount: 0,
        menuCatalogCount: 0,
        ingredientsCount: 0,
        dailySalesCount: 0,
        fixedCostsCount: 0,
        stockOpnameMonthsCount: 0,
        isValid: false,
        errorMessage: err?.message || 'Gagal membaca isi JSON.'
      }
    };
  }
}

export function restoreAllAppData(backupData: AppFullBackupData): boolean {
  const now = Date.now();
  let restoredAny = false;

  // Priority 1: Restore critical & smaller modules first so localStorage quota never blocks them
  if (backupData.calendarActivities && Array.isArray(backupData.calendarActivities)) {
    if (safeSetLocalStorage('basco_calendar_notes_activities', JSON.stringify(backupData.calendarActivities))) {
      restoredAny = true;
    }
    safeSetLocalStorage('basco_calendar_notes_updated_at', String(now));
  }
  if (backupData.baristas && Array.isArray(backupData.baristas)) {
    if (safeSetLocalStorage(STORAGE_KEYS.BARISTAS, JSON.stringify(backupData.baristas))) restoredAny = true;
  }
  if (backupData.shifts && Array.isArray(backupData.shifts)) {
    if (safeSetLocalStorage(STORAGE_KEYS.SHIFTS, JSON.stringify(backupData.shifts))) restoredAny = true;
  }
  if (backupData.schedules && Array.isArray(backupData.schedules)) {
    if (safeSetLocalStorage(STORAGE_KEYS.SCHEDULES, JSON.stringify(backupData.schedules))) restoredAny = true;
  }
  if (backupData.categories && Array.isArray(backupData.categories)) {
    if (safeSetLocalStorage('aruskas_categories', JSON.stringify(backupData.categories))) restoredAny = true;
  }
  if (backupData.fixedCosts && Array.isArray(backupData.fixedCosts)) {
    if (safeSetLocalStorage('aruskas_fixed_costs', JSON.stringify(backupData.fixedCosts))) restoredAny = true;
  }
  if (backupData.debts && Array.isArray(backupData.debts)) {
    if (safeSetLocalStorage('aruskas_debt_records', JSON.stringify(backupData.debts))) restoredAny = true;
  }
  if (backupData.shoppingItems && Array.isArray(backupData.shoppingItems)) {
    if (safeSetLocalStorage('basco_shopping_list_sheet4', JSON.stringify(backupData.shoppingItems))) restoredAny = true;
  }
  if (backupData.employeeTasks && Array.isArray(backupData.employeeTasks)) {
    if (safeSetLocalStorage(EMPLOYEE_TASKS_STORAGE_KEY, JSON.stringify(backupData.employeeTasks))) restoredAny = true;
  }
  if (backupData.snackFoodStock && typeof backupData.snackFoodStock === 'object') {
    if (safeSetLocalStorage(SNACK_FOOD_STORAGE_KEY, JSON.stringify(backupData.snackFoodStock))) restoredAny = true;
  }
  if (backupData.notesCalculator && typeof backupData.notesCalculator === 'object') {
    if (safeSetLocalStorage(NOTES_CALCULATOR_STORAGE_KEY, JSON.stringify(backupData.notesCalculator))) restoredAny = true;
  }
  if (backupData.cogsIncomingBatches && Array.isArray(backupData.cogsIncomingBatches)) {
    if (safeSetLocalStorage('aruskas_cogs_incoming_batches', JSON.stringify(backupData.cogsIncomingBatches))) restoredAny = true;
  }
  if (backupData.cogsIngredients && Array.isArray(backupData.cogsIngredients)) {
    if (safeSetLocalStorage('aruskas_cogs_ingredients', JSON.stringify(backupData.cogsIngredients))) restoredAny = true;
  }
  if (backupData.cogsBiaya && Array.isArray(backupData.cogsBiaya)) {
    if (safeSetLocalStorage('aruskas_cogs_page_biaya', JSON.stringify(backupData.cogsBiaya))) restoredAny = true;
  }
  if (backupData.cogsMenuCatalog && Array.isArray(backupData.cogsMenuCatalog)) {
    if (safeSetLocalStorage('aruskas_cogs_page_menu_catalog', JSON.stringify(backupData.cogsMenuCatalog))) restoredAny = true;
  }
  if (backupData.stockOpnameDrafts && typeof backupData.stockOpnameDrafts === 'object') {
    Object.entries(backupData.stockOpnameDrafts).forEach(([k, v]) => {
      if (safeSetLocalStorage(k, JSON.stringify(v))) restoredAny = true;
    });
  }

  // Priority 2: Large datasets last so they cannot block smaller modules if quota is near limit
  if (backupData.cogsDailySales && Array.isArray(backupData.cogsDailySales)) {
    if (safeSetLocalStorage('aruskas_cogs_page_daily_sales', JSON.stringify(backupData.cogsDailySales))) restoredAny = true;
  }
  if (backupData.transactions && Array.isArray(backupData.transactions)) {
    if (safeSetLocalStorage('aruskas_manager_transactions', JSON.stringify(backupData.transactions))) restoredAny = true;
  }

  return restoredAny;
}

/**
 * Restore local data AND immediately sync restored modules to Cloud Sync (and Google Sheets when available)
 * so reloading the page will NEVER overwrite restored data with older cloud/sheet state.
 */
export async function restoreAllAppDataWithCloudSync(
  backupData: AppFullBackupData,
  options?: { spreadsheetId?: string | null; token?: string | null }
): Promise<{ ok: boolean; syncedModules: string[] }> {
  const ok = restoreAllAppData(backupData);
  if (!ok) return { ok: false, syncedModules: [] };

  const now = Date.now();
  const syncedModules: string[] = [];
  const tasks: Promise<void>[] = [];

  const activeSheetId = options?.spreadsheetId || localStorage.getItem('aruskas_sheet_id') || '';
  const activeToken =
    (options?.token && !options.token.endsWith('-local-token') ? options.token : '') ||
    localStorage.getItem('aruskas_google_access_token') ||
    '';

  if (Array.isArray(backupData.calendarActivities) && backupData.calendarActivities.length > 0) {
    tasks.push(
      saveCalendarNotesToSheet(activeSheetId, backupData.calendarActivities, activeToken)
        .then(() => { syncedModules.push('Catatan Kalender'); })
        .catch(() => {})
    );
  }

  if (
    (Array.isArray(backupData.baristas) && backupData.baristas.length > 0) ||
    (Array.isArray(backupData.schedules) && backupData.schedules.length > 0)
  ) {
    tasks.push(
      saveFullBaristaDataToSheet(
        activeSheetId,
        backupData.schedules || [],
        backupData.baristas || DEFAULT_BARISTAS,
        backupData.shifts || DEFAULT_SHIFTS,
        activeToken
      )
        .then(() => { syncedModules.push('Jadwal Barista'); })
        .catch(() => {})
    );
  }

  if (Array.isArray(backupData.debts) && backupData.debts.length > 0) {
    tasks.push(
      saveCloudSlot('debts_records', { items: backupData.debts, updatedAt: now })
        .then((s) => { if (s) syncedModules.push('Hutang'); })
        .catch(() => {})
    );
  }

  if (Array.isArray(backupData.shoppingItems) && backupData.shoppingItems.length > 0) {
    tasks.push(
      saveCloudSlot('shopping_list', { items: backupData.shoppingItems, updatedAt: now })
        .then((s) => { if (s) syncedModules.push('Bahan Belanja'); })
        .catch(() => {})
    );
  }

  if (Array.isArray(backupData.fixedCosts) && backupData.fixedCosts.length > 0) {
    tasks.push(
      saveCloudSlot('fixed_costs', { items: backupData.fixedCosts, updatedAt: now })
        .then((s) => { if (s) syncedModules.push('Fixed Cost'); })
        .catch(() => {})
    );
  }

  if (Array.isArray(backupData.cogsIncomingBatches) && backupData.cogsIncomingBatches.length > 0) {
    tasks.push(
      saveCloudSlot('incoming_batches', { items: backupData.cogsIncomingBatches, updatedAt: now })
        .then((s) => { if (s) syncedModules.push('Barang Masuk'); })
        .catch(() => {})
    );
  }

  if (Array.isArray(backupData.employeeTasks) && backupData.employeeTasks.length > 0) {
    tasks.push(
      saveCloudSlot('employee_tasks', { items: backupData.employeeTasks, updatedAt: now })
        .then((s) => { if (s) syncedModules.push('Tugas Karyawan'); })
        .catch(() => {})
    );
  }

  if (backupData.snackFoodStock && typeof backupData.snackFoodStock === 'object') {
    tasks.push(
      saveCloudSlot('snack_food_stock', { ...backupData.snackFoodStock, updatedAt: now })
        .then((s) => { if (s) syncedModules.push('Stok Snack & Food'); })
        .catch(() => {})
    );
  }

  if (backupData.notesCalculator && typeof backupData.notesCalculator === 'object') {
    tasks.push(
      saveCloudSlot('notes_calculator', { ...backupData.notesCalculator, updatedAt: now })
        .then((s) => { if (s) syncedModules.push('Notes & Kalkulator'); })
        .catch(() => {})
    );
  }

  await Promise.allSettled(tasks);
  return { ok: true, syncedModules };
}
