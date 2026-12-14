import {StrictMode} from 'react';
import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import './index.css';

// Global localStorage quota guard: prevents QuotaExceededError in any module
// from crashing the UI or blocking Cloud / Google Sheets sync.
(() => {
  if (typeof window === 'undefined' || !window.localStorage) return;
  const proto = Storage.prototype as Storage & { __bascoSafeSetPatched?: boolean };
  if (proto.__bascoSafeSetPatched) return;

  const origSetItem = proto.setItem;
  const TIER1_DISPOSABLE_KEYS = [
    'aruskas_activity_logs',
    'aruskas_usage_history',
    'aruskas_ai_chat_history',
    'aruskas_chat_history',
    'aruskas_dashboard_chat_history',
    'basco_robot_chat_history',
    'basco_fixed_cost_chat',
    'aruskas_hpp_ai_forum_history',
    'aruskas_ai_summary',
    'aruskas_debt_ai_analysis',
    'aruskas_global_performance_ai',
  ];
  const TIER1_PREFIXES = ['basco_robot_daily_summary_', 'aruskas_cogs_analysis_'];
  const TIER2_REFETCHABLE_KEYS = [
    'basco_opname_reports_history',
    'aruskas_manager_transactions',
  ];
  const TIER2_PREFIXES = ['basco_opname_draft_', 'basco_opname_report_'];

  const pruneKeys = (storage: Storage, exactKeys: string[], prefixes: string[], skipKey: string) => {
    exactKeys.forEach((k) => {
      if (k !== skipKey) {
        try { storage.removeItem(k); } catch {}
      }
    });
    try {
      const toRemove: string[] = [];
      for (let i = 0; i < storage.length; i++) {
        const k = storage.key(i);
        if (k && k !== skipKey && prefixes.some((p) => k.startsWith(p))) {
          toRemove.push(k);
        }
      }
      toRemove.forEach((k) => {
        try { storage.removeItem(k); } catch {}
      });
    } catch {}
  };

  proto.setItem = function safeSetItem(key: string, value: string) {
    try {
      origSetItem.call(this, key, value);
    } catch (err) {
      if (this === window.localStorage) {
        // Tier 1: clear disposable AI chat, AI analysis & activity log caches
        pruneKeys(this, TIER1_DISPOSABLE_KEYS, TIER1_PREFIXES, key);
        try {
          origSetItem.call(this, key, value);
          return;
        } catch {}

        // Tier 2: clear heavy caches that are always re-fetched from Google Sheets/Cloud
        pruneKeys(this, TIER2_REFETCHABLE_KEYS, TIER2_PREFIXES, key);
        try {
          origSetItem.call(this, key, value);
          return;
        } catch {}
      }
      // Never throw: allow Cloud & Google Sheets sync to proceed without crashing UI
      console.warn(`[StorageGuard] Quota full, skipped local cache for "${key}". Cloud/Sheet sync remains active.`, err);
    }
  };
  proto.__bascoSafeSetPatched = true;

  // Proactive startup cleanup if localStorage is already near the ~5 MB browser limit
  try {
    let totalChars = 0;
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k) totalChars += k.length + (localStorage.getItem(k)?.length || 0);
    }
    if (totalChars > 3_500_000) {
      pruneKeys(localStorage, TIER1_DISPOSABLE_KEYS, TIER1_PREFIXES, '');
    }
  } catch {}
})();

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker
      .register('/sw.js', { updateViaCache: 'none' })
      .then((reg) => {
        reg.update().catch(() => {});
      })
      .catch(() => {});
  });
}

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
