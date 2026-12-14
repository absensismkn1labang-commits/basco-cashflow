import {StrictMode} from 'react';
import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import './index.css';

// Prevent browser localStorage (~5MB) from hitting QuotaExceededError across modules
try {
  let totalChars = 0;
  for (let i = 0; i < localStorage.length; i++) {
    const k = localStorage.key(i);
    if (k) totalChars += k.length + (localStorage.getItem(k)?.length || 0);
  }
  // ~3.5 MB threshold (UTF-16 chars ~2 bytes in some browsers, 1 byte in others)
  if (totalChars > 3_500_000) {
    ['aruskas_activity_logs', 'aruskas_usage_history', 'aruskas_ai_chat_history'].forEach((k) => {
      try { localStorage.removeItem(k); } catch {}
    });
  }
} catch {}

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
