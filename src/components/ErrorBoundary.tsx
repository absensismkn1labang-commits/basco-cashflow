import React, { lazy, type ComponentType, type ErrorInfo, type ReactNode } from 'react';
import { AlertTriangle, RefreshCw, Home } from 'lucide-react';

interface ErrorBoundaryProps {
  children: ReactNode;
  onResetToHome?: () => void;
  resetKey?: string;
}

interface ErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
}

export class ErrorBoundary extends React.Component<ErrorBoundaryProps, ErrorBoundaryState> {
  declare props: Readonly<ErrorBoundaryProps>;
  declare setState: (
    state: Partial<ErrorBoundaryState> | ((prevState: Readonly<ErrorBoundaryState>) => Partial<ErrorBoundaryState>)
  ) => void;
  state: ErrorBoundaryState = {
    hasError: false,
    errorMessage: ''
  };

  constructor(props: ErrorBoundaryProps) {
    super(props);
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      errorMessage: error?.message || 'Terjadi kesalahan tak terduga saat memuat halaman.'
    };
  }

  componentDidUpdate(prevProps: ErrorBoundaryProps) {
    if (this.state.hasError && prevProps.resetKey !== this.props.resetKey) {
      this.setState({ hasError: false, errorMessage: '' });
    }
  }

  componentDidCatch(error: Error, info: ErrorInfo) {
    console.error('[ErrorBoundary] Caught render error:', error, info);
    const msg = String(error?.message || '');
    const isChunkError =
      msg.includes('Failed to fetch dynamically imported module') ||
      msg.includes('Importing a module script failed') ||
      msg.includes('ChunkLoadError') ||
      msg.includes('Loading chunk');

    if (isChunkError) {
      const key = 'basco_chunk_reload_once';
      const last = Number(sessionStorage.getItem(key) || '0');
      if (Date.now() - last > 15000) {
        sessionStorage.setItem(key, String(Date.now()));
        window.location.reload();
      }
    }
  }

  render() {
    if (!this.state.hasError) {
      return this.props.children;
    }

    return (
      <div className="max-w-lg mx-auto my-12 bg-white border border-rose-200 rounded-2xl p-6 text-center shadow-sm space-y-4">
        <div className="w-12 h-12 rounded-2xl bg-rose-50 text-rose-600 flex items-center justify-center mx-auto border border-rose-200">
          <AlertTriangle className="h-6 w-6" />
        </div>
        <div>
          <h3 className="text-base font-black text-slate-900">Halaman Gagal Dimuat</h3>
          <p className="text-xs text-slate-600 mt-1 leading-relaxed">
            Biasanya terjadi karena aplikasi baru saja diperbarui atau ada data lokal yang tidak sesuai. Silakan muat ulang halaman.
          </p>
          {this.state.errorMessage && (
            <p className="mt-2 px-3 py-1.5 bg-slate-50 border border-slate-200 rounded-xl text-[11px] font-mono text-rose-700 break-words">
              {this.state.errorMessage}
            </p>
          )}
        </div>
        <div className="flex items-center justify-center gap-2 pt-1">
          <button
            type="button"
            onClick={() => window.location.reload()}
            className="px-4 py-2 bg-amber-500 hover:bg-amber-600 text-slate-950 font-bold text-xs rounded-xl inline-flex items-center gap-1.5 cursor-pointer transition"
          >
            <RefreshCw className="h-3.5 w-3.5" />
            <span>Muat Ulang Halaman</span>
          </button>
          {this.props.onResetToHome && (
            <button
              type="button"
              onClick={() => {
                this.setState({ hasError: false, errorMessage: '' });
                this.props.onResetToHome?.();
              }}
              className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs rounded-xl inline-flex items-center gap-1.5 cursor-pointer transition"
            >
              <Home className="h-3.5 w-3.5" />
              <span>Kembali ke Dasbor</span>
            </button>
          )}
        </div>
      </div>
    );
  }
}

export function lazyWithRetry<T extends ComponentType<any>>(
  factory: () => Promise<{ default: T }>
) {
  return lazy(() =>
    factory().catch((err) => {
      const key = 'basco_chunk_reload_once';
      const last = Number(sessionStorage.getItem(key) || '0');
      if (Date.now() - last > 15000) {
        sessionStorage.setItem(key, String(Date.now()));
        window.location.reload();
        return new Promise<{ default: T }>(() => {});
      }
      throw err;
    })
  );
}
