import React from 'react';
import { AlertTriangle, Check, Copy, RefreshCw } from 'lucide-react';
import { detectDefaultLocale, dictionaries } from '../i18n';
import { buildDiagnosticsBundle, recordDiagnostic } from '../platform/diagnostics';
import { loadPreferences } from '../platform/preferences';

interface ErrorBoundaryProps {
  children: React.ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  copied: boolean;
}

export class ErrorBoundary extends React.Component<ErrorBoundaryProps, ErrorBoundaryState> {
  constructor(props: ErrorBoundaryProps) {
    super(props);
    this.state = { hasError: false, copied: false };
  }

  static getDerivedStateFromError(): ErrorBoundaryState {
    return { hasError: true, copied: false };
  }

  componentDidCatch(error: Error, info: React.ErrorInfo): void {
    recordDiagnostic('ReactErrorBoundary', error);
    if (info.componentStack) {
      recordDiagnostic('ReactComponentStack', info.componentStack);
    }
  }

  private handleCopyDiagnostics = async () => {
    const prefs = loadPreferences();
    const locale = prefs.locale ?? detectDefaultLocale();
    const bundle = buildDiagnosticsBundle({
      mode: 'crash-recovery',
      locale,
      offlineOnly: prefs.offlineOnly,
    });
    try {
      await navigator.clipboard.writeText(bundle);
      this.setState({ copied: true });
      setTimeout(() => this.setState({ copied: false }), 2000);
    } catch {
      try {
        const el = document.createElement('textarea');
        el.value = bundle;
        el.style.position = 'fixed';
        el.style.opacity = '0';
        document.body.appendChild(el);
        el.select();
        document.execCommand('copy');
        document.body.removeChild(el);
        this.setState({ copied: true });
        setTimeout(() => this.setState({ copied: false }), 2000);
      } catch {
        // Ignore clipboard errors
      }
    }
  };

  render(): React.ReactNode {
    if (!this.state.hasError) {
      return this.props.children;
    }

    const locale = loadPreferences().locale ?? detectDefaultLocale();
    const t = dictionaries[locale];

    return (
      <div className="h-screen w-screen flex items-center justify-center bg-slate-100 p-6">
        <div className="max-w-md w-full rounded-2xl border border-rose-200 bg-white p-7 shadow-lg text-center space-y-4">
          <div className="mx-auto h-12 w-12 rounded-2xl bg-rose-50 border border-rose-200 flex items-center justify-center">
            <AlertTriangle className="h-6 w-6 text-rose-600" />
          </div>
          <div className="space-y-1.5">
            <h1 className="text-base font-semibold text-slate-900">{t.crashTitle}</h1>
            <p className="text-xs text-slate-500 leading-relaxed">{t.crashDesc}</p>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-2.5 pt-2">
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-4 py-2 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              {t.crashReloadBtn}
            </button>
            <button
              type="button"
              onClick={() => void this.handleCopyDiagnostics()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              {this.state.copied ? (
                <Check className="h-3.5 w-3.5 text-emerald-600" />
              ) : (
                <Copy className="h-3.5 w-3.5" />
              )}
              {this.state.copied ? t.diagnosticsCopiedToast : t.copyDiagnosticsBtn}
            </button>
          </div>
        </div>
      </div>
    );
  }
}
