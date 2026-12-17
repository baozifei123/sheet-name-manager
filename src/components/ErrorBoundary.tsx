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
      <div className="h-screen w-screen flex items-center justify-center bg-canvas p-6">
        <div
          className="max-w-md w-full rounded-lg border bg-surface p-6 text-center space-y-4"
          style={{
            borderColor: 'var(--status-danger-border)',
            boxShadow: 'var(--shadow-modal)',
          }}
        >
          <div
            className="mx-auto h-10 w-10 rounded-lg border flex items-center justify-center"
            style={{
              backgroundColor: 'var(--status-danger-bg)',
              borderColor: 'var(--status-danger-border)',
            }}
          >
            <AlertTriangle className="h-5 w-5" style={{ color: 'var(--status-danger-dot)' }} />
          </div>
          <div className="space-y-1.5">
            <h1 className="text-sm font-semibold text-ink">{t.crashTitle}</h1>
            <p className="text-xs text-ink-muted leading-relaxed">{t.crashDesc}</p>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-2 pt-1">
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="aw-btn aw-btn-primary h-8 px-3.5"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              {t.crashReloadBtn}
            </button>
            <button
              type="button"
              onClick={() => void this.handleCopyDiagnostics()}
              className="aw-btn h-8 px-3.5"
            >
              {this.state.copied ? (
                <Check className="h-3.5 w-3.5 text-accent-text" />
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
