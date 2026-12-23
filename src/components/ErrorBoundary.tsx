import { Component, type ErrorInfo, type ReactNode } from "react";
import { AlertTriangle, RotateCcw, Home, Trash2 } from "lucide-react";
import { clearSessionSnapshot } from "../utils/sessionStorage";

interface ErrorBoundaryProps {
  children: ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  error: Error | null;
  errorInfo: ErrorInfo | null;
}

export class ErrorBoundary extends Component<ErrorBoundaryProps, ErrorBoundaryState> {
  public override state: ErrorBoundaryState = {
    hasError: false,
    error: null,
    errorInfo: null,
  };

  public static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return { hasError: true, error, errorInfo: null };
  }

  public override componentDidCatch(error: Error, errorInfo: ErrorInfo): void {
    console.error("Spreadsheet ErrorBoundary caught an unhandled error:", error, errorInfo);
    this.setState({ errorInfo });
  }

  private handleReset = () => {
    this.setState({ hasError: false, error: null, errorInfo: null });
    window.location.reload();
  };

  private handleReturnHome = () => {
    this.setState({ hasError: false, error: null, errorInfo: null });
    try {
      window.sessionStorage.clear();
    } catch {
      // Ignore storage clear error
    }
    window.location.href = window.location.origin + window.location.pathname;
  };

  private handleClearRecoveryAndReload = () => {
    void clearSessionSnapshot().finally(() => {
      window.location.reload();
    });
  };

  public override render(): ReactNode {
    if (this.state.hasError) {
      return (
        <main
          role="alert"
          className="min-h-screen w-full flex items-center justify-center bg-surface p-4 font-sans text-ink"
        >
          <div className="max-w-lg w-full bg-paper rounded-2xl border border-edge p-6 flex flex-col gap-4 shadow-xl">
            <div className="flex items-center gap-3">
              <span className="ui-icon-tile h-9 w-9 text-[var(--danger-ink)]">
                <AlertTriangle className="w-5 h-5" aria-hidden="true" />
              </span>
              <h1 className="text-base font-medium text-ink tracking-tight">
                Spreadsheet Display Error
              </h1>
            </div>

            <p className="text-sm text-ink-soft leading-relaxed">
              An unexpected error occurred while rendering the spreadsheet canvas. Your original
              files are safe and unaltered.
            </p>

            <div className="flex flex-wrap items-center gap-2 pt-1">
              <button type="button" onClick={this.handleReset} className="ui-btn-primary ui-btn-sm">
                <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Reload Page</span>
              </button>

              <button
                type="button"
                onClick={this.handleReturnHome}
                className="ui-btn-secondary ui-btn-sm"
              >
                <Home className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Return to Home</span>
              </button>

              <button
                type="button"
                onClick={this.handleClearRecoveryAndReload}
                className="ui-btn-danger-soft ui-btn-tone ui-btn-sm"
              >
                <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Clear Local Recovery Cache</span>
              </button>
            </div>

            {this.state.error && (
              <details className="mt-2 text-xs border border-line rounded-xl p-3 bg-surface text-ink-soft">
                <summary className="font-medium cursor-pointer text-ink">Technical Details</summary>
                <pre className="mt-2 overflow-x-auto font-mono text-[11px] text-[var(--danger-ink)] whitespace-pre-wrap">
                  {this.state.error.toString()}
                </pre>
                {this.state.errorInfo?.componentStack && (
                  <pre className="mt-1 overflow-x-auto font-mono text-[10px] text-muted whitespace-pre-wrap">
                    {this.state.errorInfo.componentStack}
                  </pre>
                )}
              </details>
            )}
          </div>
        </main>
      );
    }

    return this.props.children;
  }
}
