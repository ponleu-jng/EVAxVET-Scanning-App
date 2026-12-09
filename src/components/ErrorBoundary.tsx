import React from 'react';

interface ErrorBoundaryProps {
  children: React.ReactNode;
}

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends React.Component<
  ErrorBoundaryProps,
  ErrorBoundaryState
> {
  constructor(props: ErrorBoundaryProps) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: error.message || 'An unexpected error occurred.',
    };
  }

  render() {
    if (this.state.hasError) {
      return (
        <main className="min-h-screen w-full flex items-center justify-center p-4 bg-background">
          <div className="max-w-md w-full bg-surface border border-line rounded-lg p-6 shadow-md flex flex-col gap-3">
            <div className="flex items-center gap-2 text-danger">
              <span className="material-symbols-outlined text-xl" aria-hidden="true">
                error
              </span>
              <h1 className="font-heading text-heading-sm text-ink">
                Something went wrong
              </h1>
            </div>
            <p className="font-body text-body-sm text-ink-2 break-words">
              {this.state.message}
            </p>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="self-end px-4 py-2 rounded bg-primary text-on-primary font-label text-label-md hover:bg-primary-hover"
            >
              Reload Page
            </button>
          </div>
        </main>
      );
    }

    return this.props.children;
  }
}
