import { Component, type ErrorInfo, type ReactNode } from "react";

/**
 * Keeps a render error inside its subtree: without one React unmounts the whole app (a blank
 * window). `fallback` replaces the subtree; `resetKey` changing tries the children again.
 */
export class ErrorBoundary extends Component<
  { fallback: ReactNode | ((error: Error, retry: () => void) => ReactNode); resetKey?: unknown; children: ReactNode },
  { error: Error | null }
> {
  state: { error: Error | null } = { error: null };

  static getDerivedStateFromError(error: unknown) {
    return { error: error instanceof Error ? error : new Error(String(error)) };
  }

  componentDidCatch(error: Error, info: ErrorInfo) {
    console.error("[doc-studio] render failed", error, info.componentStack);
  }

  componentDidUpdate(prev: { resetKey?: unknown }) {
    if (this.state.error && prev.resetKey !== this.props.resetKey) this.setState({ error: null });
  }

  render() {
    const { error } = this.state;
    if (!error) return this.props.children;
    const { fallback } = this.props;
    return typeof fallback === "function" ? fallback(error, () => this.setState({ error: null })) : fallback;
  }
}
