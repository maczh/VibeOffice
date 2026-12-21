/** Bridges engine status requests to the React-owned status-message portal. */
export function installReactStatusService(runtime: Window): void {
  const view = runtime as Window & {
    L?: { ui?: Record<string, unknown> };
    VO?: { reactDirectHost?: { root?: HTMLElement } };
  };
  if (!view.L) view.L = {};
  if (!view.L.ui) view.L.ui = {};
  const ui = view.L.ui;
  ui.reactStatus = function reactStatus(text: unknown, duration?: number): boolean {
    const host = view.VO?.reactDirectHost?.root;
    if (ui.reactStatus !== reactStatus || !host?.isConnected) return false;
    const CustomEventConstructor = (runtime as Window & typeof globalThis).CustomEvent;
    host.dispatchEvent(new CustomEventConstructor('vibeoffice-react-status', {
      detail: { text: String(text || ''), duration },
      bubbles: true,
    }));
    return true;
  };
}
