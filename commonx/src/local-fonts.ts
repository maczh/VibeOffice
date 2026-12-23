const key = 'vibeoffice.localFonts';

type FontWindow = Window & { queryLocalFonts?: () => Promise<Array<{ family: string }>> };
interface FontSettings {
  get(key: string): string | null;
  set(key: string, value: string): void;
  remove(key: string): void;
  on(callback: (key: string | null) => void): () => void;
}

/** One family list per suite window, shared with the editors' Font boxes. */
export function createLocalFonts(view: FontWindow, settings: FontSettings) {
  let families: string[] | undefined;
  let revision = 0;
  const listeners = new Set<() => void>();
  const notify = () => listeners.forEach(listener => listener());
  let disposed = false;
  const unsubscribe = settings.on(changed => {
    if (changed !== key && changed !== null) return;
    revision++;
    families = undefined;
    notify();
  });
  function list(): string[] {
    if (!families) {
      try {
        const stored: unknown = JSON.parse(settings.get(key) ?? '[]');
        families = Array.isArray(stored) ? stored.filter(name => typeof name === 'string') : [];
      } catch { families = []; }
    }
    return families;
  }
  return {
    list,
    supported: () => !disposed && typeof view.queryLocalFonts === 'function',
    dispose() {
      if (disposed) return;
      disposed = true;
      revision++;
      unsubscribe();
      listeners.clear();
      families = [];
    },
    subscribe(listener: () => void) {
      if (!disposed) listeners.add(listener);
      return () => { listeners.delete(listener); };
    },
    async load(signal?: AbortSignal) {
      if (disposed || !view.queryLocalFonts || signal?.aborted) return list().length;
      const request = ++revision;
      const fonts = await view.queryLocalFonts().catch(error => {
        if (signal?.aborted || request !== revision) return [];
        throw error;
      });
      if (signal?.aborted || request !== revision) return list().length;
      families = [...new Set(fonts.map(font => font.family))].sort((a,b) => a.localeCompare(b));
      settings.set(key, JSON.stringify(families));
      notify();
      return families.length;
    },
    forget() {
      if (disposed) return;
      revision++;
      families = [];
      settings.remove(key);
      notify();
    },
  };
}
