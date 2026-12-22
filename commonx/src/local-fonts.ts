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
  settings.on(changed => {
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
    supported: () => typeof view.queryLocalFonts === 'function',
    subscribe(listener: () => void) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    async load(signal?: AbortSignal) {
      const request = ++revision;
      if (!view.queryLocalFonts || signal?.aborted) return list().length;
      const fonts = await view.queryLocalFonts();
      if (signal?.aborted || request !== revision) return list().length;
      families = [...new Set(fonts.map(font => font.family))].sort((a,b) => a.localeCompare(b));
      settings.set(key, JSON.stringify(families));
      notify();
      return families.length;
    },
    forget() {
      revision++;
      families = [];
      settings.remove(key);
      notify();
    },
  };
}
