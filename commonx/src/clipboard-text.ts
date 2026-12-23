/** Try the editor owner's clipboard only. Callers decide whether to offer a fallback. */
export async function readClipboardText(view: Window | null): Promise<string | undefined> {
  try {
    const clipboard = view?.navigator.clipboard;
    return clipboard?.readText ? await clipboard.readText() : undefined;
  } catch {
    return undefined;
  }
}

export async function writeClipboardText(view: Window | null, text: string): Promise<boolean> {
  try {
    const clipboard = view?.navigator.clipboard;
    if (!clipboard?.writeText) return false;
    await clipboard.writeText(text);
    return true;
  } catch {
    // A sandboxed host can deny access to the getter or reject the write.
    return false;
  }
}
