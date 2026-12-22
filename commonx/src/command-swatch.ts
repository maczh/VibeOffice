import type { CSSProperties } from 'react';

/** Match the engine's live color strip on toolbar, ribbon and task-pane SVGs. */
export function commandSwatchStyle(command?: { swatch?: () => string | undefined }): CSSProperties | undefined {
  const color = command?.swatch?.();
  return color ? { '--icon-swatch': color } as CSSProperties : undefined;
}
