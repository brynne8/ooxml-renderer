/**
 * Host-configured FontFace loader shared across DOCX and PPTX viewers.
 */

import type { FontFaceConfig } from './types';

export async function loadConfiguredFonts(fonts: readonly FontFaceConfig[] | undefined): Promise<void> {
  if (!fonts || fonts.length === 0) return;
  if (typeof FontFace === 'undefined' || typeof document === 'undefined' || !document.fonts) {
    return;
  }
  await Promise.allSettled(
    fonts.map(async (cfg) => {
      const face = new FontFace(cfg.family, cfg.source, cfg.descriptors);
      const loaded = await face.load();
      document.fonts.add(loaded);
    }),
  );
}
