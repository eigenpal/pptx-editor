// The exports of the React entry that need no React: the engine's constants and functions. A
// React Server Component reads these values directly. Every other export of `index.ts` is a
// client reference there (`serverEntry` in `../tsup.config.ts`). Do not import React here.

export {
  createDocumentRefresh,
  describeRefreshChange,
  DocumentRefreshError,
  EditorFontError,
  FORMAT_SECTIONS,
  formatSectionsOf,
  gradientCss,
} from '@pptx-editor.dev/core/editor';
// The font-composition surface, re-exported so a fonts package and an adapter need no core import.
export {
  MAX_RESOLVER_FAMILIES,
  DEFAULT_FONT,
  composeFontConfiguration,
  composeFontOrigins,
  createFontSource,
  deferFonts,
  defineFontResolver,
  isFontResolver,
  loadFonts,
} from '@pptx-editor.dev/core/editor';
