// pdfmake 0.3 ships no TypeScript types; declare only what PixelPrint uses.
declare module 'pdfmake/build/pdfmake' {
  export interface TCreatedPdf {
    getBlob(): Promise<Blob>;
    getBuffer(): Promise<Uint8Array>;
  }
  export type TDocumentDefinitions = Record<string, unknown>;
  /** A font family's files (or standard-font names) per style, under its name in `fonts`. */
  export interface TFontContainer {
    /** the PDF standard fonts' metrics (pdfmake/build/standard-fonts/*) */
    standardFonts?: unknown[];
    vfs?: Record<string, string>;
    fonts: Record<string, { normal: string; bold: string; italics: string; bolditalics: string }>;
  }
  const pdfMake: {
    createPdf(doc: TDocumentDefinitions): TCreatedPdf;
    addVirtualFileSystem(vfs: Record<string, string>): void;
    addFontContainer(container: TFontContainer): void;
  };
  export default pdfMake;
}

declare module 'pdfmake/build/vfs_fonts' {
  const vfs: Record<string, string>;
  export default vfs;
}

// The PDF standard fonts Times and Courier (CommonJS: { standardFonts, fonts }), for Table style.
declare module 'pdfmake/build/standard-fonts/Times' {
  const container: import('pdfmake/build/pdfmake').TFontContainer;
  export default container;
}

declare module 'pdfmake/build/standard-fonts/Courier' {
  const container: import('pdfmake/build/pdfmake').TFontContainer;
  export default container;
}
