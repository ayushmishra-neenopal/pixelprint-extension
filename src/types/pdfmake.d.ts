// pdfmake 0.3 ships no TypeScript types; declare only what PixelPrint uses.
declare module 'pdfmake/build/pdfmake' {
  export interface TCreatedPdf {
    getBlob(): Promise<Blob>;
    getBuffer(): Promise<Uint8Array>;
  }
  export type TDocumentDefinitions = Record<string, unknown>;
  const pdfMake: {
    createPdf(doc: TDocumentDefinitions): TCreatedPdf;
    addVirtualFileSystem(vfs: Record<string, string>): void;
  };
  export default pdfMake;
}

declare module 'pdfmake/build/vfs_fonts' {
  const vfs: Record<string, string>;
  export default vfs;
}
