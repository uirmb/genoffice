/** bidi-js has no types (pptx-render sources compile into this project via the @genoffice/ui source export; its local shim does not come along) */
declare module 'bidi-js' {
  interface BidiApi {
    getReorderedIndices(text: string, levels: ReturnType<BidiApi['getEmbeddingLevels']>): number[]
    getMirroredCharacter(character: string): string | null
    getEmbeddingLevels(
      text: string,
      explicitDirection?: 'ltr' | 'rtl',
    ): { levels: Uint8Array; paragraphs: Array<{ start: number; end: number; level: number }> }
  }
  export default function bidiFactory(): BidiApi
}
