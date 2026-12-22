// Skip string literals and structured table headers in both preview and save.
export const REWRITE_SKIP_RE =
  /((?:"(?:[^"]|"")*")|(?:(?<=[\p{L}\p{N}_.\\])\[(?:[^\][]|\[[^\][]*\])*\]))/u
