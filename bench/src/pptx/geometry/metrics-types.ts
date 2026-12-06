// The shape of the bench's metric table (generated/metrics.ts).
export interface MetricsRow {
  /** The Microsoft name a deck writes. */
  readonly ms: string;
  /** The open face that draws it with equal widths. */
  readonly open: string;
  readonly bold: boolean;
  readonly italic: boolean;
  readonly file: string;
  readonly sha256: string;
  readonly unitsPerEm: number;
  readonly winAscent: number;
  readonly winDescent: number;
  /** "start:a,b,-,c;start:..." with "-" where the face has no glyph. */
  readonly advances: string;
}

export interface MetricsTable {
  readonly faces: readonly MetricsRow[];
}
