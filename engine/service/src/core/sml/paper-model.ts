// The paper a sheet prints on, as the reader holds it (sml/print.ts), apart from model.ts.

/** ECMA-376's paperSize, 1 for Letter; margins in inches; scale in %. */
export interface PaperFacts {
  readonly size: number;
  /** The part's <pageSetup> names its paper, `size`. One that names none, or a part with none, prints on each viewer's
   * own paper (Excel's the printer's, LibreOffice's Letter for a set-up), which `size` reckons as Letter. */
  readonly fixed: boolean;
  readonly margins: {
    readonly left: number;
    readonly right: number;
    readonly top: number;
    readonly bottom: number;
  };
  readonly scale: number | null;
}
