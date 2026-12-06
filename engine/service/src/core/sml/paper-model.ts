// The paper a sheet prints on, as the reader holds it (sml/print.ts), apart from model.ts.

/** ECMA-376's paperSize, 1 for Letter; margins in inches; scale in %. */
export interface PaperFacts {
  readonly size: number;
  /** The part holds a <pageSetup>, which fixes the paper: size, Letter when it names none. A part with none prints on
   * each viewer's own default paper. */
  readonly fixed: boolean;
  readonly margins: {
    readonly left: number;
    readonly right: number;
    readonly top: number;
    readonly bottom: number;
  };
  readonly scale: number | null;
}
