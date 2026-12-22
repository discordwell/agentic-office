// How a sheet's pages print beside its repeated rows and columns, one page wide and landscape (ECMA-376 Part 1,
// 18.3.1.46, 18.3.1.62, 18.3.1.63 and 18.3.1.70). Each setting is null where the sheet prints as Excel prints a new one.

/** Inches from the paper's edge. */
export interface PageMargins {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
}

export interface PageSettings {
  /** ECMA-376's paperSize, 1 for Letter and 9 for A4; null: each viewer's own paper. */
  readonly paper: number | null;
  /** The pages across a sheet is fitted to, 2 or more: one is PrintFacts' fitWidth. */
  readonly wide: number | null;
  /** The pages down a sheet is fitted to; null: as many as it takes. */
  readonly tall: number | null;
  /** Percent, of a sheet fitted to no number of pages; null: 100, or fitted. */
  readonly scale: number | null;
  readonly margins: PageMargins | null;
  /** Inches from the paper's edge to its header and to its footer. */
  readonly edge: { readonly header: number; readonly footer: number } | null;
  /** The cells that print, "A1:F40" or "A1:F40, H1:K9"; "=" and the formula of a name that gives them otherwise. */
  readonly area: string | null;
  /** Texts in Excel's codes, "&CPage &P of &N". */
  readonly header: string | null;
  readonly footer: string | null;
  /** The first page's own, "" for none; null for both where it prints as the others. Even pages likewise. */
  readonly firstHeader: string | null;
  readonly firstFooter: string | null;
  readonly evenHeader: string | null;
  readonly evenFooter: string | null;
  readonly centred: "across" | "down" | "both" | null;
  readonly gridlines: true | null;
  readonly headings: true | null;
  /** Pages follow one another across the sheet, then down. */
  readonly acrossFirst: true | null;
  readonly blackWhite: true | null;
  readonly draft: true | null;
  readonly notes: "asDisplayed" | "atEnd" | null;
  readonly errors: "blank" | "dash" | "NA" | null;
  /** The number the first page has. */
  readonly numberFrom: number | null;
}
