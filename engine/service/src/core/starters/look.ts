// The look of a deck made from the starter: a main and a second colour, the graphic its title and section slides draw,
// and its heading and text faces. Read back from the theme and the "Title Slide" layout's own shapes, and drawn again
// where one of them changes; null for a deck that is not the starter's, or whose title slide lost its graphic.
import type { MasterModel, LayoutModel, PieceModel } from "../pml/index.ts";
import type { XmlSplice } from "../xml/patch.ts";
import { MOTIFS, motifArt, type Motif } from "./cover-art.ts";
import { coloursOf, nameOfMain, nameOfSecond } from "./look-colours.ts";
import { THEMES } from "./pptx-themes.ts";

export interface StarterLook {
  /** A word of MAINS or of SECONDS, or six hex digits. */
  readonly main: string;
  readonly second: string;
  readonly motif: Motif;
  readonly heading: string;
  readonly body: string;
}

/** The faces a look may take: those whose words a fit is measured in, as Office has them. */
export const LOOK_FACES: readonly string[] = [
  "Cambria",
  "Calibri",
  "Arial",
  "Arial Narrow",
  "Times New Roman",
  "Georgia",
];

/** What a new deck starts with. */
export const FIRST_LOOK: StarterLook = {
  main: "navy",
  second: "orange",
  motif: THEMES.slate.motif,
  heading: THEMES.slate.heading,
  body: "Calibri",
};

const ART = /^Cover (\w+) \d+$/u;

/** The graphic's shapes on a layout, back to front; the tiles of an older starter are named "Cover Tile". */
const artOf = (l: LayoutModel | undefined): PieceModel[] =>
  (l?.shapes ?? []).filter((s) => {
    const kind = ART.exec(s.name)?.[1];
    return kind === "Tile" || MOTIFS.some((m) => m === kind);
  });

const layoutOf = (m: MasterModel, name: string): LayoutModel | undefined => m.layouts.find((l) => l.name === name);

/** The look of a starter's master, or null where it has none to change. */
export function lookOf(m: MasterModel): StarterLook | null {
  if (m.theme.name !== THEMES.slate.name || m.theme.part === null) return null;
  const kind = ART.exec(artOf(layoutOf(m, "Title Slide"))[0]?.name ?? "")?.[1];
  if (kind === undefined) return null;
  const { colors, fonts } = m.theme;
  return {
    main: nameOfMain(colors.dk2, colors.accent1),
    second: nameOfSecond(colors.accent2),
    motif: MOTIFS.find((x) => x === kind) ?? "tiles",
    heading: fonts.major.latin ?? "",
    body: fonts.minor.latin ?? "",
  };
}

/** Whether two looks draw alike: the same colours, however they are named, the same graphic and faces. */
export function sameLook(a: StarterLook, b: StarterLook): boolean {
  const drawn = (x: StarterLook): string =>
    JSON.stringify([coloursOf(x.main, x.second)?.colours, x.motif, x.heading, x.body]);
  return drawn(a) === drawn(b);
}

/** The splices that draw another graphic on the title slide's layout, and on the section slide's where it has one. */
export function motifSplices(m: MasterModel, motif: Motif): { readonly layout: LayoutModel; readonly splices: XmlSplice[] }[] {
  return [
    { layout: layoutOf(m, "Title Slide"), section: false },
    { layout: layoutOf(m, "Section Header"), section: true },
  ].flatMap(({ layout, section }) => {
    const art = artOf(layout);
    if (layout === undefined || art.length === 0) return [];
    const drawn = motifArt(motif, section, 0).join("");
    return [
      { layout, splices: art.map((s, i) => ({ from: s.src.from, to: s.src.to, text: i === 0 ? drawn : "" })) },
    ];
  });
}
