// The properties a small element states, each under a key: one attribute, or one choice of children, as the six fills
// are. A key the table does not name is the attribute's or the child's own name, so none is passed over.
import { attributesOf, localName, prefixOf, tagName } from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { BULLETS, FILLS, PPR_ATTRS, PPR_KIDS, RPR_ATTRS, RPR_KIDS, TCPR_KIDS } from "../deck-write/el.ts";
import { canon, seenKids, type Spelling } from "./canon.ts";

/** How one kind of element holds its properties: which children are one choice, and the schema's order of both. */
export interface Bag {
  /** Child or attribute to key; absent: its own name. Null: nobody sees it. */
  readonly keys: Readonly<Record<string, string | null>>;
  readonly attrs: readonly string[];
  readonly kids: readonly string[];
}

const choice = (key: string, names: readonly string[]): Record<string, string> => Object.fromEntries(names.map((n) => [n, key]));
const FILL = choice("fill", FILLS);
const EFFECTS = choice("effects", ["effectLst", "effectDag"]);

export const RUN: Bag = {
  keys: {
    ...FILL,
    ...EFFECTS,
    ...choice("underlineLine", ["uLnTx", "uLn"]),
    ...choice("underlineFill", ["uFillTx", "uFill"]),
    ln: "outline",
    sz: "size",
    b: "bold",
    i: "italic",
    u: "underline",
    cap: "caps",
    spc: "spacing",
    latin: "font",
    hlinkClick: "link",
    hlinkMouseOver: "hoverLink",
    kern: null,
    ...Object.fromEntries(["dirty", "err", "smtClean", "smtId", "noProof", "lang", "altLang", "kumimoji", "normalizeH", "bmk"].map((n) => [n, null])),
  },
  attrs: RPR_ATTRS,
  kids: RPR_KIDS,
};
export const PARA: Bag = {
  keys: {
    ...choice("bullet", BULLETS),
    ...choice("bulletColour", ["buClrTx", "buClr"]),
    ...choice("bulletSize", ["buSzTx", "buSzPct", "buSzPts"]),
    ...choice("bulletFont", ["buFontTx", "buFont"]),
    lvl: "level",
    algn: "align",
    lnSpc: "lineSpacing",
    spcBef: "before",
    spcAft: "after",
    tabLst: "tabs",
    eaLnBrk: null,
    latinLnBrk: null,
    hangingPunct: null,
    defTabSz: null,
  },
  attrs: PPR_ATTRS,
  kids: PPR_KIDS,
};
export const BODY: Bag = {
  keys: {
    ...choice("autofit", ["noAutofit", "normAutofit", "spAutoFit"]),
    lIns: "insetLeft",
    tIns: "insetTop",
    rIns: "insetRight",
    bIns: "insetBottom",
    numCol: "columns",
    spcCol: "columnGap",
    prstTxWarp: "warp",
    rtlCol: null,
    compatLnSpc: null,
    forceAA: null,
    fromWordArt: null,
    spcFirstLastPara: null,
    vertOverflow: null,
    horzOverflow: null,
  },
  attrs: ["rot", "spcFirstLastPara", "vertOverflow", "horzOverflow", "vert", "wrap", "lIns", "tIns", "rIns", "bIns", "numCol", "spcCol", "rtlCol", "fromWordArt", "anchor", "anchorCtr", "forceAA", "upright", "compatLnSpc"],
  kids: ["prstTxWarp", "noAutofit", "normAutofit", "spAutoFit", "scene3d", "sp3d", "flatTx", "extLst"],
};
export const SHAPE: Bag = {
  keys: { ...FILL, ...EFFECTS, ...choice("geometry", ["custGeom", "prstGeom"]), xfrm: null, ln: "line", scene3d: "scene", sp3d: "solid", bwMode: null },
  attrs: ["bwMode"],
  kids: ["xfrm", "custGeom", "prstGeom", ...FILLS, "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"],
};
export const CELL: Bag = {
  keys: { ...FILL, marL: "insetLeft", marR: "insetRight", marT: "insetTop", marB: "insetBottom", horzOverflow: null },
  attrs: ["marL", "marR", "marT", "marB", "vert", "anchor", "anchorCtr", "horzOverflow"],
  kids: TCPR_KIDS,
};
export const TABLE: Bag = {
  keys: { ...FILL, ...EFFECTS, ...choice("style", ["tableStyle", "tableStyleId"]) },
  attrs: ["rtl", "firstRow", "firstCol", "lastRow", "lastCol", "bandRow", "bandCol"],
  kids: [...FILLS, "effectLst", "effectDag", "tableStyle", "tableStyleId", "extLst"],
};
/** A picture's own frame: its image, what is cut off, and how it fills the rest. */
export const PICTURE: Bag = {
  keys: { blip: "image", srcRect: "crop", rotWithShape: null, dpi: null },
  attrs: ["dpi", "rotWithShape"],
  kids: ["blip", "srcRect", "tile", "stretch"],
};

/** What an element states by key, each said in one spelling. An element that is not there states nothing. */
export type Stated = ReadonlyMap<string, string>;
export const NOTHING: Stated = new Map();

export function keyIn(bag: Bag, name: string): string | null {
  const local = localName(name);
  const key = bag.keys[local];
  return key === undefined ? local : key;
}

export function statedIn(s: Spelling, el: number | undefined, bag: Bag): Stated {
  if (el === undefined) return NOTHING;
  const out = new Map<string, string>();
  const add = (key: string | null, said: string): void => {
    if (key !== null) out.set(key, `${out.get(key) ?? ""}${said}`);
  };
  for (const a of attributesOf(s.t, el))
    if (prefixOf(a.name) === "" && a.name !== "xmlns") add(keyIn(bag, a.name), decodeAttribute(a.raw));
  for (const c of seenKids(s.t, el)) add(keyIn(bag, tagName(s.t, c)), canon(s, c));
  return out;
}

/** The child tokens of an element that hold this key, in their order. */
export const holding = (t: XmlTokens, el: number, bag: Bag, key: string): number[] =>
  seenKids(t, el).filter((c) => keyIn(bag, tagName(t, c)) === key);
