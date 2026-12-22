// Words of a Word file in the colour of what is behind them, as a header row in white whose dark fill was lost on the
// way: nobody sees that they are there. The ink is the one a run, its styles or its table's style gives; words with no
// colour of their own Word turns white on a dark ground by itself. The ground is the first of the run's shade or
// highlight, the paragraph's fill, the cell's and the table style's, those of the cell around the table, and the page.
// Where a ground cannot be told, a pattern, bands, a shape that may lie behind, every colour it can be has to hide them.
import type { OpenDocument } from "@agentic-office/contracts";
import { contrast } from "../../core/checks/sheet-look.ts";
import { attr, child, children, namedPart, viewOf, type Named, type Piece, type WBlock, type WPara, type WTable } from "../../core/index.ts";
import { stylesPart } from "../../core/styles/language.ts";
import { styleParaProps, type StyleSheet } from "../../core/styles/styles.ts";
import { TOKEN } from "../../core/xml/index.ts";

/** A contrast to 1 under which words are taken for blank. */
const UNSEEN = 1.5;
const PAGE = "FFFFFF";
const HEX = /^[0-9A-F]{6}$/u;

/** The colours a ground can be; "untold" for one that cannot be told, "open" for none, what is behind it showing. */
type Ground = readonly string[] | "untold" | "open";

const HIGHLIGHTS: Readonly<Record<string, string>> = {
  black: "000000", blue: "0000FF", cyan: "00FFFF", green: "00FF00", magenta: "FF00FF", red: "FF0000", yellow: "FFFF00", white: "FFFFFF",
  darkBlue: "000080", darkCyan: "008080", darkGreen: "008000", darkMagenta: "800080", darkRed: "800000", darkYellow: "808000", darkGray: "808080", lightGray: "C0C0C0",
};

/** The ground a w:shd draws; undefined for no w:shd. */
function shade(n: Named, shd: number): Ground | undefined {
  if (shd < 0) return undefined;
  const val = attr(n, shd, "w", "val") ?? "clear";
  const fill = (attr(n, shd, "w", "fill") ?? "auto").toUpperCase();
  if (val === "nil" || (val === "clear" && fill === "AUTO")) return attr(n, shd, "w", "themeFill") === undefined ? "open" : "untold";
  return val === "clear" && HEX.test(fill) ? [fill] : "untold";
}

/** A style's shades: its own for words and for cells, and those its conditions give cells. */
interface StyleShades {
  readonly basedOn: string | null;
  readonly words: boolean;
  readonly cells: ReadonlyMap<string, Ground>;
}

function shadesOf(doc: OpenDocument): Map<string, StyleShades> {
  const out = new Map<string, StyleShades>();
  const n = namedPart(doc, stylesPart(doc));
  if (n === null) return out;
  const kids = (at: number, name: string): number[] => children(n, at).filter((c) => n.name[c] === name);
  for (const s of kids(n.t.root, "w:style")) {
    const cells = new Map<string, Ground>();
    // Which shows of a shade for the cells, one for their lines and one for the whole table is not worked out.
    const add = (type: string, at: number): void => {
      const others = ["w:tblPr", "w:pPr", "w:rPr"].some((k) => child(n, child(n, at, k), "w:shd") >= 0);
      const g = others ? "untold" : shade(n, child(n, child(n, at, "w:tcPr"), "w:shd"));
      if (g !== undefined) cells.set(type, g);
    };
    add("wholeTable", s);
    for (const c of kids(s, "w:tblStylePr")) add(attr(n, c, "w", "type") ?? "", c);
    const based = child(n, s, "w:basedOn");
    out.set(attr(n, s, "w", "styleId") ?? "", {
      basedOn: based < 0 ? null : (attr(n, based, "w", "val") ?? null),
      words: child(n, child(n, s, "w:rPr"), "w:shd") >= 0,
      cells,
    });
  }
  return out;
}

/** The colours a table's style can put behind a cell in these conditions, the narrower condition before the wider. */
function styleGround(shades: ReadonlyMap<string, StyleShades>, style: string | null, on: readonly string[]): Ground {
  const of = (type: string): Ground | undefined => {
    const seen = new Set<string>();
    for (let id = style; id !== null && !seen.has(id); id = shades.get(id)?.basedOn ?? null) {
      seen.add(id);
      const g = shades.get(id)?.cells.get(type);
      if (g !== undefined) return g;
    }
    return undefined;
  };
  // Which of two conditions that meet in a cell shows, its row's or its column's, is not worked out: it can be either.
  const corners = on.length > 1 ? ["nwCell", "neCell", "swCell", "seCell"] : [];
  const placed = [...on, ...corners].map(of).filter((g) => g !== undefined);
  if (placed.length > 0) return either(placed);
  const bands = ["band1Horz", "band2Horz", "band1Vert", "band2Vert"].map(of).filter((g) => g !== undefined);
  const whole = of("wholeTable") ?? "open";
  return bands.length === 0 ? whole : either([...bands, whole]);
}

/** One of these grounds, whichever it is. */
function either(all: readonly Ground[]): Ground {
  const [first] = all;
  if (all.length === 1 && first !== undefined) return first;
  return all.includes("untold") ? "untold" : [...new Set(all.flatMap((g) => (typeof g === "string" ? [PAGE] : g)))];
}

/** Words that a program reads and no person should: the mark of a signature service, a template's own code. */
const CODE = /^[\s\\/{}[\]<>|«»$#%@_*~^=.:;,-]*[\\{}[\]<>|«»$#@_^=][^]*$|^\S*[\\{}<>|«»$#@_^=]\S*$/u;
const READ = /\p{L}{2}|\d{2}/u;

export interface Unseen {
  readonly words: string;
  readonly ink: string;
  readonly ground: string;
  readonly cell: boolean;
}

interface At {
  readonly n: Named;
  readonly ground: Ground;
  readonly cell: boolean;
}
/** A text a reader is shown, its own colour, null for none, and the ground its run draws. */
interface Shown {
  readonly text: string;
  readonly ink: string | null;
  readonly over: Ground;
}

/** The words of one story after another that stand in the colour of what is behind them. */
class Finder {
  readonly out: Unseen[] = [];
  private readonly shades: ReadonlyMap<string, StyleShades>;
  private readonly sheet: StyleSheet;
  constructor(doc: OpenDocument, sheet: StyleSheet) {
    this.shades = shadesOf(doc);
    this.sheet = sheet;
  }

  blocks(blocks: readonly WBlock[], at: At): void {
    for (const b of blocks) {
      if (b.k === "p") this.para(b, at);
      else if (b.k === "sdt") this.blocks(b.blocks, at);
      else this.table(b, at);
    }
  }

  private table(t: WTable, at: At): void {
    const whole = child(at.n, child(at.n, t.at, "w:tblPr"), "w:shd") >= 0;
    for (const c of t.rows.flatMap((r) => r.cells)) {
      const own = shade(at.n, child(at.n, child(at.n, c.at, "w:tcPr"), "w:shd"));
      const first = c.blocks.find((b): b is WPara => b.k === "p")?.cell;
      const styled = own ?? styleGround(this.shades, first?.style ?? t.styleId, first?.conditions ?? []);
      const ground = whole && !Array.isArray(own) ? "untold" : styled;
      this.blocks(c.blocks, { ...at, cell: true, ground: ground === "open" ? at.ground : ground });
    }
  }

  private para(p: WPara, at: At): void {
    const fill = p.para.fill ?? styleParaProps(this.sheet, p.styleId ?? this.sheet.defaultParagraph).fill;
    const own: Ground = HEX.test(fill ?? "") ? [fill ?? ""] : "untold";
    const ground = fill === undefined || fill === "none" ? at.ground : own;
    const lost: { words: string; ink: string; ground: string }[] = [];
    // Whether the text before is unseen too, and so the last of these.
    let on = false;
    for (const { text, ink, over } of this.shown(at.n, p, p.pieces)) {
      const last = on ? lost.at(-1) : undefined;
      const behind = over === "open" ? ground : over;
      if (text.trim() === "") {
        if (last !== undefined) last.words += text;
      } else if (ink === null || typeof behind === "string" || !behind.every((g) => contrast(ink, g) < UNSEEN)) on = false;
      else if (last?.ink === ink) last.words += text;
      else {
        lost.push({ words: text, ink, ground: behind[0] ?? PAGE });
        on = true;
      }
    }
    for (const l of lost) {
      const words = l.words.replace(/\s+/gu, " ").trim();
      if (READ.test(words) && !CODE.test(words)) this.out.push({ ...l, words, cell: at.cell });
    }
  }

  private *shown(n: Named, p: WPara, pieces: readonly Piece[]): Generator<Shown> {
    for (const x of pieces) {
      if (x.k === "link" || x.k === "control") yield* this.shown(n, p, x.children);
      else if (x.k === "field") yield* this.shown(n, p, x.result);
      else if (x.k === "tab" || x.k === "break") yield { text: " ", ink: null, over: "open" };
      else if (x.k === "text" && x.props.vanish !== true && !x.revs.some((r) => r.kind === "del" || r.kind === "moveFrom")) {
        const ink = x.props.color?.toUpperCase() ?? "";
        const mark = x.props.highlight;
        const lit = mark === undefined || mark === "none" ? undefined : [HIGHLIGHTS[mark] ?? PAGE];
        const styled = [x.rStyle, p.styleId].some((id) => id !== null && this.shades.get(id)?.words === true);
        const over = lit ?? shade(n, child(n, child(n, x.run, "w:rPr"), "w:shd")) ?? (styled ? "untold" : "open");
        yield { text: x.text, ink: HEX.test(ink) ? ink : null, over };
      }
    }
  }
}

/** Whether a drawing of the part may lie behind its text: one the text does not go round. */
function behindText(n: Named): boolean {
  for (let i = 0; i < n.t.count; i++) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    if (n.name[i] === "wp:anchor" && (child(n, i, "wp:wrapNone") >= 0 || /^(?:1|true)$/u.test(attr(n, i, "", "behindDoc") ?? ""))) return true;
    // A watermark is faint and lies behind every page's words by its purpose.
    if (/^v:(?:shape|rect|group|roundrect|oval)$/u.test(n.name[i] ?? "") && !/WaterMark/iu.test(attr(n, i, "", "id") ?? "")) return true;
  }
  return false;
}

/** The page's own colour. */
function pageGround(n: Named): Ground {
  const at = child(n, n.t.root, "w:background");
  const colour = at < 0 ? undefined : attr(n, at, "w", "color")?.toUpperCase();
  // Word shows it only where a setting says so: both are taken.
  return colour === undefined || !HEX.test(colour) ? [PAGE] : [...new Set([colour, PAGE])];
}

/** The words nobody sees, in the text, its headers and footers, and its notes, in reading order. */
export function unseenWords(doc: OpenDocument): Unseen[] {
  const { wdoc } = viewOf(doc);
  const finder = new Finder(doc, wdoc.sheet);
  const body = wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  const page = pageGround(body.named);
  const drawn = wdoc.stories.some((s) => s.scope !== "cmt" && behindText(s.named));
  for (const s of wdoc.stories)
    if (s.scope !== "cmt") finder.blocks(s.blocks, { n: s.named, ground: drawn ? "untold" : page, cell: false });
  return finder.out;
}
