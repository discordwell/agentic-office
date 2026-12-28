// What a piece's runs and text body set that the folder showed nowhere: a font named on the runs that is not the
// theme's, with what draws it here; letter spacing; the line spacing an autofit took off; and body text set by hand
// under the size its placeholder gives it. Without them a reader has to look for each in the package's XML.
import { widthsVary, type DrawStatus } from "@agentic-office/contracts";
import { lettersIn, scriptFont, scriptsShown, type Script } from "@agentic-office/contracts/marks";
import { layoutBody, packMetrics } from "../../core/fit/index.ts";
import { lastParas } from "../../core/pieces/body-ways.ts";
import { deckDepartures } from "../../core/pieces/departures.ts";
import {
  bodyRun,
  masterOf,
  pieceAt,
  type DeckModel,
  type PieceModel,
  type ThemeModel,
} from "../../core/pml/index.ts";

type Runs = NonNullable<PieceModel["text"]>["paragraphs"][number]["runs"];
const runsOf = (p: PieceModel): Runs => p.text?.paragraphs.flatMap((x) => x.runs) ?? [];
// A table's cells' runs are not read here: a cell's look is the table's (departs.ts cellFacts).
const plural = (xs: readonly unknown[], one: string): string => (xs.length > 1 ? `${one}s` : one);

/** What a stand-in's widths are against its face's: "same widths". */
export const widthsSaid = (status: DrawStatus, by: string): string =>
  status !== "same_widths" ? "other widths" : widthsVary(by) ? "whose widths may differ" : "same widths";

/** A face as theme.md names it: what draws it here, and whether its widths are the face's. */
function drawn(name: string): string {
  const a = packMetrics().face(name, false, false, null);
  if (a.status === "exact" || a.status === "embedded") return name;
  const by = a.drawnWith.replace(/\s+[\d.]+$/u, "");
  if (by === name) return name;
  return `${name} (drawn here with ${by}, ${widthsSaid(a.status, by)})`;
}

/** Each script's face as a run holds it, and as a theme does. */
const SLOTS: Readonly<Record<Script, readonly [run: "font" | "ea" | "cs", theme: "latin" | "ea" | "cs"]>> = {
  latin: ["font", "latin"],
  eastAsia: ["ea", "ea"],
  complex: ["cs", "cs"],
};
type ThemeFaces = Readonly<Record<Script, ReadonlySet<string>>>;

/** The theme's heading and body face for each script. */
function themeFaces(theme: ThemeModel | undefined): ThemeFaces {
  const of = (s: Script): ReadonlySet<string> =>
    new Set([theme?.fonts.major, theme?.fonts.minor].flatMap((f) => f?.[SLOTS[s][1]] ?? []));
  return { latin: of("latin"), eastAsia: of("eastAsia"), complex: of("complex") };
}

const textOf = (r: Runs[number]): string => (r.kind === "text" || r.kind === "field" ? r.text : "");

/** The faces, none of the theme's, that the runs name for the letters of a script they hold. */
function facesFor(p: PieceModel, script: Script, theme: ThemeFaces, every: boolean): string[] {
  const names = runsOf(p).flatMap((r) => {
    if (r.kind === "math" || (!every && lettersIn(textOf(r), script) === 0)) return [];
    const f = r.props[SLOTS[script][0]];
    return f !== undefined && "name" in f && !theme[script].has(f.name) ? [f.name] : [];
  });
  return [...new Set(names)].sort();
}

/** `font X`, the face the words are drawn in where the runs name one; for words in two scripts, each script's own. */
function fontFacts(p: PieceModel, theme: ThemeFaces, named: (face: string) => string): string[] {
  const written = scriptsShown(runsOf(p).map(textOf).join(""));
  const scripts: readonly Script[] = written.length === 0 ? ["latin"] : written;
  const faces = scripts.map((s) => facesFor(p, s, theme, written.length === 0));
  const said = (names: readonly string[], s: Script): string => `${plural(names, "font")} ${names.map((n) => (s === "latin" ? named(n) : n)).join(", ")}`;
  const [first = []] = faces;
  if (faces.every((f) => f.join("|") === first.join("|"))) return first.length === 0 ? [] : [said(first, scripts[0] ?? "latin")];
  return scripts.flatMap((s, i) => {
    const names = faces[i] ?? [];
    return names.length === 0 ? [] : [`${scriptFont(s).replace(/font$/u, "")}${said(names, s)}`];
  });
}

function factsOf(p: PieceModel, theme: ThemeFaces, named: (face: string) => string): string[] {
  const props = runsOf(p).flatMap((r) => (r.kind === "math" ? [] : [r.props]));
  const spaced = [
    ...new Set(
      props.flatMap((x) => (x.spacing === undefined || x.spacing === 0 ? [] : [x.spacing / 100])),
    ),
  ].sort((a, b) => a - b);
  const fit = p.text?.bodyPr.autofit;
  const cut = fit?.kind === "shrink" ? (fit.lnSpcReduction ?? 0) : 0;
  return [
    ...fontFacts(p, theme, named),
    ...(spaced.length === 0 ? [] : [`letter spacing ${spaced.join(", ")} pt`]),
    ...(cut > 0 ? [`line spacing cut ${cut}% to fit`] : []),
  ];
}

/**
 * Each body placeholder of slide i whose paragraph a size departure sets by hand under the size its body gives it: its
 * own list style, then its layout's and master's. A list style the slide's placeholder sets is its body, not a size set
 * by hand; and a size most slides set by hand is the deck's own, which departs from nothing.
 */
function underBody(deck: DeckModel, i: number): Map<PieceModel, string> {
  const out = new Map<PieceModel, string>();
  const slide = deck.slides[i];
  if (slide === undefined) return out;
  for (const d of deckDepartures(deck)) {
    const x = d.departure;
    if (d.slideIndex !== i || d.cell !== null || d.paragraph === null) continue;
    if (d.klass?.role !== "body" || x.kind !== "look_differs") continue;
    const piece = pieceAt(slide.pieces, d.path);
    if (piece === null || out.has(piece) || !x.diffs.some((y) => y.prop === "sizePt")) continue;
    const body = bodyRun(deck, slide, { piece: d.path }, d.paragraph).sizePt;
    const set = Math.min(
      ...(piece.text?.paragraphs[d.paragraph]?.runs ?? []).flatMap((r) =>
        r.kind === "text" && r.text.trim() !== "" && r.props.size !== undefined
          ? [r.props.size / 100]
          : [],
      ),
    );
    if (set < body) {
      const keep = atBody(deck, i, d.path, piece, (body / set) * 100);
      out.set(piece, `${set} pt under its placeholder's ${body} pt${keep}`);
    }
  }
  return out;
}

/**
 * What keeps its words inside at its body's size: ", at which its words fit" where they all do, else ", its last N
 * paragraphs on another slide keep that size" where moving them does; nothing where neither does.
 */
function atBody(
  deck: DeckModel,
  i: number,
  path: readonly number[],
  piece: PieceModel,
  scale: number,
): string {
  const slide = deck.slides[i];
  if (slide === undefined || piece.text === null) return "";
  const fonts = packMetrics();
  const whole = layoutBody(piece.text, piece.box, deck, slide, { piece: path }, fonts, { scale });
  if (whole.status === "fits") return ", at which its words fit";
  const n = lastParas(deck, slide, path, piece.text, piece.box, fonts, scale);
  if (n === null) return "";
  return n === 1
    ? ", its last paragraph on another slide keeps that size"
    : `, its last ${n} paragraphs on another slide keep that size`;
}

/**
 * Each piece of slide i, members included, whose runs or text body set what factsOf names, with those facts. `isPlain`:
 * those alone, with no word of what draws a font here or of a size under the body's.
 */
export function runFacts(deck: DeckModel, i: number, isPlain = false): Map<PieceModel, string[]> {
  const out = new Map<PieceModel, string[]>();
  const slide = deck.slides[i];
  if (slide === undefined) return out;
  const theme = themeFaces(masterOf(deck, slide)?.theme);
  const under = isPlain ? new Map<PieceModel, string>() : underBody(deck, i);
  const named = isPlain ? (face: string): string => face : drawn;
  const visit = (ps: readonly PieceModel[]): void => {
    for (const p of ps) {
      const small = under.get(p);
      const facts = [...factsOf(p, theme, named), ...(small === undefined ? [] : [small])];
      if (facts.length > 0) out.set(p, facts);
      visit(p.children);
    }
  };
  visit(slide.pieces);
  return out;
}
