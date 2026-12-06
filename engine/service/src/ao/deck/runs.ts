// What a piece's runs and text body set that the folder showed nowhere: a font named on the runs that is not the
// theme's, with what draws it here; letter spacing; and the line spacing an autofit took off. Without them a reader
// has to look for each in the package's XML.
import { packMetrics } from "../../core/fit/index.ts";
import { masterOf, type DeckModel, type PieceModel } from "../../core/pml/index.ts";

type Runs = NonNullable<PieceModel["text"]>["paragraphs"][number]["runs"];
const runsOf = (p: PieceModel): Runs => p.text?.paragraphs.flatMap((x) => x.runs) ?? [];
// A table's cells' runs are not read here: a cell's look is the table's (departs.ts cellFacts).
const plural = (xs: readonly unknown[], one: string): string => (xs.length > 1 ? `${one}s` : one);

/** A face as theme.md names it: what draws it here, and whether its widths are the face's. */
function drawn(name: string): string {
  const a = packMetrics().face(name, false, false, null);
  if (a.status === "exact" || a.status === "embedded") return name;
  const by = a.drawnWith.replace(/\s+[\d.]+$/u, "");
  if (by === name) return name;
  return `${name} (drawn here with ${by}, ${a.status === "same_widths" ? "same" : "other"} widths)`;
}

function factsOf(p: PieceModel, theme: ReadonlySet<string>): string[] {
  const props = runsOf(p).flatMap((r) => (r.kind === "math" ? [] : [r.props]));
  const named = [
    ...new Set(
      props.flatMap((x) =>
        x.font !== undefined && "name" in x.font && !theme.has(x.font.name) ? [x.font.name] : [],
      ),
    ),
  ].sort();
  const spaced = [
    ...new Set(
      props.flatMap((x) => (x.spacing === undefined || x.spacing === 0 ? [] : [x.spacing / 100])),
    ),
  ].sort((a, b) => a - b);
  const fit = p.text?.bodyPr.autofit;
  const cut = fit?.kind === "shrink" ? (fit.lnSpcReduction ?? 0) : 0;
  return [
    ...(named.length === 0 ? [] : [`${plural(named, "font")} ${named.map(drawn).join(", ")}`]),
    ...(spaced.length === 0 ? [] : [`letter spacing ${spaced.join(", ")} pt`]),
    ...(cut > 0 ? [`line spacing cut ${cut}% to fit`] : []),
  ];
}

/** Each piece of slide i, members included, whose runs or text body set what factsOf names, with those facts. */
export function runFacts(deck: DeckModel, i: number): Map<PieceModel, string[]> {
  const out = new Map<PieceModel, string[]>();
  const slide = deck.slides[i];
  if (slide === undefined) return out;
  const fonts = masterOf(deck, slide)?.theme.fonts;
  const theme = new Set(
    [fonts?.major.latin ?? "", fonts?.minor.latin ?? ""].filter((x) => x !== ""),
  );
  const visit = (ps: readonly PieceModel[]): void => {
    for (const p of ps) {
      const facts = factsOf(p, theme);
      if (facts.length > 0) out.set(p, facts);
      visit(p.children);
    }
  };
  visit(slide.pieces);
  return out;
}
