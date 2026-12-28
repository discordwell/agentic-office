// Neighbouring slides of a new deck that show their content in one form: two tables, two lists or two large figures in
// a row look like one slide shown twice. A save that adds them names each pair, with the form the words of one of the
// two ask for as the lines that write it (fill-form.ts); a pair whose words name no other form is not named.
import { parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { standsAt } from "@agentic-office/deck/bands";
import { contentOf, formFor, writeOver, type Form } from "@agentic-office/deck/fill-form";
import { knownOf, type DeckBase, type Layout } from "@agentic-office/deck/folder";

type Kind = "list" | "table" | "figure";
const SAID: Readonly<Record<Kind, string>> = {
  list: "a list",
  table: "a table",
  figure: "one large figure",
};

interface Shown {
  readonly file: string;
  readonly doc: SlideDoc;
  readonly kind: Kind | null;
  readonly text: string;
  /** Where its ink stands down its content area, that area's top and foot first. */
  readonly ink: readonly number[];
}

/** The starter's layout of one large figure over what it means, and the one that takes any content. */
const FIGURE_LAYOUT = "Big Number";
const ANY_LAYOUT = "Title and Content";

/** The layouts a deck of ao's own starter has together; in any other deck the forms its slides have are the deck's. */
const STARTERS = ["Agenda", FIGURE_LAYOUT, "Content and Takeaway", "Closing"];

function kindOf(doc: SlideDoc): Kind | null {
  if (doc.head?.layout === FIGURE_LAYOUT) return "figure";
  const own = contentOf(doc.pieces);
  if (own === null) return null;
  if (own.rows.length > 0) return "table";
  return own.paras.length > 1 ? "list" : null;
}

const wordsOf = (p: PieceNode | undefined): string =>
  p === undefined ? "" : (p.text ?? p.paras.map((q) => q.text.trim()).join(" ")).trim();

/** Fewer characters than this beside the figure's card leave the card they stand on bare. */
const BESIDE = 80;

/** A figure and the sentences under it as a card of the figure beside a card a sentence; null where too little is said of it. */
function besideOf(doc: SlideDoc): string | null {
  const [own, under] = ["content", "takeaway"].map((name) => doc.pieces.find((p) => p.label.startsWith(name)));
  const [first, ...others] = wordsOf(under).split(/(?<=[.!?])\s+(?=\p{Lu})/u);
  if (own === undefined || under === undefined || first === undefined || others.join(" ").length < BESIDE) return null;
  const bare = (s: string): string => s.replace(/\.$/u, "");
  const lines = [
    "pieces · row",
    `  - stat: ${wordsOf(own)}`,
    `    text: ${bare(first)}`,
    "    tone: dark",
    "pieces · column · beside",
    ...others.map((s) => `  - text: ${bare(s)}`),
  ];
  const [from, to] = [Math.min(own.line, under.line), Math.max(own.last, under.last)];
  return `its figure beside what explains it. On its line 1 write \`layout "${ANY_LAYOUT}"\`, and these lines over lines ${from} to ${to}:\n${lines.map((l) => `    ${l}`).join("\n")}`;
}

/** What a slide would show instead, and the lines; null where its words name no other form. */
function otherForm(s: Shown): string | null {
  if (s.kind === "figure") return besideOf(s.doc);
  const own = contentOf(s.doc.pieces);
  const form: Form | null = own === null ? null : formFor(own, standsAt(s.text, s.doc, own, s.ink));
  // A table with taller rows is a table still.
  return own === null || form === null || form.lines.length === 1 ? null : `${form.what}. For it, ${writeOver(own, form)}`;
}

/** A line a pair of slides, both added by this save, that show the same form; `named`: slides whose form is said already. */
export function alikeLines(base: DeckBase, disk: Layout, named: ReadonlySet<string>): string[] {
  if (!STARTERS.every((name) => name in disk.base.layouts)) return [];
  const had = new Set(base.slides.map((s) => s.anchor));
  const known = knownOf(disk.base);
  const out: string[] = [];
  let before: Shown | null = null;
  for (const s of disk.base.slides) {
    const text = disk.files.get(s.file)?.text ?? "";
    const doc = parseSlide(text, known, disk.base.layouts);
    const ink = disk.bands.get(s.anchor)?.ink ?? [];
    const now: Shown = { file: s.file, doc, text, ink, kind: had.has(s.anchor) || named.has(s.anchor) ? null : kindOf(doc) };
    const pair: readonly Shown[] = before?.kind != null && before.kind === now.kind ? [now, before] : [];
    const other = pair.map((x) => ({ x, form: otherForm(x) })).find((y) => y.form !== null);
    if (other !== undefined && before !== null && now.kind !== null)
      out.push(
        `- ${before.file} and ${now.file} each show ${SAID[now.kind]}, so they look like one slide twice. ${other.x.file} can show ${other.form ?? ""}`,
      );
    // A slide that is to take another form is like neither of its neighbours any more.
    before = other?.x === now ? null : now;
  }
  return out;
}
