// A deck save's receipt: what the file read back holds, written and not, and what the save drew otherwise than asked
// or left to clear (bands of empty space, words over another piece or near an edge, dates and figures with no source,
// charts' data and fit, the pieces it placed itself), and the slides' files when it moved slides or put a renamed file
// back under its own name.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { versionAt } from "@agentic-office/host/door";
import { readUndos, type Paths } from "@agentic-office/host/state";
import { notBeside } from "../dates-given.ts";
import { unsourcedDates, unsourcedSection } from "../dates-said.ts";
import type { Said } from "../verbs.ts";
import { unitSpaceLine } from "../unit-space.ts";
import { wrongDayLine } from "@agentic-office/service/ao/found";
import { alikeLines } from "./alike.ts";
import { firstLookLines } from "@agentic-office/deck/starter-look";
import { figuresTold } from "@agentic-office/deck/box-move";
import { groundsTold } from "./ground-told.ts";
import { ownTold } from "@agentic-office/deck/own-looks";
import { sidesAsked } from "./side-asked.ts";
import { bandLines, spaceOnce, type InkBefore } from "@agentic-office/deck/bands";
import { saysUntitled } from "@agentic-office/deck/blank-fields";
import { boxesNoted, ledBy, ledLines, withLoosened } from "@agentic-office/deck/arrows-led";
import type { Noted } from "@agentic-office/deck/change";
import { crowdedLines } from "./chart-crowd.ts";
import { chartFitLines } from "./chart-fit.ts";
import type { FolderDiff } from "@agentic-office/deck/diff-deck";
import { faintByTheme } from "@agentic-office/deck/faint";
import { flagFiles, heldAtOpen, ownAtOpen } from "./faults.ts";
import type { DeckBase, Layout } from "@agentic-office/deck/folder";
import { footToldLines } from "@agentic-office/deck/foot-told";
import type { Already, Respelled } from "@agentic-office/deck/held";
import { languagesTold } from "@agentic-office/deck/languages";
import { lookalikeLines } from "./lookalike.ts";
import { MASTER_MD } from "@agentic-office/deck/master-text";
import { mastersTold } from "./master-told.ts";
import { MAY_STAY } from "@agentic-office/deck/one-line";
import { notesTold } from "./notes-told.ts";
import { onePairByTheme } from "./one-pair.ts";
import { drawingsPlaced } from "@agentic-office/deck/made-drawing";
import { placedLines, placedPieces } from "@agentic-office/deck/placed";
import { chartBooks, chartReadback, namesMoved, newChartReadback } from "./readback.ts";
import { deckReceipt, newFlags } from "@agentic-office/deck/receipt";
import { drawnNow, refitsOf } from "@agentic-office/deck/refits";
import { FINER, finerFigures } from "./rounding.ts";
import type { Sent } from "@agentic-office/deck/send";
import { sizedLines } from "@agentic-office/deck/sized";
import { stylesNoted } from "./table-styles.ts";
import { takenOff } from "./taken-off.ts";
import { titleOffers } from "@agentic-office/deck/title-even";

const section = (head: string, lines: readonly string[]): string[] =>
  lines.length === 0 ? [] : [head, ...lines];

const textIn = (p: Paths, file: string): string => {
  const path = join(p.folder, file);
  return existsSync(path) ? readFileSync(path, "utf8") : "";
};

/** The slides' files of a deck of more slides than this are counted, not listed: the folder lists them. */
const NAMED = 40;

/** The folder's saves its undo record keeps, while the file is the last one's. */
function earlierSaves(p: Paths): number {
  const undos = readUndos(p);
  return existsSync(p.file) && undos.at(-1)?.after === versionAt(p.file) ? undos.length : 0;
}

/**
 * A receipt's lines with each slide's file by the name it has now: a slide deleted, added or moved gives those after it
 * another number, and a reader takes a slide's number from its file's name. A name the agent gave a file stays as it is.
 */
function namedNow(receipt: string, was: DeckBase, now: DeckBase): string {
  const files = new Map(now.slides.map((s) => [s.anchor, s.file] as const));
  const names = new Map(was.slides.map((s) => [s.file, files.get(s.anchor) ?? s.file] as const));
  return receipt.replace(/\bslides\/[\w-]+\.md/gu, (name) => names.get(name) ?? name);
}

/** The receipt of a save, from what the file read back holds, and the slides' files when the save moved slides. */
export function told(
  p: Paths,
  base: DeckBase,
  layout: Layout,
  diff: FolderDiff,
  x: {
    readonly sent: Sent;
    readonly failed: readonly string[];
    readonly unconfirmed: readonly string[];
    readonly touched: ReadonlySet<string>;
    /** The slides whose copied pieces a later pass puts there: their empty space is not told yet. */
    readonly filling: ReadonlySet<string>;
    /** The slides no person has seen yet, whose missing titles the save's last line says. */
    readonly fresh: ReadonlySet<string>;
    /** Of each slide, before this pass or the one that left its empty space untold. */
    readonly ink: InkBefore;
    readonly respelled: readonly Respelled[];
    /** The agent's files as the save read them. */
    readonly mine: ReadonlyMap<string, string>;
    /** The copied slides' files whose other lines a save's later pass writes, if any; null in its first. */
    readonly copies: ReadonlySet<string> | null;
    readonly already: readonly Already[];
    readonly noted: readonly Noted[];
    readonly env: NodeJS.ProcessEnv;
    /** Whether the save's last lines name a listed fault again. */
    readonly last: (line: string) => boolean;
  },
): Said & { readonly lower: ReadonlySet<string>; readonly flagged: boolean } {
  const own = languagesTold(() => new Uint8Array(readFileSync(p.file)), ownTold(figuresTold(groundsTold(x.sent), base, layout), layout));
  const atOpen = ownAtOpen(p);
  const settled = new Set([...x.touched].filter((a) => !x.filling.has(a)));
  const bands = x.failed.length > 0 ? { said: [], asFull: new Set<string>(), stood: new Set<string>() } : bandLines(base, layout, settled, x.ink, (a) => atOpen?.signs.has(a) === true);
  const onPieces = newFlags(
    new Map(flagFiles(base).map((s) => [s.anchor, base.files[s.file] ?? ""] as const)),
    new Map(
      flagFiles(layout.base)
        .filter((s) => x.touched.has(s.anchor) || (s.anchor === MASTER_MD && MASTER_MD in base.files))
        .map(
          (s) => [s.anchor, { file: s.file, text: layout.files.get(s.file)?.text ?? "" }] as const,
        ),
    ),
    heldAtOpen(p),
  );
  const asked = sidesAsked(onPieces, own);
  const sent = withLoosened({ ...x.sent, written: asked.written }, layout);
  const said = asked.flags.filter((f) => !saysUntitled(f.line, layout.base, x.fresh));
  const once = spaceOnce(x.failed.length > 0 ? [] : [...faintByTheme(base, layout), ...onePairByTheme(base, layout), ...said], bands);
  // After a new slide size, the pieces the layouts refit are the size's lines' to name.
  const sized = x.failed.length > 0 ? [] : sizedLines(base, layout, sent.written);
  const now = (f: string): string => textIn(p, f);
  const led = ledBy(sent.applied);
  const added = x.failed.length > 0 ? [] : placedPieces(base, x.mine, layout, x.touched, now, { onlyNew: sized.length > 0, led });
  const placed = drawingsPlaced(sent, added);
  const receipt = deckReceipt({
    name: p.name,
    sent: placed.sent,
    problems: diff.problems,
    stays: diff.stays,
    empty: bands.said.map((b) => b.line),
    flags: once.flags.filter((f) => !x.last(f.line)),
    slides: layout.base.slides.length,
    // By the slides the file has now: an added one is touched under its new file's name as well.
    touched: layout.base.slides.filter((s) => x.touched.has(s.anchor)).length,
    failed: x.failed,
    unconfirmed: x.unconfirmed,
    respelled: x.respelled.map((r) => ({ at: r.change.at, now: r.now })),
    copies: x.copies,
    earlier: earlierSaves(p),
    already: x.already.map((a) => ({ ...a, at: a.change.at })),
    noted: boxesNoted([...x.noted, ...(x.failed.length > 0 ? [] : stylesNoted(base, x.mine, layout))], layout).map((n) => {
      const made = n.adds === true ? sent.made.get(n.at.file) : undefined;
      const is = layout.base.slides.some((s) => s.anchor === made);
      return is ? { ...n, note: `${n.note}, now {${made ?? ""}}` } : n;
    }),
  });
  // A slide file the agent renamed whose move is not written is back under its own name: the list says where.
  const named = new Set(layout.base.slides.map((s) => s.file));
  const moved =
    diff.added.length > 0 ||
    diff.deleted.size > 0 ||
    sent.written.some((c) => "move" in c.op && c.tool === "deck.slides") ||
    [...x.mine.keys()].some((f) => f.startsWith("slides/") && !named.has(f) && !existsSync(join(p.folder, f)));
  const files = layout.base.slides.map((s) => s.file);
  const order =
    !moved || x.failed.length > 0
      ? []
      : files.length > NAMED
        ? [`The slides' files now: ${files.length}, ${files[0] ?? ""} to ${files.at(-1) ?? ""}, each named by its slide's place and anchor.`]
        : ["The slides' files now:", ...files.map((f) => `  ${f}`)];
  const back = [...chartReadback(sent.written, layout, x.mine, base), ...newChartReadback(base, layout, x.mine, sent.made)];
  const books = [...chartBooks(sent.written, layout), ...namesMoved(sent.written, layout, x.mine)];
  const refits =
    x.failed.length > 0 || sized.length > 0 ? [] : refitsOf(base, layout, sent.written, x.touched, led);
  const near = drawnNow(layout, sent.written);
  const slideTexts = layout.base.slides
    .filter((s) => x.touched.has(s.anchor))
    .map((s) => ({ at: s.file, text: layout.files.get(s.file)?.text ?? "" }));
  const drawnOtherwise = [
    ...section(
      "The deck's footer and slide numbers:",
      x.failed.length > 0 ? [] : footToldLines(base, layout.base, layout.foot, sent.written),
    ),
    ...section(
      "What the slide masters draw under the slides, of what it changed there:",
      x.failed.length > 0 ? [] : mastersTold(base, layout, sent.written),
    ),
    ...sized,
    ...section("What it moved or sized, drawn near an edge:", near),
    ...unsourcedSection(
      x.failed.length > 0
        ? []
        : notBeside(unsourcedDates(slideTexts, Object.values(base.files)), p.file, x.env),
    ),
    ...(x.failed.length > 0 ? [] : wrongDayLine(slideTexts, Object.values(base.files))),
    ...(x.failed.length > 0
      ? []
      : unitSpaceLine(slideTexts, Object.entries(base.files), Object.entries(layout.base.files))),
    ...section(
      FINER,
      x.failed.length > 0
        ? []
        : finerFigures(
            layout.base.slides
              .filter((s) => x.touched.has(s.anchor))
              .map((s) => ({ at: s.file, text: layout.files.get(s.file)?.text ?? "" })),
            base.files,
          ).map((l) => `- ${l}`),
    ),
    ...section("A chart draws these otherwise than written:", back),
    ...section(
      "A chart's text that fit and no longer fits at its new size (from its font's widths), to size or move on its line:",
      x.failed.length > 0 ? [] : chartFitLines(base, layout, sent.written),
    ),
    ...section("Labels of a chart's bars with too little room:", crowdedLines(sent, layout)),
    ...section("The charts' data:", books),
    ...section("The arrows of the pieces it moved or sized:", x.failed.length > 0 ? [] : ledLines(sent.applied, layout)),
    ...section(
      "Taken off with what it deleted, the words left as they were (slides by their numbers before):",
      x.failed.length > 0 ? [] : takenOff(sent.applied, layout),
    ),
    ...section("Refit by the save, though no line moved or sized them:", refits),
    ...(x.failed.length > 0 ? [] : firstLookLines(base, layout)),
    ...section(
      "Slides in a row that look alike, each pair better in two forms:",
      x.failed.length > 0 ? [] : alikeLines(base, layout, new Set(bands.said.map((b) => b.anchor))),
    ),
    ...section(
      "Titles whose second line is one word, each right as it stands (offered, not asked):",
      x.failed.length > 0 ? [] : titleOffers(base, layout, x.touched),
    ),
    ...section(
      "The pieces this save added or placed itself, each line as the folder now holds it:",
      placedLines(placed.others),
    ),
    ...(x.failed.length > 0 ? [] : notesTold(base, layout.base)),
  ];
  const all = sent.refused.length + diff.problems.length === 0 && x.noted.every((n) => n.left === undefined);
  // A wrap that may stay asks for nothing.
  const flagged = once.flags.some((f) => !f.line.endsWith(MAY_STAY));
  const typed = x.failed.length > 0 ? [] : lookalikeLines(x.mine, base.files);
  const text = [namedNow(receipt, base, layout.base), ...typed, ...drawnOtherwise, ...order].join("\n");
  return { exit: all ? 0 : 1, text, lower: once.lower, flagged };
}
