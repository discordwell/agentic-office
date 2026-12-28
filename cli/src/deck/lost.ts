// What a save took out of the file that the agent's folder still holds: words a paragraph, a one-line piece or a cell
// held in the file before the save and holds nowhere in it after, whatever their marks, and a placeholder that held
// something on a slide before and is gone after, each where a line of the folder still holds or names it. An empty one,
// which new pieces may take the place of, holds nothing to lose, and a line left empty asks for no place of its own.
// Such a save wrote one part of an edit and not another (a deletion beside a refused line that was to hold its words):
// its receipt names each, never that no fault is left. A footer's line whose words deck.md's `footer:` changed in the
// save is no such line: the file laid out anew gives it the new words. Nor is a slide number's that deck.md's
// `slide numbers: off` takes away.
import { matchText } from "@agentic-office/contracts/marks";
import { allPieces, parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { isBlank } from "@agentic-office/deck/blank-fields";
import { q } from "@agentic-office/deck/change";
import { footerWords, numbersSet } from "@agentic-office/deck/diff-props";
import { knownOf, type DeckBase } from "@agentic-office/deck/folder";

interface Words {
  readonly text: string;
  readonly line: number;
}

/** The words of a slide file's lines, a line read as no piece's included, each with its line. */
function wordsOf(doc: SlideDoc): Words[] {
  const strays = doc.strays.flatMap((s) => (s.piece === undefined ? [] : [s.piece]));
  return [
    ...allPieces([...doc.pieces, ...strays]).flatMap((p) => [
      { text: p.text ?? "", line: p.line },
      ...p.paras,
      ...p.rows.flatMap((r) => r.cells.map((c) => ({ text: c.text, line: r.line }))),
    ]),
    ...(doc.notes?.paras ?? []),
  ].filter((w) => w.text.trim() !== "");
}

const nameOf = (label: string): string => label.split(" · ")[0] ?? "";

/** Whether a piece holds words, rows, a chart or a picture. */
const holding = (p: PieceNode): boolean =>
  (p.text ?? "").trim() !== "" ||
  p.paras.some((x) => x.text.trim() !== "") ||
  p.rows.length > 0 ||
  p.chart !== null ||
  p.alt !== null;

/** A line's words as the file holds them, whatever marks the line gives them. */
const plain = (text: string): string => matchText(text).trim();

/** Each slide of a laid-out deck, by anchor, its file read. */
const docsOf = (b: DeckBase): Map<string, SlideDoc> =>
  new Map(b.slides.map((s) => [s.anchor, parseSlide(b.files[s.file] ?? "", knownOf(b), b.layouts)]));

/** What deck.md's lines of the deck's foot leave: the footer's words, and whether the save turned the numbers off. */
interface FootLeft {
  readonly footer: string;
  readonly off: boolean;
}

/** Whether the line is a footer that stands in the file with the words deck.md gives, or a number deck.md took away. */
function setByDeck(p: PieceNode, after: SlideDoc | undefined, foot: FootLeft): boolean {
  if (p.anchor === null) return false;
  if (nameOf(p.label) === "slide number") return foot.off;
  const now = after?.pieces.find((x) => x.anchor === p.anchor);
  return nameOf(p.label) === "footer" && plain(now?.text ?? "") === plain(foot.footer);
}

/** A receipt line for each thing `before` held, `mine` (the agent's files) holds, and `after` does not hold. */
export function lostIn(
  before: DeckBase,
  mine: ReadonlyMap<string, string>,
  after: DeckBase,
): string[] {
  const [had, has] = [docsOf(before), docsOf(after)];
  const texts = (docs: Map<string, SlideDoc>): Set<string> =>
    new Set([...docs.values()].flatMap((d) => wordsOf(d).map((w) => plain(w.text))));
  const [was, is] = [texts(had), texts(has)];
  const foot: FootLeft = {
    footer: footerWords(after.files["deck.md"] ?? "", undefined),
    off: numbersSet(before.files["deck.md"] ?? "", mine.get("deck.md")) === "off",
  };
  const places = new Set(Object.values(before.layouts).flat());
  const named = (d: SlideDoc | undefined, empty: boolean): Set<string> =>
    new Set(
      (d?.pieces ?? [])
        .filter((p) => empty || holding(p))
        .map((p) => nameOf(p.label))
        .filter((n) => places.has(n)),
    );
  return [...mine]
    .filter(([file]) => file.startsWith("slides/"))
    .flatMap(([file, text]) => {
      const doc = parseSlide(text, knownOf(before), before.layouts);
      const slide = doc.head?.anchor ?? "";
      const [held, holds] = [named(had.get(slide), false), named(has.get(slide), true)];
      return [
        ...wordsOf({ ...doc, pieces: doc.pieces.filter((p) => !setByDeck(p, has.get(slide), foot)) })
          .filter((w) => was.has(plain(w.text)) && !is.has(plain(w.text)))
          .map((w) => `- ${file} line ${w.line}: ${q(w.text)}`),
        ...doc.pieces
          .filter((p) => p.anchor !== null && !isBlank(p, [...places]) && held.has(nameOf(p.label)) && !holds.has(nameOf(p.label)))
          .map((p) => `- ${file} line ${p.line}: the slide's ${nameOf(p.label)} placeholder`),
      ];
    });
}
