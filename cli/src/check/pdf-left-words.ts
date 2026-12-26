// What a script's source leaves in the words of a PDF's pages: Markdown's marks, "**Total:** 40", a program's codes,
// "<b>Total</b>" and "&amp;", a value as it writes one out, "['Larch', 'Lowe']", in a table its word for no value, "nan",
// and words that hold the place of others, "[Your name]". What stood there before is its owner's; a text about such marks
// means them, and so do letters in a face for code. A form is there to be filled in.
import { MOST_LEFT, leftIn } from "@agentic-office/service/ao";
import { aboutMarkup, facesOf, isOwnMark, lessTimes, lettersOf, markupOf, pageName, some, type Finding, type Markup, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";
import { quoted } from "./said-once.ts";
import { LEFT, MENDS, namedMarkup } from "./word-markup.ts";

type Page = PdfRead["model"]["pages"][number];
type Line = Page["lines"][number];
interface Said {
  readonly page: Page;
  readonly text: string;
  /** The lines of a paragraph as one, as marks may stand round words that break; false for one line. */
  readonly joined: boolean;
}
interface Mark extends Markup {
  readonly page: Page;
}

const CODE_FACE = /courier|consol|mono|menlo|monaco|lucida sans typewriter/iu;
/** Its letters may be right on the page, and only the file not say which they are. */
const UNKNOWN = "\ufffd";
const NO_VALUE = /(?<!\S)(?:nan|NaN|NaT|<NA>|undefined|null|Unnamed: \d+)(?!\S)/gu;
/** Letters' widths from which on a gap in a line parts two cells of a table. */
const APART = 2.5;

const isShown = (l: Line): boolean => !l.invisible && l.covered.length === 0;

function textsOf({ doc, model }: PdfRead): Said[] {
  const faceOf = facesOf(doc);
  const isCode = (l: Line): boolean => l.spans.some((s) => CODE_FACE.test(faceOf(s.font).name));
  return model.pages.flatMap((page) =>
    page.blocks.flatMap((b): Said[] => {
      const lines = b.lines.flatMap((i) => page.lines[i] ?? []);
      if (!lines.every(isShown) || lines.some(isCode)) return [];
      return [...lines.map((l) => ({ page, text: l.text.trim(), joined: false })), ...(b.kind === "table" || lines.length < 2 ? [] : [{ page, text: b.text.trim(), joined: true }])];
    }),
  );
}

/** The words of a file's notes and answers, which stand on its pages once it is flattened. */
const besideIn = ({ model }: PdfRead): string[] => [...model.notes.map((n) => n.text ?? ""), ...(model.form?.fields ?? []).map((f) => (f.value.v === "text" ? f.value.text : ""))];

/** The words for no value that stand by themselves in a table's cell. */
function emptyIn({ model }: PdfRead): Mark[] {
  return model.pages.flatMap((page) =>
    page.blocks.filter((b) => b.kind === "table").flatMap((b) =>
      b.lines.flatMap((i) => page.lines[i] ?? []).filter(isShown).flatMap((l): Mark[] => {
        const letters = lettersOf(l);
        const text = letters.map((c) => c.ch).join("");
        return [...text.matchAll(NO_VALUE)].flatMap(({ 0: words, index }): Mark[] => {
          const own = letters.slice(index, index + words.length);
          const wide = Math.abs((own.at(-1)?.x ?? 0) - (own[0]?.x ?? 0)) / Math.max(1, own.length - 1);
          const near = [letters.slice(0, index).findLast((c) => c.ch.trim() !== ""), letters.slice(index + words.length).find((c) => c.ch.trim() !== "")];
          const isApart = near.every((c, k) => c === undefined || Math.abs(c.x - (own.at(k === 0 ? 0 : -1)?.x ?? 0)) >= APART * wide);
          return isApart ? [{ page, kind: "empty", words }] : [];
        });
      }),
    ),
  );
}

function marksIn(read: PdfRead, texts: readonly Said[]): readonly Mark[] {
  if (texts.some((t) => aboutMarkup(t.text))) return [];
  // A heading's marks hold for its line alone.
  const marks = texts.flatMap(({ page, text, joined }) => markupOf(text, false).filter((m) => !m.words.includes(UNKNOWN) && !(joined && m.words.startsWith("#"))).map((m): Mark => ({ ...m, page })));
  return lessTimes([...marks, ...emptyIn(read)], texts.map((t) => t.text));
}

function placesOf(model: PdfRead["model"], pages: readonly Page[]): string {
  const names = [...new Set(pages)].map((p) => pageName(model, p));
  return names.length === 1 ? (names[0] ?? "the file") : `pages ${some(names.map((n) => n.replace(/^page /u, "")))}`;
}

export function leftWords({ was, now }: PdfLook): Finding[] {
  const texts = textsOf(now);
  const olds = was === null ? [] : textsOf(was);
  const beside = was === null ? [] : besideIn(was);
  const had = new Set([...olds.map((t) => t.text), ...beside].flatMap((t) => leftIn(t)));
  const own = was === null ? [] : [...marksIn(was, olds), ...beside.flatMap((t) => markupOf(t, false))];
  const marks = marksIn(now, texts).filter((m) => !isOwnMark(m, own));
  const left = now.model.form === null ? texts.flatMap(({ page, text }) => leftIn(text).filter((w) => !had.has(w)).map((words) => ({ page, words }))) : [];
  const words = [...new Set(left.map((x) => quoted(x.words)))];
  return [
    ...[...Map.groupBy(marks, (m) => m.kind)].map(([kind, all]): Finding => {
      const each = [...new Map(all.map((m) => [m.words, m] as const)).values()];
      const count = kind === "empty" ? all.length : each.length;
      return {
        ...{ key: `markup ${kind}`, at: placesOf(now.model, all.map((m) => m.page)), rank: 2 },
        seen: kind === "empty" ? `${count === 1 ? "a cell shows" : `${count} cells show`} ${namedMarkup(all)}, ${LEFT[kind]}` : `${LEFT[kind]} stand in the words: ${namedMarkup(each)}`,
        fix: MENDS[kind],
      };
    }),
    ...(words.length === 0 || words.length > MOST_LEFT
      ? []
      : [
          {
            ...{ key: `stand-ins ${words.join("|")}`, at: placesOf(now.model, left.map((x) => x.page)), rank: 2 as const },
            seen: `${some(words)} still ${words.length === 1 ? "stands" : "stand"} there for the real words`,
            fix: "Write those that the request or the file gives, make none up, leave the rest as they stand, and name them in your reply",
          },
        ]),
  ];
}
