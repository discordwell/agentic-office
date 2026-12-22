// A caption whose number is typed as words, "Figure 4: The pass" on a new line where the document's captions of
// figures number themselves: its number is a field like theirs, so it counts with them, a reference can follow it and
// the list of figures has it. On a line that had such a field, another number typed for it is left to the save, which
// counts every caption on (core/ops/captions.ts). So both are read with the field's token there, before the diff.
import type { InlineToken } from "@agentic-office/contracts";
import { CAPTION_NUMBERS, captionNumber } from "@agentic-office/contracts/marks";
import type { FolderFile, FolderLine } from "@agentic-office/contracts/folder";

/** A caption in a folder's text: its label, its number and what stands behind that, "Figure ⟦field SEQ: "3"⟧: ". */
const CAPTION = new RegExp(`(?<=[}\\]|*] ?)(\\p{L}[\\p{L}\\p{M}.]*)[ \\u00a0](?:${CAPTION_NUMBERS.source})([:.)–—-]?)`, "gu");
const TYPED = /^(\p{L}[\p{L}\p{M}.]*)([ \u00a0])(\d{1,4})([:.)–—-]?)(?=\s|$)/u;

/** How the document's captions of one label are written. */
interface Label {
  /** Their field as its token names it: "SEQ", or its whole code. */
  readonly field: string;
  readonly numbers: string[];
  readonly after: Set<string>;
}

export type Labels = ReadonlyMap<string, Label>;

/** The labels of a document's captions that number themselves, from its body's text. */
export function captionLabels(files: readonly Pick<FolderFile, "path" | "text">[]): Labels {
  const out = new Map<string, Label>();
  for (const f of files) {
    if (f.path !== "body.md" && !f.path.startsWith("body/")) continue;
    for (const [, label = "", field = "", number = "", after = ""] of f.text.matchAll(CAPTION)) {
      const own = out.get(label) ?? { field, numbers: [], after: new Set<string>() };
      own.numbers.push(number);
      own.after.add(after);
      out.set(label, own);
    }
  }
  return out;
}

const isNumber = (t: InlineToken): t is Extract<InlineToken, { t: "atom" }> => t.t === "atom" && captionNumber(t.token) !== null;

/** Whether they count 1, 2, 3 on, as a save goes on counting them. */
const counts = ({ numbers }: Label): boolean => numbers.every((x, k) => x === `${k + 1}`);

/** A line's tokens with the number of its caption as the field that shows what `numbered` makes of it; null where it starts with none. */
function fielded(line: readonly InlineToken[], labels: Labels, numbered: (typed: string) => string): InlineToken[] | null {
  const [first, ...rest] = line;
  if (first?.t !== "text") return null;
  const [all, label = "", space = "", number = "", after = ""] = TYPED.exec(first.text) ?? [];
  // "Figure 4 shows the pass" starts a sentence: a caption's number has the sign behind it that the others have.
  const own = labels.get(label);
  if (all === undefined || after === "" || own?.after.has(after) !== true) return null;
  const words = first.text.slice(label.length + space.length + number.length);
  const token = `⟦field ${own.field}: "${numbered(number)}"⟧`;
  return [{ ...first, text: `${label}${space}` }, { t: "atom", atom: "field", token }, { ...first, text: words }, ...rest];
}

/** Each caption's field on a line the file had, with the number it had there, whatever number is typed for it now. */
function restored(line: readonly InlineToken[], base: readonly InlineToken[], labels: Labels): readonly InlineToken[] {
  const of = (tokens: readonly InlineToken[]): string[] =>
    tokens.flatMap((t) => (isNumber(t) ? [t.token] : []));
  const [had, has] = [of(base), of(line)];
  const [only] = had;
  const label = base[0]?.t === "text" ? base[0].text.trim() : "";
  const own = labels.get(label);
  if (only === undefined || had.length > 1 || own === undefined || !counts(own)) return line;
  if (has.length === 0) return fielded(line, labels, () => captionNumber(only)?.shown ?? "") ?? line;
  return has.length > 1 || has[0] === only ? line : line.map((t) => (isNumber(t) ? { ...t, token: only } : t));
}

/** A body file's lines with each typed caption's number as its field's token; `base`: the file's lines before. */
export function typedCaptions(
  lines: readonly FolderLine[],
  base: readonly FolderLine[],
  labels: Labels,
): FolderLine[] {
  const had = new Map(base.flatMap((l) => (l.kind === "block" ? [[l.anchor, l.text] as const] : [])));
  return lines.map((l) => {
    if (l.kind !== "block" || l.marker !== null) return l;
    const was = l.anchor === "new" ? undefined : had.get(l.anchor);
    const text = was === undefined ? fielded(l.text, labels, (typed) => typed) : restored(l.text, was, labels);
    return text === null || text === l.text ? l : { ...l, text };
  });
}
