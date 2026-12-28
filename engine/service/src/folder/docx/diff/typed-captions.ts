// A caption whose number is typed as words, "Figure 4: The pass" on a new line where the document's captions of
// figures number themselves: its number is a field like theirs, so it counts with them, a reference can follow it and
// the list of figures has it. "Figure 2-4: The pass" is two fields where theirs are, the chapter's number and its own.
// On a line that had such fields, another number typed for them is left to the save, which counts every caption on
// (core/ops/captions.ts). So both are read with the fields' tokens there, before the diff.
import type { InlineToken } from "@agentic-office/contracts";
import { CAPTION_NUMBERS, captionNumber, CHAPTER_NUMBERS } from "@agentic-office/contracts/marks";
import type { FolderFile, FolderLine } from "@agentic-office/contracts/folder";
import { keptWith } from "../../../core/kept.ts";

/** A caption in a folder's text: its label, its chapter's number with the sign behind it, its own number and what stands behind that. */
const CAPTION = new RegExp(
  `(?<=[}\\]|*] ?)(\\p{L}[\\p{L}\\p{M}.]*)[ \\u00a0](?:${CHAPTER_NUMBERS.source}([-–—.:]))?${CAPTION_NUMBERS.source}([:.)–—-]?)`,
  "gu",
);
const TYPED =
  /^(?<label>\p{L}[\p{L}\p{M}.]*)(?<space>[ \u00a0])(?:(?<chapter>(?:\d+|\p{Lu})(?:\.\d+)*)(?<sign>[-–—.:]))?(?<number>\d{1,4})(?<after>[:.)–—-]?)(?=\s|$)/u;

/** The numbers of a caption: its chapter's, "" for a caption with none, and its own. */
interface Numbers {
  readonly chapter: string;
  readonly number: string;
}

/** How the document's captions of one label are written. */
interface Label {
  /** Their field as its token names it: "SEQ", or its whole code. */
  readonly field: string;
  /** Their chapter's field, "" for none, and the sign between the two numbers. */
  readonly chapter: string;
  readonly sign: string;
  readonly numbers: Numbers[];
  readonly after: Set<string>;
}

export type Labels = ReadonlyMap<string, Label>;

const shownBy = keptWith<readonly (readonly string[])[]>();
/** The labels of a document's captions that number themselves, from its body's text. */
export function captionLabels(files: readonly Pick<FolderFile, "path" | "text">[]): Labels {
  const out = new Map<string, Label>();
  for (const f of files) {
    if (f.path !== "body.md" && !f.path.startsWith("body/")) continue;
    for (const [, label = "", chapter = "", of = "", sign = "", field = "", number = "", after = ""] of shownBy(f, [], () => [...f.text.matchAll(CAPTION)].map((m) => [...m]))) {
      const own = out.get(label) ?? { field, chapter, sign, numbers: [], after: new Set<string>() };
      own.numbers.push({ chapter: of, number });
      own.after.add(after);
      out.set(label, own);
    }
  }
  return out;
}

const isNumber = (t: InlineToken): t is Extract<InlineToken, { t: "atom" }> => t.t === "atom" && captionNumber(t.token) !== null;

/** Whether they count 1, 2, 3 on, anew in each chapter, as a save goes on counting them. */
const counts = ({ numbers }: Label): boolean =>
  numbers.every(({ chapter, number }, k) => {
    const last = numbers[k - 1];
    return number === `${last?.chapter === chapter ? Number(last.number) + 1 : 1}`;
  });

/** A line's tokens with the numbers of its caption as the fields that show `had`, else what is typed; null where it starts with none. */
function fielded(line: readonly InlineToken[], labels: Labels, had?: readonly string[]): InlineToken[] | null {
  const [first, ...rest] = line;
  if (first?.t !== "text" || first.signs === true) return null;
  const [all = "", ...parts] = TYPED.exec(first.text) ?? [];
  const [label = "", space = "", chapter = "", sign = "", number = "", after = ""] = parts;
  // "Figure 4 shows the pass" starts a sentence: a caption's number has the sign behind it that the others have.
  const own = labels.get(label);
  if (after === "" || own?.after.has(after) !== true || own.sign !== sign) return null;
  const field = (code: string, shown: string): InlineToken => ({ t: "atom", atom: "field", token: `⟦field ${code}: "${shown}"⟧` });
  const [typed, last] = [had ?? [chapter, number], first.text.slice(all.length - after.length)];
  const before = sign === "" ? [] : [field(own.chapter, typed[0] ?? ""), { ...first, text: sign }];
  return [{ ...first, text: `${label}${space}` }, ...before, field(own.field, typed.at(-1) ?? ""), { ...first, text: last }, ...rest];
}

/** Each caption's fields on a line the file had, with the numbers it had there, whatever numbers are typed for them now. */
function restored(line: readonly InlineToken[], base: readonly InlineToken[], labels: Labels): readonly InlineToken[] {
  const of = (tokens: readonly InlineToken[]): string[] => tokens.flatMap((t) => (isNumber(t) ? [t.token] : []));
  const [had, has] = [of(base), of(line)];
  const own = labels.get(base[0]?.t === "text" ? base[0].text.trim() : "");
  if (own === undefined || had.length !== (own.sign === "" ? 1 : 2) || !counts(own)) return line;
  if (has.length === 0) return fielded(line, labels, had.map((t) => captionNumber(t)?.shown ?? "")) ?? line;
  if (has.length !== had.length || has.every((t, k) => t === had[k])) return line;
  let k = 0;
  return line.map((t) => (isNumber(t) ? { ...t, token: had[k++] ?? t.token } : t));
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
    const text = was === undefined ? fielded(l.text, labels) : restored(l.text, was, labels);
    return text === null || text === l.text ? l : { ...l, text };
  });
}
