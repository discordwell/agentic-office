// How a new note looks beside the file's own of its kind, which may have a style of their own, look words set by hand
// or a tab after the mark: it takes what most of them have. Words in bold, italic or another colour are what one note
// says, not how notes look.
import { attr, child, children, type Named, type NotePartKind } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";

/** Each part as the markup of the notes part has it, "" for none. */
export interface OwnLook {
  /** What stands in the paragraphs' w:pPr. */
  readonly paragraph: string;
  /** The w:rPr of the mark's run, and of the words'. */
  readonly mark: string;
  readonly words: string;
  /** What stands between the mark and the words, in match notation. */
  readonly gap: "" | " " | "⇥";
}

/** What of a paragraph's properties is a place or a change of its own. */
const OWN = new Set(["w:rPr", "w:sectPr", "w:pPrChange", "w:framePr"]);
const FACE = new Set(["w:rStyle", "w:rFonts", "w:sz", "w:szCs"]);

const raw = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};
const kidsOf = (n: Named, el: number, takes: (name: string) => boolean): string =>
  el < 0 ? "" : children(n, el).filter((c) => takes(n.name[c] ?? "")).map((c) => raw(n, c)).join("");
/** The w:rPr of run `r` with the kinds it takes, in the prefix that the part has for it. */
function face(n: Named, r: number, takes: (name: string) => boolean): string {
  const pr = child(n, r, "w:rPr");
  const kids = kidsOf(n, pr, takes);
  if (kids === "") return "";
  const tag = raw(n, pr).match(/^<([^\s/>]+)/u)?.[1] ?? "w:rPr";
  return `<${tag}>${kids}</${tag}>`;
}

function lookOf(n: Named, note: number, k: NotePartKind): OwnLook | null {
  const p = child(n, note, "w:p");
  const end = p < 0 ? -1 : (n.t.pair[p] ?? p);
  let mark = "";
  let run = -1;
  let gap: OwnLook["gap"] | null = null;
  for (let i = p + 1, r = -1; i < end; i++) {
    const name = n.name[i];
    if (name === "w:r") r = i;
    else if (name === `w:${k.mark}`) [run, mark] = [r, face(n, r, (x) => !/^w:(?:ins|del|rPrChange)$/u.test(x))];
    else if (run < 0) continue;
    else if (name === "w:tab" && n.name[n.t.parent[i] ?? -1] === "w:r") gap ??= "⇥";
    else if (name === "w:t") {
      const words = n.t.source.slice(elementRange(n.t, i).from, elementRange(n.t, i).to).replace(/<[^>]*>/gu, "");
      gap ??= /^\s/u.test(words) ? " " : "";
      if (words.trim() === "") continue;
      return { paragraph: kidsOf(n, child(n, p, "w:pPr"), (x) => !OWN.has(x)), mark, gap, words: r === run ? "" : face(n, r, (x) => FACE.has(x)) };
    }
  }
  return null;
}

/** The look most notes of a part have, the first of those as frequent; null where none has its mark and words. */
export function lookOfNotes(n: Named, k: NotePartKind): OwnLook | null {
  const looks = children(n, n.t.root).flatMap((c) =>
    n.name[c] === `w:${k.note}` && (attr(n, c, "w", "type") ?? "normal") === "normal" ? (lookOf(n, c, k) ?? []) : [],
  );
  const alike = [...Map.groupBy(looks, (l) => JSON.stringify(l)).values()];
  return alike.reduce<readonly OwnLook[]>((most, x) => (x.length > most.length ? x : most), [])[0] ?? null;
}
