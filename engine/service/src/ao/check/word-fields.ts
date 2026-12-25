// The fields of a story, each with its code and the words it shows, read from the markup, so that one the reader makes
// a link or keeps whole is among them.
import { attr, fieldName, otherForm, unendedFields, type Named } from "../../core/index.ts";
import { textContent, TOKEN } from "../../core/xml/index.ts";

export interface Field {
  /** Its name in capitals: "REF", "PAGE". */
  readonly name: string;
  /** Its code, its spaces as one. */
  readonly instr: string;
  readonly shows: string;
  /** What it shows holds no character, not even a space. */
  readonly bare: boolean;
  /** Token of its w:fldSimple, or of the run's w:fldChar that begins it. */
  readonly at: number;
  /** The name of the field it stands in, "" for none. */
  readonly within: string;
}

interface Open {
  readonly at: number;
  readonly within: string;
  instr: string;
  shows: string;
  result: boolean;
}

const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
const closed = (f: Open): Field => ({ name: fieldName(f.instr), instr: spaced(f.instr), shows: spaced(f.shows), bare: f.shows === "", at: f.at, within: f.within });

/** The words an element shows: what a pending change strikes is none of them. */
function shownIn(n: Named, at: number): string {
  let out = "";
  for (let i = at; i < (n.t.pair[at] ?? at); i++) if (n.name[i] === "w:t" && n.t.kind[i] === TOKEN.start) out += textContent(n.t, i);
  return out;
}

/** The story's fields, each once: a text box that holds its words again for older programs has its fields again there. */
export function fieldsIn(n: Named): Field[] {
  const out: Field[] = [];
  const stack: Open[] = [];
  const within = (): string => {
    const names = stack.map((f) => fieldName(f.instr));
    return names.includes("TOC") ? "TOC" : (names.at(-1) ?? "");
  };
  const mark = (i: number): void => {
    const type = attr(n, i, "w", "fldCharType");
    const top = stack.at(-1);
    if (type === "begin") stack.push({ at: i, within: within(), instr: "", shows: "", result: false });
    else if (top !== undefined && type === "separate") top.result = true;
    else if (top !== undefined && type === "end") out.push(closed(stack.pop() ?? top));
  };
  for (let i = 0; i < n.t.count; i++) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    if (otherForm(n, i)) {
      i = n.t.pair[i] ?? i;
      continue;
    }
    const name = n.name[i];
    const top = stack.at(-1);
    if (name === "w:fldChar") mark(i);
    else if (name === "w:fldSimple") {
      const f = { at: i, within: within(), instr: attr(n, i, "w", "instr") ?? "", shows: shownIn(n, i), result: true };
      out.push(closed(f));
    } else if (top !== undefined && name === "w:instrText" && !top.result) top.instr += textContent(n.t, i);
    else if (name === "w:t") for (const f of stack) if (f.result) f.shows += textContent(n.t, i);
  }
  return out.toSorted((a, b) => a.at - b.at);
}

/** The fields that begin and never end, each with its code. */
export const unendedIn = (n: Named): Field[] =>
  unendedFields(n).map((at) => {
    const f: Open = { at, within: "", instr: "", shows: "", result: false };
    for (let i = at + 1; i < n.t.count && n.name[i] !== "w:fldChar"; i++) if (n.name[i] === "w:instrText" && n.t.kind[i] === TOKEN.start) f.instr += textContent(n.t, i);
    return closed(f);
  });

/** The bookmark a field's code names, or null. */
export const bookmarkOf = (f: Field): string | null => {
  const word = f.instr.split(" ")[1];
  return word === undefined || word.startsWith("\\") ? null : word.replace(/^"|"$/gu, "");
};
