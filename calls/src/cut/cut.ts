// cut: some lines of a Word file as a small one, whole, with where each of them stands in the long one.
import { askedAt, cutSteps, DEFAULT_LIMITS, thinSteps, type Asked, type CutOutcome, type Standing } from "@agentic-office/service/core";
import { inTurns } from "@agentic-office/contracts/turns";
import { called, notBytes } from "../called.ts";
import { openedFile, type WordFile } from "../file.ts";
import { hashOf, isOpen } from "../open.ts";
import { linesOf } from "../session.ts";
import { struckSteps } from "../struck.ts";
import type { CutOptions, Cut, LineAt, Note, Places, Refusal, Refused } from "../types.ts";

/** Where a small file stands in the one with this hash, as plain data. */
export const placesOf = (of: string, { blocks, lists, sections, renamed, beside, ends = [] }: Standing): Places => ({
  of,
  blocks: blocks.map(({ part, at, cutAt, count, gone, shown }) => ({ partName: part, at, cutAt, count, ...(gone === undefined ? {} : { gone }), ...(shown === true ? { shown } : {}) })),
  lists: lists.map((l) => ({ list: l.numId, of: l.from })),
  sections,
  ...(renamed.length === 0 ? {} : { renamed }),
  beside: beside.map(({ part, at, para, words }) => ({ partName: part, at, para, words })),
  ...(ends.length === 0 ? {} : { ends }),
});

type Named = { readonly asked: readonly Asked[] } | { readonly refused: readonly Refusal[] };

/** The elements that lines show, asked for by their names or by where they stand. */
async function askedOf(file: WordFile, lines: readonly unknown[]): Promise<Named> {
  // A name is one that the file as a folder gives its lines, which has to be made for it.
  const layout = lines.some((l) => typeof l === "string") ? await linesOf(file) : null;
  const byName = layout === null ? null : new Map(layout.lines.map((l) => [l.line as string, l] as const));
  // One that waits to go has a name too, which `read` gives with `struck`.
  const struck = layout === null || lines.every((l) => typeof l !== "string" || byName?.has(l) === true) ? null : new Map(((await inTurns(struckSteps(layout)))?.lines ?? []).map((s) => [s.name, { scope: s.line.scope, el: s.el, ...(s.item === undefined ? {} : { item: s.item }) }] as const));
  const refused: Refusal[] = [];
  const asked = lines.flatMap((line, edit): readonly Asked[] => {
    const refuse = (code: string, said: string): [] => {
      refused.push({ edit, code, said });
      return [];
    };
    if (typeof line === "string") {
      const l = byName?.get(line) ?? struck?.get(line);
      return l === undefined ? refuse("line_unknown", `The file has no line ${line}.`) : [l];
    }
    if (!isLineAt(line)) return refuse("line_unread", "A line is its name, as `read` gives it, or { partName, para } or { partName, at }: Word's id of its paragraph, or the paragraph's number in the part, from 0.");
    const where = "at" in line ? `paragraph ${line.at}` : `paragraph with the id ${line.para}`;
    const there = askedAt(file.doc, { ...line, part: line.partName });
    if (there === null) return refuse("line_unknown", `The file has no part ${line.partName ?? ""} with lines: \`partName\` is as "/word/document.xml".`);
    if (there.length === 0) return refuse("line_unknown", `${line.partName ?? "The body"} has no ${where}.`);
    return there.length > 1 ? refuse("para_twice", `${line.partName ?? "The body"} has more than one ${where}: name the one by its number, \`at\`.`) : there;
  });
  return refused.length > 0 ? { refused } : { asked };
}

function isLineAt(x: unknown): x is LineAt {
  if (typeof x !== "object" || x === null) return false;
  const { partName, para, at } = x as Readonly<Record<string, unknown>>;
  if (partName !== undefined && typeof partName !== "string") return false;
  return para === undefined ? Number.isInteger(at) && (at as number) >= 0 : typeof para === "string" && at === undefined;
}

/**
 * A small, whole .docx of these lines, by the names `read` gives them or by where they stand: they look and read as in the
 * long file, and keep their numbers, notes, comments, tracked changes, pictures and paper. A row comes with its whole table,
 * and a note with the lines its mark is on. A line that waits to go is asked for by the name that `read` gives it with
 * `struck`, and comes struck.
 */
export async function cut(file: Uint8Array, lines: readonly (string | LineAt)[], options: CutOptions = {}): Promise<Cut | Refused> {
  const { styles = [], beside = false } = (options as CutOptions | null) ?? {};
  return notBytes({ file }) ?? called("cut", options, [file, lines, { styles, beside }], cutLines);
}

async function cutLines(file: Uint8Array, lines: readonly (string | LineAt)[], along: Required<Pick<CutOptions, "styles" | "beside">>): Promise<Cut | Refused> {
  const refuse = (refused: Refusal): Refused => ({ ok: false, refused: [refused] });
  if (!Array.isArray(lines) || lines.length === 0) return refuse({ edit: null, code: "lines_missing", said: "`lines` is a list of lines, one or more: their names, as `read` gives them, or { partName, para } or { partName, at }." });
  // A few lines of a file that nobody has opened are cut without opening it.
  const thin = isOpen(file) || !lines.every(isLineAt) ? null : await inTurns(thinSteps(file, DEFAULT_LIMITS, lines.map((l) => ({ ...l, part: l.partName })), along));
  if (thin?.ok === true) return cutOf(hashOf(file), thin);
  const opened = await openedFile(file);
  if (!opened.ok) return refuse(opened.refused);
  const { open, doc } = opened.file;
  const named = await askedOf(opened.file, lines);
  if ("refused" in named) return { ok: false, refused: named.refused };
  const made = await inTurns(cutSteps(doc, named.asked, along));
  if (!made.ok) return refuse({ edit: null, code: "check_failed", said: `The lines do not make a file that opens: ${made.refusal.detail}. That is a fault of ao and not of the lines.` });
  return cutOf(open.hash, made);
}

/** The answer for a cut made of the file with this hash. */
function cutOf(hash: string, made: Extract<CutOutcome, { ok: true }>): Cut | Refused {
  const { bytes, places, lists, sections, beside, notesApart, unknown } = made;
  // Markup can hold paragraphs where no program shows a line, as in a second body.
  if (places.length === 0) return { ok: false, refused: [{ edit: null, code: "line_unknown", said: "What stands there is no line of the file: `read` gives the lines it has, each with where it stands." }] };
  const notes: Note[] = notesApart ? [{ code: "note_numbers", line: null, said: "Notes stand between two that the cut has, so those after the first of them have other numbers in it." }] : [];
  for (const name of unknown) notes.push({ code: "style_unknown", line: null, said: `The file has no style "${name}", so the cut has none.` });
  return {
    ok: true,
    format: "word",
    file: bytes,
    places: placesOf(hash, { blocks: places, lists, sections, renamed: [], beside }),
    notes,
  };
}
