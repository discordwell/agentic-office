// The typed edits of a new list of contents and a new caption read: where it goes, and its words in the folder's notation.
import type { RefusalReason } from "@agentic-office/contracts";
import type { DocOp, FormatRuns, NewBlock, NewContents, SetLink } from "@agentic-office/types";
import { betweenRows, endsTable } from "../edits.ts";
import type { Laid, Layout } from "../layout.ts";
import { sentence } from "../said.ts";
import { typedIn } from "./typed.ts";
import { no, only, record, UNHELD, type Given, type Read } from "./unread.ts";

/** One line's words with their marks, and what puts links on them once they are written. */
interface Words {
  readonly block: Pick<NewBlock, "text" | "marks">;
  readonly after: readonly (SetLink | FormatRuns)[];
}
interface Placed {
  readonly edit: number;
  readonly where: "before" | "after";
  readonly line: Laid;
}
export type AskedList =
  | (Placed & { readonly k: "contents"; readonly of: NewContents; readonly title: Words })
  | (Placed & { readonly k: "caption"; readonly words: Words; readonly label: string | undefined });

const CONTENTS =
  "An edit of a list of contents is { after or before: line, contents: { levels?, title? } } for the headings from level 1 to `levels`, 1 to 9, or { after or before: line, contents: { of, title? } } for the captions with the label `of`.";
const CAPTION = 'An edit of a caption is { after or before: line, caption: words, label? }, its label a word such as "Figure" or "Table".';
/** A label is words that a field's code can name. */
const LABEL = /^[^"\\⟦⟧\s]+(?: [^"\\⟦⟧\s]+)*$/u;

function wordsIn(text: string, what: string, links: boolean, layout: Layout): Read<Words> {
  if (UNHELD.test(text)) return no("text_unread", `\`${what}\` holds a character that no Word file can.`);
  const typed = typedIn(text, layout);
  if (!typed.ok) return no(typed.code, sentence(typed.said));
  const [first, ...more] = typed.blocks;
  const { text: shown = "", marks } = first ?? {};
  // A link comes with the look of one, the only look a line of these words takes.
  const after = typed.formats.flatMap((op) => (op.op === "set_link" || (op.op === "format_runs" && op.link !== undefined) ? [op] : []));
  return more.length === 0 && after.length === typed.formats.length && (links || after.length === 0)
    ? { ok: true, value: { block: { text: shown, ...(marks === undefined ? {} : { marks }) }, after } }
    : no("not_words", `\`${what}\` is one line of words with their marks${links ? " and links" : ""}, and no look before them.`);
}

function placeIn(edit: number, e: Given, { lines }: Layout, code: string, what: string): Read<Placed> {
  const where = e["after"] === undefined ? "before" : "after";
  const line = lines.find((l) => l.line === e[where]);
  if (line === undefined) return no("line_unknown", `The file has no line ${String(e[where])}.`);
  const row = line.kind === "row";
  if (line.scope !== "body" || (line.path.length !== 1 && !(row && line.path.length === 2) && line.kind !== "section_mark" && line.kind !== "opaque"))
    return no(code, `The line ${line.line} is ${line.scope === "body" ? "inside a table" : "not in the body"}, where no ${what} can stand: name a paragraph, a heading or a table's own line of the body.`);
  if (row && (where === "before" || !endsTable(lines, line))) return no("between_rows", betweenRows(line));
  return { ok: true, value: { edit, where, line } };
}

export function listAsked(edit: number, e: Given, layout: Layout): Read<AskedList> {
  const [key, form] = e["contents"] === undefined ? (["caption", CAPTION] as const) : (["contents", CONTENTS] as const);
  const sided = (typeof e["after"] === "string") !== (typeof e["before"] === "string");
  if (!sided || !only(e, key === "caption" ? ["after", "before", "caption", "label"] : ["after", "before", "contents"])) return no("edit_unread", form);
  if (key === "contents") {
    const asked = record(e["contents"]);
    const { levels, of, title = "" } = asked ?? {};
    const ranged = levels === undefined || (typeof levels === "number" && Number.isInteger(levels) && levels >= 1 && levels <= 9);
    const named = of === undefined || (typeof of === "string" && LABEL.test(of) && levels === undefined);
    if (asked === null || !only(asked, ["levels", "of", "title"]) || !ranged || !named || typeof title !== "string") return no("edit_unread", form);
    const place = placeIn(edit, e, layout, "no_contents_here", "list of contents");
    if (!place.ok) return place;
    const words = wordsIn(title, "title", false, layout);
    if (!words.ok) return words;
    return { ok: true, value: { ...place.value, k: "contents", of: of === undefined ? { levels: levels ?? 3 } : { captions: of }, title: words.value } };
  }
  const { caption, label } = e;
  if (typeof caption === "string" && caption !== "" && caption.trim() === "") return no("text_empty", 'The caption holds spaces alone: give it words, or "" for its label and number alone.');
  if (typeof caption !== "string" || (label !== undefined && !(typeof label === "string" && LABEL.test(label)))) return no("edit_unread", form);
  const place = placeIn(edit, e, layout, "no_caption_here", "caption");
  if (!place.ok) return place;
  const words = wordsIn(caption, "caption", true, layout);
  return words.ok ? { ok: true, value: { ...place.value, k: "caption", words: words.value, label } } : words;
}

/** The operation that writes it at a place of the draft. */
export function listOp(a: AskedList, place: Pick<Extract<DocOp, { op: "insert_blocks" }>, "where" | "anchor">): DocOp {
  const { block } = a.k === "contents" ? a.title : a.words;
  const made = a.k === "contents" ? { contents: a.of } : { caption: a.label === undefined ? {} : { label: a.label } };
  return { op: "insert_blocks", ...place, blocks: [{ ...block, ...made }] };
}

/** Why the engine makes no such list or caption, and what would work. */
export function listRefused(r: Extract<RefusalReason, { code: "contents_refused" }>, op: DocOp, { lines }: Layout): { readonly code: string; readonly said: string } {
  const asked = op.op === "insert_blocks" ? op.blocks[0]?.contents : undefined;
  const of = asked !== undefined && "captions" in asked ? asked.captions : null;
  switch (r.why) {
    case "place": {
      const [code, what] = asked === undefined ? ["no_caption_here", "caption"] : ["no_contents_here", "list of contents"];
      return { code, said: `The place is inside a list or another field that runs over several lines, where no ${what} can stand: name a line outside it.` };
    }
    case "no_heading": {
      const levels = asked !== undefined && "levels" in asked ? asked.levels : 9;
      const said = `The file has no heading of level ${levels === 1 ? "1" : `1 to ${levels}`} to list: make a line one with "# " before its words, "## " for level 2, by { line, text } in this call or before it.`;
      return { code: "no_heading", said };
    }
    case "no_caption": {
      const has = r.labels.length === 0 ? "" : ` Its captions have ${r.labels.map((l) => `"${l}"`).join(", ")}.`;
      return { code: "no_caption", said: `The file has no caption with the label "${of}" to list.${has} A new one is { after: line, caption: words, label: "${of}" }, in this call or before it.` };
    }
    case "listed": {
      const list = `a list of ${of === null ? "contents" : `captions with the label "${of}"`}`;
      if (!lines.some((l) => l.line === r.list)) return { code: "contents_exist", said: `Another edit of this call makes ${list} already.` };
      const at = `The file has ${list} already, at the line ${r.list}`;
      if (r.left === null) return { code: "contents_exist", said: `${at}: \`onlyAsked: false\` brings it up to date with the edits of a call, and so does F9 in Word.` };
      const [first, last] = [r.lines[0], r.lines.at(-1)];
      const out = first === last ? `{ remove: "${first}" }` : `{ remove } of each of its ${r.lines.length} lines, from ${first} to ${last},`;
      const anew = first === undefined ? "" : `, and ${out} beside this edit puts a new one in its place`;
      return { code: "contents_exist", said: `${at}, which ao does not bring up to date: ${r.left}. F9 in Word does${anew}.` };
    }
  }
}
