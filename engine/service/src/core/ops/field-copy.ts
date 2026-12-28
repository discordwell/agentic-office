// A copy of a field its part already holds, written where new text names that field by its token, as a copy and
// paste in Word copies a field: its code and its last result, each run as the field has it. Only a field of plain runs
// in one paragraph is copied: one over paragraphs, with a pending change, or one whose runs hold more than text, as a
// picture or a note, has parts a second copy would break. An older form field's copy keeps its data but its name, which
// a bookmark of the one it is copied from has.
import { apart, isEquation, TOKENS } from "@agentic-office/contracts/marks";
import type { Definition } from "../styles/define.ts";
import { keptByRun, keptWith } from "../kept.ts";
import { present } from "../projection/present.ts";
import { captionCopy } from "./caption-copy.ts";
import { LEFT_OUT, newEquation } from "./equation-copy.ts";
import { datesProblem, dateUseAt, formMaker, type FormSpot, type NewForm } from "./form-copy.ts";
import { holdsPageFields, newPageField, pageFieldOf } from "./page-fields.ts";
import { found, refuse, type Context, type Found, type Target } from "./targets.ts";
import {
  allPieces,
  child,
  children,
  fieldName,
  type Named,
  type Piece,
  type Story,
  type WBlock,
  type WDoc,
} from "../wml/index.ts";
import { elementRange, spliceXml } from "../xml/index.ts";

/** What a run of a copied field may hold. */
const RUN_PARTS: ReadonlySet<string> = new Set([
  "w:rPr",
  "w:t",
  "w:tab",
  "w:br",
  "w:cr",
  "w:fldChar",
  "w:instrText",
  "w:noBreakHyphen",
  "w:softHyphen",
  "w:lastRenderedPageBreak",
  "w:sym",
]);

export type Field = Extract<Piece, { k: "field" }>;

/** A run a copy may repeat: its parts are text and field marks, a marker holding at most a form field's data. */
const plainRun = (n: Named, r: number): boolean =>
  n.name[r] === "w:r" &&
  children(n, r).every(
    (c) =>
      RUN_PARTS.has(n.name[c] ?? "") &&
      (n.name[c] !== "w:fldChar" || children(n, c).every((d) => n.name[d] === "w:ffData")),
  );
/** A form field's name in its data, as the copy's markup holds it. */
const NAMED = /(<((?:[\w.-]+:)?)name\s+\2val=)(["'])[^"']*\3/gu;

/** The markup of a copy of field f, or null when it cannot be copied. */
export function copyOf(n: Named, f: Field): string | null {
  if (f.revs.length > 0 || f.end < 0) return null;
  const source = (el: number): string => {
    const r = elementRange(n.t, el);
    return n.t.source.slice(r.from, r.to);
  };
  if (f.construct === "field.simple")
    return children(n, f.at).every((c) => plainRun(n, c)) ? source(f.at) : null;
  const parent = n.t.parent[f.at] ?? -1;
  if (parent < 0 || n.t.parent[f.end] !== parent) return null;
  const span = children(n, parent).filter((c) => c >= f.at && c <= f.end);
  if (!span.every((c) => plainRun(n, c) || LEFT_OUT.has(n.name[c] ?? ""))) return null;
  const xml = span.flatMap((c) => (LEFT_OUT.has(n.name[c] ?? "") ? [] : [source(c)])).join("");
  return f.form === undefined && f.box === undefined ? xml : xml.replaceAll(NAMED, "$1$3$3");
}

type Control = Extract<Piece, { k: "control" }>;

/** The field that stands alone in a control, as Word puts a source of its References in one. */
const fieldAlone = (c: Control): Field | null => {
  const [only, ...more] = c.children;
  return only?.k === "field" && more.length === 0 ? only : null;
};

/** The markup of a copy of a control that holds a field alone: Word gives it an id of its own. Null where none is made. */
function controlCopy(n: Named, c: Control): string | null {
  const field = fieldAlone(c);
  const inner = c.revs.length > 0 || field === null ? null : copyOf(n, field);
  const content = child(n, c.at, "w:sdtContent");
  const held = content < 0 ? [] : children(n, content);
  const [first, last] = [held[0], held.at(-1)];
  if (inner === null || first === undefined || last === undefined) return null;
  const id = child(n, child(n, c.at, "w:sdtPr"), "w:id");
  const { from, to } = elementRange(n.t, c.at);
  return spliceXml(n.t.source.slice(from, to), [
    ...(id < 0 ? [] : [{ ...elementRange(n.t, id), text: "" }]),
    { from: elementRange(n.t, first).from, to: elementRange(n.t, last).to, text: inner },
  ].map((x) => ({ ...x, from: x.from - from, to: x.to - from })));
}

const LEADS: ReadonlySet<string> = new Set(["REF", "PAGEREF", "NOTEREF"]);
/** The bookmark a cross-reference leads to; null for any other field. */
const ledTo = (f: Field): string | null =>
  LEADS.has(fieldName(f.instr)) ? (f.instr.trim().split(/\s+/u)[1] ?? "").replaceAll('"', "") : null;

/**
 * Each token a field of the story shows, or a control that holds a field alone, with the markup of a copy of the first
 * such one that can be copied: none for one that references to two places show, as a copy of the wrong one would lead
 * there.
 */
export const fieldCopies = (story: Story, wdoc: WDoc): ReadonlyMap<string, string> => copiesBy(story, [wdoc], () => copiesIn(story, wdoc));
const copiesBy = keptWith<ReadonlyMap<string, string>>();

/** A field, or a control that holds a field alone: its token, the bookmark it leads to, and the markup of its copy. */
interface Shown {
  readonly token: string;
  readonly to: string | null;
  readonly xml: string | null;
}
const shownByRun = keptByRun<readonly Shown[]>();

const shownIn = (blocks: readonly WBlock[], n: Named, wdoc: WDoc): Shown[] =>
  [...allPieces(blocks)].flatMap((p) => {
    const field = p.k === "field" ? p : p.k === "control" ? fieldAlone(p) : null;
    if (field === null) return [];
    const xml = p.k === "control" ? controlCopy(n, p) : copyOf(n, field);
    return [{ token: present([p], wdoc).text, to: ledTo(field), xml: xml === null ? null : apart(xml) }];
  });

function copiesIn(story: Story, wdoc: WDoc): ReadonlyMap<string, string> {
  const copies = new Map<string, string>();
  const led = new Map<string, string | null>();
  const several = new Set<string>();
  const notes = [...wdoc.noteNumbers].join();
  for (const { token, to, xml } of [...shownByRun(story.blocks, [], [notes], (from, end) => shownIn(story.blocks.slice(from, end), story.named, wdoc))].flat()) {
    if (led.has(token) && led.get(token) !== to) several.add(token);
    led.set(token, to);
    if (xml !== null && !copies.has(token)) copies.set(token, xml);
  }
  for (const token of several) copies.delete(token);
  return copies;
}

/** A token's markup: a copy's, as it stands, or a new field's, whose runs are written as `write` writes words. */
export type FieldCopy = string | ((write: (words: string) => string) => string) | NewForm;

/** The styles the new fields of `copies` take and the file lacks. */
export const definesOf = (copies: ReadonlyMap<string, FieldCopy> | undefined): readonly Definition[] =>
  [...(copies?.values() ?? [])].flatMap((c) => (typeof c === "object" ? c.defines : []));

/**
 * The markup `tokens` make in the target's part: a copy of the field each ⟦field …⟧ names, a new page field in a header or
 * footer (page-fields.ts), a new equation for each ⟦equation …⟧ where `spot` writes it (equation-copy.ts), a new form
 * field for each token that types one (form-copy.ts). A token that makes none is refused, and so is a new date's that
 * its format shows in other words, which `path` holds.
 */
export function copiesOf(
  c: Context,
  t: Target,
  tokens: readonly string[] | undefined,
  spot: FormSpot,
  path: string,
): Found<ReadonlyMap<string, FieldCopy>> {
  if (tokens === undefined || tokens.length === 0) return found(new Map());
  const { wdoc } = c;
  const story = wdoc.stories.find((s) => s.part === t.story.story.part);
  const all = story === undefined ? new Map<string, string>() : fieldCopies(story, wdoc);
  const paged = story !== undefined && holdsPageFields(story.scope);
  const copies = new Map<string, FieldCopy>();
  const formOf = story === undefined ? () => null : formMaker(c, story, spot);
  for (const token of tokens) {
    const page = paged ? pageFieldOf(token) : null;
    const xml =
      page !== null
        ? newPageField(page.name, page.result)
        : story !== undefined && isEquation(token)
          ? (newEquation(story, token, spot) ?? undefined)
          : ((story === undefined ? null : captionCopy(story, token, spot.texts)) ?? all.get(token));
    const control = typeof xml === "string" && token.startsWith("⟦control ");
    const made = control ? { xml: () => xml, defines: [] } : (xml ?? formOf(token));
    if (made !== null) copies.set(token, made);
  }
  const missing = [...new Set(tokens)].filter((x) => !copies.has(x));
  if (missing.length > 0)
    return refuse({ code: "would_drop_atom", anchor: t.anchor, atoms: missing, how: "added" });
  const date = story === undefined ? null : datesProblem(tokens, () => dateUseAt(c, story, spot), path);
  return date === null ? found(copies) : refuse(date);
}

/** `text` written by `write`, each copy's token in it replaced by the copy's markup; a new control's `inserted`. */
export function withCopies(
  text: string,
  copies: ReadonlyMap<string, FieldCopy> | undefined,
  write: (words: string) => string,
  inserted: (control: string) => string,
): string {
  if (copies === undefined || copies.size === 0) return write(text);
  let out = "";
  let at = 0;
  for (const m of text.matchAll(TOKENS)) {
    const copy = copies.get(m[0]);
    if (copy === undefined) continue;
    const xml =
      typeof copy === "string" ? copy : typeof copy === "object" ? inserted(copy.xml(write)) : copy(write);
    const words = text.slice(at, m.index);
    out += `${words === "" ? "" : write(words)}${xml}`;
    at = m.index + m[0].length;
  }
  const rest = text.slice(at);
  return `${out}${rest === "" ? "" : write(rest)}`;
}
