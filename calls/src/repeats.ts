// The repeating sections of a form in a Word file, a part that stands once for each thing it lists, as a table's row for
// each boat: what items each has and on which lines, and an edit that puts one more in, with its fields, or takes one out.
import { fieldsOf, folded, formSections, viewOf, type FormField, type FormSection, type SectionItem, type SectionShut } from "@agentic-office/service/core";
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { FIELD, calledOf, setField, SHUT, valueFor } from "./fields.ts";
import type { Laid, Layout } from "./layout.ts";
import type { Asks, Fault, Now } from "./things.ts";
import type { Repeat } from "./types.ts";

const [SECTION, ITEM] = ["rep:", "itm:"];

/** The lines that show an item: its rows', or that of the block which holds the whole section. */
const linesOf = ({ doc, lineAt }: Pick<Layout, "doc" | "lineAt">, s: FormSection, item: SectionItem): Laid[] => {
  const blocks = viewOf(doc).stories.find((x) => x.scope === s.scope)?.blocks ?? [];
  return [...new Set(item.blocks.flatMap((k) => { const b = blocks[k]; return b === undefined ? [] : (lineAt(b.scope, b.path) ?? []); }))];
};

/** The sections that lines show, with the items that no pending change takes out. */
export function repeatsOf(layout: Layout): Repeat[] {
  return formSections(layout.doc).flatMap((s) => {
    const items = s.items.flatMap((item) => {
      const lines = item.isStruck ? [] : linesOf(layout, s, item);
      return lines.length === 0 ? [] : [{ id: `${ITEM}${item.key}`, lines: lines.map((l) => l.line as string), fields: fieldsOf(layout.doc, s, item).map((f) => `${FIELD}${f.key}`) }];
    });
    return items.length === 0 ? [] : [{ id: `${SECTION}${s.key}`, name: s.title === "" ? s.tag : s.title, tag: s.tag, items, open: s.shut === null }];
  });
}

/** The lines of `after` that show a whole section which has more or fewer items than in `before`, with what it had and has. */
export function itemTurns(before: Layout, after: Layout, was: ReadonlyMap<Laid, Laid>): Map<Laid, string> {
  const out = new Map<Laid, string>();
  const old = new Map(formSections(before.doc).map((s) => [`${s.scope} ${s.key}`, s] as const));
  const live = (s: FormSection): number => s.items.filter((i) => !i.isStruck).length;
  for (const s of old.size === 0 ? [] : formSections(after.doc)) {
    const [had, first] = [old.get(`${s.scope} ${s.key}`), s.items[0]];
    if (had === undefined || first === undefined || first.hasRows || live(had) === live(s)) continue;
    const [line] = linesOf(after, s, first);
    if (line === undefined || !was.has(line)) continue;
    const name = s.title === "" ? s.tag : s.title;
    const said = `section${name === "" ? "" : ` "${name}"`}: ${live(had)} → ${live(s)} items`;
    out.set(line, [...(out.has(line) ? [out.get(line) ?? ""] : []), said].join(" · "));
  }
  return out;
}

const CLOSED: { readonly [K in SectionShut]: string } = {
  locked: "its maker locked it",
  tied: "it has an item for each entry of data that the file keeps elsewhere, and Word makes them anew from that as it opens the file",
  boxed: "it stands in a text box",
};
const no = (code: string, said: string): Fault => ({ code, said });

/** What an item holds that no copy of it can, or that no call takes out with it. */
function heldBy(reason: RefusalReason): string | undefined {
  if (reason.code === "would_drop_atom") return reason.atoms.join(", ");
  if (reason.code !== "opaque_target") return undefined;
  return reason.construct.startsWith("drawing") ? "a picture or a drawing that floats" : reason.construct === "textbox" ? "a text box" : "an object";
}

/** What an edit asks of an item; null for an edit that asks something else. */
export function itemAsked(e: Readonly<Record<string, unknown>>, edit: number, before: Layout): Asks | Fault | null {
  const verb = (["itemAfter", "removeItem"] as const).find((k) => typeof e[k] === "string");
  if (verb === undefined || !Object.keys(e).every((k) => k === verb || (k === "values" && verb === "itemAfter"))) return null;
  const id = String(e[verb]);
  const sections = formSections(before.doc);
  const s = sections.find((x) => x.items.some((i) => `${ITEM}${i.key}` === id && !i.isStruck));
  const item = s?.items.find((i) => `${ITEM}${i.key}` === id);
  const lines = s === undefined || item === undefined ? [] : linesOf(before, s, item);
  const [line] = lines;
  if (s === undefined || item === undefined || line === undefined) return no("item_unknown", `The file has no item ${id}: \`facts.repeats\` has each section with the ids of its items.`);
  const called = `The section ${s.title === "" && s.tag === "" ? `${SECTION}${s.key}` : `"${s.title === "" ? s.tag : s.title}" (${SECTION}${s.key})`}`;
  if (s.shut !== null) return no("section_shut", `${called} takes no new item here and loses none: ${CLOSED[s.shut]}.`);
  const nth = s.items.filter((i) => i.raw === item.raw && i.blocks[0] === item.blocks[0]).indexOf(item) + 1;
  const op = { op: "repeat_item", anchor: line.line, item: item.raw, ...(nth === 1 ? {} : { nth }) } as const;
  const why = (reason: RefusalReason): string | undefined => {
    const held = heldBy(reason);
    if (held === undefined) return undefined;
    return verb === "itemAfter"
      ? `The item ${id} holds ${held}, which a new one cannot take from it: name an item without that, or add this one in Word.`
      : `The item ${id} holds ${held}, which no call takes out: take it out in Word.`;
  };
  const shared = { line, of: { thing: id, within: `${SECTION}${s.key}` }, why };
  const stands = (now: Now): boolean => lines.every((l) => now.blockOf(l.line) !== undefined && !now.takenOut(l));
  if (verb === "removeItem") {
    if (s.items.filter((i) => !i.isStruck).length < 2) return no("last_item", `The item ${id} is the only one of its section, which keeps one: empty its fields, or take its lines out.`);
    return { ...shared, does: "drops", lines, ops: (now) => (stands(now) ? [op] : no("line_removed", `Another edit takes a line of the item ${id} out.`)) };
  }
  const values = e["values"] ?? {};
  if (typeof values !== "object" || values === null || Array.isArray(values)) return no("edit_unread", "`values` gives the fields of the new item what they hold, by their names: `{ Boat: \"Tern\", Berth: 4 }`.");
  const read = valuesFor(fieldsOf(before.doc, s, item), values as Readonly<Record<string, unknown>>, id);
  if ("code" in read) return read;
  const as = freshId(before.doc, edit);
  return {
    ...shared,
    does: "repeats",
    // New rows are lines of their own.
    lines: item.hasRows ? [] : lines,
    ops: (now) => (stands(now) ? [{ ...op, as }] : no("line_removed", `Another edit takes a line of the item ${id} out.`)),
    then: ({ doc, anchorAt }) => {
      const made = formSections(doc).flatMap((x) => x.items.flatMap((i) => (i.raw === String(as) ? [{ x, i }] : [])))[0];
      return made === undefined ? [] : fieldsOf(doc, made.x, made.i).flatMap((f) => (f.shut !== null ? [] : filled(doc, f, read.get(folded(nameOf(f))) ?? { value: f.kind === "tick" ? false : "" }, anchorAt)));
    },
  };
}

const nameOf = (f: FormField): string => (f.title === "" ? f.tag : f.title);
type Given = Exclude<ReturnType<typeof valueFor>, Fault>;

/** What each field of the new item takes, by its name less case, spaces and signs; or why one of the values cannot be. */
function valuesFor(fields: readonly FormField[], values: Readonly<Record<string, unknown>>, id: string): Map<string, Given> | Fault {
  const out = new Map<string, Given>();
  for (const [name, given] of Object.entries(values)) {
    const own = fields.filter((f) => [f.title, f.tag].some((x) => x !== "" && folded(x) === folded(name)));
    const names = [...new Set(fields.map(nameOf).filter((x) => x !== ""))];
    if (own.length === 0) return no("field_unknown", `The item ${id} has no field "${name}"${names.length === 0 ? ", and none of its fields has a name" : `: it has ${names.map((x) => `"${x}"`).join(", ")}`}.`);
    for (const f of own) {
      if (f.shut !== null) return no("field_shut", `${calledOf(f)} takes no value here: ${SHUT[f.shut]}.`);
      const read = valueFor(f, given);
      if ("code" in read) return { ...read, said: `${calledOf(f)} ${read.said}` };
      out.set(folded(nameOf(f)), read);
    }
  }
  return out;
}

/** The operation that gives a field of the new item what it holds; none where it holds that already. */
function filled(doc: OpenDocument, f: FormField, given: Given, anchorAt: (scope: Laid["scope"], path: Laid["path"]) => AnchorId | undefined): DocOp[] {
  if (f.value === given.value && f.stale === null) return [];
  // A list of an older form always holds one of its choices.
  if (given.value === "" && f.kind === "choice" && f.sites[0]?.is.k === "field") return [];
  return setField(doc, f, given, anchorAt);
}

/** A w:id that no control of the file has: the same for the same edit of the same file. */
function freshId(doc: OpenDocument, edit: number): number {
  const taken = new Set(viewOf(doc).wdoc.stories.flatMap(({ named: n }) => [...n.t.source.matchAll(/<(?:[\w.-]+:)?id\s[^>]*?val=["'](-?\d+)["']/gu)].map((m) => Number(m[1]))));
  let id = 500_000_001 + edit * 1000;
  while (taken.has(id)) id++;
  return id;
}
