// The repeating sections of a form (w15:repeatingSection, [MS-DOCX] 2.5.4.6): a part of the text that stands once for
// each thing it lists, as a table's row for each boat. Each with its items in order and the blocks whose lines show them.
import type { OpenDocument } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import { attr, child, children, controlProps, placesOf, wVal, type Named } from "../wml/index.ts";
import { formFields, type FormField } from "./find.ts";

/** Why a section takes no item and loses none: its owner locked it, its items are those of data in the file, or it is in a text box. */
export type SectionShut = "locked" | "tied" | "boxed";

export interface SectionItem {
  /** Its own name in the file, with its number after "~" where the file gives that to several. */
  readonly key: string;
  /** Its w:id; "" for none. */
  readonly raw: string;
  /** Its w:sdt. */
  readonly at: number;
  /** The blocks whose lines show it, by their index among its story's: its rows, or the one that holds the section whole. */
  readonly blocks: readonly number[];
  readonly hasRows: boolean;
  /** A pending change takes all of it out. */
  readonly isStruck: boolean;
}
export interface FormSection {
  readonly key: string;
  readonly title: string;
  readonly tag: string;
  readonly scope: StoryScope;
  readonly n: Named;
  readonly at: number;
  readonly items: readonly SectionItem[];
  readonly shut: SectionShut | null;
}

const OUT = ["w:del", "w:moveFrom"];
const has = (n: Named, el: number, names: readonly string[]): boolean => el >= 0 && names.some((name) => child(n, el, name) >= 0);
const within = (n: Named, el: number, name: string): number[] => placesOf(n, name).filter((i) => i > el && i < (n.t.pair[el] ?? el));
function around(n: Named, el: number, name: string): number {
  for (let up = n.t.parent[el] ?? -1; up >= 0; up = n.t.parent[up] ?? -1) if (n.name[up] === name) return up;
  return -1;
}

/** The element a block is of. */
function elementOf({ source: s }: ViewBlock): number {
  if (s.k === "row") return s.cell?.at ?? s.row.at;
  return s.k === "p" ? (s.para.held?.at ?? s.para.at) : s.k === "sdt" ? s.sdt.at : s.k === "tbl" ? s.table.at : -1;
}

function itemAt(n: Named, el: number, blocks: readonly ViewBlock[]): Omit<SectionItem, "key"> {
  const pr = child(n, el, "w:sdtPr");
  const id = child(n, pr, "w:id");
  const end = n.t.pair[el] ?? el;
  // A row of a table that is an item's own is no line of the section's.
  const rows = within(n, el, "w:tr").filter((r) => around(n, r, "w:tbl") < el);
  const paragraphs = within(n, el, "w:p");
  const isStruck =
    rows.length > 0
      ? rows.every((r) => has(n, child(n, r, "w:trPr"), OUT))
      : paragraphs.length > 0 && paragraphs.every((p) => has(n, child(n, child(n, p, "w:pPr"), "w:rPr"), OUT)) && within(n, el, "w:t").length === 0;
  const own = blocks.flatMap((b, k) => (b.kind === "row" && rows.includes(elementOf(b)) ? [k] : []));
  const round = blocks.findLastIndex((b) => b.source.k === "sdt" && b.source.sdt.at <= el && (n.t.pair[b.source.sdt.at] ?? -1) >= end);
  return { raw: id < 0 ? "" : (wVal(n, id) ?? ""), at: el, blocks: rows.length > 0 ? own : round < 0 ? [] : [round], hasRows: rows.length > 0, isStruck };
}

const known = new WeakMap<OpenDocument, readonly FormSection[]>();

/** Every repeating section of the document, in the order of its stories. */
export function formSections(doc: OpenDocument): readonly FormSection[] {
  const had = known.get(doc);
  if (had !== undefined) return had;
  const view = viewOf(doc);
  const seen = new Map<string, number>();
  const keyOf = (raw: string): string => {
    const nth = (seen.get(raw) ?? 0) + 1;
    seen.set(raw, nth);
    return nth === 1 && raw !== "" ? raw : `${raw}~${nth}`;
  };
  const out = view.wdoc.stories.flatMap(({ scope, named: n }) => {
    const blocks = view.stories.find((s) => s.scope === scope)?.blocks ?? [];
    return placesOf(n, "w15:repeatingSection").flatMap((el): FormSection[] => {
      const at = n.t.parent[n.t.parent[el] ?? -1] ?? -1;
      if (n.name[at] !== "w:sdt") return [];
      const props = controlProps(n, at);
      const items = props.content < 0 ? [] : children(n, props.content).filter((c) => n.name[c] === "w:sdt" && child(n, child(n, c, "w:sdtPr"), "w15:repeatingSectionItem") >= 0);
      if (items.length === 0) return [];
      const id = child(n, props.pr, "w:id");
      const title = props.title ?? attr(n, child(n, el, "w15:sectionTitle"), "w15", "val") ?? "";
      const fixed = child(n, el, "w15:doNotAllowInsertDeleteSection");
      const shut =
        props.lock === "content" || props.lock === "both" || (fixed >= 0 && !/^(?:0|false|off)$/u.test(attr(n, fixed, "w15", "val") ?? ""))
          ? "locked"
          : has(n, props.pr, ["w:dataBinding", "w15:dataBinding"])
            ? "tied"
            : around(n, at, "w:txbxContent") >= 0
              ? "boxed"
              : null;
      return [{
        key: keyOf(id < 0 ? "" : (wVal(n, id) ?? "")),
        title,
        tag: props.tag ?? "",
        scope,
        n,
        at,
        items: items.map((c) => itemAt(n, c, blocks)).map((i) => ({ key: keyOf(i.raw), ...i })),
        shut,
      }];
    });
  });
  known.set(doc, out);
  return out;
}

/** The fields that stand in an item, those of a section in it among them. */
export const fieldsOf = (doc: OpenDocument, { scope }: Pick<FormSection, "scope">, { at }: Pick<SectionItem, "at">): FormField[] =>
  formFields(doc).filter(({ sites: [site] }) => site?.scope === scope && site.is.at > at && site.is.at < (site.n.t.pair[at] ?? at));
