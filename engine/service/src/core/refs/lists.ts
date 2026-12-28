// The holders of the changed sheet's lists of ranges: merges, hyperlinks, ignored errors and protected ranges. Each
// entry shrinks, grows and moves with its range; one whose every cell is deleted goes, and is listed in the receipt,
// as Excel removes a note with its cell (inferred for these). A merge left one cell wide and one tall is no merge,
// so it goes too. A list left with no entry goes, since each needs one (ECMA-376 Part 1). An entry whose range reads
// as none cannot move, so it refuses the op (formula_unparsed) rather than stay behind. A sheet rename prints a
// hyperlink's location on every sheet with the new name; a hyperlink to a deleted sheet stays, as Excel keeps one
// that no longer leads anywhere (inferred).
import { quoteSheet, type Area } from "@agentic-office/types";
import type { XmlTokens } from "../xml/index.ts";
import { renamedPlace } from "./parts/sheet-change.ts";
import { formulaUnparsed } from "./refusals.ts";
import {
  areaText,
  attrAt,
  attrSplice,
  childNamed,
  childrenNamed,
  removal,
  sqrefAreas,
  roundTokens,
} from "./sheet-xml.ts";
import { inPlace, shiftArea } from "./span.ts";
import {
  EditsBuilder,
  NO_EDITS,
  type AnyChange,
  type HolderBook,
  type HolderChange,
  type HolderKind,
  type HolderResult,
  type ReferenceHolder,
  type SheetRename,
} from "./types.ts";

interface ListSpec {
  readonly kind: HolderKind;
  readonly list: string;
  readonly item: string;
  readonly attr: string;
  readonly what: string;
  /** A merge of one cell is no merge. */
  readonly single: boolean;
}

const oneCell = (a: Area): boolean => a.top === a.bottom && a.left === a.right;

/** The entry's areas after the change, as text, or what else becomes of it. */
type Moved = { readonly text: string } | "gone" | "same" | "unread";

function moved(t: XmlTokens, el: number, spec: ListSpec, c: HolderChange): Moved {
  const v = attrAt(t, el, spec.attr)?.value;
  if (v === undefined) return "same";
  const areas = sqrefAreas(v);
  if (areas === null) return "unread";
  // Rows there already hold cells of their own, which a merge grown over them would hide.
  const by = spec.single && inPlace(c) ? { ...c, grow: null } : c;
  const next = areas.flatMap((a) => shiftArea(a, by) ?? []);
  if (next.length === 0 || (spec.single && next.every(oneCell))) return "gone";
  const text = next.map(areaText).join(" ");
  return text === v ? "same" : { text };
}

function listHolder(spec: ListSpec): ReferenceHolder {
  return {
    kind: spec.kind,
    ops: ["shift"],
    rewrite(book: HolderBook, c: HolderChange): HolderResult {
      const sheet = book.model.sheets.find((s) => s.key === c.sheet);
      if (sheet?.part == null) return NO_EDITS;
      const t = roundTokens(book.doc, sheet.part);
      const list = childNamed(t, t.root, spec.list);
      if (list === undefined) return NO_EDITS;
      const out = new EditsBuilder();
      const items = childrenNamed(t, list, spec.item);
      const gone: number[] = [];
      for (const el of items) {
        const next = moved(t, el, spec, c);
        if (next === "same") continue;
        const was = `${spec.what} ${quoteSheet(sheet.name)}!${attrAt(t, el, spec.attr)?.value ?? ""}`;
        if (next === "unread") return { refused: formulaUnparsed(c, [was]) };
        if (next === "gone") {
          gone.push(el);
          out.removed.push(was);
        } else out.splice(sheet.part, attrSplice(t, el, spec.attr, next.text));
      }
      if (gone.length === items.length && gone.length > 0) {
        return { ...out.done(), splices: [{ part: sheet.part, splices: [removal(t, list)] }] };
      }
      out.spliceAll(sheet.part, gone.map((el) => removal(t, el)));
      if (gone.length > 0 && attrAt(t, list, "count") !== null)
        out.splice(sheet.part, attrSplice(t, list, "count", String(items.length - gone.length)));
      return out.done();
    },
  };
}

export const mergesHolder: ReferenceHolder = listHolder({
  kind: "merges",
  list: "mergeCells",
  item: "mergeCell",
  attr: "ref",
  what: "merge",
  single: true,
});
const hyperlinkRanges = listHolder({
  kind: "hyperlinks",
  list: "hyperlinks",
  item: "hyperlink",
  attr: "ref",
  what: "hyperlink",
  single: false,
});

/** Every sheet's hyperlink locations that name the renamed sheet, with its new name. */
function renamedLocations(book: HolderBook, c: SheetRename): HolderResult {
  const out = new EditsBuilder();
  for (const sheet of book.model.sheets) {
    if (sheet.part === null || sheet.kind !== "worksheet") continue;
    const t = roundTokens(book.doc, sheet.part);
    const list = childNamed(t, t.root, "hyperlinks");
    if (list === undefined) continue;
    for (const el of childrenNamed(t, list, "hyperlink")) {
      const loc = attrAt(t, el, "location");
      const now = loc === null ? "" : renamedPlace(loc.value, c);
      const at = `hyperlink ${quoteSheet(sheet.name)}!${attrAt(t, el, "ref")?.value ?? ""}`;
      if (now === null) return { refused: formulaUnparsed(c, [at]) };
      if (loc === null || now === loc.value) continue;
      out.splice(sheet.part, attrSplice(t, el, "location", now));
      out.rewrites.push({ at, holder: "hyperlinks", now, where: null });
    }
  }
  return out.done();
}

export const hyperlinksHolder: ReferenceHolder = {
  kind: "hyperlinks",
  ops: ["shift", "rename"],
  rewrite: (book: HolderBook, c: AnyChange): HolderResult =>
    "kind" in c
      ? c.kind === "rename"
        ? renamedLocations(book, c)
        : NO_EDITS
      : hyperlinkRanges.rewrite(book, c),
};
export const ignoredErrorsHolder: ReferenceHolder = listHolder({
  kind: "ignored_errors",
  list: "ignoredErrors",
  item: "ignoredError",
  attr: "sqref",
  what: "ignored error",
  single: false,
});
export const protectedRangesHolder: ReferenceHolder = listHolder({
  kind: "protected_ranges",
  list: "protectedRanges",
  item: "protectedRange",
  attr: "sqref",
  what: "protected range",
  single: false,
});
