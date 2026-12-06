// doc.outline as the model reads it: the counts, the stories and what may be edited, one line per heading with
// its anchor, computed number and size, the turn so far, and the END line. Under a tight budget it drops
// headings from the end and says how to list them.
import type { CallRenderer } from "@agentic-office/tools";
import type { ConstructId } from "../coverage.ts";
import type { ProtectedPart } from "../refusal.ts";
import type { DocOutline, OutlineInput } from "../tools/index.ts";
import { headerLines, plural, storyName, turnLine } from "./lines.ts";
import { placeWords } from "./places.ts";

type Heading = DocOutline["headings"][number];

/** The counts a reader cares about, in this order: constructs summed under one label. */
const COUNTED: readonly (readonly [readonly ConstructId[], string, string])[] = [
  [["table.simple", "table.merged"], "table", "tables"],
  [["table.nested"], "nested table", "nested tables"],
  [["note.body"], "note", "notes"],
  [["field.simple", "field.complex"], "field", "fields"],
  [["drawing.inline", "drawing.floating"], "picture", "pictures"],
  [["textbox"], "text box", "text boxes"],
  [["comment.thread"], "comment", "comments"],
  [["run.hidden"], "hidden run", "hidden runs"],
  [["bookmark"], "bookmark", "bookmarks"],
  [["hyperlink"], "link", "links"],
  [["list.numbered", "list.styled"], "list item", "list items"],
  [["break.page"], "page break", "page breaks"],
  [["symbol"], "symbol", "symbols"],
  [["control.inline"], "inline content control", "inline content controls"],
  [["control.block"], "block content control", "block content controls"],
  [["section.break"], "section break", "section breaks"],
  [["revision.move"], "pending move", "pending moves"],
  [["revision.format"], "pending format change", "pending format changes"],
  [["custom_xml"], "custom XML element", "custom XML elements"],
];

export function countsLine(o: DocOutline): string {
  const items = [plural(o.blocks, "block")];
  for (const [constructs, one, many] of COUNTED) {
    const all = constructs.reduce((sum, c) => sum + (o.counts[c] ?? 0), 0);
    // A thread is one comment, and its replies are said apart.
    const n = one === "comment" ? all - o.replies : all;
    if (n > 0) items.push(plural(n, one, many));
    if (one === "comment" && o.replies > 0) items.push(plural(o.replies, "reply", "replies"));
    if (one === "comment" && o.pendingRevisions.others > 0)
      items.push(`${plural(o.pendingRevisions.others, "pending change")} by others`);
  }
  if (o.pendingRevisions.yours > 0)
    items.push(`${plural(o.pendingRevisions.yours, "pending change")} of yours`);
  return `counts: ${items.join(" · ")}`;
}

/** Why a protected story is protected, when the document itself says so. */
const PROTECTED_BY: Partial<Record<ProtectedPart, string>> = {
  letterhead: "protected: only a picture or a drawing",
  restricted_editing: "protected: the document restricts editing",
};

function storiesLine(o: DocOutline): string {
  const items = o.stories.map((s) => {
    const shown = s.shows === undefined ? [] : [placeWords(s.shows)];
    const why = s.editable.edit
      ? []
      : s.editable.why === "protected_part"
        ? [(s.part === undefined ? undefined : PROTECTED_BY[s.part]) ?? "protected"]
        : ["read only"];
    const facts = [...shown, ...why];
    return facts.length === 0 ? storyName(s.scope) : `${storyName(s.scope)} (${facts.join("; ")})`;
  });
  return `stories: ${items.join(" · ")}`;
}

export function headingLine(h: Heading): string {
  const indent = "  ".repeat(Math.max(0, h.level - 1));
  const label = h.label === null ? "" : `${h.label} `;
  const pending =
    h.pendingByOthers > 0 ? ` · ${plural(h.pendingByOthers, "pending change")} by others` : "";
  return `${indent}{${h.anchor}} ${label}${h.marked ?? h.text} · ${plural(h.blocks, "block")}${pending}`;
}

const SHOWN_ELSEWHERE = new Set(["header", "footer"]);

/** The names doc.fill takes, each with its kind, title and first block. */
function slotsLine(o: DocOutline): string[] {
  if (o.slots.length === 0) return [];
  const items = o.slots.map(
    (s) =>
      `"${s.name}" ${s.kind.replace("_", " ")}${s.title === null ? "" : ` "${s.title}"`} {${s.anchor}}`,
  );
  return [`fillable: ${items.join(" · ")}`];
}

function endLine(o: DocOutline, next: OutlineInput | null, r: CallRenderer): string {
  const more =
    next === null ? "complete" : `more: yes · next: ${r.call("doc.outline", { ...next })}`;
  return `END outline · ${more} · draft ${o.header.draft}`;
}

export function renderOutline(o: DocOutline, budgetChars: number, r: CallRenderer): string {
  const protectedLine = o.protectedParts.filter((p) => !SHOWN_ELSEWHERE.has(p));
  const head = [
    `OUTLINE "${o.header.doc}" · draft ${o.header.draft}`,
    ...headerLines(o.header),
    countsLine(o),
    storiesLine(o),
    ...slotsLine(o),
    ...(protectedLine.length === 0
      ? []
      : [`protected: ${protectedLine.join(", ").replaceAll("_", " ")}`]),
  ];
  const tail = [turnLine(o.turn)];
  const lines = o.headings.map(headingLine);
  let shown = lines.length;
  const size = (k: number): number =>
    [...head, ...lines.slice(0, k), ...tail].join("\n").length + 200;
  while (shown > 0 && size(shown) > budgetChars) shown--;
  const cut = o.headings[shown];
  // A cut keeps the depth the outline was read at: the core's next names it, and when the core listed every heading
  // to that depth, the deepest one listed lists the same headings.
  const depth = Math.max(...o.headings.map((h) => h.level));
  const next: OutlineInput | null =
    cut !== undefined
      ? { ...(o.footer.complete ? { depth } : o.footer.next), from: cut.anchor }
      : o.footer.complete
        ? null
        : o.footer.next;
  const notListed = o.notListed + (lines.length - shown);
  const listedNote = notListed > 0 ? [`${plural(notListed, "heading")} not listed`] : [];
  return [...head, ...lines.slice(0, shown), ...listedNote, ...tail, endLine(o, next, r)].join(
    "\n",
  );
}
