// A change made outside ao to a Word file that tracks changes: ao open compares the file as ao last saved it with the
// file as it is, and writes the difference on the file as the agent's tracked changes (core/compare/since.ts), so
// rejecting them all gives the saved file back. What no tracked change records stays as it is now and is named by its
// kind and the first words of its block; so is a changed part the compare does not read.
import type { CompareRefusal, OpenDocument, UnwritableKind } from "@agentic-office/contracts";
import type { TurnStamp } from "@agentic-office/types";
import {
  compareDocs,
  DEFAULT_LIMITS,
  mintInitialAnchors,
  openPackage,
  packageParts,
  partBytes,
  readDocument,
  savePackage,
  trackedSince,
  type Untracked,
} from "../core/index.ts";
import { counter } from "../core/anchors/counter.ts";

export type Outside =
  | { readonly k: "tracked"; readonly bytes: Uint8Array; readonly said: readonly string[] }
  | { readonly k: "untracked"; readonly said: readonly string[] };

const KIND: Readonly<Record<UnwritableKind, string>> = {
  formatting: "formatting",
  table_structure: "a table or row",
  section: "page setup",
  style_definition: "a style",
  numbering_definition: "a list's numbering",
  comment: "a comment",
  object: "an object",
  needs_part: "a part",
  needs_style: "a style",
  needs_relationship: "a link",
  container_edge: "a last paragraph",
};
/** Parts every save rewrites, or that hold no content of their own. */
const PLUMBING = /(^|\/)_rels\/|\[Content_Types\]\.xml$|^\/docProps\/|\/(web)?[sS]ettings\.xml$/u;
/** The most untracked items named, the rest counted. */
const NAMED = 6;

const opened = (bytes: Uint8Array): OpenDocument | null => {
  const r = openPackage(bytes, DEFAULT_LIMITS);
  return r.ok ? r.doc : null;
};

const short = (words: string): string =>
  `"${words.length <= 40 ? words : `${words.slice(0, 39).trimEnd()}…`}"`;

function named(u: Untracked): string {
  if (u.kind === "style_definition" || u.kind === "numbering_definition")
    return u.detail.replace(/^w:(abstractNum|num)\b/u, "list").replace(/^w:/u, "");
  if (u.words !== null && u.words !== "") return `${KIND[u.kind]} of ${short(u.words)}`;
  return u.part === null ? KIND[u.kind] : `${KIND[u.kind]} in ${u.part}`;
}

/** Parts both files hold whose bytes differ, but those the compare reads (stories, styles, lists) and plumbing. */
function partsChanged(saved: OpenDocument, now: OpenDocument): string[] {
  const read = new Set(readDocument(now).stories.map((s) => s.part));
  return packageParts(now).flatMap((part) => {
    const type = part.contentType ?? "";
    if (read.has(part.name) || PLUMBING.test(part.name) || /(styles|numbering)\+xml$/u.test(type))
      return [];
    const was = partBytes(saved, part.name);
    const is = partBytes(now, part.name);
    if (was?.ok !== true || is?.ok !== true) return [];
    const same =
      was.bytes.length === is.bytes.length && was.bytes.every((b, i) => b === is.bytes[i]);
    return same ? [] : [`the part ${part.name}`];
  });
}

function why(r: CompareRefusal): string {
  if (r.code === "overlaps_foreign_revision")
    return `they touch a pending ${r.revision.kind} by ${r.revision.author}, which only its review can take`;
  if (r.code === "unsafe_revision_shape")
    return "the file holds a tracked change in a form ao does not read";
  if (r.code === "package_refused") return "one of the two files does not open";
  return "ao could not record them as tracked changes";
}

/** What `now` changed since `saved`, written on `now` as tracked changes under `stamp`, and the words that say so. */
export function trackedOutside(saved: Uint8Array, now: Uint8Array, stamp: TurnStamp): Outside {
  const before = opened(saved);
  const after = opened(now);
  if (before === null || after === null)
    return {
      k: "untracked",
      said: ["They came in untracked: one of the two files does not open."],
    };
  const r = trackedSince(
    { doc: before, anchors: mintInitialAnchors(before, counter(1 << 24)) },
    { doc: after, anchors: mintInitialAnchors(after, counter()) },
    stamp,
    counter(1 << 25),
  );
  if (!r.ok) return { k: "untracked", said: [`They came in untracked: ${why(r.refusal)}.`] };
  const list = compareDocs({ doc: before, anchors: null }, { doc: after, anchors: null });
  const t = list.ok ? list.list.totals : null;
  const n = t === null ? 0 : t.changed + t.rewritten + t.inserted + t.deleted + t.formatted;
  const left = [...r.since.untracked.map(named), ...partsChanged(before, after)];
  const unique = [...new Set(left)];
  const more = unique.length > NAMED ? `, and ${unique.length - NAMED} more` : "";
  const said = [
    ...(r.since.revisions.length === 0
      ? []
      : [
          `The file tracks changes, so they are now your pending changes as "${stamp.author}" (${n} ${n === 1 ? "block" : "blocks"}${t === null ? "" : `, +${t.wordsInserted} −${t.wordsDeleted} words`}); rejecting them gives the file as your last save left it.`,
        ]),
    ...(unique.length === 0
      ? []
      : [`Not tracked, kept as changed: ${unique.slice(0, NAMED).join("; ")}${more}.`]),
  ];
  if (r.since.revisions.length === 0) return { k: "untracked", said };
  return { k: "tracked", bytes: savePackage(r.since.doc), said };
}
