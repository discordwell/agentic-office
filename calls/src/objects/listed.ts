// What a list of contents that stands in a content control shows otherwise than before: the line it is on says only that
// it is there, so its entries and their page numbers are told beside it.
import { contentsShow, inOrder } from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import { sameMarkup, storiesOf } from "../revisions.ts";

type Entries = ReturnType<typeof contentsShow>[number]["entries"];

const CONTENTS = /⟦table of contents/u;
/** The lines of a file that such lists are on. */
export const listLines = ({ lines }: Layout): Laid[] => lines.filter((l) => l.kind === "opaque" && CONTENTS.test(l.text));

/** The entries of the lists that a line holds. */
function entriesOn(layout: Layout, line: Laid): Entries {
  const end = storiesOf(layout.doc).get(line.scope)?.t.pair[line.el] ?? line.el;
  return contentsShow(layout.doc).filter((l) => l.at > line.el && l.at < end).flatMap((l) => l.entries);
}

/** How many entries are named. */
const NAMED = 12;

/** What of its entries is otherwise, in words; null for nothing, or for a line of no list. */
export function listOtherwise(before: Layout, was: Laid, after: Layout, now: Laid): string | null {
  if (now.kind !== "opaque" || !CONTENTS.test(now.text) || !CONTENTS.test(was.text) || sameMarkup(before, was, after, now)) return null;
  const [old, own] = [entriesOn(before, was), entriesOn(after, now)];
  const pairs = inOrder(old.map((e) => e.words), own.map((e) => e.words));
  const [stayed, kept] = [new Set(pairs.map(([i]) => i)), new Map(pairs.map(([i, j]) => [j, i] as const))];
  const page = (e: Entries[number] | undefined): string => (e === undefined || e.page === "" ? "none" : e.page);
  const said = [
    ...old.flatMap((e, i) => (stayed.has(i) ? [] : [`entry gone: "${e.words}"`])),
    ...own.flatMap((e, j) => {
      const i = kept.get(j);
      if (i === undefined) return [`new entry: "${e.words}"${e.page === "" ? "" : `, page ${e.page}`}`];
      return page(old[i]) === page(e) ? [] : [`page of "${e.words}" ${page(old[i])} → ${page(e)}`];
    }),
  ];
  return said.length === 0 ? null : `${said.slice(0, NAMED).join(" · ")}${said.length > NAMED ? ` · and ${said.length - NAMED} more` : ""}`;
}
