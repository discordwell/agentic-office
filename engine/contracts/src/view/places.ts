// Where a header or footer shows, in words: "section 1, every page", or "sections 1 to 3, every page; sections 2
// and 3 same as previous", or "not shown" when no section draws it.
import type { StoryScope } from "@agentic-office/types";
import type { PageKind, StoryPlace } from "../placement.ts";
import { storyName } from "./lines.ts";

const PAGES: Readonly<Record<PageKind, string>> = {
  every: "every page",
  other: "every page but the first",
  odd: "odd pages",
  even: "even pages",
  first: "first page",
};

/** 1, 2, 3 and 5 as "1 to 3 and 5". */
function numbers(ns: readonly number[]): string {
  const items: string[] = [];
  for (let i = 0; i < ns.length;) {
    let j = i;
    while (j + 1 < ns.length && ns[j + 1] === (ns[j] ?? 0) + 1) j++;
    if (j - i >= 2) items.push(`${ns[i]} to ${ns[j]}`);
    else items.push(...ns.slice(i, j + 1).map(String));
    i = j + 1;
  }
  return items.length < 2 ? items.join("") : `${items.slice(0, -1).join(", ")} and ${items.at(-1)}`;
}

function sections(ns: readonly number[]): string {
  const sorted = [...new Set(ns)].sort((a, b) => a - b);
  return `${sorted.length === 1 ? "section" : "sections"} ${numbers(sorted)}`;
}

/** The sections and pages a header or footer shows on, and the sections that show the previous one's. */
export function placeWords(places: readonly StoryPlace[]): string {
  if (places.length === 0) return "not shown";
  const kinds = (Object.keys(PAGES) as PageKind[])
    .map((k) => ({ k, on: places.filter((p) => p.pages === k).map((p) => p.section) }))
    .filter((g) => g.on.length > 0)
    .sort((a, b) => Math.min(...a.on) - Math.min(...b.on))
    .map((g) => `${sections(g.on)}, ${PAGES[g.k]}`);
  const linked = places.filter((p) => p.linked).map((p) => p.section);
  return [...kinds, ...(linked.length === 0 ? [] : [`${sections(linked)} same as previous`])].join(
    "; ",
  );
}

/** A story's name, with where it shows when it is a header or footer: "header 1 (section 1, every page)". */
export function storyAt(scope: StoryScope, shows: readonly StoryPlace[] | undefined): string {
  return shows === undefined ? storyName(scope) : `${storyName(scope)} (${placeWords(shows)})`;
}

/** The card's line for a header or footer the turn changed: one header shown in several sections changes once. */
export function partChangedLine(scope: StoryScope, shows: readonly StoryPlace[]): string {
  const name = scope.startsWith("hdr") ? "Header" : "Footer";
  if (shows.length === 0) return `${name} ${scope.slice(3)} changed; no section shows it.`;
  const pages = [...new Set(shows.map((p) => PAGES[p.pages]))].join(", ");
  const linked = shows.filter((p) => p.linked).map((p) => p.section);
  const once =
    linked.length === 0 ? "" : `; ${sections(linked)} same as previous, so it changed once for all`;
  return `${name} of ${sections(shows.map((p) => p.section))} changed (${pages}${once}).`;
}
