// What a PDF says of itself as a whole, beside its pages: its title and other properties, its bookmarks, the files that
// go with it. Nothing of it stands on a page, but a person sees it, so a change of it is told as any other.
import type { OutlineItem } from "@agentic-office/contracts";
import { diffOf } from "@agentic-office/service/core/threeway";
import type { Read } from "./open.ts";
import type { PdfChange } from "./types.ts";

type AboutChange = Omit<PdfChange, "id">;

const change = (kind: PdfChange["kind"], was: string | null, now: string | null): AboutChange => ({ kind, part: "file", line: null, was, now, page: null, field: null, box: null, held: null, holds: null });

/** Properties by their names, and lists of what has none: `bookmark: Berths`, `attached: map.pdf`. */
function saidOf({ model }: Read): { readonly properties: ReadonlyMap<string, string>; readonly lists: readonly (readonly string[])[] } {
  const { title, author, subject, keywords } = model.meta;
  const titles = (items: readonly OutlineItem[]): string[] => items.flatMap((i) => [`bookmark: ${i.title}`, ...titles(i.children)]);
  return {
    properties: new Map(Object.entries({ title, author, subject, keywords }).flatMap(([name, text]) => (text === null || text === "" ? [] : [[name, `${name}: ${text}`] as const]))),
    lists: [titles(model.outline), model.attachments.flatMap((a) => (a.where === "document" ? [`attached: ${a.name}`] : []))],
  };
}

/** What one state of a file says of itself, a text for each thing. */
export function aboutOf(read: Read): string[] {
  const { properties, lists } = saidOf(read);
  return [...properties.values(), ...lists.flat()];
}

/** What is different of it between two states. */
export function aboutChanges(old: Read, now: Read): AboutChange[] {
  const [a, b] = [saidOf(old), saidOf(now)];
  const properties = [...new Set([...a.properties.keys(), ...b.properties.keys()])].flatMap((name): AboutChange[] => {
    const [was, is] = [a.properties.get(name) ?? null, b.properties.get(name) ?? null];
    return was === is ? [] : [change(was === null ? "added" : is === null ? "removed" : "text", was, is)];
  });
  const listed = a.lists.flatMap((olds, k) => {
    const news = b.lists[k] ?? [];
    const keyed = (all: readonly string[]): { key: string }[] => all.map((key) => ({ key }));
    return diffOf(keyed(olds), keyed(news), () => 1).edits.flatMap((e) => Array.from({ length: Math.max(e.to - e.from, e.b - e.a) }, (_, i) => {
      const [was, is] = [i < e.to - e.from ? (olds[e.from + i] ?? null) : null, i < e.b - e.a ? (news[e.a + i] ?? null) : null];
      return change(was === null ? "added" : is === null ? "removed" : "text", was, is);
    }));
  });
  return [...properties, ...listed];
}
