// The sign of a footnote or an endnote that leads to no note: a program that writes the notes a file had when it was opened
// leaves one so where a line with a note comes back. The file made with it would have a number that nothing stands under.
import { viewOf } from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";

const KINDS = [["footnote", "fn"], ["endnote", "en"]] as const;
const attribute = (tag: string, name: string): string => new RegExp(`\\sw:${name}=["']([^"']*)["']`, "u").exec(tag)?.[1] ?? "";

/** The signs of a kind that a file has, each with the token it is, and the notes. */
function signsIn({ doc }: Layout, kind: string, scope: string): { readonly signs: readonly { readonly id: string; readonly scope: Laid["scope"]; readonly el: number }[]; readonly notes: ReadonlySet<string> } {
  const { stories } = viewOf(doc).wdoc;
  const tagAt = ({ t }: (typeof stories)[number]["named"], i: number): string => t.source.slice(t.start[i], t.start[i + 1]);
  const all = (name: string, some: typeof stories): { readonly id: string; readonly scope: Laid["scope"]; readonly el: number }[] =>
    some.flatMap((s) => s.named.name.flatMap((x, el) => (x === name ? [{ id: attribute(tagAt(s.named, el), "id"), scope: s.scope, el }] : [])));
  return { signs: all(`w:${kind}Reference`, stories), notes: new Set(all(`w:${kind}`, stories.filter((s) => s.scope === scope)).map((x) => x.id)) };
}

/** What a caller is told of the first sign in `theirs` whose note neither it nor `base` has; null where each has its note, or came so. */
export function signAlone(base: Layout, theirs: Layout): string | null {
  for (const [kind, scope] of KINDS) {
    const [b, t] = [signsIn(base, kind, scope), signsIn(theirs, kind, scope)];
    const sign = t.signs.find(({ id }) => !t.notes.has(id) && !b.notes.has(id) && !b.signs.some((x) => x.id === id));
    if (sign === undefined) continue;
    const line = theirs.lines.findLast((l) => l.scope === sign.scope && l.el >= 0 && l.el <= sign.el);
    return `\`theirs\` has the sign of the ${kind} ${sign.id}${line === undefined ? "" : ` in "${line.text.slice(0, 80)}"`}, and no such ${kind}: hand it in with the ${kind} in its ${kind}s, or without the sign.`;
  }
  return null;
}
