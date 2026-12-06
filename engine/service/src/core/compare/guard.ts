// The redline's own check, run before redline returns: each story's text blocks in reading order, as accepting and
// rejecting its revisions must leave them. It compares text only; formatting is listed, never written.
import type { OpenDocument } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import { viewOf } from "../projection/view.ts";
import type { Compared } from "./compare.ts";
import type { Item } from "./sides.ts";

export type Texts = ReadonlyMap<StoryScope, readonly string[]>;

export function shownTexts(doc: OpenDocument): Texts {
  return new Map(
    viewOf(doc).stories.map((s) => [
      s.scope,
      s.blocks.flatMap((b) => (b.body.k === "text" ? [b.body.text] : [])),
    ]),
  );
}

/** What accepting the redline shows: b's text where a change was written, a's where it was not. */
export function expectedTexts(c: Compared): Texts {
  const deleted = new Set<Item>();
  const inserted = new Set<Item>();
  const replaced = new Set<Item>();
  for (const w of c.writes.flat())
    if (w.k === "delete") deleted.add(w.a);
    else if (w.k === "replace") replaced.add(w.a);
    else inserted.add(w.b);
  const out = new Map<StoryScope, string[]>();
  for (const story of c.stories) {
    if (story.a === null) continue;
    const texts: string[] = [];
    for (const s of story.steps) {
      if (s.k === "ins") {
        if (inserted.has(s.b)) texts.push(s.b.text);
        continue;
      }
      if (s.a.cls !== "text") continue;
      if (s.k === "del") {
        if (!deleted.has(s.a)) texts.push(s.a.text);
      } else if (replaced.has(s.a) || (deleted.has(s.a) && inserted.has(s.b))) texts.push(s.b.text);
      else if (!deleted.has(s.a)) texts.push(s.a.text);
    }
    out.set(story.scope, texts);
  }
  return out;
}

/** The first story and block where two sets of texts differ, or null. */
export function textsDiffer(want: Texts, got: Texts): string | null {
  for (const scope of new Set([...want.keys(), ...got.keys()])) {
    const w = want.get(scope) ?? [];
    const g = got.get(scope) ?? [];
    for (let i = 0; i < Math.max(w.length, g.length); i++)
      if (w[i] !== g[i])
        return `${scope} block ${i + 1}: expected ${JSON.stringify(w[i] ?? null)}, got ${JSON.stringify(g[i] ?? null)}`;
  }
  return null;
}
