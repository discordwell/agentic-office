// sync: called before each file tool, by a host's hook where it has one, and first in each save. A read follows the
// door as every call does; when a person's version moved the draft, the folder is levelled with the head's
// rendering per block, and only the files that change are written. Once the turn closed at an accepted save nothing
// is read, since the head is then the turn's own commit.
import type { PersonChangeNote, ReadOutput, Refused } from "@agentic-office/contracts";
import type { FolderFile } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { changedSinceLines } from "@agentic-office/contracts/view";
import { learnDisplaced } from "./displaced.ts";
import { displacedText } from "./facts.ts";
import { withText } from "./file.ts";
import { anchorOf, wordAnchor } from "./groups.ts";
import { levelFolder } from "./level.ts";
import { renderDraft, type Rendered } from "./render.ts";
import { renderedAs } from "./turn.ts";
import type { DocFolder, SessionState } from "./types.ts";

const refused = (x: ReadOutput | Refused): x is Refused => "outcome" in x;

/** The anchor of the line a block shows on: a cell's paragraph by its row's line, which the folder prints. */
function lineAnchor(r: Rendered, anchor: AnchorId): AnchorId {
  const at = r.base.blocks.get(anchor)?.at;
  const text = at === undefined ? undefined : r.files.find((f) => f.path === at.file)?.text;
  return (at === undefined ? null : anchorOf(text?.split("\n")[at.line - 1] ?? "")) ?? anchor;
}

/** The notes in the folder's terms: each block by its line's anchor, once. */
function inLines(notes: readonly PersonChangeNote[], r: Rendered): PersonChangeNote[] {
  return notes.map((n) => {
    const seen = new Set<AnchorId>();
    const blocks = n.blocks.flatMap((b) => {
      const anchor = lineAnchor(r, wordAnchor(b.anchor));
      if (seen.has(anchor)) return [];
      seen.add(anchor);
      return [{ ...b, anchor, now: anchor === b.anchor ? b.now : null }];
    });
    return { ...n, blocks };
  });
}

/** The line a block shows on in the rendering; a block it no longer holds by the folder's last line for it. */
export const lineOfBlock = (d: DocFolder, r: Rendered, anchor: AnchorId): AnchorId =>
  r.base.blocks.has(anchor) ? lineAnchor(r, anchor) : (d.heldBy.get(anchor) ?? anchor);

/** The lines of the blocks the rendering's untold person notes name. */
export function personLines(d: DocFolder, r: Rendered): Set<AnchorId> {
  const blocks = r.header.changedSinceBase.slice(d.noted).flatMap((n) => n.blocks);
  return new Set(blocks.map((b) => lineOfBlock(d, r, wordAnchor(b.anchor))));
}

/** The rendering's person notes the agent was not told of, in the folder's terms; from now on it has been told. */
export function untold(d: DocFolder, r: Rendered): PersonChangeNote[] {
  const notes = inLines(r.header.changedSinceBase.slice(d.noted), r);
  d.noted = r.header.changedSinceBase.length;
  return notes;
}

const sameText = (a: readonly FolderFile[], b: readonly FolderFile[]): boolean =>
  a.length === b.length && a.every((f) => b.find((x) => x.path === f.path)?.text === f.text);

async function syncDoc(st: SessionState, d: DocFolder): Promise<PersonChangeNote[]> {
  const probe = await st.doc.read({ doc: d.file, limit: 1 }, st.call());
  if (refused(probe) || probe.projection.header.draft === d.base.draft) return [];
  const before = d.base;
  const r = await renderDraft(st.doc, d.file, st.switches, () => st.call(), d.base);
  const notes = untold(d, r);
  // A save's own take-back moved the draft and no person did: the head reads as the folder's base again, so the
  // folder keeps the agent's lines in the agent's order. Levelling would lay them in the document's order.
  if (notes.length === 0 && sameText(r.files, d.base.files)) {
    renderedAs(d, r);
    return [];
  }
  const agent = new Map((await st.store.read(d.file)).map((f) => [f.path, f.text] as const));
  const actor = notes.at(-1)?.actor ?? st.doc.actor;
  const named = new Set(notes.flatMap((n) => n.blocks.map((b) => wordAnchor(b.anchor))));
  const level = levelFolder(d.base, agent, r.files, actor, named);
  const files = r.files.map((f) => withText(f, level.files.get(f.path) ?? f.text));
  const writes = files.filter((f) => agent.get(f.path) !== f.text);
  if (writes.length > 0) await st.store.write(d.file, writes);
  d.displaced.push(...level.displaced);
  const mine = new Set(level.displaced.map((x) => x.anchor));
  st.since.push(
    ...changedSinceLines(
      notes.map((n) => ({ ...n, blocks: n.blocks.filter((b) => !mine.has(wordAnchor(b.anchor))) })),
    ),
    ...level.displaced.map(displacedText),
    ...level.putBack.map((x) => {
      const one = x.yours.length === 1;
      const yours = x.yours.map((l) => `"${l.trim()}"`).join(", ");
      return `changed since your base: ${actor.author} changed {${x.anchor}} (${x.at.file} line ${x.at.line}) · your ↳ ${one ? "line there was" : "lines there were"} put back as the document has ${one ? "it" : "them"}: yours ${yours}`;
    }),
  );
  for (const x of level.displaced) d.net.delete(x.anchor);
  renderedAs(d, r);
  // Only a save that stood leaves operations a rebase can displace; the next save tells of each (displaced.ts).
  if (st.saved) await learnDisplaced(st, d, before, level.files);
  return notes;
}

/** A person's newer version levelled into every document's folder; the notes the agent has not been told of. */
export async function syncAll(st: SessionState): Promise<readonly PersonChangeNote[]> {
  if (st.closed) return [];
  const out: PersonChangeNote[] = [];
  for (const d of st.docs) out.push(...(await syncDoc(st, d)));
  return out;
}
