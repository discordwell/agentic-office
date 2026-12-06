// The lines a save left pointing at nothing: those its new rendering lists (render/pointing.ts) that its base did
// not, or with more of their targets gone. A fault the file had before the save is not this save's to name.
import type { FolderBase, FolderNote, Pointing } from "@agentic-office/contracts/folder";

const key = (p: Pointing): string => `${p.anchor}|${p.what}`;

export function leftPointing(before: FolderBase, after: FolderBase): FolderNote[] {
  const was = new Map((before.pointing ?? []).map((p) => [key(p), p.count] as const));
  return (after.pointing ?? []).flatMap((p) => {
    const at = after.blocks.get(p.anchor)?.at;
    return at === undefined || p.count <= (was.get(key(p)) ?? 0)
      ? []
      : [{ ...p, note: "left_pointing" as const, at }];
  });
}
