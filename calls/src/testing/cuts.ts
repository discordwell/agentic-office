// Cuts and joins with them as the tests make them: by one author at one time.
import { cut, join, type Cut, type CutFile, type CutVersions, type JoinOptions, type WordJoined } from "../index.ts";
import { named, NOW } from "./calls.ts";

export const BY: JoinOptions = { author: "Ann Teal", date: NOW };
export async function joined(files: CutVersions, more: Partial<JoinOptions> = {}): Promise<WordJoined & { readonly cut: CutFile }> {
  const r = await join(files, { ...BY, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.cut === undefined) throw new Error("no cut in the answer");
  return { ...r, cut: r.cut };
}
export async function cutOf(file: Uint8Array, ...words: string[]): Promise<Cut> {
  const r = await cut(file, await Promise.all(words.map((w) => named(file, w))));
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
}
