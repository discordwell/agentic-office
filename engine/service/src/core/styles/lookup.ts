// Finding the style a format names: by its id or by the name the projection shows, letter case aside. A name the
// document does not define is no style, even when the file lists it as a latent built-in (latent.ts): the caller
// adds it when builtins.ts holds it, and otherwise refuses it with style_not_found, which says whether it is latent
// and offers the defined styles nearest first.
import type { StyleCandidate } from "@agentic-office/contracts";
import { displayName, type StyleDef, type StyleSheet } from "./styles.ts";

export type StyleLookup =
  | { readonly ok: true; readonly style: StyleDef }
  | {
      readonly ok: false;
      readonly latent: boolean;
      readonly candidates: readonly StyleCandidate[];
    };

/** The most candidates a refusal lists. */
const SHOWN = 20;

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0] ?? 0;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const was = row[j] ?? 0;
      row[j] = Math.min(was + 1, (row[j - 1] ?? 0) + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = was;
    }
  }
  return row[b.length] ?? 0;
}

/** "[Body Text]" as a read shows it, or "Body Text", in lower case. */
const key = (name: string): string =>
  name
    .trim()
    .replace(/^\[(.*)\]$/u, "$1")
    .trim()
    .toLowerCase();

/** The defined style of `type` that `name` names, or why there is none. */
export function findStyle(
  sheet: StyleSheet,
  name: string,
  type: "paragraph" | "character" | "table",
): StyleLookup {
  const want = key(name);
  const ofType = [...sheet.byId.values()].filter((s) => s.type === type);
  const hit =
    ofType.find((s) => s.id === name.trim()) ??
    ofType.find(
      (s) =>
        key(s.id) === want ||
        key(displayName(sheet, s.id, s.id)) === want ||
        key(s.name ?? "") === want,
    );
  if (hit !== undefined) return { ok: true, style: hit };
  const candidates = ofType
    .map((s) => ({ id: s.id, name: displayName(sheet, s.id, s.id) }))
    .sort(
      (a, b) =>
        distance(want, key(a.name)) - distance(want, key(b.name)) || a.id.localeCompare(b.id),
    )
    .slice(0, SHOWN);
  return { ok: false, latent: sheet.latent.exceptions.has(want), candidates };
}
