// New words typed with straight apostrophes or quotation marks in a file that had curly ones alone, as a script types them.
import type { Place } from "../stale/index.ts";
import { some, type Finding } from "./things.ts";

interface Sign {
  readonly one: string;
  readonly many: string;
  readonly straight: RegExp;
  readonly curly: RegExp;
}
const SIGNS: readonly Sign[] = [
  { one: "a straight apostrophe (')", many: "straight apostrophes (')", straight: /(?<=\p{L})'(?=\p{L})/gu, curly: /(?<=\p{L})’(?=\p{L})/gu },
  { one: 'straight quotation marks (")', many: 'straight quotation marks (")', straight: /(?<![\p{L}\p{N}])"(?=\p{L})/gu, curly: /[“„«]/gu },
];
/** So many curly ones, and no straight one, tell how a file has them. */
const ENOUGH = 4;
/** What a program or a data file holds is typed straight. */
const CODE = /[{}<>=;\\]|"\s*:|\w\(|https?:/u;

const textsOf = (p: Place): readonly string[] => p.cells ?? [p.text];
const count = (texts: readonly string[], sign: RegExp): number => texts.reduce((n, t) => n + [...t.matchAll(sign)].length, 0);
/** The words about the sign at `at`. */
const about = (text: string, at: number): string => {
  const [from, to] = [text.lastIndexOf(" ", Math.max(0, at - 16)) + 1, text.indexOf(" ", at + 14)];
  return `"${from > 0 ? "…" : ""}${text.slice(from, to < 0 ? undefined : to)}${to < 0 ? "" : "…"}"`;
};

export function straightSigns(before: readonly Place[], after: readonly Place[]): Finding[] {
  const old = before.flatMap(textsOf);
  const stood = new Set(old);
  const fresh = after.flatMap((p) => textsOf(p).flatMap((text) => (stood.has(text) || CODE.test(text) ? [] : [{ at: p.at, text }])));
  return SIGNS.flatMap(({ one, many, straight, curly }): Finding[] => {
    const those = fresh.flatMap(({ at, text }) => [...text.matchAll(straight)].map((m) => ({ at, said: about(text, m.index) })));
    if (those.length === 0 || count(old, straight) > 0 || count(old, curly) < ENOUGH) return [];
    const said = those.length === 1 ? one : many;
    const ats = new Set(those.map((t) => t.at));
    return [
      {
        key: many,
        at: ats.size === 1 ? (those[0]?.at ?? "the text") : "the text",
        seen: `the new words have ${said} where the file had curly ones alone: ${some(those.map((t) => t.said))}`,
        fix: `Type ${said === many ? "them" : "it"} curly, as the rest of the file has them`,
        rank: 3,
      },
    ];
  });
}
