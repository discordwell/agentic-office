// The answers a script wrote in letters too small to read, where the form's own are of a size that reads: it takes one
// size for all, small enough for the longest answer in the narrowest box.
import { answerOf, cut, fieldBefore, fieldName, LEAST_READ, some, type Finding } from "@agentic-office/service/ao/check";
import { CLEAR } from "./pdf-cut-answers.ts";
import type { PdfLook } from "./parts.ts";
import { putOn } from "./pdf-notes.ts";

/** A form whose own letters are under this many points was made for small ones. */
const OWN = 8;

interface Tiny {
  readonly name: string;
  readonly size: number;
  /** The size the form gives the field. */
  readonly own: number;
  /** Whether its box holds the answer at that size. */
  readonly holds: boolean;
}

function tinyIn({ was, now }: PdfLook): Tiny[] {
  if (was === null) return [];
  const before = fieldBefore(was, now);
  return putOn(now).flatMap(({ field, runs, box, words }): Tiny[] => {
    const old = field === null ? undefined : before(field);
    const own = old?.widgets[0]?.look?.size ?? 0;
    const size = Math.max(...runs.map((r) => r.size));
    if (field === null || old === undefined || field.flags.multiline || answerOf(old) === words || size >= LEAST_READ || own < OWN) return [];
    const wide = runs.reduce((sum, r) => sum + r.wide, 0);
    return [{ name: `"${cut(fieldName(field), 32)}"`, size, own, holds: (wide * own) / size <= box.x1 - box.x0 - CLEAR }];
  });
}

const points = (sizes: readonly number[]): string => {
  const [least, most] = [Math.min(...sizes), Math.max(...sizes)].map((n) => String(Math.round(n * 10) / 10)) as [string, string];
  return least === most ? least : `${least} to ${most}`;
};

export function tinyAnswers(look: PdfLook): Finding[] {
  const tiny = tinyIn(look);
  const [first] = tiny;
  const fit = tiny.filter((t) => t.holds);
  if (first === undefined || fit.length === 0) return [];
  const rest = tiny.filter((t) => !t.holds);
  const [one, own] = [tiny.length === 1, points(tiny.map((t) => t.own))];
  const names = (of: readonly Tiny[]): string => some([...new Set(of.map((t) => t.name))]);
  const wider = rest.length === 0 ? "" : `; let ${names(rest)} have ${rest.length === 1 ? "a wider box" : "wider boxes"} on the page, as far as the room printed for ${rest.length === 1 ? "it" : "them"} goes, before ${rest.length === 1 ? "its answer is" : "their answers are"} written`;
  return [
    {
      key: `answers tiny ${tiny.map((t) => t.name).join("|")}`,
      at: "the form",
      seen: `${one ? `the answer in ${first.name} is` : `${tiny.length} answers are`} in letters of ${points(tiny.map((t) => t.size))} pt, which hardly anybody reads, where the form has ${own} pt`,
      fix: `Set ${one ? "it" : names(fit)} at ${points(fit.map((t) => t.own))} pt again, which ${one || fit.length === 1 ? "its box holds" : "their boxes hold"}${wider}`,
      rank: 1,
    },
  ];
}
