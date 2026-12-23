// Equations of a Word file that a change wrote anew as one line of letters.
import { cut, flatEquations, listed, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

const NAMED = 2;
const counted = (n: number, one: string): string[] => (n === 0 ? [] : [n === 1 ? `a ${one}` : `${n} ${one}s`]);

export function flatEquationFindings({ was, now }: WordLook): Finding[] {
  const all = was === null ? [] : flatEquations(was, now);
  const [first] = all;
  if (first === undefined) return [];
  const more = all.length - NAMED;
  const named = all.slice(0, NAMED).map((e) => `"${cut(e.text, 60)}"`);
  const had = listed([...counted(first.fractions, "fraction"), ...counted(first.scripts, "raised or lowered part")]);
  return [
    {
      key: `flat equations ${all.map((e) => e.text).join("|")}`,
      at: `${all.length === 1 ? "the equation" : "the equations"} ${more > 0 ? `${named.join(", ")} and ${more} more` : listed(named)}`,
      seen: `${all.length === 1 ? "it was" : "they were"} set with ${all.length === 1 ? had : `${had} in the first`}, and ${all.length === 1 ? "has" : "have"} none now`,
      fix: "Take each as it was in the old file and change only the figures in its m:t texts, so that its m:f and m:sSub parts stay",
      rank: 2,
    },
  ];
}
