// Fields of a Word form, its content controls, that show one answer and store another: the sign of a tick box, a choice
// that is none of its list's, a date, and an answer that still counts as the field's own prompt. One line for each sort.
import { controlsOff, cut, type ControlOff, type Finding } from "@agentic-office/service/ao/check";
import { listed } from "./book-places.ts";
import type { WordLook } from "./parts.ts";

/** Fields, and choices of a list, named one by one; past this many they are counted. */
const NAMED = 3;
const CHOICES = 6;

const by = (o: ControlOff): string => (o.asked === "" ? "" : ` by "${cut(o.asked.replace(/\s*:$/u, ""), 40)}"`);
const some = (words: readonly string[]): string => (words.length > NAMED ? `${words.slice(0, NAMED).join(", ")} and ${words.length - NAMED} more` : listed(words));

function choicesOf(o: ControlOff): string {
  const all = o.holds.split("\n");
  return all.length > CHOICES ? `${all.slice(0, CHOICES).join(", ")} and ${all.length - CHOICES} more` : all.join(", ");
}

const SAID: Readonly<Record<ControlOff["what"], (all: readonly ControlOff[], one: boolean) => Pick<Finding, "at" | "seen" | "fix" | "rank">>> = {
  box: (all, one) => ({
    at: one ? `the tick box${by(all[0] as ControlOff)}` : `${all.length} tick boxes`,
    seen: `${one ? "" : "they show one thing and store another: "}${some(all.map((o) => `${one ? "it" : `the one${by(o)}`} shows ${o.shows} and is stored as ${o.holds}`))}, so a program that reads the form gets the other answer`,
    fix: `Set w14:val of the w14:checked in ${one ? "its" : "each"} w14:checkbox to what the sign shows, 1 for ticked and 0 for empty`,
    rank: 1,
  }),
  choice: (all, one) => ({
    at: "the form",
    seen: some(all.map((o) => `the choice${by(o)} says "${cut(o.shows, 40)}", which its list does not offer (${choicesOf(o)})`)),
    fix: `Write one that ${one ? "it" : "each"} offers, or add a w:listItem for it where it belongs there`,
    rank: 2,
  }),
  day: (all, one) => ({
    at: "the form",
    seen: `${some(all.map((o) => `the date${by(o)} shows "${cut(o.shows, 40)}" and stores ${o.holds}`))}, which a program that reads the form gets`,
    fix: `Set w:fullDate of ${one ? "its" : "each"} w:date to the day shown`,
    rank: 1,
  }),
  prompt: (all, one) => ({
    at: "the form",
    seen: `${some(all.map((o) => `"${cut(o.shows, 40)}"${by(o)}`))} still ${one ? "counts as its field's own prompt, so Word takes the field for one" : "count as their fields' own prompts, so Word takes the fields for ones"} that nobody has filled in`,
    fix: `Take <w:showingPlcHdr/> out of ${one ? "its" : "each"} w:sdtPr, and the prompt's grey off ${one ? "the answer" : "the answers"}`,
    rank: 1,
  }),
};

export function controlsOffFindings({ was, now }: WordLook): Finding[] {
  return [...Map.groupBy(controlsOff(was, now), (o) => o.what)].map(([what, all]) => ({ key: `control ${what}`, ...SAID[what](all, all.length === 1) }));
}
