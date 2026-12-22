// What the full form of a guide has after all its lines, for a reader that works best from an example and one step at a
// time: lines of the file in hand changed in the commonest ways, the steps, what to read in a save's answer and what
// to check on a page. Each rule is one plain line. A format gives its own example and checks (its guide-full.ts).

/** One edit as a folder takes it: what it does and where, then its lines as they are written. */
export interface Shown {
  readonly says: string;
  readonly lines: readonly string[];
}
export interface GuideFull {
  /** None: the file has no line to show an edit on, or takes no edit. */
  readonly example: readonly Shown[];
  readonly read: string;
  readonly edit: string;
  readonly look: string;
  /** What to read in a save's answer beside what every format's says. */
  readonly answer: readonly string[];
  /** A page, or a deck's slide. */
  readonly page: "page" | "slide";
  readonly check: readonly string[];
}

/** The words an example has in place of the reader's own; a check asks for none of them left. */
export const NEW_WORDS = "NEW WORDS";

/** `words` with two in their middle changed, the sign after them kept. */
export function wordsChanged(words: string): string {
  const all = words.split(" ");
  const at = Math.max(1, Math.floor(all.length / 2) - 1);
  const sign = /[,.;:]*$/u.exec(all[at + 1] ?? "")?.[0] ?? "";
  return [...all.slice(0, at), `${NEW_WORDS}${sign}`, ...all.slice(at + 2)].join(" ");
}
/** `words` with the first two bold. */
export function firstBold(words: string): string {
  const all = words.split(" ");
  return [`**${all.slice(0, 2).join(" ")}**`, ...all.slice(2)].join(" ");
}

const exampleLines = (example: readonly Shown[]): string[] =>
  example.length === 0
    ? []
    : [
        "",
        `## An example on this file, ${NEW_WORDS} standing for yours`,
        ...example.flatMap((e) => [`${e.says}:`, "```", ...e.lines, "```"]),
      ];

export function fullLines(x: GuideFull): string[] {
  const steps = [
    `Open and read: ${x.read}`,
    `Edit: ${x.edit}`,
    'Save: `ao save "<file>"`. Read its answer to the last line.',
    `Look: ${x.look}`,
    'Mend what the answer and the pictures show, save and look again. When nothing is left: `ao close "<file>"`, then your reply.',
  ];
  const answer = [
    'After "Not saved" the file is as it was; a line under "Not written" is not in it: mend each as it says, and save again.',
    "Each change it lists is one the request asks for, and each thing the request asks for has its change.",
    ...x.answer,
  ];
  return [
    ...exampleLines(x.example),
    "",
    "## One step at a time",
    ...steps.map((s, i) => `${i + 1}. ${s}`),
    "",
    "## What to read in a save's answer",
    ...answer.map((l) => `- ${l}`),
    "",
    `## What to check on each ${x.page}`,
    ...x.check.map((l) => `- ${l}`),
    `- No ${NEW_WORDS}, no empty field, no old name, date or figure left beside a new one.`,
  ];
}
