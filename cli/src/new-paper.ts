// The paper of a file ao new made (new.ts): US Letter until a save finds the language of the text, set in styles.md or
// plain from its words, to be of a country that prints on A4. The save then reads each section's line with A4 in
// Letter's place, so the page, its tables and the receipt go as for a line the agent changed; the receipt says why, and
// the line that sets the other paper. Where nothing tells the country, one receipt says which paper the page is.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import type { NewPage } from "@agentic-office/contracts";
import { languageOfWords, otherScript, paperOfLanguage } from "@agentic-office/service/core";
import { readProperties } from "@agentic-office/service/folder";
import { keepNewPaper, readNewPaper, type Paths } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";

export type Files = ReadonlyMap<string, string>;

/** A section's line whose page is Letter. */
const LETTER =
  /^((?:\{[0-9a-z]{6}\} )?\[)Letter( (?:portrait|landscape)\b[^\]]*\] ⟦(?:section break|end of the document))/gmu;
const END = /^\[([^\]]+)\] ⟦end of the document⟧/mu;
/** The language ao's starter gives a file: a file that still has it may be in any. */
export const STARTER = "en-US";
const NAME: Readonly<Record<NewPage, string>> = { letter: "US Letter", a4: "A4" };
/** Each paper as a section's line names it. */
const WORD: Readonly<Record<NewPage, string>> = { letter: "Letter", a4: "A4" };

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");
const endOf = (files: Files): { readonly path: string; readonly setup: string } | null => {
  for (const [path, text] of files) {
    const setup = isBody(path) ? END.exec(text)?.[1] : undefined;
    if (setup !== undefined) return { path, setup };
  }
  return null;
};
const paperIn = (setup: string | undefined): string | undefined => setup?.split(" ")[0];

/** The text's language as styles.md's last line has it; null where it names none. */
export function languageIn(files: Files): string | null {
  const line = (files.get("styles.md") ?? "").split("\n").findLast((l) => l.startsWith("File properties: "));
  const tag = (line === undefined ? null : readProperties(line))?.language?.split(",")[0]?.trim();
  return tag === undefined || tag === "" ? null : tag;
}

/** The body's words, without anchors, looks and ao's own marks. */
export const wordsIn = (files: Files): string =>
  [...files]
    .flatMap(([path, text]) => (isBody(path) ? text.split("\n") : []))
    .map((l) => l.replace(/^\{[0-9a-z]{6}\}\+? ?/u, "").replace(/^(?:\[[^\]]*\] ?)+|⟦[^⟧]*⟧/gu, ""))
    .join("\n");

/** The paper the text's language or words ask for, and what says so; null where nothing tells its country. */
function asked(files: Files): { readonly paper: NewPage; readonly why: string } | null {
  const tag = languageIn(files);
  // Nobody chose the starter's own.
  const set = tag === null || tag === STARTER ? null : paperOfLanguage(tag);
  if (set !== null) return { paper: set, why: `the file's language is ${tag}` };
  const words = wordsIn(files);
  if (otherScript(words)) return { paper: "a4", why: "its words are in another script than Latin" };
  const spoken = languageOfWords(words);
  const paper = spoken === null ? null : paperOfLanguage(spoken);
  if (spoken === null || paper === null) return null;
  return { paper, why: `its words are ${languageName(spoken)}` };
}

/** A language as English names it. */
export const languageName = (tag: string): string =>
  new Intl.DisplayNames(["en"], { type: "language" }).of(tag) ?? tag;

export interface PaperOfSave {
  /** The body files the save reads with the paper it takes, by path. */
  readonly over: Files;
  /** The receipt's line once the saved file is on this paper; null for none. */
  readonly said: { readonly paper: NewPage; readonly line: string } | null;
  /** Whether the paper stays ao's choice. */
  readonly ours: boolean;
}
const none = (ours: boolean): PaperOfSave => ({ over: new Map(), said: null, ours });

/** What a save of the folder `now`, laid out as `base`, does with the paper of a file ao new made; null for another. */
export function paperOfSave(p: Paths, base: Files, now: Files): PaperOfSave | null {
  const kept = readNewPaper(p);
  if (kept === null) return null;
  const end = endOf(now);
  // A paper the agent wrote is the agent's.
  if (end === null || paperIn(end.setup) !== paperIn(endOf(base)?.setup)) return none(false);
  if (paperIn(end.setup) !== WORD.letter) return none(true);
  const want = asked(now);
  const paper = want?.paper ?? "letter";
  if (paper === "letter" && kept === "said") return none(true);
  const other = paper === "a4" ? "letter" : "a4";
  const why = want?.why ?? "nothing tells the country of its text";
  const setup = end.setup.replace(/^\S+/u, WORD[other]);
  const line = `The page is ${NAME[paper]}, as ${why}: [${setup}] on ${end.path}'s last line makes it ${NAME[other]}.`;
  const over = [...now].flatMap(([path, text]) => {
    const turned = paper === "a4" && isBody(path) ? text.replace(LETTER, "$1A4$2") : text;
    return turned === text ? [] : [[path, turned] as const];
  });
  return { over: new Map(over), said: { paper, line }, ours: true };
}

/** The receipt's line on the paper of the file as saved and laid out again; what the next save goes by is kept. */
export function paperSaid(p: Paths, paper: PaperOfSave | null): string[] {
  if (paper === null) return [];
  if (!paper.ours) keepNewPaper(p, null);
  const body = filesUnder(p.folder).filter(isBody);
  const laid = new Map(body.map((f) => [f, readFileSync(join(p.folder, f), "utf8")] as const));
  if (paper.said === null || paperIn(endOf(laid)?.setup) !== WORD[paper.said.paper]) return [];
  keepNewPaper(p, "said");
  return [paper.said.line];
}
