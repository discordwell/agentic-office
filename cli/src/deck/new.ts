// ao new on a deck: a new deck from the starter the typed tools' doc.create makes (one empty title slide on a master
// of ten layouts, 16:9), or in another deck's look with no slide yet (core/starters/deck-like.ts), laid out as open
// lays out any deck.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { packageParts, pptxLike, pptxStarter, type MadeLikeDeck } from "@agentic-office/service/core";
import { makeLine, oldFile } from "../old-forms.ts";
import { above } from "../open-print.ts";
import type { Asked, Said } from "../verbs.ts";
import { colorsOf } from "./departs.ts";
import { likePath } from "./engine.ts";
import { faintPairs } from "./faint-pairs.ts";
import { alsoFaint } from "./faults.ts";
import { likeTold } from "./like-told.ts";
import { deckOpen } from "./verbs.ts";

/** What PowerPoint saves a deck as: a deck, a template or a show, with macros or without. */
const DECK = /\.(?:pp[st]|pot)[xm]$/iu;

const no = (text: string): Said => ({ exit: 2, text: `ao: ${text}` });

/** Why no look can be taken from `like`, or null. */
function notLike(like: string): string | null {
  if (!existsSync(like)) return `no file ${like}`;
  if (DECK.test(like)) return null;
  const old = oldFile(like);
  return old?.to === ".pptx"
    ? `${like} is ${old.what}: make a deck of it first, ${makeLine(like, old)}, then --like takes that deck`
    : `--like takes a deck (.pptx or .potx) for a new deck, and ${like} is not one`;
}

/** Keeps beside the new deck what of the other's look no layout holds, and the colours that are of that look. */
function keepLike(p: Paths, made: MadeLikeDeck): void {
  if (made.forms.source !== null) writeFileSync(likePath(p), made.forms.source);
  const texts = new Map(packageParts(made.of).map((part) => [part.name as string, part.xml?.text ?? ""] as const));
  const c = { deck: made.was, doc: made.of, xml: (part: string) => texts.get(part) ?? "", pixels: () => null };
  alsoFaint(p, faintPairs(made.was, c, (i) => colorsOf(made.was, i)));
}

export async function deckNew(
  file: string,
  like: string | null,
  asked: Asked,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  if (existsSync(file)) return no(`${file} is there: new makes a file that is not`);
  const why = like === null ? null : notLike(like);
  if (why !== null) return no(why);
  const made = like === null ? null : pptxLike(new Uint8Array(readFileSync(like)));
  if (typeof made === "string") return no(`${like ?? ""} gives no look: ${made}. Nothing was made.`);
  writeFileSync(file, made?.bytes ?? pptxStarter(), { flag: "wx" });
  const opened = await deckOpen(file, asked, false, env);
  const p = pathsOf(file);
  if (made !== null && existsSync(p.state)) keepLike(p, made);
  const what =
    made === null
      ? `Made ${basename(file)}, a new deck of one empty title slide on a master of ten layouts.`
      : likeTold(basename(file), basename(like ?? ""), made);
  return above([what], opened);
}
