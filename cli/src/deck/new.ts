// ao new on a deck: a new deck from the starter the typed tools' doc.create makes (one empty title slide on a master
// of twelve layouts, 16:9), or in another deck's look with no slide yet (core/starters/deck-like.ts), laid out as open
// lays out any deck.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { screenPictures } from "@agentic-office/service/render";
import { DEFAULT_LIMITS, openPackage, packageParts, pptxLike, pptxStarter, type MadeLikeDeck } from "@agentic-office/service/core";
import { readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import { makeLine, oldFile } from "../old-forms.ts";
import { above } from "../open-print.ts";
import { shutBy, shutFile } from "../shut-file.ts";
import type { Asked, Said } from "../verbs.ts";
import { colorsOf } from "@agentic-office/deck/departs";
import { likePath } from "./engine.ts";
import { faintPairs, type FaintShown } from "./faint-pairs.ts";
import { alsoFaint } from "./faults.ts";
import { likeTold } from "./like-told.ts";
import { picturesHere } from "./pictures-here.ts";
import { deckOpen } from "./verbs.ts";

/** What PowerPoint saves a deck as: a deck, a template or a show, with macros or without. */
const DECK = /\.(?:pp[st]|pot)[xm]$/iu;

const no = (text: string): Said => ({ exit: 2, text: `ao: ${text}` });

const noLook = (like: string, why: string): string => `${basename(like)} gives no look: it ${why}. Nothing was made.`;

/** Why no look can be taken from `like`, or null. */
function notLike(like: string): string | null {
  if (!existsSync(like)) return `no file ${like}`;
  if (DECK.test(like)) {
    const shut = shutFile(like);
    return shut === null ? null : noLook(like, shut);
  }
  const old = oldFile(like);
  return old?.to === ".pptx"
    ? `${like} is ${old.what}: make a deck of it first, ${makeLine(like, old)}, then --like takes that deck`
    : `--like takes a deck (.pptx or .potx) for a new deck, and ${like} is not one`;
}

/** The words of the other deck that are hard to read by their colour, which is its look. */
function faintIn(made: MadeLikeDeck): FaintShown {
  const texts = new Map(packageParts(made.of).map((part) => [part.name as string, part.xml?.text ?? ""] as const));
  const c = { deck: made.was, doc: made.of, xml: (part: string) => texts.get(part) ?? "", pixels: () => null };
  return faintPairs(made.was, c, (i) => colorsOf(made.was, i));
}

/** Keeps beside the new deck what of the other's look no layout holds, and the colours that are of that look. */
function keepLike(p: Paths, made: MadeLikeDeck, faint: FaintShown): void {
  if (made.forms.source !== null) writeFileSync(likePath(p), made.forms.source);
  alsoFaint(p, faint.pairs);
}

/** The most time turning a new deck's pictures to screen colours takes: one not turned by then stays as it was. */
const TURNING_MS = 20_000;

/** The new deck with the pictures it takes from the other in screen colours, so that every program shows the same. */
async function inScreenColours(bytes: Uint8Array): ReturnType<typeof screenPictures> {
  let own: ReturnType<typeof pdfiumEngine> | null = null;
  return screenPictures(bytes, () => (own ??= pdfiumEngine()), TURNING_MS).finally(() => own?.close());
}

/** The deck the starter's bytes hold. */
function modelOf(bytes: Uint8Array): DeckModel | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  return read?.ok === true ? read.model : null;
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
  if (made !== null && "reason" in made) return no(noLook(like ?? "", shutBy(like ?? "", made)));
  const shown = made === null ? null : await inScreenColours(made.bytes);
  const bytes = shown?.bytes ?? pptxStarter();
  writeFileSync(file, bytes, { flag: "wx" });
  const opened = await deckOpen(file, asked, false, env);
  const p = pathsOf(file);
  const faint = made === null ? null : faintIn(made);
  if (made !== null && faint !== null && existsSync(p.state)) keepLike(p, made, faint);
  const what =
    made === null || faint === null
      ? `Made ${basename(file)}, a new deck of one empty title slide on a master of twelve layouts.`
      : likeTold(basename(file), basename(like ?? ""), made, { turned: shown?.turned ?? 0, dimmed: faint.dimmed });
  return above([what, ...picturesHere(file, made?.now ?? modelOf(bytes))], opened);
}
