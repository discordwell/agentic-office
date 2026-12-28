// check: what a person would want to know of a file before it leaves the house, found by its format.
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck as deckIn } from "@agentic-office/service/core/pml";
import { bookReady } from "../book/open.ts";
import { formatOf } from "../by-format.ts";
import { called, notBytes } from "../called.ts";
import { readDeck } from "../deck/read.ts";
import { openedFile } from "../file.ts";
import type { Format, Refused } from "../types.ts";
import { foundSince, LIMIT_MS } from "./against.ts";
import { bookHolds } from "./book.ts";
import { deckHolds } from "./deck.ts";
import { misfitsFound } from "./deck-fits.ts";
import { offOwnRules } from "./own-rules.ts";
import { pdfHolds } from "./pdf.ts";
import type { Checked, CheckOptions, Held } from "./types.ts";
import { wordHolds } from "./word.ts";

async function deckIs(file: Uint8Array): Promise<readonly Held[] | Refused> {
  const read = await readDeck(file, {});
  if (!read.ok) return read;
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  const model = opened.ok ? deckIn(opened.doc) : null;
  if (!opened.ok || model?.ok !== true) throw new Error("a deck that was read does not open");
  // The slides stand in one order in both.
  const slides = new Map(model.model.slides.map((s, k) => [String(s.part), read.facts.slides[k]?.slideId ?? -1] as const));
  return deckHolds(opened.doc, read, slides);
}

const HOLDS: Readonly<Record<Format, (file: Uint8Array) => Promise<readonly Held[] | Refused>>> = {
  word: async (file) => {
    const opened = await openedFile(file);
    return opened.ok ? wordHolds(opened.file) : { ok: false, refused: [opened.refused] };
  },
  workbook: async (file) => {
    const opened = await bookReady(file);
    return opened.ok ? bookHolds(opened.book) : { ok: false, refused: [opened.refused] };
  },
  deck: deckIs,
  pdf: async (file) => {
    const held = await pdfHolds(file);
    return "code" in held ? { ok: false, refused: [held] } : held;
  },
};

/** What a file of any format holds, or why it does not read. */
export async function holdsOf(file: Uint8Array): Promise<{ readonly ok: true; readonly format: Format; readonly holds: readonly Held[] } | Refused> {
  const format = formatOf(file) ?? "word";
  const holds = await HOLDS[format](file);
  return "ok" in holds ? holds : { ok: true, format, holds };
}

/** What the file holds beside what its reader sees, as data and without advice. Nothing is changed. */
export async function check(file: Uint8Array, options: CheckOptions = {}): Promise<Checked | Refused> {
  const { against, limitMs } = (options as CheckOptions | null) ?? {};
  return notBytes({ file }) ?? called("check", options, [file, against], (its, before) => checked(its, before, limitMs));
}

async function checked(file: Uint8Array, against: Uint8Array | undefined, limitMs: number | undefined): Promise<Checked | Refused> {
  const held = await holdsOf(file);
  if (!held.ok) return held;
  if (against === undefined) return { ...held, found: held.format === "deck" ? misfitsFound(file) : [], notes: [] };
  const since = await foundSince(file, held.format, against, limitMs);
  if ("ok" in since) return since;
  if (held.format !== "workbook") return { ...held, ...since };
  const own = await offOwnRules(file, against, limitMs ?? LIMIT_MS);
  return { ...held, found: [...since.found, ...own.found], notes: [...since.notes, ...own.notes] };
}
