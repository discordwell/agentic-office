// The letters a drawing of a PDF's page would lack, since their font is not in the file: a typeface of this machine is
// lent to PDFium, which draws them with it, and the look says which. What nothing here draws is said beside the page, so
// that nobody takes a blank for the file's own.
import { readFileSync } from "node:fs";
import { dirname } from "node:path";
import type { EngineDoc, LentFace, PdfEngine, Undrawn } from "@agentic-office/contracts";
import { and } from "@agentic-office/service/ao";
import { inPlaceOf } from "@agentic-office/service/core/pdf/print";
import type { Limit } from "../limit.ts";
import { machineFonts, type DiskFonts } from "./machine-fonts.ts";

/** The drawings of one file's pages, and what stands in for its missing fonts in them. */
export interface StandIns {
  /** Of these pages, those whose drawing lacks letters that a typeface lent now has: they are to be drawn again. */
  toDrawAgain(pages: readonly number[]): Promise<readonly number[]>;
  /** What the drawings say: which typeface stands in for which font, and the pages that still lack letters. */
  said(): string[];
}

/** One of a file whose drawings nobody looks into. */
export const NO_STAND_INS: StandIns = { toDrawAgain: () => Promise.resolve([]), said: () => [] };

/** Encodings that fonts' names are written in where they are not in UTF-8. */
const WRITTEN = ["utf-8", "shift_jis", "euc-kr", "gbk", "big5"];
/** A font's name as a reader sees it, of its bytes, a character each. */
function readable(name: string): string {
  const bytes = Uint8Array.from(name, (ch) => ch.charCodeAt(0));
  for (const encoding of WRITTEN)
    try {
      return new TextDecoder(encoding, { fatal: true }).decode(bytes);
    } catch {
      // Not in this one.
    }
  return name;
}

/** The mark before the name of a font of which the file holds a part: one that lacks letters all the same cannot be read. */
const PART = /^[A-Z]{6}\+/u;
const quoted = (names: readonly string[]): string => and(names.map((n) => `"${readable(n).replace(PART, "")}"`));

/** A face for the letters of a font, or for those of them that any typeface here has. */
function lentFor(fonts: DiskFonts, font: string, letters: string): (LentFace & { readonly family: string }) | null {
  const ask = (text: string): ReturnType<DiskFonts["toDraw"]> => {
    if (text === "") return null;
    const like = inPlaceOf(readable(font), text);
    return fonts.toDraw(like) ?? fonts.toDraw({ ...like, families: [] });
  };
  const face = ask(letters) ?? ask([...letters].filter((ch) => fonts.has(ch)).join(""));
  return face === null ? null : { font, file: new Uint8Array(readFileSync(face.path)), start: face.start, family: face.family };
}

/** `file`: the document as it is on disk; `engine`: the one that draws it. */
export function standIns(file: string, engine: PdfEngine, env: NodeJS.ProcessEnv, limit: Limit): StandIns {
  const fonts = machineFonts(dirname(file), env);
  const letters = new Map<string, Set<string>>();
  const lent = new Map<string, LentFace & { readonly family: string }>();
  /** The fonts whose letters a face lent draws, and the letters each page still lacks. */
  const helped = new Set<string>();
  const lacking = new Map<number, readonly Undrawn[]>();
  const left = (): number => Math.max(1, limit.left());
  // Open as long as the engine is: its pages are looked at a few at a time.
  let opened: Promise<EngineDoc | null> | null = null;
  const open = async (): Promise<EngineDoc | null> => {
    const doc = await engine.open(new Uint8Array(readFileSync(file)), left());
    return "refused" in doc ? null : doc;
  };
  const blankOn = async (doc: EngineDoc, pages: readonly number[]): Promise<Map<number, readonly Undrawn[]>> => {
    const out = new Map<number, readonly Undrawn[]>();
    for (const page of pages) {
      const blank = (await doc.undrawn?.(page - 1)) ?? [];
      if (blank.length > 0) out.set(page, blank);
    }
    return out;
  };
  return {
    async toDrawAgain(pages) {
      if (pages.length === 0 || engine.lend === undefined) return [];
      const doc = await (opened ??= open());
      if (doc === null) return [];
      const before = await blankOn(doc, pages);
      for (const [page, blank] of before) {
        lacking.set(page, blank);
        for (const { font, ch } of blank) letters.set(font, (letters.get(font) ?? new Set()).add(ch));
      }
      const named = new Set([...before.values()].flatMap((blank) => blank.map(({ font }) => font)));
      let more = false;
      for (const font of named) {
        const face = lentFor(fonts, font, [...(letters.get(font) ?? [])].join(""));
        const had = lent.get(font);
        if (face === null || (had?.family === face.family && had.start === face.start)) continue;
        lent.set(font, face);
        more = true;
      }
      if (!more) return [];
      await engine.lend([...lent.values()], left());
      const after = await blankOn(doc, [...before.keys()]);
      const better = [...before].filter(([page, blank]) => (after.get(page)?.length ?? 0) < blank.length).map(([page]) => page);
      for (const page of before.keys()) {
        const still = after.get(page) ?? [];
        if (still.length === 0) lacking.delete(page);
        else lacking.set(page, still);
        const of = (all: readonly Undrawn[], font: string): number => all.filter((u) => u.font === font).length;
        for (const font of named) if (of(still, font) < of(before.get(page) ?? [], font)) helped.add(font);
      }
      return better;
    },
    said() {
      const drawn = [...helped].map((font) => `${quoted([font])} is not in the file: its letters are drawn here with "${lent.get(font)?.family ?? ""}".`);
      const blank = [...lacking].sort(([a], [b]) => a - b).map(([page, all]) => {
        const lines = new Set(all.map(({ line }) => line)).size;
        const names = [...new Set(all.map(({ font }) => font))];
        const said = (some: readonly string[], one: string, more: string): string[] => (some.length === 0 ? [] : [`${quoted(some)} ${some.length === 1 ? one : more}`]);
        const parts = names.filter((n) => PART.test(n));
        const out = names.filter((n) => !PART.test(n));
        const why = [
          ...said(parts, "cannot be read in the file", "cannot be read in the file"),
          ...said(out.filter((n) => !lent.has(n)), "is not in the file, and no typeface here has its letters", "are not in the file, and no typeface here has their letters"),
          ...said(out.filter((n) => lent.has(n)), "is not in the file, and the typeface here for it lacks some of its letters", "are not in the file, and the typefaces here for them lack some of their letters"),
        ];
        return `${lines === 1 ? "1 line" : `${lines} lines`} of page ${page} ${lines === 1 ? "lacks" : "lack"} letters in the drawing: ${why.join("; ")}.`;
      });
      return [...drawn, ...blank];
    },
  };
}
