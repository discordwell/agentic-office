// Ticks and other signs a PDF sets in ZapfDingbats or Symbol, fonts every viewer brings itself, under the encoding of
// a font of letters: the sign's code then names a letter that the font has not. Viewers that go by the font's own
// codes draw the sign, and those built on Poppler draw nothing (measured on Poppler 24.02, PDFium and MuPDF).
import type { ObjRef } from "@agentic-office/types";
import { walkContent, type Show } from "../../core/pdf/content/walk.ts";
import { inherited, optionBytes } from "../../core/pdf/form/fields.ts";
import { bytesOf, dictOf, nameOf, pdfRef, type ObjectDoc, type PdfValue } from "../../core/pdf/objects/index.ts";
import { at, catalogOf, pageTree } from "../../core/pdf/read/index.ts";
import { contentStreams, formXObjects } from "../../core/pdf/read/pages.ts";
import { lookOf } from "./pdf-looks.ts";

const LETTERS: ReadonlySet<string> = new Set(["WinAnsiEncoding", "MacRomanEncoding"]);
/** The codes that are lost so: any sign of ZapfDingbats, whose names are its own, and of Symbol those of letters and the bullet. */
const LOST: Readonly<Record<string, (code: number) => boolean>> = {
  ZapfDingbats: (code) => code > 32,
  Symbol: (code) => (code >= 65 && code <= 90) || (code >= 97 && code <= 122) || code === 0xb7,
};

/** The name of a sign font the file does not hold and encodes as one of letters; null for any other font. */
function signFont(doc: ObjectDoc, font: PdfValue): string | null {
  const name = nameOf(at(doc, font, "BaseFont")) ?? "";
  if (LOST[name] === undefined || ["FontFile", "FontFile2", "FontFile3"].some((k) => at(doc, at(doc, font, "FontDescriptor"), k) !== null)) return null;
  const encoding = at(doc, font, "Encoding");
  const base = nameOf(encoding) ?? (dictOf(encoding)?.has("Differences") === true ? null : nameOf(at(doc, encoding, "BaseEncoding")));
  return base !== null && LETTERS.has(base) ? name : null;
}

/** The sign fonts so encoded that content sets a sign in. */
function lostIn(doc: ObjectDoc, data: readonly unknown[], resources: PdfValue | null): Set<string> {
  const fonts = new Set<string>();
  const show = ({ state, glyphs }: Show): void => {
    const name = state.font === null || state.mode === 3 ? null : signFont(doc, state.font.entry);
    if (name !== null && glyphs.some((g) => LOST[name]?.(g.code) === true)) fonts.add(name);
  };
  walkContent(doc, data, resources, { show, mark: () => undefined, paint: () => undefined, enters: () => true });
  return fonts;
}

/** Those a note's or a field's look sets, as it stands. */
export function signsLostOn(doc: ObjectDoc, annot: ObjRef): Set<string> {
  const look = lookOf(doc, annot);
  return look === null ? new Set() : lostIn(doc, [look.data], look.resources);
}

/** Whether a code is none of a sign in ZapfDingbats' own encoding. */
const isNoSign = (code: number): boolean => code <= 32 || (code >= 0x7f && code <= 0xa0 && !(code >= 0x80 && code <= 0x8d)) || code === 0xf0 || code === 0xff;

/** Whether all that a field's look draws is codes that ZapfDingbats has no sign for: a viewer that draws the look shows nothing then. */
export function setsNoSign(doc: ObjectDoc, annot: ObjRef): boolean {
  const look = lookOf(doc, annot);
  if (look === null) return false;
  let [codes, draws] = [0, false];
  const show = ({ state, glyphs }: Show): void => {
    const font = state.font?.entry ?? null;
    const isOwn = nameOf(at(doc, font, "BaseFont")) === "ZapfDingbats" && at(doc, font, "Encoding") === null && at(doc, font, "FontDescriptor") === null;
    if (isOwn && glyphs.every((g) => isNoSign(g.code))) codes += glyphs.length;
    else draws = true;
  };
  const other = (): void => void (draws = true);
  walkContent(doc, [look.data], look.resources, { show, mark: () => undefined, paint: other, enters: () => true });
  return codes > 0 && !draws;
}

/**
 * Why Poppler leaves out each tick of a form that asks for its fields to be drawn anew; null where it draws them. It
 * sets them in the font the form's own list names ZaDb: "encoded" as letters, or "absent" from a list that is an object
 * of its own (one written in /DR itself it adds the font to; measured on Poppler 24.02).
 */
export function ticksLostAnew(doc: ObjectDoc): "encoded" | "absent" | null {
  const resources = at(doc, at(doc, catalogOf(doc), "AcroForm"), "DR");
  const font = dictOf(at(doc, resources, "Font"))?.get("ZaDb") ?? null;
  if (font !== null) return signFont(doc, font) === null ? null : "encoded";
  return dictOf(resources)?.get("Font")?.t === "ref" ? "absent" : null;
}

/**
 * The fonts a form lists in an object of its own, by name; null for a form with no such list. Drawing a field anew,
 * Poppler finds the font of its words there or leaves them out; to a list written in /DR itself it adds one of its own
 * (24.02 again).
 */
export function fontsListed(doc: ObjectDoc): ReadonlySet<string> | null {
  const resources = at(doc, at(doc, catalogOf(doc), "AcroForm"), "DR");
  return dictOf(resources)?.get("Font")?.t === "ref" ? new Set(dictOf(at(doc, resources, "Font"))?.keys() ?? []) : null;
}

/**
 * Whether Poppler, drawing a drop-down or a list anew, finds none of its choices chosen: it looks the answer up among
 * them byte by byte (24.02), and pypdf writes in plain letters what LibreOffice's forms list in UTF-16.
 */
export function choiceAnew(doc: ObjectDoc, field: ObjRef, exported: string): boolean {
  const listed = optionBytes(doc, field, exported);
  const chosen = bytesOf(inherited(doc, field, "V"));
  return listed !== null && chosen !== null && Buffer.compare(listed, chosen) !== 0;
}

/** Those a page's own print sets, for each page by its place in the file. */
export const signsLostInPrint = (doc: ObjectDoc): Set<string>[] =>
  pageTree(doc).map((page) => (setsSigns(doc, page.resources) ? lostIn(doc, contentStreams(doc, page).map((s) => doc.decoded(s)), page.resources) : new Set()));

/** Whether such a font is among the resources of a page or of what it draws: only then is it read through. */
const setsSigns = (doc: ObjectDoc, resources: PdfValue | null): boolean =>
  [resources, ...[...formXObjects(doc, resources)].map((ref) => at(doc, pdfRef(ref), "Resources"))].some((r) =>
    [...(dictOf(at(doc, r, "Font"))?.values() ?? [])].some((font) => signFont(doc, font) !== null),
  );
