// A stamp item of pdf.annotate as its op: its pages as keys, its size, and its text checked against what a stamp can
// draw. A file that declares PDF/A refuses it, since its font is not embedded; the rights gate is resolveNotes's. A page
// whose content restores a graphics state it never saved refuses it (stampRefused, with the base's objects): the "q" a
// stamp sets before the page's content would answer that restore and change how the page draws. An unstamp names a
// stamp the turn's base holds.
import {
  endingNumber,
  STAMP_SIZE,
  stampTexts,
  type PdfStampInput,
  type RefusalReason,
} from "@agentic-office/contracts";
import { parsePages, type PageKey, type PdfOp } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import type { PdfModel } from "../read/index.ts";
import { unprintable } from "../notes/printed.ts";
import { ownData } from "./page.ts";
import { balanceOf } from "./walk.ts";

const issue = (
  i: number,
  key: string,
  problem: string,
  expected: string,
  didYouMean: string | null = null,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `items[${i}].${key}`, problem, expected, didYouMean }],
});

type Why = Extract<ReturnType<typeof parsePages>, { readonly ok: false }>["why"];
const WHY: Readonly<Record<Why, (given: string, count: number) => string>> = {
  empty: () => "its pages are empty",
  syntax: (g, n) => `its pages, "${g}", are not page numbers from 1 to ${n}`,
  reversed: (g) => `its pages, "${g}", run backwards`,
  beyond_document: (g, n) => `its pages, "${g}", go past the file's last page, ${n}`,
};

/** The page keys `pages` names: "all", or a list as "1,4,7-9". */
function pagesOf(
  model: PdfModel,
  pages: string,
  i: number,
  key: string,
): PageKey[] | RefusalReason {
  const count = model.pages.length;
  if (pages.trim().toLowerCase() === "all") return model.pages.map((p) => p.key);
  const parsed = parsePages(pages, count);
  if (!parsed.ok)
    return issue(
      i,
      `${key}.pages`,
      WHY[parsed.why](pages, count),
      `all pages, or pages from 1 to ${count}`,
      parsed.didYouMean,
    );
  const numbers = parsed.spans.flatMap((s) =>
    Array.from({ length: s.last - s.first + 1 }, (_, k) => s.first + k),
  );
  return [...new Set(numbers)].sort((a, b) => a - b).flatMap((n) => model.pages[n - 1]?.key ?? []);
}

/** Why a text cannot be a stamp's, or null. */
function unfit(model: PdfModel, s: PdfStampInput, i: number, key: string): RefusalReason | null {
  if (model.meta.pdfa !== null)
    return issue(
      i,
      key,
      `the file declares PDF/A-${model.meta.pdfa}, which needs every font in it embedded, and a stamp's font, Helvetica, is not`,
      "a note whose text opens on screen (a PDF/A file takes no printed note either), or no stamp",
    );
  const missing = unprintable(s.text, false);
  if (missing.length > 0)
    return issue(
      i,
      `${key}.text`,
      `its text holds ${missing.map((c) => `"${c}"`).join(", ")}, which a stamp's font, Helvetica, cannot draw`,
      "the text without them, or a new line of the page's file in pages/, printed in a font that has them,",
    );
  if (/[\r\n]/u.test(s.text))
    return issue(i, `${key}.text`, "its text holds a line break", "one line of text");
  if (s.numbered === true && endingNumber(s.text) === null)
    return issue(
      i,
      `${key}.text`,
      "it is numbered, and its text does not end with a number",
      'a text that ends with the first page\'s number, as "ABC-000101", or no numbered',
    );
  if (s.size !== undefined && (s.size < 4 || s.size > 72))
    return issue(
      i,
      `${key}.size`,
      `its size, ${s.size} pt, is not from 4 to 72 pt`,
      "a size from 4 to 72 pt",
    );
  return null;
}

/**
 * Why a stamp op of a call cannot be printed on the turn's base, `doc` read as `base`: one of its pages restores in
 * its content a graphics state it never saved. Op `i` is item `i` of the call.
 */
export function stampRefused(
  doc: ObjectDoc,
  base: PdfModel,
  ops: readonly PdfOp[],
): RefusalReason | null {
  for (const [i, op] of ops.entries()) {
    if (op.op !== "stamp") continue;
    for (const key of op.stamp.pages) {
      const n = base.pages.findIndex((p) => p.key === key);
      const page = base.pages[n];
      if (page === undefined || !balanceOf(ownData(doc, doc.get(page.ref))).under) continue;
      return issue(
        i,
        "stamp.pages",
        `page ${n + 1}'s content restores a graphics state it never saved, so a stamp printed on it would change how the page draws`,
        `pages without page ${n + 1}`,
      );
    }
  }
  return null;
}

/** The op of a stamp or unstamp item; `base` is the turn's base, whose stamps alone an unstamp takes out. */
export function stampOp(
  model: PdfModel,
  base: PdfModel,
  item: { readonly stamp?: PdfStampInput; readonly unstamp?: PdfStampInput },
  i: number,
): PdfOp | RefusalReason {
  const key = item.stamp !== undefined ? "stamp" : "unstamp";
  const s = item.stamp ?? item.unstamp;
  if (s === undefined) return issue(i, key, "is missing", "a stamp");
  const pages = pagesOf(model, s.pages, i, key);
  if (!Array.isArray(pages)) return pages;
  const bad = key === "stamp" ? unfit(model, s, i, key) : null;
  if (bad !== null) return bad;
  const stamp = {
    pages,
    at: s.at,
    text: s.text,
    numbered: s.numbered ?? false,
    size: s.size ?? STAMP_SIZE,
  };
  if (key === "stamp") return { op: "stamp", stamp };
  const texts = stampTexts(s.text, stamp.numbered, pages.length);
  for (const [k, p] of pages.entries()) {
    const page = base.pages.find((x) => x.key === p);
    const hit = page?.stamps.find((x) => x.at === s.at && x.text === texts[k]);
    const n = base.pages.findIndex((x) => x.key === p) + 1;
    if (hit === undefined)
      return issue(
        i,
        "unstamp",
        `it names "${texts[k] ?? ""}" at the ${s.at} of page ${n}, and the page has no such stamp`,
        "a stamp the file has, as a read lists it",
      );
    if (hit.in === null)
      return issue(
        i,
        "unstamp",
        `it names a stamp on page ${n} that the page draws across two of its content streams, which ao does not cut`,
        "no unstamp: leave it",
      );
  }
  return { op: "unstamp", stamp };
}
