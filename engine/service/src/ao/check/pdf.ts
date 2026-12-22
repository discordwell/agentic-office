// A PDF as it is now against the PDF as it was: what is gone from the pages that stand, answers that no longer show or
// are empty, words that went under a box or over other words, a page left empty, a signature that no longer holds.
import type { PdfEngine } from "@agentic-office/contracts";
import { namedPdfAnchors } from "../../core/anchors/index.ts";
import { readForm } from "../../core/pdf/form/index.ts";
import { openPdf, pageTree, readPdf, type PageModel, type PdfModel, type TextLine } from "../../core/pdf/read/index.ts";
import { unshownIn } from "../../core/pdf/words/index.ts";
import { pageFile } from "../pdf/pages.ts";
import { unshownFix, unshownSeen } from "../pdf/unshown-words.ts";
import { answers } from "./pdf-answers.ts";
import { boxedFindings } from "./pdf-boxed.ts";
import { pageName, pagesNow, pdfHolding, wordsOn, type PdfRead } from "./pdf-things.ts";
import { cut, goneFrom, goneSaid, some, type Finding } from "./things.ts";

/** The file read for the check, or why it does not open. */
export async function pdfRead(bytes: Uint8Array, engine: PdfEngine): Promise<PdfRead | string> {
  const opened = await openPdf(bytes, engine);
  if (!opened.ok) return "detail" in opened.refusal ? opened.refusal.detail : "it is encrypted, with a password or in a way ao does not read";
  try {
    return { doc: opened.doc, model: await readPdf(opened, { anchors: namedPdfAnchors(), form: readForm, earlier: null }) };
  } finally {
    opened.engine.close();
  }
}

/** Two lines over one another by this share of the lower one's height and of the shorter one's width are read as neither. */
const OVER = { high: 0.4, wide: 0.15 };
/** A line that ends this near the page's edge, in points, while words lie past the edge, is cut there. */
const EDGE = 14;

/** How many letters of a page lie past its edges. */
const outside = (m: PdfModel, p: PageModel | undefined): number =>
  p === undefined ? 0 : m.hidden.reduce((n, h) => (h.fact === "text_outside_crop" && h.page === m.pages.indexOf(p) + 1 ? n + h.chars : n), 0);

/** Letters set over one another in a line, as two lines on one another read: more than a font's own kerning gives. */
const TANGLED = { least: 6, share: 0.2, over: 0.4 };
function tangled(l: TextLine): boolean {
  // The letters of a turned line share their left and right sides.
  if (l.aslant === true || l.dir === 90 || l.dir === 270) return false;
  const letters = l.spans
    .flatMap((s) => [...s.text].map((c, i) => ({ c, x0: s.xs[2 * i] ?? 0, x1: s.xs[2 * i + 1] ?? 0 })))
    .filter((g) => g.c.trim() !== "" && g.x1 > g.x0)
    .toSorted((a, b) => a.x0 - b.x0);
  const over = letters.filter((g, i) => {
    const before = letters[i - 1];
    return before !== undefined && Math.min(before.x1, g.x1) - g.x0 > TANGLED.over * (g.x1 - g.x0);
  }).length;
  return over >= TANGLED.least && over > TANGLED.share * letters.length;
}

const overlaps = (a: TextLine, b: TextLine): boolean => {
  if (a.aslant === true || b.aslant === true) return false;
  const [x, y] = [a.rect, b.rect];
  const high = Math.min(x.bottom, y.bottom) - Math.max(x.top, y.top);
  const wide = Math.min(x.x1, y.x1) - Math.max(x.x0, y.x0);
  return high > OVER.high * Math.min(x.bottom - x.top, y.bottom - y.top) && wide > OVER.wide * Math.min(x.x1 - x.x0, y.x1 - y.x0) && wide > 0;
};
const shown = (l: TextLine): boolean => !l.invisible && l.text.trim() !== "" && l.covered.length === 0;

/** What a line prints for a letter its font has not. */
const BOXES = /[\u25a0\ufffd]{2,}|\w[\u25a0\ufffd]|[\u25a0\ufffd]\w/u;

/** The faults of the lines that are new on a page: over other words, past its edge, letters printed as boxes. */
function newLines(at: string, page: PageModel, old: PageModel | null, cutAt: boolean): Finding[] {
  const had = new Set((old?.lines ?? []).map((l) => l.text));
  const lines = page.lines.filter(shown);
  const fresh = lines.filter((l) => !had.has(l.text));
  const [left, , right] = page.boxes.crop;
  const wide = page.rotate % 180 === 0 ? right - left : page.boxes.crop[3] - page.boxes.crop[1];
  return fresh.flatMap((l): Finding[] => {
    const said = `"${cut(l.text)}"`;
    const one = (key: string, seen: string, fix: string): Finding => ({ key: `${key} ${at} ${l.text}`, at, seen, fix, rank: 1 });
    const beneath = (o: TextLine): boolean => o !== l && overlaps(l, o);
    const under = lines.find(beneath) ?? (tangled(l) ? (old?.lines.find(beneath) ?? l) : undefined);
    return [
      ...(under === undefined ? [] : [one("over", tangled(l) ? `other words are printed over "${cut(under.text)}"` : `${said} is printed over "${cut(under.text)}"`, "Move one of the two clear of the other, or take the old words out")]),
      ...(cutAt && l.dir === 0 && (l.rect.x1 > wide - EDGE || l.rect.x0 < EDGE) ? [one("past", `${said} is cut off at the page's ${l.rect.x1 > wide - EDGE ? "right" : "left"} edge`, "Set it narrower, smaller or on two lines")] : []),
      ...(BOXES.test(l.text) ? [one("boxes", `${said} prints a box for each letter its font has not`, "Set it in a font that has these letters")] : []),
    ];
  });
}

/** Words that something drawn over them hides in part, on a page where they were whole. */
function cutWords(at: string, page: PageModel, old: PageModel | null): Finding[] {
  const wordsIn = (p: PageModel): string[] => p.lines.flatMap((l) => (l.cut ?? []).map((c) => l.text.slice(c.from, c.to).trim())).filter((t) => t.length > 1);
  const had = new Set(old === null ? [] : wordsIn(old));
  const all = wordsIn(page).filter((t) => !had.has(t));
  if (all.length === 0) return [];
  return [{ key: `cut ${at}`, at, seen: `${some(all.map((t) => `"${cut(t, 32)}"`))} ${all.length === 1 ? "is" : "are"} hidden in part by what is drawn over ${all.length === 1 ? "it" : "them"}`, fix: "Make what is drawn there smaller, or move it clear of the words", rank: 1 }];
}

const HIDDEN = {
  covered_text: "lie under what is drawn over them, where anyone can copy them out",
  white_text: "are white on white, where no reader sees them",
} as const;

/** Words hidden on a page that were not. */
function hidden(was: PdfModel | null, now: PdfModel, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const chars = (m: PdfModel | null, page: number, fact: keyof typeof HIDDEN): number =>
    (m?.hidden ?? []).reduce((n, h) => (h.fact === fact && h.page === page ? n + h.chars : n), 0);
  return now.pages.flatMap((p, i) => {
    const old = before(p);
    return (Object.keys(HIDDEN) as (keyof typeof HIDDEN)[]).flatMap((fact): Finding[] => {
      const n = chars(now, i + 1, fact) - (old === undefined || was === null ? 0 : chars(was, was.pages.indexOf(old) + 1, fact));
      if (n <= 0) return [];
      const covered = p.lines.flatMap((l) => l.covered.map((c) => l.text.slice(c.from, c.to).trim())).filter((t) => t !== "");
      const words = fact === "covered_text" && covered.length > 0 ? some(covered.map((t) => `"${cut(t, 32)}"`)) : `${n} characters`;
      const fix = fact === "covered_text" ? "Take the words themselves out of the page, and draw nothing over them" : "Take them out, or set them where they are read";
      return [{ key: `${fact} ${pageName(now, p)}`, at: pageName(now, p), seen: `${words} ${covered.length === 1 ? "lies under what is drawn over it, where anyone can copy it out" : HIDDEN[fact]}`, fix, rank: 1 }];
    });
  });
}

const SCANS: ReadonlySet<PageModel["text"]> = new Set(["scanned", "none"]);

/** A page that shows nothing now, or whose words are a picture of words. */
function emptied(now: PdfModel, p: PageModel, old: PageModel | undefined): Finding[] {
  const at = pageName(now, p);
  if (p.blank && old?.blank !== true) return [{ key: `blank ${at}`, at, seen: "it is empty", fix: "Take the page out, or put back what stood on it", rank: 2 }];
  if (old !== undefined && wordsOn(old) !== "" && !SCANS.has(old.text) && SCANS.has(p.text) && !p.blank)
    return [{ key: `picture ${at}`, at, seen: "its words are a picture now, which nobody can search, copy or have read out", fix: "Write the page from the file as it was, not from a drawing of it", rank: 1 }];
  return [];
}

/** Signatures that held and are broken by what was written after them. */
const broken = (was: PdfModel | null, now: PdfModel): Finding[] =>
  now.signatures.flatMap((s): Finding[] => {
    const held = was?.signatures.find((o) => o.field === s.field);
    if (s.digest !== "broken" || (was !== null && held?.digest === "broken")) return [];
    return [{ key: `signature ${s.field ?? ""}`, at: "the file", seen: `the signature${s.signer === null ? "" : ` of ${s.signer}`} no longer holds, as the file was written again under it`, fix: "Add to the signed file without writing it anew, or have it signed again", rank: 1 }];
  });

/** Words some readers leave blank, but those the page had so. */
function unshown(old: PdfRead | null, read: PdfRead, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const wordsOf = ({ doc, model }: PdfRead) => {
    const [tree, find] = [pageTree(doc), unshownIn(doc)];
    return (p: PageModel) => tree.flatMap((n) => (n.key === p.key ? find(n) : []));
  };
  const [was, now] = [old === null ? () => [] : wordsOf(old), wordsOf(read)];
  return read.model.pages.flatMap((p, i) => {
    const page = before(p);
    const had = new Set((page === undefined ? [] : was(page)).flatMap((u) => u.words));
    return now(p).flatMap((u): Finding[] => {
      const words = u.words.filter((w) => !had.has(w));
      const at = pageName(read.model, p);
      if (words.length === 0) return [];
      return [{ key: `unshown ${at} ${u.font}`, at, seen: unshownSeen({ ...u, words }), fix: unshownFix(pageFile(i + 1, read.model.pages.length)), rank: 1 }];
    });
  });
}

function seen(old: PdfRead | null, read: PdfRead, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const [was, now] = [old?.model ?? null, read.model];
  return [
    ...broken(was, now),
    ...answers(old, read),
    ...unshown(old, read, before),
    ...hidden(was, now, before),
    ...boxedFindings(old, read),
    ...now.pages.flatMap((p) => [...emptied(now, p, before(p)), ...cutWords(pageName(now, p), p, before(p) ?? null), ...newLines(pageName(now, p), p, before(p) ?? null, outside(now, p) > (was === null ? 0 : outside(was, before(p))))]),
  ];
}

export function pdfChange(was: PdfRead, now: PdfRead): Finding[] {
  const pairs = pagesNow(was.model, now.model);
  const before = new Map([...pairs.to].map(([a, b]) => [b, a] as const));
  const here = pdfHolding(was, (p) => pageName(was.model, p));
  const names = (p: PageModel): string => {
    const old = before.get(p);
    return old === undefined ? "" : pageName(was.model, old);
  };
  return [...goneSaid(goneFrom(here, pdfHolding(now, names))), ...seen(was, now, (p) => before.get(p))];
}

export const pdfAlone = (now: PdfRead): Finding[] => seen(null, now, () => undefined);
