// A PDF as it is now against the PDF as it was: what is gone from the pages that stand, answers that no longer show or
// are empty, words that went under a box or over other words, a page left empty, a signature that no longer holds.
import type { PdfEngine, PdfOpenRefusal } from "@agentic-office/contracts";
import { namedPdfAnchors } from "../../core/anchors/index.ts";
import { readForm } from "../../core/pdf/form/index.ts";
import { openPdfToRead, pageTree, readPdf, type PageModel, type PdfModel, type TextLine } from "../../core/pdf/read/index.ts";
import { unshownIn } from "../../core/pdf/words/index.ts";
import { lettersOf } from "../../core/pdf/read/links.ts";
import { unshownFix, unshownSeen } from "../pdf/unshown-words.ts";
import { answers } from "./pdf-answers.ts";
import { boxedFindings, fieldsOver } from "./pdf-boxed.ts";
import { facesMisnamed } from "./pdf-face-names.ts";
import { flattened, unlisted } from "./pdf-flattened.ts";
import { archivalGone, layersShown } from "./pdf-layers.ts";
import { leftBehind } from "./pdf-left-behind.ts";
import { marksAmiss, newlyUnder } from "./pdf-marks.ts";
import { clippedOn, lessClipped } from "./pdf-clipped.ts";
import { crowded } from "./pdf-crowded.ts";
import { overprinted } from "./pdf-overprint.ts";
import { edgeReached, pastEdges, runsPast } from "./pdf-past-edge.ts";
import { facesOf, type Faces } from "./pdf-put-in.ts";
import { pageName, pagesNow, pdfHolding, wordsOn, type PdfRead } from "./pdf-things.ts";
import { picturesUnder } from "./pdf-picture-under.ts";
import { lostOn, takenAlong } from "./pdf-taken-along.ts";
import { withheldOpen } from "./pdf-withheld-open.ts";
import { withheldSaid } from "./pdf-withheld-said.ts";
import { answersGone, cut, goneFrom, goneSaid, some, type Finding } from "./things.ts";

/** Why a file does not open that asks for a password; one whose cipher ao does not read asks for it where PDFium does not open it without. */
export const UNDER_PASSWORD = "it is encrypted, with a password or in a way ao does not read";
const whyShut = (refusal: PdfOpenRefusal): string => {
  if (refusal.reason === "encrypted") return refusal.case === "handler" || refusal.case === "damaged" ? "it is encrypted in a way ao does not read" : UNDER_PASSWORD;
  // A limit of ao's own is no fault of the file.
  return refusal.reason === "too_large" || refusal.reason === "engine_deadline" ? `${refusal.reason}: ${refusal.detail}` : refusal.detail;
};

/** The file read for the check, or why it does not open. `beside`: the other file of the check, read before, whose pages that draw the same are not read again. */
export async function pdfRead(bytes: Uint8Array, engine: PdfEngine, beside: PdfRead | null = null): Promise<PdfRead | string> {
  const { opened, unlocked } = await openPdfToRead(bytes, engine);
  if (!opened.ok) return whyShut(opened.refusal);
  try {
    const model = await readPdf(opened, { anchors: namedPdfAnchors(), form: readForm, beside: beside?.doc ?? null });
    return { doc: opened.doc, model: unlocked ? { ...model, signatures: [] } : model };
  } finally {
    opened.engine.close();
  }
}

/** The letters of the file in the order each page draws them, which tell it from another: far less than the read a check makes. "" where it does not open. */
export async function pdfLetters(bytes: Uint8Array, engine: PdfEngine): Promise<string> {
  const { opened } = await openPdfToRead(bytes, engine);
  if (!opened.ok) return "";
  try {
    const pages = Array.from({ length: opened.engine.pageCount }, (_, i) => i);
    opened.engine.ahead?.(pages);
    const texts: string[] = [];
    for (const page of pages) texts.push((await opened.engine.chars(page)).map((c) => c.ch).join(""));
    return texts.join("\n");
  } finally {
    opened.engine.close();
  }
}

/** How many letters of a page lie past its edges. */
const outside = (m: PdfModel, p: PageModel | undefined): number =>
  p === undefined ? 0 : m.hidden.reduce((n, h) => (h.fact === "text_outside_crop" && h.page === m.pages.indexOf(p) + 1 ? n + h.chars : n), 0);

const shown = (l: TextLine): boolean => !l.invisible && l.text.trim() !== "" && l.covered.length === 0;

/** What a line prints for a letter its font has not: ReportLab the black square of ZapfDingbats, which is a square in any other typeface. */
const BOXES = /[\u25a0\ufffd]{2,}|\w[\u25a0\ufffd]|[\u25a0\ufffd]\w/u;
/** The same on a page that sets full squares beside open ones, "\u25a0\u25a0\u274f" for two parts in three: only those amid letters. */
const AMID = /\ufffd{2,}|\w[\u25a0\ufffd]|[\u25a0\ufffd]\w/u;
const RATED = /\u25a0 ?[\u274f-\u2752\u25a1]/u;
const printsBoxes = (l: TextLine, faceOf: Faces, boxes: RegExp): boolean =>
  boxes.test(l.text) && boxes.test(l.spans.map((s) => (/dingbats/iu.test(faceOf(s.font).name) ? s.text : s.text.replaceAll("\u25a0", " "))).join(""));

/** The fonts that a file need not hold, which programs that draw on a page take by themselves. */
const STANDARD = /^(?:Helvetica|Times|Courier)(?:$|-)/u;
/** PyMuPDF prints a dot, or in a box of text a question mark, for each sign that such a font has not: "·40" for "€40", "·at once·" in quotation marks. */
const DOTS = /(?<=\s)\u00b7(?=[\p{Ll}\p{N}])|(?<=[\p{L}\p{N}])\u00b7(?=\s+\S)/u;
const QUERIES = /(?<=^|\s)\?(?=[\p{L}\p{N}])|(?<=\p{L})\?(?=\p{Ll})/u;
function lostSign(l: TextLine, faceOf: Faces): string | null {
  const isPlain = (sign: string): boolean => l.spans.every((s) => !s.text.includes(sign) || STANDARD.test(faceOf(s.font).name));
  const text = l.text.replace(/\S*[/=@]\S*/gu, " ");
  return DOTS.test(text) && isPlain("\u00b7") ? "\u00b7" : QUERIES.test(text) && isPlain("?") ? "?" : null;
}

/** The faults of the lines that are new on a page: past its edge, letters printed as boxes, signs lost to a dot. */
function newLines(at: string, page: PageModel, old: PageModel | null, cutAt: boolean, faceOf: Faces): Finding[] {
  const had = new Set((old?.lines ?? []).map((l) => l.text));
  const lines = page.lines.filter(shown);
  const fresh = lines.filter((l) => !had.has(l.text));
  const sideOf = edgeReached(page);
  const boxes = lines.some((l) => RATED.test(l.text)) ? AMID : BOXES;
  return fresh.flatMap((l): Finding[] => {
    const said = `"${cut(l.text)}"`;
    const lost = lostSign(l, faceOf);
    const side = cutAt ? sideOf(l) : null;
    const one = (key: string, seen: string, fix: string): Finding => ({ key: `${key} ${at} ${l.text}`, at, seen, fix, rank: 1 });
    return [
      ...(side === null ? [] : [one("past", `${said} is cut off at the page's ${side} edge`, "Set it narrower, smaller or on two lines")]),
      ...(printsBoxes(l, faceOf, boxes) ? [one("boxes", `${said} prints a box for each letter its font has not`, "Set it in a font that has these letters")] : []),
      ...(lost === null ? [] : [one("lostsigns", `${said} prints "${lost}" for signs its font has not`, "Set it in a font that has them (PyMuPDF: `insert_htmlbox`, or `fontname` with a `fontfile`)")]),
    ];
  });
}

/** The words of a text that a stretch of it lies in, each whole: "RISER" for its last letters. */
const wordsAt = (text: string, { from, to }: { readonly from: number; readonly to: number }): string =>
  `${/[\p{L}\p{N}]*$/u.exec(text.slice(0, from))?.[0] ?? ""}${text.slice(from, to)}${/^[\p{L}\p{N}]*/u.exec(text.slice(to))?.[0] ?? ""}`.trim();

/** Words that something drawn over them hides in part, on a page where they were whole. */
function cutWords(at: string, page: PageModel, old: PageModel | null): Finding[] {
  const wordsIn = (p: PageModel): string[] => p.lines.flatMap((l) => (l.cut ?? []).filter((c) => l.text.slice(c.from, c.to).trim().length > 1).map((c) => wordsAt(l.text, c)));
  const had = new Set(old === null ? [] : wordsIn(old));
  const all = wordsIn(page).filter((t) => !had.has(t));
  if (all.length === 0) return [];
  return [{ key: `cut ${at}`, at, seen: `${some(all.map((t) => `"${cut(t, 32)}"`))} ${all.length === 1 ? "is" : "are"} hidden in part by what is drawn over ${all.length === 1 ? "it" : "them"}`, fix: "Make what is drawn there smaller, or move it clear of the words", rank: 1 }];
}

/** Two letters or figures together: a lone one, or a stop, is a mark of a font's or a table's rule. */
const WORDS = /[\p{L}\p{N}]{2}/u;
const plain = (t: string): string => t.replace(/[^\p{L}\p{N}]+/gu, "");

/** So far apart, in points, two letters drawn one on the other may stand. */
const SAME_PLACE = 2;

/** The words of a page that lie under what is drawn over them, but those printed again on top. */
function coveredOn(p: PageModel): string[] {
  const marks = p.marks.filter((m) => m.across && m.under).map((m) => m.text);
  const seen = p.lines.map((l) => ({ l, text: plain(l.text.split("").filter((_, i) => !l.covered.some((c) => i >= c.from && i < c.to)).join("")) }));
  const near = (a: TextLine, b: TextLine): boolean => a.rect.x0 < b.rect.x1 && b.rect.x0 < a.rect.x1 && a.rect.top < b.rect.bottom && b.rect.top < a.rect.bottom;
  // A diagram's program draws the "0..1" of each line that ends at one place, over a white ground, on the one before it.
  const again = (l: TextLine, from: number, to: number): boolean => {
    const beside = p.lines.filter((o) => near(o, l) && Math.abs(o.base - l.base) <= SAME_PLACE).flatMap((o) => lettersOf(o).filter((c) => !c.covered));
    return lettersOf(l).slice(from, to).every((c) => c.ch.trim() === "" || beside.some((o) => o.ch === c.ch && Math.abs(o.x - c.x) <= SAME_PLACE));
  };
  const lines = p.lines.filter((l) => marks.length === 0 || l.aslant !== true).flatMap((l) =>
    l.covered.flatMap(({ from, to }) => {
      const t = l.text.slice(from, to).trim();
      return WORDS.test(t) && !seen.some((o) => near(o.l, l) && o.text.includes(plain(t))) && !again(l, from, to) ? [t] : [];
    }),
  );
  return [...lines, ...marks];
}

/** Fewer letters than this under a box, in a file nobody knows the old one of, are a printer's own correction. */
const HIDES = 5;

/** Words hidden on a page that were not: under a box drawn over them, or white on white. `known`: the file as it was is. */
function hidden(at: string, p: PageModel, old: PageModel | undefined, known: boolean): Finding[] {
  const fresh = (now: readonly string[], was: readonly string[]): string[] => now.filter((t) => !was.includes(t));
  // What is drawn over a line that was hidden before cuts it in new pieces, each of them a part of the old one.
  const had = old === undefined ? [] : coveredOn(old).map(plain);
  const all = coveredOn(p).filter((t) => !had.some((o) => o.includes(plain(t))));
  // A mark that the page never showed is one drawn in the wrong place (pdf-marks.ts), and no words that a box hides.
  const covered = (known || plain(all.join("")).length >= HIDES ? all : []).filter((t) => !known || !newlyUnder(p, old).some((m) => m.text === t));
  const white = fresh(whiteOn(p), old === undefined ? [] : whiteOn(old));
  const [is, it] = covered.length === 1 ? ["lies", "it"] : ["lie", "them"];
  return [
    ...(covered.length === 0 ? [] : [{ key: `covered_text ${at}`, at, seen: `${quoted(covered)} ${is} under what is drawn over ${it}, where anyone can copy ${it} out`, fix: "Take the words themselves out of the page if nobody is to read them; if they are to be read, set what covers them behind them", rank: 1 as const }]),
    ...(white.length === 0 ? [] : [{ key: `white_text ${at}`, at, seen: `${quoted(white)} ${white.length === 1 ? "is" : "are"} white on white, where no reader sees ${white.length === 1 ? "it" : "them"}`, fix: "Take the words out, or set them in a colour that is read there", rank: 1 as const }]),
  ];
}
const quoted = (words: readonly string[]): string => some(words.map((t) => `"${cut(t, 32)}"`));
const whiteOn = (p: PageModel): string[] => p.unseen.flatMap((u) => (u.fact === "white_text" && /\p{L}{3}/u.test(u.text) ? [u.text] : []));

const SCANS: ReadonlySet<PageModel["text"]> = new Set(["scanned", "none"]);

/** Pages past which a blank one in a file nobody knows the old one of is a book's, whose chapters open on the right. */
const SHORT = 12;

/** Whether a page draws more than it did, pictures or shapes: what stood on it before is not its words. */
const drawnSince = (old: PageModel, p: PageModel): boolean =>
  p.images.length > old.images.length || p.images.some((i) => !old.images.some((o) => o.covers >= i.covers * 0.9)) || p.fills.length + p.strokes.length > old.fills.length + old.strokes.length;

/** A page that shows nothing now, or whose words are a picture of words. `known`: the file as it was is. */
function emptied(now: PdfModel, p: PageModel, old: PageModel | undefined, known: boolean): Finding[] {
  const at = pageName(now, p);
  if (p.blank && old?.blank !== true && (known || now.pages.length <= SHORT)) return [{ key: `blank ${at}`, at, seen: "it is empty", fix: "Take the page out, or say in your reply why it is empty", rank: 2 }];
  if (old !== undefined && wordsOn(old) !== "" && !SCANS.has(old.text) && SCANS.has(p.text) && !p.blank && drawnSince(old, p))
    return [{ key: `picture ${at}`, at, seen: "its words are a picture now, which nobody can search, copy or have read out", fix: "Write the page's words as text, not as a drawing of them, unless a picture was asked for, as to keep them from being copied", rank: 1 }];
  return [];
}

/** Signatures that held and are broken by what was written after them; the key that lets a form be saved in Adobe Reader is nobody's. */
const broken = (was: PdfModel | null, now: PdfModel): Finding[] =>
  now.signatures.flatMap((s): Finding[] => {
    const held = was?.signatures.find((o) => o.field === s.field);
    if (s.kind === "usage_rights" || s.digest !== "broken" || (was !== null && held?.digest === "broken")) return [];
    return [{ key: `signature ${s.field ?? ""}`, at: "the file", seen: `the signature${s.signer === null ? "" : ` of ${s.signer}`} no longer holds, as the file was written again under it`, fix: "Add to the signed file without writing it anew, or have it signed again", rank: 1 }];
  });

/** Words some readers leave blank, but those the page had so. */
function unshown(old: PdfRead | null, read: PdfRead, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const wordsOf = ({ doc, model }: PdfRead) => {
    const [tree, find] = [pageTree(doc), unshownIn(doc)];
    return (p: PageModel) => tree.flatMap((n) => (n.key === p.key ? find(n) : []));
  };
  const [was, now] = [old === null ? () => [] : wordsOf(old), wordsOf(read)];
  return read.model.pages.flatMap((p) => {
    const page = before(p);
    const had = new Set((page === undefined ? [] : was(page)).flatMap((u) => u.words));
    return now(p).flatMap((u): Finding[] => {
      const words = u.words.filter((w) => !had.has(w));
      const at = pageName(read.model, p);
      if (words.length === 0) return [];
      return [{ key: `unshown ${at} ${u.font}`, at, seen: unshownSeen({ ...u, words }), fix: unshownFix(null), rank: 1 }];
    });
  });
}

function seen(old: PdfRead | null, read: PdfRead, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const [was, now] = [old?.model ?? null, read.model];
  const misnamed = old === null ? null : facesMisnamed(old, read, before);
  const faceOf = facesOf(read.doc);
  // Letters read wrong stand on one another and past their boxes, where the page draws its words as it did.
  const words = (p: PageModel): Finding[] => {
    if (misnamed?.pages.has(p) === true) return [];
    const [at, old] = [pageName(now, p), before(p)];
    const page = old ?? null;
    const isPast = runsPast(p) && outside(now, p) > (was === null ? 0 : outside(was, old));
    const on = (shown: PageModel): Finding[] => {
      const over = overprinted(at, shown, page, faceOf);
      return [
        ...hidden(at, shown, old, was !== null),
        ...marksAmiss(at, shown, old, was !== null),
        ...(over.length > 0 ? over : crowded(at, shown, page, faceOf)),
        ...cutWords(at, shown, page),
        ...newLines(at, shown, page, isPast, faceOf),
      ];
    };
    const first = on(p);
    if (first.length === 0) return first;
    const shown = lessClipped(p, clippedOn(read.doc, p));
    return shown === p ? first : on(shown);
  };
  return [
    ...(misnamed?.findings ?? []),
    ...broken(was, now),
    ...answers(old, read),
    ...unshown(old, read, before),
    ...boxedFindings(old, read),
    ...fieldsOver(old, read),
    ...now.pages.flatMap((p) => [...emptied(now, p, before(p), was !== null), ...words(p)]),
  ];
}

/** `joined`: `was` is one of several that `now` was joined from. */
export function pdfChange(was: PdfRead, now: PdfRead, joined = false): Finding[] {
  const pairs = pagesNow(was.model, now.model);
  const before = new Map([...pairs.to].map(([a, b]) => [b, a] as const));
  const here = pdfHolding(was, (p) => pageName(was.model, p));
  const names = (p: PageModel): string => {
    const old = before.get(p);
    return old === undefined ? "" : pageName(was.model, old);
  };
  const formless = joined ? [] : unlisted(was, now, pairs.to);
  const flat = formless.length > 0 ? () => true : flattened(was, now, pairs.to);
  const stands = pdfHolding(now, names);
  const gone = [...goneFrom({ ...here, things: here.things.filter((t) => t.kind !== "form field" || !flat(t.same)) }, stands), ...(joined ? [] : answersGone(here, stands))];
  const lost = new Map(joined ? [] : [...pairs.to].map(([o, n]) => [n, lostOn(o, n)] as const));
  const left = leftBehind(was, now, pairs, lost);
  const missed = gone.filter((t) => !((t.kind === "note" || t.kind === "answer" || t.kind === "attachment") && left.told.has(t.words)));
  return [...formless, ...goneSaid(missed, joined), ...pastEdges(was, now, (p) => before.get(p)), ...left.findings, ...takenAlong(now, lost), ...withheldSaid(now, lost), ...picturesUnder(now, lost, (p) => before.get(p)), ...withheldOpen(now, (p) => before.get(p), was), ...layersShown(was, now, (p) => before.get(p)), ...(joined ? [] : archivalGone(was, now, pairs.to.size)), ...seen(was, now, (p) => before.get(p))];
}

export const pdfAlone = (now: PdfRead): Finding[] => seen(null, now, () => undefined);
