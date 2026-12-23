// Words taken out of a PDF's pages that the file still holds. A program that takes a page out, or blacks words out, and
// then saves what it has in hand leaves the page's old drawing in the file, used by no page: no viewer shows it, and a
// simple program reads it. Certain, since the old page's own bytes stand in the new file. Words that others took the
// place of are not named, a mark that says something was taken out excepted.
import { reachable } from "../../core/pdf/notes/history.ts";
import { arrayOf, refOf, refParts, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { pageTree, resolve, type PageModel, type TextLine } from "../../core/pdf/read/index.ts";
import type { Pairs } from "./pairs.ts";
import { answersLeft } from "./pdf-answers-left.ts";
import { shownOf, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

/** Fewer letters and figures than this are a page number or a mark. */
const FEW = 6;
/** What stands in place of words blacked out: "[REDACTED]", "XXXX", "███". */
const MARK = /^[^\p{L}\p{N}]*(?:redacted|removed|withheld|deleted|geschwärzt|entfernt|caviardé|supprimé|censurado|(\p{L})\1{2,}|)[^\p{L}\p{N}]*$/iu;

const plain = (t: string): string => t.replace(/[^\p{L}\p{N}]+/gu, "");
const wordsOf = (t: string): string[] => t.split(/\s+/u).filter((w) => w !== "");

/** The data of each of a page's content streams as the file stores it. */
function drawings(doc: ObjectDoc, contents: Parameters<typeof resolve>[1]): Uint8Array[] {
  const list = arrayOf(resolve(doc, contents));
  return (list ?? [contents]).flatMap((v) => {
    const ref = refOf(v);
    return ref === null ? [] : [doc.raw(ref)];
  });
}
const pagesOf = (doc: ObjectDoc): Uint8Array[][] => pageTree(doc).map((node) => drawings(doc, node.dict.get("Contents") ?? null));

/** Whether a file holds a stream of these bytes, whatever object it is and whether anything uses it. */
function holderOf(file: Uint8Array): (data: Uint8Array) => boolean {
  const bytes = Buffer.from(file.buffer, file.byteOffset, file.byteLength);
  const starts = new Map<number, number[]>();
  for (let at = bytes.indexOf("stream"); at >= 0; at = bytes.indexOf("stream", at + 6)) {
    const from = at + 6 + (bytes[at + 6] === 13 ? 1 : 0) + 1;
    const length = bytes.indexOf("endstream", from) - from;
    if (length > 0) starts.set(length, [...(starts.get(length) ?? []), from]);
  }
  // The line's end before "endstream" is not of the data, and not every program writes one.
  return (data) => [0, 1, 2].some((end) => (starts.get(data.length + end) ?? []).some((from) => bytes.subarray(from, from + data.length).equals(data)));
}

/** The words a line showed that nothing on the page now stands in place of; "" where other words do. */
function takenOut(line: TextLine, now: PageModel | undefined): string {
  const { rect } = line;
  const half = (rect.bottom - rect.top) / 2;
  const there = (now?.lines ?? []).filter((l) => Math.min(l.rect.bottom, rect.bottom) - Math.max(l.rect.top, rect.top) > half && l.rect.x0 < rect.x1 && rect.x0 < l.rect.x1);
  const left = wordsOf(shownOf(line));
  for (const w of there.flatMap((l) => wordsOf(shownOf(l)))) {
    const k = left.indexOf(w);
    if (k >= 0) left.splice(k, 1);
    else if (!MARK.test(w)) return "";
  }
  return left.join(" ");
}

/** What each page of the new file shows, its letters and figures alone. */
type Shown = ReadonlyMap<PageModel, string>;

interface Left {
  readonly words: readonly string[];
  /** The calls that empty what a form's fields, a bookmark or the tags still lead to, which every program that writes what is in use keeps. */
  readonly calls: readonly string[];
}
const each = (objects: readonly number[], one: (x: string) => string): string => (objects.length === 1 ? `\`${one(String(objects[0]))}\`` : `\`for x in (${objects.join(", ")}): ${one("x")}\``);

/** What stood on the pages, and stands on none now, whose drawing the file still holds. */
function drawingsLeft(was: PdfRead, now: PdfRead, pairs: Pairs<PageModel>, shown: Shown): Left {
  const gone = was.model.pages.map((p) => {
    // Nearly every line stands on its own page still: the other pages are asked for the rest alone.
    const own = pairs.to.get(p);
    const first = own === undefined ? "" : (shown.get(own) ?? "");
    const stands = (words: string): boolean => first.includes(words) || shown.values().some((t) => t.includes(words));
    return p.lines.filter((l) => !stands(plain(shownOf(l)))).map((l) => takenOut(l, own)).filter((t) => t !== "");
  });
  if (gone.every((lines) => plain(lines.join("")).length < FEW)) return { words: [], calls: [] };
  const [olds, news] = [pagesOf(was.doc), pagesOf(now.doc)];
  const held = holderOf(now.doc.bytes);
  const [key, used] = [(d: Uint8Array): string => Buffer.from(d).toString("latin1"), new Set<string>()];
  for (const d of news.flat()) used.add(key(d));
  const left = gone.flatMap((lines, i) => {
    const page = olds[i] ?? [];
    const unused = page.filter((d) => !used.has(key(d)));
    return lines.length > 0 && unused.length > 0 && page.every(held) ? [{ lines, unused }] : [];
  });
  const old = new Set(left.flatMap(({ unused }) => unused.map(key)));
  const led = [...reachable(now.doc)].flatMap((ref) => (now.doc.get(ref)?.t === "stream" && old.has(key(now.doc.raw(ref))) ? [refParts(ref).num] : [])).toSorted((a, b) => a - b);
  return { words: left.flatMap(({ lines }) => lines), calls: led.length === 0 ? [] : [each(led, (x) => `doc.update_stream(${x}, b"")`)] };
}

/** What fields without a box on any page still answer; `P` leads to the page they stood on. */
function formLeft(was: PdfRead, now: PdfRead, shown: Shown): Left {
  const left = answersLeft(was, now).filter(({ words }) => plain(words) !== "" && !shown.values().some((t) => t.includes(plain(words))));
  const objects = left.flatMap((l) => l.objects).toSorted((a, b) => a - b);
  return { words: left.map((l) => l.words), calls: left.length === 0 ? [] : [each(objects, (x) => `[doc.xref_set_key(${x}, k, "null") for k in ("V", "RV", "AP", "P")]`)] };
}

export function leftBehind(was: PdfRead, now: PdfRead, pairs: Pairs<PageModel>): Finding[] {
  if (now.doc.encryption !== null || was.doc.encryption !== null) return [];
  const shown = new Map(now.model.pages.map((p) => [p, plain(p.lines.map(shownOf).join(""))]));
  const [form, drawn] = [formLeft(was, now, shown), drawingsLeft(was, now, pairs, shown)];
  const words = [...form.words, ...drawn.words];
  if (plain(words.join("")).length < FEW) return [];
  const calls = [...drawn.calls, ...form.calls];
  const [is, it] = words.length === 1 ? ["is", "it"] : ["are", "them"];
  return [
    {
      key: "left behind",
      at: "the file",
      seen: `${some(words.map((w) => `"${cut(w)}"`))} ${is} on no page now, and still in the file: no viewer shows ${it}, but anybody who gets the file can read ${it} with a simple program`,
      fix: calls.length > 0
        ? `Its form, its bookmarks or its tags still lead there, so every save keeps ${it}: empty what ${form.words.length > 0 ? "holds" : "drew"} ${it} first (PyMuPDF: ${calls.join(", ")}, then \`doc.save(name, garbage=3)\`)`
        : "Save it without what its pages no longer use (PyMuPDF: `doc.save(name, garbage=3)`, never `saveIncr`; pypdf: `w = PdfWriter(clone_from=name)`, `w.compress_identical_objects()`, `w.write(name)`; or `qpdf old.pdf new.pdf`)",
      rank: 2,
    },
  ];
}
