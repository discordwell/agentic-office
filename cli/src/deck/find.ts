// ao find on a deck: every place the file holds some words. The folder's lines first (a slide's pieces, notes, alt
// text and chart lines, their anchors aside), each with its file and line; then what the folder does not show: a
// chart's data past its lines, a chart's own workbook by cell, the file's other properties, and any other part (a
// layout, a master, a comment). A figure is found with or without its separators and sign, and a space, a no-break
// space and ⍽ are one.
import { existsSync, readFileSync } from "node:fs";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partBytes,
  relationshipsOf,
  type PackagePart,
} from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { pathsOf } from "@agentic-office/host/state";
import type { Said } from "../verbs.ts";
import { folderNow, readBase } from "./folder.ts";

const spaced = (s: string): string => s.replace(/[⍽ ]/gu, " ").toLowerCase();

const ANCHOR = /\{[a-z0-9]{6}\}/gu;

/** The forms of the words a match is: as typed, and a figure's bare digits. */
function formsOf(words: string): string[] {
  const typed = spaced(words.trim());
  const figure = /\d/u.test(typed) && /^[£$€¥]?\s*-?[\d.,\s]+%?$/u.test(typed);
  const bare = typed.replace(/[£$€¥,\s%]/gu, "");
  return figure && bare !== typed ? [typed, bare] : [typed];
}

const hits = (text: string, forms: readonly string[]): boolean =>
  forms.some((f) => spaced(text).includes(f));

/** A long text cut to the stretch around its first match. */
function around(text: string, forms: readonly string[]): string {
  const t = text.trim();
  const at = Math.max(0, ...forms.map((f) => spaced(t).indexOf(f)));
  if (t.length <= 100) return t;
  const from = Math.max(0, at - 40);
  return `${from > 0 ? "…" : ""}${t.slice(from, from + 100)}${from + 100 < t.length ? "…" : ""}`;
}

const ENTITY: Readonly<Record<string, string>> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};
const decoded = (s: string): string =>
  s.replace(/&(#x?[\da-f]+|\w+);/giu, (m, e: string) => {
    if (e.startsWith("#x") || e.startsWith("#X"))
      return String.fromCodePoint(parseInt(e.slice(2), 16));
    if (e.startsWith("#")) return String.fromCodePoint(Number(e.slice(1)));
    return ENTITY[e] ?? m;
  });

/** An XML part's text, a line a paragraph or value. */
const textOf = (xml: string): string[] =>
  decoded(
    xml.replace(/<\/(?:a:p|c:v|c:pt|t|si|p:text|vt:lpwstr)>/gu, "\n").replace(/<[^>]*>/gu, ""),
  )
    .split("\n")
    .filter((l) => l.trim() !== "");

/** A workbook's cells that hold the words, as Sheet!A1 and the value. */
function bookCells(bytes: Uint8Array, forms: readonly string[]): string[] {
  const pkg = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!pkg.ok) return [];
  const parts = packageParts(pkg.doc);
  const shared = textOf(parts.find((x) => x.name.endsWith("sharedStrings.xml"))?.xml?.text ?? "");
  const out: string[] = [];
  parts
    .filter((x) => /\/worksheets\/[^/]+\.xml$/u.test(x.name))
    .forEach((x, i) => {
      const cells = (x.xml?.text ?? "").matchAll(
        /<c r="([A-Z]+\d+)"([^>]*)>(?:<f[^>]*>[^<]*<\/f>|<f[^>]*\/>)?<v>([^<]*)<\/v>/gu,
      );
      for (const [, ref, attrs, v] of cells) {
        const value = /t="s"/u.test(attrs ?? "") ? (shared[Number(v)] ?? "") : decoded(v ?? "");
        if (hits(value, forms)) out.push(`sheet ${i + 1} ${ref ?? ""} ${JSON.stringify(value)}`);
      }
    });
  return out;
}

/** Where each part sits: a slide's and its notes' parts by the slide's number, and each chart part and workbook
 * part a chart reads by the slide's file. */
function placesOf(
  doc: OpenDocument,
  files: readonly string[],
): { charts: Map<string, string>; slides: Map<string, string> } {
  const charts = new Map<string, string>();
  const slides = new Map<string, string>();
  const deck = readDeck(doc);
  if (!deck.ok) return { charts, slides };
  deck.model.slides.forEach((s, i) => {
    const file = files[i] ?? `slide ${i + 1}`;
    slides.set(s.part, `slide ${i + 1}`);
    for (const r of relationshipsOf(doc, s.part)) {
      if (r.part === null) continue;
      if (r.type.endsWith("/notesSlide")) slides.set(r.part, `the notes of slide ${i + 1}`);
      if (!r.type.endsWith("/chart")) continue;
      charts.set(r.part, file);
      for (const b of relationshipsOf(doc, r.part))
        if (b.part !== null && b.type.endsWith("/package")) charts.set(b.part, file);
    }
  });
  return { charts, slides };
}

/** A slide part's words and alt text, a line a paragraph or a picture's description. */
const slideText = (xml: string): string[] => [
  ...textOf(xml),
  ...[...xml.matchAll(/\sdescr="([^"]*)"/gu)]
    .map(([, d]) => decoded(d ?? ""))
    .filter((d) => d.trim() !== ""),
];

/** The properties deck.md shows, which the folder's own lines find. */
const SHOWN_PROPS = /^(?:[\w.-]+:)?(?:title|creator|language)$/u;

function propertyHits(part: PackagePart, forms: readonly string[], folder: boolean): string[] {
  const props = (part.xml?.text ?? "").matchAll(/<([\w:]+)(?:\s[^>]*)?>([^<]+)<\/\1>/gu);
  return [...props].flatMap(([, name, value]) =>
    (folder && SHOWN_PROPS.test(name ?? "")) || !hits(decoded(value ?? ""), forms)
      ? []
      : [
          `- the file's ${name ?? ""} property (${part.name}, not in the folder): ${JSON.stringify(around(decoded(value ?? ""), forms))}`,
        ],
  );
}

/** The parts the folder does not show that hold the words; with no folder, the slides and notes too. */
function partHits(
  bytes: Uint8Array,
  forms: readonly string[],
  shownIn: (file: string) => boolean,
  files: readonly string[] | null,
): string[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return [];
  const { charts, slides } = placesOf(opened.doc, files ?? []);
  // What the package itself names beside the deck: the parts of its properties, whatever each is called.
  const properties = new Set(relationshipsOf(opened.doc, null).map((r) => r.part));
  const out: string[] = [];
  for (const part of packageParts(opened.doc)) {
    const name = part.name;
    if (name.endsWith(".rels")) continue;
    // The folder shows a slide's and its notes' words and alt text, and every chart's words.
    if (/^\/ppt\/(?:slides|notesSlides)\/[^/]+\.xml$/u.test(name)) {
      const lines =
        files === null ? slideText(part.xml?.text ?? "").filter((l) => hits(l, forms)) : [];
      const said = lines.map((l) => JSON.stringify(around(l, forms))).join("; ");
      if (lines.length > 0) out.push(`- ${slides.get(name) ?? name} (${name}): ${said}`);
      continue;
    }
    const slide = charts.get(name);
    if (name.endsWith(".xlsx")) {
      const b = partBytes(opened.doc, name);
      const cells = b?.ok === true ? bookCells(b.bytes, forms) : [];
      if (cells.length > 0)
        out.push(
          `- the own workbook of a chart on ${slide ?? "a slide"} (${name}): ${cells.join("; ")}`,
        );
      continue;
    }
    if (part.xml === null) continue;
    if (properties.has(name)) {
      out.push(...propertyHits(part, forms, files !== null));
      continue;
    }
    const lines = textOf(part.xml.text).filter((l) => hits(l, forms));
    if (lines.length === 0) continue;
    // A chart whose slide's file already shows the words is found there.
    if (slide !== undefined && shownIn(slide)) continue;
    const where =
      slide === undefined
        ? `${name} (not in the folder)`
        : files === null
          ? `a chart on ${slide} (${name})`
          : `the data of a chart on ${slide} (${name}), past what its lines show`;
    out.push(`- ${where}: ${lines.map((l) => JSON.stringify(around(l, forms))).join("; ")}`);
  }
  return out;
}

export function deckFind(file: string, words: string): Said {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  if (words.trim() === "") return { exit: 2, text: "ao find: give the words to find" };
  const forms = formsOf(words);
  const base = readBase(p);
  const folder = base === null ? new Map<string, string>() : folderNow(p);
  const shown: string[] = [];
  for (const [path, text] of [...folder].sort(([a], [b]) => a.localeCompare(b)))
    text.split("\n").forEach((l, i) => {
      // deck.md's slide list repeats the slides' titles: only its properties are its own.
      const own = path !== "deck.md" || /^(?:title|author|language):/u.test(l);
      // A line's anchors name its pieces; the words are what it says.
      const said = l.replace(ANCHOR, "");
      if (own && hits(said, forms)) shown.push(`- ${path} line ${i + 1}: ${around(l, forms)}`);
    });
  const files = base?.slides.map((s) => s.file) ?? null;
  const shownIn = (f: string): boolean => shown.some((l) => l.startsWith(`- ${f} `));
  const parts = partHits(new Uint8Array(readFileSync(p.file)), forms, shownIn, files);
  const all = [...shown, ...parts];
  const asked = forms.length > 1 ? `"${words.trim()}" (or ${forms[1] ?? ""})` : `"${words.trim()}"`;
  const unread =
    base === null
      ? [
          `${p.name} has no folder, so the file's own parts were searched: ao open lays out its lines, which find then names by file and line.`,
        ]
      : [];
  if (all.length === 0)
    return {
      exit: 0,
      text: [
        `${asked} is nowhere in ${p.name}: its slides, notes, alt text, charts and their workbooks, properties and other parts were searched.`,
        ...unread,
      ].join("\n"),
    };
  return {
    exit: 0,
    text: [
      `${asked} in ${p.name}: ${all.length} place${all.length === 1 ? "" : "s"}`,
      ...all,
      ...unread,
    ].join("\n"),
  };
}
