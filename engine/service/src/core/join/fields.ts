// The fields of a file joined to others, so that each shows what it showed in its own file: a bookmark or a style it
// names under the name that has now; the pages counted of its own file, not of the joined one; its captions from the
// number they had, but where it runs on in the file before it; its contents of its own headings; and a property of its file, as its title, as the words it showed,
// where the joined file's property says something else.
import { fieldName } from "../wml/index.ts";
import { attr, type Named } from "../wml/names.ts";
import { attributesOf, elementRange, escapeAttribute, escapeText, localName, textContent, TOKEN, type XmlSplice } from "../xml/index.ts";
import { goneAt } from "./theme.ts";

/** What a file's fields are read by. */
export interface FieldNames {
  /** The bookmarks another file took the name of, upper case, each with its name now. */
  readonly bookmarks: ReadonlyMap<string, string>;
  /** The bookmarks that went with the file's title line, upper case: a field of one shows what it showed, as words. */
  readonly gone: ReadonlySet<string>;
  /** The styles that came under another name, lower case, each with that name. */
  readonly styles: ReadonlyMap<string, string>;
  /** The bookmark around the whole file, made where a table of contents asks for it. */
  readonly whole: () => string;
  /** The code that counts the file's own pages, null where none can. */
  readonly pages: () => string | null;
  /** The captions the files before it count, by their identifier, lower case; `counts` those of this one, as they are met. */
  readonly counted: ReadonlySet<string>;
  readonly counts: Set<string>;
  /** Its captions count on from those of the files before it (counts-on.ts), as its pages do. */
  readonly runsOn: boolean;
  /** The captions that count on so, as their fields name them, by their identifier. */
  readonly goOn: Map<string, string>;
  /** Whether a property field shows the same in the joined file. */
  readonly keeps: (name: string, code: string) => boolean;
}

/** What became of a field: its new code, its result alone, or null for as it was. */
type Change = { readonly code: string } | "words" | null;

/** Fields that show a property of the file itself, or what a program knows of it. */
const PROPERTY = new Set(
  "TITLE SUBJECT AUTHOR KEYWORDS COMMENTS LASTSAVEDBY DOCPROPERTY INFO CREATEDATE SAVEDATE PRINTDATE EDITTIME REVNUM NUMWORDS NUMCHARS TEMPLATE DOCVARIABLE".split(" "),
);
/** Fields whose words name no bookmark. */
const NO_BOOKMARK = new Set(["SEQ", "STYLEREF", ...PROPERTY]);
/** The names a code starts with (17.16.5); any other first word is the bookmark a REF without its name shows. */
const NAMES = new Set(
  "ADDRESSBLOCK ADVANCE ASK AUTONUM AUTONUMLGL AUTONUMOUT AUTOTEXT AUTOTEXTLIST BARCODE BIBLIOGRAPHY CITATION COMPARE DATABASE DATE DDE DDEAUTO DISPLAYBARCODE EMBED EQ FILENAME FILESIZE FILLIN FORMCHECKBOX FORMDROPDOWN FORMTEXT GOTOBUTTON GREETINGLINE HYPERLINK IF INCLUDEPICTURE INCLUDETEXT INDEX LINK LISTNUM MACROBUTTON MERGEBARCODE MERGEFIELD MERGEREC MERGESEQ NEXT NEXTIF NOTEREF NUMPAGES PAGE PAGEREF PRINT PRIVATE QUOTE RD REF SECTION SECTIONPAGES SEQ SET SKIPIF STYLEREF SYMBOL TA TC TIME TOA TOC USERADDRESS USERINITIALS USERNAME XE".split(" "),
);
const WORD = /"((?:[^"\\]|\\.)*)"|([^\s"\\]+)/gu;

/** Each word of a code, quoted or bare, given through `to` but the field's own name; undefined leaves it. */
function eachWord(code: string, to: (word: string) => string | undefined): string {
  return code.replace(WORD, (all: string, quoted: string | undefined, bare: string | undefined, at: number) => {
    const names = code.slice(0, at).trim() === "" && NAMES.has(all.toUpperCase());
    const now = names ? undefined : to(quoted ?? bare ?? "");
    return now === undefined ? all : quoted === undefined && !/\s/u.test(now) ? now : `"${now}"`;
  });
}

function contents(code: string, by: FieldNames): string {
  const own = /\\b\b/u.test(code) ? code : `${code.trimEnd()} \\b ${by.whole()} `;
  const levels = /\\o\b/u.test(code) && !/\\u\b/u.test(code);
  // Word's \o takes the built-in headings alone; \u takes a heading that came under a name of the file's own.
  const renamed = [...by.styles.keys()].some((s) => /^heading [1-9]$/u.test(s));
  return levels && renamed ? `${own.trimEnd()} \\u ` : own;
}

/** A caption's number starts where it did in its own file, where a file before it counts the same captions. */
function caption(code: string, shown: string, by: FieldNames): string {
  const named = /^\s*SEQ\s+("[^"]+"|[^\s\\]+)/iu.exec(code)?.[1]?.replaceAll('"', "") ?? "";
  const id = named.toLowerCase();
  if (id === "" || by.counts.has(id)) return code;
  by.counts.add(id);
  if (!by.counted.has(id)) return code;
  if (by.runsOn) by.goOn.set(id, named);
  if (by.runsOn || /\\[rch]\b/iu.test(code)) return code;
  return `${code.trimEnd()} \\r ${/^\d+$/u.test(shown.trim()) ? shown.trim() : "1"} `;
}

/** What a field of the code `code` that shows `shown` becomes. */
export function recoded(code: string, shown: string, by: FieldNames): Change {
  const name = fieldName(code);
  if (PROPERTY.has(name)) return by.keeps(name, code) ? null : "words";
  if (name === "NUMPAGES") {
    const pages = by.pages();
    return pages === null ? null : { code: code.replace(/NUMPAGES/iu, pages) };
  }
  if (by.gone.size > 0 && !NO_BOOKMARK.has(name) && name !== "TOC" && [...code.matchAll(WORD)].some((m) => by.gone.has((m[1] ?? m[2] ?? "").toUpperCase()))) return "words";
  let now = code;
  if (name === "TOC") now = contents(code, by);
  if (name === "SEQ") now = caption(code, shown, by);
  if (name === "STYLEREF") now = eachWord(code, (w) => by.styles.get(w.toLowerCase()));
  if (!NO_BOOKMARK.has(name)) now = eachWord(now, (w) => by.bookmarks.get(w.toUpperCase()));
  return now === code ? null : { code: now };
}

interface Open {
  readonly begin: number;
  separate: number;
  /** The tokens of its code's text, none of a field inside it. */
  readonly codes: number[];
  nested: boolean;
}

function complex(n: Named, f: Open, end: number, by: FieldNames): XmlSplice[] {
  const pieces = f.codes.map((c) => textContent(n.t, c));
  const code = pieces.join("");
  let shown = "";
  for (let i = f.separate; i >= 0 && i < end; i++) if (n.name[i] === "w:t") shown += textContent(n.t, i);
  // A code with a field in it is read piece by piece: only a bookmark named whole in one piece is renamed.
  const change = f.nested && fieldName(code) !== "TOC" ? null : recoded(code, shown, by);
  if (change === "words") return f.separate < 0 ? [] : [f.begin, ...f.codes, f.separate, end].map((i) => goneAt(n, i));
  const texts = change === null ? pieces.map((p) => (f.nested ? eachWord(p, (w) => by.bookmarks.get(w.toUpperCase())) : p)) : [change.code];
  return f.codes.flatMap((c, k): XmlSplice[] => {
    const now = texts[k] ?? "";
    const inside = { from: n.t.start[c + 1] ?? 0, to: n.t.start[n.t.pair[c] ?? c] ?? 0 };
    return now === pieces[k] || n.t.kind[c] === TOKEN.empty ? [] : [{ ...inside, text: escapeText(now) }];
  });
}

function simple(n: Named, i: number, by: FieldNames): XmlSplice[] {
  const code = attr(n, i, "w", "instr") ?? "";
  const change = recoded(code, textContent(n.t, i), by);
  if (change === null) return [];
  if (change === "words") {
    const { from, to } = elementRange(n.t, i);
    if (n.t.kind[i] === TOKEN.empty) return [{ from, to, text: "" }];
    const inner = [n.t.start[i + 1] ?? from, n.t.start[n.t.pair[i] ?? i] ?? to] as const;
    return [{ from, to: inner[0], text: "" }, { from: inner[1], to, text: "" }];
  }
  const a = attributesOf(n.t, i).find((x) => localName(x.name) === "instr");
  return a === undefined ? [] : [{ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(change.code) }];
}

/** The splices that give a part's fields what they show in the joined file. */
export function fieldSplices(n: Named, by: FieldNames): XmlSplice[] {
  const out: XmlSplice[] = [];
  const stack: Open[] = [];
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i];
    const top = stack.at(-1);
    if (name === "w:fldSimple") out.push(...simple(n, i, by));
    if ((name === "w:instrText" || name === "w:delInstrText") && top !== undefined && top.separate < 0) top.codes.push(i);
    if (name !== "w:fldChar") continue;
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") {
      if (top !== undefined && top.separate < 0) top.nested = true;
      stack.push({ begin: i, separate: -1, codes: [], nested: false });
    } else if (type === "separate" && top !== undefined) top.separate = i;
    else if (type === "end" && top !== undefined) {
      stack.pop();
      out.push(...complex(n, top, i, by));
    }
  }
  return out;
}
