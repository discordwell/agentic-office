// A page list's receipt in a reader's words: the page count first, always; where each run of pages came from; then
// what went with the pages, and each thing that did not, named and never implied.
import type { PagesFacts, PagesFileFacts } from "@agentic-office/contracts";

const plural = (n: number, one: string, many = `${one}s`): string =>
  `${n} ${n === 1 ? one : many}`;
export const span = (first: number, last: number): string =>
  first === last ? `page ${first}` : `pages ${first}-${last}`;
const quoted = (name: string): string => `"${name}"`;
/** "a", "a and b", "a, b and c". */
export const listed = (xs: readonly string[]): string =>
  xs.length <= 1 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The first line of every page list's receipt; `size` the file's, where the receipt gives it. */
export const countLine = (name: string, count: number, size: string | null = null): string =>
  `${name}: ${plural(count, "page")}${size === null ? "" : `, ${size}`}.`;

/** What came with one file's pages, or null when nothing did. */
function cameWith(f: PagesFileFacts, of: string): string | null {
  const parts = [
    f.fields === 0
      ? ""
      : `${plural(f.fields, "form field")} with ${f.fields === 1 ? "its value" : "their values"}`,
    f.notes === 0 ? "" : plural(f.notes, "note"),
    f.links === 0 ? "" : plural(f.links, "link"),
    f.bookmarks === 0 ? "" : plural(f.bookmarks, "bookmark"),
    f.layers.count === 0 ? "" : plural(f.layers.count, "layer"),
  ].filter((x) => x !== "");
  return parts.length === 0 ? null : `from ${of}, ${listed(parts)}`;
}

const labelsSaid = ({ first, last }: NonNullable<PagesFileFacts["labels"]>, of: string, result: string): string =>
  first === last
    ? `the page label ${of}, by which a viewer called its page here ${quoted(first)}: a viewer numbers the pages of ${result} from 1`
    : `the page labels ${of}, by which a viewer called its pages here ${quoted(first)} to ${quoted(last)}: a viewer numbers the pages of ${result} from 1`;

/** The things of one file that did not come, each named. */
function leftOut(f: PagesFileFacts, of: string, result: string): string[] {
  const name = f.file === null ? result : quoted(f.file);
  return [
    ...f.signatures.map(
      (s) =>
        `the signature in the field "${s.field}" ${of}${s.signer === null ? "" : `, signed by ${s.signer}`}: a signature covers its own file only, so that field and its box are left out`,
    ),
    // An attached file's bookmark to a page not brought in was never asked for: only the file's own are named.
    ...(f.file === null ? f.droppedBookmarks : []).map(
      (t) => `the bookmark "${t}" ${of}, whose page is not in ${result}`,
    ),
    ...f.listedAgain.map((n) => `page ${n} ${of} the second time that file lists it`),
    ...(f.labels === null ? [] : [labelsSaid(f.labels, of, result)]),
    ...(f.droppedLinks === 0
      ? []
      : [`${plural(f.droppedLinks, "link")} ${of} to a page that is not in ${result}`]),
    ...(f.scripts ? [`the scripts ${of}, which ran on its document`] : []),
    ...(f.attachments === 0
      ? []
      : [`${plural(f.attachments, "file")} attached to ${name}, as files, not pages`]),
    ...(f.secondLayer ? [`the second layer (XFA) of the form ${of}; its fields came`] : []),
  ];
}

/** A brought file's bookmarks that run a script or open a file, which ao carries and cannot follow; [] for none. */
function actingLines(f: PagesFileFacts, of: string): string[] {
  if (f.file === null || f.actingBookmarks.length === 0) return [];
  const each = f.actingBookmarks.map(({ title, file }) =>
    file === null
      ? `${quoted(title)} runs a script`
      : `${quoted(title)} opens ${file === "" ? "another file" : `the file ${quoted(file)}`}`,
  );
  const files = f.actingBookmarks.some((b) => b.file !== null);
  return [
    `Bookmarks ${of} that open no page: ${listed([...new Set(each)])}. They came as they were${files ? "; a file they open did not come" : ""}.`,
  ];
}

/** Who has a renamed field's name in the result. */
function takenSaid(by: PagesFileFacts["renamed"][number]["takenBy"], f: PagesFileFacts, result: string): string {
  if ("read" in by) return `the field ${quoted(by.read)} is computed from a field of its name that is not in ${result}`;
  if (by.file === null) return `${result} has a field of that name itself`;
  // A file one of whose pages is listed again has a part of its own for it.
  return by.file === f.file ? `another field in ${result} has its name` : `${quoted(by.file)} has a field of that name too`;
}

/** Whose the `n` fields are that a total of another file finds by the names it reads; `file`: null for the result's own. */
function nowRead(n: number, file: string | null, of: string, result: string): string {
  const [those, are] = n === 1 ? ["that", `the field of that name in ${result} is`] : ["those", `the fields of those names in ${result} are`];
  return file === null ? `${are} its own, not ${those} ${of}` : `${are} now ${those} of ${quoted(file)}`;
}

/** The scripts that may not go on as they did in their own file, each with the field or page it sits on. */
function scriptLines(f: PagesFileFacts, of: string, result: string): string[] {
  const on = [
    ...f.unread.fields.map((n) => `the field ${quoted(n)}`),
    ...f.unread.pages.map((n) => `page ${n}`),
  ];
  return [
    ...f.apart.map(({ field, of: read, now }) =>
      now !== null
        ? `Check its value: the field ${quoted(field)} ${of} is computed from ${listed(read.map(quoted))}, and ${nowRead(read.length, now.file, of, result)}.`
        : `No longer computed: the field ${quoted(field)} ${of}, as the ${listed(read.map(quoted))} it reads ${read.length === 1 ? "is" : "are"} not in ${result} with it. It keeps the value it has. Its calculation is taken out.${f.file === null ? " A page replaced by its newer copy in one save keeps such a total computed." : ""}`,
    ),
    ...(on.length === 0
      ? []
      : [
          `Check in Acrobat: a script on ${listed(on)} ${of} names fields in a way ao does not read, so it may still name fields by their old names, which other fields have now. ao computes no value from it.`,
        ]),
  ];
}

/**
 * What went with the pages and what did not: a line each. `result` is the file's name; a fact of the file itself
 * names it so.
 */
export function carriedLines(facts: PagesFacts, result: string): string[] {
  const of = (f: PagesFileFacts): string => (f.file === null ? `of ${result}` : `of ${quoted(f.file)}`);
  const from = (f: PagesFileFacts): string => (f.file === null ? "its own pages" : quoted(f.file));
  const came = facts.files.flatMap((f) => cameWith(f, from(f)) ?? []);
  const renamed = facts.files.flatMap((f) =>
    f.renamed.map((r) => `the field "${r.was}" ${of(f)} is now "${r.now}", as ${takenSaid(r.takenBy, f, result)}`),
  );
  const hidden = facts.files.filter((f) => f.layers.off.length > 0);
  const off = [
    ...new Set(
      hidden.map(
        (f) => `the ${f.layers.off.length === 1 ? "layer" : "layers"} ${listed(f.layers.off.map(quoted))} ${of(f)}`,
      ),
    ),
  ];
  const left = [
    ...new Set(facts.files.flatMap((f) => leftOut(f, of(f), result))),
    ...(facts.tags === "dropped"
      ? [
          `the tags, the structure a screen reader follows: ${result} is not tagged, as ao keeps a file's tags only while it keeps every page of the file and adds no other but a \`new page\``,
        ]
      : []),
  ];
  return [
    ...(came.length === 0 ? [] : [`With the pages: ${came.join("; ")}.`]),
    ...(off.length === 0
      ? []
      : [
          `Switched off as before: ${off.join("; ")}. What they hold does not show or print, but it is in ${result}, and anyone can switch it on in a viewer's list of layers.`,
        ]),
    ...renamed.map((r) => `Renamed: ${r}.`),
    ...facts.files.flatMap((f) => scriptLines(f, of(f), result)),
    ...facts.files.flatMap((f) => actingLines(f, of(f))),
    ...(left.length === 0 ? [] : [`Not carried: ${left.join("; ")}.`]),
  ];
}

/** Where a new PDF's title and author, shown in a viewer's window and its document properties, are from. */
function aboutLines(facts: PagesFacts, first: string, only: boolean): string[] {
  if (facts.about === null) return [];
  const { title, author } = facts.about;
  const from = `${quoted(first)}${only ? "" : ", the first file"}`;
  if (title !== null && author !== null)
    return [`Its title ${quoted(title)} and its author ${quoted(author)} are those of ${from}.`];
  if (title !== null) return [`Its title ${quoted(title)} is that of ${from}. It names no author, as that file names none.`];
  if (author !== null) return [`Its author ${quoted(author)} is that of ${from}. It has no title, as that file has none.`];
  return [`It has no title or author in its document properties, as ${from}${only ? "" : ","} has none.`];
}

/** `the 3 pages of "terms.pdf"`. */
export const pagesWhat = (name: string, count: number): string =>
  `${count === 1 ? "the page" : `the ${count} pages`} of ${quoted(name)}`;

/** A turn as a reader sees it. */
export const TURNED: Readonly<Record<number, string>> = {
  90: "a quarter turn right",
  180: "half a turn",
  270: "a quarter turn left",
};

/** The receipt of a new PDF made of other files' pages; `what` says what each run of its pages is. */
export function madeLines(
  name: string,
  facts: PagesFacts,
  sources: readonly { readonly name: string; readonly pages: number; readonly what: string }[],
  size: string | null = null,
): string[] {
  let at = 1;
  const runs = sources.map((s) => {
    const run = `${span(at, at + s.pages - 1)} ${s.pages === 1 ? "is" : "are"} ${s.what}`;
    at += s.pages;
    return run;
  });
  return [
    countLine(name, facts.count, size),
    `Made of other files' pages, in the order given: ${listed(runs)}. Those files are as they were.`,
    ...aboutLines(facts, sources[0]?.name ?? "", sources.length === 1),
    ...carriedLines(facts, name),
  ];
}
