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

/** The first line of every page list's receipt. */
export const countLine = (name: string, count: number): string =>
  `${name}: ${plural(count, "page")}.`;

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

/**
 * What went with the pages and what did not: a line each. `result` is the file's name; a fact of the file itself
 * names it so.
 */
export function carriedLines(facts: PagesFacts, result: string): string[] {
  const of = (f: PagesFileFacts): string => (f.file === null ? `of ${result}` : `of ${quoted(f.file)}`);
  const from = (f: PagesFileFacts): string => (f.file === null ? "its own pages" : quoted(f.file));
  const came = facts.files.flatMap((f) => cameWith(f, from(f)) ?? []);
  const renamed = facts.files.flatMap((f) =>
    f.renamed.map(
      (r) =>
        `the field "${r.was}" ${of(f)} is now "${r.now}", as another file's field in ${result} has its name`,
    ),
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
    ...facts.files.flatMap((f) => leftOut(f, of(f), result)),
    ...(facts.tags === "dropped"
      ? [
          `the tags, the structure a screen reader follows: ${result} is not tagged, as ao keeps a file's tags only while it keeps every page of the file and no other`,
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
    ...(left.length === 0 ? [] : [`Not carried: ${left.join("; ")}.`]),
  ];
}

/** The receipt of a new PDF made of every page of each source in turn; `what` says what a drawn file's pages hold. */
export function madeLines(
  name: string,
  facts: PagesFacts,
  sources: readonly { readonly name: string; readonly pages: number; readonly what?: string }[],
): string[] {
  let at = 1;
  const runs = sources.map((s) => {
    const what = s.what ?? `${s.pages === 1 ? "the page" : `the ${s.pages} pages`} of ${quoted(s.name)}`;
    const run = `${span(at, at + s.pages - 1)} ${s.pages === 1 ? "is" : "are"} ${what}`;
    at += s.pages;
    return run;
  });
  return [
    countLine(name, facts.count),
    `Made of other files' pages, in the order given: ${listed(runs)}. Those files are as they were.`,
    ...carriedLines(facts, name),
  ];
}
