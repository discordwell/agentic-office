// What a Word file says of itself that its text no longer bears out: a table of contents that does not fit it
// (word-contents.ts), a reference that shows a number its target has no more, captions counted wrong, a field or a link
// that leads nowhere.
import { attr, outermost, type Named } from "../../core/index.ts";
import { errorOf } from "./error-texts.ts";
import { bookmarkOf, fieldsIn, type Field } from "./word-fields.ts";
import { cut, type Finding } from "./things.ts";
import { contentsFindings } from "./word-contents.ts";
import type { TextPara, WordRead } from "./word-read.ts";

const NAMED = 3;
const more = (n: number): string => (n > NAMED ? ` and ${n - NAMED} more` : "");
const REFERENCES = new Set(["REF", "PAGEREF", "NOTEREF"]);

const bodyOf = (r: WordRead): Named | null => r.view.wdoc.stories.find((s) => s.scope === "body")?.named ?? null;

/** Each bookmark of the text, with the paragraph it begins in. Of several of one name the first counts, as in a copied row. */
export function bookmarks(r: WordRead, n: Named): Map<string, TextPara | null> {
  const out = new Map<string, TextPara | null>();
  for (const at of outermost(n, n.t.root, "w:bookmarkStart")) {
    const name = attr(n, at, "w", "name") ?? "";
    if (out.has(name)) continue;
    let up = at;
    while (up >= 0 && !r.at.has(up)) up = n.t.parent[up] ?? -1;
    out.set(name, r.at.get(up) ?? r.paras.find((p) => p.para.at > at) ?? null);
  }
  return out;
}

/** What a reference to `to` shows by its code: the number of its paragraph, or its words. */
function shownBy(f: Field, to: TextPara | null | undefined): string | null {
  if (f.name !== "REF" || to === null || to === undefined) return null;
  if (/\\[rnw]\b/u.test(f.instr)) return to.label === null ? null : to.label.trim().replace(/\.$/u, "");
  return /\\p\b/u.test(f.instr) ? null : to.said;
}

const paraOf = (r: WordRead, n: Named, at: number): string => {
  let up = at;
  while (up >= 0 && !r.at.has(up)) up = n.t.parent[up] ?? -1;
  return r.at.get(up)?.said ?? "";
};

interface Reading {
  readonly n: Named;
  readonly refs: readonly Field[];
  readonly marks: ReadonlyMap<string, TextPara | null>;
  /** The bookmarks that stand beside the text, as in a footnote. */
  readonly beside: ReadonlySet<string>;
  /** Whether Word takes other documents in as it opens the file (w:altChunk), whose bookmarks a reference may lead to. */
  readonly takesIn: boolean;
}
function reading(r: WordRead): Reading | null {
  const n = bodyOf(r);
  if (n === null) return null;
  const others = r.view.wdoc.stories.filter((s) => s.named !== n);
  return {
    n,
    refs: fieldsIn(n).filter((f) => REFERENCES.has(f.name) && f.within !== "TOC"),
    marks: bookmarks(r, n),
    beside: new Set(others.flatMap(({ named: o }) => outermost(o, o.t.root, "w:bookmarkStart").map((at) => attr(o, at, "w", "name") ?? ""))),
    takesIn: outermost(n, n.t.root, "w:altChunk").length > 0,
  };
}

const bare = (t: string): string => t.trim().replace(/\.$/u, "");

function references(was: WordRead, now: WordRead, a: Reading, b: Reading): Finding[] {
  // A reference that showed another thing than its target before is the document's own, and no change made it so.
  const right = new Set(a.refs.filter((f) => shownBy(f, a.marks.get(bookmarkOf(f) ?? "")) === bare(f.shows)).map((f) => f.instr));
  const wrong = b.refs.flatMap((f) => {
    const wants = shownBy(f, b.marks.get(bookmarkOf(f) ?? ""));
    return wants === null || !right.has(f.instr) || wants === bare(f.shows) ? [] : [{ f, wants }];
  });
  if (wrong.length === 0) return [];
  const each = wrong.slice(0, NAMED).map(({ f, wants }) => `"${cut(f.shows, 40)}" in "${cut(paraOf(now, b.n, f.at), 40)}" leads to ${/\\[rnw]\b/u.test(f.instr) ? "" : "words that are "}${/\\[rnw]\b/u.test(f.instr) ? wants : `"${cut(wants, 40)}"`} now`);
  return [
    {
      key: `reference stale ${wrong.map((w) => w.f.instr).join("|")}`,
      at: "the text",
      seen: `${wrong.length === 1 ? "a reference shows" : `${wrong.length} references show`} what ${wrong.length === 1 ? "its place was" : "their places were"} before: ${each.join("; ")}${more(wrong.length)}`,
      fix: "Write what each leads to into the field's shown words",
      rank: 1,
    },
  ];
}

/** References and links to a place of the document that is not there, but those the old file held, and those that print an error already (error-texts.ts). */
function nowhere(now: WordRead, a: Reading | null, b: Reading): Finding[] {
  const targets = (x: Reading): { name: string; at: number; link: boolean }[] => [
    ...x.refs.filter((f) => errorOf(f, true) === null).map((f) => ({ name: bookmarkOf(f) ?? "", at: f.at, link: false })),
    // One with a relationship of its own leads out of the document, to a place in another.
    ...outermost(x.n, x.n.t.root, "w:hyperlink").flatMap((at) => (attr(x.n, at, "r", "id") === undefined ? [{ name: attr(x.n, at, "w", "anchor") ?? "", at, link: true }] : [])),
  ];
  const lost = (x: Reading) => (x.takesIn ? [] : targets(x).filter((t) => t.name !== "" && t.name !== "_top" && !x.marks.has(t.name) && !x.beside.has(t.name)));
  const had = new Set(a === null ? [] : lost(a).map((t) => t.name));
  // A contents list's entries are none of the text's paragraphs, and what they list is said of the list (word-contents.ts).
  const gone = lost(b).filter((t) => !had.has(t.name) && (!t.link || paraOf(now, b.n, t.at) !== ""));
  return [false, true].flatMap((link): Finding[] => {
    const all = gone.filter((t) => t.link === link);
    if (all.length === 0) return [];
    const where = [...new Set(all.map((t) => cut(paraOf(now, b.n, t.at), 40)))].filter((x) => x !== "").map((x) => `"${x}"`);
    const what = link ? "link" : "reference";
    return [
      {
        key: `reference to nothing ${[...new Set(all.map((t) => t.name))].join("|")}`,
        at: "the text",
        seen: `${all.length === 1 ? `a ${what} leads` : `${all.length} ${what}s lead`} to a place that is gone${where.length === 0 ? "" : `, in ${where.slice(0, NAMED).join(", ")}${more(where.length)}`}${link ? "" : ": Word writes an error there when it updates its fields"}`,
        fix: `Lead the ${what} to where those words are now, or take it ${link ? "off its words" : "out"}`,
        rank: 1,
      },
    ];
  });
}

/** Captions that number themselves and count 1, 2, 3 no more, where they did. Those of a name that starts anew somewhere (\r, \s) or counts one unseen (\h) count otherwise. */
function captions(was: WordRead | null, n: Named, old: Named | null): Finding[] {
  const counted = (x: Named): Map<string, string[]> => {
    const all = Map.groupBy(fieldsIn(x).filter((f) => f.name === "SEQ"), (f) => f.instr.split(" ")[1] ?? "");
    const plain = [...all].filter(([, of]) => !of.some((f) => /\\[rsh]/u.test(f.instr)));
    return new Map(plain.map(([name, of]) => [name, of.filter((f) => !/\\c\b/u.test(f.instr)).map((f) => f.shows)]));
  };
  const right = (shown: readonly string[]): boolean => shown.every((x, k) => x === String(k + 1));
  const before = old === null ? new Map<string, string[]>() : counted(old);
  return [...counted(n)].flatMap(([of, shown]): Finding[] => {
    if (right(shown) || shown.some((x) => !/^\d+$/u.test(x)) || (was !== null && !right(before.get(of) ?? []))) return [];
    return [
      {
        key: `captions ${of}`,
        at: `the captions of each ${of}`,
        seen: `they count ${shown.slice(0, 8).join(", ")}${shown.length > 8 ? ", …" : ""}, not 1, 2, 3 on`,
        fix: "Write each caption's number in its place's order, and those the text refers to with them",
        rank: 1,
      },
    ];
  });
}

export function referenceFindings(was: WordRead | null, now: WordRead): Finding[] {
  const a = was === null ? null : reading(was);
  const b = reading(now);
  if (b === null) return [];
  return [
    ...contentsFindings(was, now),
    ...(was === null || a === null ? [] : references(was, now, a, b)),
    ...nowhere(now, a, b),
    ...captions(was, b.n, a?.n ?? null),
  ];
}
