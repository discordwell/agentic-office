// The lines of a rendering that point at nothing: a field or a link whose bookmark the file lacks, the entries of a table
// of contents a save does not keep among them, and a break before a page or a section with nothing in it. A save names
// those its base did not have (session/pointing.ts): Word draws such a table of contents as lines of "Error! Bookmark
// not defined.", and such a break as a blank page.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FieldSpan, Pointing, PointingKind } from "@agentic-office/contracts/folder";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import {
  attr,
  child,
  fieldName,
  keptContents,
  linkCodeTarget,
  placesAmong,
  placesOf,
  textContent,
  wVal,
  type Named,
  type ViewBlock,
  type WDoc,
} from "../../../core/index.ts";
import { joined, keptByRun, keptInPlace, keptSteps } from "../../../core/kept.ts";
import { bookmarkStarts } from "../../../core/wml/bookmarks.ts";
import { keptByNames } from "../../../core/wml/names.ts";

const REFS: ReadonlySet<string> = new Set(["REF", "PAGEREF", "NOTEREF"]);
/** The place Word itself has at the head of every file, which no bookmark marks. */
const TOP = "_top";

/** The paragraph that holds token i, or -1. */
function paraOf(n: Named, i: number): number {
  let p = n.t.parent[i] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
}

/** The paragraphs whose mark a pending change deletes: accepted, their bookmarks go with them. */
function markDeleted(n: Named): ReadonlySet<number> {
  const up = (el: number, name: string): number => (n.name[n.t.parent[el] ?? -1] === name ? (n.t.parent[el] ?? -1) : -1);
  return new Set(
    placesOf(n, "w:del").flatMap((del) => {
      const p = up(up(up(del, "w:rPr"), "w:pPr"), "w:p");
      return p < 0 ? [] : [p];
    }),
  );
}

/** Every bookmark of every story that the accepted file keeps. */
function liveBookmarks(wdoc: WDoc): Set<string> {
  const out = new Set<string>();
  for (const { named: n } of wdoc.stories) {
    const gone = markDeleted(n);
    bookmarkStarts(n).forEach(({ name = "" }, k) => {
      if (gone.size === 0 || !gone.has(paraOf(n, placesOf(n, "w:bookmarkStart")[k] ?? -1))) out.add(name);
    });
  }
  return out;
}

const ownersBy = keptInPlace<ReadonlyMap<number, number>>();
/** The index of the shown block whose paragraph or control holds a token, the last of more than one; -1 for none. */
function owners(n: Named, shown: readonly ViewBlock[]): (token: number) => number {
  const at = joined([
    ...ownersBy(shown, [], [], (from, to) => {
      const own = shown.slice(from, to).entries();
      return new Map(own.flatMap(([k, { source: s }]) => (s.k === "p" ? [[s.para.at, from + k] as const] : s.k === "sdt" ? [[s.sdt.at, from + k] as const] : [])));
    }),
  ]);
  return (token) => {
    let owner = -1;
    for (let e = token; e >= 0; e = n.t.parent[e] ?? -1) owner = Math.max(owner, at.get(e) ?? -1);
    return owner;
  };
}

interface Open {
  instr: string;
  result: boolean;
  readonly at: number;
  /** A table of contents' targets: its PAGEREF fields' bookmarks and its links' anchors. */
  readonly names: string[];
}

/** Whether element `el` holds words that no pending deletion takes. */
function holdsWords(n: Named, el: number): boolean {
  for (let i = el; i < (n.t.pair[el] ?? el); i++) if (n.name[i] === "w:t") return true;
  return false;
}

/**
 * Each field of the story by the token that begins it, with its instruction and, for a table of contents, targets; and
 * each link to a place in the file, as the HYPERLINK field that says the same.
 */
const fieldsOf = (n: Named): readonly Open[] => fieldsBy(n, [], () => fieldsIn(n));
const fieldsBy = keptByNames<readonly Open[]>(["w:fldChar", "w:instrText", "w:fldSimple", "w:hyperlink"]);

function fieldsIn(n: Named): Open[] {
  const out: Open[] = [];
  const stack: Open[] = [];
  const link = (i: number): void => {
    const to = attr(n, i, "w", "anchor") ?? "";
    const outer = stack[0];
    if (outer !== undefined && fieldName(outer.instr) === "TOC") outer.names.push(to);
    else if (to !== "" && attr(n, i, "r", "id") === undefined && holdsWords(n, i))
      out.push({ instr: `HYPERLINK \\l "${to}"`, result: true, at: i, names: [] });
  };
  const closed = (f: Open): void => {
    const outer = stack[0];
    if (outer !== undefined && fieldName(outer.instr) === "TOC") {
      if (fieldName(f.instr) === "PAGEREF") outer.names.push(f.instr.trim().split(/\s+/u)[1] ?? "");
    } else out.push(f);
  };
  const marker = (i: number): void => {
    const type = attr(n, i, "w", "fldCharType");
    const top = stack.at(-1);
    if (type === "begin") stack.push({ instr: "", result: false, at: i, names: [] });
    else if (type === "separate" && top !== undefined) top.result = true;
    else if (type === "end" && top !== undefined) closed(stack.pop() ?? top);
  };
  for (const i of placesAmong(n, ["w:fldChar", "w:instrText", "w:fldSimple", "w:hyperlink"])) {
    const name = n.name[i];
    const top = stack.at(-1);
    if (name === "w:fldChar") marker(i);
    else if (name === "w:instrText" && top !== undefined && !top.result)
      top.instr += textContent(n.t, i);
    else if (name === "w:fldSimple")
      closed({ instr: attr(n, i, "w", "instr") ?? "", result: true, at: i, names: [] });
    else if (name === "w:hyperlink") link(i);
  }
  return out;
}

/** The fields and links of the body whose bookmarks the file lacks, each on the line of the block that holds it. */
function fieldFaults(
  wdoc: WDoc,
  n: Named,
  blocks: readonly ProjectedBlock[],
  shown: readonly ViewBlock[],
): Pointing[] {
  const live = liveBookmarks(wdoc);
  const own = owners(n, shown);
  // ao's save rebuilds a table of contents it keeps from the headings after the agent's lines, so a heading the save
  // took out leaves no entry pointing at nothing there.
  const kept = keptContents(wdoc, n);
  const by = new Map<string, Pointing>();
  const add = (at: number, what: PointingKind, count: number, of: number, to?: string): void => {
    const anchor = count === 0 ? undefined : blocks[own(at)]?.anchor;
    if (anchor === undefined) return;
    const was = by.get(`${anchor}|${what}`);
    by.set(`${anchor}|${what}`, {
      anchor,
      what,
      count: count + (was?.count ?? 0),
      of: of + (was?.of ?? 0),
      ...(to === undefined ? {} : { to: [...new Set([...(was?.to ?? []), to])] }),
    });
  };
  for (const f of fieldsOf(n)) {
    const kind = fieldName(f.instr);
    if (kind === "TOC") {
      if (kept.has(f.at)) continue;
      const targets = [...new Set(f.names.filter((x) => x !== ""))];
      add(f.at, "contents", targets.filter((x) => !live.has(x)).length, targets.length);
    } else if (REFS.has(kind)) {
      const name = f.instr.trim().split(/\s+/u)[1] ?? "";
      if (name !== "" && !live.has(name)) add(f.at, kind as PointingKind, 1, 1);
    } else {
      const to = linkCodeTarget(f.instr);
      if (to?.startsWith("#") === true && to !== `#${TOP}` && !live.has(to.slice(1)))
        add(f.at, "link", 1, 1, to);
    }
  }
  return [...by.values()];
}

const PAGE_BREAK = "⟦page break⟧";
const startsPage = (facts: string): boolean => !/^(?:continuous|next column)/u.test(facts);
/** Words or an object other than a break: what a page or a section shows. */
const filled = (text: string): boolean => text.replaceAll("⟦column break⟧", "").trim() !== "";

/** What of a run of blocks shows on a page: words or an object, a break before a page, or the end of a section. */
type Shows =
  | { readonly k: "words" }
  | { readonly k: "page"; readonly by: AnchorId }
  | { readonly k: "section"; readonly by: AnchorId; readonly facts: string };
const showsBy = keptByRun<readonly Shows[]>();
/** What each block of a run shows in turn, words after words once. */
function showsIn(run: readonly ProjectedBlock[]): Shows[] {
  const out: Shows[] = [];
  const words = (): void => {
    if (out.at(-1)?.k !== "words") out.push({ k: "words" });
  };
  for (const b of run)
    if (b.kind === "section_mark") out.push({ k: "section", by: b.anchor, facts: b.facts });
    else if (!("text" in b)) words();
    else
      b.text.split(PAGE_BREAK).forEach((part, j) => {
        if (j > 0) out.push({ k: "page", by: b.anchor });
        if (filled(part)) words();
      });
  return out;
}

/** The type of the body's last section, which its own section properties give, in a section mark's words. */
function lastSection(n: Named): string {
  const body = placesOf(n, "w:body")[0];
  const sect = body === undefined ? -1 : child(n, body, "w:sectPr");
  const type = sect < 0 ? -1 : child(n, sect, "w:type");
  const val = type < 0 ? "nextPage" : (wVal(n, type) ?? "nextPage");
  return val === "continuous" ? "continuous" : val === "nextColumn" ? "next column" : "next page";
}

/**
 * The breaks before a page or a section with nothing in it: a section that starts a page and is followed by one that
 * does is a blank page, named by its break or, for the last, the break before it; a page break with nothing after it
 * before the next page starts is one too.
 */
function blanks(blocks: readonly ProjectedBlock[], last: string): Pointing[] {
  const shown = [...showsBy(blocks, [], [], (from, to) => showsIn(blocks.slice(from, to)))].flat();
  const marks = shown.flatMap((s) => (s.k === "section" ? [s] : []));
  const typeOf = (k: number): string => marks[k]?.facts ?? last;
  const out: Pointing[] = [];
  const one = (anchor: AnchorId, what: PointingKind): void => {
    out.push({ anchor, what, count: 1, of: 1 });
  };
  let k = 0;
  let section = false;
  let page = false;
  let pageBy: AnchorId | null = null;
  for (const s of shown)
    if (s.k === "section") {
      const next = startsPage(typeOf(k + 1));
      if (!section && (k === 0 || startsPage(typeOf(k))) && next) one(s.by, "section");
      else if (next && pageBy !== null && !page) one(pageBy, "page");
      k += 1;
      section = false;
      if (next) [pageBy, page] = [null, false];
    } else if (s.k === "page") {
      if (pageBy !== null && !page) one(pageBy, "page");
      [pageBy, page] = [s.by, false];
    } else [page, section] = [true, true];
  const end = marks.at(-1);
  if (!section && end !== undefined && startsPage(typeOf(k))) one(end.by, "section");
  else if (pageBy !== null && !page) one(pageBy, "page");
  return out;
}

/**
 * The body's outermost complex fields whose begin and end stand in different blocks, each with the blocks between.
 * `rebuilt`: the begin of each table of contents a save writes from the headings.
 */
export function spansOf(
  n: Named,
  blocks: readonly ProjectedBlock[],
  shown: readonly ViewBlock[],
  rebuilt: ReadonlySet<number>,
): FieldSpan[] {
  const own = owners(n, shown);
  return crossingBy(n, [], () => crossingIn(n)).flatMap(({ field, begin, end }): FieldSpan[] => {
    const [from, to] = [own(begin), own(end)];
    if (from < 0 || to <= from) return [];
    return [{ field, ...(rebuilt.has(begin) ? { rebuilt: true } : {}), anchors: blocks.slice(from, to + 1).map((b) => b.anchor) }];
  });
}

/** An outermost complex field that ends in another paragraph than it begins in, by its marks' tokens. */
interface Crossing {
  readonly field: string;
  readonly begin: number;
  readonly end: number;
}
const crossingBy = keptByNames<readonly Crossing[]>(["w:instrText", "w:fldChar"]);

function crossingIn(n: Named): Crossing[] {
  const out: Crossing[] = [];
  let depth = 0;
  let begin = -1;
  let instr = "";
  for (const i of placesAmong(n, ["w:instrText", "w:fldChar"])) {
    if (n.name[i] === "w:instrText" && depth === 1) instr += textContent(n.t, i);
    if (n.name[i] !== "w:fldChar") continue;
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin" && depth++ === 0) [begin, instr] = [i, ""];
    if (type !== "end" || depth === 0 || --depth > 0) continue;
    if (paraOf(n, begin) !== paraOf(n, i)) out.push({ field: fieldName(instr), begin, end: i });
  }
  return out;
}

/** The body's lines that point at nothing. `shown`: the body's view blocks, one for one with `blocks`. */
export function* pointingOf(
  wdoc: WDoc,
  n: Named,
  blocks: readonly ProjectedBlock[],
  shown: readonly ViewBlock[],
): Steps<Pointing[]> {
  const found = yield* pointingBy(n, [wdoc], function* () {
    const faults = fieldFaults(wdoc, n, blocks, shown);
    yield;
    const points = [...faults, ...blanks(blocks, lastSection(n))];
    const places = new Map(points.length === 0 ? [] : blocks.map((b, k) => [b.anchor, k] as const));
    return points.map((p) => ({ p, k: places.get(p.anchor) ?? -1 }));
  });
  return found.map(({ p, k }) => ({ ...p, anchor: blocks[k]?.anchor ?? p.anchor }));
}
/** By the document, each with the place of its block, whose name another session may have given anew. */
const pointingBy = keptSteps<readonly { readonly p: Pointing; readonly k: number }[]>();
