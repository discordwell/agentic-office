// The lines of a rendering that point at nothing: a field or a link whose bookmark the file lacks, the entries of a table
// of contents a save does not keep among them, and a break before a page or a section with nothing in it. A save names
// those its base did not have (session/pointing.ts): Word draws such a table of contents as lines of "Error! Bookmark
// not defined.", and such a break as a blank page.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FieldSpan, Pointing, PointingKind } from "@agentic-office/contracts/folder";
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
import { keptWith } from "../../../core/kept.ts";

const REFS: ReadonlySet<string> = new Set(["REF", "PAGEREF", "NOTEREF"]);
/** The place Word itself has at the head of every file, which no bookmark marks. */
const TOP = "_top";

/** The paragraph that holds token i, or -1. */
function paraOf(n: Named, i: number): number {
  let p = n.t.parent[i] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
}

/** A paragraph whose mark a pending change deletes: accepted, its bookmarks go with it. */
function markDeleted(n: Named, p: number): boolean {
  const pPr = p < 0 ? -1 : child(n, p, "w:pPr");
  const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  return rPr >= 0 && child(n, rPr, "w:del") >= 0;
}

/** Every bookmark of every story that the accepted file keeps. */
function liveBookmarks(wdoc: WDoc): Set<string> {
  const out = new Set<string>();
  for (const s of wdoc.stories) {
    const n = s.named;
    for (const i of placesOf(n, "w:bookmarkStart"))
      if (!markDeleted(n, paraOf(n, i))) out.add(attr(n, i, "w", "name") ?? "");
  }
  return out;
}

/** By token, the index of the shown block whose paragraph or control holds it; -1 for none. */
function owners(n: Named, shown: readonly ViewBlock[]): Int32Array {
  const out = new Int32Array(n.t.count).fill(-1);
  shown.forEach((b, k) => {
    const at = b.source.k === "p" ? b.source.para.at : b.source.k === "sdt" ? b.source.sdt.at : -1;
    if (at >= 0) out.fill(k, at, (n.t.pair[at] ?? at) + 1);
  });
  return out;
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
function fieldsOf(n: Named): Open[] {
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
  const add = (k: number, what: PointingKind, count: number, of: number, to?: string): void => {
    const anchor = blocks[k]?.anchor;
    if (anchor === undefined || count === 0) return;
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
    const k = own[f.at] ?? -1;
    if (kind === "TOC") {
      if (kept.has(f.at)) continue;
      const targets = [...new Set(f.names.filter((x) => x !== ""))];
      add(k, "contents", targets.filter((x) => !live.has(x)).length, targets.length);
    } else if (REFS.has(kind)) {
      const name = f.instr.trim().split(/\s+/u)[1] ?? "";
      if (name !== "" && !live.has(name)) add(k, kind as PointingKind, 1, 1);
    } else {
      const to = linkCodeTarget(f.instr);
      if (to?.startsWith("#") === true && to !== `#${TOP}` && !live.has(to.slice(1)))
        add(k, "link", 1, 1, to);
    }
  }
  return [...by.values()];
}

const PAGE_BREAK = "⟦page break⟧";
const startsPage = (facts: string): boolean => !/^(?:continuous|next column)/u.test(facts);
/** Words or an object other than a break: what a page or a section shows. */
const filled = (text: string): boolean => text.replaceAll("⟦column break⟧", "").trim() !== "";

/** The type of the body's last section, which its own section properties give, in a section mark's words. */
function lastSection(n: Named): string {
  let body = -1;
  for (let i = 0; i < n.t.count && body < 0; i++) if (n.name[i] === "w:body") body = i;
  const sect = body < 0 ? -1 : child(n, body, "w:sectPr");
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
  const marks = blocks.flatMap((b) => (b.kind === "section_mark" ? [b] : []));
  const typeOf = (k: number): string => marks[k]?.facts ?? last;
  const out: Pointing[] = [];
  const one = (anchor: AnchorId, what: PointingKind): void => {
    out.push({ anchor, what, count: 1, of: 1 });
  };
  let k = 0;
  let section = false;
  let page = false;
  let pageBy: AnchorId | null = null;
  for (const b of blocks) {
    if (b.kind === "section_mark") {
      const next = startsPage(typeOf(k + 1));
      if (!section && (k === 0 || startsPage(typeOf(k))) && next) one(b.anchor, "section");
      else if (next && pageBy !== null && !page) one(pageBy, "page");
      k += 1;
      section = false;
      if (next) [pageBy, page] = [null, false];
    } else if ("text" in b)
      b.text.split(PAGE_BREAK).forEach((part, j) => {
        if (j > 0 && pageBy !== null && !page) one(pageBy, "page");
        if (j > 0) [pageBy, page] = [b.anchor, false];
        if (filled(part)) [page, section] = [true, true];
      });
    else [page, section] = [true, true];
  }
  const end = marks.at(-1);
  if (!section && end !== undefined && startsPage(typeOf(k))) one(end.anchor, "section");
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
  const body = blocks.filter((b) => b.kind !== "cell");
  return spansBy(n, [...rebuilt], () => spansIn(n, shown, rebuilt)).map(({ from, to, ...s }) => ({
    ...s,
    anchors: body.slice(from, to + 1).map((b) => b.anchor),
  }));
}
interface Span extends Omit<FieldSpan, "anchors"> {
  readonly from: number;
  readonly to: number;
}
const spansBy = keptWith<readonly Span[]>();

function spansIn(n: Named, shown: readonly ViewBlock[], rebuilt: ReadonlySet<number>): Span[] {
  const own = owners(n, shown);
  const out: Span[] = [];
  let depth = 0;
  let from = -1;
  let begin = -1;
  let instr = "";
  for (const i of placesAmong(n, ["w:instrText", "w:fldChar"])) {
    if (n.name[i] === "w:instrText" && depth === 1) instr += textContent(n.t, i);
    if (n.name[i] !== "w:fldChar") continue;
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin" && depth++ === 0) [from, begin, instr] = [own[i] ?? -1, i, ""];
    if (type !== "end" || depth === 0 || --depth > 0) continue;
    const to = own[i] ?? -1;
    if (from >= 0 && to > from)
      out.push({
        field: fieldName(instr),
        from,
        to,
        ...(rebuilt.has(begin) ? { rebuilt: true } : {}),
      });
  }
  return out;
}

/** The body's lines that point at nothing. `shown`: the body's view blocks, one for one with `blocks`. */
export function pointingOf(
  wdoc: WDoc,
  n: Named,
  blocks: readonly ProjectedBlock[],
  shown: readonly ViewBlock[],
): Pointing[] {
  const body = blocks.filter((b) => b.kind !== "cell");
  const found = pointingBy(n, [wdoc], () => {
    const places = new Map(body.map((b, k) => [b.anchor, k] as const));
    return [...fieldFaults(wdoc, n, body, shown), ...blanks(body, lastSection(n))].map((p) => ({ p, k: places.get(p.anchor) ?? -1 }));
  });
  return found.map(({ p, k }) => ({ ...p, anchor: body[k]?.anchor ?? p.anchor }));
}
/** By the document, each with the place of its block, whose name another session may have given anew. */
const pointingBy = keptWith<readonly { readonly p: Pointing; readonly k: number }[]>();
