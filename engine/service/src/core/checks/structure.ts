// What the honesty check compares beyond text: each story's paragraphs with their own and their runs' properties, its
// tables with their rows and cells, and its sections, as canonical strings in document order. Adjacent runs with one
// set of properties are one, since a write splits a run where it edits. The marks of a comment the turn wrote are
// left out: comments are not revisions, and checks/comments.ts judges them as threads. So are a bookmark's the turn
// declared (add_bookmark), which no revision records either, a section's reference to a header or footer the turn
// made as its own copy, and one that names the part the section before shows, which changes nothing it shows.
import type { DocState } from "@agentic-office/contracts";
import type { PartName, StoryScope } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { attributesOf, decodeAttribute, TOKEN } from "../xml/index.ts";
import type { Named } from "../wml/index.ts";
import { attr, children, text } from "../wml/names.ts";
import { followingReferences } from "../wml/sections.ts";
import { referenceRun } from "../revisions/read/halves.ts";

export type PrintKind = "paragraph" | "run" | "table" | "row" | "cell" | "section";
export interface Print {
  readonly what: PrintKind;
  /** Token index of the element, for the block it belongs to. */
  readonly at: number;
  readonly text: string;
}
export interface StoryPrint {
  readonly scope: StoryScope;
  readonly part: PartName;
  readonly prints: readonly Print[];
}

const WRAPPERS = new Set([
  "w:hyperlink",
  "w:ins",
  "w:del",
  "w:moveFrom",
  "w:moveTo",
  "w:fldSimple",
  "w:sdt",
  "w:sdtContent",
  "w:smartTag",
  "w:customXml",
  "w:dir",
  "w:bdo",
]);
const SKIPPED = new Set(["w:proofErr"]);
/** Links and inline controls, which honesty compares apart (constructs.ts): their tags read as nothing. */
const APART = new Set(["w:hyperlink", "w:sdt", "w:sdtContent"]);
const APART_PROPS = new Set(["w:sdtPr", "w:sdtEndPr"]);
const MARKS = new Set(["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"]);
const BOOKMARKS = new Set(["w:bookmarkStart", "w:bookmarkEnd"]);

/**
 * A range mark or a reference of a comment `fresh` names by its w:id, or a start or end of a bookmark it names as
 * "bookmark <w:id>".
 */
const freshMark = (n: Named, el: number, fresh: ReadonlySet<string>): boolean => {
  const name = n.name[el] ?? "";
  const id = attr(n, el, "w", "id") ?? "";
  return (MARKS.has(name) && fresh.has(id)) || (BOOKMARKS.has(name) && fresh.has(`bookmark ${id}`));
};

const attributes = (n: Named, el: number): string =>
  attributesOf(n.t, el)
    .filter((a) => !a.name.startsWith("xmlns"))
    .map((a) => `${a.name}=${decodeAttribute(a.raw)}`)
    .sort()
    .join(" ");

/**
 * A properties element with no attributes, holding nothing or only such elements, says what its absence says. Rejecting
 * a row's, a cell's or a paragraph mark's revision takes the properties element it emptied (decide.ts), where the base
 * may have had it empty, as a LibreOffice-saved table does.
 */
const CONTAINERS = new Set(["w:pPr", "w:rPr", "w:trPr", "w:tcPr", "w:tblPr", "w:tblPrEx"]);
function bare(n: Named, el: number): boolean {
  return (
    attributes(n, el) === "" &&
    children(n, el).every((c) => CONTAINERS.has(n.name[c] ?? "") && bare(n, c))
  );
}

/** An element with its attributes sorted and its children, canonical; text content kept as it is. Empty properties
 * elements are left out. */
export function canonical(n: Named, el: number, skip: ReadonlySet<string> = new Set()): string {
  const name = n.name[el] ?? "";
  const attrs = attributes(n, el);
  if (n.t.kind[el] === TOKEN.empty) return `<${name} ${attrs}/>`;
  const kids = children(n, el).filter(
    (c) => !skip.has(n.name[c] ?? "") && !(CONTAINERS.has(n.name[c] ?? "") && bare(n, c)),
  );
  const body = kids.length === 0 ? text(n, el) : kids.map((c) => canonical(n, c)).join("");
  return `<${name} ${attrs}>${body}</${name}>`;
}

const MATH_TEXT = new Set(["m:t", "w:t", "w:delText"]);
const ownProps = (n: Named, el: number): boolean => (n.name[el] ?? "").endsWith("rPr");

/**
 * An equation, canonical, but adjacent math runs of one set of properties are one, their texts joined: a tracked edit
 * splits a run where it edits inside an equation too (constructs/write-equation.ts), and Reject leaves it split.
 */
function mathCanonical(n: Named, el: number): string {
  const name = n.name[el] ?? "";
  const kids = children(n, el);
  if (n.t.kind[el] === TOKEN.empty || kids.length === 0) return canonical(n, el);
  // Each child: a run's key (its attributes and properties) and joined texts, or another element's canonical form.
  const out: { key: string | null; body: string }[] = [];
  for (const c of kids) {
    if (n.name[c] !== "m:r") {
      out.push({ key: null, body: mathCanonical(n, c) });
      continue;
    }
    const parts = children(n, c);
    const key = `${attributes(n, c)}|${parts
      .filter((k) => ownProps(n, k))
      .map((k) => canonical(n, k))
      .join("")}`;
    const body = parts
      .filter((k) => !ownProps(n, k))
      .map((k) => (MATH_TEXT.has(n.name[k] ?? "") ? text(n, k) : canonical(n, k)))
      .join("");
    const last = out.at(-1);
    if (last !== undefined && last.key === key) last.body += body;
    else out.push({ key, body });
  }
  const shown = out.map((x) => (x.key === null ? x.body : `<m:r ${x.key}>${x.body}</m:r>`));
  return `<${name} ${attributes(n, el)}>${shown.join("")}</${name}>`;
}

function runContent(n: Named, run: number, fresh: ReadonlySet<string>): string {
  return children(n, run)
    .filter((c) => n.name[c] !== "w:rPr" && !freshMark(n, c, fresh))
    .map((c) => {
      const name = n.name[c] ?? "";
      if (name === "w:t" || name === "w:delText") return text(n, c);
      if (name === "w:instrText" || name === "w:delInstrText") return `⟨${text(n, c)}⟩`;
      return canonical(n, c);
    })
    .join("");
}

/**
 * Sibling elements, a comment's reference run that directly precedes its own range end put after it: Reject of a
 * comment whose end ao writes after the deletion that holds its reference (comments/end-after.ts) gives the two
 * back in that order, which shows nothing other than the order Word writes.
 */
function endFirst(n: Named, kids: readonly number[]): number[] {
  const out = [...kids];
  for (let k = 0; k + 1 < out.length; k++) {
    const [run, end] = [out[k] ?? -1, out[k + 1] ?? -1];
    if (n.name[end] !== "w:commentRangeEnd" || !referenceRun(n, run)) continue;
    const ref = children(n, run).find((c) => n.name[c] === "w:commentReference") ?? -1;
    if (attr(n, ref, "w", "id") === attr(n, end, "w", "id")) [out[k], out[k + 1]] = [end, run];
  }
  return out;
}

/** A paragraph's inline content: runs merged by their wrappers and properties, other markup in place. */
function inline(n: Named, p: number, fresh: ReadonlySet<string>, apart: boolean): string {
  const items: { key: string; body: string }[] = [];
  const add = (key: string, body: string): void => {
    const last = items.at(-1);
    if (last !== undefined && last.key === key) last.body += body;
    else items.push({ key, body });
  };
  const walk = (el: number, context: string): void => {
    for (const c of endFirst(n, children(n, el))) {
      const name = n.name[c] ?? "";
      if (name === "w:pPr" || name === "w:rPr" || SKIPPED.has(name) || freshMark(n, c, fresh))
        continue;
      if (apart && APART_PROPS.has(name)) continue;
      if (apart && APART.has(name)) {
        walk(c, context);
        continue;
      }
      if (name === "w:r") {
        const content = children(n, c).filter((k) => n.name[k] !== "w:rPr");
        if (content.length > 0 && content.every((k) => freshMark(n, k, fresh))) continue;
        const rPr = children(n, c).find((k) => n.name[k] === "w:rPr");
        add(`${context}|${rPr === undefined ? "" : canonical(n, rPr)}`, runContent(n, c, fresh));
      } else if (name === "w:fldSimple") {
        // As the complex field it stands for, which a tracked deletion writes and Reject leaves.
        const first = children(n, c).find((k) => n.name[k] === "w:r") ?? -1;
        const rPr = children(n, first).find((k) => n.name[k] === "w:rPr");
        const key = `${context}|${rPr === undefined ? "" : canonical(n, rPr)}`;
        const flags = ["dirty", "fldLock"]
          .flatMap((f) =>
            attr(n, c, "w", f) === undefined ? [] : [`w:${f}=${attr(n, c, "w", f)}`],
          )
          .join(" ");
        const begin = ["w:fldCharType=begin", flags]
          .filter((x) => x !== "")
          .sort()
          .join(" ");
        add(
          key,
          `<w:fldChar ${begin}/>⟨${attr(n, c, "w", "instr") ?? ""}⟩<w:fldChar w:fldCharType=separate/>`,
        );
        walk(c, context);
        add(key, "<w:fldChar w:fldCharType=end/>");
      } else if (WRAPPERS.has(name)) {
        walk(c, `${context}<${name} ${attributes(n, c)}>`);
      } else if (name === "m:oMath" || name === "m:oMathPara")
        items.push({ key: mathCanonical(n, c), body: "" });
      else items.push({ key: canonical(n, c), body: "" });
    }
  };
  walk(p, "");
  return items.map((i) => `${i.key}[${i.body}]`).join("");
}

const REFERENCES = new Set(["w:headerReference", "w:footerReference"]);

/**
 * A section's properties, canonical, but its references to parts `fresh` names as "reference <r:id>": a header or
 * footer the turn made as the section's own copy of the one it showed, which no revision records (ops/section-own.ts),
 * and those `follows` names, which name the part the section before shows (wml/sections.ts).
 */
function sectionText(
  n: Named,
  sect: number,
  fresh: ReadonlySet<string>,
  follows: ReadonlySet<number>,
): string {
  const made = (c: number): boolean =>
    follows.has(c) ||
    (REFERENCES.has(n.name[c] ?? "") && fresh.has(`reference ${attr(n, c, "r", "id") ?? ""}`));
  if (!children(n, sect).some(made)) return canonical(n, sect);
  const name = n.name[sect] ?? "";
  const kids = children(n, sect).filter((c) => !made(c));
  return `<${name} ${attributes(n, sect)}>${kids.map((c) => canonical(n, c)).join("")}</${name}>`;
}

function paragraph(
  n: Named,
  p: number,
  out: Print[],
  fresh: ReadonlySet<string>,
  apart: boolean,
  follows: ReadonlySet<number>,
): void {
  const pPr = children(n, p).find((c) => n.name[c] === "w:pPr");
  const sect =
    pPr === undefined ? undefined : children(n, pPr).find((c) => n.name[c] === "w:sectPr");
  out.push({
    what: "paragraph",
    at: p,
    text: pPr === undefined || bare(n, pPr) ? "" : canonical(n, pPr, new Set(["w:sectPr"])),
  });
  out.push({ what: "run", at: p, text: inline(n, p, fresh, apart) });
  if (sect !== undefined)
    out.push({ what: "section", at: p, text: sectionText(n, sect, fresh, follows) });
}

function table(
  n: Named,
  tbl: number,
  out: Print[],
  fresh: ReadonlySet<string>,
  apart: boolean,
  follows: ReadonlySet<number>,
): void {
  const props = children(n, tbl).filter(
    (c) => n.name[c] === "w:tblPr" || n.name[c] === "w:tblGrid",
  );
  out.push({ what: "table", at: tbl, text: props.map((c) => canonical(n, c)).join("") });
  for (const tr of children(n, tbl).filter((c) => n.name[c] === "w:tr")) {
    const rowProps = children(n, tr).filter(
      (c) => (n.name[c] === "w:trPr" || n.name[c] === "w:tblPrEx") && !bare(n, c),
    );
    const cells = children(n, tr).filter((c) => n.name[c] === "w:tc");
    out.push({
      what: "row",
      at: tr,
      text: `${cells.length}:${rowProps.map((c) => canonical(n, c)).join("")}`,
    });
    for (const tc of cells) {
      const tcPr = children(n, tc).find((c) => n.name[c] === "w:tcPr" && !bare(n, c));
      out.push({ what: "cell", at: tc, text: tcPr === undefined ? "" : canonical(n, tcPr) });
      blocks(n, tc, out, fresh, apart, follows);
    }
  }
}

function blocks(
  n: Named,
  container: number,
  out: Print[],
  fresh: ReadonlySet<string>,
  apart: boolean,
  follows: ReadonlySet<number>,
): void {
  for (const c of children(n, container)) {
    const name = n.name[c] ?? "";
    if (name === "w:p") paragraph(n, c, out, fresh, apart, follows);
    else if (name === "w:tbl") table(n, c, out, fresh, apart, follows);
    else if (name === "w:sectPr")
      out.push({ what: "section", at: c, text: sectionText(n, c, fresh, follows) });
    else if (name !== "w:tc" && n.t.kind[c] === TOKEN.start)
      blocks(n, c, out, fresh, apart, follows);
  }
}

/**
 * Each story's prints, in the view's story order. `fresh`: the w:ids of comments the turn wrote. `apart`: links and
 * inline controls are left out, for honesty, which compares them apart.
 */
export function storyPrints(
  state: DocState,
  fresh: ReadonlySet<string> = new Set(),
  apart = false,
): StoryPrint[] {
  const view = viewOf(state.doc);
  const seen = new Set<PartName>();
  const out: StoryPrint[] = [];
  view.stories.forEach((s, k) => {
    const n = view.wdoc.stories[k]?.named;
    if (n === undefined || seen.has(s.part)) return;
    seen.add(s.part);
    const prints: Print[] = [];
    const follows =
      s.scope === "body"
        ? followingReferences(n, relationshipsOf(state.doc, s.part))
        : new Set<number>();
    blocks(n, n.t.root, prints, fresh, apart, follows);
    out.push({ scope: s.scope, part: s.part, prints });
  });
  return out;
}
