// A Word draft as doc.render reads it: the body's blocks in reading order with their anchors and match text, its
// tables, and its text area from the body's section properties, in points.
import type { DocState } from "@agentic-office/contracts";
import { bindAnchors } from "../../core/anchors/bind.ts";
import type { ViewBlock } from "../../core/projection/model.ts";
import { viewOf } from "../../core/projection/view.ts";
import { mergePara, styleParaProps, type StyleSheet } from "../../core/styles/index.ts";
import { child, type Named } from "../../core/wml/index.ts";
import { intAttr, toggleOn } from "../../core/wml/names.ts";
import { runningText, type Margins } from "../../render/place.ts";
import { keyOf } from "../../render/pages.ts";
import type { WordBlock, WordLayout, WordTable } from "../../render/word-types.ts";

const TWIPS_PER_POINT = 20;

/** One section's text area, or null when its page size or margins are not stated. */
function sectionMargins(n: Named, sect: number): Margins | null {
  const margin = child(n, sect, "w:pgMar");
  if (margin < 0) return null;
  const side = (k: string): number | null => intAttr(n, margin, "w", k);
  const [top, bottom, left, right] = [side("top"), side("bottom"), side("left"), side("right")];
  if (top === null || bottom === null || left === null || right === null) return null;
  // A negative top or bottom margin is one the text may not push: its size is what counts.
  return {
    top: Math.abs(top) / TWIPS_PER_POINT,
    bottom: Math.abs(bottom) / TWIPS_PER_POINT,
    left: left / TWIPS_PER_POINT,
    right: right / TWIPS_PER_POINT,
  };
}

/** The body's text area when every section states the same one; null when they differ or one states none. */
function bodyMargins(doc: DocState): Margins | null {
  const n = viewOf(doc.doc).wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return null;
  const sects = [...Array(n.t.count).keys()].filter((i) => n.name[i] === "w:sectPr");
  const each = sects.map((s) => sectionMargins(n, s));
  const [first] = each;
  if (first === undefined || first === null) return null;
  const same = each.every(
    (m) =>
      m !== null &&
      m.top === first.top &&
      m.bottom === first.bottom &&
      m.left === first.left &&
      m.right === first.right,
  );
  return same ? first : null;
}

/** A paragraph that asks to start a page itself (w:pageBreakBefore). */
function ownBreak(n: Named | undefined, b: ViewBlock): boolean {
  if (n === undefined || b.source.k !== "p") return false;
  const pPr = child(n, b.source.para.at, "w:pPr");
  const flag = pPr < 0 ? -1 : child(n, pPr, "w:pageBreakBefore");
  return flag >= 0 && toggleOn(n, flag);
}

/** The block ends with a page break, or is a section break that starts a new page. */
function endsPage(b: ViewBlock): boolean {
  if (b.body.k === "section_mark") return !b.body.facts.startsWith("continuous");
  if (b.body.k !== "text") return false;
  const last = b.body.inline.at(-1);
  return last?.t === "atom" && last.atom === "page_break";
}

/** A paragraph's keep with next and space before in points, by its style or its own properties. */
function propsOf(sheet: StyleSheet, b: ViewBlock): Pick<WordBlock, "keep" | "before"> {
  if (b.source.k !== "p") return { keep: false, before: 0 };
  const p = b.source.para;
  const props = mergePara(styleParaProps(sheet, p.styleId), p.para);
  return {
    keep: props.keepNext === true,
    before: (props.before ?? 0) / TWIPS_PER_POINT,
  };
}

function kindOf(b: ViewBlock): WordBlock["kind"] {
  if (b.kind === "heading" || b.kind === "paragraph" || b.kind === "list_item") return b.kind;
  return b.kind === "table" ? "table" : "other";
}

export function wordLayout(doc: DocState): WordLayout {
  const bound = bindAnchors(viewOf(doc.doc), doc.anchors);
  const body = bound.stories.find((s) => s.story.scope === "body");
  const running = bound.stories
    .filter((s) => /^(?:hdr|ftr)/u.test(s.story.scope))
    .flatMap((s) =>
      s.story.blocks.flatMap((b) => (b.body.k === "text" ? [runningText(keyOf(b.body.text))] : [])),
    )
    .filter((t) => t !== "");
  if (body === undefined) return { blocks: [], tables: [], margins: bodyMargins(doc), running };
  const views = body.story.blocks;
  const anchorAt = (i: number): string => body.anchors[i] ?? "";
  /** A row's anchor by its table's index and its row from 1. */
  const rows = new Map<string, string>();
  const headers = new Set<string>();
  const tables: WordTable[] = [];
  views.forEach((b, i) => {
    if (b.body.k === "row") {
      const table = b.body.table;
      const nth = views
        .slice(0, i + 1)
        .filter((x) => x.body.k === "row" && x.body.table === table).length;
      rows.set(`${table}|${nth}`, anchorAt(i));
      if (b.body.header) headers.add(`${table}|${nth}`);
    }
    if (b.body.k === "table") {
      const own = views.filter((x) => x.body.k === "row" && x.body.table === i);
      const header = b.body.headerRow || own.some((x) => x.body.k === "row" && x.body.header);
      tables.push({ anchor: anchorAt(i), repeatsHeader: header });
    }
  });
  const wdoc = viewOf(doc.doc).wdoc;
  const named = wdoc.stories.find((s) => s.scope === "body")?.named;
  let pending = false;
  const blocks = views.flatMap((b, i): WordBlock[] => {
    const before = pending;
    if (b.body.k !== "row" && b.body.k !== "cell") pending = endsPage(b);
    if (b.body.k === "row" || b.body.k === "cell" || b.body.k === "section_mark") return [];
    const cell = b.body.k === "text" ? b.body.cell : null;
    return [
      {
        anchor: anchorAt(i),
        kind: kindOf(b),
        text: b.body.k === "text" ? b.body.text : "",
        cell:
          cell === null
            ? null
            : {
                table: anchorAt(cell.table),
                row: rows.get(`${cell.table}|${cell.row}`) ?? "",
                header: headers.has(`${cell.table}|${cell.row}`),
              },
        breaks: before || ownBreak(named, b),
        ...propsOf(wdoc.sheet, b),
      },
    ];
  });
  return { blocks, tables, margins: bodyMargins(doc), running };
}
