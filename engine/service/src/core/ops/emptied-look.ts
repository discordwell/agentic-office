// The look of a table cell a direct save empties. Its words carried their font and size on their runs, which go with
// them, so the paragraph's mark takes both: the cell keeps its height, and words typed into it later are its own size
// and not the size of the guidance above it. A mark that states one keeps it. A font or size the words had from their
// style is stated only where other words of the table show another, as nothing else tells the two apart then.
import type { DocState, OpEffect, RunLook } from "@agentic-office/contracts";
import { fontsAsked, SCRIPTS, scriptsIn } from "@agentic-office/contracts/marks";
import type { AnchorId, PartName } from "@agentic-office/types";
import { bindAnchors, type BoundDoc } from "../anchors/bind.ts";
import { replaceParts } from "../opc/index.ts";
import type { ViewBlock } from "../projection/model.ts";
import { runLook } from "../projection/looks.ts";
import { present } from "../projection/present.ts";
import { viewOf } from "../projection/view.ts";
import { intoMark } from "../revisions/write/blocks.ts";
import { withFormat, type RunFormat } from "../revisions/write/format.ts";
import { wAt } from "../revisions/write/xml.ts";
import { effectiveProps } from "../styles/index.ts";
import { child, children, type Named, type WDoc } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";

type Face = Pick<RunFormat, "font" | "fonts" | "size">;
interface Cell {
  readonly block: ViewBlock;
  readonly text: string;
  readonly table: number;
  readonly story: number;
}

function cellAt(b: BoundDoc, anchor: AnchorId): Cell | null {
  const at = b.at.get(anchor);
  const block = at === undefined ? undefined : b.stories[at.story]?.story.blocks[at.block];
  return at === undefined || block?.body.k !== "text" || block.body.cell === null
    ? null
    : { block, text: block.body.text, table: block.body.cell.table, story: at.story };
}

/**
 * The looks of a block's words, each what its run sets otherwise than the paragraph's style, its typefaces those of
 * every script, since words typed later may be in another.
 */
function wordsOf(block: ViewBlock, wdoc: WDoc): RunLook[] {
  if (block.source.k !== "p") return [];
  const { pieces, styleId } = block.source.para;
  const pStyle = styleId ?? wdoc.sheet.defaultParagraph;
  return present(pieces, wdoc, { sheet: wdoc.sheet, pStyle, scripts: SCRIPTS }).inline.flatMap((t) =>
    t.t === "text" && t.text.trim() !== "" ? [t.look ?? {}] : [],
  );
}

/** What the emptied cell's mark takes: its first words' font and size, where the mark states none. */
function takes(before: BoundDoc, after: BoundDoc, anchor: AnchorId): Face | null {
  const [was, now] = [cellAt(before, anchor), cellAt(after, anchor)];
  if (was === null || now === null || now.block.source.k !== "p") return null;
  const wdoc = before.view.wdoc;
  const look = wordsOf(was.block, wdoc)[0];
  if (look === undefined) return null;
  const { styleId, markProps } = now.block.source.para;
  const others = (after.stories[now.story]?.story.blocks ?? [])
    .filter((b) => b.body.k === "text" && b.body.cell?.table === now.table)
    .flatMap((b) => wordsOf(b, after.view.wdoc));
  const pStyle = styleId ?? wdoc.sheet.defaultParagraph;
  const style = runLook(effectiveProps(wdoc.sheet, pStyle, null, {}), {}, scriptsIn(was.text)) ?? {};
  const named = (l: RunLook): boolean => Object.keys(fontsAsked(l)).length > 0;
  const font = named(look) ? look : others.some(named) ? style : {};
  const size =
    look.size ?? (others.some((o) => o.size !== undefined) ? style.size : undefined);
  const set = {
    ...(markProps.font === undefined && markProps.fonts === undefined ? fontsAsked(font) : {}),
    ...(markProps.sz !== undefined || size === undefined ? {} : { size }),
  };
  return Object.keys(set).length === 0 ? null : set;
}

/** The splice that sets `set` on paragraph `p`'s mark, beside what its mark has. */
function onMark(n: Named, p: number, set: Face): XmlSplice {
  const w = wAt(n.t, p);
  const pPr = child(n, p, "w:pPr");
  const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  if (rPr < 0) return intoMark(n, p, withFormat(w, [], set));
  const items = children(n, rPr).map((c) => {
    const r = elementRange(n.t, c);
    return { name: n.name[c] ?? "", xml: n.t.source.slice(r.from, r.to) };
  });
  const range = elementRange(n.t, rPr);
  return { ...range, text: `<${w.el("rPr")}>${withFormat(w, items, set)}</${w.el("rPr")}>` };
}

/** `after`, a direct write's document, with each cell paragraph it emptied keeping its words' font and size. */
export function withEmptiedLooks(before: DocState, after: DocState, effect: OpEffect): DocState {
  const emptied = effect.changed.filter((c) => c.after === "" && c.before !== "");
  if (emptied.length === 0) return after;
  const was = bindAnchors(viewOf(before.doc), before.anchors);
  const now = bindAnchors(viewOf(after.doc), after.anchors);
  const byPart = new Map<PartName, { n: Named; splices: XmlSplice[] }>();
  for (const anchor of new Set(emptied.map((c) => c.anchor))) {
    const cell = cellAt(now, anchor);
    const set = takes(was, now, anchor);
    const story = cell === null ? undefined : now.stories[cell.story]?.story;
    const n = now.view.wdoc.stories.find((s) => s.part === story?.part)?.named;
    if (set === null || cell?.block.source.k !== "p" || story === undefined || n === undefined) continue;
    const part = byPart.get(story.part) ?? { n, splices: [] };
    part.splices.push(onMark(n, cell.block.source.para.at, set));
    byPart.set(story.part, part);
  }
  const edits = [...byPart].map(([part, { n, splices }]) => ({
    part,
    text: spliceXml(n.t.source, splices),
  }));
  const r = edits.length === 0 ? null : replaceParts(after.doc, edits);
  return r?.ok === true ? { ...after, doc: r.doc } : after;
}
