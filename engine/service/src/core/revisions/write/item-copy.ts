// An item of a repeating section written once more, all of it a tracked insertion: its paragraphs, tables and controls as
// they now read, each word in the run that holds it (own-runs.ts). The revisions are the old item's, and so are its
// bookmarks, its comments and what ties a field to data, which the copy would show in its place. Of a section in it the
// copy has one item. Every control gets a w:id of its own.
import type { TurnStamp } from "@agentic-office/types";
import { child, children, type Named } from "../../wml/index.ts";
import { elementRange, tokenText } from "../../xml/index.ts";
import { newPictureIds } from "./blocks.ts";
import type { RevisionIds } from "./ids.ts";
import { ownRuns } from "./own-runs.ts";
import { cellProps, rowProps } from "./tables.ts";
import { closeRevision, insertedRound, markRevision, newRun, openRevision, wAt } from "./xml.ts";

export interface ItemCopy {
  readonly xml: string;
  /** The rows, cells, paragraphs and tables in cells it copies, by where each stands. */
  readonly kept: ReadonlySet<number>;
}

const GONE = ["w:del", "w:moveFrom"];
/** What a control's properties hold that is its own alone. */
const OF_ONE = new Set(["w:id", "w:dataBinding", "w15:dataBinding"]);
const BEFORE_ID = new Set(["w:rPr", "w:alias", "w:tag"]);
const OF_MARK = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);
const OF_PARA = new Set(["w:rPr", "w:sectPr", "w:pPrChange"]);

/**
 * `item` as a tracked insertion right after itself. `idOf`: the w:id of a control's copy, by the control. `goesOn`: the
 * cells that begin a merge down a column which goes on past the item: their copies stand in the midst of it.
 */
export function itemCopy(n: Named, item: number, idOf: (control: number) => number, ids: RevisionIds, stamp: TurnStamp, goesOn: ReadonlySet<number> = new Set()): ItemCopy {
  const w = wAt(n.t, item);
  const kept = new Set<number>();
  const source = (el: number): string => {
    const { from, to } = elementRange(n.t, el);
    return n.t.source.slice(from, to);
  };
  const isGone = (el: number, props: readonly string[], marks: readonly string[]): boolean => {
    const pr = props.reduce((at, name) => child(n, at, name), el);
    return pr >= 0 && marks.some((name) => child(n, pr, name) >= 0);
  };
  const opening = (el: number): string => {
    const pr = child(n, el, "w:sdtPr");
    const props = pr < 0 ? [] : children(n, pr).filter((c) => !OF_ONE.has(n.name[c] ?? ""));
    const at = props.findLastIndex((c) => BEFORE_ID.has(n.name[c] ?? "")) + 1;
    const xml = [...props.slice(0, at).map(source), `<${w.el("id")} ${w.el("val")}="${idOf(el)}"/>`, ...props.slice(at).map(source)];
    return `${tokenText(n.t, el)}<${w.el("sdtPr")}>${xml.join("")}</${w.el("sdtPr")}><${w.el("sdtContent")}>`;
  };
  const closing = `</${w.el("sdtContent")}></${w.el("sdt")}>`;
  const round = insertedRound(w, ids, stamp);
  const inserted = (runs: string): string => `${openRevision(w, "ins", ids, stamp)}${runs}${closeRevision(w, "ins")}`;

  const paragraph = (p: number): string => {
    // A field that shows nothing holds a run all the same, which is new with it.
    const words = ownRuns(n, p, inserted, false, (el, inner) => round(opening(el), inner === "" ? inserted(newRun(w, "", "")) : inner, closing));
    if (words === "" && isGone(p, ["w:pPr", "w:rPr"], GONE)) return "";
    kept.add(p);
    const pPr = child(n, p, "w:pPr");
    const own = (el: number, not: ReadonlySet<string>): string => (el < 0 ? "" : children(n, el).filter((c) => !not.has(n.name[c] ?? "")).map(source).join(""));
    const mark = `<${w.el("rPr")}>${markRevision(w, "ins", ids, stamp)}${own(pPr < 0 ? -1 : child(n, pPr, "w:rPr"), OF_MARK)}</${w.el("rPr")}>`;
    return `<${w.el("p")}><${w.el("pPr")}>${own(pPr, OF_PARA)}${mark}</${w.el("pPr")}>${newPictureIds(words, ids)}</${w.el("p")}>`;
  };
  const block = (el: number): string => {
    switch (n.name[el]) {
      case "w:p":
        return paragraph(el);
      case "w:sdt":
        return control(el);
      case "w:tbl": {
        kept.add(el);
        const head = ["w:tblPr", "w:tblGrid"].map((name) => unchanged(child(n, el, name), `${name}Change`)).join("");
        return `<${w.el("tbl")}>${head}${children(n, el).map(block).join("")}</${w.el("tbl")}>`;
      }
      case "w:tr": {
        if (isGone(el, ["w:trPr"], GONE)) return "";
        kept.add(el);
        const props = `<${w.el("trPr")}>${rowProps(n, el)}${markRevision(w, "ins", ids, stamp)}</${w.el("trPr")}>`;
        return `<${w.el("tr")}>${unchanged(child(n, el, "w:tblPrEx"), "w:tblPrExChange")}${props}${children(n, el).map(block).join("")}</${w.el("tr")}>`;
      }
      case "w:tc":
        if (isGone(el, ["w:tcPr"], ["w:cellDel"])) return "";
        kept.add(el);
        // A cell ends with a paragraph, whatever a pending change took out of it.
        return `<${w.el("tc")}><${w.el("tcPr")}>${goesOn.has(el) ? cellProps(n, el).replace(/(<(?:[\w.-]+:)?vMerge)\b[^>]*\/>/u, "$1/>") : cellProps(n, el)}</${w.el("tcPr")}>${children(n, el).map(block).join("") || emptied(el)}</${w.el("tc")}>`;
      default:
        return "";
    }
  };
  /** The last paragraph of a cell with no words left, which stays in the copy without them. */
  const emptied = (cell: number): string => {
    kept.add(children(n, cell).findLast((c) => n.name[c] === "w:p") ?? -1);
    return `<${w.el("p")}><${w.el("pPr")}><${w.el("rPr")}>${markRevision(w, "ins", ids, stamp)}</${w.el("rPr")}></${w.el("pPr")}></${w.el("p")}>`;
  };
  /** A properties element without its pending change. */
  const unchanged = (el: number, change: string): string => {
    if (el < 0) return "";
    const pending = child(n, el, change);
    return pending < 0 ? source(el) : source(el).replace(source(pending), "");
  };
  const control = (el: number): string => {
    kept.add(el);
    const content = child(n, el, "w:sdtContent");
    const inside = content < 0 ? [] : children(n, content);
    const pr = child(n, el, "w:sdtPr");
    // A new item of the section in it is one that somebody goes on from.
    const shown = pr >= 0 && child(n, pr, "w15:repeatingSection") >= 0 ? inside.slice(0, 1) : inside;
    return round(opening(el), shown.map(block).join(""), closing);
  };
  return { xml: control(item), kept };
}
