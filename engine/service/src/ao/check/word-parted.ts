// What stood right together in a Word file and has new words between now: a caption and its table or picture, and a line
// that ends in a colon and the list or the table it leads into. A script that puts a paragraph in "before the table" puts
// it there. Only new paragraphs part them: what was moved, or a new line that leads in itself, may be meant.
import type { OpenDocument } from "@agentic-office/contracts";
import type { WBlock } from "../../core/index.ts";
import { isAside } from "./asides.ts";
import { cut, type Finding } from "./things.ts";
import { pairedParas, wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { tokensOf } from "./word-tokens.ts";

/** More new paragraphs than this are a part of their own. */
const FEW = 3;
/** The most words of a line that is a caption without the style of one. */
const SHORT = 30;
const CAPTION = /^(?:table|figure|fig\.|chart|photo|picture|map|tabelle|abbildung|abb\.|tableau|tabla|figura|tabell|figur|tabel|afbeelding|tabela)\s+\d/iu;
const STYLED = /caption|beschriftung|légende|bildetekst|epígrafe/iu;

/** What the figures of a table are, as its caption goes on to say: "All times in hours", "Mean of three tests". */
const TELLS = /^(?:all \p{L}+ (?:are )?(?:given )?in|(?:figures|values|amounts|prices|times|sizes|numbers|shares|costs) (?:are )?(?:given )?in|in (?:thousands|millions|per ?cent|(?=[\p{Sc}%]))|(?:means?|averages?|medians?|sums?|totals?) (?:of|for|over))(?!\p{L})/iu;
const NOTE = 10;
const isNote = (p: TextPara): boolean => isAside(p.said) || (TELLS.test(p.said) && p.said.split(" ").length <= NOTE);

/** A paragraph of the text or a table of it, no empty line among them. */
interface Unit {
  readonly is: "words" | "picture" | "table";
  /** The paragraph; of a table those of its cells. */
  readonly paras: readonly TextPara[];
}

function unitsOf(read: WordRead): Unit[] {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  const inside = (blocks: readonly WBlock[]): TextPara[] =>
    blocks.flatMap((b) => (b.k === "p" ? (read.at.get(b.at) ?? []) : b.k === "tbl" ? b.rows.flatMap((r) => r.cells.flatMap((c) => inside(c.blocks))) : inside(b.blocks)));
  return body.blocks.flatMap((b): Unit[] => {
    const paras = inside([b]);
    if (b.k === "tbl") return [{ is: "table", paras }];
    const [p] = paras;
    if (b.k !== "p" || p === undefined) return paras.length === 0 ? [] : [{ is: "words", paras }];
    if (p.said !== "") return [{ is: "words", paras }];
    return tokensOf(body.named, "wp:inline", b.at).length > 0 ? [{ is: "picture", paras }] : [];
  });
}

const lone = (u: Unit | undefined): TextPara | null => (u?.is === "words" && u.paras.length === 1 ? (u.paras[0] ?? null) : null);
const isCaption = (p: TextPara): boolean => (STYLED.test(p.body?.style ?? "") || CAPTION.test(p.said)) && p.said.split(" ").length <= SHORT && p.heading === null;
const leadsIn = (p: TextPara): boolean => p.said.endsWith(":") && p.heading === null;

interface Joint {
  readonly line: TextPara;
  readonly kind: "caption" | "lead";
  /** Which way from the line what it stands by is, and what that is. */
  readonly way: 1 | -1;
  readonly by: Unit;
}

function jointsIn(units: readonly Unit[]): Joint[] {
  return units.flatMap((u, k): Joint[] => {
    const line = lone(u);
    if (line === null) return [];
    const [before, after] = [units[k - 1], units[k + 1]];
    if (isCaption(line)) {
      const isOwn = (x: Unit | undefined): x is Unit => x !== undefined && x.is !== "words";
      // Between two of them it is not known whose it is.
      if (isOwn(before) === isOwn(after)) return [];
      return isOwn(after) ? [{ line, kind: "caption", way: 1, by: after }] : isOwn(before) ? [{ line, kind: "caption", way: -1, by: before }] : [];
    }
    const next = lone(after);
    return after !== undefined && leadsIn(line) && line.label === null && (after.is === "table" || (next !== null && next.label !== null)) ? [{ line, kind: "lead", way: 1, by: after }] : [];
  });
}

export function partedFrom(was: OpenDocument, now: OpenDocument): Finding[] {
  const [old, own] = [wordRead(was), wordRead(now)];
  const joints = jointsIn(unitsOf(old));
  if (joints.length === 0) return [];
  const { to } = pairedParas(old, own);
  const units = unitsOf(own);
  const stood = new Set(to.values());
  const isNew = (u: Unit): boolean => u.is === "words" && u.paras.every((p) => !stood.has(p));
  return joints.flatMap(({ line, kind, way, by }): Finding[] => {
    const is = to.get(line);
    const from = units.findIndex((u) => is !== undefined && lone(u) === is);
    if (is === undefined || from < 0) return [];
    let k = from + way;
    const between: Unit[] = [];
    for (let u = units[k]; u !== undefined && isNew(u); k += way, u = units[k]) between.push(u);
    const [met, held] = [units[k], new Set(by.paras.map((p) => to.get(p)))];
    const isBy = met !== undefined && met.is === by.is && (by.is === "picture" || met.paras.some((p) => held.has(p)));
    const news = between.flatMap((u) => u.paras);
    const [first] = news;
    if (!isBy || first === undefined || news.length > FEW || news.some((p) => leadsIn(p) || p.label !== null || p.heading !== null || isCaption(p)) || (kind === "caption" && by.is === "table" && news.length === 1 && isNote(first))) return [];
    const words = `"${cut(way === 1 ? first.said : (news.at(-1)?.said ?? ""))}"`;
    const those = news.length === 1 ? "a new line parts" : `${news.length} new lines part`;
    const them = news.length === 1 ? "it" : "them";
    const thing = by.is === "words" ? "list" : by.is;
    return [
      kind === "caption"
        ? {
            key: `parted caption ${is.said}`,
            at: `the caption "${cut(is.said)}"`,
            seen: `it stood right ${way === 1 ? "above" : "under"} its ${thing}, and ${those} the two now: ${words}`,
            fix: way === 1 ? `Put ${them} above the caption, or under the ${thing}` : `Put ${them} above the ${thing}, or under the caption`,
            rank: 2,
          }
        : {
            key: `parted lead ${is.said}`,
            at: `the line "${cut(is.said)}"`,
            seen: `it led into the ${thing} right under it, and ${those} the two now: ${words}`,
            fix: `Put ${them} above that line, or after the ${thing}`,
            rank: 2,
          },
    ];
  });
}
