// Whole blocks as tracked changes: a paragraph, a table or its rows put in or struck, as Word writes them.
import type { TurnStamp } from "@agentic-office/types";
import { escaped, withMark } from "./paragraph.ts";

type Next = () => number;
const REVISED = /^<w:(?:ins|del|moveFrom|moveTo)\b/u;

/** The children of a paragraph after its properties, as markup, each apart. */
function inside(xml: string): { readonly open: string; readonly pPr: string; readonly parts: string[]; readonly close: string } {
  const open = /^<[^>]*>/u.exec(xml)?.[0] ?? "";
  if (open.endsWith("/>")) return { open: open.replace(/\s*\/>$/u, ">"), pPr: "", parts: [], close: "</w:p>" };
  const close = /<\/[^>]*>$/u.exec(xml)?.[0] ?? "";
  const parts = elements(xml.slice(open.length, xml.length - close.length));
  const pPr = parts[0]?.startsWith("<w:pPr") === true ? (parts.shift() ?? "") : "";
  return { open, pPr, parts, close };
}

/** Markup cut into the elements it holds side by side, without the space that some programs set between them. */
export function elements(xml: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let from = 0;
  for (const m of xml.matchAll(/<(\/?)[^\s/>]+(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/gu)) {
    if (depth === 0) from = m.index;
    if (m[1] === "/") depth--;
    else if (m[2] !== "/") depth++;
    if (depth === 0) out.push(xml.slice(from, m.index + m[0].length));
  }
  return out;
}

function paragraph(xml: string, kind: "ins" | "del" | "moveFrom" | "moveTo", stamp: TurnStamp, next: Next): string {
  const { open, pPr, parts, close } = inside(xml);
  const tag = (): string => `<w:${kind} w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}">`;
  let out = "";
  let run = "";
  const flush = (): void => {
    if (run !== "") out += `${tag()}${kind === "del" ? run.replace(/<(\/?)w:t(?=[\s>/])/gu, "<$1w:delText").replace(/<(\/?)w:instrText(?=[\s>])/gu, "<$1w:delInstrText") : run}</w:${kind}>`;
    run = "";
  };
  for (const p of parts) {
    // Words that a colleague's change holds stay that change's; a deletion of them goes inside it.
    if (/^<(?:w:(?:r|fldSimple|sdt|smartTag)|m:oMath)\b/u.test(p)) run += p;
    else if (p.startsWith("<w:hyperlink")) {
      flush();
      const o = /^<[^>]*>/u.exec(p)?.[0] ?? "";
      out += `${o}${paragraph(`<w:p>${p.slice(o.length, p.length - "</w:hyperlink>".length)}</w:p>`, kind, stamp, next).replace(/^<w:p>(?:<w:pPr>.*?<\/w:pPr>)?/su, "").replace(/<\/w:p>$/u, "")}</w:hyperlink>`;
    } else {
      flush();
      out += kind === "del" && REVISED.test(p) && p.startsWith("<w:ins") ? within(p, stamp, next) : p;
    }
  }
  flush();
  // A paragraph whose mark a colleague's change put in or struck stays that change's; so does one with no other words
  // than that change's, as a new last one, which ends in the mark that the line before it had.
  const isAllTheirs = kind === "ins" && parts.some((p) => REVISED.test(p)) && !parts.some((p) => /^<(?:w:(?:r|fldSimple|sdt|smartTag|hyperlink)|m:oMath)\b/u.test(p));
  const pending = isAllTheirs || /<w:rPr>(?:(?!<\/w:rPr>).)*?<w:(?:ins|del|moveFrom|moveTo)\b/su.test(pPr);
  const mark = pending ? pPr : withMark(pPr, { kind, author: stamp.author, date: stamp.date, id: "" }, next);
  return `${open}${mark}${out}${close}`;
}
/** A colleague's insertion whose words are struck. */
function within(ins: string, stamp: TurnStamp, next: Next): string {
  const open = /^<[^>]*>/u.exec(ins)?.[0] ?? "";
  const inner = ins.slice(open.length, ins.length - "</w:ins>".length).replace(/<(\/?)w:t(?=[\s>/])/gu, "<$1w:delText");
  return `${open}<w:del w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}">${inner}</w:del></w:ins>`;
}

function block(xml: string, kind: "ins" | "del", stamp: TurnStamp, next: Next): string {
  if (/^<w:p[\s>/]/u.test(xml)) return paragraph(xml, kind, stamp, next);
  if (/^<w:tr[\s>]/u.test(xml)) return row(xml, kind, stamp, next);
  if (/^<w:tc[\s>]/u.test(xml)) return cell(xml, kind, stamp, next);
  if (!/^<w:(?:tbl|sdt)[\s>]/u.test(xml)) return xml;
  const open = /^<[^>]*>/u.exec(xml)?.[0] ?? "";
  const close = /<\/[^>]*>$/u.exec(xml)?.[0] ?? "";
  return `${open}${elements(xml.slice(open.length, xml.length - close.length)).map((x) => (x.startsWith("<w:sdtContent") ? content(x, kind, stamp, next) : block(x, kind, stamp, next))).join("")}${close}`;
}
function content(xml: string, kind: "ins" | "del", stamp: TurnStamp, next: Next): string {
  const open = /^<[^>]*>/u.exec(xml)?.[0] ?? "";
  if (open.endsWith("/>")) return xml;
  const close = /<\/[^>]*>$/u.exec(xml)?.[0] ?? "";
  return `${open}${elements(xml.slice(open.length, xml.length - close.length)).map((x) => block(x, kind, stamp, next)).join("")}${close}`;
}
function row(xml: string, kind: "ins" | "del", stamp: TurnStamp, next: Next): string {
  const open = /^<[^>]*>/u.exec(xml)?.[0] ?? "";
  const parts = elements(xml.slice(open.length, xml.length - "</w:tr>".length));
  const at = parts.findIndex((p) => p.startsWith("<w:trPr"));
  // A row that a colleague's change put in or struck stays that change's; one put in can be struck.
  const pending = parts[at] ?? "";
  const mark = /<w:del\b/u.test(pending) || (kind === "ins" && /<w:ins\b/u.test(pending)) ? "" : `<w:${kind} w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"/>`;
  const pr = at < 0 ? `<w:trPr>${mark}</w:trPr>` : (parts[at] ?? "").replace(/\s*\/>$/u, "></w:trPr>").replace(/(?=<w:trPrChange\b|<\/w:trPr>$)/u, mark);
  const cells = parts.filter((_, k) => k !== at).map((p) => (p.startsWith("<w:tc") && !p.startsWith("<w:tcPr") ? content(p, kind, stamp, next) : p));
  const ex = cells.findIndex((p) => p.startsWith("<w:tblPrEx"));
  cells.splice(ex + 1, 0, pr);
  return `${open}${cells.join("")}</w:tr>`;
}

/** A cell of a column that comes or goes: Word keeps that on the cell itself, beside its words. */
function cell(xml: string, kind: "ins" | "del", stamp: TurnStamp, next: Next): string {
  const inner = content(xml, kind, stamp, next);
  const mark = `<w:cell${kind === "ins" ? "Ins" : "Del"} w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"/>`;
  const open = /^<[^>]*>/u.exec(inner)?.[0] ?? "";
  const [first = ""] = elements(inner.slice(open.length, inner.length - "</w:tc>".length));
  // A colleague's column stays theirs.
  if (/^<w:tcPr\b.*<w:cell(?:Ins|Del)\b/su.test(first)) return inner;
  if (!first.startsWith("<w:tcPr")) return `${open}<w:tcPr>${mark}</w:tcPr>${inner.slice(open.length)}`;
  return inner.replace(first, () => first.replace(/\s*\/>$/u, "></w:tcPr>").replace(/(?=<w:tcPrChange\b|<\/w:tcPr>$)/u, mark));
}

/** What a moved paragraph leaves where it was until the move is decided: the ends of bookmarks and comments, and a comment's reference. */
const STAYS = /^<w:(?:bookmark|commentRange|perm)(?:Start|End)\b|^<w:r\b[^>]*>(?:<w:rPr\b(?:[^>]*\/>|.*?<\/w:rPr>))?<w:commentReference\b[^>]*\/><\/w:r>$/su;

/**
 * One half of a paragraph that the author of `stamp` moved whole, as Word writes a move and `change` does
 * (revisions/write/moves.ts): `name` links the two, and one decision takes both.
 */
export function movedHalf(xml: string, side: "From" | "To", name: string, stamp: TurnStamp, next: Next): string {
  const id = String(next());
  const { open, pPr, parts, close } = inside(xml);
  const made = inside(paragraph(`${open}${pPr}${parts.filter((p) => side === "From" || !STAYS.test(p)).join("")}${close}`, `move${side}`, stamp, next));
  const begins = `<w:move${side}RangeStart w:id="${id}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}" w:name="${name}"/>`;
  return `${side === "To" ? made.open.replace(/\sw14:(?:paraId|textId)="[^"]*"/gu, "") : made.open}${made.pPr}${begins}${made.parts.join("")}${made.close}<w:move${side}RangeEnd w:id="${id}"/>`;
}

/** A block put in by the author of `stamp`. */
export const written = (xml: string, stamp: TurnStamp, next: Next): string => block(xml, "ins", stamp, next);
/** A block that the author of `stamp` strikes. */
export const struck = (xml: string, stamp: TurnStamp, next: Next): string => block(xml, "del", stamp, next);
