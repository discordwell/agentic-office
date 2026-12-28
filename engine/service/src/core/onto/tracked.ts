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
  // A paragraph whose mark a colleague's change put in or struck stays that change's.
  const pending = /<w:rPr>(?:(?!<\/w:rPr>).)*?<w:(?:ins|del|moveFrom|moveTo)\b/su.test(pPr);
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
  const mark = `<w:${kind} w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"/>`;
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
  if (!first.startsWith("<w:tcPr")) return `${open}<w:tcPr>${mark}</w:tcPr>${inner.slice(open.length)}`;
  return inner.replace(first, () => first.replace(/\s*\/>$/u, "></w:tcPr>").replace(/(?=<w:tcPrChange\b|<\/w:tcPr>$)/u, mark));
}

const REFERENCE = String.raw`<w:r\b[^>]*>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:commentReference\b[^>]*></w:r>`;
const MARKS = new RegExp(String.raw`<w:(?:bookmark|commentRange)(?:Start|End)\b[^>]*>|${REFERENCE}`, "gsu");
/** A block without the comments and bookmarks on its words, and without its names. */
export const unmarked = (xml: string): string => xml.replace(MARKS, "").replace(/\sw14:(?:paraId|textId)="[^"]*"/gu, "");
/** A block that was put in with the comments it had elsewhere: their references stand outside of that change, and stay in the file where it is rejected. */
export const withOwnComments = (xml: string, next: Next): string =>
  xml.replace(/(<w:ins\b[^>]*[^/]>)(.*?)<\/w:ins>/gsu, (whole, open: string, inner: string) => {
    if (!inner.includes("<w:commentReference")) return whole;
    const words = inner.split(new RegExp(REFERENCE, "su"));
    const references = inner.match(new RegExp(REFERENCE, "gsu")) ?? [];
    return words.map((x, k) => `${x === "" ? "" : `${k === 0 ? open : open.replace(/(\sw:id=)"[^"]*"/u, `$1"${String(next())}"`)}${x}</w:ins>`}${references[k] ?? ""}`).join("");
  });

/** A paragraph that goes elsewhere as it stands, as Word writes a move: what stays in its place, and what stands in the new one. */
export function movedAs(xml: string, stamp: TurnStamp, next: Next): { readonly away: string; readonly here: string } {
  const name = `move${String(next())}`;
  const half = (side: "From" | "To", from: string): string => {
    const id = String(next());
    const range = (edge: "Start" | "End"): string => `<w:move${side}Range${edge} w:id="${id}"${edge === "End" ? "" : ` w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}" w:name="${name}"`}/>`;
    const { open, pPr, parts, close } = inside(paragraph(from, `move${side}`, stamp, next));
    return `${open}${pPr}${range("Start")}${parts.join("")}${close}${range("End")}`;
  };
  return { away: half("From", xml), here: half("To", unmarked(xml)) };
}

/** A block put in by the author of `stamp`. */
export const written = (xml: string, stamp: TurnStamp, next: Next): string => block(xml, "ins", stamp, next);
/** A block that the author of `stamp` strikes. */
export const struck = (xml: string, stamp: TurnStamp, next: Next): string => block(xml, "del", stamp, next);
