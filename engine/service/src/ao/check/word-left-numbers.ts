// Typed numbers that stand under a heading the change numbered anew and still count from its old number: "2.1 Starting it"
// under "3. The pump", which was "2. The pump" before a section was put in over it.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, listed, type Finding } from "./things.ts";
import { numberedByHand } from "./word-hand-heads.ts";
import { wordRead, type TextPara } from "./word-read.ts";

/** A heading's number, typed or its list's, and its words: "2. The pump", "Section 2: The pump", "Appendix B: Prices". */
const NUMBER = /^(\d{1,2}(?:\.\d{1,2})*)[.):]?\s+(?=\p{L})/u;
const LABELLED = /^(Section|Chapter|Part|Article|Appendix|Annex|Schedule|Kapitel|Teil|Anhang|Anlage|Chapitre|Annexe|Capítulo|Anexo|Hoofdstuk|Bijlage|Bilaga|Bilag|Vedlegg)\s(\d{1,2}|\p{Lu})(?=\s?[:.–—|-]|\s|$)/iu;
/** Lines told one by one. */
const NAMED = 2;
/** So many plain lines that count from 1 are the points of a section; one may begin with a measure, as "2.5 litres". */
const LEAST = 2;

interface Point {
  readonly p: TextPara;
  /** Its number behind the heading's, "1" of "2.1". */
  readonly own: string;
}
interface Head {
  readonly p: TextPara;
  readonly number: string;
  readonly title: string;
  /** What stands under it, up to the next heading of its level. */
  readonly under: readonly TextPara[];
}

/** The numbered headings of a file by their words, those alone whose words stand over one part of it. */
function headsOf(doc: OpenDocument): Map<string, Head> {
  const read = wordRead(doc);
  const bold = numberedByHand(read);
  const paras = read.paras.filter((p) => p.said !== "" && !p.cell);
  const all = paras.flatMap((p, i): Head[] => {
    if (p.heading === null && !bold.has(p)) return [];
    const label = p.label === null ? null : (/^(?:\p{L}+\s)?(\d{1,2}(?:\.\d{1,2})*|\p{Lu})[.):]?$/u.exec(p.label.trim())?.[1] ?? null);
    const [typed, worded] = [NUMBER.exec(p.said), LABELLED.exec(p.said)];
    const number = label ?? typed?.[1] ?? worded?.[2];
    if (number === undefined) return [];
    const title = label === null ? p.said.replace(typed === null ? LABELLED : NUMBER, worded?.[1] ?? "") : p.said;
    const level = (q: TextPara): number => q.heading ?? (bold.has(q) ? (NUMBER.exec(q.said)?.[1]?.split(".").length ?? 1) : Infinity);
    const end = paras.findIndex((q, k) => k > i && level(q) <= level(p));
    return [{ p, number, title: title.toLowerCase(), under: paras.slice(i + 1, end === -1 ? undefined : end) }];
  });
  return new Map([...Map.groupBy(all, (h) => h.title)].flatMap(([title, hs]) => (hs.length === 1 && hs[0] !== undefined ? [[title, hs[0]] as const] : [])));
}

/** The lines under a heading whose typed numbers begin with `number`. */
function pointsOf(h: Head, number: string): Point[] {
  const begins = new RegExp(`^${number.replaceAll(".", "\\.")}${/^\d/u.test(number) ? "\\." : "[.-]?"}(\\d{1,2}(?:\\.\\d{1,2})*)[.):]?\\s`, "u");
  return h.under.flatMap((p) => {
    const own = p.label === null ? begins.exec(p.said)?.[1] : undefined;
    return own === undefined ? [] : [{ p, own }];
  });
}

export function leftNumbers(was: OpenDocument, now: OpenDocument): Finding[] {
  const old = headsOf(was);
  const told = new Set<TextPara>();
  // The deepest first: what stands under a point numbered anew is told with that point.
  const heads = [...headsOf(now).values()].toSorted((a, b) => b.number.split(".").length - a.number.split(".").length);
  return heads.flatMap((h) => {
    const before = old.get(h.title);
    if (before === undefined || before.number === h.number || /^\d/u.test(before.number) !== /^\d/u.test(h.number)) return [];
    const stood = pointsOf(before, before.number);
    if (stood[0]?.own !== "1" || (stood.length < LEAST && stood[0].p.heading === null)) return [];
    const lines = new Set(stood.map(({ p }) => p.said));
    const left = pointsOf(h, before.number).filter(({ p }) => !told.has(p) && lines.has(p.said));
    if (left.length === 0) return [];
    for (const { p } of left) told.add(p);
    const more = left.length - NAMED;
    const anew = (own: string, p: TextPara): string => p.said.slice(0, p.said.indexOf(own, before.number.length)).replace(before.number, h.number) + own;
    const numbers = left.slice(0, NAMED).map(({ p, own }) => anew(own, p));
    return [
      {
        key: `left numbers ${h.title}`,
        at: `the heading "${cut(h.p.label === null ? h.p.said : `${h.p.label} ${h.p.said}`)}"`,
        seen: `its number was ${before.number} before, and what stands under it still counts from there: ${listed([...left.slice(0, NAMED).map(({ p }) => `"${cut(p.said, 32)}"`), ...(more > 0 ? [`${more} more`] : [])])}`,
        fix: `Number ${left.length === 1 ? "it" : "them"} ${more > 0 ? `${numbers.join(", ")} and so on` : listed(numbers)}, and what the text refers to by ${left.length === 1 ? "that number" : "those numbers"}`,
        rank: 2,
      },
    ];
  });
}
