// The look that all of a paragraph's words had, or a table cell's, and that none has since a script wrote them anew:
// python-docx's `paragraph.text = …` and `cell.text = …` put the words into one new run, which shows as the style does.
// An italic note, a red warning, a line of small print and the bold figure of a total look like the text beside them then.
import { cut, listed, type Finding } from "./things.ts";
import type { Side } from "./word-looks.ts";
import type { TextPara, WordRead } from "./word-read.ts";
import { styleLook, typeOf, type Look } from "./word-words.ts";

/** Places named one by one; past this many they are counted. */
const NAMED = 3;
/** The share of its old words that a paragraph holds still at least, to be the same one with a word or two changed. */
const SAME = 0.5;
/** A place to fill in, and a remark to whoever writes: their look goes with them, as it should. */
const TO_GO = /[[\]{}<>]|_{3}|\.{4}|…|\b(?:tb[cda]|draft|insert|placeholder|example|note to)\b/iu;

const MARKS = [
  ["bold", "bold"],
  ["italic", "in italics"],
  ["underlined", "underlined"],
  ["struck", "struck out"],
  ["colour", "in colour"],
] as const;
const has = (l: Look, mark: (typeof MARKS)[number][0]): boolean => l[mark] !== false && l[mark] !== "";

interface Lost {
  readonly to: TextPara;
  readonly marks: number;
  readonly how: readonly string[];
  readonly isNew: boolean;
}

/** What all words of a side had past their style, where nothing is left of it. */
function lostOf(was: WordRead, now: WordRead, s: Side): Lost | null {
  const [old, base] = [was, now].map((r) => styleLook(r.view.wdoc.sheet, s.to.para.styleId)) as [Look, Look];
  const [first] = s.was;
  if (first === undefined || s.from.para.styleId !== s.to.para.styleId) return null;
  const isBare = s.now.every(({ look }) => typeOf(look) === typeOf(base) && look.highlight === "" && MARKS.every(([m]) => look[m] === base[m]));
  if (!isBare) return null;
  const marks = MARKS.filter(([m]) => !has(base, m) && s.was.every((w) => has(w.look, m))).map(([, word]) => word);
  const type = typeOf(first.look);
  // Text set in a new size through its style was to change.
  const size = type !== typeOf(base) && typeOf(old) === typeOf(base) && s.was.every((w) => typeOf(w.look) === type) ? [`in ${type}`] : [];
  const how = [...marks, ...size];
  return how.length === 0 ? null : { to: s.to, marks: marks.length, how, isNew: s.from.words !== s.to.words };
}

/** A cell's row, by the table and the row; null for a paragraph of the text. */
const rowOf = ({ body }: TextPara): string | null => (body?.cell == null ? null : `${body.cell.table} ${body.cell.row}`);

/** `told`: those whose typeface another line names. */
export function lostWhole(was: WordRead, now: WordRead, all: readonly Side[], told: ReadonlySet<TextPara>): Finding[] {
  const lost = all.flatMap((s): (Lost & { readonly s: Side })[] => {
    const l = told.has(s.to) || TO_GO.test(s.from.words) ? null : lostOf(was, now, s);
    return l === null ? [] : [{ ...l, s }];
  });
  const gone = new Set(lost.map((l) => l.to));
  const rows = Map.groupBy(all.filter((s) => s.to.cell), (s) => rowOf(s.to));
  /** Whether the other cells of its row had such a look and show it still. */
  const isAlone = ({ s, how }: (typeof lost)[number]): boolean => {
    const others = (rows.get(rowOf(s.to)) ?? []).filter((o) => o !== s);
    return others.length > 0 && others.every((o) => !gone.has(o.to) && MARKS.every(([m, word]) => !how.includes(word) || (o.was.every((w) => has(w.look, m)) && o.now.every((w) => has(w.look, m)))));
  };
  const heads = new Set([...Map.groupBy(now.paras.flatMap((p) => p.body?.cell ?? []), (c) => c.table).values()].map(([c]) => `${c?.table} ${c?.row}`));
  /** A heading row that went plain as a whole: another line tells of it. */
  const isHead = ({ s }: (typeof lost)[number]): boolean => {
    const row = rowOf(s.to);
    const those = rows.get(row) ?? [];
    return row !== null && heads.has(row) && those.length > 1 && those.every((o) => gone.has(o.to));
  };
  const stands = ({ s }: (typeof lost)[number]): boolean => s.kept.length >= SAME * s.was.length;
  const standing = new Set(lost.filter(stands).flatMap((l) => rowOf(l.s.to) ?? []));
  /** A cell of new words in a row that is the old one by its other cells. */
  const isSameRow = (l: (typeof lost)[number]): boolean => l.isNew && l.to.cell && (standing.has(rowOf(l.to) ?? "") || isAlone(l));
  const slips = lost.filter((l) => !isHead(l) && (stands(l) || isSameRow(l)));
  // One look taken off words that all stand as they stood: somebody may have wished it.
  if (!slips.some((l) => l.isNew) && new Set(slips.map((l) => l.how.join("|"))).size < 2) return [];
  // A size by itself may have been set on purpose.
  if (!slips.some((l) => l.marks > 0)) return [];
  const [one, cells] = [slips.length === 1, slips.every((l) => l.to.cell)];
  const what = cells ? "table cell" : "paragraph";
  const named = slips.slice(0, NAMED).map((l) => `"${cut(l.to.said, 40)}" (${listed(l.how)})`).join(", ");
  return [
    {
      key: `look lost whole ${slips.map((l) => l.to.words.slice(0, 40)).join("|")}`,
      at: "the text",
      seen: `${one ? `a ${what} lost the look it had` : `${slips.length} ${what}s lost the look they had`} and ${one ? "shows" : "show"} as plain text now: ${named}${slips.length > NAMED ? ` and ${slips.length - NAMED} more` : ""}`,
      fix: `Write the words into the run that held the old ones (python-docx: p.runs[0].text, not ${cells ? "cell" : "p"}.text), or give ${one ? "it" : "them"} that look again`,
      rank: 2,
    },
  ];
}
