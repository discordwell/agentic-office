// A placeholder's line with no anchor whose words name a new piece's form, `content: table` over its rows,
// `content: chart column` over a chart's lines or `content: pieces · row` over its items: on a slide that stands, that
// piece built in the slide's empty placeholder of that name, as a new slide's line builds it there, and the receipt
// names the placeholder. Where it is not built the line is named with why, and its lines stay as written: never its
// form's name written as words with the lines under it gone. Words over rows are no form, so their line is named too.
import type { PieceNode, SlideDoc } from "@agentic-office/service/ao/deck";
import { blockLines, newBlocks, type BlockCtx } from "./blocks.ts";
import type { Change, Problem } from "./change.ts";
import { isPicturePlace } from "./place-picture.ts";

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/** The placeholders of words alone, by the names a slide's lines give them (core/pml/names.ts), numbered or not. */
const WORDS_ONLY = /^(?:subtitle|date|footer|slide number|header)(?: \d+)?$/u;

/** Whether the placeholder of this name takes no form, so a line that gives it one keeps the name. */
export const takesWords = (name: string): boolean => name === "title" || WORDS_ONLY.test(name);

/** Whether a piece holds nothing: no words, rows or chart. */
export const isEmpty = (p: PieceNode): boolean =>
  (p.text ?? "") === "" &&
  p.paras.every((x) => x.text === "") &&
  p.rows.length === 0 &&
  p.chart === null;

/** The files a picture is made from. */
const IMAGE = /\.(?:png|jpe?g|gif)$/iu;

/** The new piece a placeholder's line names by its words, read as that piece's own line; null for words. */
export function formLine(p: PieceNode): PieceNode | null {
  const text = p.text ?? "";
  if (/^pieces(?: · |$)/u.test(text) || (/^pieces\b/u.test(text) && p.items.length > 0))
    return { ...p, kind: "pieces", label: text, text: null, facts: [] };
  if (/^chart (?:bar|column|line|pie)\b/u.test(text) || (/^chart\b/u.test(text) && p.chart !== null))
    return { ...p, kind: "chart", label: text, text: null };
  if (/^drawing\b/u.test(text) && p.drawn.length > 0) return { ...p, kind: "drawing", label: text, text: null, facts: [] };
  // A picture keeps the name of its place, which its add names.
  const picture = /^picture(?: ·|:)? +(\S.*)$/u.exec(text);
  if (picture !== null && (IMAGE.test(picture[1] ?? "") || /^picture\b/u.test(nameOf(p)))) return { ...p, kind: "picture", label: nameOf(p), text: picture[1] ?? "" };
  const table = /^table(?: · (.+))?$/u.exec(text);
  if (table === null) return null;
  const facts = [...p.facts, ...(table[1]?.split(" · ") ?? [])];
  return { ...p, kind: "table", label: "table", text: null, facts };
}

/**
 * Why a placeholder's line builds nothing in it, whatever its slide: a form where words alone go, or words over rows.
 * Null for words, and for a form the placeholder may take.
 */
export function wordsAlone(p: PieceNode): string | null {
  const [form, name, text] = [formLine(p), nameOf(p), p.text ?? ""];
  const kind = form?.kind ?? "";
  // A subtitle, a date, a footer or a slide number holds words alone: no table or pieces go in its place.
  if (form !== null && kind !== "chart" && WORDS_ONLY.test(name))
    return `a ${name} holds words alone, not ${kind === "pieces" ? kind : `a ${kind}`}: write its words on the ${name}'s line, and the ${kind} on a slide whose layout has a content placeholder, \`content: ${text}\` over the lines under it (theme.md names each layout's placeholders; a new file in slides/ is a new slide)`;
  if (p.rows.length > 0 && form === null && text !== "")
    return `rows under a placeholder's words are no table, and the words alone would go in: write \`${name}: table\` over the rows for a table in the empty ${name} placeholder, and the words on a line of their own (the title, or a text box)`;
  // A chart would take the title's place, and the slide would have none.
  return form !== null && name === "title"
    ? `a title holds words: write \`${text}\` with no \`title:\` and the lines under it as they are, a piece of its own, and the slide's title on this line`
    : null;
}

/**
 * The slide with each `content: pieces · row`, or another form under a placeholder's name, read as a piece of its own
 * where the slide keeps no placeholder of that name: the one it had is written over, or its layout has none.
 */
export function formsOwn(whole: SlideDoc, now: SlideDoc): SlideDoc {
  if ((now.head?.layout ?? whole.head?.layout) !== whole.head?.layout) return now;
  const stays = new Set(now.pieces.map((p) => p.anchor));
  const own = (p: PieceNode): PieceNode => {
    if (p.anchor !== null || p.kind !== "placeholder" || wordsAlone(p) !== null) return p;
    const named = whole.pieces.filter((x) => x.anchor !== null && nameOf(x) === nameOf(p));
    if (named.some((x) => stays.has(x.anchor) || isEmpty(x))) return p;
    // A picture written over the words of a place, which go, stands in their box: only an empty place takes one by name.
    const form = formLine(p);
    const box = p.box ?? named[0]?.box ?? null;
    return form?.kind === "picture" && box !== null ? { ...form, label: "picture", box } : (form ?? p);
  };
  return { ...now, pieces: now.pieces.map(own) };
}

/**
 * The slide with each line that puts a picture in one of its places read as that place's own: `picture: pier.jpg` with
 * no anchor, and `{a1b2c3} right: picture pier.jpg` on the line of an empty place for any content, beside that place's
 * own line. The places are the slide's empty ones, or those of the layout its head line now names.
 */
export function picturesPlaced(whole: SlideDoc, now: SlideDoc, layouts: Readonly<Record<string, readonly string[]>>): SlideDoc {
  const empty = new Map(whole.pieces.flatMap((p) => (p.anchor !== null && isEmpty(p) ? [[p.anchor, p] as const] : [])));
  const to = now.head?.layout ?? null;
  const places = to === null || to === whole.head?.layout ? [...empty.values()].map(nameOf) : (layouts[to] ?? []);
  const placed = (p: PieceNode): PieceNode => ({ ...p, anchor: null, kind: "placeholder", label: nameOf(p), text: `picture ${(p.text ?? "").trim()}` });
  const pieces = now.pieces.flatMap((p) => {
    const was = empty.get(p.anchor ?? "");
    const text = (p.text ?? "").trim();
    if (was !== undefined && text !== "")
      return !isPicturePlace(nameOf(was)) && formLine(p)?.kind === "picture" ? [was, { ...p, anchor: null, kind: "placeholder" as const, label: nameOf(p) }] : [p];
    return [p.anchor === null && p.kind === "picture" && p.box === null && text !== "" && places.includes(nameOf(p)) ? placed(p) : p];
  });
  return { ...now, pieces };
}

/**
 * The slide with each empty placeholder of `whole` back whose line a form's line of its name is typed over: the form is
 * built there, where the placeholder would be deleted and the form have no place.
 */
export function overEmpty(whole: SlideDoc, now: SlideDoc): SlideDoc {
  if ((now.head?.layout ?? whole.head?.layout) !== whole.head?.layout) return now;
  const stays = new Set(now.pieces.map((p) => p.anchor));
  const free = new Set(whole.pieces.filter((x) => x.anchor !== null && isEmpty(x)));
  const pieces = now.pieces.flatMap((p) => {
    if (p.anchor !== null || p.kind !== "placeholder" || formLine(p) === null || wordsAlone(p) !== null) return [p];
    const same = [...free].filter((x) => nameOf(x) === nameOf(p));
    const slot = same.some((x) => stays.has(x.anchor)) ? undefined : same[0];
    if (slot === undefined) return [p];
    free.delete(slot);
    return [{ ...slot, line: p.line }, p];
  });
  return { ...now, pieces };
}

/** The form's piece built in `slot`, the slide's empty placeholder its line names: its add, then what follows it. */
function formIn(c: BlockCtx, form: PieceNode, slot: PieceNode, problems: Problem[]): Change[] {
  const [into, label] = [slot.anchor ?? "", nameOf(slot)];
  const [add, ...rest] = newBlocks(c, [form], problems);
  if (add === undefined) return [];
  // A chart names the placeholder it goes in; a picture, a table or pieces, its anchor in place of the slide's.
  const { into: _, ...bare } = add.op;
  const op =
    add.tool === "deck.chart"
      ? { ...add.op, into: label }
      : add.tool === "deck.picture"
        ? { ...bare, slide: into }
        : { ...add.op, add: into };
  const what = `${add.what.replace(/ on the slide$/u, "")} in the ${label} placeholder {${into}}`;
  return [{ ...add, what, op, anchors: [...add.anchors, into] }, ...rest];
}

/** Where a placeholder's line goes on a slide that stands. */
export interface FormPlace {
  /** The slide's empty placeholder of the line's name, which it fills. */
  readonly slot: PieceNode | undefined;
  /** The head line changes the slide's layout in the same save: whether the new one has a placeholder of the name. */
  readonly relaid: "has" | "lacks" | null;
}

/** Why a form waits for its slide's new layout, said only where that layout is not written. */
const LATER = "it is built once this slide has its new layout";

/**
 * A placeholder line's changes when its words name a form or sit over rows: the form built in its empty placeholder,
 * or none, with the line named; null for a line of words, which fills its placeholder.
 */
export function formFill(c: BlockCtx, p: PieceNode, at: FormPlace, problems: Problem[]): Change[] | null {
  const [form, name] = [formLine(p), nameOf(p)];
  const refuse = (why: string): Change[] => {
    problems.push({ at: { file: c.file, line: p.line, lines: blockLines([p]) }, why });
    return [];
  };
  const { slot, relaid } = at;
  const kind = form?.kind ?? "";
  const why = wordsAlone(p);
  if (why !== null && WORDS_ONLY.test(name) && form !== null) return refuse(why);
  if (form !== null && why === null && relaid === "has") {
    // Lines that build nothing are named now, and what they stand in place of stays.
    const wrong: Problem[] = [];
    const builds = newBlocks(c, [form], wrong).length > 0;
    problems.push(...(builds ? [{ at: { file: c.file, line: p.line, lines: blockLines([p]) }, why: LATER, later: "layout" as const }] : wrong));
    return [];
  }
  if (slot?.anchor == null) return null;
  if (why !== null) return refuse(why);
  if (form === null) return null;
  if (relaid !== null)
    return refuse(
      `the slide's layout changes in this save: save the head line's change first, and a save after it builds this ${kind} in the placeholder it names`,
    );
  return formIn(c, form, slot, problems);
}
