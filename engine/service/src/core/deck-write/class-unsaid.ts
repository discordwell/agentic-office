// What a class's members show that its look does not compare (looks.ts), and a new member must state to look like them:
// the capitals most of them switch off, or on, where their layout says otherwise; and for a free text box, whose class
// may keep no face, the face the deck's slides show in place of the theme's.
import { mostVoted, type ClassInfo } from "../pieces/classes.ts";
import type { Member } from "../pieces/members.ts";
import { shownFace } from "../pieces/shown-face.ts";
import { HABIT_MIN_SLIDES } from "../pieces/thresholds.ts";
import { declaredRun, effectiveRun, type DeckModel } from "../pml/index.ts";
import { stateRun, type ClassWhere } from "./class-look.ts";
import { attrOf, newEl, RPR_ATTRS, withAttr, type El } from "./el.ts";

type Caps = ReturnType<typeof effectiveRun>["caps"];

function capsOf(deck: DeckModel, m: Member): Caps | null {
  const run = m.para.runs.findIndex((r) => r.kind === "text" && r.text.trim() !== "");
  return run < 0 ? null : effectiveRun(deck, m.slide, m.at, m.paragraph, run).caps;
}

/** The capitals most of the class's slides show, where their layout gives others; null where it gives the same. */
function capsHabit(deck: DeckModel, c: ClassInfo): Caps | null {
  if (c.declared === null) return null;
  const won = mostVoted(c.members, (m) => capsOf(deck, m), HABIT_MIN_SLIDES);
  if (won === null) return null;
  const { slide, at, paragraph } = won.member;
  return declaredRun(deck, slide, at, paragraph).caps === won.key ? null : (won.key as Caps);
}

/** An a:rPr naming the face alone, or `rPr` with it. */
export const faced = (rPr: El | null, face: string, pfx: string): El =>
  stateRun(rPr ?? newEl(`${pfx}rPr`), { face: { ref: { name: face }, name: face } }, pfx);

/** `rPr` with what the class leaves unsaid stated, but for what it states itself. */
export function unsaid(deck: DeckModel, rPr: El, c: ClassInfo | null, where: ClassWhere, pfx: string): El {
  const caps = c === null || attrOf(rPr, "cap") !== undefined ? null : capsHabit(deck, c);
  const cased = caps === null ? rPr : withAttr(rPr, "cap", caps, RPR_ATTRS);
  const face = where.role === "text" && !cased.kids.some((k) => k.local === "latin") ? shownFace(deck, where.slide.master) : null;
  return face === null ? cased : faced(cased, face, pfx);
}
