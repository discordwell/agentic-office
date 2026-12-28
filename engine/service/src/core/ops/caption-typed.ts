// The captions whose number is typed, "Figure 2: The crane" in plain words: no field counts them, so a new caption's
// number is right beside the counted ones alone, and the call that puts it in says so.
import type { OpenDocument } from "@agentic-office/contracts";
import { countsIn } from "../contents/captions.ts";
import { listedIn } from "../contents/listed.ts";
import { viewOf } from "../projection/view.ts";
import { paragraphStyleName, type StyleSheet } from "../styles/index.ts";
import type { Story } from "../wml/index.ts";
import { captionsIn, parasIn } from "./caption-copy.ts";

export interface TypedCaption {
  /** Its paragraph, by its token. */
  readonly at: number;
  /** The word before its number, as the file writes it. */
  readonly label: string;
}

const TYPED = new WeakMap<Story, readonly TypedCaption[]>();
const NUMBERED = /^\s*(\p{L}[\p{L}\p{M}.]*)[ \u00a0]+(?:\d+|\p{Lu}(?=[.-]\d))(?:[.-]\d+)*(?!\p{L})/u;
/** What parts a caption's number from its words, or ends one of a number alone; a sentence goes on without: "Figure 2 shows". */
const PARTED = /^\s*(?:[.:)\]|\u2013\u2014-]|⇥|$)/u;

/** The typed captions of a story, in reading order: a label and a number that begin a line of the Caption style, or that a sign parts from the words. A line of a list of captions, with its page, is none. */
export function typedCaptions(story: Story, sheet: StyleSheet): readonly TypedCaption[] {
  const hit = TYPED.get(story);
  if (hit !== undefined) return hit;
  const typed = [...parasIn(story.blocks)].flatMap((p): TypedCaption[] => {
    const { text } = listedIn(p.pieces);
    const [lead, label] = NUMBERED.exec(text) ?? [];
    if (lead === undefined || label === undefined || countsIn(p).length > 0) return [];
    const style = paragraphStyleName(sheet, p.styleId).toLowerCase();
    if (/^(?:toc \d|table of figures)$/u.test(style) || /⇥\d+\s*$/u.test(text)) return [];
    return style === "caption" || PARTED.test(text.slice(lead.length)) ? [{ at: p.at, label }] : [];
  });
  TYPED.set(story, typed);
  return typed;
}

/** The label of the counted caption in the body's paragraph `at`, and the paragraphs of the typed ones with that label; null for no caption. */
export function typedBeside(doc: OpenDocument, at: number): { readonly label: string; readonly typed: readonly number[] } | null {
  const { wdoc } = viewOf(doc);
  const story = wdoc.stories.find((s) => s.scope === "body");
  const own = captionsIn(story).find((c) => c.p.at === at);
  if (story === undefined || own === undefined) return null;
  const label = own.label === "" ? own.series : own.label;
  return { label, typed: typedCaptions(story, wdoc.sheet).flatMap((t) => (t.label.toLowerCase() === label.toLowerCase() ? [t.at] : [])) };
}
