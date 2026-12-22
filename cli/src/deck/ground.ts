// A slide's background on its file's first line: `background 0C2340`, its own, as a colour, a gradient by its colours or
// a picture by its name in the deck's file; or `… from its layout`, where that is not the master's. A save makes a
// colour or a picture typed there the slide's own, and takes the slide's own off where the words are deleted.
import { backgroundIn, type Background, type HeadNode } from "@agentic-office/service/ao/deck";
import { relationshipsOf } from "@agentic-office/service/core";
import { drawColor, layoutOf, masterOf, PRESET_COLORS, type ColorContext, type DeckModel, type SlideModel } from "@agentic-office/service/core/pml";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { nameOf } from "./behind.ts";
import { change, q, type Change, type Problem } from "./change.ts";
import { colourOf } from "./diff-colours.ts";

const FROM_LAYOUT = " from its layout";
const MEDIA = /^picture (\S+)$/u;

export interface GroundCtx {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  readonly xml: (part: PartName) => string;
}

function said(c: GroundCtx, part: PartName, colors: ColorContext): string | null {
  const b: Background | null = backgroundIn(c.xml(part));
  if (b === null) return null;
  switch (b.kind) {
    case "colour":
      return nameOf(b.color) ?? drawColor(b.color, colors).rgb;
    case "gradient":
      return `gradient ${b.colors.map((x) => drawColor(x, colors).rgb).join(" to ")}`;
    case "picture":
      return `picture ${relationshipsOf(c.doc, part).find((r) => r.id === b.rel)?.part?.split("/").at(-1) ?? "not in the file"}`;
    case "style":
      return `style ${b.number} of the theme`;
    case "pattern":
      return "pattern";
    case "other":
      return "of another kind";
  }
}

/** What a slide's first line says of its background; null where it is its master's. */
export function groundSaid(c: GroundCtx, slide: SlideModel | undefined, colors: ColorContext | null): string | null {
  if (slide === undefined || colors === null) return null;
  const own = said(c, slide.part, colors);
  if (own !== null) return own;
  const [layout, master] = [layoutOf(c.deck, slide), masterOf(c.deck, slide)];
  const its = layout === null ? null : said(c, layout.part, colors);
  return its === null || (master !== null && its === said(c, master.part, colors)) ? null : `${its}${FROM_LAYOUT}`;
}

/** What a typed background asks: one of the slide's own, none, or what no save makes. */
export type GroundAsked =
  | { readonly ground: { readonly color: string } | { readonly image: string } | { readonly media: string }; readonly says: string }
  | { readonly ground: null; readonly says: string }
  | { readonly why: string };

const IMAGE = /^(?:(?:picture|image|photo)[: ] ?)?"?(.+\.(?:png|jpe?g|gif|bmp|tiff?|webp|heic|svg|emf|wmf))"?$/iu;

/** What the words after `background` ask of a slide whose line has none; `media`: whether the deck holds a picture of that name. */
export function groundAsked(typed: string | null, media: (name: string) => boolean): GroundAsked {
  const words = (typed ?? "none").trim();
  if (words.endsWith(FROM_LAYOUT) || /^none$/iu.test(words)) return { ground: null, says: "taken off, so that its layout's shows" };
  const bare = words.replace(/^(?:fill|colou?r)[: ] ?/iu, "");
  const color = colourOf(bare) ?? PRESET_COLORS.get(bare.toLowerCase()) ?? null;
  if (color !== null) return { ground: { color }, says: `set to ${color}` };
  const held = MEDIA.exec(words)?.[1];
  if (held !== undefined && media(held)) return { ground: { media: held }, says: `set to the deck's picture ${held}` };
  const image = IMAGE.exec(words)?.[1];
  if (image !== undefined) return { ground: { image }, says: `set to the picture ${q(image)}, which fills the slide` };
  return { why: `${q(words)} is no background: write a colour, \`background 0C2340\`, or an image file, \`background photo.png\`` };
}

const GROUND = /^background(?: · |: ?| )(.+)$/iu;
/** A picture fills the slide as it is, so a line that asks it to says no more. */
const FILLING = /(\bbackground\b[^·]*(?: · )?[^·]*?\.(?:png|jpe?g|gif|bmp|tiff?|webp|heic|svg|emf|wmf)["”]?) · crop to fill(?= · |$)/iu;
const ON_HEAD = / · background (.*?)(?= · |$)/u;

/**
 * A slide's lines as they are read: its background typed on a line of its own put on its first, and words said to
 * stand on the colour the first line newly gives said to stand on the background, which no fill of theirs is. `was`:
 * what the slide's first line says of it in the folder.
 */
export function groundRead(typed: readonly string[], was: string | null): string[] {
  const head = typed.findIndex((l) => l.trim() !== "");
  const lines = typed.map((l, k) => (k === head || GROUND.test(l) ? l.replace(FILLING, "$1") : l));
  const first = lines[head] ?? "";
  if (!first.startsWith("#")) return [...lines];
  const notes = lines.findIndex((l) => l.startsWith("notes"));
  const asks = (l: string): string | null => {
    const words = GROUND.exec(l)?.[1] ?? null;
    return words === null || "why" in groundAsked(words, () => false) ? null : words;
  };
  const under = lines.findIndex((l, k) => k > head && (notes < 0 || k < notes) && asks(l) !== null);
  const out = under < 0 ? [...lines] : lines.with(head, `${first.replace(ON_HEAD, "")} · background ${asks(lines[under] ?? "") ?? ""}`).with(under, "");
  const now = ON_HEAD.exec(out[head] ?? "")?.[1] ?? null;
  const asked = now === null || now === was ? null : groundAsked(now, () => false);
  if (asked === null || "why" in asked || asked.ground === null || !("color" in asked.ground)) return out;
  const on = new RegExp(`( · words [^·:]+?) on ${asked.ground.color}(?= · |: |:?$)`, "u");
  return out.map((l) => l.replace(on, "$1 on the slide's background"));
}

/** Whether a slide's first line on disk shows the background an op asked, and what it shows. */
export function groundHeld(ground: unknown, head: Pick<HeadNode, "background"> | null): { readonly holds: boolean; readonly now: string | null } {
  if (head === null) return { holds: false, now: null };
  const shown = head.background;
  const own = shown === null || shown.endsWith(FROM_LAYOUT) ? null : shown;
  const asked = typeof ground === "object" && ground !== null ? ground : null;
  const holds = asked === null ? own === null : "color" in asked ? own === asked.color : own !== null && MEDIA.test(own);
  return { holds, now: shown === null ? "no background of its own" : `background ${shown}` };
}

/** The change that gives a slide the background its first line has now; none where the line asks none or names no background. */
export function groundChange(
  c: { readonly file: string; readonly slide: string; readonly expect: string; readonly after?: string; readonly media: (name: string) => boolean },
  was: string | null,
  now: string | null,
  problems: Problem[],
): Change[] {
  if (now === was) return [];
  const asked = groundAsked(now, c.media);
  if ("why" in asked) {
    problems.push({ at: { file: c.file, line: 1 }, why: asked.why });
    return [];
  }
  if (asked.ground === null && (was === null || was.endsWith(FROM_LAYOUT))) return [];
  const it = c.after === undefined ? `slide {${c.slide}}'s` : "the new slide's";
  const op = { background: c.slide, expect: c.expect, ground: asked.ground };
  return [change({ file: c.file, line: 1 }, `${it} background ${asked.says}`, "deck.slides", op, [c.slide], c.slide, c.after ?? null)];
}

/** Whether the deck holds a picture of this name, as some slide's first line shows it. */
export const mediaIn = (files: Readonly<Record<string, string>>) => (name: string): boolean =>
  Object.values(files).some((t) => t.split("\n", 1)[0]?.includes(` · background picture ${name}`) === true);
