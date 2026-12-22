// One fact of a piece's line in the words people have for it, given in the folder's own: `size 18 pt` and `18pt`, `align
// right`, `color navy`, `white text`, `background F4F1EA`, `blue fill`, `border 1px 1F3A5F`, `no border`.
import { OFFICE_FACES } from "@agentic-office/contracts/marks";
import { PRESET_COLORS } from "../../core/pml/index.ts";

const COLOUR = /^(?:#?([0-9A-Fa-f]{6})|(dk1|lt1|dk2|lt2|tx1|tx2|bg1|bg2|accent[1-6]))$/u;

/** A colour as a save sends it, from its digits, its theme name or its name in English, `navy` or `dark red`; null for none. */
export function colourOf(text: string): string | null {
  const m = COLOUR.exec(text.trim());
  if (m !== null) return m[1]?.toUpperCase() ?? m[2] ?? null;
  return PRESET_COLORS.get(text.trim().toLowerCase().replaceAll(" ", "")) ?? null;
}

const N = String.raw`\d+(?:\.\d+)?`;
/** A figure alone is a size from 5 up: a smaller one is a width or a gap. */
const SIZE = new RegExp(`^(?:(?:font|text)[ -]?size|size|font|text)[:=]? ?(${N}) ?(?:pts?|points?)$|^(?:(?:font|text)[ -]?size|size)[:=]? ?(${N})$|^((?:[5-9]|\\d\\d+)(?:\\.\\d+)?) ?(?:pts?|points?)$`, "iu");
const ALIGN = /^(?:(?:text[ -])?align(?:ed|ment)?[:=]? ?(\w+)|(\w+)[ -]align(?:ed|ment)?|(cent(?:er|re|red))|(justify))$/iu;
const SIDES: Readonly<Record<string, string>> = {
  left: "left-aligned",
  right: "right-aligned",
  center: "centered",
  centre: "centered",
  centered: "centered",
  centred: "centered",
  justify: "justified",
  justified: "justified",
};
const INK = /^(?:(?:text|font|words?)[ -])?colou?r[:=]? ?(\S+(?: \S+)?)$|^(?:text|words|font)[:=]? (\S+(?: \S+)?)$|^(\S+(?: \S+)?) (?:text|words|font)$/iu;
const INK_ON = /^(?:words )?(\S+(?: \S+)?) on (\S+(?: \S+)?)$/iu;
const FILL = /^(?:fill(?:ed)?(?: colou?r)?|background(?:[ -]colou?r)?|bg|shading|shaded)[:=]? (?:with |in )?(\S+(?: \S+)?)$|^(\S+(?: \S+)?) (?:fill|background|bg|shading)$/iu;
const EDGE = "(?:outlined?|border(?:ed)?|stroke|line)";
const OUTLINE = new RegExp(`^${EDGE}(?: colou?r)?[:=]? (.+)$|^(.+?) (?:outline|border|stroke)( ${N} ?p[tx])?$`, "iu");
/** `space after 6 pt`: the room before or after a paragraph. */
const ROOM = new RegExp(`^(?:(?:space|spacing) )?(before|after)[:=]? (${N}) ?pts?$`, "iu");
const NO_FILL = /^(?:(?:no|without(?: an?)?|transparent) (?:fill|background)|unfilled|transparent)$/iu;
const NO_OUTLINE = /^(?:(?:no|without(?: an?)?) (?:border|line|stroke|outline)|borderless|(?:outline|border|stroke)[:=]? none)$/iu;
const FACE = new RegExp(`^(?:(?:font|typeface)[:=]? )?(${OFFICE_FACES})$`, "iu");
const WIDTH = new RegExp(`(?:^| )(${N}) ?(pt|px),?(?= |$)`, "iu");

/** An outline's width and colour, typed in any order: points, or a browser's pixels; one point where none is typed. */
function outlineOf(said: string): string | null {
  const width = WIDTH.exec(said);
  const rest = (width === null ? said : said.replace(width[0], "")).replace(/\bsolid\b/iu, "").replace(/,$/u, "").trim();
  const ink = colourOf(rest);
  return ink === null ? null : `outline ${Number(width?.[1] ?? 1) * (width?.[2]?.toLowerCase() === "px" ? 0.75 : 1)} pt ${ink}`;
}

const inked = (part: string, said: string | undefined): string | null => {
  const colour = said === undefined ? null : colourOf(said);
  return colour === null ? null : `${part} ${colour}`;
};

/** The fact in the folder's words; null where it is none of these. */
export function factMeant(typed: string): string | null {
  const size = SIZE.exec(typed);
  if (size !== null) return `text ${size[1] ?? size[2] ?? size[3] ?? ""} pt`;
  const side = SIDES[(ALIGN.exec(typed)?.slice(1).find((x) => x !== undefined) ?? "").toLowerCase()];
  if (side !== undefined) return side;
  const room = ROOM.exec(typed);
  if (room !== null) return `${room[2] ?? ""} pt ${room[1]?.toLowerCase() ?? ""}`;
  if (NO_FILL.test(typed)) return "no fill";
  if (NO_OUTLINE.test(typed)) return "no outline";
  const face = FACE.exec(typed)?.[1];
  if (face !== undefined) return `font ${face}`;
  const on = INK_ON.exec(typed);
  const both = on === null ? null : [colourOf(on[1] ?? ""), colourOf(on[2] ?? "")];
  if (both !== null && !both.includes(null)) return `words ${both.join(" on ")}`;
  const [ink, fill, edge] = [INK, FILL, OUTLINE].map((form) => form.exec(typed));
  return (
    inked("words", ink?.slice(1).find((x) => x !== undefined)) ??
    inked("fill", fill?.slice(1).find((x) => x !== undefined)) ??
    (edge == null ? null : outlineOf(edge[1] ?? `${edge[2] ?? ""}${edge[3] ?? ""}`))
  );
}

/** Whether words name a piece's edge and give no width, which may stand after them. */
export const edgeBare = (typed: string): boolean => /\b(?:outlined?|border(?:ed)?|stroke|line)\b/iu.test(typed) && !/^(?:no|without)\b/iu.test(typed) && !WIDTH.test(typed);
