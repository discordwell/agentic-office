// The parts a deck keeps its comments in. Since 2021 PowerPoint writes a comment on a shape with its answers inside it,
// open or resolved; before that, one on a point of the slide, an answer beside it naming the comment it answers.
import { R } from "../pml/xml.ts";

export { P, P188, R } from "../pml/xml.ts";
export const P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main";
/** The monikers that name a deck and a slide, and a drawing's shapes. */
export const PC = "http://schemas.microsoft.com/office/powerpoint/2013/main/command";
export const AC = "http://schemas.microsoft.com/office/drawing/2013/main/command";
export const A16 = "http://schemas.microsoft.com/office/drawing/2014/main";

export type CommentKind = "modern" | "legacy";
interface Parts {
  /** The relationship from a slide to its comments, and from the presentation to who wrote them. */
  readonly comments: string;
  readonly authors: string;
  readonly commentsType: string;
  readonly authorsType: string;
  readonly authorsPart: string;
}
const SINCE = "http://schemas.microsoft.com/office/2018/10/relationships";
const OLDER = "application/vnd.openxmlformats-officedocument.presentationml";
export const PARTS: Readonly<Record<CommentKind, Parts>> = {
  modern: {
    comments: `${SINCE}/comments`,
    authors: `${SINCE}/authors`,
    commentsType: "application/vnd.ms-powerpoint.comments+xml",
    authorsType: "application/vnd.ms-powerpoint.authors+xml",
    authorsPart: "/ppt/authors.xml",
  },
  legacy: {
    comments: `${R}/comments`,
    authors: `${R}/commentAuthors`,
    commentsType: `${OLDER}.comments+xml`,
    authorsType: `${OLDER}.commentAuthors+xml`,
    authorsPart: "/ppt/commentAuthors.xml",
  },
};
/** The slide's extension that names the part of its modern comments, and an older comment's that names the one it answers. */
export const COMMENT_REL = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}";
export const THREADING = "{C676402C-5697-4E1C-873F-D02D1690AC5C}";
/** A slide's extension that holds its creation id, which a modern comment names it by. */
export const CREATION = "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}";
