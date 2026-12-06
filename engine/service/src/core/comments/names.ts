// The parts a comment lives in: comments.xml holds its text, commentsExtended its thread and done flag,
// commentsIds its durable id and commentsExtensible its UTC date, each related from the main part with a content
// type override. people.xml is written to only when the package has it (inference: Word adds it with the first
// author it records).

const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";

export const NS = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  w15: "http://schemas.microsoft.com/office/word/2012/wordml",
  w16cid: "http://schemas.microsoft.com/office/word/2016/wordml/cid",
  w16cex: "http://schemas.microsoft.com/office/word/2018/wordml/cex",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
} as const;
export type Prefix = keyof typeof NS;

export type CommentPartKind =
  | "comments"
  | "commentsExtended"
  | "commentsIds"
  | "commentsExtensible";

export interface CommentPart {
  readonly kind: CommentPartKind;
  readonly file: string;
  readonly rel: string;
  readonly type: string;
  /** The root element's canonical name. */
  readonly root: string;
}

const MS = "http://schemas.microsoft.com/office";

export const COMMENTS: CommentPart = {
  kind: "comments",
  file: "comments",
  rel: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
  type: `${ML}.comments+xml`,
  root: "w:comments",
};

export const COMMENT_PARTS: readonly CommentPart[] = [
  COMMENTS,
  {
    kind: "commentsExtended",
    file: "commentsExtended",
    rel: `${MS}/2011/relationships/commentsExtended`,
    type: `${ML}.commentsExtended+xml`,
    root: "w15:commentsEx",
  },
  {
    kind: "commentsIds",
    file: "commentsIds",
    rel: `${MS}/2016/09/relationships/commentsIds`,
    type: `${ML}.commentsIds+xml`,
    root: "w16cid:commentsIds",
  },
  {
    kind: "commentsExtensible",
    file: "commentsExtensible",
    rel: `${MS}/2018/08/relationships/commentsExtensible`,
    type: `${ML}.commentsExtensible+xml`,
    root: "w16cex:commentsExtensible",
  },
];

/** Every namespace a new comment part binds, with the extensions marked ignorable as Word writes them. */
export const NEW_PART_NAMESPACES: string =
  (Object.keys(NS) as Prefix[]).map((p) => `xmlns:${p}="${NS[p]}"`).join(" ") +
  ' mc:Ignorable="w14 w15 w16cid w16cex"';
