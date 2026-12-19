// A ↳ line read as what it says, so the diff can tell a pending line turned to "accept" or "reject", a comment turned
// to "resolved", a new "reply #3:" line or a new "comment on" line from one left as it was.
import { readCommentWords, type CommentRead } from "../render/attach.ts";

export type AttachFact =
  | {
      readonly k: "pending";
      /** "pending" as written; "accept" or "reject" when the agent turned it. */
      readonly verb: "pending" | "accept" | "reject";
      readonly yours: boolean;
      readonly kind: string;
      readonly author: string | null;
      readonly date: string;
      readonly text: string | null;
    }
  | {
      readonly k: "comment";
      readonly state: "comment" | "resolved";
      readonly id: string;
      readonly author: string;
      readonly quote: string | null;
      readonly text: string;
    }
  | {
      readonly k: "reply";
      readonly to: string;
      readonly author: string | null;
      readonly text: string;
    }
  /** Another author's pending change whose "pending" the agent turned into "comment": set it aside in a comment. */
  | {
      readonly k: "leave";
      readonly kind: string;
      readonly author: string;
      readonly date: string;
      readonly text: string | null;
    }
  /** A comment line whose "comment" the agent turned into "pending" or "accept": make the change it says. */
  | {
      readonly k: "take";
      readonly verb: "pending" | "accept";
      readonly id: string;
      readonly author: string;
      readonly text: string;
    }
  | { readonly k: "new_comment"; readonly quote: string; readonly text: string }
  | { readonly k: "other"; readonly raw: string };

type Verb = "pending" | "accept" | "reject";
type Groups = readonly (string | undefined)[];

/**
 * A comment line's parts as ao prints it (render/attach.ts), whatever its author's or a reviewer's name holds; read as
 * a "comment" line where the agent turned its first word. null for a line ao does not print so, as one the agent wrote.
 */
const printed = (raw: string): CommentRead | null =>
  readCommentWords(raw) ?? readCommentWords(raw.replace(/^\S+ /u, "comment "));

const FORMS: readonly (readonly [RegExp, (g: Groups) => AttachFact])[] = [
  [
    /^(pending|accept|reject) (.+?) by (.+), (\d{4}-\d{2}-\d{2}|no date)(?:: "([\s\S]*)")?$/u,
    (g) => pending((g[1] ?? "pending") as Verb, false, g[2], g[3] ?? null, g[4], g[5]),
  ],
  [
    /^your (pending|accept|reject) (.+?), (\d{4}-\d{2}-\d{2}|no date)(?:: "([\s\S]*)")?$/u,
    (g) => pending((g[1] ?? "pending") as Verb, true, g[2], null, g[3], g[4]),
  ],
  [
    /^comment on "([\s\S]*?)": ([\s\S]*)$/u,
    (g) => ({ k: "new_comment", quote: g[1] ?? "", text: g[2] ?? "" }),
  ],
  [
    /^(comment|resolved) #(\S+) by (.+?)(?: on "([\s\S]*?)")?: ([\s\S]*)$/u,
    (g) => {
      const read = printed(g[0] ?? "");
      return {
        k: "comment",
        state: g[1] === "resolved" ? "resolved" : "comment",
        id: g[2] ?? "",
        author: read?.author ?? g[3] ?? "",
        quote: read === null ? (g[4] ?? null) : read.quote === "" ? null : read.quote,
        text: read?.text ?? g[5] ?? "",
      };
    },
  ],
  [
    /^comment ((?!#|on ")\S.*?) by (.+), (\d{4}-\d{2}-\d{2}|no date)(?:: "([\s\S]*)")?$/u,
    (g) => ({
      k: "leave",
      kind: g[1] ?? "",
      author: g[2] ?? "",
      date: g[3] ?? "",
      text: g[4] ?? null,
    }),
  ],
  [
    /^(pending|accept) #(\S+) by (.+?)(?: on "[\s\S]*?")?: ([\s\S]*)$/u,
    (g) => {
      const read = printed(g[0] ?? "");
      return {
        k: "take",
        verb: g[1] === "accept" ? "accept" : "pending",
        id: g[2] ?? "",
        author: read?.author ?? g[3] ?? "",
        text: read?.text ?? g[4] ?? "",
      };
    },
  ],
  [
    /^reply #(\S+)(?: by (.+?))?: ([\s\S]*)$/u,
    (g) => ({ k: "reply", to: g[1] ?? "", author: g[2] ?? null, text: g[3] ?? "" }),
  ],
];

function pending(
  verb: Verb,
  yours: boolean,
  kind: string | undefined,
  author: string | null,
  date: string | undefined,
  text: string | undefined,
): AttachFact {
  return {
    k: "pending",
    verb,
    yours,
    kind: kind ?? "",
    author,
    date: date ?? "",
    text: text ?? null,
  };
}

/** The words after "↳ " as a fact. A line that matches no form is "other", and the diff compares it whole. */
export function readAttach(raw: string): AttachFact {
  for (const [form, fact] of FORMS) {
    const m = form.exec(raw);
    if (m !== null) return fact(m);
  }
  return { k: "other", raw };
}
