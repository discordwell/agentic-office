// A ↳ line read as what it says, so the diff can tell a pending line turned to "accept" or "reject", a comment turned
// to "resolved", a new "reply #3:" line or a new "comment on" line from one left as it was.
export type AttachFact =
  | {
      readonly k: "pending";
      /** "pending" as written; "accept" or "reject" when the agent turned it. */
      readonly verb: "pending" | "accept" | "reject";
      readonly yours: boolean;
      readonly kind: string;
      readonly author: string | null;
      readonly date: string;
      /** The words it is on; null where it names none, and for a format change, whose line ends in what it changes. */
      readonly text: string | null;
    }
  /** Every pending change of one author at once (body.ts endUnits); `author` null: the reader's own. */
  | {
      readonly k: "every";
      readonly verb: "pending" | "accept" | "reject";
      readonly author: string | null;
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
  | {
      readonly k: "new_comment";
      readonly quote: string;
      /** The place meant of those the line holds the words at, from 1, as `#2` after the quote names it. */
      readonly nth?: number;
      readonly text: string;
    }
  | { readonly k: "other"; readonly raw: string };

type Verb = "pending" | "accept" | "reject";
type Groups = readonly (string | undefined)[];

const FORMS: readonly (readonly [RegExp, (g: Groups) => AttachFact])[] = [
  [
    /^(your )?(pending|accept|reject): all \d+ changes(?: by (.+))?$/u,
    (g) => ({ k: "every", verb: (g[2] ?? "pending") as Verb, author: g[1] === undefined ? (g[3] ?? "") : null }),
  ],
  [
    /^(pending|accept|reject) ([a-z ]+ change) by (.+?), (\d{4}-\d{2}-\d{2}|no date)(?:: [\s\S]*)?$/u,
    (g) => pending((g[1] ?? "pending") as Verb, false, g[2], g[3] ?? null, g[4], undefined),
  ],
  [
    /^your (pending|accept|reject) ([a-z ]+ change), (\d{4}-\d{2}-\d{2}|no date)(?:: [\s\S]*)?$/u,
    (g) => pending((g[1] ?? "pending") as Verb, true, g[2], null, g[3], undefined),
  ],
  [
    /^(pending|accept|reject) (.+?) by (.+), (\d{4}-\d{2}-\d{2}|no date)(?:: "([\s\S]*)")?$/u,
    (g) => pending((g[1] ?? "pending") as Verb, false, g[2], g[3] ?? null, g[4], g[5]),
  ],
  [
    /^your (pending|accept|reject) (.+?), (\d{4}-\d{2}-\d{2}|no date)(?:: "([\s\S]*)")?$/u,
    (g) => pending((g[1] ?? "pending") as Verb, true, g[2], null, g[3], g[4]),
  ],
  [
    /^comment on "([\s\S]*?)"(?: #([1-9]\d*))?: ([\s\S]*)$/u,
    (g) => ({
      k: "new_comment",
      quote: g[1] ?? "",
      ...(g[2] === undefined ? {} : { nth: Number(g[2]) }),
      text: g[3] ?? "",
    }),
  ],
  [
    /^(comment|resolved) #(\S+) by (.+?)(?: on "([\s\S]*?)")?: ([\s\S]*)$/u,
    (g) => ({
      k: "comment",
      state: g[1] === "resolved" ? "resolved" : "comment",
      id: g[2] ?? "",
      author: g[3] ?? "",
      quote: g[4] ?? null,
      text: g[5] ?? "",
    }),
  ],
  [
    /^comment ([a-z ]+ change) by (.+?), (\d{4}-\d{2}-\d{2}|no date)(?:: [\s\S]*)?$/u,
    (g) => ({ k: "leave", kind: g[1] ?? "", author: g[2] ?? "", date: g[3] ?? "", text: null }),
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
    /^(pending|accept) #(\S+) by (.+?)(?: on "[\s\S]*?"(?: \([^()]*\))?)?: ([\s\S]*)$/u,
    (g) => ({
      k: "take",
      verb: g[1] === "accept" ? "accept" : "pending",
      id: g[2] ?? "",
      author: g[3] ?? "",
      text: g[4] ?? "",
    }),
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

/** The first word of a line's form as a person may write it: "Accepted", "REJECT", "resolve". */
const WORD = /^(your )?(pending|comment|reply|accept(?:ed)?|reject(?:ed)?|resolved?)(?=:? )/iu;

/** The words after "↳ " with the first one as the forms have it: "Rejected deletion by …" as "reject deletion by …". */
export function formed(raw: string): string {
  const own = raw.replace(WORD, (_, your: string | undefined, word: string) => {
    const one = word.toLowerCase().replace(/^(accept|reject)ed$/u, "$1");
    return `${your === undefined ? "" : "your "}${one === "resolve" ? "resolved" : one}`;
  });
  return own === raw || readAttach(own).k === "other" ? raw : own;
}

/** A line of a file, its first word after "↳ " so (formed); any other line as it is. */
export const formedLine = (line: string): string =>
  line.replace(/^(\s*↳ )(.*)$/u, (_, arrow: string, raw: string) => arrow + formed(raw));

/** The words after "↳ " as a fact. A line that matches no form is "other", and the diff compares it whole. */
export function readAttach(raw: string): AttachFact {
  for (const [form, fact] of FORMS) {
    const m = form.exec(raw);
    if (m !== null) return fact(m);
  }
  return { k: "other", raw };
}
