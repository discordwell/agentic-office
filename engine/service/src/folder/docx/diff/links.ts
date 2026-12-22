// The links of a paired line: each stretch of words the line gives an address, or takes one from, is one set_link,
// named by its words in the text the text batch leaves. A stretch may hold new words, words of a link the document has
// and words of none: the core puts one link around it and leaves the rest of a link it cuts (SetLink.split). Its look,
// Word's Hyperlink style, goes on and off with it (marks.ts), so a line's own <u> on such words is that look, no mark.
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import type { Refusal } from "./problems.ts";
import { spanAt } from "./span-at.ts";
import { textOf, type Unit } from "./units.ts";

/** What new text has before its line's marks and link are set: the unit whose run it copies, and its link. */
export interface Given {
  readonly copied: Unit | null;
  readonly link: string | null;
}

const isText = (u: Unit | undefined): u is Unit => u?.kind === "text";

/** Where new text at `from` stands at a link's edge: beside the link, in the look of the nearest words in none. */
function atEdge(units: readonly Unit[], from: number): Unit | null {
  const plain = (u: Unit | undefined): u is Unit => isText(u) && u.link === null;
  const [left, right] = [units[from - 1], units[from]];
  if (plain(left)) return left;
  if (plain(right)) return right;
  return units.slice(0, from).findLast(plain) ?? units.slice(from).find(plain) ?? null;
}

/** What the core gives words that replace units from..to, or go in at `from` (revisions/write/paragraph.ts). */
export function given(units: readonly Unit[], from: number, to: number): Given {
  const [left, right] = [units[from - 1], units[from]];
  const beside = isText(left) ? left : isText(right) ? right : null;
  if (to > from)
    return {
      copied: units.slice(from, to).find(isText) ?? beside,
      link: units[to - 1]?.link ?? null,
    };
  const link = left?.link ?? null;
  return link === (right?.link ?? null)
    ? { copied: beside, link }
    : { copied: atEdge(units, from), link: null };
}

/**
 * `u` as its line shows it where its link changes, from the unit whose run it has or copies: a link's underline is its
 * look, no mark of its line's, and so is a link's own colour where the line names none for its new address.
 */
export function asLinked(u: Unit, from: Unit | null): Unit {
  if (u.link === (from?.link ?? null) || (u.kind !== "text" && u.kind !== "tab")) return u;
  const rest = u.marks.filter((m) => m !== "u");
  const marks = from?.marks.includes("u") === true ? [...rest, "u" as const] : rest;
  const color = u.link === null || from?.link === null ? undefined : from?.look?.color;
  return color === undefined || u.look?.color !== undefined
    ? { ...u, marks }
    : { ...u, marks, look: { ...u.look, color } };
}

/** Each stretch of units under one key, as [from, to, key]. */
function stretches<K>(n: number, key: (i: number) => K): (readonly [number, number, K])[] {
  const out: [number, number, K][] = [];
  for (let i = 0; i < n; i++) {
    const last = out.at(-1);
    if (last !== undefined && last[2] === key(i)) last[1] = i + 1;
    else out.push([i, i + 1, key(i)]);
  }
  return out;
}

const targetOf = (link: string): Extract<DocOp, { op: "set_link" }>["target"] =>
  link.startsWith("#") ? { bookmark: link.slice(1) } : { url: link };

/** The set_link operations that give the text `after`, whose links stand as `has`, the links its line writes. */
export function linkOps(
  anchor: AnchorId,
  after: readonly Unit[],
  has: readonly (string | null)[],
): DocOp[] {
  const text = textOf(after);
  const op = (from: number, to: number, link: string | null): DocOp => ({
    op: "set_link",
    ...spanAt(anchor, text, textOf(after.slice(from, to)), textOf(after.slice(0, from)).length),
    split: true,
    target: link === null ? null : targetOf(link),
  });
  return stretches(after.length, (i) => after[i]?.link ?? null).flatMap(([from, to, link]) => {
    if (link !== null)
      return has.slice(from, to).every((h) => h === link) ? [] : [op(from, to, link)];
    return stretches(to - from, (i) => has[from + i] ?? null).flatMap(([a, b, had]) =>
      had === null ? [] : [op(from + a, from + b, null)],
    );
  });
}

/** A whole address, its scheme with it: https://…, mailto:… and the others Word opens; or a bookmark, #name. */
const ADDRESS =
  /^(?:https?:\/\/[^\s/]\S*|mailto:\S+@\S+|(?!https?:|mailto:)[a-z][a-z0-9+.-]+:\S+|#\S+)$/iu;

/** Every address a link of the document leads to, which a line may write as the folder shows it. */
export function linkTargets(view: BaseView): ReadonlySet<string> {
  const lines = [...view.groups.values()].flat().map((e) => e.line);
  const tokens = lines.flatMap((l) =>
    l.kind === "block" ? l.text : l.kind === "row" ? l.cells.flat(2) : [],
  );
  return new Set(tokens.flatMap((t) => (t.t === "link" ? [t.target] : [])));
}

/** The links a line writes, less those that lead nowhere: their words keep the link they have, and each is refused. */
export class Addresses {
  /** The words given each address that is none, by it. */
  private readonly bad = new Map<string, string>();
  private readonly known: ReadonlySet<string>;

  constructor(known: ReadonlySet<string>) {
    this.known = known;
  }

  /** `u`, whose words have the link `has`, with a link a save can write. */
  settled(u: Unit, has: string | null): Unit {
    if (u.link === null || u.link === has || this.known.has(u.link) || ADDRESS.test(u.link))
      return u;
    this.bad.set(u.link, `${this.bad.get(u.link) ?? ""}${u.ch}`);
    return { ...u, link: has };
  }

  get refused(): Refusal[] {
    return [...this.bad].map(([link, words]) => ({
      code: "not_expressible",
      capability: null,
      said: `The link on "${words.trim()}" was not written: "${link}" is no whole address. Write one such as https://… or mailto:…, or #name for a bookmark.`,
    }));
  }
}
