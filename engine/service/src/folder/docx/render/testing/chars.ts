// CommonMark's **, * and ~~ cannot open or close at whitespace, so those three marks are not compared on whitespace
// at a span's edge; <u>, <sup> and <sub> can hold whitespace, so they are compared on every character.
import type { InlineToken, Mark } from "@agentic-office/contracts";

export type Char =
  | { readonly c: string; readonly marks: readonly Mark[] }
  | { readonly tab: true }
  | { readonly br: true }
  | { readonly atom: string }
  | { readonly link: string; readonly children: readonly Char[] };

interface Letter {
  readonly k: "char";
  readonly c: string;
  readonly marks: Set<Mark>;
}
type Node =
  | Letter
  | { readonly k: "free"; readonly out: Char }
  | {
      readonly k: "link";
      readonly target: string;
      readonly children: Node[];
      /** The edge marks that wrap the whole link: every character from its first word to its last has them. */
      readonly wraps: ReadonlySet<Mark>;
    };

const ORDER: readonly Mark[] = ["b", "i", "s", "u", "sub", "sup"];
const EDGE_MARKS: readonly Mark[] = ["b", "i", "s"];
const isSpace = (c: string): boolean => /^\s$/u.test(c);

function lettersIn(nodes: readonly Node[]): Letter[] {
  return nodes.flatMap((n) => (n.k === "char" ? [n] : n.k === "link" ? lettersIn(n.children) : []));
}

function wrapping(children: readonly Node[]): Set<Mark> {
  const letters = lettersIn(children);
  const from = letters.findIndex((x) => !isSpace(x.c));
  const to = letters.findLastIndex((x) => !isSpace(x.c));
  const words = letters.slice(from, to + 1);
  return new Set(EDGE_MARKS.filter((m) => from >= 0 && words.every((x) => x.marks.has(m))));
}

function nodesOf(tokens: readonly InlineToken[], drop: readonly Mark[]): Node[] {
  return tokens.flatMap((t): Node[] => {
    if (t.t === "tab") return [{ k: "free", out: { tab: true } }];
    if (t.t === "line_break") return [{ k: "free", out: { br: true } }];
    if (t.t === "atom") return [{ k: "free", out: { atom: t.token } }];
    if (t.t === "link") {
      const children = nodesOf(t.children, drop);
      return [{ k: "link", target: t.target, children, wraps: wrapping(children) }];
    }
    const marks = t.marks.filter((m) => !drop.includes(m));
    // A line holds no newline: one inside a run prints as a space.
    return Array.from(t.text, (c): Letter => ({
      k: "char",
      c: c === "\n" || c === "\r" ? " " : c,
      marks: new Set(marks),
    }));
  });
}

/** Takes mark m off the whitespace at each end of a run of m: ⇥, ↵ and atoms neither end a run nor stop the trim. */
function trimEdges(nodes: readonly Node[], m: Mark): void {
  let run: Node[] = [];
  const flush = (): void => {
    for (const side of [run, run.toReversed()])
      for (const n of side) {
        if (n.k !== "char" || !isSpace(n.c)) break;
        n.marks.delete(m);
      }
    run = [];
  };
  for (const n of nodes) {
    if (n.k === "free") continue;
    if (n.k === "char" ? n.marks.has(m) : n.wraps.has(m)) run.push(n);
    else flush();
  }
  flush();
}

function settle(nodes: readonly Node[]): Char[] {
  for (const m of EDGE_MARKS) trimEdges(nodes, m);
  return nodes.map((n): Char => {
    if (n.k === "free") return n.out;
    if (n.k === "link") return { link: n.target, children: settle(n.children) };
    return { c: n.c, marks: ORDER.filter((m) => n.marks.has(m)) };
  });
}

/** Tokens as characters with the marks the folder promises to keep, less `drop`, the marks the style gives. */
export function charsOf(tokens: readonly InlineToken[], drop: readonly Mark[] = []): Char[] {
  return settle(nodesOf(tokens, drop));
}
