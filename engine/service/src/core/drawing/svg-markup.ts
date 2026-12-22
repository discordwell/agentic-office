// An SVG's markup as a tree of elements with their lines. It is typed by an agent, so it is read as any part of a file
// is: no document type, no entity but XML's own five and numbered characters, a bounded length, count and depth.
// Nothing outside the text is ever read. A lone `&` in its words is the character.
import { decodeAttribute, decodeText } from "../xml/escape.ts";
import { attributesOf, isElement, localName, tagName, tokenText } from "../xml/access.ts";
import { TOKEN, tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";

export interface SvgNode {
  readonly name: string;
  readonly attributes: ReadonlyMap<string, string>;
  readonly children: readonly (SvgNode | string)[];
  /** Its line in the text typed, from 1. */
  readonly line: number;
}
export type SvgRead =
  | { readonly ok: true; readonly root: SvgNode }
  | { readonly ok: false; readonly line: number; readonly why: string };

const MAX_CHARS = 200_000;
const MAX_ELEMENTS = 2_000;
const MAX_DEPTH = 32;

const LONE_AMP = /&(?!(?:\w+|#\d+|#x[0-9a-f]+);)/giu;
/** Binds the prefix a link is often written with, `xlink:href`. */
const OPEN = '<svg xmlns:xlink="http://www.w3.org/1999/xlink">';

const lineAt = (source: string, at: number): number => source.slice(0, at).split("\n").length;

/** The line each token starts on. */
function linesOf(t: XmlTokens): number[] {
  const out: number[] = [];
  let line = 1;
  for (let i = 0; i < t.count; i++) {
    out.push(line);
    line += tokenText(t, i).split("\n").length - 1;
  }
  return out;
}

/** The elements of the tree, each with what it holds, made from the last token back so that none calls itself. */
function treeOf(t: XmlTokens): SvgNode {
  const lines = linesOf(t);
  const held = new Map<number, (SvgNode | string)[]>();
  const put = (i: number, x: SvgNode | string): void => {
    const up = t.parent[i] ?? -1;
    const beside = held.get(up);
    if (beside === undefined) held.set(up, [x]);
    else beside.push(x);
  };
  const nodeOf = (el: number): SvgNode => ({
    name: localName(tagName(t, el)),
    attributes: new Map(attributesOf(t, el).map((a) => [localName(a.name), decodeAttribute(a.raw)])),
    children: (held.get(el) ?? []).reverse(),
    line: lines[el] ?? 1,
  });
  // Children come before their element here, so each list is turned round once its element is met.
  for (let i = t.count - 1; i > t.root; i--) {
    if (isElement(t, i)) put(i, nodeOf(i));
    else if (t.kind[i] === TOKEN.text) put(i, decodeText(tokenText(t, i)));
  }
  return nodeOf(t.root);
}

function tooMuch(t: XmlTokens): string | null {
  let [count, deepest] = [0, 0];
  const depth = new Map<number, number>([[-1, 0]]);
  for (let i = 0; i < t.count; i++) {
    if (!isElement(t, i)) continue;
    const d = (depth.get(t.parent[i] ?? -1) ?? 0) + 1;
    depth.set(i, d);
    count++;
    deepest = Math.max(deepest, d);
  }
  if (count > MAX_ELEMENTS) return `it has ${count} elements: a drawing takes ${MAX_ELEMENTS} at most`;
  return deepest > MAX_DEPTH ? `its elements stand ${deepest} deep: ${MAX_DEPTH} at most` : null;
}

/** The text typed as one tree under an `svg` element: its own, or one put round the shapes typed with none. */
export function readMarkup(typed: string): SvgRead {
  if (typed.length > MAX_CHARS)
    return { ok: false, line: 1, why: `it is ${typed.length} characters long: a drawing takes ${MAX_CHARS} at most` };
  const type = /<!(?:DOCTYPE|ENTITY)\b/iu.exec(typed);
  if (type !== null)
    return { ok: false, line: lineAt(typed, type.index), why: `it has a \`${type[0]}\`: a drawing takes none, so leave it out` };
  // A comment, which may hold what XML forbids in one, goes, its lines kept.
  const plain = typed
    .replace(/<!--[\s\S]*?-->/gu, (c) => c.replace(/[^\n]+/gu, ""))
    .replace(/^\s*<\?xml[^>]*\?>/u, "")
    .replace(LONE_AMP, "&amp;");
  const r = tokenizeXml(`${OPEN}${plain}</svg>`);
  if (!r.ok) {
    const line = lineAt(`${OPEN}${plain}`, r.fault.at);
    return { ok: false, line, why: r.fault.detail.replace(/^line \d+, column \d+: /u, "") };
  }
  const why = tooMuch(r.tokens);
  if (why !== null) return { ok: false, line: 1, why };
  const root = treeOf(r.tokens);
  const own = root.children.filter((c): c is SvgNode => typeof c !== "string");
  const only = own.length === 1 && own[0]?.name === "svg" ? own[0] : null;
  return { ok: true, root: only ?? root };
}
