// One a:p as the writer edits it: its a:pPr, its runs and atoms in order, and its a:endParaRPr. A run or atom the edit
// leaves alone is written back as its source text, so its bytes never change; an edited run is written from its a:rPr
// and its new text. Model run indexes follow core/pml's reading, so a run's effective look can be asked of the model.
// The look an a:pPr states for its paragraph's text (its a:defRPr) stands apart from it, as every run without its own
// takes it; a paragraph whose look is copied or moved states it on its runs first (onRuns).
import { fieldAtom } from "../pieces/text.ts";
import { A, A14, MC } from "../pml/xml.ts";
import { escapeText } from "../xml/escape.ts";
import {
  attribute,
  childElements,
  elementRange,
  localName,
  namespaceOf,
  tagName,
  textContent,
} from "../xml/access.ts";
import { TOKEN, type XmlTokens } from "../xml/tokenize.ts";
import {
  attrOf,
  FILLS,
  newEl,
  PPR_KIDS,
  readEl,
  RPR_ATTRS,
  RPR_KIDS,
  withAttr,
  withKid,
  writeEl,
  type El,
} from "./el.ts";

export type Item =
  /** A text run: index is its run index in the model. */
  | {
      readonly kind: "run";
      readonly rPr: El | null;
      readonly text: string;
      /** The source text; null for a run the edit wrote. */
      readonly raw: string | null;
      readonly index: number | null;
    }
  /** A break, a field, an equation or alternate content: kept whole, its plain text an atom or its words. */
  | {
      readonly kind: "atom";
      readonly text: string;
      readonly raw: string;
      readonly index: number | null;
      readonly what: "break" | "field" | "math" | "alternate";
      /** A break's or field's a:rPr, which a look set on its paragraph writes as it writes the runs'. */
      readonly props?: AtomProps;
    };

/** An atom's a:rPr and its source text on either side, an empty element opened so an a:rPr can go first in it. */
export interface AtomProps {
  readonly rPr: El | null;
  readonly before: string;
  readonly after: string;
}

export interface Para {
  /** The DrawingML prefix with its colon, "a:", or "" when the part binds DrawingML as the default namespace. */
  readonly pfx: string;
  /** The a:p start tag as written, or a new one. */
  readonly open: string;
  /** Its a:pPr but for the a:defRPr in it. */
  readonly pPr: El | null;
  /** Its a:pPr's a:defRPr: the look its runs, breaks, fields and end mark take where they state none. */
  readonly def: El | null;
  readonly items: readonly Item[];
  readonly end: El | null;
  /** Children after a:endParaRPr or of kinds the model does not read, kept as written. */
  readonly tail: readonly string[];
}

const pfxOf = (qname: string): string => {
  const c = qname.indexOf(":");
  return c === -1 ? "" : `${qname.slice(0, c)}:`;
};

const rawOf = (t: XmlTokens, i: number): string => {
  const r = elementRange(t, i);
  return t.source.slice(r.from, r.to);
};

/** How many model runs an mc:AlternateContent gives: one equation, or its Fallback's runs (pml/text.ts). */
function alternateCount(
  t: XmlTokens,
  i: number,
): { readonly n: number; readonly math: boolean; readonly text: string } {
  const kids = childElements(t, i);
  const choice = kids.find(
    (c) => localName(tagName(t, c)) === "Choice" && namespaceOf(t, c) === MC,
  );
  const math =
    choice !== undefined &&
    childElements(t, choice).some(
      (c) => localName(tagName(t, c)) === "m" && namespaceOf(t, c) === A14,
    );
  if (math) return { n: 1, math: true, text: "⟦math⟧" };
  const fallback = kids.find(
    (c) => localName(tagName(t, c)) === "Fallback" && namespaceOf(t, c) === MC,
  );
  const runs =
    fallback === undefined ? [] : childElements(t, fallback).filter((c) => namespaceOf(t, c) === A);
  const text = runs
    .map((c) => {
      const name = localName(tagName(t, c));
      return name === "r" ? textOfRun(t, c) : name === "br" ? "↵" : "";
    })
    .join("");
  return { n: runs.length, math: false, text };
}

function textOfRun(t: XmlTokens, r: number): string {
  const tt = childElements(t, r).find(
    (c) => localName(tagName(t, c)) === "t" && namespaceOf(t, c) === A,
  );
  return tt === undefined ? "" : textContent(t, tt);
}

function rPrOf(t: XmlTokens, r: number): El | null {
  const p = childElements(t, r).find(
    (c) => localName(tagName(t, c)) === "rPr" && namespaceOf(t, c) === A,
  );
  return p === undefined ? null : readEl(t, p);
}

/** The a:rPr of the a:br or a:fld at token i, which comes first among its children. */
function propsOf(t: XmlTokens, i: number): AtomProps {
  const all = elementRange(t, i);
  const p = childElements(t, i).find(
    (c) => localName(tagName(t, c)) === "rPr" && namespaceOf(t, c) === A,
  );
  if (p !== undefined) {
    const r = elementRange(t, p);
    return {
      rPr: readEl(t, p),
      before: t.source.slice(all.from, r.from),
      after: t.source.slice(r.to, all.to),
    };
  }
  const open = t.source.slice(t.start[i], t.start[i + 1]);
  if (t.kind[i] === TOKEN.empty)
    return { rPr: null, before: `${open.slice(0, -2).trimEnd()}>`, after: `</${tagName(t, i)}>` };
  return { rPr: null, before: open, after: t.source.slice(t.start[i + 1], all.to) };
}

/** A run, break, field or equation as an item, with how many model runs it stands for; null for another child. */
function itemOf(t: XmlTokens, c: number, index: number): { item: Item; runs: number } | null {
  const name = localName(tagName(t, c));
  const ns = namespaceOf(t, c);
  const raw = rawOf(t, c);
  if (ns === A && name === "r")
    return { item: { kind: "run", rPr: rPrOf(t, c), text: textOfRun(t, c), raw, index }, runs: 1 };
  if (ns === A && name === "br")
    return {
      item: { kind: "atom", what: "break", text: "↵", raw, index, props: propsOf(t, c) },
      runs: 1,
    };
  if (ns === A && name === "fld")
    return {
      item: {
        kind: "atom",
        what: "field",
        text: fieldAtom(attribute(t, c, "type") ?? ""),
        raw,
        index,
        props: propsOf(t, c),
      },
      runs: 1,
    };
  if (ns === A14 && name === "m")
    return { item: { kind: "atom", what: "math", text: "⟦math⟧", raw, index }, runs: 1 };
  if (ns !== MC || name !== "AlternateContent") return null;
  const alt = alternateCount(t, c);
  return {
    item: { kind: "atom", what: alt.math ? "math" : "alternate", text: alt.text, raw, index },
    runs: alt.n,
  };
}

/** The a:pPr at token i without its a:defRPr, null where it holds nothing else, and that a:defRPr. */
function pPrOf(t: XmlTokens, i: number): Pick<Para, "pPr" | "def"> {
  const own = readEl(t, i);
  const d = childElements(t, i).find(
    (c) => localName(tagName(t, c)) === "defRPr" && namespaceOf(t, c) === A,
  );
  if (d === undefined) return { pPr: own, def: null };
  const rest = withKid(own, ["defRPr"], A, null, PPR_KIDS);
  const bare = rest.attrs.length === 0 && rest.kids.length === 0;
  return { pPr: bare ? null : rest, def: readEl(t, d) };
}

/** Reads the a:p at token i of a part. */
export function readPara(t: XmlTokens, i: number): Para {
  const startText = t.source.slice(t.start[i], t.start[i + 1]);
  const open = t.kind[i] === TOKEN.empty ? `${startText.slice(0, -2).trimEnd()}>` : startText;
  let pPr: El | null = null;
  let def: El | null = null;
  let end: El | null = null;
  const items: Item[] = [];
  const tail: string[] = [];
  let index = 0;
  for (const c of childElements(t, i)) {
    const name = localName(tagName(t, c));
    const ns = namespaceOf(t, c);
    if (ns === A && name === "pPr" && items.length === 0) ({ pPr, def } = pPrOf(t, c));
    else if (ns === A && name === "endParaRPr") end = readEl(t, c);
    else {
      const x = end === null ? itemOf(t, c, index) : null;
      if (x === null) tail.push(rawOf(t, c));
      else {
        items.push(x.item);
        index += x.runs;
      }
    }
  }
  return { pfx: pfxOf(tagName(t, i)), open, pPr, def, items, end, tail };
}

/** The text a reader sees: what doc.edit's expect and doc.search match (core/pieces plainText). */
export function paraText(p: Para): string {
  return p.items.map((x) => x.text).join("");
}

export function runXml(pfx: string, rPr: El | null, text: string): string {
  const props = rPr === null ? "" : writeEl(rPr);
  return `<${pfx}r>${props}<${pfx}t>${escapeText(text)}</${pfx}t></${pfx}r>`;
}

export function itemXml(pfx: string, x: Item): string {
  if (x.kind === "atom") return x.raw;
  return x.raw ?? runXml(pfx, x.rPr, x.text);
}

/** The a:pPr as it is written, its a:defRPr in its place. */
function pPrXml(p: Para): string {
  if (p.def === null) return p.pPr === null ? "" : writeEl(p.pPr);
  const def = { local: "defRPr", xml: writeEl(p.def) };
  return writeEl(withKid(p.pPr ?? newEl(`${p.pfx}pPr`), ["defRPr"], A, def, PPR_KIDS));
}

export function writePara(p: Para): string {
  const name = p.open.slice(1).split(/[\s/>]/u)[0] ?? `${p.pfx}p`;
  return [
    p.open,
    pPrXml(p),
    ...p.items.map((x) => itemXml(p.pfx, x)),
    p.end === null ? "" : writeEl(p.end),
    ...p.tail,
    `</${name}>`,
  ].join("");
}

/** A new empty paragraph in this prefix: `<a:p/>` with an optional a:pPr and a:endParaRPr. */
export function emptyPara(pfx: string, pPr: El | null, end: El | null): Para {
  return { pfx, open: `<${pfx}p>`, pPr, def: null, items: [], end, tail: [] };
}

/** The level a paragraph states, 1 to 9 as a person counts. */
export function levelOf(p: Para): number {
  const raw = p.pPr?.attrs.find(([n]) => n === "lvl")?.[1];
  const n = raw === undefined ? 0 : Number.parseInt(raw, 10);
  return Math.min(9, Math.max(1, (Number.isFinite(n) ? n : 0) + 1));
}

/** Children of which an a:rPr holds one: a run that states one leaves out its paragraph's others. */
const ONE_OF: readonly (readonly string[])[] = [
  FILLS,
  ["effectLst", "effectDag"],
  ["uLnTx", "uLn"],
  ["uFillTx", "uFill"],
];
/** What a paragraph's a:defRPr gives no run: a link, the marks of a checked spelling, a list of extensions. */
const NOT_GIVEN = new Set(["dirty", "err", "hlinkClick", "hlinkMouseOver", "extLst"]);

/** The a:rPr, or an a:endParaRPr, `own` with every property of `def` it leaves out. */
function filledFrom(own: El, def: El): El {
  let out = own;
  for (const [name, value] of def.attrs)
    if (!NOT_GIVEN.has(name) && attrOf(own, name) === undefined)
      out = withAttr(out, name, value, RPR_ATTRS);
  for (const k of def.kids) {
    const others = ONE_OF.find((c) => c.includes(k.local)) ?? [k.local];
    if (NOT_GIVEN.has(k.local) || own.kids.some((x) => x.ns === A && others.includes(x.local)))
      continue;
    out = withKid(out, others, A, k, RPR_KIDS);
  }
  return out;
}

/**
 * The paragraph with the look its a:pPr states for its text stated on each of its runs, breaks, fields and its end mark
 * instead, so that it draws the same and that look can be compared, dropped or copied with its runs'. An equation takes
 * no a:rPr, so a paragraph that holds one keeps its a:defRPr too.
 */
export function onRuns(p: Para): Para {
  const { def, pfx } = p;
  if (def === null) return p;
  const filled = (rPr: El | null, name: string): El => filledFrom(rPr ?? newEl(`${pfx}${name}`), def);
  const items = p.items.map((x): Item => {
    if (x.kind === "run") return { ...x, rPr: filled(x.rPr, "rPr"), raw: null };
    if (x.props === undefined) return x;
    const props = { ...x.props, rPr: filled(x.props.rPr, "rPr") };
    return { ...x, props, raw: `${props.before}${writeEl(props.rPr)}${props.after}` };
  });
  const bare = items.some((x) => x.kind === "atom" && x.props === undefined);
  return { ...p, items, end: filled(p.end, "endParaRPr"), def: bare ? def : null };
}
