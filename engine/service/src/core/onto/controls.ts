// The fields of a form in three versions made one: content controls, and the older fields for words, boxes and lists.
// Each is found again by its id or name, and by its title, tag and kind where a program numbered it anew. One that holds a value,
// as a tick, a choice, a date or a hint, is one word of its line whatever it holds, and its value comes whole or not at
// all: half of one date and half of another is a day that nobody gave.
import type { Atom, Wrap } from "../bring/atoms.ts";
import { child, controlProps, type Named } from "../wml/index.ts";
import { elementRange, textContent } from "../xml/index.ts";
import { propsIn, type Prop } from "./props.ts";

/** A content control of one version. */
export interface Control {
  readonly id: string;
  readonly called: string;
  /** It holds a value of its kind, or shows its hint or nothing: more than words that two people can write in. */
  readonly whole: boolean;
  readonly tick: boolean;
  /** All that a reader sees of what it holds, and the tracked changes in that. */
  readonly value: string;
}

/** `leads`: what the pictures in it are. */
export function controlAt(n: Named, el: number, leads: string): Control {
  const props = controlProps(n, el);
  const id = props.pr < 0 ? -1 : child(n, props.pr, "w:id");
  const idIs = id < 0 ? "" : (/\sw:val="([^"]*)"/u.exec(sourceOf(n, id))?.[1] ?? "");
  const { shown, isEmpty } = contentOf(n, props.content);
  const words = props.kind === "rich_text" || props.kind === "plain_text";
  const forms = words || ["combo_box", "drop_down", "date", "checkbox", "picture"].includes(props.kind);
  return {
    id: idIs,
    called: [props.kind, props.title ?? "", props.tag ?? ""].join("\u0000"),
    whole: forms && (!words || props.placeholder || isEmpty),
    tick: props.box !== null,
    value: [props.placeholder ? "hint" : "", props.box === null ? "" : String(props.box.checked), shown, leads].join("\u0001"),
  };
}
const sourceOf = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};

/** What the content of a control reads, however it is cut into runs, with whose change each word is; `isEmpty`: pending changes strike all of it. */
function contentOf(n: Named, content: number): { readonly shown: string; readonly isEmpty: boolean } {
  if (content < 0) return { shown: "", isEmpty: true };
  let out = "";
  let isEmpty = true;
  let struck = -1;
  const last = n.t.pair[content] ?? content;
  for (let i = content + 1; i < last; i++) {
    const name = n.name[i] ?? "";
    if (/^w:(?:del|moveFrom)$/u.test(name)) struck = Math.max(struck, n.t.pair[i] ?? i);
    if (i > struck && (OBJECTS.test(name) || (name === "w:t" && textContent(n.t, i) !== ""))) isEmpty = false;
    if (name === "w:t" || name === "w:delText") out += textContent(n.t, i);
    else if (/^w:(?:ins|del|moveFrom|moveTo)$/u.test(name)) {
      const by = /^<[^>]*>/u.exec(sourceOf(n, i))?.[0] ?? "";
      out += `\u0002${name}${["author", "date"].map((k) => new RegExp(`\\sw:${k}="([^"]*)"`, "u").exec(by)?.[1] ?? "").join()}\u0002`;
    } else if (name === "w:p" || OBJECTS.test(name)) out += `\u0003${name === "w:sym" ? sourceOf(n, i) : name}`;
  }
  // One paragraph round the words, as a control beside others has it, is no sign of its own.
  return { shown: out.replace(/^\u0003w:p(?!.*\u0003w:p(?:\u0003|$))/su, ""), isEmpty };
}
/** What a run shows beside words. */
const OBJECTS = /^w:(?:tab|br|cr|sym|drawing|pict|object|footnoteReference|endnoteReference|fldChar)$/u;

/** The controls of one version by their elements, each with the name that all three share, and those that are merged whole. */
export interface Known {
  readonly side: string;
  readonly nameOf: ReadonlyMap<number, string>;
  readonly whole: ReadonlySet<string>;
  /** Those that every version has. */
  readonly shared: ReadonlySet<string>;
  readonly control: (el: number) => Control;
}
const isEmptied = (a: Atom): a is Extract<Atom, { k: "item" }> => a.k === "item" && a.key === "⟦w:sdt⟧";
/** The controls that these atoms stand in or are, in their order. */
function controlsIn(atoms: readonly Atom[]): Set<number> {
  const out = new Set<number>();
  for (const a of atoms) {
    for (const w of a.chain) if (w.name === "w:sdt") out.add(elementOf(w));
    if (isEmptied(a)) out.add(a.at);
  }
  return out;
}
const elementOf = (w: Wrap): number => Number(w.key.slice(w.key.indexOf(":") + 1));

export interface Holds {
  readonly side: string;
  readonly atoms: readonly Atom[];
  readonly control: (el: number) => Control;
}
/** Which of `some` is which of `first`: by its id, and one that a program numbered anew by what it is called, in order. */
export function sameControls(first: readonly Control[], some: readonly Control[]): Map<number, number> {
  const out = new Map<number, number>();
  const taken = new Set<number>();
  const take = (k: number, to: number): void => void (to >= 0 && (out.set(k, to), taken.add(to)));
  some.forEach(({ id }, k) => take(k, id === "" ? -1 : first.findIndex((x, i) => x.id === id && !taken.has(i))));
  some.forEach(({ called }, k) => {
    if (!out.has(k)) take(k, first.findIndex((x, i) => x.called === called && !taken.has(i)));
  });
  return out;
}
/** `versions`: `base` first, where there is one. */
export function knownControls(versions: readonly Holds[]): Known[] {
  const all = versions.map(({ atoms, control }) => [...controlsIn(atoms)].map((el) => ({ el, is: control(el) })));
  const [first = []] = all;
  const names = first.map(({ is }, k) => (is.id === "" ? `~${String(k)}` : is.id));
  const named = all.map((some, v) => {
    const same = v === 0 ? null : sameControls(first.map((x) => x.is), some.map((x) => x.is));
    return new Map(some.map(({ el, is }, k) => [el, names[same === null ? k : (same.get(k) ?? -1)] ?? `new ${is.id === "" ? `~${String(k)}` : is.id}`] as const));
  });
  const whole = new Set(all.flatMap((some, v) => some.flatMap(({ el, is }) => (is.whole ? [named[v]?.get(el) ?? ""] : []))));
  const shared = new Set(names.filter((name) => named.every((some) => [...some.values()].includes(name))));
  return versions.map(({ side, control }, v) => ({ side, nameOf: named[v] ?? new Map<number, string>(), whole, shared, control }));
}
/** The name of the control that a wrapper is; undefined for any other. */
export const nameIn = (known: Known, w: Wrap): string | undefined => (w.name === "w:sdt" ? known.nameOf.get(elementOf(w)) : undefined);

/** The control for words that an atom stands in, where all versions have it: "" for none. */
export function placeIn(a: Atom, known: Known): string {
  if (known.shared.size === 0) return "";
  const name = nameIn(known, a.chain.findLast((w) => w.name === "w:sdt") ?? NO_WRAP);
  return name !== undefined && known.shared.has(name) ? name : "";
}
const NO_WRAP: Wrap = { name: "", open: "", close: "", key: "", rev: null };

/** What a form's field in a line holds, or a text box. */
export interface Filled {
  readonly value: string;
  /** Word keeps no tracked change of it, which a note then names. */
  readonly untracked: string | null;
  /** The control round it; null for an older field and for a text box. */
  readonly wrap: Wrap | null;
  /** The element of a text box, whose paragraphs are made one like any others. */
  readonly box?: number;
  /** Which atoms of an older field are the words that it holds. */
  readonly words?: readonly [number, number];
}
/** The control that begins at an atom and is one word of its line: its name, what it holds, and whether an atom is in it. */
export function wholeAt(a: Atom, known: Known): { readonly name: string; readonly field: Filled; readonly holds: (b: Atom) => boolean } | null {
  if (known.whole.size === 0) return null;
  if (isEmptied(a)) {
    const name = known.nameOf.get(a.at) ?? "";
    const [, open = "", close = ""] = /^(.*?<w:sdtContent\b[^>]*?)\s*\/?>.*?((?:<\/w:sdtContent>)?<\/w:sdt>)$/su.exec(a.xml) ?? [];
    const wrap: Wrap = { name: "w:sdt", open: `${open}>`, close: close.startsWith("</w:sdtContent>") ? close : `</w:sdtContent>${close}`, key: `${known.side}:${String(a.at)}`, rev: null };
    return known.whole.has(name) && open !== "" ? { name, field: { value: known.control(a.at).value, untracked: null, wrap }, holds: (b) => b === a } : null;
  }
  const wrap = a.chain.find((w) => known.whole.has(nameIn(known, w) ?? ""));
  if (wrap === undefined) return null;
  const is = known.control(elementOf(wrap));
  return { name: nameIn(known, wrap) ?? "", field: { value: is.value, untracked: is.tick ? "a tick" : null, wrap }, holds: (b) => b.chain.some((w) => w.key === wrap.key) };
}

/** What stands in a control's properties, in their order (CT_SdtPr, ECMA-376 17.5.2.38). */
const ORDER = "rPr alias tag id lock placeholder temporary showingPlcHdr dataBinding".split(" ").map((x) => `w:${x}`);
const PR = /<w:sdtPr\b[^>]*\/>|<w:sdtPr\b.*?<\/w:sdtPr>/su;
/** The attribute of each kind of control that says what it holds, beside its words. */
const HELD: Readonly<Record<string, string>> = { "w:date": "w:fullDate", "w:dropDownList": "w:lastValue", "w:comboBox": "w:lastValue" };
const CHECKED = /<w14:checked\b[^>]*\/>/u;

/** A control's opening, `now`, with what another's says of the value it holds: a tick, a date's day, and whether its words are its hint. */
export function openedAs(now: string, other: string): string {
  const [pr, from] = [PR.exec(now)?.[0], PR.exec(other)?.[0]];
  if (pr === undefined || from === undefined) return now;
  const theirs = new Map(propsIn(from).map((p) => [p.name, p.xml] as const));
  const props = propsIn(pr).flatMap(({ name, xml }): Prop[] => {
    if (name === "w:showingPlcHdr") return [];
    const [like, held] = [theirs.get(name), HELD[name]];
    if (like === undefined) return [{ name, xml }];
    if (held !== undefined) {
      const said = new RegExp(`^<[^>]*?(\\s${held}="[^"]*")`, "u").exec(like)?.[1] ?? "";
      return [{ name, xml: xml.replace(new RegExp(`^(<[^>]*?)\\s${held}="[^"]*"`, "u"), "$1").replace(/^<[^\s/>]+/u, (tag) => `${tag}${said}`) }];
    }
    if (name !== "w14:checkbox") return [{ name, xml }];
    const tick = CHECKED.exec(like)?.[0] ?? '<w14:checked w14:val="0"/>';
    return [{ name, xml: CHECKED.test(xml) ? xml.replace(CHECKED, tick) : xml.replace(/^(<[^>]*?)\s*\/>$/u, "$1></w14:checkbox>").replace(/^<[^>]*>/u, (tag) => `${tag}${tick}`) }];
  });
  const hint = theirs.get("w:showingPlcHdr");
  if (hint !== undefined) {
    const last = props.findLastIndex((p) => ORDER.includes(p.name) && ORDER.indexOf(p.name) < ORDER.indexOf("w:showingPlcHdr"));
    props.splice(last + 1, 0, { name: "w:showingPlcHdr", xml: hint });
  }
  return now.replace(PR, () => `<w:sdtPr>${props.map((p) => p.xml).join("")}</w:sdtPr>`);
}

// The older fields that show no words: what they hold stands in the data of their begin mark (w:ffData, 17.16.17).
const BOX = /<w:checkBox\b[^>]*\/>|<w:checkBox\b.*?<\/w:checkBox>/su;
const LIST = /<w:ddList\b[^>]*\/>|<w:ddList\b.*?<\/w:ddList>/su;
const valueIn = (props: readonly Prop[], ...names: readonly string[]): string | undefined => {
  const at = names.map((name) => props.find((p) => p.name === name)).find((p) => p !== undefined);
  return at === undefined ? undefined : (/\sw:val="([^"]*)"/u.exec(at.xml)?.[1] ?? "1");
};
const entriesOf = (props: readonly Prop[]): string[] => props.flatMap((p) => (p.name === "w:listEntry" ? [valueIn([p], p.name) ?? ""] : []));

/** What an older box or list holds, by its begin mark; null for any other field. */
export function olderHeld(xml: string): Filled | null {
  const [box, list] = [BOX.exec(xml)?.[0], LIST.exec(xml)?.[0]];
  if (box !== undefined) return { value: String(/^(?:1|true|on)$/u.test(valueIn(propsIn(box), "w:checked", "w:default") ?? "0")), untracked: "a tick", wrap: null };
  if (list === undefined) return null;
  const props = propsIn(list);
  return { value: entriesOf(props)[Number(valueIn(props, "w:result", "w:default") ?? 0)] ?? "", untracked: "the choice of an older list", wrap: null };
}
const NAME = /<w:name\s+w:val="([^"]*)"/u;
/** The older fields' names that each version has once: another version's field of that name is the same one. */
export function olderNames(versions: readonly (readonly Atom[])[]): ReadonlySet<string> {
  const counts = versions.map((atoms) => {
    const out = new Map<string, number>();
    for (const a of atoms) if (a.k === "item" && a.xml.includes("<w:ffData")) out.set(NAME.exec(a.xml)?.[1] ?? "", (out.get(NAME.exec(a.xml)?.[1] ?? "") ?? 0) + 1);
    return out;
  });
  return new Set([...(counts[0]?.keys() ?? [])].filter((name) => name !== "" && counts.every((c) => c.get(name) === 1)));
}
/** An older field by its atoms, as one word: what it is, and what it holds; null for any other field. */
export function olderAt(atoms: readonly Atom[], names: ReadonlySet<string>): { readonly key: string; readonly field: Filled } | null {
  const [begin] = atoms;
  if (begin?.k !== "item" || !begin.xml.includes("<w:ffData")) return null;
  const name = NAME.exec(begin.xml)?.[1] ?? "";
  const own = names.has(name) ? ` ${name}` : "";
  const held = olderHeld(begin.xml);
  if (held !== null) return { key: `⟦older field${own}⟧`, field: held };
  const at = atoms.findIndex((a) => a.k === "item" && a.key === "⟦field separate⟧");
  if (at < 0 || !begin.xml.includes("<w:textInput") || atoms.slice(1).some((a) => a.k === "item" && a.key === "⟦field begin⟧")) return null;
  const words: readonly [number, number] = [at + 1, atoms.length - 1];
  const value = atoms.slice(...words).map((a) => `${revisionsOf(a, begin.chain.length)}${a.k === "char" ? a.ch : a.k === "item" ? a.key : ""}`).join("");
  // Word shows five wide spaces in a field that holds nothing.
  return { key: `⟦older field${own}⟧`, field: { value: value.trim() === "" ? "" : value, untracked: null, wrap: null, words } };
}
const revisionsOf = (a: Atom, from: number): string => a.chain.slice(from).flatMap((w) => (w.rev === null ? [] : [`\u0002${w.rev.kind},${w.rev.author},${w.rev.date}\u0002`])).join("");

/** The begin mark `now` holding what `theirs` holds. A choice that the list of `now` lacks comes with the list. */
export function olderAs(now: string, theirs: string): string {
  const held = olderHeld(theirs);
  if (held === null) return now;
  const ticked = (box: string): string => {
    const props = propsIn(box).filter((p) => p.name !== "w:checked");
    return `<w:checkBox>${props.map((p) => p.xml).join("")}<w:checked w:val="${held.value === "true" ? "1" : "0"}"/></w:checkBox>`;
  };
  const chosen = (list: string): string => {
    const props = propsIn(list).filter((p) => p.name !== "w:result");
    const at = entriesOf(props).indexOf(held.value);
    if (at < 0) return LIST.exec(theirs)?.[0] ?? list;
    return `<w:ddList><w:result w:val="${String(at)}"/>${props.map((p) => p.xml).join("")}</w:ddList>`;
  };
  return now.replace(BOX, ticked).replace(LIST, chosen);
}
/** The names of the fields in some markup, as a line is known by them; "" for none. */
export const namesIn = (xml: string): string =>
  !/<w:ffData\b|<w:sdtPr\b/u.test(xml) ? "" : [...xml.matchAll(/<w:sdtPr\b.*?<\/w:sdtPr>|<w:ffData\b.*?<\/w:ffData>/gsu)].map(([x]) => (x.startsWith("<w:ff") ? NAME.exec(x)?.[1] : /<w:id\s+w:val="([^"]*)"/u.exec(x)?.[1]) ?? "").filter((x) => x !== "").join("|");
/** What the fields in some markup hold that no word of it says. */
export const heldIn = (xml: string): string =>
  !/<w:ffData\b|<w:sdtPr\b/u.test(xml) ? "" : [...xml.matchAll(/<w:ffData\b.*?<\/w:ffData>|<w14:checked\b[^>]*\/>|<w:showingPlcHdr\b[^>]*\/>/gsu)].map(([x]) => (x.startsWith("<w:ff") ? (olderHeld(x)?.value ?? "") : x.startsWith("<w14:") ? String(/="(?:1|true|on)"/u.test(x)) : "hint")).join("\u0001");
