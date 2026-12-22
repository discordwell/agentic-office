// A new form field's content control as Word's Developer tab makes it (ECMA-376 17.5.2; [MS-DOCX] 2.6.1.20 for a check
// box): its name, its kind and what it shows, a prompt in the Placeholder Text style until it is filled. One made like
// another control of the part takes that one's kind and look, and none of its names, its id or its data.
import type { NewField } from "@agentic-office/contracts/marks";
import { children, type Named, type Piece } from "../wml/index.ts";
import { elementRange, escapeText, TOKEN } from "../xml/index.ts";
import { dateOf } from "./date.ts";
import type { DateUse } from "./usual-date.ts";
import type { Markup } from "./xml.ts";

export type Control = Extract<Piece, { k: "control" }>;
/** Writes words as a run in the look of the words round the field. */
export type Write = (words: string) => string;

const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";

/** What a new control is: its properties but its id and w:showingPlcHdr, and the words it shows. */
export interface NewControl {
  /** Its w:alias and w:tag, of one typed in another's place; one of its own is named by its line. */
  readonly names?: string;
  /** Its w:rPr, before its name; what stands between its id and w:showingPlcHdr; what follows that, its kind last. */
  readonly look: string;
  readonly kept: string;
  readonly kind: string;
  readonly shown: string;
  /** The words are its prompt, not its value. */
  readonly prompt: boolean;
}

const plain = { look: "", kept: "" } as const;

type NewDate = Extract<NewField, { k: "date" }>;

/** The language and the format of a new date, and the date its words name in them, null for a prompt. */
export function dateIn(f: NewDate, usual: DateUse): DateUse & { readonly value: ReturnType<typeof dateOf> } {
  const { lid } = usual;
  const format = f.format ?? usual.format;
  return { lid, format, value: dateOf(f.words, { format, lid }) };
}

function dateControl(m: Markup, f: NewDate, usual: DateUse): NewControl {
  const { lid, format, value } = dateIn(f, usual);
  const val = (name: string, v: string): string => m.tag(name, [["w:val", v]], true);
  const inner = `${val("dateFormat", format)}${val("lid", lid)}${val("storeMappedDataAs", "dateTime")}${val("calendar", "gregorian")}`;
  const open = m.tag("date", value === null ? [] : [["w:fullDate", value.full]]);
  return {
    ...plain,
    kind: `${open}${inner}</${m.w.el("date")}>`,
    shown: f.words,
    prompt: value === null,
  };
}

function listControl(m: Markup, f: Extract<NewField, { k: "list" }>): NewControl {
  const prompt = !f.entries.includes(f.words);
  const name = f.other ? "comboBox" : "dropDownList";
  // Word starts a list with its prompt, an item with no display text of its own: chosen, it puts the prompt back.
  const first = prompt ? m.tag("listItem", [["w:value", f.words]], true) : "";
  const items = f.entries.map((e) => m.tag("listItem", [["w:displayText", e], ["w:value", e]], true));
  return {
    ...plain,
    kind: `${m.tag(name, [])}${first}${items.join("")}</${m.w.el(name)}>`,
    shown: f.words,
    prompt,
  };
}

/** A field made from its typed words alone; `usual`: the language and the format of a date there. */
export function typedControl(m: Markup, f: Exclude<NewField, { k: "box" }>, usual: () => DateUse): NewControl {
  if (f.k === "date") return dateControl(m, f, usual());
  if (f.k === "list") return listControl(m, f);
  return { ...plain, kind: `<${m.w.el("text")}/>`, shown: f.words, prompt: true };
}

/** Properties a control has of its own: its names, its data, and its place among the page's tab stops. */
const OWN = new Set(["w:alias", "w:tag", "w:id", "w:dataBinding", "w:showingPlcHdr", "w:label", "w:tabIndex"]);
const BEFORE_PROMPT = new Set(["w:lock", "w:placeholder", "w:temporary"]);
const AFTER_PROMPT = new Set(["w:dataBinding", "w:label", "w:tabIndex"]);

const KINDS: Readonly<Record<Exclude<NewField["k"], "box">, readonly string[]>> = {
  text: ["plain_text", "rich_text"],
  date: ["date"],
  list: ["drop_down", "combo_box"],
};

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** The source of the properties of control `c` whose names `test` takes. */
const propsWhere = (n: Named, c: Control) => (test: (name: string) => boolean): string =>
  (c.props.pr < 0 ? [] : children(n, c.props.pr))
    .flatMap((el) => (test(n.name[el] ?? "") ? [source(n, el)] : []))
    .join("");

/**
 * `made` in the place of control `was`, as a person changes a field's properties: it keeps the names a program finds it
 * by, and where it is of the same kind its look, its lock and the data it stands for.
 */
export function inPlaceOf(n: Named, was: Control, k: Exclude<NewField["k"], "box">, made: NewControl): NewControl {
  const of = propsWhere(n, was);
  const names = of((x) => x === "w:alias" || x === "w:tag");
  if (!KINDS[k].includes(was.props.kind)) return { ...made, names };
  return {
    ...made,
    names,
    look: of((x) => x === "w:rPr"),
    kept: of((x) => BEFORE_PROMPT.has(x)),
    kind: `${of((x) => AFTER_PROMPT.has(x))}${made.kind}`,
  };
}

/** A field of the kind and state of control `like`, showing the same words. */
export function controlLike(n: Named, like: Control, shown: string): NewControl {
  const of = propsWhere(n, like);
  return {
    look: of((x) => x === "w:rPr"),
    kept: of((x) => BEFORE_PROMPT.has(x)),
    kind: of((x) => x !== "w:rPr" && !BEFORE_PROMPT.has(x) && !OWN.has(x)),
    shown,
    prompt: like.props.placeholder,
  };
}

/** A new check box: its kind and its sign's run, both as box `like` has them, else Word's own in Word's font for them. */
export function boxControl(
  m: Markup,
  n: Named,
  checked: boolean,
  like: Control | undefined,
): { readonly kind: string; readonly run: (write: Write) => string } {
  const box = like?.props.box ?? null;
  const at = like === undefined ? -1 : firstRun(n, like.at);
  if (like !== undefined && box !== null && box.at >= 0 && at >= 0) {
    const state = source(n, box.at);
    const now = state.replace(/(\bval=)(["'])[^"']*\2/u, `$1$2${checked ? 1 : 0}$2`);
    const sign = (on: boolean): string => escapeText(on ? box.on : box.off);
    return {
      kind: controlLike(n, like, "").kind.replace(state, now),
      run: () => source(n, at).replace(sign(box.checked), sign(checked)),
    };
  }
  const sign = (name: string, code: string): string => `<w14:${name} w14:val="${code}" w14:font="MS Gothic"/>`;
  const font = ["ascii", "eastAsia", "hAnsi"].map((x): [string, string] => [`w:${x}`, "MS Gothic"]);
  const fonts = m.tag("rFonts", [...font, ["w:hint", "eastAsia"]], true);
  return {
    kind: `<w14:checkbox xmlns:w14="${W14}"><w14:checked w14:val="${checked ? 1 : 0}"/>${sign("checkedState", "2612")}${sign("uncheckedState", "2610")}</w14:checkbox>`,
    run: (write) => runWith(write(checked ? "☒" : "☐"), fonts, "rFonts"),
  };
}

function firstRun(n: Named, el: number): number {
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++)
    if (n.name[i] === "w:r" && n.t.kind[i] === TOKEN.start) return i;
  return -1;
}

/** A run as `write` writes one, with `props` first among its properties, in place of its own of that name. */
export function runWith(run: string, props: string, name: string): string {
  const open = /^<((?:[\w.-]+:)?)r(?=[\s>])[^>]*>/u.exec(run);
  if (open === null) return run;
  const p = open[1] ?? "";
  const rest = run.slice(open[0].length);
  const has = new RegExp(`^<${p}rPr>(.*?)</${p}rPr>`, "su").exec(rest);
  const kept = (has?.[1] ?? "").replace(new RegExp(`<${p}${name}(?:\\s[^>]*)?/>`, "u"), "");
  return `${open[0]}<${p}rPr>${props}${kept}</${p}rPr>${rest.slice(has?.[0].length ?? 0)}`;
}

/** The control's markup round `content`, its `title` the name Word shows over it where it has no names. */
export function controlXml(
  m: Markup,
  c: Omit<NewControl, "shown">,
  title: string | null,
  id: number,
  content: string,
): string {
  const el = m.w.el;
  const alias = c.names ?? (title === null ? "" : m.tag("alias", [["w:val", title]], true));
  const own = `${alias}${m.tag("id", [["w:val", String(id)]], true)}`;
  const showing = c.prompt ? `<${el("showingPlcHdr")}/>` : "";
  return `<${el("sdt")}><${el("sdtPr")}>${c.look}${own}${c.kept}${showing}${c.kind}</${el("sdtPr")}><${el("sdtContent")}>${content}</${el("sdtContent")}></${el("sdt")}>`;
}
