// The ticks of a PDF's form that its boxes do not show. A viewer draws a tick box or a round button by the name of its
// state (/AS), out of the drawings the box has of its own (/AP); the answer (/V) is held beside them. A script that
// writes the answer alone, or under a name none of the box's drawings has, leaves the page as it was. A form that sets
// /NeedAppearances is drawn anew by some viewers, which then ask a group's answer for the name of the ticked button.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import { cut, fieldBefore, fieldName, fieldNames, setsNoSign, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { blankOnStates, onStatesOf, opsOf, PAINTS } from "@agentic-office/service/core/pdf/form";
import { dictOf, refOf, type ObjectDoc } from "@agentic-office/service/core/pdf/objects";
import { at, textString } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";

/** The name of the answer a button holds, "" for none. The format asks for a name; a script's string is a tick its writer meant. */
function heldBy(doc: ObjectDoc, f: FieldModel): string {
  const own = at(doc, { t: "ref", v: f.ref }, "V");
  const name = own?.t === "str" ? textString(own.v).replace(/^\//u, "").trim() : f.value.v === "state" && f.value.on ? f.value.state.slice(1) : "";
  return /^(?:off|no|false|0)$/iu.test(name) && !f.widgets.some((w) => w.onState === `/${name}`) ? "" : name;
}

/** The state a box shows, by name; null for none, or one it has no drawing of. */
function shownBy(doc: ObjectDoc, w: WidgetModel): string | null {
  const box = { t: "ref", v: w.ref } as const;
  const state = at(doc, box, "AS");
  const look = state?.t === "name" && state.v !== "Off" ? refOf(dictOf(at(doc, at(doc, box, "AP"), "N"))?.get(state.v) ?? null) : null;
  if (state?.t !== "name" || look === null) return null;
  const data = doc.decoded(look);
  return data instanceof Uint8Array && !PAINTS.test(opsOf(data)) ? null : state.v;
}

/** The state a box is set to that none of its drawings has the name of; null for any other. Poppler and MuPDF draw the box ticked then, and PDFium leaves it empty. */
function strayIn(doc: ObjectDoc, w: WidgetModel): string | null {
  const box = { t: "ref", v: w.ref } as const;
  const [state, looks] = [at(doc, box, "AS"), dictOf(at(doc, at(doc, box, "AP"), "N"))];
  return state?.t === "name" && state.v !== "Off" && looks !== null && !looks.has(state.v) && onStatesOf(doc, w.ref).length > 0 ? state.v : null;
}

/** What a tick or a group's choice is told by; null where the page shows what the file holds. */
interface Unlike {
  readonly field: FieldModel;
  /** The choices of a group that the page shows ticked in its place, by their words; none for no tick at all. */
  readonly shows: readonly string[];
}

function unlike({ doc, model }: PdfRead): Unlike[] {
  return (model.form?.fields ?? []).flatMap((field): Unlike[] => {
    if (field.kind !== "checkbox" && field.kind !== "radio") return [];
    const boxes = field.widgets.filter((w) => w.visible === "yes");
    const [held, shown] = [heldBy(doc, field), new Set(boxes.flatMap((w) => shownBy(doc, w) ?? []))];
    if (boxes.length === 0 || held === "" || shown.has(held)) return [];
    if (shown.size === 0) return [{ field, shows: [] }];
    // Another name on a box that is ticked is a tick all the same; a group's other button is another answer.
    if (field.kind === "checkbox" || !boxes.some((w) => w.onState === `/${held}`)) return [];
    return [{ field, shows: [...shown].map((s) => wordsOf(field, s)) }];
  });
}
const wordsOf = (f: FieldModel, state: string): string => f.choices.find((c) => c.export.replace(/^\//u, "") === state)?.shown ?? state;
/** A name as a script writes it: its bytes are UTF-8 where a form names its states by signs, as "☒". */
export const written = (name: string): string => {
  const bytes = Uint8Array.from(name, (c) => c.charCodeAt(0));
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    return name;
  }
};
const quoted = (t: string): string => `"${cut(t, 32)}"`;
const keyOf = ({ field, shows }: Unlike): string => `${field.fullName} ${shows.join(" ")}`;

/** A form's own name for a ticked box, where `state` is the one it gives the empty box; null for any other state. */
type OwnTick = (field: FieldModel, state: string) => string | null;

/** Read in the form as it was: a script draws a tick under the first of a box's two names and takes the other out. */
function ownTickIn(was: PdfRead | null, now: PdfRead): OwnTick {
  const before = was === null ? null : fieldBefore(was, now);
  return (field, state) => {
    const ref = before?.(field)?.widgets[0]?.ref;
    return was === null || ref === undefined || !blankOnStates(was.doc, ref).includes(state) ? null : (onStatesOf(was.doc, ref)[0] ?? null);
  };
}

/** The boxes that hold a tick and show none: those whose tick is drawn under the form's name for an empty box, and the others. */
function noTicks(bare: readonly Unlike[], ownOf: OwnTick): Finding[] {
  const own = new Map(bare.map((u) => [u, u.field.widgets.flatMap((w) => (w.onState === null ? [] : (ownOf(u.field, w.onState.slice(1)) ?? [])))] as const));
  const renamed = bare.filter((u) => (own.get(u) ?? []).length > 0);
  const names = [...new Set(renamed.flatMap((u) => own.get(u) ?? []))].slice(0, 3).map((n) => `/${written(n)}`);
  return [
    ...noTick(renamed, `Set the value (/V) and the box's state (/AS) both to ${names.join(", ")}, the form's own name for a ticked box, and put the drawing of that name (/AP /N) back as it was`),
    ...noTick(bare.filter((u) => !renamed.includes(u))),
  ];
}

/** Boxes that hold a tick and show none, in one line. */
function noTick(bare: readonly Unlike[], way?: string): Finding[] {
  if (bare.length === 0) return [];
  const one = bare.length === 1;
  const names = [...new Set(bare.flatMap(({ field }) => field.widgets.flatMap((w) => w.onState ?? [])))];
  return [
    {
      key: `ticks unshown ${bare.map(keyOf).join("|")}`,
      at: "the form",
      seen: `${some(bare.map(({ field }) => quoted(fieldName(field))))} ${one ? "holds a tick, and its box shows" : "hold a tick, and their boxes show"} none in many viewers`,
      fix:
        way ??
        (names.length === 0
          ? `Give ${one ? "the box" : "each box"} a drawing of its tick (/AP), and set its state (/AS) to that drawing's name`
          : `Set the value (/V) and the box's state (/AS) both to the name of the box's own drawing of a tick, here ${names.slice(0, 3).map(written).join(", ")}`),
      rank: 1,
    },
  ];
}

/** A group's ticked button that a viewer which draws the form itself (/NeedAppearances) leaves empty: Poppler does. */
interface Lost {
  readonly field: FieldModel;
  readonly state: string;
}

function lostRedrawn({ doc, model }: PdfRead): Lost[] {
  if (model.form?.needAppearances !== true) return [];
  return model.form.fields.flatMap((field): Lost[] => {
    if (field.kind !== "radio") return [];
    const shown = field.widgets.filter((w) => w.visible === "yes").flatMap((w) => shownBy(doc, w) ?? []);
    const [state] = shown;
    const held = at(doc, { t: "ref", v: field.ref }, "V");
    return state === undefined || shown.length > 1 || (held?.t === "name" && held.v === state) ? [] : [{ field, state }];
  });
}

/** So many names of buttons are all named; of more, two stand for the others. */
const NAMES = 4;

/** The groups whose answer some viewers leave out, in one line. */
function redrawn(lost: readonly Lost[]): Finding[] {
  if (lost.length === 0) return [];
  const one = lost.length === 1;
  const names = [...new Set(lost.map((l) => `/${written(l.state)}`))];
  const here = names.length > NAMES ? `as ${names.slice(0, 2).join(" or ")}` : `here ${names.join(" or ")}`;
  return [
    {
      key: `ticks redrawn ${lost.map((l) => `${l.field.fullName} ${l.state}`).join("|")}`,
      at: "the form",
      seen: `${one ? "the answer to" : `${lost.length} answers,`} ${some(lost.map((l) => quoted(fieldName(l.field))))}${one ? " shows" : ", show"} no dot in some viewers, those built on Poppler among them`,
      fix: `Set the value (/V) of ${one ? "the group" : "each group"} to the name of its ticked button, ${here}, as a PDF name and not as a text string`,
      rank: 1,
    },
  ];
}

/** A tick held under the name that the form as it was gives its empty box, beside another for the ticked one. */
interface UnderEmpty {
  readonly field: FieldModel;
  readonly state: string;
  readonly own: string;
}

/** The ticks that show in a drawing a script made anew: a form whose boxes have no Off but two names, for empty and for ticked, had the first of them taken for its tick. */
function heldEmpty(was: PdfRead, now: PdfRead, ownOf: OwnTick): UnderEmpty[] {
  const before = fieldBefore(was, now);
  return (now.model.form?.fields ?? []).flatMap((field): UnderEmpty[] => {
    const [box, old] = [field.widgets[0], before(field)];
    if (field.kind !== "checkbox" || field.widgets.length > 1 || box?.visible !== "yes") return [];
    const state = shownBy(now.doc, box);
    if (state === null || (old !== undefined && heldBy(was.doc, old) === state)) return [];
    const own = ownOf(field, state);
    return own === null ? [] : [{ field, state, own }];
  });
}

function emptySaid(all: readonly UnderEmpty[]): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const one = all.length === 1;
  return [
    {
      key: `ticks under empty ${all.map((m) => m.field.fullName).join("|")}`,
      at: "the form",
      seen: `${some(all.map(({ field }) => quoted(fieldName(field))))} ${one ? "is" : "are"} ticked under the name /${written(first.state)}, which the form as it was gives its empty box, so where the answers are taken out of the file ${one ? "it reads" : "they read"} as not ticked`,
      fix: `Tick ${one ? "it" : "them"} under /${written(first.own)}, the form's own name for a ticked box: value (/V), state (/AS) and the drawing of that name (/AP /N) as it was`,
      rank: 1,
    },
  ];
}

/** A field that shows a tick its answer does not hold, beside the one it does or alone. */
interface Overticked {
  readonly field: FieldModel;
  /** The choices that show as ticked, by their words. */
  readonly shows: readonly string[];
  /** The names of no drawing that boxes are set to; none where each ticked button draws its own. */
  readonly strays: readonly string[];
}

function overticked({ doc, model }: PdfRead): Overticked[] {
  return (model.form?.fields ?? []).flatMap((field): Overticked[] => {
    if (field.kind !== "checkbox" && field.kind !== "radio") return [];
    const boxes = field.widgets.filter((w) => w.visible === "yes");
    const own = new Set(boxes.flatMap((w) => shownBy(doc, w) ?? []));
    const stray = boxes.filter((w) => strayIn(doc, w) !== null);
    const strays = [...new Set(stray.flatMap((w) => strayIn(doc, w) ?? []))];
    // A box that holds a tick under another name than its drawing's shows none in the other viewers, which is told by itself.
    if (own.size === 0 ? heldBy(doc, field) !== "" || strays.length === 0 : own.size === 1 && strays.length === 0) return [];
    if (own.size > 0 && field.kind === "checkbox" && strays.length === 0) return [];
    return [{ field, strays, shows: [...new Set([...own, ...stray.flatMap((w) => w.onState?.slice(1) ?? [])])].map((s) => wordsOf(field, s)) }];
  });
}
const overKey = ({ field, shows }: Overticked): string => `${field.fullName} ${shows.join(" ")}`;

/** Such fields in one line: groups that show several choices, or boxes that show a tick nobody set. */
function overtickedSaid(all: readonly Overticked[], isGroup: boolean, nameOf: (f: FieldModel) => string): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const [one, strays] = [all.length === 1, [...new Set(all.flatMap((o) => o.strays))].slice(0, 3).map((n) => `/${written(n)}`)];
  const where = strays.length === 0 ? "" : " in some viewers, those built on Poppler or MuPDF among them";
  const names = some(all.map(({ field }) => quoted(nameOf(field))));
  const more = one ? "" : `: ${quoted(nameOf(first.field))} shows ${some(first.shows.map(quoted))}`;
  return [
    {
      key: `ticks over ${all.map(overKey).join("|")}`,
      at: "the form",
      seen: isGroup
        ? `${one ? `${names} shows ${some(first.shows.map(quoted))} ticked together` : `${all.length} groups of buttons (${names}) show more than one choice ticked`}${where}${more}`
        : `${names} ${one ? "shows" : "show"} a tick that the file does not hold${where}`,
      fix: `Set the state (/AS) of each ${isGroup ? "button that is not the answer" : "box that is not ticked"} to /Off${strays.length === 0 ? "" : `: it has no drawing by the name it is set to now, ${strays.join(" or ")}`}`,
      rank: 1,
    },
  ];
}

/** The boxes that are ticked with a drawing that sets no sign: one that writes "<01>", as another font had it, in ZapfDingbats. */
function noSigns({ doc, model }: PdfRead): FieldModel[] {
  const isBlank = (w: WidgetModel): boolean => w.visible === "yes" && shownBy(doc, w) !== null && setsNoSign(doc, w.ref);
  return (model.form?.fields ?? []).filter((f) => (f.kind === "checkbox" || f.kind === "radio") && f.widgets.some(isBlank));
}

function noSignsSaid(all: readonly FieldModel[]): Finding[] {
  if (all.length === 0) return [];
  const one = all.length === 1;
  return [
    {
      key: `ticks without a sign ${all.map((f) => f.fullName).join("|")}`,
      at: "the form",
      seen: `${one ? "the tick" : `${all.length} ticks,`} in ${some(all.map((f) => quoted(fieldName(f))))}${one ? " shows" : ", show"} nothing in a viewer that draws the file's own looks, as Chrome does: ${one ? "its drawing writes" : "their drawings write"} a character that ZapfDingbats has no sign for`,
      fix: `Put ${one ? "that drawing" : "those drawings"} (/AP /N) back as the form had ${one ? "it" : "them"}, in the font the form had there, or write the sign by its code in ZapfDingbats, (4) for a tick and (8) for a cross`,
      rank: 1,
    },
  ];
}

const otherTick = ({ field, shows }: Unlike): Finding => ({
  key: `ticks other ${field.fullName}`,
  at: "the form",
  seen: `${quoted(fieldName(field))} holds the answer ${quoted(wordsOf(field, field.value.v === "state" ? field.value.state.slice(1) : ""))} and shows ${some(shows.map(quoted))} ticked`,
  fix: "Set the state (/AS) of the chosen button to its own name, and of each other one to /Off",
  rank: 1,
});

export function undrawnTicks({ was, now }: PdfLook): Finding[] {
  const had = new Set((was === null ? [] : unlike(was)).map(keyOf));
  const found = unlike(now).filter((u) => !had.has(keyOf(u)));
  const lost = new Set((was === null ? [] : lostRedrawn(was)).map((l) => `${l.field.fullName} ${l.state}`));
  const other = new Set(found.map((u) => u.field.fullName));
  const gone = lostRedrawn(now).filter((l) => !other.has(l.field.fullName) && !lost.has(`${l.field.fullName} ${l.state}`));
  const ownOf = ownTickIn(was, now);
  const stood = new Set((was === null ? [] : overticked(was)).map(overKey));
  const over = overticked(now).filter((o) => !other.has(o.field.fullName) && !stood.has(overKey(o)));
  const bare = new Set(was === null ? [] : noSigns(was).map((f) => f.fullName));
  const nameOf = fieldNames(now.model.form?.fields ?? []);
  return [...noSignsSaid(noSigns(now).filter((f) => !bare.has(f.fullName))), ...overtickedSaid(over.filter((o) => o.shows.length > 1), true, nameOf), ...overtickedSaid(over.filter((o) => o.shows.length <= 1), false, nameOf), ...emptySaid(was === null ? [] : heldEmpty(was, now, ownOf)), ...redrawn(gone), ...noTicks(found.filter((u) => u.shows.length === 0), ownOf), ...found.filter((u) => u.shows.length > 0).map(otherTick)];
}
