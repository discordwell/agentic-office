// The form fields a body line may type new: ⟦control "Your name"⟧, a text field that shows those words until it is
// filled, and after a · what else it takes: "date", with the format it shows, or a list's entries. A box is ⟦check box ☐⟧
// (box.ts). Once made, the body shows the field by its words alone.
import { boxState } from "./box.ts";

export type NewField =
  | { readonly k: "text"; readonly words: string }
  /** `format`: null for the one usual in the document's language. */
  | { readonly k: "date"; readonly words: string; readonly format: string | null }
  /** `other`: it takes other words than its entries' too, as Word's combo box does. */
  | {
      readonly k: "list";
      readonly words: string;
      readonly entries: readonly string[];
      readonly other: boolean;
    }
  | { readonly k: "box"; readonly checked: boolean };

/** The line forms of a new field, for a refusal or a guide to name. */
export const NEW_FIELDS =
  'a text field ⟦control "Your name"⟧, a date ⟦control "Pick a date" · date d MMMM yyyy⟧, a list ⟦control "Choose" · First, Second⟧, a check box ⟦check box ☐⟧';

/** What Word itself shows in a field with no words of its own. */
const WORDS = {
  text: "Click or tap here to enter text.",
  date: "Click or tap to enter a date.",
  list: "Choose an item.",
} as const;

const TYPED = /^⟦control(?: "(.*?)")?(?: · ([^⟦⟧]+))?⟧$/su;
const TYPES = /⟦control(?: "[^⟦⟧]*?")?(?: · [^⟦⟧]+)?⟧/gu;
const DATE = /^date(?: picker)?\b[ :]*(.*)$/isu;
const LIST = /^(?:drop-?down(?: list)?|combo box|list) *: */iu;
const OTHER = /,? +or other words$/iu;

/** A date's format in Word's letters: a month is MM and a day dd, whatever the case typed; null when it is none. */
function formatOf(typed: string): string | null {
  const format = typed
    .trim()
    .replaceAll(/[Dd]+/gu, (d) => d.toLowerCase())
    .replaceAll(/[Yy]+/gu, (y) => y.toLowerCase())
    .replaceAll(/m+/gu, (m) => m.toUpperCase());
  return /^[dMy .,/\\\-']+$/u.test(format) && /[dMy]/u.test(format) ? format : null;
}

/** A list's entries: apart at semicolons where it has any, so an entry can hold a comma, else at commas. */
const entriesOf = (typed: string): string[] => [
  ...new Set(
    typed
      .split(typed.includes(";") ? ";" : ",")
      .map((x) => x.trim())
      .filter((x) => x !== ""),
  ),
];

/** The field a token types, or null for a token that types none, one whose words after the · read as no kind too. */
export function newField(token: string): NewField | null {
  const checked = boxState(token);
  if (checked !== null) return { k: "box", checked };
  const m = TYPED.exec(token);
  // A control that quotes another object is no field to fill in: it is a copy of one the file has, or none.
  if (m === null || (m[1] ?? "").includes("⟦")) return null;
  const words = (k: keyof typeof WORDS): string => ((m[1] ?? "").trim() === "" ? WORDS[k] : (m[1] ?? ""));
  const takes = (m[2] ?? "").trim();
  if (takes === "" || /^(?:plain )?text$/iu.test(takes)) return { k: "text", words: words("text") };
  const date = DATE.exec(takes);
  if (date !== null) {
    const typed = date[1] ?? "";
    const format = typed === "" ? null : formatOf(typed);
    return typed !== "" && format === null ? null : { k: "date", words: words("date"), format };
  }
  const other = OTHER.test(takes) || /^combo box *:/iu.test(takes);
  const entries = entriesOf(takes.replace(LIST, "").replace(OTHER, ""));
  return entries.length < 2 ? null : { k: "list", words: words("list"), entries, other };
}

/** A token meant as a form field that types none: its words after the · name no kind, or it has a name of its own. */
export const misreadField = (token: string): boolean =>
  /^⟦ *(?:control|content control|(?:check|tick) ?box|drop-?down|combo|date|(?:plain |rich )?text(?! box)|input|form|fill|select|choose|choice)\b/iu.test(
    token,
  ) && newField(token) === null;

/** A typed token as the body shows the field once made: by its words alone. */
export function shownField(token: string): string {
  const field = newField(token);
  return field === null || field.k === "box" ? token : `⟦control "${field.words}"⟧`;
}

/** A text with each field typed in it as the body shows it once made. */
export const shownFields = (text: string): string => text.replaceAll(TYPES, shownField);
