// What ao says of a file its owner protects with Word's Restrict Editing: in the guide, in each save's receipt, and in
// a few words on styles.md's last line, where a save turns it on and off (diff/properties.ts). A save writes the body
// all the same, as an owner's own tool would, and leaves the protection as it is.
import type { EditingLeft } from "@agentic-office/types";
import type { Protection } from "../../../core/index.ts";

/** What the protection leaves a person to do, as styles.md's last line says it. */
export const EDITING: Readonly<Record<EditingLeft, string>> = {
  none: "none",
  forms: "forms only",
  comments: "comments only",
  trackedChanges: "tracked changes only",
  readOnly: "read only",
};
const PASSWORD = ", password set";

export const shownEditing = (p: Protection | null): string =>
  `${EDITING[p?.kind ?? "none"]}${p?.password === true ? PASSWORD : ""}`;

/** The protection a text names; null for a text that names none, one that asks for a password too. */
export function readEditing(text: string): EditingLeft | null {
  const words = text.trim().toLowerCase().replaceAll("-", " ");
  if (words === "" || words === "off" || words === "no") return "none";
  const all = Object.entries(EDITING) as [EditingLeft, string][];
  return all.find(([, w]) => w === words || w === `${words} only`)?.[0] ?? null;
}

const LEFT: Readonly<Record<Protection["kind"], string>> = {
  readOnly: "a person can only read it",
  comments: "a person can only add comments",
  forms: "a person can only fill in its form fields",
  trackedChanges: "every edit is tracked",
};

/** "a person can only fill in its form fields, and edit the parts left open, until ...". */
const stands = (p: Protection): string =>
  `${LEFT[p.kind]}${p.open ? ", and edit the parts its owner left open," : ""} until someone stops the protection there`;

export const protectionGuide = (p: Protection): string =>
  `Protected in Word (Review, Restrict Editing): ${stands(p)}. ao save writes body.md all the same${p.kind === "trackedChanges" ? ", tracked," : ""} and leaves the protection on${p.password ? ": only its password takes it off, in Word" : "; styles.md's last line takes it off"}.`;

/** `was`: the protection before the save, null for none; `fields`: the file holds a field a person can fill in. */
export function protectionSaid(p: Protection, was: Protection | null, fields: boolean): string {
  const none =
    p.kind === "forms" && !fields && !p.open
      ? " It holds no form field, so a person can change nothing in it."
      : "";
  return was?.kind === p.kind
    ? `The file is still protected in Word (Review, Restrict Editing): ${stands(p)}.${none}`
    : `The file is now protected in Word (Review, Restrict Editing), with no password: ${stands(p)}.${none}`;
}

/** What the save that makes a file's first form fields says of it: anyone it goes to can still change its words. */
export const OPEN_FORM: string = `Its words can still be changed in Word: restrict editing "${EDITING.forms}" on styles.md's last line leaves a person only its form fields.`;
