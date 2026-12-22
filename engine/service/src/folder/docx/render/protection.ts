// What ao says of a file its owner protects with Word's Restrict Editing: in the guide, and in each save's receipt. A
// save writes the body all the same, as an owner's own tool would, and leaves the protection as it is.
import type { Protection } from "../../../core/index.ts";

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
  `Protected in Word (Review, Restrict Editing): ${stands(p)}. ao save writes body.md all the same${p.kind === "trackedChanges" ? ", tracked," : ""} and leaves the protection on.`;

export const protectionSaid = (p: Protection): string =>
  `The file is still protected in Word (Review, Restrict Editing): ${stands(p)}.`;
