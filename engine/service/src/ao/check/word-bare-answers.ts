// The text fields of a form that hold no character at all. Word gives an empty one five wide spaces (U+2002), which are
// the grey place a person types into; a script that writes the field itself leaves its result empty.
import type { OpenDocument } from "@agentic-office/contracts";
import { fieldsIn } from "./word-fields.ts";
import { wordRead } from "./word-read.ts";

/** How many such fields a file has, and how many text fields in all. */
export function bareAnswers(doc: OpenDocument): { readonly bare: number; readonly all: number } {
  const fields = wordRead(doc).view.wdoc.stories.flatMap((s) => fieldsIn(s.named).filter((f) => f.name === "FORMTEXT"));
  return { bare: fields.filter((f) => f.bare).length, all: fields.length };
}
