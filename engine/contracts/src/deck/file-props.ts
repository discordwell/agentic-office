// A deck's own properties as a read's header shows them: docProps/core.xml's title, author and language.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { DeckLook } from "@agentic-office/types";

/** Each null when the file sets none; the header holds null for the whole when it sets none of the three. */
export interface DeckFileProps {
  readonly title: string | null;
  readonly author: string | null;
  readonly language: string | null;
}
export const DeckFilePropsSchema: Schema<DeckFileProps> = z.strictObject({
  title: z.nullable(z.string()),
  author: z.nullable(z.string()),
  language: z.nullable(z.string()),
});

/** The look of a deck made from the starter, as its header reads it and set_file takes it. */
export const DeckLookSchema: Schema<DeckLook> = z.strictObject({
  main: z.string(),
  second: z.string(),
  motif: z.string(),
  heading: z.string(),
  body: z.string(),
  keeps: z.exactOptional(z.array(z.string())),
});
