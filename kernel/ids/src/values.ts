// The TypeScript forms of values that a row or an event body holds. kernel/tools re-exports JsonPointer and JsonSchema
// from here, so each has one declaration.

/** A date, "2026-11-20". */
export type IsoDate = string;

/** A jsonb value: the JSON grammar of RFC 8259, which is what Postgres stores. */
export type Json =
  | null
  | boolean
  | number
  | string
  | readonly Json[]
  | { readonly [key: string]: Json };
/** RFC 6901: "" is the whole document, and every other pointer starts with "/". */
export type JsonPointer = "" | `/${string}`;
/** A JSON Schema document held as Json, so a row or an event body stores one as it is. */
export type JsonSchema = { readonly [keyword: string]: Json };
