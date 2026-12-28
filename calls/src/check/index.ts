// check: what a person would want to know of a file before it leaves the house, found by its format.
import { called } from "../called.ts";
import { openedFile } from "../file.ts";
import type { Refused } from "../types.ts";
import type { Checked, CheckOptions } from "./types.ts";
import { wordHolds } from "./word.ts";

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

/** What the file holds beside what its reader sees, as data and without advice. Nothing is changed. */
export async function check(file: Uint8Array, options: CheckOptions = {}): Promise<Checked | Refused> {
  return called(options, [file, options.against], (own, against) => checked(own, against === undefined ? {} : { against }));
}

async function checked(file: Uint8Array, { against }: CheckOptions): Promise<Checked | Refused> {
  if (against !== undefined) return refused("not_served", "This version does not hold a file against an earlier one yet: leave `against` out.");
  const opened = await openedFile(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  return { ok: true, format: "word", holds: await wordHolds(opened.file), found: [] };
}
