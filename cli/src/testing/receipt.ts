// A workbook saved through its folder on disk, and what the save says of it.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { reading, type Reading } from "../../../calls/src/testing/folder.ts";
import type { Limit } from "../limit.ts";
import { NOT_ASKED } from "../verbs.ts";
import { xlsxOpen, xlsxSave } from "../xlsx/verbs.ts";
import { written } from "./files.ts";

const ENV = { PATH: "" };

export interface Saved extends Reading {
  readonly exit: number;
  readonly receipt: string;
  /** The workbook on disk, its folder beside it. */
  readonly path: string;
  /** The lines of the receipt under this heading. */
  under(heading: string): string[];
}
export type Edits = Readonly<Record<string, (lines: string[]) => readonly string[]>>;

/** A limit whose time has run out: a save's first pass over the book goes, and no other does. */
export const OUT_OF_TIME: Limit = { seconds: 600, left: () => 0 };

/** The folder of the workbook at `path` saved with these files typed anew, each made of the lines it has. */
export async function savedAgain(path: string, typed: Edits, limit?: Limit): Promise<Saved> {
  const text = (name: string): string => (existsSync(join(`${path}.ao`, name)) ? readFileSync(join(`${path}.ao`, name), "utf8") : "");
  for (const [name, to] of Object.entries(typed)) writeFileSync(join(`${path}.ao`, name), `${to(text(name).trimEnd().split("\n")).join("\n")}\n`);
  const s = await xlsxSave(path, "Ann Teal", ENV, false, limit);
  const m = modelOf(new Uint8Array(readFileSync(path)));
  if (typeof m === "string") throw new Error(m);
  const lines = s.text.split("\n");
  return {
    ...reading(m.model, text),
    exit: s.exit,
    receipt: s.text,
    path,
    under: (heading) => {
      const rest = lines.slice(lines.indexOf(heading) + 1);
      const end = rest.findIndex((l) => !l.startsWith("- "));
      return lines.includes(heading) ? rest.slice(0, end < 0 ? undefined : end) : [];
    },
  };
}

export async function saved(bytes: Uint8Array, typed: Edits, limit?: Limit): Promise<Saved> {
  const path = written("Book.xlsx", bytes);
  await xlsxOpen(path, NOT_ASKED, false, ENV);
  return savedAgain(path, typed, limit);
}
