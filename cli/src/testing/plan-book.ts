// A made-up plan of sixty trellises over eighteen weeks: each trellis's dates in A to C, a week a column from D, and a bar in
// the weeks a trellis is in use, which no cell holds a value for. It prints three pages across and two down.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { columnLetters } from "@agentic-office/types";
import { runAo } from "../cli.ts";
import { written } from "./files.ts";

const TRELLISES = 60;
const WEEKS = 18;
const day = (n: number): string => new Date(Date.UTC(2031, 2, 3 + n)).toISOString().slice(0, 10);

/** The plan, made by ao, its bars drawn by a colour rule or by the fills of their cells. */
export async function plan(by: "rule" | "fills"): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Plan.xlsx");
  const run = async (...args: readonly string[]): Promise<void> => {
    const said = await runAo(args, { PATH: "" });
    if (said.exit !== 0) throw new Error(said.text);
  };
  await run("new", file);
  const weeks = Array.from({ length: WEEKS }, (_, w) => w);
  const rows = Array.from({ length: TRELLISES - 1 }, (_, k) => ({ row: k + 2, week: (k * 5) % (WEEKS - 2) }));
  const lines = [
    `1 | Trellis | From | To | ${weeks.map((w) => day(7 * w)).join(" | ")}`,
    ...rows.map((b) => `${b.row} | Trellis ${b.row - 1} | ${day(7 * b.week)} | ${day(7 * b.week + 20)}`),
  ];
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${lines.join("\n")}\n`);
  const last = columnLetters(WEEKS + 3);
  const bars = rows.map((b) => {
    const [from, to] = [columnLetters(b.week + 4), columnLetters(b.week + 6)];
    return `${from}${b.row}:${to}${b.row}: fill 5B9BD5`;
  });
  const format = join(`${file}.ao`, "format.md");
  const looks =
    by === "rule" ? [`conditional D2:${last}${TRELLISES}: fill 5B9BD5 when AND($B2<=D$1+6,$C2>=D$1)`] : bars;
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\nwidths: B:${last} 11\n${looks.join("\n")}\n`);
  await run("save", file);
  // A new sheet this wide is set to print one page wide; the plan prints as wide as it is.
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(" · one page wide", "").replace(" · landscape", ""));
  await run("save", file);
  return file;
}
