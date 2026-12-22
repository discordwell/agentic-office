// Columns of one sheet that are too narrow, said once: a row of headings that a script wrote is cut off in every column
// alike, and one line that names each column with the width it needs is what puts them right.
import type { StillFault } from "../still-faults.ts";

/** Columns from which on they are one fault of their sheet. */
const MANY = 3;
/** Columns whose widths are named; past this many they are counted. */
const COLUMNS = 26;
/** Cells named. */
const NAMED = 3;

const WIDTH = /^Width (\S+) shows .*?: set that width on (\w+)/u;
const SEEN: Readonly<Record<string, string>> = { cut: "show their text cut off by the next cell", hashes: "show ###, not their values" };

function gathered(fs: readonly StillFault[], seen: string): StillFault[] {
  const [first] = fs;
  if (first === undefined || fs.length < MANY) return [...fs];
  const cells = fs.flatMap((f) => f.watch?.cells ?? []);
  const widths = fs.map((f) => WIDTH.exec(f.fix) ?? []).map(([, width = "", column = ""], i) => `${i === 0 ? "column " : ""}${column} to ${width}`);
  const more = widths.length - COLUMNS;
  const sheet = /^sheet "[^"]*"/u.exec(first.at)?.[0] ?? first.at;
  return [
    {
      ...first,
      key: `${first.key} and ${fs.length - 1} more`,
      at: `${sheet}, ${cells.slice(0, NAMED).join(", ")}${cells.length > NAMED ? ` and ${cells.length - NAMED} more` : ""}`,
      seen,
      fix: `Set the width of ${widths.slice(0, COLUMNS).join(", ")}${more > 0 ? ` and so on for ${more} more` : ""}${first.watch?.kind === "cut" ? ", or wrap them" : ""}`,
    },
  ];
}

/** The faults with the narrow columns of each sheet as one, in the place of the first. */
export function columnsOnce(faults: readonly StillFault[]): StillFault[] {
  const kindOf = (f: StillFault): string => {
    const kind = f.watch?.kind ?? "";
    return SEEN[kind] !== undefined && WIDTH.test(f.fix) ? `${kind} ${f.watch?.sheet ?? ""}` : f.key;
  };
  return [...Map.groupBy(faults, kindOf).values()].flatMap((fs) => {
    const seen = SEEN[fs[0]?.watch?.kind ?? ""];
    return seen === undefined ? fs : gathered(fs, seen);
  });
}
