// What a receipt of a big save says once for many slides: how many changes each slide's file takes, and one fact that
// holds of slide after slide, with the first and the last of them. Slides are told together only where none between
// them is left out.

/** Entries in runs, each entry of which goes on from the one before it. */
function runs<T>(xs: readonly T[], goesOn: (before: T, x: T) => boolean): T[][] {
  const out: T[][] = [];
  for (const x of xs) {
    const run = out.at(-1);
    const before = run?.at(-1);
    if (run !== undefined && before !== undefined && goesOn(before, x)) run.push(x);
    else out.push([x]);
  }
  return out;
}

/** A slide's number in the deck, as its file's name gives it; null for a file the agent named. */
const numberOf = (file: string): number | null => {
  const n = /^slides\/(\d+)-/u.exec(file)?.[1];
  return n === undefined ? null : Number(n);
};

/** Whether `b` is the file of the slide after `a`'s. */
function nextTo(a: string, b: string): boolean {
  const [n, m] = [numberOf(a), numberOf(b)];
  return n !== null && m === n + 1;
}

/** `slides/01-a.md to slides/30-c.md, 30 slides`, or the one file. */
const span = (files: readonly string[]): string =>
  files.length === 1 ? (files[0] ?? "") : `${files[0] ?? ""} to ${files.at(-1) ?? ""}, ${files.length} slides`;

/** How many of `files` name each file: `42 in slides/01-a.md; 54 in each of slides/02-b.md to slides/30-c.md, 29 slides`. */
export function countedBy(files: readonly string[]): string {
  const counts = [...Map.groupBy(files, (f) => f)].map(([file, all]) => ({ file, n: all.length }));
  return runs(counts, (a, b) => a.n === b.n && (nextTo(a.file, b.file) || numberOf(b.file) === null))
    .map((run) => `${run[0]?.n ?? 0} in ${run.length === 1 ? "" : "each of "}${span(run.map((r) => r.file))}`)
    .join("; ");
}

/** Fewer slides in a row than this are named each on a line of its own. */
const FEW = 4;

/** Lines of the form `- <slide's file>: <fact>`, those of slides in a row that one fact holds of as one line. */
export function toldOnce(lines: readonly string[]): string[] {
  const parts = lines.map((line) => {
    const m = /^- (slides\/\S+\.md): (.+)$/su.exec(line);
    return { line, file: m?.[1] ?? "", fact: m?.[2] ?? "" };
  });
  return runs(parts, (a, b) => a.fact === b.fact && nextTo(a.file, b.file)).flatMap((run) =>
    run.length < FEW ? run.map((x) => x.line) : [`- ${span(run.map((x) => x.file))}, each: ${run[0]?.fact ?? ""}`],
  );
}
