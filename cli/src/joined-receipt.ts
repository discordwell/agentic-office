// The receipt of Word files joined into one: where each file starts in the folder's body, and what to write there for
// what a join leaves as each file had it, a new page before each, its own page numbers, its own header and footer.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { folderText } from "@agentic-office/host/page-marks";

interface BodyLine {
  readonly file: string;
  readonly at: number;
  readonly text: string;
}

/** The lines of the folder's body: one body.md, or a long document's parts in body/. */
function bodyLines(folder: string): BodyLine[] {
  const parts = join(folder, "body");
  const files = existsSync(parts) ? readdirSync(parts).sort().map((f) => `body/${f}`) : ["body.md"];
  return files.flatMap((file) =>
    folderText(join(folder, file))
      .split("\n")
      .map((text, k) => ({ file, at: k + 1, text })),
  );
}

/** The lines that end a section, each with the section's [ ]: a section break's and the document's last. */
const ENDS = /⟦(?:section break(?: · [^⟧]*)?|end of the document)⟧$/u;

/** Lines by their file: "body.md lines 16, 27 and 38". */
function linesSaid(lines: readonly BodyLine[]): string {
  const files = [...new Set(lines.map((l) => l.file))];
  return files
    .map((file) => {
      const at = lines.filter((l) => l.file === file).map((l) => String(l.at));
      const last = at.pop() ?? "";
      return `${file} ${at.length === 0 ? "line" : "lines"} ${at.length === 0 ? last : `${at.join(", ")} and ${last}`}`;
    })
    .join(", ");
}

const NUMBERS = /page numbers from \d+/u;
const OWN = ["own header and footer", "own header", "own footer"] as const;

/** What to write for one header and footer: each of the own words of the sections' lines, with the words that share. */
function sharing(ends: readonly BodyLine[]): string[] {
  return OWN.flatMap((own) => {
    const lines = ends.filter((l) => new RegExp(`[[·] ?${own}(?: ·|\\])`, "u").test(l.text));
    const shared = `${own.replace("own ", "")} as the section before`;
    return lines.length === 0 ? [] : [`"${shared}" for "${own}" in ${linesSaid(lines)}`];
  });
}

/** `names`: the files in order; `sections`: how many sections each has in the joined file. */
export function joinedLines(folder: string, made: string, names: readonly string[], sections: readonly number[]): string[] {
  const body = bodyLines(folder);
  const ends = body.filter((l) => ENDS.test(l.text));
  let done = 0;
  const lastOf = sections.map((k) => (done += k) - 1);
  const starts = names.map((_, k) => {
    const before = k === 0 ? undefined : ends[lastOf[k - 1] ?? -1];
    const from = before === undefined ? 0 : body.indexOf(before) + 1;
    return body.slice(from).find((l) => l.text.trim() !== "");
  });
  const breaks = lastOf.slice(0, -1).flatMap((k) => ends[k] ?? []);
  const later = ends.slice(sections[0] ?? 1);
  const numbers = later.filter((l) => NUMBERS.test(l.text));
  const from = [...new Set(numbers.map((l) => NUMBERS.exec(l.text)?.[0] ?? ""))];
  const share = sharing(later);
  const counts = readFileSync(join(folder, "header-footer.md"), "utf8").match(/⟦field (?:SECTIONPAGES|PAGEREF _JoinedFileEnd)\w*/gu) ?? [];
  const counted = [...new Set(counts)].map((c) => `${c}⟧`);
  return [
    `Made ${made} of ${names.length} files. Each starts on a new page as a section of its own, with its page size, margins, headers, footers and page numbers as they were:`,
    ...names.map((name, k) => `- ${name}: from ${starts[k] === undefined ? "the end" : `${starts[k].file} line ${starts[k].at}`}`),
    "To run them together, write there and save:",
    `- no new page before a file: ⟦section break · continuous⟧ in ${linesSaid(breaks)}`,
    ...(numbers.length === 0
      ? []
      : [
          `- one page numbering: ${linesSaid(numbers)} without ${from.map((x) => `"${x}"`).join(", ")}${counted.length === 0 ? "" : `; in header-footer.md ⟦field NUMPAGES⟧, all the pages, for ${counted.join(" and ")}, a file's own`}`,
        ]),
    ...(share.length === 0 ? [] : [`- one header and footer: ${share.join("; ")}`]),
  ];
}
