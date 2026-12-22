// The receipt of Word files joined into one: where each file starts in the folder's body, and what to write there for
// what a join leaves as each file had it, a new page before each, its own page numbers, its own header and footer.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { folderText } from "@agentic-office/host/page-marks";
import { shownEditing } from "@agentic-office/service/ao";
import type { Behind } from "@agentic-office/service/core";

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

/** What a join made: `from`: the files in order; `sections`: how many each has in the joined file. */
interface Joined {
  readonly name: string;
  readonly from: readonly string[];
  readonly sections: readonly number[];
  /** What of a file did not come, by its place among them. */
  readonly behind: readonly { readonly file: number; readonly what: Behind }[];
  /** The file whose look all of them took, and the styles it has none of, which kept their own. */
  readonly look: { readonly name: string; readonly others: readonly string[] } | null;
}

const BEHIND: Readonly<Record<Exclude<Behind["k"], "protection">, string>> = {
  macros: "its macros, as a .docx holds none",
  signature: "its signature, which was of that file alone",
  prompts: "the prompts of its form fields: one emptied in Word shows Word's own",
  mailMerge: "the link to its mail merge's list",
};
/** What of the files the joined one does not have, a line each. */
const behindLines = (names: readonly string[], behind: Joined["behind"]): string[] =>
  behind.map(({ file, what }) => {
    const said =
      what.k === "protection"
        ? `its protection, restrict editing "${shownEditing({ kind: what.editing, open: false, password: false })}": those words on styles.md's last line protect the whole file`
        : BEHIND[what.k];
    return `- not in it from ${names[file] ?? ""}: ${said}`;
  });

/** The look they took, and what kept its own. */
function lookLines(look: Joined["look"]): string[] {
  if (look === null) return [];
  const others = [...new Set(look.others)].map((x) => `"${x}"`);
  return [
    `They are in the look of ${look.name}, each style as it has it, its fonts and its colours. Words formatted by hand keep that, shown in their line's [ ].`,
    ...(others.length === 0 ? [] : [`- ${others.length === 1 ? "a style" : "styles"} ${look.name} has none of, as in ${others.length === 1 ? "its own file" : "their own files"}: ${others.join(", ")}`]),
  ];
}

export function joinedLines(folder: string, { name: made, from: names, sections, behind, look }: Joined): string[] {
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
    ...behindLines(names, behind),
    ...lookLines(look),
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
