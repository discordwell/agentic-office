// A stand-in soffice for the tests of what ao hands LibreOffice and what it makes of the answer: it keeps each file it
// is given and answers with the PDFs given it, or files of another ending, the first, then the second, the last one
// again from there on.
import { chmodSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

const made: string[] = [];

/** Removes every folder `cannedSoffice` made. */
export function removeCanned(): void {
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
}

export interface Canned {
  readonly env: NodeJS.ProcessEnv;
  /** Each file it was given, in order. */
  readonly sent: () => Uint8Array[];
}

export function cannedSoffice(answers: readonly Uint8Array[], ending = "pdf"): Canned {
  const dir = mkdtempSync(join(tmpdir(), "ao-canned-"));
  made.push(dir);
  const sent = join(dir, "sent");
  mkdirSync(sent);
  answers.forEach((pdf, i) => {
    writeFileSync(join(dir, `${i + 1}.${ending}`), pdf);
  });
  const soffice = join(dir, "soffice");
  writeFileSync(
    soffice,
    [
      "#!/bin/sh",
      'for a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done',
      `n=$(($(ls "${sent}" | wc -l) + 1))`,
      `cp "$last" "${sent}/$n"`,
      `[ -f "${dir}/$n.${ending}" ] || n=${answers.length}`,
      'b=$(basename "$last")',
      `mkdir -p "$out" && cp "${dir}/$n.${ending}" "$out/\${b%.*}.${ending}"`,
      "",
    ].join("\n"),
  );
  chmodSync(soffice, 0o755);
  return {
    env: { PATH: process.env["PATH"] ?? "", SOFFICE: soffice },
    sent: () =>
      readdirSync(sent)
        .sort((a, b) => Number(a) - Number(b))
        .map((f) => new Uint8Array(readFileSync(join(sent, f)))),
  };
}
