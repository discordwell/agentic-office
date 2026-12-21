// A form whose hidden fields all sit at one place with no width or height, as a script's working fields do, opens like
// any other, those fields listed as hidden with their values. ao runs as a command here, stopped after a time: a
// reading that never ends holds its process's one thread, which no timer of its own could end.
import { spawn } from "node:child_process";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { AO_COMMAND, COMMAND_ENV } from "./testing/command.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** The most an open of this small file may take on a loaded machine. */
const ENDS_MS = 40_000;

/** A one-page card with one text box, and a hidden text field at each of `at`, holding 5, 6 and so on. */
const card = (at: readonly string[]): Uint8Array => {
  const refs = [6, ...at.map((_, i) => 7 + i)].map((n) => `${n} 0 R`).join(" ");
  const field = (name: string, rect: string, rest: string): string =>
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${name}) /Rect [${rect}] /DA (/Helv 8 Tf 0 g) /P 3 0 R ${rest} >>`;
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [${refs}] /DR << /Font << /Helv 5 0 R >> >> >> >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [${refs}] >>`,
    stream(
      "",
      "BT /F1 14 Tf 40 250 Td (Tool card) Tj ET\nBT /F1 9 Tf 40 213 Td (Implement lent) Tj ET",
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    field("lent", "120 206 280 222", "/F 4"),
    ...at.map((rect, i) => field(`count${i + 1}`, rect, `/F 2 /V (${5 + i})`)),
  ]);
};

/** `ao open` as a command: its exit code, or "never" where it was stopped after ENDS_MS. */
async function openedBy(file: string): Promise<number | "never" | null> {
  const [node = "", ...main] = AO_COMMAND;
  const child = spawn(node, [...main, "open", file], { env: COMMAND_ENV, stdio: "ignore" });
  let stopped = false;
  const timer = setTimeout(() => {
    stopped = true;
    child.kill("SIGKILL");
  }, ENDS_MS);
  const exit = await new Promise<number | null>((done) => child.on("exit", done));
  clearTimeout(timer);
  return stopped ? "never" : exit;
}

it.each([
  ["at one point with no size", ["0 0 0 0", "0 0 0 0"]],
  ["a point apart, each a point wide", ["20 40 21 52", "20.5 40 21.5 52", "21 40 22 52"]],
])(
  "opens a form with hidden fields %s, each listed with its value",
  { timeout: ENDS_MS + 20_000 },
  async (_, at) => {
    const file = written("Toolcard.pdf", card(at));
    expect(await openedBy(file)).toBe(0);
    const lines = readFileSync(join(`${file}.ao`, "fields.md"), "utf8").split("\n");
    expect(lines.filter((l) => l.startsWith("{") && l.includes("Implement lent"))).toHaveLength(1);
    expect(
      lines.flatMap((l) => /^\{\w+\} .*\[hidden\]: (\d)$/u.exec(l)?.[1] ?? []),
    ).toEqual(at.map((_, i) => String(5 + i)));
  },
);
