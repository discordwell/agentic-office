// ao look --in office: the program a person opens the file in draws it, and the answer names it. Which program that is,
// the copy it is given, what is said where it is not there, refuses the file or does not answer in time, and that such
// a look ends by its limit. Stand-ins play the programs and what macOS runs its scripts with: no test asks a real one.
import { chmodSync, existsSync, mkdirSync, readdirSync, readFileSync, utimesSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test, vi } from "vitest";
import { diskHost, useHost } from "@agentic-office/host/host";
import { programOf } from "@agentic-office/host/programs";
import type { AoProgram } from "@agentic-office/runtime/ao";
import { each } from "../../calls/src/testing/each.ts";
import { pptxStarter, xlsxStarter } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing, para, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  useHost(diskHost);
});

const none = { PATH: "" };
const LINE = "The punt is let by the hour.";

/** A home whose Applications hold `apps`, with the folder Office's programs share, and a stand-in for osascript. */
function mac(apps: readonly string[], script: string) {
  const osascript = written("osascript", new TextEncoder().encode(`#!/bin/sh\n${script}\n`));
  chmodSync(osascript, 0o755);
  const home = dirname(osascript);
  const shared = join(home, "Library/Group Containers/UBF8T346G9.Office");
  mkdirSync(shared, { recursive: true });
  for (const app of apps) mkdirSync(join(home, "Applications", `${app}.app`), { recursive: true });
  const on = { platform: "darwin", apps: [join(home, "Applications")], osascript } as const;
  return { shared, of: (file: string) => programOf(file, { HOME: home }, on) };
}

const nameOf = (p: AoProgram | string): string => (typeof p === "string" ? p : p.name);

/** The file's bytes given to the program as `ao look` gives them, with `ms` to answer in. */
async function asked(p: AoProgram | string, name: string, ms = 20_000) {
  if (typeof p === "string" || !("converter" in p)) throw new Error(`no converter: ${nameOf(p)}`);
  return p.converter.convert({ name, bytes: new TextEncoder().encode("the book") }, "pdf", ms);
}

test("the program a person opens a file in is Office's own where the Mac has it, Preview's engine for a PDF, and none for macros or off macOS", () => {
  const { of } = mac(["Microsoft Word", "Microsoft Excel"], "");
  expect(["a.docx", "a.XLSX", "a.pdf"].map((f) => nameOf(of(f)))).toEqual(["Microsoft Word", "Microsoft Excel", "PDFKit, the engine of Apple's Preview"]);
  expect(of("a.pptx")).toBe("Microsoft PowerPoint is not on this Mac");
  expect(of("a.xlsm")).toMatch(/macros/u);
  expect(programOf("a.docx", { HOME: "/" }, { platform: "linux", apps: [], osascript: "" })).toMatch(/on macOS alone/u);
});

test("a workbook goes to Excel as a copy under a name of its own, which is gone once its pages are written, and those of looks that were killed with it", async () => {
  // The script gets: -e, its text, the copy's path, its name, the PDF's path, the seconds it has, a plain file's path
  // and name, and the names of copies left by looks that were killed.
  const { of, shared } = mac(["Microsoft Excel"], 'echo opened >&2; [ "$(basename "$3")" = "$4" ] && { printf "%s of " "$4"; cat "$3"; } > "$5"; echo written >&2');
  const made = [await asked(of("Fees.xlsx"), "Fees.xlsx"), await asked(of("Fees.xlsx"), "Fees.xlsx")].map((r) => (r.ok ? new TextDecoder().decode(r.pdf) : r.refusal.detail));
  expect(made[0]).toMatch(/^ao-look-[0-9a-f]{8}\.xlsx of the book$/u);
  expect(made[1]).not.toBe(made[0]);
  expect(readdirSync(shared)).toEqual([]);
  const killed = mac(["Microsoft Excel"], 'shift 8; echo "fault -1 closed: $*" >&2');
  const [old, half, young] = ["ao-look-0badcafe.xlsx", "ao-look-0badcafe.xlsx.pdf", "ao-look-0badbeef.xlsx"];
  for (const f of [old, half, young]) writeFileSync(join(killed.shared, f), "x");
  for (const f of [old, half]) utimesSync(join(killed.shared, f), 0, 0);
  const r = await asked(killed.of("Fees.xlsx"), "Fees.xlsx");
  expect((r.ok ? "" : (r.refusal.detail.split("closed: ")[1] ?? "")).split(" ").sort()).toEqual([old, half]);
  expect(readdirSync(killed.shared)).toEqual([young]);
});

test("where Excel gives no pages the answer says whose fault it is, in Excel's words where it has any", async () => {
  await each([
    ["it did not open it", 'echo "fault -50 The file is damaged." >&2', "load_failed", /^Microsoft Excel did not open it: The file is damaged\.$/u],
    ["it showed nothing", 'echo "fault 9001 it showed nothing" >&2', "load_failed", /^Microsoft Excel does not open this file: /u],
    ["it wrote no pages", 'printf "opened\\nwritten\\n" >&2', "load_failed", /^Microsoft Excel answered that it wrote its pages, and wrote none\.$/u],
    ["it wrote half of them", 'echo opened >&2; echo half > "$5"; echo "fault -50 The disk is full." >&2', undefined, /did not write its pages: The disk is full\.$/u],
    ["it opens nothing at all", '[ -s "$7" ] && printf "fault -9074 An error.\\nstuck\\n" >&2', "unreachable", /^Microsoft Excel opens nothing now, .* quits it and opens it again\.$/u],
    ["it answers nothing", "echo silent >&2", "unreachable", /^Microsoft Excel answered nothing for/u],
    ["nobody may ask it", 'echo "fault -1743 Not authorized." >&2', undefined, /^macOS does not let ao ask Microsoft Excel/u],
    ["it opened it too late", "echo opened >&2", "deadline", / too late to write its pages within \d+ s\.$/u],
  ] as const, async (_, script, code, detail) => {
    const { of, shared } = mac(["Microsoft Excel"], script);
    expect(await asked(of("Fees.xlsx"), "Fees.xlsx")).toMatchObject({ ok: false, refusal: { ...(code === undefined ? {} : { code }), detail: expect.stringMatching(detail) } });
    expect(readdirSync(shared)).toEqual([]);
  });
});

test("a look that Excel leaves without an answer ends at its limit, and the copy is closed once Excel answers", async () => {
  const free = `${written("closed", new Uint8Array())}-again`;
  const { of, shared } = mac(["Microsoft Excel"], `until [ -e "${free}" ]; do sleep 0.1; done`);
  const start = performance.now();
  const r = await asked(of("Fees.xlsx"), "Fees.xlsx", 1_000);
  expect(performance.now() - start).toBeLessThan(20_000);
  expect(r).toMatchObject({ ok: false, refusal: { code: "deadline", detail: expect.stringMatching(/^Microsoft Excel had not opened it after 1 s\./u) } });
  expect(readdirSync(shared).some((f) => f.endsWith(".xlsx"))).toBe(true);
  writeFileSync(free, "");
  await vi.waitFor(() => expect(readdirSync(shared)).toEqual([]), 10_000);
});

/** Word as a stand-in: the bytes it was given, and `line` drawn on its one page. */
function word(line: string) {
  const given: Uint8Array[] = [];
  const program: AoProgram = {
    name: "Microsoft Word",
    converter: {
      convert: (input, target) => {
        given.push(input.bytes);
        return Promise.resolve({ ok: true, target, pdf: textPdf([[line]]) });
      },
    },
  };
  return { given, program };
}
const hostWith = (program: AoProgram | string): void => useHost({ ...diskHost, program: () => program });

test("--in office has Word draw the file as it is, its pending changes too, and names Word first; over MCP the page comes as a picture", async () => {
  const file = wordFile("Punt.docx", `${para(LINE)}<w:p><w:ins w:id="7" w:author="Odo Pelt" w:date="2026-10-02T09:00:00Z"><w:r><w:t>Bring a pole.</w:t></w:r></w:ins></w:p>`);
  const { given, program } = word(LINE);
  hostWith(program);
  const said = await runAo(["look", file, "--in", "office"], drawing([["LibreOffice's page"]]));
  expect(said.text.split("\n").slice(0, 4)).toEqual(["Drawn by Microsoft Word, as the file opens there.", "1 page of Punt.docx:", `Read these to see them: ${file}.pages/page-01.png`, `page 1: ${LINE}`]);
  expect([given.map((b) => Buffer.from(b).equals(readFileSync(file))), existsSync(`${file}.pages/page-01.png`)]).toEqual([[true], true]);
  const over = await aoServer(none).service.call("look", { path: file, in: "office" });
  expect([over.text.split("\n")[0], over.images?.length]).toEqual(["Drawn by Microsoft Word, as the file opens there.", 1]);
  hostWith(word("ao-look-0badcafe.docx").program);
  expect((await runAo(["look", file, "--in", "office"], none)).text).toContain("ao-look-0badcafe on page 1 is the name of the copy that was drawn");
});

test("unasked LibreOffice draws, and Word where it is not there; asked for an Office program that is not there or opens nothing it draws too, and says why", async () => {
  const file = wordFile("Punt.docx", para(LINE));
  const { given, program } = word(LINE);
  hostWith(program);
  const quick = await runAo(["look", file], drawing([[LINE]]));
  expect([given.length, quick.text.includes("Drawn by"), quick.text.includes(`Microsoft Word is here: ao look "${file}" --in office draws`)]).toEqual([0, false, true]);
  expect((await runAo(["look", file], none)).text).toMatch(/^Drawn by Microsoft Word, as the file opens there\./u);
  hostWith("Microsoft Word is not on this Mac");
  expect((await runAo(["look", file, "--in", "office"], drawing([[LINE]]))).text).toMatch(/^Microsoft Word is not on this Mac: LibreOffice drew this\./u);
  expect((await runAo(["look", file, "--in", "office"], none)).text).toBe(`ao look: ${diskHost.noConverter()}, and Microsoft Word is not on this Mac`);
  const detail = "PowerPoint opens nothing now, until the person at this Mac quits it and opens it again.";
  hostWith({ name: "PowerPoint", converter: { convert: () => Promise.resolve({ ok: false, refusal: { code: "unreachable", detail } } as const) } });
  for (const one of [file, written("Fees.xlsx", xlsxStarter()), written("Talk.pptx", pptxStarter())]) {
    const said = await runAo(["look", one, "--in", "office"], drawing([[LINE]]));
    expect([said.exit, said.text.split("\n")[0]]).toEqual([0, `${detail.slice(0, -1)}: LibreOffice drew this.`]);
    expect((await runAo(["look", one, "--in", "office"], none)).text).toMatch(/ was not drawn: PowerPoint opens nothing now, .* again\.$/u);
  }
});

test("--in office draws a PDF's pages with no field outlined, names the look that draws the rest, and takes no other word and no --near", async () => {
  const file = written("Tolls.pdf", textPdf([["Toll one"], ["Toll two"]]));
  const drawn: string[] = [];
  hostWith({ name: "Preview", pages: (_, pages) => { for (const g of pages.slice(0, 1)) writeFileSync(g.png, (drawn.push(g.png), "png")); return Promise.resolve([1]); } });
  const said = await runAo(["look", file, "--in", "office"], none);
  expect([drawn, said.exit]).toEqual([[`${file}.pages/page-01.png`], 1]);
  expect(said.text).toMatch(/^Drawn by Preview, as the file opens there\./u);
  expect(said.text).toContain(`ao look "${file}" --in office --pages 2 draws them.`);
  expect((await runAo(["look", file, "--in", "word"], none)).exit).toBe(2);
  expect(await runAo(["look", written("Tolls.pptx", new Uint8Array()), "--in", "office", "--near", "1"], none)).toEqual({ exit: 2, text: "ao look: --near draws nothing, so it takes no --in" });
});
