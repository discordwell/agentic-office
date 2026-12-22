// ao look --in office: the program a person opens the file in draws it, and the answer names it. Which program that is,
// the copy it is given, what is said where it is not there, refuses the file or does not answer in time, and that such
// a look ends by its limit. Stand-ins play the programs and what macOS runs its scripts with: no test asks a real one.
import { chmodSync, existsSync, mkdirSync, readdirSync, readFileSync, utimesSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { diskHost, useHost } from "@agentic-office/host/host";
import { programOf } from "@agentic-office/host/programs";
import type { AoProgram } from "@agentic-office/runtime/ao";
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

describe("the program a person opens a file in", () => {
  it("is Word, Excel or PowerPoint where the Mac has it, and Preview's engine for a PDF", () => {
    const { of } = mac(["Microsoft Word", "Microsoft Excel"], "");
    expect(["a.docx", "a.XLSX", "a.pdf"].map((f) => nameOf(of(f)))).toEqual([
      "Microsoft Word",
      "Microsoft Excel",
      "PDFKit, the engine of Apple's Preview",
    ]);
    expect(of("a.pptx")).toBe("Microsoft PowerPoint is not on this Mac");
  });

  it("is none for a workbook that may hold macros, and on another system than macOS", () => {
    expect(mac(["Microsoft Excel"], "").of("a.xlsm")).toMatch(/macros/u);
    const linux = { platform: "linux", apps: [], osascript: "" } as const;
    expect(programOf("a.docx", { HOME: "/" }, linux)).toMatch(/on macOS alone/u);
  });
});

describe("a workbook given to Excel", () => {
  // The script gets: -e, its text, the copy's path, its name, the PDF's path, the seconds it has, a plain file's path
  // and name, and the names of copies left by looks that were killed.
  it("is a copy under a name of its own, beside which the PDF is written, and neither stays", async () => {
    const { of, shared } = mac(
      ["Microsoft Excel"],
      'echo opened >&2; [ "$(basename "$3")" = "$4" ] && { printf "%s of " "$4"; cat "$3"; } > "$5"; echo written >&2',
    );
    const [one, two] = [await asked(of("Fees.xlsx"), "Fees.xlsx"), await asked(of("Fees.xlsx"), "Fees.xlsx")];
    const made = [one, two].map((r) => (r.ok ? new TextDecoder().decode(r.pdf) : r.refusal.detail));
    expect(made[0]).toMatch(/^ao-look-[0-9a-f]{8}\.xlsx of the book$/u);
    expect(made[1]).not.toBe(made[0]);
    expect(readdirSync(shared)).toEqual([]);
  });

  it("is refused in Excel's own words where it did not open it", async () => {
    const { of } = mac(["Microsoft Excel"], 'echo "fault -50 The file is damaged." >&2');
    expect(await asked(of("Fees.xlsx"), "Fees.xlsx")).toMatchObject({
      ok: false,
      refusal: { code: "load_failed", detail: "Microsoft Excel did not open it: The file is damaged." },
    });
  });

  it("is said not to open where Excel answered without a word and showed nothing, or wrote no pages", async () => {
    const shown = mac(["Microsoft Excel"], 'echo "fault 9001 it showed nothing" >&2');
    expect(await asked(shown.of("Fees.xlsx"), "Fees.xlsx")).toMatchObject({ refusal: { code: "load_failed", detail: expect.stringMatching(/^Microsoft Excel does not open this file: /u) } });
    const none = mac(["Microsoft Excel"], 'printf "opened\\nwritten\\n" >&2');
    expect(await asked(none.of("Fees.xlsx"), "Fees.xlsx")).toMatchObject({ refusal: { code: "load_failed", detail: "Microsoft Excel answered that it wrote its pages, and wrote none." } });
  });

  it("is not blamed where Excel opens nothing, a plain file neither, or answers nothing", async () => {
    const stuck = mac(["Microsoft Excel"], '[ -s "$7" ] && printf "fault -9074 An error.\\nstuck\\n" >&2');
    expect(await asked(stuck.of("Fees.xlsx"), "Fees.xlsx")).toMatchObject({
      refusal: { code: "unreachable", detail: expect.stringMatching(/^Microsoft Excel opens nothing now, .* quits it and opens it again\.$/u) },
    });
    const silent = mac(["Microsoft Excel"], "echo silent >&2");
    expect(await asked(silent.of("Fees.xlsx"), "Fees.xlsx")).toMatchObject({
      refusal: { code: "unreachable", detail: expect.stringMatching(/^Microsoft Excel answered nothing for/u) },
    });
    expect([stuck, silent].flatMap((m) => readdirSync(m.shared))).toEqual([]);
  });

  it("has the copies of looks that were killed closed first, and removed", async () => {
    const { of, shared } = mac(["Microsoft Excel"], 'shift 8; echo "fault -1 closed: $*" >&2');
    const [old, half, young] = ["ao-look-0badcafe.xlsx", "ao-look-0badcafe.xlsx.pdf", "ao-look-0badbeef.xlsx"];
    for (const f of [old, half, young]) writeFileSync(join(shared, f), "x");
    for (const f of [old, half]) utimesSync(join(shared, f), 0, 0);
    const r = await asked(of("Fees.xlsx"), "Fees.xlsx");
    const closed = r.ok ? "" : (r.refusal.detail.split("closed: ")[1] ?? "");
    expect(closed.split(" ").sort()).toEqual([old, half]);
    expect(readdirSync(shared)).toEqual([young]);
  });

  it("is said not to be allowed where macOS lets nobody ask Excel", async () => {
    const { of } = mac(["Microsoft Excel"], 'echo "fault -1743 Not authorized." >&2');
    const r = await asked(of("Fees.xlsx"), "Fees.xlsx");
    expect(r.ok ? "" : r.refusal.detail).toMatch(/^macOS does not let ao ask Microsoft Excel/u);
  });

  it("is answered for at the limit where Excel answers nothing, and closed once it does", async () => {
    const free = `${written("closed", new Uint8Array())}-again`;
    const { of, shared } = mac(["Microsoft Excel"], `until [ -e "${free}" ]; do sleep 0.1; done`);
    const start = performance.now();
    const r = await asked(of("Fees.xlsx"), "Fees.xlsx", 1_000);
    expect(performance.now() - start).toBeLessThan(20_000);
    expect(r).toMatchObject({ ok: false, refusal: { code: "deadline" } });
    expect(r.ok ? "" : r.refusal.detail).toMatch(
      /^Microsoft Excel had not opened it after 1 s\..* dialog.* ao closes its copy there, ao-look-[0-9a-f]{8}\.xlsx, once Microsoft Excel answers\.$/u,
    );
    expect(readdirSync(shared).some((f) => f.endsWith(".xlsx"))).toBe(true);
    writeFileSync(free, "");
    await vi.waitFor(() => expect(readdirSync(shared)).toEqual([]), 10_000);
  });

  it.runIf(process.platform === "darwin")("waits for the look before it, which has Excel to itself", async () => {
    const { of } = mac(
      ["Microsoft Excel"],
      'mkdir "$0.busy" || { echo "fault -1 Two at once." >&2; exit; }; sleep 1; echo opened >&2; echo pdf > "$5"; echo written >&2; rmdir "$0.busy"',
    );
    const both = await Promise.all([1, 2].map(() => asked(of("Fees.xlsx"), "Fees.xlsx")));
    expect(both.map((r) => (r.ok ? "drawn" : r.refusal.detail))).toEqual(["drawn", "drawn"]);
  });

  it("is answered for by the limit too where Excel opened it with no time left", async () => {
    const r = await asked(mac(["Microsoft Excel"], "echo opened >&2").of("Fees.xlsx"), "Fees.xlsx");
    expect(r).toMatchObject({ refusal: { code: "deadline", detail: expect.stringMatching(/ too late to write its pages within \d+ s\.$/u) } });
  });

  it("gives no PDF it had not finished writing", async () => {
    const { of } = mac(["Microsoft Excel"], 'echo opened >&2; echo half > "$5"; echo "fault -50 The disk is full." >&2');
    const r = await asked(of("Fees.xlsx"), "Fees.xlsx");
    expect(r.ok ? "" : r.refusal.detail).toBe(
      "Microsoft Excel opened it, but did not write its pages: The disk is full.",
    );
  });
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

describe("ao look", () => {
  it("--in office has Word draw the file as it is, its tracked changes too, and names Word first", async () => {
    const file = wordFile(
      "Punt.docx",
      `${para(LINE)}<w:p><w:ins w:id="7" w:author="Odo Pelt" w:date="2026-10-02T09:00:00Z"><w:r><w:t>Bring a pole.</w:t></w:r></w:ins></w:p>`,
    );
    const { given, program } = word(LINE);
    hostWith(program);
    const said = await runAo(["look", file, "--in", "office"], drawing([["LibreOffice's page"]]));
    expect(said.text.split("\n")).toEqual([
      "Drawn by Microsoft Word, as the file opens there.",
      "1 page of Punt.docx:",
      `Read these to see them: ${file}.pages/page-01.png`,
      `page 1: ${LINE}`,
      "1 page in all.",
      `The drawings are in ${file}.pages/, which ao close removes.`,
    ]);
    expect(given.map((b) => Buffer.from(b).equals(readFileSync(file)))).toEqual([true]);
    expect(existsSync(`${file}.pages/page-01.png`)).toBe(true);
  });

  it("over MCP takes in, and carries Word's page as an image", async () => {
    const file = wordFile("Punt.docx", para(LINE));
    hostWith(word(LINE).program);
    const said = await aoServer(none).service.call("look", { path: file, in: "office" });
    expect(said.text.split("\n")[0]).toBe("Drawn by Microsoft Word, as the file opens there.");
    expect(said.images?.length).toBe(1);
  });

  it("has LibreOffice draw the file unasked, and Word where there is no LibreOffice", async () => {
    const file = wordFile("Punt.docx", para(LINE));
    const { given, program } = word(LINE);
    hostWith(program);
    const quick = await runAo(["look", file], drawing([[LINE]]));
    expect({ word: given.length, text: quick.text }).toEqual({
      word: 0,
      text: expect.not.stringContaining("Drawn by"),
    });
    expect(quick.text).toContain(`Microsoft Word is here: ao look "${file}" --in office draws`);
    const only = await runAo(["look", file], none);
    expect({ word: given.length, first: only.text.split("\n")[0] }).toEqual({
      word: 1,
      first: "Drawn by Microsoft Word, as the file opens there.",
    });
  });

  it("says that Word is not there, and draws as it does unasked", async () => {
    const file = wordFile("Punt.docx", para(LINE));
    hostWith("Microsoft Word is not on this Mac");
    const said = await runAo(["look", file, "--in", "office"], drawing([[LINE]]));
    expect(said.exit).toBe(0);
    expect(said.text.split("\n")[0]).toBe("Microsoft Word is not on this Mac: LibreOffice drew this.");
    const nothing = await runAo(["look", file, "--in", "office"], none);
    expect(nothing.text).toBe(
      `ao look: ${diskHost.noConverter()}, and Microsoft Word is not on this Mac`,
    );
  });

  it("has LibreOffice draw each format where its program opens nothing, and says why first", async () => {
    const detail = "PowerPoint opens nothing now, until the person at this Mac quits it and opens it again.";
    const convert = () => Promise.resolve({ ok: false, refusal: { code: "unreachable", detail } } as const);
    hostWith({ name: "PowerPoint", converter: { convert } });
    const files = [
      wordFile("Punt.docx", para(LINE)),
      written("Fees.xlsx", xlsxStarter()),
      written("Talk.pptx", pptxStarter()),
    ];
    for (const file of files) {
      const said = await runAo(["look", file, "--in", "office"], drawing([[LINE]]));
      const last = said.text.split("\n").at(-1);
      expect({ exit: said.exit, first: said.text.split("\n")[0], last }, file).toEqual({
        exit: 0,
        first: `${detail.slice(0, -1)}: LibreOffice drew this.`,
        last: `The drawings are in ${file}.pages/, which ao close removes.`,
      });
      const alone = await runAo(["look", file, "--in", "office"], none);
      expect(alone.text, file).toMatch(/ was not drawn: PowerPoint opens nothing now, .* again\.$/u);
    }
  });

  it("names a page that prints the copy's name where the file prints its own", async () => {
    const file = wordFile("Punt.docx", para(LINE));
    hostWith(word("ao-look-0badcafe.docx").program);
    const said = await runAo(["look", file, "--in", "office"], none);
    expect(said.text).toContain("ao-look-0badcafe on page 1 is the name of the copy that was drawn");
  });

  it("--in office shows a PDF's pages with no field outlined, and names the look that draws the rest", async () => {
    const file = written("Tolls.pdf", textPdf([["Toll one"], ["Toll two"]]));
    const drawn: string[] = [];
    hostWith({
      name: "Preview",
      pages: (_, pages) => {
        for (const g of pages.slice(0, 1)) writeFileSync(g.png, (drawn.push(g.png), "png"));
        return Promise.resolve([1]);
      },
    });
    const said = await runAo(["look", file, "--in", "office"], none);
    expect(drawn).toEqual([`${file}.pages/page-01.png`]);
    expect({ exit: said.exit, first: said.text.split("\n")[0] }).toEqual({
      exit: 1,
      first: "Drawn by Preview, as the file opens there.",
    });
    expect(said.text).toContain(`ao look "${file}" --in office --pages 2 draws them.`);
  });

  it("takes no other word after --in, and none beside --near, which draws nothing", async () => {
    const file = written("Tolls.pptx", new Uint8Array());
    expect(await runAo(["look", file, "--in", "word"], none)).toMatchObject({ exit: 2 });
    expect(await runAo(["look", file, "--in", "office", "--near", "1"], none)).toMatchObject({
      exit: 2,
      text: "ao look: --near draws nothing, so it takes no --in",
    });
  });
});
