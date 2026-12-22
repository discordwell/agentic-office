// The folder ao names for scripts and scratch files stands outside the folder of the person's files: one a document in
// the system's temporary folder, made by the open that names it and the same at every open. A close takes it away with
// the scripts, drawings and copies in it, and names once what it does not know as scratch.
import { spawn } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, statSync, symlinkSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { removeScratch, scratchNamed } from "./testing/scratch.ts";
import { drawing, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";
import { builtAo } from "./testing/built.ts";

afterEach(() => {
  removeScratch();
  removeCopies();
});

const NO_RENDERER = { PATH: "" };
const ao = async (...args: string[]): Promise<string> => {
  const said = await runAo(args, NO_RENDERER);
  expect(said.exit, said.text).toBe(0);
  return said.text;
};
/** The document opened: the folder its open names for scratch files. */
const placeOf = async (file: string): Promise<string> => scratchNamed(await ao("open", file));
const memo = (): string => wordFile("Moss memo.docx", para("Moss needs shade."));
const put = (dir: string, path: string, text: string): void => {
  mkdirSync(dirname(join(dir, path)), { recursive: true });
  writeFileSync(join(dir, path), text);
};

describe("the folder an open names for scripts and scratch files", () => {
  it("is there, empty, outside the document's folder, and the same at the next open", async () => {
    const file = memo();
    const place = await placeOf(file);
    expect(place.startsWith(dirname(file))).toBe(false);
    expect(readdirSync(place)).toEqual([]);
    expect(statSync(place).mode & 0o077).toBe(0);
    await ao("close", file);
    expect(await placeOf(file)).toBe(place);
    expect(readdirSync(dirname(file)).sort()).toEqual(["Moss memo.docx", "Moss memo.docx.ao"]);
  });

  it("is one a document", async () => {
    const file = memo();
    const other = join(dirname(file), "Fern memo.docx");
    copyFileSync(file, other);
    expect(await placeOf(file)).not.toBe(await placeOf(other));
  });

  it("is not made up from what another program wrote into the folder's state", async () => {
    const file = memo();
    await placeOf(file);
    const mine = join(dirname(file), "mine");
    put(mine, "plan.py", "print(3)\n");
    writeFileSync(join(`${file}.ao`, ".state", "scratch.json"), JSON.stringify({ place: mine, there: [], beside: false }));
    expect((await runAo(["close", file], NO_RENDERER)).exit).not.toBe(0);
    expect(existsSync(join(mine, "plan.py"))).toBe(true);
  });

  it("is work/ beside the document where the temporary folder takes none", async () => {
    const file = memo();
    const temp = join(dirname(file), "temp");
    writeFileSync(temp, "");
    vi.stubEnv("TMPDIR", temp);
    expect(await ao("open", file)).toContain(`${join(dirname(file), "work")}/`);
    expect(existsSync(join(dirname(file), "work"))).toBe(false);
    await ao("close", file);
  });

  it("is never a link that stood there before", async () => {
    const file = memo();
    const place = await placeOf(file);
    await ao("close", file);
    symlinkSync(dirname(file), place);
    const next = await placeOf(file);
    expect(next).not.toBe(place);
    expect(readdirSync(next)).toEqual([]);
  });
});

describe("a close, of what the scratch folder holds", () => {
  it("takes away scripts, what they leave, drawings and copies of the document, with the folder, and says nothing", async () => {
    const file = memo();
    const place = await placeOf(file);
    copyFileSync(file, join(place, "before.docx"));
    editBody(file, (ls) => ls.map((l) => l.replace("shade", "deep shade")));
    await ao("save", file);
    copyFileSync(file, join(place, "after.docx"));
    put(place, "fix.py", "print(1)\n");
    put(place, "run/check", "#!/bin/sh\necho 1\n");
    put(place, "run/__pycache__/fix.cpython-312.pyc", "x");
    put(place, "x/[Content_Types].xml", "<Types/>");
    put(place, "x/word/document.xml", "<w:document/>");
    const looked = await runAo(["look", file, "--out", join(place, "pages")], drawing([["Moss needs deep shade."]]));
    expect(looked.exit, looked.text).toBe(0);
    const text = await ao("close", file);
    expect(existsSync(place)).toBe(false);
    expect(text).not.toContain(place);
    expect(readdirSync(dirname(file))).toEqual(["Moss memo.docx"]);
  });

  it("leaves and names once a file it does not know as scratch, and takes the scripts beside it", async () => {
    const file = memo();
    const place = await placeOf(file);
    put(place, "fix.py", "print(1)\n");
    put(place, "rates.csv", "shade,3\n");
    put(place, "x/[Content_Types].xml", "<Types/>");
    put(place, "x/notes.txt", "Ask about the shade.\n");
    const line = (await ao("close", file)).split("\n").filter((l) => l.includes(place));
    expect(line).toHaveLength(1);
    expect(line[0]).toMatch(/^Left: /u);
    expect(line[0]).toContain("rates.csv and x/");
    expect(line[0]).not.toContain("fix.py");
    expect(readFileSync(join(place, "rates.csv"), "utf8")).toBe("shade,3\n");
    expect(readFileSync(join(place, "x", "notes.txt"), "utf8")).toBe("Ask about the shade.\n");
    expect(existsSync(join(place, "fix.py"))).toBe(false);
    await placeOf(file);
    expect(await ao("close", file)).not.toContain(place);
    expect(existsSync(join(place, "rates.csv"))).toBe(true);
  });

  it("keeps the scripts while another document beside it is open, and takes them with that one's close", async () => {
    const file = memo();
    const beside = join(dirname(file), "Fern memo.docx");
    copyFileSync(file, beside);
    const place = await placeOf(file);
    await placeOf(beside);
    put(place, "both.py", "print(2)\n");
    await ao("close", file);
    expect(existsSync(join(place, "both.py"))).toBe(true);
    await ao("close", beside);
    expect(existsSync(place)).toBe(false);
  });

  it("keeps the folder, empty, where a shell stands in it", async () => {
    if (!existsSync("/proc/self/cwd")) return;
    const file = memo();
    const place = await placeOf(file);
    put(place, "fix.py", "print(1)\n");
    const main = builtAo();
    const shell = spawn("/bin/sh", ["-c", `"${process.execPath}" "${main}" close "${file}" && ls && pwd -P`], {
      cwd: place,
      env: { ...process.env, PATH: "/usr/bin:/bin" },
    });
    let out = "";
    shell.stdout.on("data", (d: Buffer) => (out += d.toString()));
    const code = await new Promise((done) => shell.on("close", done));
    expect({ code, there: existsSync(join(place, "fix.py")), last: out.trimEnd().split("\n").at(-1) }).toEqual({
      code: 0,
      there: false,
      last: expect.stringContaining(basename(place)),
    });
  });

  it("leaves a work/ folder that stood beside the document before the open, and does not speak of it", async () => {
    const file = memo();
    put(dirname(file), "work/plan.txt", "Plant in May.\n");
    await placeOf(file);
    expect(await ao("close", file)).not.toContain(join(dirname(file), "work"));
    expect(existsSync(join(dirname(file), "work", "plan.txt"))).toBe(true);
  });
});
