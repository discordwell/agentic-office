// The library package as a program gets it: built from the repository, installed from its .tgz in an empty folder, and
// `read` and `change` called from there on a file's bytes. The calls write nothing to disk: not in the folder they run in,
// nor in the home or the temporary folder.
import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { afterAll, beforeAll, expect, test } from "vitest";
import type { Changed, Reading } from "./index.ts";
import { book } from "./testing/book.ts";
import { para, partOf, run, word } from "./testing/word.ts";

const REPO = resolve(import.meta.dirname, "../..");
let work = "";
let app = "";

function ran(command: string, args: readonly string[], cwd: string, env: NodeJS.ProcessEnv = {}): string {
  const r = spawnSync(command, args, { cwd, encoding: "utf8", shell: process.platform === "win32", env: { ...process.env, ...env } });
  if (r.status !== 0) throw new Error(`${command} ${args.join(" ")} exited ${r.status}\n${r.stdout}${r.stderr}`);
  return r.stdout;
}

beforeAll(() => {
  work = mkdtempSync(join(tmpdir(), "ao-library-test-"));
  app = join(work, "app");
  mkdirSync(app);
  ran(process.execPath, [join(REPO, "scripts/library.ts"), work], REPO);
  const packed = readdirSync(work).find((f) => f.endsWith(".tgz")) ?? "";
  writeFileSync(join(app, "package.json"), JSON.stringify({ name: "app", private: true, type: "module" }));
  ran("pnpm", ["add", "--prefer-offline", join(work, packed)], app);
}, 300_000);
afterAll(() => {
  rmSync(work, { recursive: true, force: true });
});

const SCRIPT = `
import { readFileSync, writeFileSync } from "node:fs";
import { change, read } from "agentic-office/calls";
const file = readFileSync("rules.docx");
const reading = await read(file);
const line = reading.lines.find((l) => l.text.includes("swept"))?.line;
const [direct, tracked] = await Promise.all([
  change(file, [{ line, text: "The loft is swept daily." }], { author: "Ann Teal" }),
  change(file, [{ after: line, text: "The beam is tarred in May." }], { author: "Karl Wren", tracked: true }),
]);
writeFileSync("direct.docx", direct.file);
writeFileSync("tracked.docx", tracked.file);
const plain = ({ file: _, ...rest }) => rest;
console.log(JSON.stringify({ reading, direct: plain(direct), tracked: plain(tracked) }));
`;

test("read and change work from the packed library, in a folder that holds nothing else", () => {
  writeFileSync(join(app, "rules.docx"), word(para(run("The loft is swept weekly.")) + para(run("The gate is shut at dusk."))));
  writeFileSync(join(app, "rules.mjs"), SCRIPT);
  const before = readdirSync(app);
  const own = join(work, "home");
  mkdirSync(own);
  const said = JSON.parse(ran(process.execPath, ["rules.mjs"], app, { HOME: own, USERPROFILE: own, TMPDIR: own, TEMP: own, TMP: own })) as {
    readonly reading: Reading;
    readonly direct: Omit<Changed, "file">;
    readonly tracked: Omit<Changed, "file">;
  };
  expect(said.reading.lines.map((l) => l.text)).toEqual(["The loft is swept weekly.", "The gate is shut at dusk."]);
  expect(said.direct.changes.map((c) => [c.kind, c.now])).toEqual([["text", "The loft is swept daily."]]);
  expect(said.tracked.changes.map((c) => [c.kind, c.now])).toEqual([["added", "The beam is tarred in May."]]);
  expect(partOf(readFileSync(join(app, "direct.docx")))).toContain("The loft is swept daily.");
  expect(partOf(readFileSync(join(app, "tracked.docx")))).toContain('w:author="Karl Wren"');
  expect(readdirSync(app).sort()).toEqual([...before, "direct.docx", "tracked.docx"].sort());
  expect(readdirSync(own)).toEqual([]);
});

test("a workbook's formulas are worked out from the packed library, and its engine lets the program end", () => {
  writeFileSync(join(app, "fees.xlsx"), book([{ name: "Fees", rows: [["Gig", 27], ["Punt", 3], ["All", { f: "SUM(B1:B2)", v: 30 }]] }]));
  writeFileSync(
    join(app, "fees.mjs"),
    `import { readFileSync } from "node:fs";
import { change } from "agentic-office/calls";
const done = await change(readFileSync("fees.xlsx"), [{ cell: "Fees!B2", value: 5 }], { author: "Ann Teal" });
console.log(JSON.stringify(done.changes.map((c) => c.now)));
`,
  );
  expect(JSON.parse(ran(process.execPath, ["fees.mjs"], app))).toEqual(["B2: 5", "B3: =SUM(B1:B2) → 32"]);
});

test("the package's own types describe the two calls", () => {
  writeFileSync(
    join(app, "typed.ts"),
    `import { change, read, type Change, type Edit } from "agentic-office/calls";
export async function kinds(file: Uint8Array): Promise<readonly Change["kind"][]> {
  const reading = await read(file, { find: "gate" });
  const edits: Edit[] = reading.ok ? reading.lines.map((l) => ({ remove: l.line })) : [];
  const done = await change(file, edits, { author: "Ann Teal", tracked: true, now: new Date(0) });
  return done.ok ? done.changes.map((c) => c.kind) : [];
}
`,
  );
  const tsc = join(REPO, "node_modules/typescript/bin/tsc");
  const types = ["--typeRoots", join(REPO, "node_modules/@types"), "--types", "node"];
  expect(ran(process.execPath, [tsc, "--noEmit", "--strict", "--module", "nodenext", "--target", "esnext", ...types, "typed.ts"], app)).toBe("");
});
