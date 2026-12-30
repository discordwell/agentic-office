// ao mcp: the same commands over MCP on a file of each kind, the names it gives their arguments, the drawings that an
// answer carries as pictures, and that it lists its tools before it has read any of the code for documents.
import { spawn } from "node:child_process";
import { chmodSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { partOf } from "../../calls/src/testing/word.ts";
import { aoServer, type AoServer } from "./mcp.ts";
import { edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, KINDS, LET, onEachKind, put, typed } from "./testing/kinds.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";

const servers: AoServer[] = [], dirs: string[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
  removeCopies();
});
/** A server with no program to draw pages, but the one that `env` names. */
function server(env: NodeJS.ProcessEnv = { PATH: "" }): AoServer {
  const s = aoServer(env);
  servers.push(s);
  return s;
}

test("each kind of file goes through open, save, undo and close over MCP as through the command", () => onEachKind(async (kind) => {
  const { service } = server();
  const path = put(kind);
  const call = async (tool: string, args: Record<string, unknown> = {}): Promise<readonly [boolean, string]> => {
    const a = await service.call(tool, { path, ...args });
    return [a.isError, a.text];
  };
  const tools = service.tools.map((t) => t.name);
  expect(await call("open")).toEqual([false, expect.stringContaining("README.md, follows")]);
  typed(path, LET, "Dunmarrow Sailing 12");
  expect(await call("save")).toEqual([false, expect.stringMatching(new RegExp(`^Saved ${KINDS[kind].name}`, "u"))]);
  expect(bytesAt(path)).not.toEqual(KINDS[kind].bytes);
  expect((await call("find", { words: "Dunmarrow" }))[1]).toContain(/docx|pptx/u.test(path) ? '"Dunmarrow" in Slips' : "is neither");
  expect(await call("undo")).toEqual([false, expect.stringMatching(/^Undone/u)]);
  expect(bytesAt(path)).toEqual(KINDS[kind].bytes);
  expect(await call("close")).toEqual([false, expect.stringMatching(/^Closed/u)]);
  // No document adds a tool of its own to the list.
  expect([tools.length, service.tools.map((t) => t.name)]).toEqual([8, tools]);
}));

test("track and author are the command's own, and look and new answer as the command does", async () => {
  const { service } = server();
  const path = put("a Word file");
  await service.call("open", { path, track: true, author: "Mara Holtby" });
  typed(path, LET, "Dunmarrow Sailing 12");
  await service.call("save", { path, track: true, author: "Mara Holtby" });
  expect(partOf(bytesAt(path))).toMatch(/<w:del [^>]*w:author="Mara Holtby"[\s\S]*<w:ins [^>]*w:author="Mara Holtby"/u);
  const deck = put("a deck");
  expect((await service.call("look", { path: deck, near: 0.5 })).text).toBe((await ao("look", deck, "--near", "0.5")).text);
  const list = written("stock.csv", new TextEncoder().encode("Item,Qty\nRope,3\n"));
  expect(await service.call("open", { path: list })).toMatchObject({ isError: true, text: expect.stringContaining("stock.csv is a list in plain text") });
  expect((await service.call("new", { path: join(dirname(list), "stock.xlsx"), from: `${list} · no header` })).text).toContain("2 rows, with no header, 2 columns");
});

test("a file's path is taken under three names in every tool, and a name that a tool has not is told with those it has", async () => {
  const { service } = server();
  const path = put("a Word file");
  const said = async (tool: string, args: Record<string, unknown>): Promise<string> => (await service.call(tool, args)).text;
  for (const [tool, more] of [["open", { fresh: true }], ["find", { words: "Skelby" }], ["save", {}], ["look", {}], ["undo", {}], ["bring", { copies: ["/tmp/none.docx"] }]] as const) {
    await said("open", { path });
    const asked = await said(tool, { ...more, path });
    for (const name of ["file_path", "file"]) expect([tool, await said(tool, { ...more, [name]: path })]).toEqual([tool, asked]);
  }
  expect(await said("close", { file: path })).toMatch(/^Closed/u);
  expect(await said("open", { filename: path })).toBe("ao: open has no filename; it takes path, and fresh, track or author if you choose");
  expect(await said("open", { path, fresh: "yes" })).toBe("ao: open cannot take fresh as given; it takes path, and fresh, track or author if you choose");
  expect(await said("close", {})).toBe("ao: close takes path, and discard or original if you choose");
  expect(await said("save", { path, file_path: "/tmp/other.docx" })).toBe(`ao: save works on one file, and path is "${path}" where file_path is "/tmp/other.docx": give path alone`);
});

test("a look and a deck's save carry their first drawings as pictures, and name the files of the rest to read", async () => {
  const SLIDES = 12, dir = mkdtempSync(join(tmpdir(), "ao-mcp-"));
  dirs.push(dir);
  writeFileSync(join(dir, "pages.pdf"), heavyPdf(SLIDES, 4));
  const soffice = join(dir, "soffice");
  writeFileSync(soffice, `#!/bin/sh\nfor a in "$@"; do [ "$prev" = "--outdir" ] && out="$a"; prev="$a"; last="$a"; done\nb=$(basename "$last")\nmkdir -p "$out" && cp "${dir}/pages.pdf" "$out/\${b%.*}.pdf"\n`);
  chmodSync(soffice, 0o755);
  const { service } = server({ PATH: process.env["PATH"] ?? "", SOFFICE: soffice });
  const png = (path: string): string => readFileSync(path).toString("base64");
  const toRead = (text: string): string[] => text.split("\n").filter((l) => /\bread\b/iu.test(l)).flatMap((l) => l.split(" ").filter((w) => w.endsWith(".png")));
  const deck = written("Deck.pptx", generatedDeck(`briefing.${SLIDES}`));
  const slide = (n: number): string => join(`${deck}.pages`, basename(slidePath(deck, n)).replace(/md$/u, "png"));
  await service.call("open", { path: deck });
  for (const n of [3, 5]) edit(deck, n, /^\{[a-z0-9]+\} title · .*: /u, (l) => `${l} (revised)`);
  const saved = await service.call("save", { path: deck });
  expect([saved.isError, saved.images, toRead(saved.text)]).toEqual([false, [3, 5].map((n) => png(slide(n))), []]);
  const looked = await service.call("look", { path: deck, pages: "2,4", zoom: 2 });
  expect([looked.images, toRead(looked.text)]).toEqual([[2, 4].map((n) => png(slide(n))), []]);
  const word = put("a Word file");
  const all = await service.call("look", { path: word });
  const page = (_: unknown, i: number): string => join(`${word}.pages`, `page-${String(i + 1).padStart(2, "0")}.png`);
  const [pages, shown] = [Array.from({ length: SLIDES }, page), all.images?.length ?? 0];
  expect([shown > 0 && shown < SLIDES, all.images, toRead(all.text)]).toEqual([true, pages.slice(0, shown).map(png), pages.slice(shown)]);
  expect((await service.call("look", { path: word, pages: "last" })).text).toBe('ao: pages "last": write pages as 3, 3-5 or 1,4');
});

test("the server lists its tools before the code of any format is loaded, and a call after waits for that code", async () => {
  const dir = mkdtempSync(join(tmpdir(), "ao-first-"));
  dirs.push(dir);
  const LOADS = join(dir, "loads.txt");
  const logged = `import { appendFileSync } from "node:fs"; import { registerHooks } from "node:module";
const log = (line) => appendFileSync(process.env.LOADS, line + "\\n");
registerHooks({ load(url, context, next) { log(url); return next(url, context); } });
const write = process.stdout.write.bind(process.stdout);
process.stdout.write = (...said) => { log("answer"); return write(...said); };`;
  const requests = [
    { method: "initialize", params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "client", version: "1" } } },
    { method: "tools/list", params: {} },
    { method: "tools/call", params: { name: "open", arguments: { path: "/no/such/letter.docx" } } },
  ];
  const child = spawn(process.execPath, ["--import", `data:text/javascript,${encodeURIComponent(logged)}`, join(import.meta.dirname, "main.ts"), "mcp"], { env: { ...process.env, LOADS }, stdio: ["pipe", "pipe", "ignore"] });
  const answers: { readonly result?: { readonly tools?: readonly unknown[]; readonly content?: readonly { readonly text: string }[] } }[] = [];
  const ask = (): void => {
    const next = requests[answers.length];
    if (next === undefined) child.stdin.end();
    else child.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", id: answers.length, ...next })}\n`);
  };
  let held = "";
  child.stdout.on("data", (bytes: Buffer) => {
    const lines = (held + bytes.toString("utf8")).split("\n");
    held = lines.pop() ?? "";
    for (const line of lines) {
      answers.push(JSON.parse(line) as (typeof answers)[number]);
      ask();
    }
  });
  ask();
  await new Promise((done) => child.on("exit", done));
  const log = readFileSync(LOADS, "utf8").trimEnd().split("\n");
  const reads = (part: readonly string[]): boolean => part.some((l) => l.includes("/engine/service/"));
  expect([answers[1]?.result?.tools?.length, reads(log.slice(0, log.indexOf("answer", log.indexOf("answer") + 1)))]).toEqual([8, false]);
  expect([answers[2]?.result?.content?.[0]?.text, reads(log)]).toEqual([expect.stringContaining("/no/such/letter.docx"), true]);
});
