// A table's row lines put in a new order move its rows there: each row keeps its own cells, their fills and all, and
// the receipt says which rows moved. The save after it has nothing to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FILLS: Readonly<Record<string, string>> = { ready: "93C47D", waiting: "F6B26B", stuck: "E06666" };

/** A deck whose slide 2 holds a table of three jobs, each one's mark cell filled in the colour of its word. */
async function jobs(): Promise<string> {
  const file = written("Smew.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Smew slipway list",
      "content:",
      "  table",
      "  | task | mark |",
      "  | caulk seams | ready |",
      "  | tar keel | waiting |",
      "  | mend sail | stuck |",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const fills = [...text.matchAll(/\{([a-z0-9]+)\} (ready|waiting|stuck) \|$/gmu)].map(
    (m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`,
  );
  writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${fills.join(", ")}`));
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Each body row of slide 2's table in the saved file: its words, and its last cell's fill. */
function rows(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].slice(1).map((m) => {
    const words = [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(" | ");
    const fill = [...m[0].matchAll(/srgbClr val="([0-9A-F]{6})"/gu)].at(-1)?.[1] ?? "none";
    return `${words} ${fill}`;
  });
}

it("moves a table's rows to the order of their lines, each with its own fill", async () => {
  const file = await jobs();
  expect(rows(file)).toEqual(["caulk seams | ready 93C47D", "tar keel | waiting F6B26B", "mend sail | stuck E06666"]);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const body = lines.flatMap((l, i) => (/^ {2}\| \{[a-z0-9]+\} (?!task )/u.test(l) ? [i] : []));
  const order = body.map((i) => lines[i] ?? "").reverse();
  body.forEach((i, k) => {
    lines[i] = order[k] ?? "";
  });
  writeFileSync(path, lines.join("\n"));
  const s = await ao("save", file);
  expect(s.text).toMatch(/^- slides\/\S+ line \d+: row moved/mu);
  expect(rows(file)).toEqual(["mend sail | stuck E06666", "tar keel | waiting F6B26B", "caulk seams | ready 93C47D"]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("refuses, naming why, rows put in a new order across cells merged down two rows", async () => {
  const file = await jobs();
  await ao("close", file);
  // The first two body rows' first cells merged down, as PowerPoint writes it: the first spans two rows, the next goes on.
  const merged = partsRewritten(
    readFileSync(file),
    (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
    (xml) => {
      const rows = [...xml.matchAll(/<a:tr\b/gu)].map((m) => m.index);
      const first = (from: number): number => xml.indexOf("<a:tc", from);
      const [one, two] = [first(rows[1] ?? 0), first(rows[2] ?? 0)];
      return `${xml.slice(0, one)}<a:tc rowSpan="2"${xml.slice(one + 5, two)}<a:tc vMerge="1"${xml.slice(two + 5)}`;
    },
  );
  writeFileSync(file, merged);
  await ao("open", file);
  const path = slidePath(file, 2);
  // The last row's line put between the two whose cells are merged.
  const lines = readFileSync(path, "utf8").split("\n");
  const last = lines.findIndex((l) => / mend sail \|/u.test(l));
  const first = lines.findIndex((l) => / caulk seams \|/u.test(l));
  const moved = [...lines.slice(0, last), ...lines.slice(last + 1)];
  moved.splice(first + 1, 0, lines[last] ?? "");
  writeFileSync(path, moved.join("\n"));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/^Nothing to write/u);
  expect(s.text).toMatch(/row moved .*Not written: .*moving a row or column through merged table cells/u);
  expect(rows(file)).toEqual(["caulk seams | ready 93C47D", "tar keel | waiting F6B26B", "mend sail | stuck E06666"]);
});
