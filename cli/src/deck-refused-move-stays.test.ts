// A paragraph's line moved to another box with words the save refuses (a tag in angle brackets): its move is not
// written either, and the receipt says why in the folder's words, not the engine's; the line stays where the agent
// wrote it, under the other box, so once the words are fixed the next save writes the move.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The paragraph lines under the piece whose line names `place`, without their anchors, its ⚑ lines left out. */
function under(text: string, place: string): string[] {
  const lines = text.split("\n");
  const at = lines.findIndex((l) => new RegExp(`^\\{[a-z0-9]+\\} ${place} · `, "u").test(l));
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("  "));
  return lines
    .slice(at + 1, end)
    .map((l) => l.trim().replace(/^\{[a-z0-9]+\} /u, ""))
    .filter((l) => !l.startsWith("⚑"));
}

it("keeps a refused moved line under the box it was moved to, and writes the move once its words are fixed", async () => {
  const file = written("Treadles.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const two = /^- "([^"]+)": title, left, right · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${two}"`, "title: treadle rota", "left:", "  warp threads", "  weft threads", "right:", "  heddle checks", ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const weft = lines.findIndex((l) => l.endsWith(" weft threads"));
  const moving = (lines[weft] ?? "").replace("weft threads", "weft <kbd>threads</kbd>");
  const rest = lines.filter((_, i) => i !== weft);
  const heddle = rest.findIndex((l) => l.endsWith(" heddle checks"));
  writeFileSync(path, [...rest.slice(0, heddle + 1), moving, ...rest.slice(heddle + 1)].join("\n"));
  const saved = await ao("save", file);
  const said = saved.text.split("\n").filter((l) => l.includes("Not written") || l.includes("not written"));
  expect({
    exit: saved.exit,
    move: said.some((l) =>
      / moved after \{[a-z0-9]+\}\. Not written: its words on this line are not written, so it does not move either: fix them, then save again$/u.test(l),
    ),
    engine: said.filter((l) => /block now|U\+|closest/u.test(l)),
    right: under(readFileSync(path, "utf8"), "right"),
  }).toEqual({ exit: 1, move: true, engine: [], right: ["• heddle checks", "• weft <kbd>threads</kbd>"] });
  writeFileSync(path, readFileSync(path, "utf8").replace("weft <kbd>threads</kbd>", "weft threads"));
  const again = await ao("save", file);
  const text = readFileSync(path, "utf8");
  expect({
    exit: again.exit,
    left: under(text, "left"),
    right: under(text, "right"),
  }).toEqual({ exit: 0, left: ["• warp threads"], right: ["• heddle checks", "• weft threads"] });
});
