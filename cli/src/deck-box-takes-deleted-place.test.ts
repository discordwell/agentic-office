// A slide's empty placeholder whose line a save deletes holds no place in that save: a text box renamed to that place
// in the same save takes it, and so does a new line `left: words`, rather than a refusal that names the placeholder
// the save deleted as the one to write on.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The name of the layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  return new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
}

/** A deck whose slide 2, on the layout whose placeholders are `places`, holds `lines` under its title. */
async function slideOn(places: string, lines: readonly string[]): Promise<string> {
  const file = written("Quillmarsh.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layoutWith(file, places)}"`, "title: Plover watch", ...lines, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with each empty line of `places` deleted, its flags too, and `edit` applied to the rest. */
function edited(file: string, places: readonly string[], edit: (l: string) => string): void {
  const path = slidePath(file, 2);
  const out: string[] = [];
  let dropping = false;
  for (const l of readFileSync(path, "utf8").split("\n")) {
    const empty = places.some((p) => new RegExp(`^\\{[a-z0-9]+\\} ${p} · [^:]*: ?$`, "u").test(l));
    dropping = empty || (dropping && /^\s+⚑/u.test(l));
    if (!dropping) out.push(edit(l));
  }
  writeFileSync(path, out.join("\n"));
}

it("lets two text boxes renamed left and right take the places of the empty ones the save deletes", async () => {
  const file = await slideOn("title", [
    "text box · x 0.60 y 2.00 w 5.80 h 3.00: Noddy shifts",
    "  Aurk nests early",
    "text box · x 6.90 y 2.00 w 5.80 h 3.00: Ebb shifts",
    "  Brisk nests late",
  ]);
  // The new layout adds its left and right, empty, to the slide.
  const path = slidePath(file, 2);
  const two = layoutWith(file, "title, left, right");
  writeFileSync(path, readFileSync(path, "utf8").replace(/ layout "[^"]+"/u, ` layout "${two}"`));
  expect((await ao("save", file)).text).toMatch(/^- .* left · x [^:]*: ?$/mu);
  let k = 0;
  edited(file, ["left", "right"], (l) =>
    /^\{[a-z0-9]+\} text box · /u.test(l)
      ? l.replace(" text box · ", ` ${["left", "right"][k++] ?? ""} · `)
      : l,
  );
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/not written/iu);
  const text = await reread(file, 2);
  expect(text).not.toMatch(/^\{[a-z0-9]+\} text box · /mu);
  expect(sides(text)).toEqual({
    left: ["Noddy shifts", "Aurk nests early"],
    right: ["Ebb shifts", "Brisk nests late"],
  });
});

it("lets a new line `left: words` take the place of the empty left the save deletes", async () => {
  const file = await slideOn("title, left, right", ["right: Ebb shifts"]);
  edited(file, ["left"], (l) => l);
  const path = slidePath(file, 2);
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(/^(\{[a-z0-9]+\} right · )/mu, "left: Noddy shifts\n$1"),
  );
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/not written/iu);
  expect(sides(await reread(file, 2))).toEqual({ left: ["Noddy shifts"], right: ["Ebb shifts"] });
});

/** The words of a slide file's one left and one right line, each with its paragraphs; a second of either is named. */
function sides(text: string): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  let at: string | null = null;
  for (const l of text.split("\n")) {
    const head = /^\{[a-z0-9]+\} (left|right) · [^:]*(?:: (.*))?$/u.exec(l);
    if (head !== null) {
      const name = head[1] ?? "";
      at = name in out ? `second ${name}` : name;
      out[at] = head[2] === undefined || head[2] === "" ? [] : [head[2]];
      continue;
    }
    if (/^\S/u.test(l)) at = null;
    const para = /^ {2}\{[a-z0-9]+\} (?:• )?(.+)$/u.exec(l)?.[1];
    if (at !== null && para !== undefined) out[at]?.push(para);
  }
  return out;
}
