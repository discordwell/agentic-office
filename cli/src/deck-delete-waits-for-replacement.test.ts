// A save does not write the deletion of what a line it refuses was written to replace: a text box's lines deleted and a
// new box or new lines of its words refused keep the old box; a title's line replaced by a line not written keeps the
// title. A slide number's line written again without its anchor is the slide's own slide number, which stays under a
// layout that places one and goes with a new one that places none, where a line of the next save adds it again.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The name of the layout whose theme.md line matches `line`. */
function layoutWith(file: string, line: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  return new RegExp(`^- "([^"]+)": ${line}`, "mu").exec(theme)?.[1] ?? "";
}

/** A deck whose slide 2, on the layout whose placeholders are `places`, holds `lines` under its title. */
async function slideOn(places: string, lines: readonly string[]): Promise<string> {
  const file = written("Skuas.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layoutWith(file, `${places} · `)}"`, "title: Petrel count", ...lines, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with `edit` applied to its lines. */
function edited(file: string, edit: (lines: string[]) => string[]): void {
  const path = slidePath(file, 2);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
}

/** Each anchored piece line of a slide's file, its kind with the words of the paragraph lines under it. */
function pieces(text: string): string[] {
  const out: string[] = [];
  for (const l of text.split("\n")) {
    const head = /^\{[a-z0-9]+\} ([a-z ]+?) · /u.exec(l);
    if (head !== null) out.push(head[1] ?? "");
    const para = /^ {2}\{[a-z0-9]+\} (?:• )?(.+)$/u.exec(l);
    if (para !== null && out.length > 0) out[out.length - 1] += ` | ${para[1] ?? ""}`;
  }
  return out;
}

describe("a deletion whose replacement is not written", () => {
  it("keeps a text box whose words a refused new box was to hold", async () => {
    const file = await slideOn("title", [
      "text box · x 0.60 y 2.00 w 5.80 h 2.00: Fulmar shifts",
      "  Dunlin flies at dawn",
    ]);
    // A layout with empty left and right places: a new text box there is refused, its words go in those places.
    edited(file, (ls) =>
      ls.map((l) => l.replace(/ layout "[^"]+"/u, ` layout "${layoutWith(file, "title, left, right · ")}"`)),
    );
    expect((await ao("save", file)).exit).toBe(0);
    edited(file, (ls) => {
      // The box's line and every line under it deleted.
      const box = ls.findIndex((l) => / text box · /u.test(l));
      const end = ls.findIndex((l, i) => i > box && !l.startsWith(" "));
      const rest = ls.filter((_, i) => i < box || i >= end);
      const notes = rest.findIndex((l) => l.startsWith("notes"));
      return [
        ...rest.slice(0, notes),
        "text box · x 6.90 y 5.00 w 5.80 h 1.40: Fulmar shifts",
        "  Dunlin flies at dawn",
        ...rest.slice(notes),
      ];
    });
    const s = await ao("save", file);
    expect(s.text).toMatch(/^- .* text box deleted\. Not written: /mu);
    expect(pieces(await reread(file, 2))).toContain("text box | Fulmar shifts | Dunlin flies at dawn");
    expect(s.exit).toBe(1);
  });

  it("keeps a title whose line was replaced by a line headed by a paragraph's anchor", async () => {
    const file = await slideOn("title, content", ["content:", "  Murre nests early", "  Skua counts late"]);
    edited(file, (ls) => {
      const title = ls.findIndex((l) => / title · /u.test(l));
      const para = /^ {2}(\{[a-z0-9]+\})/u.exec(ls[title + 1] ?? "")?.[1] ?? "";
      return [...ls.slice(0, title), `${para} title: Petrel tally`, ...ls.slice(title + 2)];
    });
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/^- .* title deleted$/mu);
    expect(pieces(await reread(file, 2))[0]).toBe("title | Petrel count");
    expect(s.exit).toBe(1);
  });

  it("keeps a text box whose words refused new lines under the slide's content were to hold", async () => {
    const file = await slideOn("title, content", [
      "content:",
      "  Murre nests early",
      "text box · x 0.60 y 5.40 w 12.00 h 1.00: **Fulmar shifts**",
    ]);
    edited(file, (ls) => {
      const box = ls.findIndex((l) => / text box · /u.test(l));
      const end = ls.findIndex((l, i) => i > box && !l.startsWith(" "));
      const rest = ls.filter((_, i) => i < box || i >= end);
      // Its words typed plain under the content's line, beside a line whose tag no slide carries: neither is written.
      const murre = rest.findIndex((l) => l.endsWith(" Murre nests early"));
      return [...rest.slice(0, murre + 1), "  Fulmar shifts", "  Skua on the <em>ledge</em>", ...rest.slice(murre + 1)];
    });
    const s = await ao("save", file);
    expect(s.text).toMatch(/^- .* text box deleted\. Not written: /mu);
    expect(await reread(file, 2)).toMatch(/^\{[a-z0-9]+\} text box · .*: \*\*Fulmar shifts\*\*$/mu);
    expect(s.exit).toBe(1);
  });
});

describe("a slide number's line written again without its anchor", () => {
  /** Slide 2's slide number line without its anchor, and its head line's layout `layout` when one is given. */
  function unanchored(file: string, layout?: string): void {
    edited(file, (ls) =>
      ls.map((l) =>
        l
          .replace(/^\{[a-z0-9]+\} (slide number · )/u, "$1")
          .replace(/ layout "[^"]+"/u, layout === undefined ? "$&" : ` layout "${layout}"`),
      ),
    );
  }

  it("keeps the slide's own slide number", async () => {
    const file = await slideOn("title, content", ["content:", "  Murre nests early"]);
    unanchored(file);
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/Not written/u);
    expect(pieces(await reread(file, 2))).toContain("slide number");
    expect(s.exit).toBe(0);
  });

  it("is told the slide's own goes with its layout when the slide's new layout places none, and which line adds one after", async () => {
    const file = await slideOn("title, content", ["content:", "  Murre nests early"]);
    unanchored(file, layoutWith(file, "title, content · [^·]* · a divider"));
    const s = await ao("save", file);
    expect(s.text).toMatch(
      /not written: "slide number" is no placeholder of the layout "[^"]+", whose placeholders are title, content, so the slide's own goes with the layout it leaves: leave this line out; once this is saved, a `slide number` line adds one, if the slide's master has a place for it$/mu,
    );
    expect(s.exit).toBe(1);
    edited(file, (ls) => ls.filter((l) => !l.startsWith("slide number · ")));
    await ao("save", file);
    expect(pieces(readFileSync(slidePath(file, 2), "utf8"))).not.toContain("slide number");
    edited(file, (ls) => ls.toSpliced(2, 0, "slide number"));
    const added = await ao("save", file);
    expect(added.exit).toBe(0);
    expect(pieces(await reread(file, 2))).toContain("slide number");
  });
});
