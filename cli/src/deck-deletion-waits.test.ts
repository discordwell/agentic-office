// A save deletes no piece whose words were to stand in a line it does not write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("on its own slide", () => {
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
      edited(file, (ls) => {
        // The box's line and every line under it deleted.
        const box = ls.findIndex((l) => / text box · /u.test(l));
        const end = ls.findIndex((l, i) => i > box && !l.startsWith(" "));
        const rest = ls.filter((_, i) => i < box || i >= end);
        const notes = rest.findIndex((l) => l.startsWith("notes"));
        return [
          ...rest.slice(0, notes),
          // Refused: a slide's words carry no such tag.
          "text box · x 6.90 y 5.00 w 5.80 h 1.40: Fulmar <big>shifts</big>",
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
        return [...rest.slice(0, murre + 1), "  Fulmar shifts", "  Skua on the <kbd>ledge</kbd>", ...rest.slice(murre + 1)];
      });
      const s = await ao("save", file);
      expect(s.text).toMatch(/^- .* text box deleted\. Not written: /mu);
      expect(await reread(file, 2)).toMatch(/^\{[a-z0-9]+\} text box · .*: \*\*Fulmar shifts\*\*$/mu);
      expect(s.exit).toBe(1);
    });
  });
});

describe("on a new slide", () => {
  it("keeps a box whose words are written on a new slide that is not added", async () => {
    const file = written("Fulling.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${content}"`,
        "title: fulling plan",
        "content:",
        "  soak the cloth",
        "text box · x 0.60 y 5.40 w 12.00 h 1.00: tenters up by noon",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const lines = readFileSync(path, "utf8").split("\n");
    const box = lines.findIndex((l) => / text box · /u.test(l));
    const end = lines.findIndex((l, i) => i > box && !l.startsWith("  "));
    writeFileSync(path, [...lines.slice(0, box), ...lines.slice(end)].join("\n"));
    // A new slide holding the box's words, on a layout the deck does not have: it is not added.
    writeFileSync(
      join(`${file}.ao`, "slides/02a.md"),
      ['# slide · layout "Tenter Yard"', "title: drying", "content:", "  tenters up by noon", ""].join("\n"),
    );
    const saved = await ao("save", file);
    expect({
      exit: saved.exit,
      box: /^\{[a-z0-9]+\} text box · [^\n]*tenters up by noon$/mu.test(readFileSync(path, "utf8")),
      held: /text box deleted\. Not written: the line on slides\/02a\.md( line \d+)? that holds its words is not written, so this one stays/u.test(
        saved.text,
      ),
      taken: saved.text.includes("Words and places this save took out of the file"),
    }).toEqual({ exit: 1, box: true, held: true, taken: false });
  });
});

describe("out of a group", () => {
  /** A deck whose slide 2 holds a timeline of three steps, a group; its file's lines. */
  async function timeline(): Promise<{ file: string; lines: string[] }> {
    const file = written("Fulling.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [
        `# slide · layout "${layout}"`,
        "title: fulling plan",
        "pieces · timeline",
        "  - heading: soak",
        "    text: tubs filled",
        "  - heading: beat",
        "    text: mallets ready",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return { file, lines: readFileSync(slidePath(file, 2), "utf8").split("\n") };
  }

  /** The lines with the first step's text box block written after the group at the top level; its anchor. */
  function outdented(lines: readonly string[]): { lines: string[]; member: string } {
    const g = lines.findIndex((l) => / group "/u.test(l));
    const end = lines.findIndex((l, i) => i > g && !l.startsWith("  "));
    const m = lines.findIndex((l, i) => i > g && / text box · .* words /u.test(l));
    const k = lines.findIndex((l, i) => i > m && !l.startsWith("    "));
    const block = lines.slice(m, k).map((l) => l.slice(2));
    const rest = [...lines.slice(0, m), ...lines.slice(k)];
    const at = end - (k - m);
    return {
      lines: [...rest.slice(0, at), ...block, ...rest.slice(at)],
      member: /^\{([a-z0-9]+)\}/u.exec(block[0] ?? "")?.[1] ?? "",
    };
  }

  const said = (text: string): string[] => text.split("\n").filter((l) => l.includes(": not written: "));

  it("names a member written out of its group, and the advice followed saves its words in a new piece", async () => {
    const { file, lines } = await timeline();
    const group = /^\{([a-z0-9]+)\} group "/mu.exec(lines.join("\n"))?.[1] ?? "";
    const { lines: out, member } = outdented(lines);
    writeFileSync(slidePath(file, 2), out.join("\n"));
    const saved = await ao("save", file);
    expect({ exit: saved.exit, said: said(saved.text) }).toEqual({
      exit: 1,
      said: [
        expect.stringContaining(
          `not written: {${member}} is a member of the group {${group}}: a save moves no piece out of its group or into one: write its lines back under the group's line {${group}}, as its other members, or delete them and write a new piece with its words where it goes`,
        ),
      ],
    });
    // Followed: the member's lines deleted, a new text box written with its words.
    const now = readFileSync(slidePath(file, 2), "utf8").split("\n");
    const m = now.findIndex((l) => l.startsWith(`{${member}} `));
    const k = now.findIndex((l, i) => i > m && !l.startsWith("  "));
    writeFileSync(
      slidePath(file, 2),
      [...now.slice(0, m), "text box · x 0.60 y 5.40 w 6.00 h 1.00: soak", "  tubs filled", ...now.slice(k)].join("\n"),
    );
    const again = await ao("save", file);
    const after = readFileSync(slidePath(file, 2), "utf8");
    expect({
      exit: again.exit,
      said: said(again.text),
      member: after.includes(`{${member}}`),
      words: ["soak", "tubs filled", "beat", "mallets ready"].filter((w) => !after.includes(w)),
    }).toEqual({ exit: 0, said: [], member: false, words: [] });
  });

  it("keeps the group whose line is deleted while a member is written out of it, and every word", async () => {
    const { file, lines } = await timeline();
    const { lines: out } = outdented(lines);
    writeFileSync(slidePath(file, 2), out.filter((l) => !/ group "/u.test(l)).join("\n"));
    const saved = await ao("save", file);
    const after = readFileSync(slidePath(file, 2), "utf8");
    expect({
      exit: saved.exit,
      group: / group "/u.test(after),
      words: ["soak", "tubs filled", "beat", "mallets ready"].filter((w) => !after.includes(w)),
    }).toEqual({ exit: 1, group: true, words: [] });
  });
});
