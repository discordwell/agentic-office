// The slides of a deck stand in the order of their files' names after a save, copies and new ones too, and a section
// stays in one piece.
import {
  copyFileSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { newDeck } from "./testing/new-deck.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("files renamed, copied, added and deleted", () => {
  const TITLES = ["Kiln", "Raku", "Slip", "Trug", "Quern"];

  const DECK = smallDeck(
    "Kiln rota",
    TITLES.map((t) => ({ layout: "Title Only", pieces: [titleOf(t)] })),
  );

  /** A number from 0 to below n, the next of its seed's. */
  function drawn(seed: number): (n: number) => number {
    let x = (seed + 1) * 2654435761;
    return (n) => {
      x ^= x << 13;
      x ^= x >>> 17;
      x ^= x << 5;
      return (x >>> 0) % n;
    };
  }

  /** The titles the folder's files say, in the order of their names. */
  const titlesIn = (dir: string): string[] =>
    readdirSync(dir)
      .sort()
      .map((f) => /^(?:\{[a-z0-9]+\} )?title\b.*?: (.+)$/mu.exec(readFileSync(join(dir, f), "utf8"))?.[1] ?? "?");

  /** The saved slides' words, which are their titles', in the deck's order. */
  function titlesOf(file: string): string[] {
    const { deck, xml } = savedDeck(file);
    return deck.slides.map((s) => [...xml(s.part).matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1]).join(""));
  }

  /** One to five changes of the slide files, each with a name no file has, and what each was. */
  function changeFiles(dir: string, seed: number): string[] {
    const pick = drawn(seed);
    const own = readdirSync(dir).sort();
    const name = (): string => {
      const at = `${String(pick(own.length + 2)).padStart(2, "0")}${"abcdefgh"[pick(8)] ?? ""}${"abcdefgh"[pick(8)] ?? ""}.md`;
      return readdirSync(dir).includes(at) ? name() : at;
    };
    return Array.from({ length: 1 + pick(5) }, (_, k) => {
      const [to, of] = [name(), own[pick(own.length)] ?? ""];
      const kind = ["copied", "copied", "new", "renamed", "deleted"][pick(5)] ?? "";
      if (kind === "new" || !readdirSync(dir).includes(of)) {
        writeFileSync(join(dir, to), `# slide · layout "Title Only"\ntitle: New ${k}\n`);
        return `${to} new`;
      }
      if (kind === "copied") {
        const text = readFileSync(join(dir, of), "utf8");
        writeFileSync(join(dir, to), pick(3) === 0 ? text : text.replace(/^(\{[a-z0-9]+\} title\b.*?: ).+$/mu, `$1Copy ${k}`));
      } else if (kind === "renamed") renameSync(join(dir, of), join(dir, to));
      else if (readdirSync(dir).length > 1) rmSync(join(dir, of));
      return `${of} ${kind} ${to}`;
    });
  }

  const CASES = Array.from({ length: Number(process.env["ORDER_CASES"] ?? 16) }, (_, k) => k + Number(process.env["ORDER_FROM"] ?? 0));

  it.each(CASES)("leaves the slides in the order of their files' names, mix %i", async (seed) => {
    const file = written("Kiln rota.pptx", DECK);
    expect((await ao("open", file)).exit).toBe(0);
    const dir = join(`${file}.ao`, "slides");
    const did = changeFiles(dir, seed);
    const asked = titlesIn(dir);
    const saved = await ao("save", file);
    expect({ did, slides: titlesOf(file) }).toEqual({ did, slides: asked });
    expect(saved.text).not.toContain("ot written");
  });
});

describe("a new slide after one that is refused", () => {
  const TITLES = ["Twine", "Winder", "Gust", "Bridle"];

  interface Folder {
    readonly add: (name: string, title: string, layout?: string) => void;
    readonly copy: (name: string, of: number, title: string) => void;
    readonly move: (n: number, name: string) => void;
  }

  /** The exit, receipt and titles in order, read anew, of a save after `change` on a deck of the four titles. */
  async function saved(change: (folder: Folder) => void) {
    const slides = TITLES.map((t) => ({ layout: "Title Only" as const, pieces: [titleOf(t)] }));
    const file = written("kite kit.pptx", smallDeck("Kite kit", slides));
    expect((await ao("open", file)).exit).toBe(0);
    const path = (name: string): string => join(`${file}.ao`, "slides", `${name}.md`);
    change({
      add: (name, title, layout = "Title Only") =>
        writeFileSync(path(name), `# slide · layout "${layout}"\ntitle: ${title}\n`),
      copy: (name, of, title) =>
        writeFileSync(path(name), readFileSync(slidePath(file, of), "utf8").replace(TITLES[of - 1] ?? "", title)),
      move: (n, name) => renameSync(slidePath(file, n), path(name)),
    });
    const { exit, text } = await ao("save", file);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    const dir = join(`${copy}.ao`, "slides");
    const order = readdirSync(dir).toSorted().map((f) => readFileSync(join(dir, f), "utf8"));
    const titles = order.map((t) => /^(?:\{\w+\} )?title\b.*(?:: |\n {2}\{\w+\} )(.+)$/mu.exec(t)?.[1]);
    return { exit, text, titles };
  }

  it("adds a new slide whose neighbour above is refused after the slide above that", async () => {
    const { exit, text, titles } = await saved(({ add }) => {
      add("02a", "Ferrule", "Grommet");
      add("02b", "Swivel");
    });
    expect(text).toMatch(/02a\.md line 1: not written: no layout is named "Grommet"/u);
    expect(titles).toEqual(["Twine", "Winder", "Swivel", "Gust", "Bridle"]);
    expect(exit).toBe(1);
  });
});

describe("a section moved", () => {
  it("moves a section whose slides' files are renamed together to sort between two other sections", async () => {
    const file = written("Sedgemoor.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const dir = join(`${file}.ao`, "slides");
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    for (const f of readdirSync(dir)) rmSync(join(dir, f));
    const slides = [
      ["fens", "fens one", "reed beds"],
      ["fens", "fens two", "open water"],
      ["heath", "heath one", "gorse"],
      ["heath", "heath two", "heather"],
      ["carr", "carr one", "willow"],
      ["carr", "carr two", "sallow"],
    ];
    slides.forEach(([section, title, point], i) =>
      writeFileSync(
        join(dir, `0${i + 1}.md`),
        [`# slide · layout "${layout}" · section "${section ?? ""}"`, `title: ${title ?? ""}`, "content:", `  • ${point ?? ""}`, ""].join("\n"),
      ),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const order = (): string =>
      (/The slides in order[^\n]*\n([\s\S]*)$/u.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[1] ?? "")
        .split("\n")
        .flatMap((l) => {
          const section = /^## section "([^"]+)"/u.exec(l)?.[1];
          const title = / · ([a-z]+ (?:one|two))\b/u.exec(l)?.[1];
          return section !== undefined ? [`[${section}]`] : title !== undefined ? [title] : [];
        })
        .join(", ");
    expect(order()).toBe("[fens], fens one, fens two, [heath], heath one, heath two, [carr], carr one, carr two");
    // The last section's two files renamed to sort after slide 2, before the second section.
    for (const [from, to] of [["05-", "02a-"], ["06-", "02b-"]] as const) {
      const f = readdirSync(dir).find((x) => x.startsWith(from)) ?? "";
      renameSync(join(dir, f), join(dir, `${to}${f.slice(from.length)}`));
    }
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/Not written/u);
    expect(s.text).toMatch(/^- slides\/02b-\S+ line 1: slide \{[a-z0-9]+\} moved after \{[a-z0-9]+\}$/mu);
    expect(order()).toBe("[fens], fens one, fens two, [carr], carr one, carr two, [heath], heath one, heath two");
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a slide put among another section's", () => {
  const BEFORE = "[furze], furze one, furze two, [scrub], scrub one, scrub two, [sallow], sallow one, sallow two";

  /** A deck of three sections of two slides each, its folder's slides directory, and its order as deck.md lists it. */
  async function sections(): Promise<{ file: string; dir: string; order: () => string }> {
    const file = written("Brakeholt.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const dir = join(`${file}.ao`, "slides");
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    for (const f of readdirSync(dir)) rmSync(join(dir, f));
    ["furze", "scrub", "sallow"].forEach((section, k) =>
      ["one", "two"].forEach((n, j) =>
        writeFileSync(
          join(dir, `0${2 * k + j + 1}.md`),
          [`# slide · layout "${layout}" · section "${section}"`, `title: ${section} ${n}`, "content:", `  • ${section} ${n} notes`, ""].join("\n"),
        ),
      ),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const order = (): string =>
      (/The slides in order[^\n]*\n([\s\S]*)$/u.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[1] ?? "")
        .split("\n")
        .flatMap((l) => {
          const section = /^## section "([^"]+)"/u.exec(l)?.[1];
          const title = / · ([a-z]+ (?:one|two))\b/u.exec(l)?.[1];
          return section !== undefined ? [`[${section}]`] : title !== undefined ? [title] : [];
        })
        .join(", ");
    expect(order()).toBe(BEFORE);
    return { file, dir, order };
  }

  it("moves no slide whose files are renamed to sort inside another section and keep their own", async () => {
    const { file, dir, order } = await sections();
    // The last section's two files renamed to sort between the first section's two slides.
    for (const [from, to] of [["05-", "01a-"], ["06-", "01b-"]] as const) {
      const f = readdirSync(dir).find((x) => x.startsWith(from)) ?? "";
      renameSync(join(dir, f), join(dir, `${to}${f.slice(from.length)}`));
    }
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).not.toMatch(/moved after|starts at/u);
    expect(s.text).toMatch(
      /^- slides\/01a-\S+ line 1: not written: section "furze" would stand in two places, slides \{[a-z0-9]+\}, \{[a-z0-9]+\} of section "sallow" between its slides \{[a-z0-9]+\} and \{[a-z0-9]+\}, and a deck holds a section's slides together, so this save moves no slide and sets no section: write `section "furze"` on the head line of each slide between, or rename files so that the slides of "furze" sort together$/mu,
    );
    // The renamed files are back under their own names, which the receipt lists.
    expect(s.text).toMatch(/^The slides' files now:(?:\n {2}slides\/0[1-6]-[a-z0-9]+\.md){6}$/mu);
    expect(order()).toBe(BEFORE);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("refuses a new slide once whose head names a section another's slides stand between, and writes the other slides", async () => {
    const { file, dir, order } = await sections();
    const typed = (n: number): string => `# slide · layout "Title Only" · section "furze"\ntitle: furze ${n}\n`;
    writeFileSync(join(dir, "03y.md"), typed(3));
    writeFileSync(join(dir, "03z.md"), typed(4));
    const other = join(dir, readdirSync(dir).find((x) => x.startsWith("05-")) ?? "");
    writeFileSync(other, readFileSync(other, "utf8").replace("sallow one notes", "sallow one cut"));
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(/^Saved Brakeholt\.pptx: 1 change written, 2 not\.$/mu);
    expect(s.text).toMatch(/^- slides\/03y\.md line 1: not written: section "furze" would stand in two places, slide \{[a-z0-9]+\} of section "scrub" between its slides \{[a-z0-9]+\} and the new slide slides\/03y\.md, .*write `section "furze"`/mu);
    expect(s.text).toMatch(/^- slides\/03z\.md line 1: not written: section "furze" would stand in two places, and what slides\/03y\.md line 1 is told goes for this slide too$/mu);
    expect(s.text).not.toMatch(/read back/u);
    expect(order()).toBe(BEFORE);
    expect(readFileSync(other, "utf8")).toMatch(/ sallow one cut$/mu);
    // Both files stay as typed; in the section they stand in, they are made.
    for (const [k, name] of [[3, "03y.md"], [4, "03z.md"]] as const) {
      expect(readFileSync(join(dir, name), "utf8")).toBe(typed(k));
      writeFileSync(join(dir, name), typed(k).replace('"furze"', '"scrub"'));
    }
    const again = await ao("save", file);
    expect(again.exit, again.text).toBe(0);
    expect(order()).toBe("[furze], furze one, furze two, [scrub], scrub one, scrub two, [sallow], sallow one, sallow two");
  });

  it("writes a words change on a deck whose file already holds a section in two places", async () => {
    const { file, dir, order } = await sections();
    await ao("close", file);
    // The third section given the first's name, as PowerPoint lets a person name two sections alike.
    writeFileSync(
      file,
      partsRewritten(
        readFileSync(file),
        (d) => [d.part],
        (xml) => xml.replace('<p14:section name="sallow"', '<p14:section name="furze"'),
      ),
    );
    await ao("open", file);
    expect(order()).toBe("[furze], furze one, furze two, [scrub], scrub one, scrub two, [furze], sallow one, sallow two");
    const f = join(dir, readdirSync(dir).find((x) => x.startsWith("03-")) ?? "");
    writeFileSync(f, readFileSync(f, "utf8").replace("scrub one notes", "scrub one cleared"));
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/two places/u);
    expect(s.exit).toBe(0);
    expect(readFileSync(f, "utf8")).toMatch(/ scrub one cleared$/mu);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a section renamed in deck.md's list", () => {
  const slide = (title: string, section: string): string =>
    `# slide · layout "Title Only" · section "${section}"\ntitle: ${title}`;

  /** A deck of two sections, "Peat" of two slides and "Marl" of one, after its cover. */
  async function sectioned(): Promise<string> {
    const { file, saved } = await newDeck(slide("Depth", "Peat"), slide("Width", "Peat"), slide("Weight", "Marl"));
    expect(saved).not.toContain("Not written");
    return file;
  }

  function rewrite(file: string, name: string, from: string, to: string): void {
    const path = join(`${file}.ao`, name);
    const text = readFileSync(path, "utf8");
    expect(text).toContain(`section "${from}"`);
    writeFileSync(path, text.replace(`section "${from}"`, `section "${to}"`));
  }

  const slides = (file: string): string[] =>
    readdirSync(join(`${file}.ao`, "slides"))
      .sort()
      .map((x) => join("slides", x));

  /** The section on each slide's head line, then the sections deck.md lists. */
  function sections(file: string): string {
    const named = (name: string): string[] =>
      [...readFileSync(join(`${file}.ao`, name), "utf8").matchAll(/^#.* section "([^"]*)"/gmu)].map((m) => m[1] ?? "");
    return `${slides(file).flatMap(named).join(" ")} | ${named("deck.md").join(" ")}`;
  }

  it("holds a section's new name in deck.md's list where its slides' heads take it too", async () => {
    const file = await sectioned();
    rewrite(file, "deck.md", "Peat", "Loam");
    for (const s of slides(file).slice(1, 3)) rewrite(file, s, "Peat", "Loam");
    const s = await ao("save", file);
    expect(s.text).toContain('section "Peat" renamed "Loam"');
    expect(s.text).not.toContain("Not written");
    expect(s.exit).toBe(0);
    expect(sections(file)).toMatch(/Loam Loam Marl \| .*Loam Marl$/u);
  });

  it("refuses a name no head takes, and another section's, and puts the line back", async () => {
    const file = await sectioned();
    const refused = /- deck\.md line \d+: not written: deck\.md's slide list is read only: it is back as /u;
    rewrite(file, "deck.md", "Peat", "Marl");
    const same = await ao("save", file);
    expect(same.exit).toBe(1);
    expect(same.text).toMatch(refused);
    rewrite(file, "deck.md", "Peat", "Loam");
    for (const s of slides(file).slice(1, 3)) rewrite(file, s, "Peat", "Silt");
    const other = await ao("save", file);
    expect(other.text).toContain('section "Peat" renamed "Silt"');
    expect(other.text).toMatch(refused);
    expect(sections(file)).toMatch(/Silt Silt Marl \| .*Silt Marl$/u);
  });
});

describe("a slide copied into another section", () => {
  /** A deck of three sections of two slides each, its slides' folder, and its order as deck.md lists it. */
  async function sections(): Promise<{ file: string; dir: string; order: () => string }> {
    const file = written("Fernley.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const dir = join(`${file}.ao`, "slides");
    for (const f of readdirSync(dir)) rmSync(join(dir, f));
    ["moss", "reed", "sedge"].forEach((section, k) =>
      ["one", "two"].forEach((n, j) =>
        writeFileSync(join(dir, `0${2 * k + j + 1}.md`), `# slide · layout "Title Only" · section "${section}"\ntitle: ${section} ${n}\n`),
      ),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const order = (): string =>
      (/The slides in order[^\n]*\n([\s\S]*)$/u.exec(readFileSync(join(`${file}.ao`, "deck.md"), "utf8"))?.[1] ?? "")
        .split("\n")
        .flatMap((l) => {
          const section = /^## section "([^"]+)"/u.exec(l)?.[1];
          const title = / · ([a-z]+ (?:one|two))\b/u.exec(l)?.[1];
          return section !== undefined ? [`[${section}]`] : title !== undefined ? [title] : [];
        })
        .join(", ");
    expect(order()).toBe("[moss], moss one, moss two, [reed], reed one, reed two, [sedge], sedge one, sedge two");
    return { file, dir, order };
  }

  const READ = "Read otherwise than typed:";

  it.each([
    ["with another of its section's", [[1, "03y.md"], [2, "03z.md"]], "[moss], moss one, moss two, [reed], reed one, moss one, moss two, reed two, [sedge], sedge one, sedge two", "reed"],
  ] as const)("is in the section it stands in, copied to stand %s", async (_, copies, is, section) => {
    const { file, dir, order } = await sections();
    for (const [n, to] of copies) copyFileSync(slidePath(file, n), join(dir, to));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(order()).toBe(is);
    const said = s.text.slice(s.text.indexOf(READ)).split("\n").slice(1, 1 + copies.length);
    expect(said).toEqual(
      copies.map(([, to]) => `- slides/${to} line 1: the copy stands with the slides of section "${section}" and is in that section, not in "moss" as the slide it copies`),
    );
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is written with the words changed on it and the other slides' changes of the same save", async () => {
    const { file, dir, order } = await sections();
    copyFileSync(slidePath(file, 1), join(dir, "03z.md"));
    for (const [path, from, to] of [[join(dir, "03z.md"), "moss one", "moss two"], [slidePath(file, 5), "sedge one", "sedge two"]] as const)
      writeFileSync(path, readFileSync(path, "utf8").replace(from, to));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(order()).toBe("[moss], moss one, moss two, [reed], reed one, moss two, reed two, [sedge], sedge two, sedge two");
  });
});
