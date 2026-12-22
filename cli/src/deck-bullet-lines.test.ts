// A bullet's line is its paragraph: moved, deleted or set deeper it takes no other line with it, and with its bullet
// gone it draws none.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("moved, deleted or set deeper", () => {
  /** A bullet as "Kiln", or as "- Kiln" and "-- Kiln" one and two levels deeper. */
  type Line = string;

  const depth = (l: Line): number => /^-*/u.exec(l)?.[0].length ?? 0;

  const words = (l: Line): string => l.replace(/^-+ /u, "");

  /** A deck of one slide, a title over a content placeholder of `lines`. */
  const deck = (lines: readonly Line[]): Uint8Array =>
    smallDeck("Kiln rota", [
      {
        layout: "Title and Content",
        pieces: [
          titleOf("Kiln rota"),
          {
            kind: "shape",
            name: "Content 2",
            ph: { type: "body", idx: 1 },
            body: { paras: lines.map((l) => ({ level: depth(l) + 1, runs: [{ text: words(l) }] })) },
          },
        ],
      },
    ]);

  const BULLET = /^( +)(?:\{[a-z0-9]+\} )?(?:[•◦▪] )?(.+)$/u;

  /** The slide's bullets as its XML holds them. */
  function saved(file: string): Line[] {
    const body = /<p:ph[^>]*idx="1"\/>.*?<\/p:sp>/su.exec(deckPart(file, "/ppt/slides/slide1.xml"))?.[0] ?? "";
    return [...body.matchAll(/<a:p>(.*?)<\/a:p>/gsu)].map((m) => {
      const level = Number(/<a:pPr[^>]* lvl="(\d)"/u.exec(m[1] ?? "")?.[1] ?? 0);
      const text = [...(m[1] ?? "").matchAll(/<a:t>([^<]*)</gu)].map((t) => t[1]).join("");
      return level === 0 ? text : `${"-".repeat(level)} ${text}`;
    });
  }

  /** The deck of `lines` saved with its bullets' lines, whole as the file has them, made `to`; and the lines asked. */
  async function linesMade(lines: readonly Line[], to: (own: string[]) => string[]) {
    const file = written("Kiln rota.pptx", deck(lines));
    expect((await ao("open", file)).exit).toBe(0);
    const path = slidePath(file, 1);
    const all = readFileSync(path, "utf8").split("\n");
    const own = all.filter((l) => BULLET.test(l) && !l.includes("⚑"));
    expect(own).toHaveLength(lines.length);
    const at = all.indexOf(own[0] ?? "");
    const made = to(own);
    writeFileSync(path, [...all.slice(0, at), ...made, ...all.slice(at).filter((l) => !own.includes(l))].join("\n"));
    const out = await ao("save", file);
    const asked = made.map((l) => {
      const m = BULLET.exec(l);
      const deep = ((m?.[1]?.length ?? 2) - 2) / 2;
      return deep === 0 ? (m?.[2] ?? "") : `${"-".repeat(deep)} ${m?.[2] ?? ""}`;
    });
    return { file, ...out, asked };
  }

  const SEASON = ["Before the season", "Moorings", "- North quay", "- South quay", "After the season"];

  it.each<[string, (own: string[]) => string[]]>([
    [
      "is deleted and they are set a level higher",
      (own) => own.flatMap((l) => (l.includes("Moorings") ? [] : [l.replace(/^ {4}/u, "  ")])),
    ],
  ])("keeps the deeper lines of the file where the bullet above them %s", async (_, to) => {
    const { file, exit, asked } = await linesMade(SEASON, to);
    expect({ exit, lines: saved(file) }).toEqual({ exit: 0, lines: asked });
  });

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

  const NAMES = ["Kiln", "Raku", "Slip", "Trug", "Quern", "Saggar", "Cone", "Bisque", "Glaze"];

  const CASES = Array.from({ length: Number(process.env["LINE_CASES"] ?? 16) }, (_, k) => k + Number(process.env["LINE_FROM"] ?? 0));

  it.each(CASES)("saves the bullets as the file's lines say, mix %i", async (seed) => {
    const pick = drawn(seed);
    let deep = 0;
    const lines = NAMES.slice(0, 4 + pick(6)).map((n, i) => {
      deep = i === 0 ? 0 : Math.min(deep + 1, pick(3));
      return deep === 0 ? n : `${"-".repeat(deep)} ${n}`;
    });
    const did: string[] = [];
    const { file, exit, text, asked } = await linesMade(lines, (own) => {
      const now = [...own];
      for (let k = 0; k <= pick(4); k++) {
        const [at, to] = [pick(now.length), pick(now.length + 1)];
        const kind = ["moved", "moved", "deleted", "new", "deeper", "higher", "reworded"][pick(7)] ?? "";
        did.push(`${kind} ${at} ${to}`);
        const line = now[at] ?? "";
        if (kind === "moved") now.splice(Math.min(to, now.length - 1), 0, ...now.splice(at, 1));
        else if (kind === "deleted" && now.length > 1) now.splice(at, 1);
        else if (kind === "new") now.splice(to, 0, `${"  ".repeat(1 + pick(3))}• New ${k}`);
        else if (kind === "deeper" && /^ {2,4}\S/u.test(line)) now[at] = `  ${line}`;
        else if (kind === "higher" && line.startsWith("    ")) now[at] = line.slice(2);
        else if (kind === "reworded") now[at] = `${line} pot`;
      }
      return now;
    });
    expect({ lines, did, exit, now: saved(file), said: /ot written/u.test(text) }).toEqual({ lines, did, exit: 0, now: asked, said: false });
  });
});

describe("typed with no bullet", () => {
  const ITEMS = ["A wedge of clay", "An apron", "A flask of tea"];

  /** A new deck with a slide whose body is a lead-in line written with no bullet, then three bulleted lines. */
  async function kiln(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    writeFileSync(
      join(`${file}.ao`, "slides/02.md"),
      [
        `# slide · layout "${layout}"`,
        "title: Kiln morning",
        "content:",
        "  Each potter brings",
        ...ITEMS.map((x) => `  • ${x}`),
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Each paragraph of the saved deck's slides that holds words: its words and its a:pPr as written. */
  function paragraphs(file: string): { words: string; pPr: string }[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) return [];
    return [1, 2, 3].flatMap((n) => {
      const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
      const xml = read?.ok === true ? read.xml.text : "";
      return [...xml.matchAll(/<a:p>(.*?)<\/a:p>/gsu)].map((m) => ({
        words: [...(m[1] ?? "").matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""),
        pPr: /^<a:pPr\b[^>]*\/>|^<a:pPr\b.*?<\/a:pPr>/su.exec(m[1] ?? "")?.[0] ?? "",
      }));
    });
  }

  const drawsNone = (pPr: string): boolean =>
    pPr.includes("<a:buNone/>") && / marL="0"/u.test(pPr) && / indent="0"/u.test(pPr);

  /** Whether the saved deck writes the paragraph of `words` with no bullet, its first line at the box's left. */
  const unbulleted = (file: string, words: string): boolean | undefined => {
    const p = paragraphs(file).find((x) => x.words === words);
    return p === undefined ? undefined : drawsNone(p.pPr);
  };

  /** The list lines of slide 2's file in a copy opened afresh, without their anchors. */
  async function listLines(file: string): Promise<string[]> {
    const text = await reread(file, 2);
    const body = text.split("\n").filter((l) => /^ {2}\{[a-z0-9]+\} /u.test(l));
    return body.slice(1).map((l) => l.replace(/^ {2}\{[a-z0-9]+\} /u, ""));
  }

  it("writes a line added with no bullet to a body that draws them with none", async () => {
    const file = await kiln("Kiln two.pptx");
    const path = slidePath(file, 2);
    writeFileSync(
      path,
      readFileSync(path, "utf8").replace(/^( {2}\{[a-z0-9]+\} • A flask of tea)$/mu, "$1\n  Firing starts at nine"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    expect((await listLines(file)).at(-1)).toBe("Firing starts at nine");
    expect(unbulleted(file, "Firing starts at nine")).toBe(true);
  });

  it("takes the bullet off a line whose `•` is deleted, says so, and keeps it off", async () => {
    const file = await kiln("Kiln three.pptx");
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace("} • An apron", "} An apron"));
    const s = await ao("save", file);
    expect({ exit: s.exit, refused: /Not saved|Not written/u.test(s.text) }).toEqual({ exit: 0, refused: false });
    expect(s.text).toMatch(/^- slides\/02-[a-z0-9]+\.md line \d+: \{[a-z0-9]+\} drawn with no bullet$/mu);
    expect(readFileSync(path, "utf8")).toMatch(/^ {2}\{[a-z0-9]+\} An apron$/mu);
    expect(unbulleted(file, "An apron")).toBe(true);
    expect(await listLines(file)).toEqual(["Each potter brings", "• A wedge of clay", "An apron", "• A flask of tea"]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("says in the receipt that a line added with no bullet among bulleted lines has none", async () => {
    const file = await kiln("Kiln four.pptx");
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace(/^( {2}\{[a-z0-9]+\} • A flask of tea)$/mu, "$1\n  Firing starts at nine"));
    const bare = await ao("save", file);
    expect(bare.text).toMatch(
      /^- slides\/02-[a-z0-9]+\.md line \d+: a line added after \{[a-z0-9]+\}, with no bullet, as written: "Firing starts at nine"$/mu,
    );
    const again = readFileSync(path, "utf8");
    writeFileSync(path, again.replace(/^( {2}\{[a-z0-9]+\} • A flask of tea)$/mu, "$1\n  • A spare sponge"));
    const marked = await ao("save", file);
    expect(marked.text).toMatch(/^- slides\/02-[a-z0-9]+\.md line \d+: a line added after \{[a-z0-9]+\}: "A spare sponge"$/mu);
  });
});
