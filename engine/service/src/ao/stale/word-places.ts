// The places of a Word file, read from its folder's lines: a paragraph, heading, list item or table row by its anchor,
// its look words, marks and objects taken off; a picture's alt text its line shows; and what no line shows, a shape's
// alt text, a chart's words and the properties the folder leaves out (unseen.ts).
import type { OpenDocument } from "@agentic-office/contracts";
import { altOf, captionLead, TOKEN_SOURCE } from "@agentic-office/contracts/marks";
import { isPropertiesLine, readProperties, WORDS } from "../../folder/docx/render/properties.ts";
import { packageParts } from "../../core/index.ts";
import { decodeAttribute } from "../../core/xml/index.ts";
import { wordsOutside, type Held } from "../unseen.ts";
import { raised, type Place, type PlaceKind } from "./places.ts";

const LINE = /^\{([0-9a-z]{6})\}(\+?) ?(.*)$/u;
/** A look's words before a line's or a cell's text, not a link's or a run's words. */
const LOOKS = /^(?:\[(?!\^)[^\]\n]*\](?![({]) ?)+/u;
const RUN = /\[([^\]\n]*)\](?:\{[^}\n]*\}|\([^)\s]*\))/gu;
const OBJECT = new RegExp(`${TOKEN_SOURCE}|\\[\\^e?[0-9N]+\\]:?`, "gu");
const MARKS = /\*+|~~|<\/?(?:u|sup|sub)>/gu;
/** An escaped sign, kept out of the way of the marks' patterns by a character no text has. */
const ESCAPED = /\\([^\s\p{L}\p{N}])/gu;
const FIRST_PRIVATE = 0xe000;

const hidden = (s: string): string =>
  s.replace(ESCAPED, (_, c: string) => String.fromCharCode(FIRST_PRIVATE + c.charCodeAt(0)));
const back = (s: string): string =>
  s.replace(/[\ue000-\ue0ff]/gu, (c) => String.fromCharCode(c.charCodeAt(0) - FIRST_PRIVATE));

/** A line's or a cell's words as a reader sees them; a tab, a line break and a cell's paragraph part them. */
const wordsOf = (raw: string): string =>
  back(
    raised(raw)
      .replace(LOOKS, "")
      .replace(RUN, "$1")
      .replace(OBJECT, " ")
      .replace(MARKS, "")
      .replace(/⟨[^⟩]*⟩ ?/gu, "")
      .replace(/⍽/gu, "\u00a0")
      .replace(/[⇥]/gu, "\t")
      .replace(/ ?[↵¶] ?/gu, "\n"),
  ).trim();

/** A list item's or a heading's marker, and the computed number after it. */
const MARKER = /^(\s*)(#{1,6}|-) (?:⟨([^⟩]*)⟩)?/u;

const kindIn = (path: string): PlaceKind | null =>
  path === "body.md" || path.startsWith("body/")
    ? "line"
    : path === "header-footer.md"
      ? "running"
      : path === "notes.md"
        ? "aside"
        : null;

function lineAt(kind: PlaceKind, id: string, at: string, raw: string, table: string): Place {
  const text = hidden(raw);
  const looks = LOOKS.exec(text)?.[0] ?? "";
  const rest = text.slice(looks.length);
  if (/^\|.*\|\s*$/u.test(rest)) {
    const cells = rest.trim().slice(1, -1).split("|").map((c) => wordsOf(c.trim()));
    return { id, at, text: cells.join(" | "), kind: "row", cells, table };
  }
  const [, depth = "", hash, label] = MARKER.exec(rest) ?? [];
  const mark = label === undefined ? null : (/\d+(?:\.\d+)*|(?<!\p{L})\p{L}(?!\p{L})/u.exec(label)?.[0] ?? null);
  const depths = /^#{1,6}(?= )/u.exec(rest)?.[0].length ?? (/\bTitle\b/u.test(looks) ? 0 : null);
  const level = kind === "line" ? depths : null;
  const lead = kind === "line" ? captionLead(rest) : null;
  return {
    id,
    at,
    text: wordsOf(rest.replace(/^\s*(?:#{1,6}|-) /u, "")),
    ...(level === null ? { kind } : { kind: "head", level }),
    ...(mark === null ? {} : { mark }),
    ...(lead === null ? {} : { caption: { label: lead.label.trim(), number: lead.shown.slice(lead.label.length) } }),
    ...(hash === "-" ? { item: Math.floor(depth.length / 2) } : {}),
  };
}

/** The alt text of each picture a line shows, a place of its own beside the line's words. */
const altPlaces = (line: Place, raw: string): Place[] =>
  (raw.match(OBJECT) ?? []).flatMap((token, k): Place[] => {
    const alt = altOf(token)?.alt ?? "";
    return alt === ""
      ? []
      : [{ id: `${line.id} alt ${k}`, at: `a picture's alt text (${line.at})`, text: alt, kind: "unseen" }];
  });

/** The places the folder's files show, `files` by path; no ↳ line, whose words are a comment's or a change's. */
export function wordPlaces(files: ReadonlyMap<string, string>): Place[] {
  const out: Place[] = [];
  for (const [path, text] of files) {
    const kind = kindIn(path);
    if (kind === null) continue;
    let [table, under] = ["", ""];
    const more = new Map<string, number>();
    text.split("\n").forEach((line, k) => {
      const m = LINE.exec(line);
      if (m === null) return;
      const [, anchor = "", plus, raw = ""] = m;
      if (raw.includes("⟦table")) {
        [table, under] = [anchor, ""];
        return;
      }
      const n = plus === "" ? 0 : (more.get(anchor) ?? 0) + 1;
      more.set(anchor, n);
      const p = lineAt(kind, n === 0 ? anchor : `${anchor}+${n}`, `${path} line ${k + 1}`, raw, table);
      if (p.kind === "row" && under === "") under = p.text;
      out.push(p.kind === "row" ? { ...p, under } : p, ...altPlaces(p, raw));
    });
  }
  return [...out, ...propertyPlaces(files.get("styles.md") ?? "")];
}

/** What the file's properties line may hold besides who made the file. */
const SAYING = ["title", "subject", "keywords", "description", "category"] as const;

function propertyPlaces(styles: string): Place[] {
  const lines = styles.split("\n");
  const k = lines.findIndex(isPropertiesLine);
  const props = k < 0 ? null : readProperties(lines[k] ?? "");
  if (props === null) return [];
  return SAYING.flatMap((name): Place[] => {
    const text = props[name] ?? "";
    return text === ""
      ? []
      : [{ id: `property ${name}`, at: `the file's ${WORDS[name]} (styles.md line ${k + 1})`, text, kind: "unseen" }];
  });
}

/** A property the line may leave out, by its element in docProps/core.xml; who wrote the file last or first stays so. */
const CORE = /<(?:\w+:)?(description|keywords|category)\b[^>/]*>([^<]+)/gu;
/** A property somebody added: its name, and its words. */
const CUSTOM = /<(?:\w+:)?property\b[^>]*\sname="([^"]*)"[^>]*>\s*<(?:\w+:)?(?:lpwstr|lpstr|bstr)>([^<]+)/gu;

function moreProperties(doc: OpenDocument): Held[] {
  const xml = (name: string): string =>
    packageParts(doc).find((p) => p.name === name)?.xml?.text ?? "";
  const said = (part: string, each: RegExp, called: (name: string) => string): Held[] =>
    [...xml(`/${part}`).matchAll(each)].map(([, name = "", text = ""]) => ({
      where: `${called(decodeAttribute(name))} (${part})`,
      text: decodeAttribute(text).trim(),
    }));
  return [
    ...said("docProps/core.xml", CORE, (name) => `the file's ${name}`),
    ...said("docProps/custom.xml", CUSTOM, (name) => `the file's property "${name}"`),
  ];
}

const KINDS: readonly (readonly [RegExp, string])[] = [
  [/alt text/u, "a picture's alt text"],
  [/WordArt/u, "WordArt or a watermark"],
  [/^word\/charts?\//u, "a chart's words"],
  [/^word\/diagrams?\//u, "a diagram's words"],
];

/** The places no line of the folder shows, each a thing a reader or a search meets. */
export function unseenPlaces(doc: OpenDocument): Place[] {
  const drawn = wordsOutside(doc).flatMap(({ where, text }): Held[] => {
    const kind = KINDS.find(([is]) => is.test(where))?.[1];
    const part = where.replace(/^.*\(|\)$|,.*$/gu, "");
    return kind === undefined ? [] : [{ where: `${kind} (${part})`, text }];
  });
  return [...drawn, ...moreProperties(doc)].flatMap(({ where, text }, k): Place[] =>
    text === "" ? [] : [{ id: `unseen ${k}`, at: where, text, kind: "unseen", lineless: true }],
  );
}
