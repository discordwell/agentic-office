// A made-up society's pond rules and three reviewers' copies of them, for the tests of ao bring where reviewers
// change the same words: the markup a copy holds, and what a merged file holds read back (its tracked changes, its
// comments, a body line), and the folder's ↳ lines turned as an agent turns them.
import { bodyLines, editBody } from "./files.ts";
import { mainXml, wordFile } from "./word.ts";

export const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
export const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
export const del = (id: number, who: string, t: string): string =>
  `<w:del w:id="${id}" ${who}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`;
export const ins = (id: number, who: string, t: string): string =>
  `<w:ins w:id="${id}" ${who}><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:ins>`;

export const WENNA = 'w:author="Wenna Polglaze" w:date="2026-12-01T09:00:00Z"';
export const CASPIAN = 'w:author="Caspian Threlfall" w:date="2026-12-02T10:30:00Z"';
export const ELOWEN = 'w:author="Elowen Carnsew" w:date="2026-12-03T14:15:00Z"';

const LINES = {
  pond: "The pond holds about 4,000 litres of water.",
  bench: "The bench by the gate was carved from one oak. It may have been a gift.",
  fish: "Members feed the fish twice a week in summer.",
  sluice: "The sluice is opened only by the warden.",
  shed: "Volunteers meet at the shed on the last Saturday.",
};
export type At = Partial<Record<keyof typeof LINES, string>>;

/** The rules as `name`, each paragraph as `at` gives it, else as the file has it. */
export const pondRules = (name: string, at: At = {}): string =>
  wordFile(
    name,
    (Object.keys(LINES) as (keyof typeof LINES)[]).map((k) => at[k] ?? p(r(LINES[k]))).join(""),
  );

/** Wenna: "4,000" to "4,500"; "wedding " typed in the bench's second sentence; " only" deleted. */
export const wenna = (): string =>
  pondRules("Pond rules (Wenna).docx", {
    pond: p(
      r("The pond holds about "),
      del(11, WENNA, "4,000"),
      ins(12, WENNA, "4,500"),
      r(" litres of water."),
    ),
    bench: p(
      r("The bench by the gate was carved from one oak. It may have been a "),
      ins(13, WENNA, "wedding "),
      r("gift."),
    ),
    sluice: p(r("The sluice is opened"), del(14, WENNA, " only"), r(" by the warden.")),
  });

/** Caspian: "about 4,000" to "nearly 5,000"; the bench's second sentence deleted; "twice" to "three times". */
export const caspian = (): string =>
  pondRules("Pond rules (Caspian).docx", {
    pond: p(
      r("The pond holds "),
      del(21, CASPIAN, "about 4,000"),
      ins(22, CASPIAN, "nearly 5,000"),
      r(" litres of water."),
    ),
    bench: p(
      r("The bench by the gate was carved from one oak."),
      del(23, CASPIAN, " It may have been a gift."),
    ),
    fish: p(
      r("Members feed the fish "),
      del(24, CASPIAN, "twice"),
      ins(25, CASPIAN, "three times"),
      r(" a week in summer."),
    ),
  });

/** Elowen: "twice" deleted, the words Caspian replaces. */
export const elowen = (): string =>
  pondRules("Pond rules (Elowen).docx", {
    fish: p(r("Members feed the fish "), del(31, ELOWEN, "twice"), r(" a week in summer.")),
  });

/** Each w:ins and w:del element: its author, date and words, and the element it sits in when another's. */
export const marks = (xml: string): string[] =>
  [...xml.matchAll(/<w:(ins|del) w:id="\d+" w:author="([^"]+)" w:date="([^"]+)">/gu)].map((m) => {
    const at = m.index;
    const inner = xml.slice(at, xml.indexOf(`</w:${m[1]}>`, at));
    const words = [...inner.matchAll(/<w:(?:t|delText)[^>]*>([^<]*)</gu)].map((t) => t[1]).join("");
    const within = /<w:(ins|del) w:id="\d+" w:author="([^"]+)"[^>]*>$/u.exec(xml.slice(0, at));
    return `${m[1]} ${m[2]} ${m[3]} "${words}"${within === null ? "" : ` in ${within[1]} ${within[2]}`}`;
  });

/** The main part's markup from the paragraph that starts with `from` to the words `to`. */
export const between = (file: string, from: string, to: string): string => {
  const xml = mainXml(file);
  return xml.slice(xml.indexOf(from), xml.indexOf(to, xml.indexOf(from)));
};

/** The file's comments: author, date and words. */
export const comments = (file: string): string[] =>
  [
    ...mainXml(file, "/word/comments.xml").matchAll(
      /<w:comment [^>]*?w:author="([^"]+)" w:date="([^"]+)"[^>]*>([\s\S]*?)<\/w:comment>/gu,
    ),
  ].map(
    (c) =>
      `${c[1]} ${c[2]}: ${[...(c[3] ?? "").matchAll(/<w:t[^>]*>([^<]*)</gu)].map((t) => t[1]).join("")}`,
  );

/** The file's comments: author and words, without the date, which for a comment a save writes is the save's. */
export const undated = (file: string): string[] =>
  comments(file).map((c) => c.replace(/^(.+?) \d{4}-\d\d-\d\dT[\d:]+Z: /u, "$1: "));

/** The body line that holds these words. */
export const lineOf = (file: string, words: string): string =>
  bodyLines(file).find((l) => !/^\s*↳/u.test(l) && l.includes(words)) ?? "";

/** The folder's ↳ lines that `pick` takes turned from `from` to `to`, as an agent's editor leaves them. */
export const turn = (file: string, pick: (l: string) => boolean, from: string, to: string): void =>
  editBody(file, (ls) => ls.map((l) => (pick(l) ? l.replace(`↳ ${from} `, `↳ ${to} `) : l)));
