// References typed as words, "clause 7", "rules 1 to 10", whose numbers a save moved: the clause that was 7 is 8 now,
// or is gone, and the words still say 7. Certain where one numbered place alone had that number before; a reference to
// another document, "section 21 of the Housing Act", is none of the file's.
import type { Place } from "./places.ts";

const PARTS =
  "sections?|sect\\.|chapters?|parts?|abschnitte?n?|kapiteln?|abschn\\.|chapitres?|secci(?:ón|ones)|apartados?|capítulos?|se(?:c)?ç(?:ão|ões)|sezion[ei]|capitol[oi]|hoofdstuk(?:ken)?|paragra(?:af|fen)|avsnitt(?:et)?|afsnit|kapit(?:tel|let|ler)|rozdzia(?:ł|łu|le|ły)";
const ITEMS =
  "(?:sub-?)?clauses?|cl\\.|paragraphs?|paras?\\.?|articles?|art\\.|steps?|items?|points?|rules?|questions?|conditions?|terms?|§§?|ziffern?|ziff\\.|klauseln?|punkte?n?|schritte?n?|regeln?|artikeln?|nummern?|étapes?|paragraphes?|règles?|cláusulas?|artículos?|pasos?|puntos?|reglas?|artigos?|passos?|etapas?|pontos?|regras?|clausol[ae]|articol[oi]|pass[oi]|punt[oi]|regol[ae]|artikel(?:en|s)?|stap(?:pen)?|regels?|punkt(?:en|er|et|u|y|ów)?|steg(?:en)?|regler|trinn?|kroku?|kroki|zasad[ay]?|paragraf(?:u|y)?";
const SLIDES = "slides?|folien?|diapositiv(?:es?|as?)|lysbilder?|slajd(?:y|u|zie)?";
const NUMBER = "\\d+(?:\\.\\d+)*(?!\\p{N}|[.,]\\p{N})";
const JOINED =
  " ?[–—-] ?|, |,? (?:and|or|to|through|und|oder|bis|et|ou|à|y|o|a|al|e|en|of|tot|och|eller|til|till|og|i|lub|do) |&";
const REFERENCE = new RegExp(
  `(?<!\\p{L})(?:(?<part>${PARTS})|(?<item>${ITEMS})|(?<slide>${SLIDES}))[ \\u00a0](?<numbers>${NUMBER}(?:(?:${JOINED})${NUMBER})*)(?!\\p{L}|%|[ \\u00a0](?:%|percent|Prozent))`,
  "giu",
);
/** What a reference to another document goes on with. */
const ELSEWHERE =
  /^(?:\([^)]*\))?,? (?:of|to|in|under|from|des|der|du|de|del|della|van|av|af|z)(?: (?:the|la|le|el|los|las|il|het|de))? \p{Lu}|^ [A-ZÄÖÜ]{2,}/u;

interface Reference {
  readonly text: string;
  readonly at: number;
  readonly of: "part" | "item" | "slide";
  readonly numbers: readonly string[];
}

const numbersIn = (s: string): string[] => s.match(/\d+(?:\.\d+)*/gu) ?? [];

function referencesIn(text: string): Reference[] {
  return [...text.matchAll(REFERENCE)].flatMap((m): Reference[] =>
    ELSEWHERE.test(text.slice(m.index + m[0].length))
      ? []
      : [
          {
            text: m[0],
            at: m.index,
            of: m.groups?.["slide"] !== undefined ? "slide" : m.groups?.["part"] !== undefined ? "part" : "item",
            numbers: numbersIn(m.groups?.["numbers"] ?? ""),
          },
        ],
  );
}

const slideOf = (p: Place): string | null => (p.slide === undefined ? null : String(p.slide));
/** A place's number: the one Word counts, or one typed before a heading's or a paragraph's words. */
const numberOf = (p: Place): string | null =>
  p.kind === "row" || p.kind === "running" || p.kind === "unseen"
    ? null
    : (p.mark ?? /^(\d+(?:\.\d+)*)(?:[.)]\s|(?<=\.\d+)\s|\s(?=\p{Lu}))/u.exec(p.text)?.[1] ?? null);

/** The one place that stands under the number; a heading where a list has the same number, and for a section always. */
function targetOf(number: string, of: Reference["of"], places: readonly Place[]): Place | null {
  if (of === "slide") return places.find((p) => slideOf(p) === number) ?? null;
  const all = places.filter((p) => numberOf(p) === number);
  const heads = all.filter((p) => p.kind === "head");
  const [one, ...more] = of === "part" || heads.length > 0 ? heads : all;
  return one === undefined || more.length > 0 ? null : one;
}

export interface Astray {
  readonly place: Place;
  readonly at: number;
  /** The reference as it stands. */
  readonly text: string;
  /** With the numbers of now; null where what it names is gone. */
  readonly now: string | null;
  /** The first words of what it named. */
  readonly named: string;
}

/**
 * Each typed reference whose number named another place before the save, `before` and `after` the file's places; none of
 * a place in `known`.
 */
export function astrayIn(
  before: readonly Place[],
  after: readonly Place[],
  known: ReadonlySet<string> = new Set(),
): Astray[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const by = [numberOf, slideOf];
  const moved = before.some((p) => by.some((n) => n(p) !== null && n(now.get(p.id) ?? p) !== n(p)));
  const gone = before.some((p) => by.some((n) => n(p) !== null) && !now.has(p.id));
  if (!moved && !gone) return [];
  const had = new Map(before.map((p) => [p.id, p]));
  return after.flatMap((p): Astray[] => {
    const was = had.get(p.id);
    if (was === undefined || known.has(p.id)) return [];
    const [olds, refs] = [referencesIn(was.text), referencesIn(p.text)];
    // A reference the save wrote anew is the writer's; the same words in the same order are as they were.
    if (olds.map((r) => r.text).join("|") !== refs.map((r) => r.text).join("|")) return [];
    return refs.flatMap((r): Astray[] => {
      const targets = r.numbers.map((n) => ({ n, target: targetOf(n, r.of, before) }));
      const lost = targets.find((t) => t.target !== null && !now.has(t.target.id))?.target;
      if (lost !== undefined && lost !== null)
        return [{ place: p, at: r.at, text: r.text, now: null, named: lost.text }];
      const next = new Map(
        targets.flatMap(({ n, target }) => {
          const to = target === null ? undefined : now.get(target.id);
          const number = to === undefined ? null : r.of === "slide" ? slideOf(to) : numberOf(to);
          return number === null || number === n ? [] : [[n, number] as const];
        }),
      );
      if (next.size === 0) return [];
      const named = targets.find((t) => next.has(t.n))?.target?.text ?? "";
      const write = r.text.replace(/\d+(?:\.\d+)*/gu, (n) => next.get(n) ?? n);
      return [{ place: p, at: r.at, text: r.text, now: write, named }];
    });
  });
}
