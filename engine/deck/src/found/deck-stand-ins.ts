// Words typed on a slide to hold the place of others, and left: a program's own prompt, "Click to add title", which a
// script writes as text, "Your title here", and a prompt in a table's cell, "Enter minimum", beside cells filled in.
// Without an old deck to know its way by, "[Name]", "XX kr" and filler Latin too, which the words of a change are
// looked through for elsewhere (ao/stale/stand-ins.ts). A deck with many of them is a form for a person to fill in.
import { bodyWords, every, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { MOST_LEFT, leftIn } from "@agentic-office/service/ao";
import { plainText } from "@agentic-office/service/core/pieces";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "@agentic-office/service/ao/found";
import { quoted, slidesOf, type Spot } from "@agentic-office/service/ao/found";

/** What programs ask for on an empty slide, by the word it starts with, what is to be added there, and that it is. */
const CLICK = /^(?:(?:double[- ]?)?click|klikk|klicka|klik|klicken|cliquez|haga clic|haz clic|fare clic|fai clic|clique|kliknij)(?!\p{L})/iu;
const THING =
  /(?<!\p{L})(?:sub-?titles?|titles?|texts?|pictures?|under(?:titt|tit)e[ln]|titt?el(?:en|stil)?|titel(?:format|n)?|tekst(?:en)?|bilde|bild|underrubrik|rubrik(?:en|format)?|titre|sous-titre|texte|t[íi]tulo|subt[íi]tulo|texto|imagen|imagem|titolo|sottotitolo|testo|immagine|ondertitel|afbeelding|tytuł|podtytuł)(?!\p{L})/iu;
const TO_ADD =
  /(?<!\p{L})(?:add|edit|insert|legge til|redigere|sette inn|lägga till|redigera|ändra|infoga|tilføje|indsætte|ajouter|modifier|insérer|agregar|modificar|insertar|aggiungere|modificare|inserire|toe te voegen|bewerken|adicionar|editar|inserir|dodać|edytować)(?!\p{L})/iu;
const DONE_BY = /^\p{L}+ (?:durch Klicken )?(?:hinzufügen|bearbeiten)$/u;
/** The words of a prompt at most. */
const PROMPT = 9;
/** "Your title here", "Insert picture here", "Skriv tekst her". */
const HERE =
  /^(?:(?:add|insert|enter|type|write|put|place|skriv(?: inn)?|sett inn|legg inn)\s+)?(?:(?:your|a|an|the|din|ditt)\s+)?(?:(?:main|body|sub-?)\s?)?(?:title|text|subtitle|heading|headline|caption|content|description|image|picture|photo|logo|name|date|tittel|undertittel|tekst|bilde|navn|dato)\s+(?:goes\s+|go\s+)?(?:here|her)$/iu;

/** A cell's prompt: "Enter minimum", "Skriv inn beløp". */
const CELL = /^(?:enter|insert|type|fill in|skriv inn|sett inn|fyll inn)\s+(?:(?:the|a|an|your)\s+)?(\p{L}+(?:\s+\p{L}+){0,2})$/iu;

/** What a cell tells its reader to do, beside which "Enter your name" is a step as well. */
const STEP = /^(?:choose|pick|select|click|tick|check|sign|leave|give|attach|upload|add|write|velg|klikk|kryss av|skriv)(?!\p{L})/iu;

/** Prompts of the old deck filled in from which one left is an oversight. */
const FILLED = 2;

interface Left extends Spot {
  readonly words: string;
}

const isPrompt = (text: string): boolean => {
  const t = text.replace(/[.…!]+$/u, "").trim();
  return t.split(/\s+/u).length <= PROMPT && (HERE.test(t) || (THING.test(t) && (DONE_BY.test(t) || (CLICK.test(t) && TO_ADD.test(t)))));
};

/** Whether a cell asks for a value and is no step to take: its head or its row reads as what it asks for, or the others of its column are figures. */
function asksThere(words: string, head: string, label: string, others: readonly string[]): boolean {
  const asked = (CELL.exec(words)?.[1] ?? "").toLowerCase();
  const filled = others.filter((w) => w !== "" && !CELL.test(w) && !STEP.test(w));
  return asked !== "" && filled.length > 0 && (filled.every((w) => /\d/u.test(w)) || [head, label].some((w) => w.toLowerCase().includes(asked)));
}

/** The cells that ask for what is to stand in them, where another cell of their column is filled in. */
function askedIn(p: PieceModel): string[] {
  const [head = [], ...rows] = p.table?.rows.map((r) => r.cells.map((c) => bodyWords(c.text))) ?? [];
  return rows.flatMap((cells) => cells.filter((words, c) => asksThere(words, head[c] ?? "", c === 0 ? "" : (cells[0] ?? ""), rows.map((row) => row[c] ?? ""))));
}

const linesOf = (p: PieceModel): string[] => (p.text?.paragraphs ?? []).map((x) => plainText(x).trim()).filter((t) => t !== "");

function leftOn(s: SlideModel, slide: number, alone: boolean): Left[] {
  const cells = (p: PieceModel): string[] => p.table?.rows.flatMap((r) => r.cells.map((c) => bodyWords(c.text))) ?? [];
  return every(s.pieces)
    .filter((p) => !p.hidden)
    .flatMap((p) => [...[...linesOf(p), ...cells(p)].flatMap((t) => (isPrompt(t) ? [t] : alone ? leftIn(t) : [])), ...askedIn(p)])
    .map((words) => ({ slide, key: "stand-ins typed", words }));
}

const leftBy = ({ deck }: DeckRead, alone: boolean): Left[] => deck.slides.flatMap((s, i) => (s.hidden ? [] : leftOn(s, i + 1, alone)));

/** Those the change wrote or left: where the old deck had some, all that stand once at least as many were filled in. */
function anewIn({ was, now }: DeckLook, left: readonly Left[]): readonly Left[] {
  if (was === null || left.length === 0) return left;
  const old = leftBy(was, false);
  const filled = now.deck.slides.length < was.deck.slides.length ? 0 : old.length - left.length;
  return filled >= Math.max(FILLED, left.length) ? left : left.filter((x) => !old.some((o) => o.words === x.words));
}

export function standIns(look: DeckLook): Finding[] {
  const all = look.toFill ? [] : leftBy(look.now, look.was === null);
  const left = all.length > MOST_LEFT ? [] : anewIn(look, all);
  const [first] = left;
  if (first === undefined) return [];
  const words = [...new Set(left.map((x) => quoted(x.words)))];
  return [
    {
      ...{ key: first.key, at: slidesOf(left), rank: 2 },
      seen: `${some(words)} still ${words.length === 1 ? "stands" : "stand"} there for the real words`,
      fix: "Write those that the request or the file gives, make none up, leave the rest as they stand, and name them in your reply",
    },
  ];
}
