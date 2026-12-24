// The words that name a numbered part of a document before its number, "clause 7", "rules 1 to 10", in the languages ao
// reads, and what a reference to another document goes on with, "section 21 of the Housing Act".

export const PARTS =
  "sections?|sect\\.|chapters?|parts?|abschnitte?n?|kapiteln?|abschn\\.|chapitres?|secci(?:ón|ones)|apartados?|capítulos?|se(?:c)?ç(?:ão|ões)|sezion[ei]|capitol[oi]|hoofdstuk(?:ken)?|paragra(?:af|fen)|avsnitt(?:et)?|afsnit|kapit(?:tel|let|ler)|rozdzia(?:ł|łu|le|ły)";
export const ITEMS =
  "(?:sub-?)?clauses?|cl\\.|paragraphs?|paras?\\.?|articles?|art\\.|steps?|items?|points?|rules?|questions?|conditions?|terms?|§§?|ziffern?|ziff\\.|klauseln?|punkte?n?|schritte?n?|regeln?|artikeln?|nummern?|étapes?|paragraphes?|règles?|cláusulas?|artículos?|pasos?|puntos?|reglas?|artigos?|passos?|etapas?|pontos?|regras?|clausol[ae]|articol[oi]|pass[oi]|punt[oi]|regol[ae]|artikel(?:en|s)?|stap(?:pen)?|regels?|punkt(?:en|er|et|u|y|ów)?|steg(?:en)?|regler|trinn?|kroku?|kroki|zasad[ay]?|paragraf(?:u|y)?";
export const NUMBER = "\\d+(?:\\.\\d+)*(?!\\p{N}|[.,]\\p{N})";
export const JOINED =
  " ?[–—-] ?|, |,? (?:and|or|to|through|und|oder|bis|et|ou|à|y|o|a|al|e|en|of|tot|och|eller|til|till|og|i|lub|do) |&";
/** No unit goes on after the number: "part 5%" is a share. */
export const NO_UNIT = "(?!\\p{L}|%|[ \\u00a0](?:%|percent|Prozent))";
/** What a reference to another document goes on with. */
export const ELSEWHERE: RegExp =
  /^(?:\([^)]*\))?,? (?:of|to|in|under|from|des|der|du|de|del|della|van|av|af|z)(?: (?:the|la|le|el|los|las|il|het|de))? \p{Lu}|^ [A-ZÄÖÜ]{2,}/u;
/** What stands before a reference that may be another document's: "Under the Lease, clause 3", "the Lease's clause 3", a
 *  law's number or its letters, "Directive 2014/24/EU Article 57", "GDPR Article 6". */
const AFTER_ANOTHER: RegExp =
  /(?:\p{Lu}[\p{L}\p{N}]*(?: \d{4})?(?:['’]s|,| \(\p{L}* ?)|\d\/\d+(?:\/\p{Lu}+)?,?|(?<!\p{L})(?!SEE )\p{Lu}{3,}) ?$/u;

/** A name within its sentence, right before a paragraph's sign: "Law of Torts § 28", as a law or a book is cited. */
const NAMED_BEFORE_SIGN = /(?<=[^.!?:;\s]\s+)\p{Lu}[\p{L}'’]*\)? ?$/u;

/** A volume or a number, as a journal's article or a series' paper is cited: "vol. 5, article 13", "41(2), art. 7". */
const IN_VOLUME = /(?:(?<!\p{L})(?:vol(?:ume)?|issue|iss|no|nr|bd|band|jg|tome?|jaargang)\.? ?\d+(?: ?\(\d+\))?|\d+ ?\(\d+\)), ?$/iu;

/** What stands `before` a reference that names another paper, of which the reference is then a part; null for nothing. */
export const anotherBefore = (before: string, reference: string): RegExpExecArray | null =>
  AFTER_ANOTHER.exec(before) ?? IN_VOLUME.exec(before) ?? (reference.startsWith("§") ? NAMED_BEFORE_SIGN.exec(before) : null);

/** The number typed before a heading's or a paragraph's own words, "6.4 Fees". */
export const typedNumber = (text: string): string | null =>
  /^(\d+(?:\.\d+)*)(?:[.)]\s|(?<=\.\d+)\s|\s(?=\p{Lu}))/u.exec(text)?.[1] ?? null;

/** "clause 3 of the old lease" may be another document's: only "of this ..." is surely the one it stands in. */
export const OF_ANOTHER: RegExp =
  /^,? (?:of|des|der|du|de|del|della|van|av|af|z) (?!(?:this|these|dies(?:e[rsmn]?)?|ce|cet|cette|ces|est[aeo]s?|quest[aeio]|deze|dit|denne|dette|detta)(?!\p{L}))/iu;
