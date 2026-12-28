// Values that are written in words: days and months, numbers, sums and shares. Two hands that each change a part of one
// make a day or a sum that neither wrote, as two that each change a digit do. Which words are values depends on the
// language of the line ("due" is two in Italian), so that is guessed first, by the small words in it.

/** What a language calls its numbers, its shares, its money and its spans of time, and by which small words it is known. */
interface Tongue {
  readonly known: string;
  /** Numbers and ordinals, each a word of its own, or a part of one that is written together. */
  readonly numbers: string;
  /** What joins numbers to one, inside a word. */
  readonly joins: string;
  readonly money: string;
  readonly units: string;
  readonly articles: string;
}
const TONGUES: Readonly<Record<string, Tongue>> = {
  en: {
    known: "the of and to in is on for by with at from this that be are it we you not or as shall will",
    numbers:
      "one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen twenty thirty forty fifty sixty seventy eighty ninety hundred hundreds thousand thousands million millions billion billions first second third fourth fifth sixth seventh eighth ninth tenth eleventh twelfth thirteenth fourteenth fifteenth sixteenth seventeenth eighteenth nineteenth twentieth thirtieth fortieth fiftieth sixtieth seventieth eightieth ninetieth hundredth thousandth half halves thirds quarter quarters dozen dozens zero once twice double percent",
    joins: "and",
    money: "pound pounds sterling euro euros dollar dollars cent cents penny pence franc francs crown crowns krone kroner krona kronor yen yuan rupee rupees rouble roubles zloty rand lira peso pesos",
    units: "second seconds minute minutes hour hours day days night nights week weeks fortnight fortnights month months quarter quarters year years",
    articles: "a an",
  },
  de: {
    known: "der die das und ist in den von zu mit für auf im am dem des nicht wird sind bis zum zur wir sie",
    numbers:
      "eins ein zwei zwo drei vier fünf sechs sieben acht neun zehn elf zwölf dreizehn vierzehn fünfzehn sechzehn siebzehn achtzehn neunzehn zwanzig dreißig dreissig vierzig fünfzig sechzig siebzig achtzig neunzig hundert tausend million millionen milliarde milliarden erste ersten erster zweite zweiten zweiter dritte dritten dritter vierte vierten fünfte fünften sechste sechsten siebte siebten achte achten neunte neunten zehnte zehnten elfte elften zwölfte zwölften zwanzigste zwanzigsten zigste zigsten halb halbe halben halber halbes hälfte viertel drittel dutzend null prozent",
    joins: "und",
    money: "pfund euro euros dollar dollars cent cents franken rappen krone kronen yen rubel zloty",
    units: "sekunde sekunden minute minuten stunde stunden tag tage tagen nacht nächte woche wochen monat monate monaten quartal quartale jahr jahre jahren",
    articles: "ein eine einem einen einer eines pro je",
  },
  fr: {
    known: "le la les de des du et est en pour par sur dans au aux une un que qui sont avec à ce cette nous vous",
    numbers:
      "deux trois quatre cinq six sept huit neuf dix onze douze treize quatorze quinze seize vingt vingts trente quarante cinquante soixante cent cents mille million millions milliard milliards premier première deuxième second seconde troisième quatrième cinquième sixième septième huitième neuvième dixième onzième douzième vingtième trentième demi demie moitié quart quarts tiers douzaine douzaines zéro",
    joins: "et",
    money: "livre livres sterling euro euros dollar dollars centime centimes franc francs couronne couronnes yen roubles",
    units: "seconde secondes minute minutes heure heures jour jours nuit nuits semaine semaines mois trimestre trimestres an ans année années",
    articles: "un une par",
  },
  es: {
    known: "el la los las de del y es en para por con al una un que se son no su este esta a",
    numbers:
      "uno dos tres cuatro cinco seis siete ocho nueve diez once doce trece catorce quince dieciséis diecisiete dieciocho diecinueve veinte veintiuno veintiún veintidós veintitrés veinticuatro veinticinco veintiséis veintisiete veintiocho veintinueve treinta cuarenta cincuenta sesenta setenta ochenta noventa cien ciento doscientos doscientas trescientos trescientas cuatrocientos quinientos quinientas seiscientos setecientos ochocientos novecientos mil millón millones primero primera primer segundo segunda tercero tercera tercer cuarto cuarta quinto quinta sexto séptimo octavo noveno décimo medio media mitad docena docenas cero",
    joins: "y",
    money: "libra libras esterlina esterlinas euro euros dólar dólares céntimo céntimos franco francos corona coronas peso pesos",
    units: "segundo segundos minuto minutos hora horas día días noche noches semana semanas mes meses trimestre trimestres año años",
    articles: "un una al por",
  },
  it: {
    known: "il lo la i gli le di del della e è in per con al alla una un che si sono non da dal nel questo",
    numbers:
      "uno due tre quattro cinque sei sette otto nove dieci undici dodici tredici quattordici quindici sedici diciassette diciotto diciannove venti vent trenta trent quaranta quarant cinquanta cinquant sessanta sessant settanta settant ottanta ottant novanta novant cento cent mille mila milione milioni miliardo miliardi primo prima secondo seconda terzo terza quarto quarta quinto quinta sesto sesta settimo ottavo nono decimo mezzo mezza metà dozzina dozzine zero",
    joins: "e",
    money: "sterlina sterline euro dollaro dollari centesimo centesimi franco franchi corona corone",
    units: "secondo secondi minuto minuti ora ore giorno giorni notte notti settimana settimane mese mesi trimestre trimestri anno anni",
    articles: "un uno una al",
  },
  nl: {
    known: "de het een van en is in op te voor met aan door bij dat niet zijn wordt tot wij u dit deze",
    numbers:
      "één twee drie vier vijf zes zeven acht negen tien elf twaalf dertien veertien vijftien zestien zeventien achttien negentien twintig dertig veertig vijftig zestig zeventig tachtig negentig honderd duizend miljoen miljard eerste tweede derde vierde vijfde zesde zevende achtste negende tiende elfde twaalfde twintigste stigste half halve helft kwart dozijn nul procent",
    joins: "en ën een",
    money: "pond ponden euro euro's dollar dollars cent centen frank franken kroon kronen",
    units: "seconde seconden minuut minuten uur uren dag dagen nacht nachten week weken maand maanden kwartaal kwartalen jaar jaren",
    articles: "een per",
  },
  pt: {
    known: "o a os as de do da dos das e é em para por com ao uma um que se são não no na este esta",
    numbers:
      "dois duas três quatro cinco seis sete oito nove dez onze doze treze catorze quatorze quinze dezesseis dezasseis dezessete dezassete dezoito dezenove dezanove vinte trinta quarenta cinquenta sessenta setenta oitenta noventa cem cento duzentos duzentas trezentos quatrocentos quinhentos seiscentos setecentos oitocentos novecentos mil milhão milhões primeiro primeira segundo segunda terceiro terceira quarto quarta quinto quinta sexto sétimo oitavo nono décimo meio meia metade dúzia dúzias zero",
    joins: "e",
    money: "libra libras esterlina esterlinas euro euros dólar dólares cêntimo centavo cêntimos centavos franco francos coroa coroas real reais",
    units: "segundo segundos minuto minutos hora horas dia dias noite noites semana semanas mês meses trimestre trimestres ano anos",
    articles: "um uma ao por",
  },
};
/** Every other language that has its own names of days and months. */
const OTHERS =
  "af am ar as az be bg bn br bs ca cs cy da el eo et eu fa fi fo ga gd gl gu ha he hi hr hu hy id ig is ja ka kk km kn ko ku ky lb lo lt lv mg mk ml mn mr ms mt my nb ne nn or pa pl ps rm ro ru rw sd si sk sl so sq sr sv sw ta te tg th tk tr tt ug uk ur uz vi wo xh yo zh zu".split(" ");
/** Numbers in scripts that set no space between words. */
const SIGNS: ReadonlySet<string> = new Set("〇零一二三四五六七八九十百千万萬亿億両两半");

interface Sets {
  readonly known: ReadonlySet<string>;
  readonly numbers: ReadonlySet<string>;
  /** A number written together, as "einundzwanzig" or "ventuno". */
  readonly together: RegExp;
  readonly money: ReadonlySet<string>;
  readonly units: ReadonlySet<string>;
  readonly articles: ReadonlySet<string>;
}
const some = (words: string): string[] => words.split(" ");
const made = new Map<string, Sets>();
function setsOf(tongue: string): Sets {
  const had = made.get(tongue);
  if (had !== undefined) return had;
  const t = TONGUES[tongue] as Tongue;
  const parts = [...some(t.numbers)].sort((a, b) => b.length - a.length).join("|");
  const sets: Sets = {
    known: new Set(some(t.known)),
    numbers: new Set(some(t.numbers)),
    together: new RegExp(`^(?:${parts})(?:(?:${some(t.joins).join("|")})?(?:${parts}))+$`, "u"),
    money: new Set(some(t.money)),
    units: new Set(some(t.units)),
    articles: new Set(some(t.articles)),
  };
  made.set(tongue, sets);
  return sets;
}

interface Names {
  readonly long: Set<string>;
  readonly short: Set<string>;
}
const days = new Map<string, Names>();
/** The names of days and months in a language, as it writes them. */
function daysOf(tongue: string): Names {
  const had = days.get(tongue);
  if (had !== undefined) return had;
  const out: Names = { long: new Set(), short: new Set() };
  if (Intl.DateTimeFormat.supportedLocalesOf([tongue]).length > 0)
    for (const length of ["long", "short"] as const) {
      const forms = [{ month: length }, { day: "numeric", month: length }, { weekday: length }] as const;
      forms.forEach((form, k) => {
        const format = new Intl.DateTimeFormat(tongue, { ...form, timeZone: "UTC" });
        for (let i = 0; i < (k === 2 ? 7 : 12); i++) {
          const said = format.formatToParts(new Date(Date.UTC(2024, k === 2 ? 0 : i, k === 2 ? i + 1 : 5))).find((p) => p.type === (k === 2 ? "weekday" : "month"))?.value ?? "";
          // The shortest names of some languages are small words in others.
          if (/^[\p{L}\p{M}][\p{L}\p{M}-]{2,}\.?$/u.test(said)) out[length].add(said.replace(/\.$/u, ""));
        }
      });
    }
  days.set(tongue, out);
  return out;
}

/** A word without the signs round it. */
export const coreOf = (word: string): string => word.replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, "");
/** What makes a sum or a number of figures: a digit, a sign of a currency, a percent. */
export const FIGURE: RegExp = /[\p{N}\p{Sc}%‰]/u;

/** Whether a word is one of these names, as they are written or with a capital. */
const isOne = (names: ReadonlySet<string>, word: string): boolean => names.has(word) || (word !== word.toLowerCase() && names.has(word.toLowerCase()));

/**
 * The languages that a line can be in: the one of most of its small words, and any whose names of days or months stand in
 * it, as a date can be written in another; none where that tells nothing.
 */
function tonguesOf(words: readonly string[]): readonly string[] {
  const lower = new Set(words.map((w) => coreOf(w).toLowerCase()));
  const hits = Object.keys(TONGUES).map((t) => [t, [...lower].filter((w) => setsOf(t).known.has(w)).length] as const);
  const most = Math.max(...hits.map(([, n]) => n));
  const cores = words.map(coreOf);
  return most < 2 ? [] : hits.flatMap(([t, n]) => (n === most || cores.some((w) => isOne(daysOf(t).long, w)) ? [t] : []));
}

/** Tells which words of a line are values in words, or parts of one, and which name a span of time alone, by their places in it. */
export function valuesIn(words: readonly string[]): (at: number) => "value" | "span" | null {
  let tongues: readonly string[] | null = null;
  const named = (word: string, all: readonly string[]): boolean =>
    all.some((t) => {
      const { long, short } = daysOf(t);
      if (isOne(long, word) || isOne(short, word)) return true;
      // "Mondays", and the cases of other languages.
      return word.length > 5 && [...long].some((n) => n.length > 5 && word.length <= n.length + 4 && word.startsWith(n.slice(0, -1)));
    });
  const isNumber = (part: string, t: string): boolean => setsOf(t).numbers.has(part) || setsOf(t).together.test(part);
  return (at) => {
    const word = coreOf(words[at] ?? "");
    if (word === "") return null;
    if (SIGNS.has(word) || (/^[A-Z]{3}$/u.test(word) && Intl.supportedValuesOf("currency").includes(word))) return "value";
    tongues ??= tonguesOf(words);
    const guessed = tongues.length === 0 ? Object.keys(TONGUES) : tongues;
    const lower = word.toLowerCase();
    if (named(word, guessed)) return "value";
    const before = coreOf(words[at - 1] ?? "").toLowerCase();
    for (const t of guessed) {
      const { money, units, articles } = setsOf(t);
      const parts = lower.split(/[-‐‑]/u);
      if (money.has(lower) || parts.some((p) => isNumber(p, t))) return "value";
      if (units.has(lower) && (articles.has(before) || FIGURE.test(before) || before.split(/[-‐‑]/u).some((p) => isNumber(p, t)))) return "value";
    }
    if (guessed.some((t) => setsOf(t).units.has(lower))) return "span";
    return tongues.length === 0 && named(word, OTHERS) ? "value" : null;
  };
}
