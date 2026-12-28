// The code of a finding, for a program that tells one kind from another: the words that its key begins with, "left
// behind strings Karl Wren" as "left_behind_strings". The keys go on with the words and places of the file, so the heads
// are listed here; codes.test.ts holds the list against the rules.
const HEADS: ReadonlySet<string> = new Set(
  [
    "agenda|alignment|answer of a program|answer turned|answers as text|answers cut|answers cut at the start|answers emptied",
    "answers in lines|answers in one layer|answers in part|answers lost anew|answers past cells|answers piled",
    "answers printed|answers prompt|answers stretched|answers tiny|answers too long|answers unoffered|answers unshown|apart",
    "asks for no row|asks for none|back|bands open|bare among numbered|bare answers|bare items|bare pages|bare table",
    "barecols|barerows|behind|beside|beside filter|blank|bold rows|borrowed looks|both ticked|bound behind|box past edge",
    "boxed|boxes|broken|by name|called clean|captions|cells apart|cells past the page|change tracking|chapter|chapter inside",
    "chart|chart alt|chart colours|chart format lost|chart kind|chart texts|chart told|chart unkeyed|chart unnamed",
    "choices amiss|choices lost anew|circle|cited|cited names|cites|closed gaps|colours amiss|column|column number",
    "column top|comes to an error|comment copied|comments on struck words|contents pages|contents stale|contents typed plain",
    "control|copied first page|copied start|count|counted twice|counting on|counts amiss|covered_text|crossed|crossed lists",
    "crossed pictures|crossed styles|crowded|cut|cut by a note|cut rows|cutsince|dateform|day turned|days as words|days off",
    "days turned|dead marks|digits lost|dim|does not open|doubled page|drawn|drawn alt|drawn label|drifting|edge|emptied",
    "emptied formulas|emptied section|empty first sheet|ended section|endsabove|endsbeside|errortext|errortext list",
    "errorwords|even grid|faces misnamed|faint|far rows|field unended|filled marks|filleddown|filledform|filter bare",
    "filter behind|finds none|first alone|first days|first page lost|fixed spill|flat|flat equations",
    "font for Latin letters only|font list|foot keeps title|form unlisted|frames|frozen high|garbled letters|gone",
    "grouped sheets|guidance|hand heads|hangs|head|head again|head keeps title|head money|headless|headless table",
    "heads unmarked|hidden|highlight|holes|hours|inner streams|inside words|joined forms|joined forms unlisted|key",
    "label gone|landscape page upright|language|layers shown|layout places scaled twice|layout places with no height",
    "layouts narrower than the slides|leads nowhere|leaves|left behind|left behind chart|left behind chart words|left behind link|left behind list",
    "left behind pivot|left behind properties|left behind strings|left ends|left look|left numbers|letter|letter greets",
    "letter paper|letter sum|letters|letters run on|levels lost|line numbers|lines lost|lines through|link nowhere",
    "links apart|list ends above|list order|lists open|look flattened|look lost|look lost whole|looks behind formats",
    "looks behind marks|lookup|loose|lost bold|lost caption|lost dois|lost signs|lost stop|lost tab|lost zeros|lostsigns",
    "lowrow|made|margins|mark colour|mark on mark|mark_over|mark_under|marks twice|marks two|markup|met marks|midnights",
    "minus|minutes|misconverted|misfit|most words gone|moved|name|names another sheet|names of no sheet|names off|near|never",
    "new foot|new hidden|new rows|next told|no day|no layout|no run|no size|no stored values|no theme|no titles|not read",
    "not worked out|note boxes|note on note|note typed|notes|notes left|notes off|notes on words|notes twice|number size",
    "numberform|odd|off anchor|off its rule|off mark|old preview|old stops|on a rule|one cell|one chart|one name twice",
    "orphan|other column|other face|out of line|out of sections|out of time|over|over frame|page border|page break lost",
    "page numbers labels|page numbers order|paper|part of list|parted caption|parted frame|parted from|parted lead",
    "passed over|past|past end|pdfa gone|percent times|picture|picture on|picture page|picture shape|pictures under",
    "place in a cell|place lost|places scaled twice|plain|plain heads|plain now|plain totals|plus less|plus twice",
    "powers of ten|prefix|printnames|printpage|printrun|program words|prompt|properties dated|properties renamed",
    "properties version|protection|put twice|put twice comments|put twice far|put twice rows|put twice sheet|ragged",
    "ranges apart|ranked|rate said|rates added|rates averaged|raw shares|rawday|reach|reads a lost sheet|reads another sheet",
    "reads the sheet before the last|reference stale|reference to nothing|refused|result gone|row|row counter",
    "row of a new table|rows off|rows strayed|rule|rule a row off|running apart|said|scaled|sections astray|sections behind",
    "semicolons|sentence|series|set on print|set_past_edge|settings left|shared out|sheet|sheet words|shifted",
    "shifted formulas|shifted groups|shifted hidden|shifted links|shifted names|shifted notes|shifted pictures|short",
    "short rules|shorttotal|show box|show hidden|show lacks|show line|show waits|shrunk still|signature|signed by titles",
    "signs lost|slide id twice|slides left|slips|small|small head|small notes|small starts|soft hyphens|sought|speaks to",
    "split rows|stale pivot|stale values|stand-ins|stand-ins typed|stayedcells|still open|still_past_edge|stops Word",
    "strange anew|strange paragraphs|strange rows|strange words|stray|stray ends|stretched|stretched picture|strip|stutter",
    "styles changed|sum|sum of a new table|sum of two|sum passed|sum printed|summary without|table cell|table cells",
    "table widths|tails|taken along|taken for|term|text box|text boxes undrawn|textfigure|the table|the text|theme colour",
    "thousandths|ticks lost anew|ticks other|ticks over|ticks redrawn|ticks under empty|ticks unshown|ticks without a sign",
    "tie|title|told|tongues|total among|turned|turns|turns of fill|two sections|typed among counted|typed bullets",
    "typed count|typed field|typed items|typed numbers agenda|typed numbers feet|typed over|typed page|typed sums",
    "typed totals|uncounted|undated notes|under a field|under a note|under merged|undertotal|uneven rows|unformatted|unglued",
    "unjoined|unknown name|unlike|unlike beside|unlike others|unmarked sheets|unmerged|unprinted marks|unread choices",
    "unread colours|unread formula|unread formula words|unrecorded|unseen|unseen in Word|unshown|unstyled|untitled|untrue",
    "unturned|versions|way|web margins|white_text|whole look|whole percents|wide|withheld open|withheld said|word looks",
    "written over|wrong day|x",
    // And those that a rule puts together of parts of its own.
    "answers without font|by hand|clash|copied sheet|draws nothing|entry|error|faces in a preview|gap|hashes|left out|merged",
    "not found|quoted|series nothing|signed|slots|standing|state|stray faces|table total|ticks without font|unnamed|unsigned",
    "works",
  ].flatMap((line) => line.split("|")),
);

const UNTRUE = "untrue ";
/** The most words that a key's head has. */
const LONGEST = Math.max(...[...HEADS].map((h) => h.split(" ").length));

/** "found" for a key that no head begins, which the test looks for. */
export function findingCode(key: string): string {
  const own = key.startsWith(UNTRUE) ? key.slice(UNTRUE.length) : key;
  const words = own.split(/[\s@/>]+/u).slice(0, LONGEST);
  const head = words.map((_, k) => words.slice(0, words.length - k).join(" ")).find((h) => HEADS.has(h)) ?? "";
  return [...(own === key ? [] : ["untrue"]), ...(head === "" ? ["found"] : [head.replace(/[ -]+/gu, "_").toLowerCase()])].join("_");
}
