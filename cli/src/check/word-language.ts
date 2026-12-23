// A Word file whose words are in another language than it says, so that Word marks them all as misspelt, or are spelt the
// British way in a file that says American English, as a script's new file does.
import { languageName } from "@agentic-office/contracts/marks";
import { wrongLanguage, type Finding } from "@agentic-office/service/ao/check";
import { listed } from "./book-places.ts";
import { fresh, type WordLook } from "./parts.ts";

/** Spellings named one by one. */
const NAMED = 3;

export const languageFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const wrong = wrongLanguage(doc);
    if (wrong === null) return [];
    const { spelt } = wrong;
    const [stated, spoken] = [wrong.stated, wrong.spoken].map((tag) => languageName(tag.split("-")[0] ?? tag));
    return [
      {
        key: `language ${wrong.stated} ${wrong.spoken}`,
        at: "the text",
        seen:
          spelt.length === 0
            ? `the file says that its words are ${stated} (${wrong.stated}), and they are ${spoken}, so Word marks them as misspelt`
            : `the file says that its words are American English (${wrong.stated}), so Word marks the British spellings in it as misspelt, ${spelt.length > NAMED ? `${spelt.length} of them, as` : "as"} ${listed(spelt.slice(0, NAMED).map((w) => `"${w}"`))}`,
        fix: `Set w:lang to the tag of their language, as ${wrong.spoken}, in the document's defaults (w:rPrDefault of the styles) and wherever a style or a run names ${wrong.stated}`,
        rank: 2,
      },
    ];
  });
