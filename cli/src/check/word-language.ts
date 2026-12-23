// A Word file whose words are in another language than it says, so that Word marks them all as misspelt, or are spelt the
// British way in a file that says American English, as a script's new file does; or that holds a passage in another
// language marked as its own, as a translation beside the original.
import type { OpenDocument } from "@agentic-office/contracts";
import { languageName } from "@agentic-office/contracts/marks";
import { wrongLanguage, wrongPassages, type Finding } from "@agentic-office/service/ao/check";
import { listed } from "./book-places.ts";
import { fresh, type WordLook } from "./parts.ts";
import { quoted } from "./said-once.ts";

/** Spellings named one by one. */
const NAMED = 3;
/** Paragraphs of a passage quoted. */
const QUOTED = 2;
const nameOf = (tag: string): string => languageName(tag.split("-")[0] ?? tag);

const passages = (doc: OpenDocument): Finding[] =>
  wrongPassages(doc).map(({ stated, spoken, texts }) => ({
    key: `language ${stated} ${spoken} passages`,
    at: "the text",
    seen: `the ${nameOf(spoken)} in it, as ${listed(texts.slice(0, QUOTED).map((t) => quoted(t)))}, is marked as ${nameOf(stated)} (${stated}), so Word marks its words as misspelt`,
    fix: `Set w:lang to the tag of that language, as ${spoken}, on the runs of the ${nameOf(spoken)} text, or in a style of its own`,
    rank: 2,
  }));

export const languageFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const wrong = wrongLanguage(doc);
    if (wrong === null) return passages(doc);
    const { spelt } = wrong;
    const [stated, spoken] = [wrong.stated, wrong.spoken].map(nameOf);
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
