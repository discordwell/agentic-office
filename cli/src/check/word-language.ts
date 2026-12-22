// A Word file whose words are in another language than it says, so that Word marks them all as misspelt.
import { languageName } from "@agentic-office/contracts/marks";
import { wrongLanguage, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

export const languageFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) => {
    const wrong = wrongLanguage(doc);
    if (wrong === null) return [];
    const [stated, spoken] = [wrong.stated, wrong.spoken].map((tag) => languageName(tag.split("-")[0] ?? tag));
    return [
      {
        key: `language ${wrong.stated} ${wrong.spoken}`,
        at: "the text",
        seen: `the file says that its words are ${stated} (${wrong.stated}), and they are ${spoken}, so Word marks them as misspelt`,
        fix: `Set w:lang to the tag of their language, as ${wrong.spoken}, in the document's defaults (w:rPrDefault of the styles) and wherever a style or a run names ${wrong.stated}`,
        rank: 2,
      },
    ];
  });
