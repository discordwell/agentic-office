// A fillable form whose text fields show nothing: a person who is to fill it in sees no place to type.
import { bareAnswers, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

export function bareAnswerFindings({ was, now }: WordLook): Finding[] {
  const { bare, all } = bareAnswers(now);
  if (bare === 0 || bare <= (was === null ? 0 : bareAnswers(was).bare)) return [];
  const one = bare === 1;
  return [
    {
      key: "bare answers",
      at: "the form",
      seen: `${one ? "a text field holds" : `${bare === all ? `its ${all}` : `${bare} of its ${all}`} text fields hold`} nothing, not even spaces, so nobody sees where to type`,
      fix: `Put five wide spaces (U+2002) in the result of ${one ? "it" : "each"}, the w:t between its "separate" and its "end", as Word does itself, with xml:space="preserve"`,
      rank: 2,
    },
  ];
}
