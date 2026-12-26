// Comments and replies that the change left on struck-out words alone, which Word does not show the person they are for.
import { cut, hiddenComments, some, type Finding } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";

export function struckCommentFindings({ was, now }: WordLook): Finding[] {
  const hidden = was === null ? [] : hiddenComments(was, now);
  if (hidden.length === 0) return [];
  const one = hidden.length === 1;
  const all = hidden.every((h) => h.reply) ? (one ? "reply" : "replies") : one ? "comment" : "comments";
  const settled = hidden.some((h) => h.stood) ? `. Where what ${one ? "it says" : "one says"} is settled with the words that went, mark it resolved instead (w15:done="1" in word/commentsExtended.xml)` : "";
  const named = some(hidden.map((h) => `"${cut(h.words, 50)}"`));
  return [
    {
      key: "comments on struck words",
      at: one ? `the ${all} ${named}` : `${hidden.length} ${all}`,
      seen: `${one ? "it does" : `they do`} not show in Word's usual view, as the words ${one ? "it stands" : "they stand"} on are all struck out${one ? "" : `: ${named}`}`,
      fix: `Let ${one ? "its" : "each"} range reach one living word and still hold the struck ones: move one end of it alone, its w:commentRangeStart to before the run of the words before them, or its w:commentRangeEnd to after the run of the words after them, in the next paragraph where theirs keeps none, and a reply's with its comment's (w:id ${hidden.flatMap((h) => h.ids).join(", ")})${settled}`,
      rank: 1,
    },
  ];
}
