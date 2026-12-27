/** Words that stand where a number or a name is still to come. */
const TO_COME = /^(?:tb[acd]|new|vacan(?:t|cy)|open|pending|none|n\/?a|unknown|to (?:be|come|follow)\b.*|not (?:yet|known)\b.*|\P{L}*)$/iu;

/** Whether a cell of the column that tells a list's rows apart does not say yet which row it is: "TBC", or words without a number where each of the others has one. */
export const isToCome = (words: string, others: readonly string[]): boolean => !/\d/u.test(words) && (TO_COME.test(words.trim()) || (others.length > 0 && others.every((o) => /\d/u.test(o))));
