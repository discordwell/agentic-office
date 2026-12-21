// What a Word save's receipt says the saved file holds, for a test of the count.

/** The tracked changes and comments the receipt counts in the saved file, less whose the changes are; undefined for none. */
export const heldCount = (receipt: string): string | undefined =>
  /^The saved file holds ([^:]*):/mu.exec(receipt)?.[1]?.replace(/(?:;|, all by| by) [^)]*\)/u, ")");
