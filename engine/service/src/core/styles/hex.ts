const HEX = /^\s*#?([0-9A-F]{6})\s*$/iu;
const AUTO = /^\s*auto\s*$/iu;

/**
 * A colour attribute's value as Word's own files write one, six letters or "auto": some programs put a "#" or a blank
 * before them. Undefined where it holds none, as a colour's name: nothing a folder could show and a save take back.
 */
export const hexOf = (value: string | undefined): string | undefined =>
  value === undefined ? undefined : (HEX.exec(value)?.[1] ?? (AUTO.test(value) ? "auto" : undefined));
