/** A whole address, its scheme with it: https://…, mailto:… and the others a program opens. */
const ADDRESS =
  /^(?!ppaction:)(?:[a-z][a-z0-9+.-]+:\/\/[^\s/]\S*|file:\/\/\S+|mailto:\S+@\S+|(?:tel|sms):\S+)$/iu;

/** Whether a link's target is a whole address a program can open, and no action of a slide show. */
export const isAddress = (target: string): boolean => ADDRESS.test(target);
