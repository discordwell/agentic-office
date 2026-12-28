// The words that tell lines to sign from others: how a letter closes, and what a block of signatures calls its lines.

/** How a letter closes, in the languages ao reads, as a line's words in small letters. */
const CLOSES =
  /^(?:yours (?:sincerely|faithfully|truly)|(?:sincerely|respectfully|cordially)(?: yours)?|(?:with )?(?:kind|best|warm|kindest|warmest)(?: (?:regards|wishes))|regards|(?:mit )?(?:freundlichen|besten|herzlichen) grüßen?|hochachtungsvoll|cordialement|(?:sincères |meilleures )?salutations.*|(?:muy )?atentamente|(?:un )?(?:cordial )?saludos?|atenciosamente|cumprimentos|cordiali saluti|distinti saluti|met vriendelijke groet(?:en)?|hoogachtend|(?:med )?(?:vennlig|venlig|vänlig|beste?) h(?:ilsen|ilsener|älsning(?:ar)?)|z poważaniem|z wyrazami szacunku)$/u;
const SIGNS =
  /(?:^|\s)(?:sign(?:ed|ature|atures)?|underskrift(?:er)?|signatur|unterschrift(?:en)?|firma|assinatura|handtekening|podpis)(?:$|\s)/u;

export const isClosing = (words: readonly string[]): boolean => CLOSES.test(words.join(" "));
export const namesSigning = (words: readonly string[]): boolean => SIGNS.test(words.join(" "));
