// Words that stand beside a text and not in it, by how they begin: a note, a source or a caption. Whoever writes one
// sets it smaller than the text on purpose.

const NOTE = /^\s*(?:[*†‡§¶⁰¹²³⁴-⁹]|(?:n\.?b|notes?|nota|sources?|anm(?:erkung)?|hinweis|quellen?|remarques?|fuentes?|fontes?|bron(?:nen)?|kilder?|källor?|merknad)\s*[.:])/iu;
const CAPTION =
  /^\s*(?:tab(?:le|elle|leau|la|ella|ela|ell|el)?|fig(?:ure|ura|ur|uur)?|abb(?:ildung)?|charts?|graph(?:ique)?|exhibit|diagram|illustration|bild|bilde|gráfico|grafico|afbeelding|rysunek|photo|map|plate)\b\.?[ \u00a0]*(?:\d|\p{Lu}[.-]?\d)/iu;

/** Whether this text is a note to something: "† Until the end of May", "Note: two depots", "Source: the club's log". */
export const isNoteText = (text: string): boolean => NOTE.test(text);
/** Whether it is one or a caption: "Table 2. Boats and racks". */
export const isAside = (text: string): boolean => isNoteText(text) || CAPTION.test(text);
