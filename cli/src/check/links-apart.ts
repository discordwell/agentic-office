// Links that lead to another address than their words give, in each kind of file, with how a script sets one there.
import { bookLinks, deckLinks, linksApart, pdfLinks, wordLinks, wordRead, type Finding } from "@agentic-office/service/ao/check";
import type { BookLook, DeckLook, PdfLook, WordLook } from "./parts.ts";

export const linksApartInBook = ({ was, now }: BookLook): Finding[] => linksApart(was === null ? null : bookLinks(was.model), bookLinks(now.model), 'openpyxl: cell.hyperlink = "mailto:..."');
export const linksApartInWord = ({ was, now }: WordLook): Finding[] =>
  linksApart(was === null ? null : wordLinks(wordRead(was)), wordLinks(wordRead(now)), 'python-docx: doc.part.rels[id]._target = "mailto:...", by the r:id of the w:hyperlink');
export const linksApartInDeck = ({ was, now }: DeckLook): Finding[] => linksApart(was === null ? null : deckLinks(was), deckLinks(now), 'python-pptx: run.hyperlink.address = "mailto:..."');
export const linksApartInPdf = ({ was, now }: PdfLook): Finding[] => linksApart(was === null ? null : pdfLinks(was), pdfLinks(now), 'PyMuPDF: link["uri"] = "mailto:...", then page.update_link(link)');
