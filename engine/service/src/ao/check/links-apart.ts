// Links whose words give one address and that lead to another: a script that writes a hall's new e-mail address into a
// file changes the words, and the link under them still writes to the old one. Nothing on the page shows it.
import type { Finding } from "./things.ts";

/** A link: where it stands, the words it stands on, and what it leads to as the file has it. */
export interface LinkShown {
  readonly at: string;
  /** Of a sheet's, its cell, and the words of the others in its row. */
  readonly cell?: string;
  readonly beside?: readonly string[];
  readonly words: string;
  readonly to: string;
}

const MAIL = /^[^\s@<>(),;:]+@[^\s@<>(),;:]+\.\p{L}{2,}$/u;
const WEB = /^(?:https?:\/\/|www\.)\S+$/iu;
/** A phone number, and the digits at its end that no country's code or zero before it changes. */
const PHONE = /^\+?[\d\s().\-–/]{7,}$/u;
const OWN_DIGITS = 6;
const lastDigits = (t: string): string => t.replace(/\D/gu, "").slice(-OWN_DIGITS);
/** The address that a link's words are, and nothing else; null for other words. */
function addressIn(words: string): string | null {
  const text = words.replace(/[\u00ad\u200b\u2060]/gu, "").trim().replace(/^[<("“„]+|[>)"”“.,;:]+$/gu, "").replace(/^mailto:/iu, "");
  return MAIL.test(text) || WEB.test(text) || PHONE.test(text) ? text.toLowerCase() : null;
}

function decoded(address: string): string {
  try {
    return decodeURIComponent(address);
  } catch {
    return address;
  }
}
const mailsTo = (to: string): string[] => decoded(to.replace(/^mailto:/iu, "").split("?")[0] ?? "").toLowerCase().split(/[,;]/u).map((a) => a.trim());
const bare = (web: string): string => decoded(web).toLowerCase().replace(/^https?:\/\//u, "").replace(/^www\./u, "").replace(/(?:\/|…|\.{3})$/u, "");

/** Whether a link leads where its words say: the page they name, or one under it, straight or through another's address. Null where the two are of different kinds. */
function agrees(address: string, to: string): boolean | null {
  if (PHONE.test(address)) return /^tel:/iu.test(to) ? lastDigits(decoded(to).split(";")[0] ?? "") === lastDigits(address) : null;
  const isMail = /^mailto:/iu.test(to) || MAIL.test(to);
  if (MAIL.test(address)) return isMail ? mailsTo(to).includes(address) : null;
  return isMail || !/^https?:/iu.test(to) ? null : bare(to).includes(bare(address));
}

interface Apart extends LinkShown {
  readonly address: string;
  /** Whether the same link stood on its own address before. */
  readonly isOld: boolean;
}

/** Whether a sheet's link is on the row it was on, and not on another that came to stand there: links that stayed on their cells are another finding (book-left-marks.ts). */
function isOnItsRow(l: LinkShown, olds: readonly LinkShown[]): boolean {
  const beside = new Set(l.beside);
  return l.beside === undefined || olds.some((o) => o.to === l.to && (beside.size === 0 ? o.cell === l.cell : (o.beside ?? []).filter((t) => beside.has(t)).length * 2 >= beside.size));
}

const NAMED = 3;
const CELLS = 12;
/** Where they stand, the cells of one sheet together. */
const placesOf = (all: readonly LinkShown[]): string =>
  [...Map.groupBy(all, (a) => a.at)].map(([at, on]) => {
    const cells = on.flatMap((a) => a.cell ?? []);
    return [at, ...cells.slice(0, CELLS), ...(cells.length > CELLS ? [`and ${cells.length - CELLS} more`] : [])].join(", ");
  }).join("; ");
/** Where a link leads, as a person reads an address. */
const plain = (to: string): string => decoded(to.replace(/^(?:mailto|tel):/iu, "").split("?")[0] ?? to);

/**
 * The links that lead elsewhere than their words say, those of the old file but for the ones that were so. Without an
 * old one a web address may lead on to another on purpose, and an e-mail address or a phone number does not. `how`: how a program sets a link.
 */
export function linksApart(was: readonly LinkShown[] | null, now: readonly LinkShown[], how: string): Finding[] {
  const olds = (was ?? []).flatMap(({ words, to }) => {
    const address = addressIn(words);
    return address === null ? [] : [{ address, to, isRight: agrees(address, to) === true }];
  });
  const [had, right] = [new Set(olds.map((o) => `${o.address} ${o.to}`)), olds.filter((o) => o.isRight)];
  const [stood, gave] = [new Set(right.map((o) => o.to)), new Set(right.map((o) => o.address))];
  const apart = now.flatMap((l): Apart[] => {
    const address = addressIn(l.words);
    if (address === null || agrees(address, l.to) !== false || had.has(`${address} ${l.to}`)) return [];
    const isOld = stood.has(l.to);
    if (isOld && !isOnItsRow(l, was ?? [])) return [];
    return isOld || gave.has(address) || !WEB.test(address) ? [{ ...l, address, isOld }] : [];
  });
  if (apart.length === 0) return [];
  const one = apart.length === 1;
  const pairs = [...new Set(apart.map((a) => `"${a.words.trim()}" to ${plain(a.to)}`))];
  const more = pairs.length - NAMED;
  return [{
    key: `links apart ${apart.map((a) => `${a.address} ${a.to}`).join("|")}`,
    at: placesOf(apart),
    seen: `${one ? "a link leads" : `${apart.length} links lead`} to another address than ${one ? "its" : "their"} words give: ${pairs.slice(0, NAMED).join(", ")}${more > 0 ? ` and ${more} more` : ""}`,
    fix: apart.every((a) => a.isOld) ? `Set ${one ? "the link" : "each link"} to the address it shows now, which new words alone do not (${how})` : `Make the two one, by the address that the request or the source gives (${how})`,
    rank: 1,
  }];
}
