// join, of three states of a PDF: what somebody did to it put onto another state, as edits of the file it goes onto. What
// is to stay out does, nothing is lost without a word, and the file made is looked through before it is given.
import { unknownIds } from "../change-id.ts";
import type { JoinOptions, Note, Refusal, Refused, Versions } from "../types.ts";
import { Barred } from "./barred.ts";
import { between, comparePdf, isAnother, statesOf, type Difference, type State } from "./between.ts";
import { changePdf } from "./change.ts";
import { lostSaid, lostWords, straySaid, strayWords, takes } from "./counted.ts";
import { saidBy } from "./lines.ts";
import { Onto, type Did } from "./onto.ts";
import { objectsOf } from "./open.ts";
import { placesOf, refuse } from "./said.ts";
import type { PdfChange, PdfChanged, PdfEdit, PdfJoined } from "./types.ts";

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [refuse(null, code, said)] });

/** What a call asks that cannot be read: a program may be in no typed language. */
function unread({ author, only, date, never }: JoinOptions): Refused | null {
  if (typeof author !== "string") return refused("author_missing", "`author` is the name that new marks carry, or \"\" for none");
  if (date !== undefined && (!(date instanceof Date) || Number.isNaN(date.getTime()))) return refused("date_unread", "`date` is a Date");
  if (only !== undefined && !(Array.isArray(only) && only.every((id) => typeof id === "string"))) return refused("only_unread", "`only` is a list of the ids of changes");
  const words: unknown = never?.words ?? [];
  return Array.isArray(words) && words.every((w) => typeof w === "string") ? null : refused("never_unread", "`never.words` is a list of words");
}

/** What did not come over, and why. */
interface Left {
  readonly did: PdfChange | null;
  readonly said: string;
}
/** What is to stay out: of `together` the words are known only by what stands beside them. */
interface Kept {
  readonly all: PdfChange[];
  readonly together: Set<string>;
}

export async function joinPdf(files: Versions, options: JoinOptions): Promise<PdfJoined | Refused> {
  const asked = (options ?? {}) as JoinOptions;
  const no = unread(asked);
  if (no !== null) return no;
  const { author, prefer = "now", only, date = new Date(), never } = asked;
  const r = await statesOf([files.base, files.theirs, files.now]);
  if (!r.ok) return { ok: false, refused: r.refused.map((x): Refusal => ({ ...x, said: `\`${["base", "theirs", "now"][r.file] ?? ""}\`: ${x.said}` })) };
  const [base, theirs, now] = r.states as [State, State, State];
  const [did, mine] = [between(base, theirs), between(base, now)];
  const chosen = did.found.filter((f) => only?.includes(f.change.id) ?? true).map(({ change, pair: [was, is] }): Did => ({ change, was, is }));
  const other = isAnother(base, theirs, did.pages) ? "theirs" : isAnother(base, now, mine.pages) ? "now" : null;
  const barred = await Barred.of(never?.words ?? [], { base, theirs, now }, other === null ? { did: did.pages, mine: mine.pages, pairs: did.pairs } : null);
  const onto = new Onto({ theirs, now }, files.theirs, did.pages, mine.pages, mine.pairs, prefer, barred);
  const kept: Kept = { all: [], together: new Set() };
  // What somebody wrote on the paper is told; that another paper has other words is told once.
  if (other === "now") onto.left.push(...chosen.map((d) => ({ did: d.change, said: "`now` is another paper than `base`" })));
  if (other === null) {
    const sifted = await sift(chosen, { base, theirs, did, mine }, barred);
    for (const c of sifted.alike) onto.follow.add(c);
    onto.put(sifted.come);
    kept.all.push(...sifted.kept, ...onto.kept);
  }
  const run = (edits: readonly PdfEdit[]): ReturnType<typeof changePdf> => changePdf(files.now, edits, { author, now: date, allOrNothing: false });
  const joined = await making(onto, run, { chosen: other === null ? chosen : [], mine, kept, barred });
  if (!joined.ok) return joined;
  const { made, left } = joined;
  // The last look, whatever was done before.
  const out = await objectsOf(made.file);
  if (!out.ok || barred.left(out.doc, now.read.doc)) return refused("not_provable", "The file made would hold words that are to stay out, where no line shows them, so it is not given back: `only` brings the changes over one by one, and leaves out the one that has them");
  const differs = await comparePdf(files.theirs, made.file);
  if (!differs.ok) return differs;
  // Whoever reads the answer is often the one who is not to see the words that were kept out: no text of it has them.
  const bare = (text: string | null): string | null => (text === null ? null : barred.bare(text));
  const quiet = (c: PdfChange): PdfChange => ({ ...c, ...(kept.together.has(c.id) ? { was: c.was && "\u2026", now: c.now && "\u2026" } : { was: bare(c.was), now: bare(c.now) }), held: barred.held(c.held), holds: barred.held(c.holds), field: c.now === null ? bare(c.field) : c.field });
  const unknown = (only ?? []).filter((id) => !did.found.some((f) => f.change.id === id));
  return {
    ok: true,
    format: "pdf",
    file: made.file,
    changes: made.changes.map(({ edit: _, followed: __, ...c }) => quiet(c)),
    clashes: onto.clashes.map(({ at, ...c }) => ({ ...c, base: bare(c.base), theirs: bare(c.theirs), now: bare(c.now), line: at?.line ?? null, page: at?.page ?? null, field: c.now === null ? bare(at?.field ?? null) : (at?.field ?? null) })),
    differs: differs.changes.map(quiet),
    notes: [
      ...(other === null ? [] : [{ code: "another_paper", line: null, said: `\`${other}\` is another paper than \`base\`, so that nothing of \`theirs\` came over.` }]),
      ...unknownIds(unknown),
      ...keptNotes(kept.all, onto.cut),
      ...spellings(kept.all, theirs, barred),
      ...[
        ...left.map((n): Note => ({ code: "not_joined", line: null, said: `${n.did === null ? "A change" : `"${(bare(n.did.now ?? n.did.was) ?? "").slice(0, 80)}" (${n.did.kind})`} of \`theirs\` did not come over. ${n.said}` })),
        ...made.notes.filter((n) => n.code !== "nothing_to_change"),
      ].map((n) => ({ ...n, said: barred.bare(n.said) })),
    ],
  };
}

const KEPT = { words: "A printed line", fields: "The value of a field", marks: "A mark", running: "A line that runs over pages", file: "Something" } as const;

/** A note for each thing that stayed out, and one for a page with all that stands on it. `cut`: lines of which only a stretch did. */
function keptNotes(kept: readonly PdfChange[], cut: ReadonlySet<PdfChange>): Note[] {
  const pages = new Set(kept.flatMap((c) => (c.part === "pages" ? [c.page] : [])));
  return kept.flatMap((c): Note[] => {
    if (c.part !== "pages" && pages.has(c.page)) return [];
    const what = c.part === "pages" ? `Page ${c.page}` : `${cut.has(c) ? "A stretch of a printed line" : KEPT[c.part]} on page ${c.page}`;
    return [{ code: "kept_out", line: null, said: `${what} of \`theirs\` did not come over: it says words that \`never\` names or that are blacked out in \`now\`, or marks them.` }];
  });
}

/** A note for each page of `theirs` with something that stayed out for words that `never` spells otherwise. */
function spellings(kept: readonly PdfChange[], theirs: State, barred: Barred): Note[] {
  const pages = new Set(kept.flatMap((c) => (c.part === "pages" ? [c.page] : [])));
  const had = new Map(kept.flatMap((c) => (c.now === null || c.line === null ? [] : [[c.line, c.was ?? ""] as const])));
  const by = new Map<number, number>();
  for (const l of theirs.lines) {
    if (l.part === "pages" || !(pages.has(l.page) || had.has(l.line))) continue;
    const n = barred.otherwise(saidBy(l)) - barred.otherwise(pages.has(l.page) ? "" : (had.get(l.line) ?? ""));
    if (n > 0) by.set(l.page, (by.get(l.page) ?? 0) + n);
  }
  return [...by].map(([page, n]) => ({ code: "other_spelling", line: null, said: `Of what did not come over, ${placesOf(n)} on page ${page} of \`theirs\` had the words spelt otherwise than \`never\` names them, with other accents or with other blanks, as one name is often written in more than one way.` }));
}

/** What `theirs` did, parted: what comes over, what is to stay out, and lines that only seem others as black parts the rest of their page. */
async function sift(chosen: readonly Did[], { base, theirs, did, mine }: { readonly base: State; readonly theirs: State; readonly did: Difference; readonly mine: Difference }, barred: Barred): Promise<{ readonly come: Did[]; readonly kept: PdfChange[]; readonly alike: PdfChange[] }> {
  const [come, kept, alike]: [Did[], PdfChange[], PdfChange[]] = [[], [], []];
  /** The page of `base`, from 1, that one of `theirs` is; 0 for none. */
  const from = (page: number): number => (did.pages.was[page - 1] ?? -1) + 1;
  const darkened = new Set([...(did.pages.bared?.keys() ?? []), ...(did.pages.black?.keys() ?? [])].map((j) => j + 1));
  const same = new Set([...darkened].filter((page) => barred.same(base.lines.filter((l) => l.page === from(page)), theirs.lines.filter((l) => l.page === page))));
  // A page that `now` has not comes over whole.
  const whole = (page: number): boolean => !mine.pages.was.includes(from(page) - 1);
  for (const d of chosen) {
    const { was, is, change } = d;
    if (change.part === "words" && same.has(is?.page ?? did.pages.was.indexOf((was?.page ?? 0) - 1) + 1)) {
      (is !== null && barred.says(is.text) ? kept : alike).push(change);
      continue;
    }
    // A printed line that `now` has too comes over stretch by stretch.
    const out = is !== null && (whole(is.page) ? await barred.page(is.page) : is.part !== "pages" && !(is.part === "words" && was !== null) && barred.line(was, is));
    if (out) kept.push(change);
    else come.push(d);
  }
  return { come, kept, alike };
}

interface Making {
  /** What `theirs` did that the join answers for. */
  readonly chosen: readonly Did[];
  readonly mine: Difference;
  readonly kept: Kept;
  readonly barred: Barred;
}

/** The file made, less what brings words that are to stay out or takes others along with them; refused where words would be lost all the same. */
async function making(onto: Onto, run: (edits: readonly PdfEdit[]) => ReturnType<typeof changePdf>, { chosen, mine, kept, barred }: Making): Promise<{ readonly ok: true; readonly made: PdfChanged; readonly left: readonly Left[] } | Refused> {
  const did = chosen.map((d) => d.change).filter((c) => !onto.follow.has(c));
  for (;;) {
    const first = await run(onto.doing.map((d) => d.edit));
    const unmade = new Set(first.refused.map((x) => x.edit));
    const made = first.ok && onto.doing.some((d, k) => unmade.has(k) && d.else !== undefined) ? await run(onto.doing.map((d, k) => (unmade.has(k) ? (d.else ?? d.edit) : d.edit))) : first;
    if (!made.ok) return made;
    const left = [...made.refused.map((x): Left => ({ did: onto.doing[x.edit ?? -1]?.did ?? null, said: x.said })), ...onto.left];
    // Words may be said by two lines together, also on two pages, or by a field that the form works out.
    const alone = barred.through(made.changes);
    const through = alone.length > 0 ? alone : await barred.over(made.file, made.changes);
    if (through.length > 0) {
      const out = onto.drop((d, k) => through.includes(k) || (through.includes(null) && d.did.part === "fields"));
      if (out.length === 0) return refused("not_provable", "The file made would say words that are to stay out, and nothing tells which change brings them: a fault of ao and not of the files");
      kept.all.push(...out);
      for (const c of out) kept.together.add(c.id);
      continue;
    }
    const told = [...onto.clashes.map((c) => c.theirs), ...left.map((n) => n.did?.now ?? null), ...kept.all.map((c) => c.now)];
    const counted = { did, mine: mine.found.map((f) => f.change), made: chosen.length === 0 ? [] : made.changes, told, stood: onto.clashes.map((c) => c.now) };
    const [lost, strays] = [lostWords(counted), strayWords(counted)];
    if (lost.theirs.length + lost.now.length + strays.length === 0) return { ok: true, made, left };
    // A page may be read as other lines once a word of it changes: words go from one of them for another that did not come over.
    const took = kept.all.length + left.length === 0 ? [] : made.changes.filter((c) => takes(c, lost.now)).map((c) => c.edit);
    const out = onto.drop((_, k) => took.includes(k));
    if (out.length === 0) return { ok: false, refused: [lost.theirs.length + lost.now.length > 0 ? lostSaid(lost, barred) : straySaid(strays, barred)] };
    onto.left.push(...out.map((c) => ({ did: c, said: "It would take out words that another change has, which did not come over" })));
  }
}
