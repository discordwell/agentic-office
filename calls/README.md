# Word files, workbooks, decks and PDFs from a program

With `agentic-office/calls` a program works on a document as a person does in Word, Excel, PowerPoint or a PDF reader. It
reads the lines, changes some words, sees what a colleague changed, brings that into the newest version, hands on a part of
a long file and makes new ones. There are eight calls: [read](#read-what-stands-in-a-file), [change](#change-words-rows-and-what-goes-with-them),
[compare](#compare-what-is-different-between-two-files), [join](#join-what-somebody-changed-goes-into-the-newest-version),
[cut](#cut-a-small-file-of-some-lines), [make](#make-a-new-file), [check](#check-before-a-file-leaves-the-house) and
[origin](#origin-which-version-a-file-was-made-from).

- **A file goes in as bytes, and data comes out.** The calls write nothing to disk, start no other program and send nothing
  anywhere. They need neither Office nor LibreOffice.
- **What nobody asked to change stays as it was**: styles, numbers, comments, macros, and what ao knows nothing of.
- **Every answer lists all that is different,** also what followed by itself, as the number in a reference to a clause.
- **A call that cannot do what it is asked does nothing.** It answers `{ ok: false, refused }`, and says there in words, and
  with a code that stays the same, what stands in the way.

It is JavaScript with its types, for Node.js, and comes with each release: `pnpm add
https://github.com/discordwell/agentic-office/releases/download/v<version>/agentic-office-<version>.tgz`. The examples
below go on from one another. They show Word files; the other formats have the same calls, and lines and edits of their own.
[All of it, format by format](../README.md#files-from-a-program), is in the README of the repository.

```js
import { readFile, writeFile } from "node:fs/promises";
import { change, check, compare, cut, join, make, origin, read } from "agentic-office/calls";
```

## read: what stands in a file

The lines of the file in their order, each with a name, and what is known of the file as a whole: whether it tracks
changes, whether it is signed or locked, its language, its styles.

```js
const rules = await readFile("rules.docx");
const found = await read(rules, { find: "fee is due" });
found.format; // "word"
found.facts.tracks; // false
const [due] = found.lines;
due.text; // "- ⟨2.⟩ The fee is due on 1 April."
```

`⟨2.⟩` is the number that Word shows and nobody typed. Without `find` all lines are there. Of a workbook `read` gives the
cells and lists of its sheets, of a deck its slides with their boxes, and of a PDF its lines, fields and marks.

## change: words, rows and what goes with them

A list of edits. A line is named as `read` gave it, or found by its words.

```js
const done = await change(
  rules,
  [
    { line: due.line, text: "- The fee is due on 1 May." },
    { after: due.line, text: "- It is paid by transfer." },
  ],
  { author: "Ann Teal", tracked: true },
);
done.ok; // true
done.changes.map((c) => c.now); // ["- ⟨2.⟩ The fee is due on 1 May.", "- ⟨3.⟩ It is paid by transfer.", "The price of a key, as clause ⟦field REF: \"4\"⟧ says, is on the board."]
done.changes[2].followed; // true
await writeFile("rules.docx", done.file);
```

With `tracked: true` they are tracked changes in Word, under the author's name. A clause went in, so the reference to the
one after it shows another number now: nobody asked for that change, and it is told all the same. A row of a table, a
comment, a form field, a style and a picture are edits as well.

## compare: what is different between two files

The same list, for two files that somebody else saved.

```js
const { changes } = await compare(rules, done.file);
changes[0].was; // "- ⟨2.⟩ The fee is due on 1 April."
changes[0].now; // "- ⟨2.⟩ The fee is due on 1 May."
changes[0].id === done.changes[0].id; // true
```

## join: what somebody changed goes into the newest version

A colleague worked on Monday's file, and it has been written on since. `join` takes what the colleague changed and puts it
into the file as it is now.

```js
const monday = rules;
const theirs = done.file;
const now = await readFile("rules-tuesday.docx"); // another line was changed in it
const both = await join({ base: monday, theirs, now }, { author: "Ann Teal" });
both.changes.length; // 3
both.clashes; // []
```

Where both changed the same words, one of them stands whole, `now`'s unless `prefer` says `"theirs"`, and `clashes` has the
words of both. A sum, a day or a name is never made up of two halves.

## cut: a small file of some lines

A program that shows or edits a few lines of a file of 700 pages needs not hand on all of it. `cut` gives a small, whole
file of these lines that looks as they do in the long one, and `join` puts what was changed in it back into the long one.

```js
const [moored] = (await read(both.file, { find: "moored" })).lines;
const small = await cut(both.file, [moored.line]);
const edited = await inAnEditor(small.file); // somebody types in the small file
const back = await join({ base: small, theirs: edited, now: both.file }, { author: "Per Strand", tracked: false });
back.changes.map((c) => c.now); // ["- ⟨1.⟩ A boat is moored bow and stern at all times."]
```

## make: a new file

In the look of another file or plain, with your words; a template with its places filled; several files joined into one; a
workbook of rows; one PDF of several, with a list in front; or a copy to send, without comments and names.

```js
const letter = await make({ as: "word", fill: await readFile("letter.docx"), values: { Name: "Per Strand", Fee: 1200 } });
letter.filled.map((p) => p.name); // ["Name", "Fee"]
const fees = await make({ as: "workbook", sheets: [{ name: "Fees", rows: [{ Berth: 4, Fee: 1200 }, { Berth: 7, Fee: 950 }] }] });
fees.format; // "workbook"
const clean = await make({ as: "copy", of: back.file, changes: "accept" });
clean.ok; // true
```

## check: before a file leaves the house

What the file still holds and its reader may not see at once: changes nobody has decided, comments, hidden rows, places
that are not filled in, names. With the file as it was, also what was lost or left untrue on the way, as a sum that no
longer adds up.

```js
const { holds } = await check(done.file);
holds[0].kind; // "tracked"
holds[0].said; // "6 tracked changes by Ann Teal are not decided."
const { found: wrong } = await check(done.file, { against: rules });
wrong; // []
```

## origin: which version a file was made from

A file comes back by mail, and nobody knows from which version it was made. `join` needs that one as its `base`.

```js
const which = await origin(done.file, [now, monday]);
which.index; // 1
which.sure; // true
```

## Good to know

- Any number of calls may run at once. The files opened last are held in memory, so the next call on one of them is quick;
  `forget()` lets go of them.
- `signal` in the options stops a call.
- An option that no call has, as `trackd`, is refused and not passed over.
- Old files (`.doc`, `.xls`, `.ppt`) are read once a converter of yours, as LibreOffice, has made them new: see `make`.
- The calls draw no pages. [`ao look`](../README.md#the-verbs) does, where LibreOffice or Office is installed.
