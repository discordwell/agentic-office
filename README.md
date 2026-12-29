# agentic-office

`ao` works beside an AI agent on Word files, workbooks, decks and PDFs. The agent writes them any way it likes.
`ao look` shows it a file as its reader sees it, and `ao check` names what a change lost or broke: a table that is
gone, words cut off, a total that no longer adds up. With the Claude Code plugin the check runs by itself, once, before
a turn ends that changed a document.

For many exact edits, tracked changes, forms and joining files, `ao open` lays a file out as a folder of plain text
files beside it. The agent edits those files with its own file tools. `ao save` writes the edits into the file, keeps
everything the agent did not change, and prints a receipt of what changed.

The repository holds `ao`, the skill that tells an agent how to use it, a second skill for making a document the way
you made the last one, and a Claude Code plugin that carries all three.
"agentic-office" is a working name.

## What a save does with each format

| Format         | What a save does                                                                                                                         |
| -------------- | ---------------------------------------------------------------------------------------------------------------------------------------- |
| Word (`.docx`) | Writes the edits as tracked changes when the file tracks changes or `--track` is given, else directly.                                   |
| Word form      | Makes, fills and ticks its fields, content controls and older form fields, and turns Restrict Editing on or off where it has no password. |
| Workbook       | Writes cells, rows, sheets, formulas and charts, then works out every formula again.                                                     |
| Deck (`.pptx`) | Writes slides with their text, tables, charts and notes, and draws the slides it changed where LibreOffice is installed.                 |
| PDF            | Fills form fields, writes notes, stamps pages, and changes printed words or adds a line of them, in the page's own font or one that holds the letters. A signed file gets one revision added after its own bytes, so its signed bytes stay. |
| PDF pages      | Moves pages, takes them out, turns them, adds blank ones or brings in other PDFs' pages, writing the file whole. A signed file's pages stay. |

Changes, comments and notes carry the name `--author` gives; with none, changes "Agent", comments "Author", notes no
name. `ao new` makes a new Word file (plain, in another
file's styles, or from a PDF's words), a workbook (empty, or of `.csv` lists) or a deck, and turns an old `.doc`,
`.xls` or `.ppt` into a file of today's form. A PDF cannot be made from nothing, and a printed word of one is changed
on its own line: no text moves to another line. A save that replaces or removes something in a PDF no signature covers writes the file whole, so
nothing replaced stays in it, and its receipt says so, or says which values an earlier revision keeps where the file
cannot be written whole; any other save adds one revision.

## The verbs

| Command                                             | What it does                                                                                                |
| --------------------------------------------------- | ----------------------------------------------------------------------------------------------------------- |
| `ao open <file>... [--fresh] [--track] [--author <n>]` | Lays each file out as the folder `<file>.ao/` beside it, and prints the folder's guide and as much of its text as one answer holds. |
| `ao save <file> [--track] [--author <n>] [--close]` | Writes the folder's edits into the file, and prints the receipt.                                            |
| `ao new <file> [--like <other>]`                    | Makes a new `.docx`, `.xlsx` or `.pptx`, a Word file or a deck in the look of another where `--like` names it, and lays it out as `open` does. |
| `ao new <file.pdf> --from <a.pdf> <b.pdf>...`       | Makes a PDF of those PDFs' pages in the order given, or of some of them: `"<a.pdf> · pages 1-2, 5"`.          |
| `ao new <file.pdf> --from <scan.jpg> <photo.png>...` | Makes a PDF of pictures, a page each in the order given: JPEG, PNG or TIFF, upright and whole, a JPEG's data as it is. |
| `ao new <file.pdf> --from "<talk.pptx> · <settings>"` | Draws a Word file, workbook or deck as PDF pages through LibreOffice, with print settings after `·`: a handout of 1 to 9 slides a page, notes pages, a workbook's sheets with wide ones fitted a page wide, a Word file with its changes accepted or marked. |
| `ao new <file.docx> --from <a.docx> <b.docx>... [--like <house.docx>]` | Joins Word files into one in the order given, each as it looks or all in the look of one more, on a new page with its own page set-up, headers, footers, notes and lists, and says what stays behind. |
| `ao new <file.docx> --from <file.pdf>`              | Makes a Word file of a PDF's words, headings, lists, tables and page set-up, and says what it did not carry. |
| `ao new <file.docx> --from <old.doc>`               | Makes a Word file of a `.doc`, `.rtf` or `.odt`, a workbook of an `.xls` or `.ods`, a deck of a `.ppt` or `.odp`, through LibreOffice, counts what stands in both files and names what differs. |
| `ao new <file.xlsx> --from <file.pdf>`              | Makes a workbook of a PDF's tables, a sheet each, with numbers and dates as values shown as printed, and names each cell it is not sure of. |
| `ao new <file.xlsx> --from <list.csv>...`           | Makes a workbook of `.csv` or `.tsv` lists, a sheet each: numbers and plain dates as such, codes and dates that read two ways as the words they are. |
| `ao new <list.csv> --from "<file.xlsx> · sheet <name>"` | Makes a `.csv` or `.tsv` of one sheet, its values in full or `as shown`, and names what a list cannot hold. |
| `ao undo <file>`                                    | Puts the file back as it was before the last save, up to a day after its folder was closed.                 |
| `ao bring <file.docx> <copy.docx>...`               | Brings other copies' tracked changes and comments into a Word file, each under its own author and date.     |
| `ao bring <file.pdf> <copy.pdf>...`                 | Brings other copies' notes and marks into a PDF, each with its author, dates, colour and place.            |
| `ao look <file> [--out <dir>] [--pages <3-5>]`      | Draws pages as PNG files: a PDF always, the other formats where LibreOffice is installed. `--zoom 2` draws them 2,000 pixels on the long side, not 1,000, and `--clean` leaves off the anchors drawn over a PDF's fields. |
| `ao look <file> --in office`                        | Draws them in the program a person on this Mac opens the file in: Word, Excel, PowerPoint, or Preview's engine for a PDF. |
| `ao find <file> <words>`                            | Names every place a Word file or a deck holds the words, its other parts and properties too.                |
| `ao check <file> [--against <old>]`                 | Names what a person would mind in the file as it is now against the file as it was, whatever program changed it: what is gone, no longer fits, is cut off or shows wrong. The file as it was is the one named, else as `ao open` found it. `--values` first stores what a workbook's formulas come to. It reads files with macros, templates and slide shows too (`.docm`, `.xltx`, `.ppsx`). |
| `ao close <file> [--discard] [--original <name>]`   | Removes the folder. It refuses while the folder holds edits that no save took, and once while the file still has faults that the session's own saves left in it, which it names. For `ao undo`, ao keeps the file as it was before each of its last saves for a day, beside its executable. `--original` leaves the file as it was given beside the new one, under that name. |
| `ao pending [--session <id>] [--saving]`            | Names each document the session worked on that `ao` saves now, or whose folder holds unsaved edits, and, once, the faults its saves left in a file. |
| `ao mcp`                                            | Serves `open`, `new`, `save`, `undo`, `bring`, `look`, `find`, `check` and `close` as MCP tools on stdin and stdout. |

`ao` with no arguments prints every option.

`ao open` and `ao new` take `--guide short` or `--guide full`, or `AO_GUIDE` set to one of them: `short` prints the
guide's facts without its advice, for an agent that knows the work, and `full` adds an example made of the file's own
lines, the steps one at a time and what to check, for one that does better shown how.

## What a save tells you

Each save prints a receipt. It says what changed, in the words a reader of the document would use. It names each
edited line it could not write, with why and what to write instead; the rest of the edits are written. It names
the parts of the file it proved unchanged. A Word file's receipt also names what Word will draw wrong that the save
made: words a row, text box or frame of a fixed height cuts off, a heading a page or section break leaves alone at
the foot of a page, and, where LibreOffice is installed, a table that a change of page size or margins splits over
two pages. A PDF's receipt also says that the signatures are kept and how many of the file's first bytes are as
they were. `ao undo` takes a save back.

## Install

The plugin's launcher takes the executable for macOS or Linux, on arm64 or x64. A release also has one for Windows
on x64, to run by hand; it is not yet tested on Windows.

### As a Claude Code plugin

```sh
claude plugin marketplace add discordwell/agentic-office
claude plugin install office@agentic-office
```

The plugin brings a skill of 60 words, `ao` on the Bash tool's PATH, and hooks. They run the check once before a turn
ends that changed a document, tell Claude at a request what you changed since its last turn or while that was at work,
and name what its work then took out of that. A turn goes on for a sure fault: a file its program does not open, an
error where a value belongs, a number its own rows no longer make, a day that is not its date's, a change of yours taken
out, or a PDF or a second file made in the turn that lacks what its document says by then. What else the check finds
stands beside your next request, or the one after where the look takes longer than that waits, and so do words of yours
that the work put in other ones and figures it set to a third one, as you may have asked for that. It is looked for once
the turn is over, so you do not wait for it, by a process that ends with the session at the latest. A small model's turn
waits for all of it, and goes on for that too, but not for words put in other ones, and once more for what is new in
what it then wrote. For all this the hooks copy documents at each request, at each turn's end and where one changed
around a command into `ao`'s own folder on your machine, readable by you alone: those in the folder Claude works in or
named by path in your request, and new ones that Claude put elsewhere and names in its reply, at most 100 a time (named,
changed by the last turn or written last), 10 over 5 MB, none over 50 MB. Once a session ended, its copies stay until
three days after its last turn, for the last ten sessions. Older ones, and those of a turn broken off, go at the latest
when another session gets a request or ends. `AO_COPIES=no` makes none. The pages `ao look` drew beside a document that
is not open go as the turn ends, unless Claude's reply names them. A turn also does not end while an `ao` save runs on a
document the session opened, saved or undid, nor, once, while such a document's folder holds edits no save took.

The hooks download nothing: where `ao` is not there yet, Claude is asked to run `ao check`, and that command fetches
it. The first time it runs, the plugin's launcher (`plugin/skills/office/scripts/ao`) downloads the executable for the
machine from this repository's release of the plugin's version, about 50 MB, and unpacks it with `gzip`. It checks the
executable's SHA-256 against the table that the plugin itself carries (`plugin/skills/office/scripts/release.txt`),
never against one it downloads, and runs nothing whose SHA-256 differs. It keeps the executable in the plugin's data
folder, else in `~/.cache/agentic-office`, else in a folder of its own under the temporary folder, whichever it can
write, and takes away those of older versions but for the last two.

The plugin also brings the skill `like-my-last-one`, for a letter, contract, résumé or report of a kind you have made
before: Claude looks for your earlier ones, starts from the closest, keeps your habits, and says what it could not find.
It is text alone and does not need `ao`.

### In Claude Desktop

The desktop app's Code tab runs Claude Code, so the plugin installs there as above.

Not yet tried in Cowork, which runs commands in a machine of its own: there the launcher's first download needs
`github.com` and `release-assets.githubusercontent.com`.

### As an MCP server for another client

Install the executable as below, then add it to the client's MCP settings:

```json
{ "mcpServers": { "ao": { "command": "/path/to/ao", "args": ["mcp"] } } }
```

The client edits the folder's files with its own file tools.

### As an executable

Each release has one executable a platform, compressed with gzip: `ao-darwin-arm64.gz`, `ao-darwin-x64.gz`,
`ao-linux-arm64.gz`, `ao-linux-x64.gz` and `ao-win32-x64.exe.gz`. `SHA256SUMS` names the compressed files. The
executable needs no Node.js. On Linux on x64, for example:

```sh
v=https://github.com/discordwell/agentic-office/releases/download/v0.1.60
curl -fL -O "$v/ao-linux-x64.gz" -O "$v/SHA256SUMS"
grep ' ao-linux-x64.gz$' SHA256SUMS | sha256sum -c
gzip -d ao-linux-x64.gz
mkdir -p ~/.local/bin && chmod +x ao-linux-x64 && mv ao-linux-x64 ~/.local/bin/ao
```

If `ao --help` then says the command is not found, add `~/.local/bin` to the PATH (`export PATH="$HOME/.local/bin:$PATH"`
in your shell's start-up file), or move the file to another folder on the PATH.

On macOS, check it with `shasum -a 256 -c` in place of `sha256sum -c`. The macOS executables are signed ad hoc, so
macOS runs one that `curl` downloaded; a file a browser downloaded is quarantined, and macOS opens it only after
`xattr -d com.apple.quarantine <file>`.

On Windows, download `ao-win32-x64.exe.gz` and `SHA256SUMS`. In the folder that holds them, this PowerShell prints
the file's SHA-256, to compare with its line in `SHA256SUMS`, and unpacks it to `ao.exe`:

```powershell
(Get-FileHash ao-win32-x64.exe.gz).Hash
$in = [IO.File]::OpenRead("$PWD/ao-win32-x64.exe.gz")
$gz = [IO.Compression.GZipStream]::new($in, [IO.Compression.CompressionMode]::Decompress)
$out = [IO.File]::Create("$PWD/ao.exe")
$gz.CopyTo($out); $out.Close(); $gz.Close()
```

### With Codex, by hand

Install the executable as `ao` on the PATH, as above. Then take `plugin/skills/office/` from a clone of this
repository (`git clone https://github.com/discordwell/agentic-office.git`) and copy it into the project's
`.agents/skills/office/`. Codex finds the skill there. The hooks are Claude Code's, so there the check does not run by
itself: ask for it in the project's `AGENTS.md`, as in "Run `ao check` on each document you changed before you finish."

### As a library

Each release also has the library package, `agentic-office-<version>.tgz`, listed in `SHA256SUMS`. It holds the
engine, the host on disk and `ao` as JavaScript with their type declarations, and needs Node.js but no executable.
It is not on the npm registry: install it from the release.

```sh
pnpm add https://github.com/discordwell/agentic-office/releases/download/v0.1.60/agentic-office-0.1.60.tgz
```

Each folder of the repository with a `package.json` is a subpath, named as its package is without the scope:
`agentic-office/types`, `agentic-office/contracts`, `agentic-office/service`, `agentic-office/runtime`,
`agentic-office/host/<file>`, `agentic-office/calls`, `agentic-office/cli/<file>`, and the kernel's `agentic-office/ids`,
`agentic-office/tools` and the rest. A subfolder with an `index.ts` is a subpath too: `agentic-office/service/ao`.
Any other file is reached by its path in the package's folder, a module by its `.js` name:
`agentic-office/service/src/core/starters/docx.js`. The test helpers (`agentic-office/testing`) and the bench
import vitest, fast-check, yauzl and saxes, which the package names as optional peers.

#### Files from a program

`agentic-office/calls` reads and changes a file that a program holds as bytes, and cuts small files from a long one. It
writes nothing to disk and starts no process, and any number of calls may run at once. The few files opened last stay in
memory, so a call on the bytes of one before, or on those it gave back, takes a part of the time; no answer depends on
it, and `forget()` lets go of them.

Every call takes a `signal` in its options, the last argument, and is refused with the code `stopped` as soon as that is
aborted; nothing of it is kept, and the same call made again gives the answer. So that a signal can come, a call lets
the program's event loop turn while it works. In a Word file that is about every tenth of a second, however long the
file; in a very large workbook, deck or PDF one step can take seconds.

```js
const stop = new AbortController();
button.onclick = () => stop.abort();
const found = await read(file, { signal: stop.signal });
```

A slip in what a call is asked is not passed over: an option that no call has, as `trackd` for `tracked`, is refused with
those there are, as `options_unread`, and so is one of another kind, as `"no"` for `false`. An option of another call may
stand there, so one set of options can go with all of them. `make` refuses a slip in what it is to make as `ask_unread`,
and an edit that is none is `edit_unread`.

Every edit of a `change` is done or refused. The words it brings stand where it put them in the file given back; were they
to stand nowhere there, or in another line, the edit is refused as `words_lost`, and `refused[0].words` has the words. An
edit that asks for what the file has already is told in a note, `nothing_to_change`.

An Office file keeps a small picture of its first page and, among its properties, the list of its titles: the headings, the
sheets or the slides. A file that `change`, `join` or `make` gives back has no such picture, which would show the page as it
was, and its list has the titles it has now, as Office makes both anew when it saves.

The format is found from the bytes, and `format` in the answer says it: `"word"`, `"workbook"`, `"deck"` or `"pdf"`.
`Line`, `Edit`, `Change` and `Facts` differ by it over a common part. Files with macros, templates and slide shows
(`.docm`, `.dotx`, `.xlsm`, `.ppsx` and the like) are read and changed as the others, keep their kind and their macros,
and `facts.macros` says that they hold some. A note, `macros_stay`, names what the macros of a workbook may name otherwise
now, as a sheet that has another name.

##### Word files

```js
import { readFile, writeFile } from "node:fs/promises";
import { change, cut, read } from "agentic-office/calls";

const file = await readFile("rules.docx");
const found = await read(file, { find: "booked" });
if (!found.ok) throw new Error(found.refused[0].said);

const { line } = found.lines[0]; // its text: "- ⟨2.⟩ A boat is booked a day before."
const done = await change(
  file,
  [
    { line, text: "- A boat is booked two days before." },
    { after: line, text: "- Life jackets are worn." },
  ],
  { author: "Ann Teal", tracked: true },
);
if (!done.ok) throw new Error(done.refused[0].said);

await writeFile("rules.docx", done.file);
for (const c of done.changes) console.log(c.kind, c.now, c.followed ? "(follows)" : "");
// text - ⟨2.⟩ A boat is booked two days before.
// added - ⟨3.⟩ Life jackets are worn.
// text A lost key is paid for as clause ⟦field REF: "4"⟧ says. (follows)
```

`read` gives the file's lines and what is known of it: whether it tracks changes, how it is locked, whether it is signed,
its language and its sections. A line has a name for `change`, Word's own paragraph id where the file has one, its text
as `ao open` writes it, and the changes pending in it. While a clause is struck and nobody has accepted that, Word still
counts it: `numberNow` is then the number Word shows before a line, and its text has the one it will have. `partName`
and `at` say where it stands in the file's XML: `at` is the number of its paragraph among all `w:p` elements of that
part, from 0. A change has them too, and `oldAt`, its place in the file given. The names hold for the bytes read: after a
change, read the new file.

An edit of the text is one of `{ line, text }`, `{ after: line, text }`, `{ find, text }`, `{ remove: line }`,
`{ move: line, after: line }`, `{ accept: id }` and `{ reject: id }`; the ids are those of the pending changes. `move` puts a paragraph, an item, a row or a
whole table after another line, with its comments and fields and with the words another edit gives it, and `after: null`
puts it first; it is one change of the kind `moved`, which one `reject` takes back. A table whose
rows differ in length or have joined cells takes a column by its number: `{ columnAfter: line, column: 2, values }` puts one
after the second, with the words of each row's new cell, or null for a row that takes none, and
`{ removeColumn: line, column: 2 }` takes the second out; a cell joined over that place grows or shrinks. The numbers and
`values` go by the table as `read` gave it, whatever else the call does to its rows. Tracked, a column put in or taken out
while another one of the table is pending is decided with that one, and a note, `decided_together`, says so. The answer lists each change with the line before and after it, the ids of its
revisions in the file, and which edit asked for it. The last one above follows from the others: the clause it names has
the number 4 now. Word tracks no change of a link's address, a tick, an alt text, a picture's size or a chart: a note, `not_tracked`, says where a
`reject` leaves one as it was written.

`{ find, text }` changes words by themselves, with no line to name and nothing of the rest to give again:

```js
await change(file, [{ find: "booked a day before", text: "booked two days before" }], { author: "Ann Teal" });
```

The words must stand in one place of the file, or of the `part` the edit names. They are found through bold and links, by
what a field shows, and with straight quotes for curly ones. The new words look as those they replace. Where the words
stand in several places the call is refused with the code `words_in_places`: `lines` has the lines, and the sentence
names longer words that stand in one. Where they stand in none the code is `words_not_found`, and `lines` has the nearest.

A line that a tracked change strikes to its end is not among the lines, as the letter no longer says it. Whoever shows the
file with its tracked changes asks for those too:

```js
const { lines } = await read(file, { struck: true });
for (const l of lines) if (l.struck) console.log(l.text, l.pending[0].author, l.pending[0].date);
```

Such a line stands at its place, with the text and the name it had, and `pending` says who struck it and when. So does a row,
a table, a line at the place that a tracked move takes it from, and the text of a note whose sign is struck. The other lines
are as they are without `struck`: one struck in part is among them, and what is told of a struck line on the line beside it
is told there still. Where lines read alike and the one that stays has the name now that the struck one had, the struck one
has another. Only the struck lines are laid out for it, so in a long file it takes little longer than `read` without.

Two versions of such a file are paired by these names. Of a line whose strike was accepted `change` and `compare` say that it
is `removed`, of one whose strike was refused that it is `added`, both with its name in the older file as `oldLine`, and of
one that waits to go again, as after an undo, that it is `added`. All three have `struck: true`: whoever shows no struck lines
passes over them. `renamed`, in the answer of `compare`, has the struck lines too that the newer file calls otherwise. `cut`
takes the name of a struck line as any other.

A line has its comments too: who wrote each and when, its words, the words of the line it stands on, whether it is
settled, and its answers in order. They have ids of their own, which hold in the file given back as well.

```js
const [line] = found.lines;
await change(
  file,
  [
    { comment: line.line, on: "a day", text: "Is a day enough?" }, // without `on`, on the whole line, or a row's first cell
    { answer: "cmt:3", text: "It is, in winter." },
    { settle: "cmt:3" }, // and { reopen: "cmt:3" }
    { reword: "cmt:7", text: "Two days, please." }, // a comment or an answer of the call's own author
    { uncomment: "cmt:8" }, // with its answers, or an answer alone
  ],
  { author: "Ann Teal" },
);
```

Where the line holds the words of `on` more than once, `nth` says which are meant, from 1. The other edits of a call are
made first, so `on` names the words as they leave them. Word tracks no change of a comment. An edit of a line leaves its
comments on the words they stood on; a comment that goes with its line is in `changes` as `uncommented`, with `followed`.

The fields of a form stand on the lines too, content controls and older form fields alike, those in a cell, a head, a
note or a text box as well. A field has the name its maker gave it, its kind (`words`, `choice`, `tick`, `date`, `number`
or `picture`), what it holds, or the hint it shows while nobody has filled it in, the choices of a list, and whether it is
`open` to a value.

```js
const fields = found.lines.flatMap((line) => line.fields);
const id = (name) => fields.find((field) => field.name === name).id;
await change(
  file,
  [
    { field: id("Tenant"), value: "Tove Berg" }, // "" empties it, and it shows its hint again
    { field: id("Berth"), value: "South" }, // one of its `choices`
    { field: id("Start"), value: "2027-05-03" }, // written in the field's own `pattern`: "3 May 2027"
    { field: id("Rent"), value: 1234.5 }, // "1.234,50" where its pattern is #.##0,00
    { field: id("Power"), value: true },
  ],
  { author: "Ann Teal" },
);
```

A value that the field does not take is refused with what it takes. Its line's text is changed with it, and that is the
change the answer tells. Word tracks no tick and no choice of an older list: a note, `not_tracked`, says so.

A field can be `tied` to data the file keeps beside its text: its own title or company, or an element of an XML part that
another program wrote. Word goes by that data as it opens the file. So `read` gives what the data holds as the field's
value, and in `shows` the words the text has still where they differ. A new value goes into the data and into every field
tied to the same place, in the text, the heads and the notes; the lines of those others are changes with `followed`, and a
rejection takes the data back too. Where the path to the data is one that ao does not read, the words change alone, and a
note, `data_unread`, says so.

A form can have a part that stands once for each thing it lists, as a table's row for each boat: Word's repeating section.
`facts.repeats` has each with its items from the top, the lines that show them and the ids of their fields.

```js
const [boats] = found.facts.repeats; // { id, name: "Boats", items: [{ id, lines, fields }, …], open }
await change(
  file,
  [
    { itemAfter: boats.items.at(-1).id, values: { Boat: "Gull", Berth: 9 } }, // one more, like that one
    { removeItem: boats.items[0].id },
  ],
  { author: "Ann Teal" },
);
```

A new item has the words of the one it is like, and its fields are empty but for `values`, which go by the fields' names,
whatever their case and spaces. A picture or a figure in a field, which no value can empty, comes along as it is, and a note,
`item_kept`, names the field. Several after one item stand in the order given. A section keeps one item at least. One
that its maker locked, or whose items the file keeps as data beside the text, is not `open`.

`facts.places` has what is still to be filled in, once for each name and mark: a field of a form that holds nothing, a
merge field, and the marks that people type, as `[Client]`, `«Client»`, `<<Client>>`, `{{Client}}`, `{Client}` and a row of
dots, which goes by the words before it. Square brackets are often words: `sure` is false for `[sic]` and for a clause as
`[and any guest]`, and who calls decides.

```js
found.facts.places[0]; // { name: "Client", place: "typed", mark: "[Client]", sure: true, open: true, count: 5, lines: […] }
await change(
  file,
  [
    { place: "Client", value: "Tove Berg" }, // every place of that name, whatever its brackets, in the look of its mark
    { place: "Start", value: { date: "2027-05-03" } }, // as the field's pattern or the document writes a day
    { place: "[Yard]", value: "Alder Quay", line }, // of this mark alone, and on this line alone
    { place: "[●]", value: "5 per cent", nth: 2 }, // the second of several that nothing tells apart
  ],
  { author: "Ann Teal" },
);
```

The text of an edit is in the same notation as the lines of `read`. Words that a person typed go through `plain` first,
which writes them so that they read as those words: `{ after: line, text: plain("12. March is a Friday") }` adds a
paragraph and no item 12, and `` `- ${plain("5 * 3")}` `` an item with two figures and a star. It takes the words of one
line. A straight quote is written as the document has its own.

`words` is the way back: `words(line.text)` is a line of a Word file as a person sees it, without marker, number, looks and
backslashes, and `words(plain(typed))` is what was typed. Two cells of a row stand a tab apart, two paragraphs of a cell
a line's end. A field, a link and a control are the words they show, and a picture has none. The lines of a deck have
their `words` beside their text.

A line has its pictures too: an id, the alt text, the size in points, and whether the picture floats beside the text. An
edit puts in a new one or changes one the file has:

```js
await change(file, [
  { after: line, picture: { file: await readFile("quay.png"), alt: "The quay from the north", width: 300 } },
  { picture: found.lines[4].pictures[0].id, width: 200 },
], { author: "Ann Teal" });
```

A picture is a PNG, a JPEG, a GIF or a TIFF, or an SVG with a PNG of it as `png`. It stands in a paragraph of its own, no
wider than the text column. Of a picture the file has, `width`, `height`, `file` and `alt` change what each names: one
side of its size follows the other, and another file takes the same frame, whole. To move a picture, take its line out
with `remove` and put its text in after another line; one that floats goes with the line it stands beside, so both are taken
out and put in. Pictures inside a text box, a content control or a field are not among a line's.

A picture that is a chart has its figures among the line's `charts`, under the same id: a title, a `kind` such as "column"
or "line", the names of its categories, and a value of each series for each category. An edit gives it others:

```js
const [chart] = found.lines[6].charts;
chart.categories; // ["Spring", "Summer", "Autumn"]
chart.series; // [{ name: "North", values: [120, 180, 90] }, { name: "South", values: [60, 75, null] }]

await change(file, [
  {
    chart: chart.id,
    categories: [...chart.categories, "Winter"],
    series: [{ name: "North", values: [135, 180, 90, 30] }, { name: "South", values: [60, 75, 40, 10] }],
  },
], { author: "Ann Teal" });
// its change: { kind: "format", what: 'chart "Boats": 3 → 4 categories · Winter added · North Spring 120 → 135 · …', … }
```

`title`, `categories` and `series` each take the place of what the chart had, on the page and in the workbook that "Edit
Data" opens in Word, and what is left out stays. `series` is every series the chart then draws. One keeps its look by its
name, or under a new name by its place, and one more takes the look of the one before it, in the next colour. `title: null` takes the title off.
What is drawn at one category alone, as a column in a colour of its own or a label, goes with the category by its name; a
note says what stays: words that somebody typed (`chart_labels_left`), or error bars and trend lines, which go by place
(`chart_by_place`). The points of a scatter have an `x` each and no categories. Where a chart's workbook is not in the
file, the page alone changes and a note, `chart_no_workbook`, says so. Words that are out of the chart and stand in its
alternative text still are in a note, `words_left`.

The workbook behind a chart, which "Edit Data" opens, can be a whole one that somebody pasted the chart from. A cell in it
that says only a name which went out of the chart gets the new one too, on every sheet, unless it heads a table or a formula
has the name in it, as figures would change. Where the name stands still, a note, `in_chart_book`, has the `words` and the
`cells`, and `check` finds it with `against`. `{ chart: chart.id, trim: true }`, alone or with the fields above, takes out all
that the chart is not drawn from: other sheets, cells, names, comments, properties and links; what went is in the note
`chart_trimmed`. All of this holds for the charts of a deck as well. `readOnly` says why a chart takes no other figures,
as a waterfall.

`facts.sections` says of each section its paper, margins, columns and page numbers, and which headers and footers its
pages show. An edit names a section by its place, from 1:

```js
await change(file, [
  { head: "footer", text: "[centered] Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧" },
  { head: "header", pages: "first", text: "Harbour office" },
  { section: 1, page: { paper: "A4", margins: { left: 60, right: 60 } } },
  { before: line, section: { orientation: "landscape" } },
], { author: "Ann Teal" });
```

`head` makes a header or footer where the pages show none of their own, for the whole file, for its first or its even
pages (`pages`), or for one section (`section`); what every other page shows stays. One that is there has its lines among
the file's, and is changed as they are. `before` starts a new section at a line, with the page given. A table or picture
that is wider than its page's text afterwards keeps its width, and a note, `too_wide`, names its line.

`facts.styles` gives the paragraph styles the file's lines have, each with its look: font, size, colour, spacing, indents,
border and fill. A line says which one it has.

```js
await change(file, [
  { style: "Heading 1", look: { size: 20, color: "1F3864" } },
  { newStyle: "Side note", like: "Normal", look: { italic: true, left: 36 } },
  { lines: [line], style: "Side note" },
], { author: "Ann Teal" });
```

A look changes in what is given, for every line that has the style, and the answer names each style that changed, those
based on it too. The text of an edit can name a new style in the same call: `[Side note] Ring twice.` Word tracks no change of a
style, only that a line has another.

A caption, and a list of the headings or of the captions with one label, go after a line or before one:

```js
await change(file, [
  { after: picture, caption: "The quay from the north" }, // Figure 1: The quay from the north
  { before: first, contents: { levels: 2, title: "Contents" } },
  { before: first, contents: { of: "Figure", title: "Figures" } },
], { author: "Ann Teal" });
```

Both look as the file's own do, else as Word's. A caption with no `label` is a "Table" beside a table and a "Figure"
beside a picture, or what the file calls such things. The captions after a new one get their next numbers, and so do the
references to them; the note `captions_typed` names those whose number is typed, which nothing counts. A list is written
after the other edits of its call and takes in what they made. An entry has its heading's number, its words and a link,
and no page number, which only a program that draws the pages knows: Word asks on opening whether to update the fields
and then fills them in, as F9 in the list does. The note `pages_unknown` says so, and `entry_short` names a heading that
holds more than an entry does, as an equation. A list that the file has is not made twice. One that no longer shows what
it lists is named by a note, `contents_left`; `onlyAsked: false` brings it up to date with the edits of a call. The
pending changes that hold the begin and the end of a tracked list are one, by one id, on each of its lines.

A program that has drawn the file gives the lists their page numbers. `pages` has the place of the page, from 1, that a
line is drawn on, by its `line` or its `para`, and the list shows the number that this page has there:

```js
const pages = { [quays]: 3, [sheds]: 3, [cranes]: 7 }; // every line, or the headings and the first line of each section
await change(file, [{ refresh: "contents", pages }], { author: "Ann Teal" });
```

The lists take in what changed in the file too. A number that `pages` does not prove is not written, and the note
`pages_unknown` names its heading. A list whose numbers are all given asks Word for no update on opening. A list that ao
or Word put in a frame of its own is one line, and the `what` of its change says which entries and numbers are others.

A footnote or an endnote, the first of a file too, is an edit of its own. Its mark goes after the words `on` of the line,
as the other edits leave them, or after all its words, and Word's numbers count on from it. It looks as most notes of
the file do:

```js
await change(file, [
  { footnote: line, on: "a day", text: "In *winter*, two." },
  { endnote: line, text: "Agreed in May." }, // a line of text a paragraph
], { author: "Ann Teal" });
```

The words of a note have a line among the file's, "[^1]: In *winter*, two.", and are changed there as any others. A note
goes when its mark is left out of the line it stands on, or its first line is taken out. A paragraph is not added to a
note that is there: a new note takes its place.

An edit that cannot be made refuses the whole call, and the answer says which edit, with a code and a sentence. With
`allOrNothing: false` the others are written. With `onlyAsked: false` a call also does what `ao save` does for an agent
beside its edits, such as keeping a caption on the page of its table. A file of another kind answers with the code
`format_not_served`.

`cut` makes a small, whole Word file of some lines of a long one, for a program that shows or changes only those:

```js
const some = await cut(done.file, done.changes.flatMap((c) => (c.now === null || c.line === null ? [] : [c.line])));
if (!some.ok) throw new Error(some.refused[0].said);

await writeFile("changed.docx", some.file); // about 30 KB of a contract of 700 pages
some.places.blocks[0]; // { partName: "/word/document.xml", at: 412, cutAt: 0, count: 1 }
```

A program that shows the file itself, and has not read it here, names a line by where it stands: by Word's id of its
paragraph or row, or by the paragraph's number among the `w:p` elements of its part, from 0. Without `partName` that is
the body:

```js
await cut(file, [{ partName: "/word/document.xml", para: "1A2B3C4D" }, { at: 412 }, { partName: "/word/header1.xml", at: 0 }]);
```

The file need not be open for that: of a contract of 700 pages that was not read before, a cut by place takes a fifth of
a second, and one of a file held open a twentieth.

The lines look and read there as in the long file: with their styles, fonts, pictures, notes, comments and tracked changes,
a list going on at its number, each on the paper of its section. A row brings its whole table, a note the line its mark
is on, and a line of a header or footer in that header or footer. The markup of each paragraph stays as it
is, and so do the ids in it. `places` is plain data that says where each stands: the number of its first paragraph in the
long file (`at`) and in the cut (`cutAt`), and how many it has. What the cut needs beside them, such as a paragraph that
ends a section, is in no place. Where a cut leaves out items of a list between two that it has, those after the gap are
in a list of their own, and `places.lists` names the list of the long file. A reference to a clause that is not in the cut
shows the number it has; a program that works such fields out anew as it draws, as LibreOffice does, finds none there.

The small file has the styles that its lines use. An editor that offers others names them, as a person sees them, or by
their ids: `cut(file, lines, { styles: ["Heading 1", "Heading 2"] })`, or `styles: "all"`. A name that the file has no
style of has a note, `style_unknown`.

##### Workbooks

`read` gives the lines of each sheet as `ao open` writes them, for an agent, and the same cells as data, for a program:

```js
const file = await readFile("hires.xlsx");
const found = await read(file, { part: "Hires" }); // or "Hires!A1:D20"; with none, the whole workbook
if (!found.ok || found.format !== "workbook") throw new Error("no workbook");

found.lines.find((l) => l.line === "Hires!3:3").text; // "3 | Gig 4 | 2027-04-04 | 3 | 27 | → 81"
found.cells.find((c) => c.cell === "B3"); // { sheet: "Hires", cell: "B3", value: { date: "2027-04-04" }, shown: "4 Apr", formula: null, comments: [] }
found.lists[0].headings.map((h) => h.text); // ["Boat", "Day", "Hours", "Fee", "Total"]
```

With a `part`, `lines` are those that touch it, the one that heads its list among them, and `cells` those of its rows. A few
rows of a list of 200,000 are read in some seconds the first time, and at once while the file is held.

An empty column parts two lists, as in Excel, also where one of them has a single column. They stay one list in `lists`
where a sort of the one would make something say another thing: a formula that reads across the empty column in its own
row or looks a row up on both sides, a filter, a rule for a row, a name, a chart or a pivot table over both. So does a
table laid out with empty columns between its own: names or days, and past each empty column figures that end on the same
row.

A line's name is its address in Excel's notation, so a program can name a cell it has not read. Edits come by line, as
with a Word file, and by address, with values:

```js
const done = await change(
  file,
  [
    { line: "Hires!3:3", text: "3 | Gig 4 | 2027-04-04 | 5 | 27 | → 81" },
    { cell: "Hires!D2", value: 30 },
    { rows: [{ Boat: "Gig 7", Day: { date: "2027-04-08" }, Hours: 2, Fee: 27 }], into: "Hires" },
  ],
  { author: "Ann Teal" },
);
if (!done.ok) throw new Error(done.refused[0].said);

await writeFile("hires.xlsx", done.file);
for (const c of done.changes) console.log(c.kind, `${c.was} ⇒ ${c.now}`, c.followed ? "(follows)" : "");
// text D2: 27 ⇒ D2: 30
// text E2: =C2*D2 → 54 ⇒ E2: =C2*D2 → 60 (follows)
// text C3: 3 ⇒ C3: 5
// text E3: =C3*D3 → 81 ⇒ E3: =C3*D3 → 135 (follows)
// added null ⇒ 5 | Gig 7 | 2027-04-08 | 2 | 27 | → 54
// text E6: =SUM(E2:E4) → 153.5 ⇒ E7: =SUM(E2:E5) → 267.5 (follows)
```

| Edit | What it does |
| ---- | ------------ |
| `{ line, text }`, `{ after, text }`, `{ remove }` | As in a Word file. `remove` takes any address too: cells are emptied, `"Hires!5:7"` and `"Hires!C:C"` go whole, `"Hires"` is the sheet. |
| `{ remove, breaks: true }` | Rows, columns or a sheet out though formulas read them, which is refused without that word. It is done as Excel does it: `#REF!` where a formula, a name, a rule or a chart named what went, and ranges that keep some of their cells shorter. The note `references_broken` says which they are and what they said. `{ removeDoubles, by }` takes the word too. |
| `{ into, text, part }` | Lines put into a sheet wherever their addresses say: `"B9: 12"`, `"insert 2 rows after 14"`, `"sort by Fee, largest first"`; with `part: "looks"`, `"rules"` or `"charts"`, lines of those. |
| `{ cell, value }`, `{ cell, formula }` | One cell. A string is words, whatever they look like; a day is `{ date: "2027-04-08" }`; `null` empties. |
| `{ cell, comment }`, `{ answer, text }` | A comment by the call's `author`, and an answer to the one on a cell, `{ answer: "Hires!B3", text: "Done" }`, which stays as it is. Every word stands under the name of whoever wrote it: over their own comment an author writes other words, and its answers stay; another person's goes for the new one, and the note `comment_replaced` says whose it was and what it said. An answer is a reply in a thread, and in a note, which has none, a paragraph under its writer's name. |
| `{ cell, typed }` | What a person typed, as the Excel of their `country` takes it: `"08.04.2027"`, `"1.234,50"`, `"12,5 %"`. |
| `{ cells, values }`, `{ cells, formula }` | A range: an array for each row, or one formula filled over it as Excel fills it. |
| `{ rows, into }`, `{ rows, after }` | New rows by the list's headings, or in the order of its columns, at the end of a list or under one row. Formula columns fill themselves, and totals, tables and names take the rows in. Of two lists side by side only the one the row goes into gives it formulas, looks and rules, and the change says which: `list: "Hires!A1:E9"`; under a row of both, `after` takes the one that has a column for each value. |
| `{ rows, into, once }`, `{ removeDoubles, by }` | Only rows the list does not have yet, told apart by the headings in `once`; or doubles taken out. A note says where the other one stands and what only the one left out held. |
| `{ sort, by }`, `{ filter, off }`, `{ choices, of }`, `{ table, over }` | A list in another order, its filter buttons, the words that may be typed into cells, a table made or sized. |
| `{ takes, of }` | What else may be typed into cells: `{ takes: { whole: { from: 1, to: 9 } }, of: "Hires!C2:C40" }`, and so `number`, `date` (`"2027-01-01"`), `time` (`"08:30"`) and `length` of a text, with both bounds or one, or `{ formula: "=COUNTIF(B:B,B2)=1" }`. A bound may be a cell, `"=$F$1"`. It takes the words that `read` has for a rule as well, `"a whole number between 1 and 9"`; `null` takes the rule off. `hint` and `error`, here and with `choices`, are what Excel says beside the cell, and stay where they are left out. What stands in the cells stays: `check` with `against` names those that a new rule does not take. |
| `{ copy, to }`, `{ move, to }` | Cells with their looks. Formulas are copied by their distance. Cells that move are cut as in Excel: formulas, names, rules and charts that read them read them where they go, and on their own sheet comments, links, rules, joined cells and a whole table go along. |
| `{ width, of }`, `{ height, of }`, `{ hide }`, `{ show }`, `{ freeze }` | Whole rows, columns and sheets, and the panes that stay in view. |
| `{ name, refers }` | A name for cells or a formula: `{ name: "Rate", refers: "=0.19" }`, `{ name: "Fees", refers: "Hires!D2:D40" }`. Its cells are fixed ones, with or without `$`; `null` takes a name out that nothing reads. |
| `{ addSheet, after, copyOf, empty }`, `{ renameSheet, to }`, `{ moveSheet, after }` | A new sheet, or a copy of one; another name or place for one. |

Every formula that reads a changed cell is worked out again. The answer lists each cell whose value is another one now,
also where only a formula changed it, each row, column and sheet put in or taken out, and each look, rule, chart and
name that changed. `held` and `holds` are the cells' data before and after. A formula left with no value has the reason
in `empty`; Excel works it out as it opens the file. One that nothing changed for keeps its value, also where ao cannot
work it out, and the note `value_unsure` names one of which ao cannot tell what it reads. One that a script left with no
value gets it. A width set by hand stays as it is, and a new row is as high as the one above it.

A formula may fill several cells, as `=UNIQUE(B2:B9)` does: each of them is told, and it takes more or fewer of them as what
it reads changes. A value written where its answer lies makes it `#SPILL!`, as in Excel.

A pivot table goes with its list: what it counts grows and shrinks with the rows, and the file asks Excel to bring it up to
date as it opens. Until then it shows the old figures, which the note `pivot_older` and `facts.pivots` say. On a protected
sheet the cells that its owner left open are written, and any other is refused.

A formula into another workbook, `=[Rates.xlsx]Rates!B2*2`, is worked out from the values that the file remembers of it.
With that workbook handed in, `books: { "Rates.xlsx": bytes }` among the options, the file remembers it as it is now, and
every formula that reads it follows, also with no edit; a formula may then read any cell of it.

A program that wants one list and no lines asks for it: `read(file, { list: "Hires", where: { Boat: "Gig 1" } })` gives
its `rows`, each with its values by heading, and how many it `found`; `from` and `count` take some of them.

A workbook does not say whose Excel it is for. `country` does, the two letters of a person's country: formulas then read
and write words by its habits, `shown` is what that person sees, and a line may hold words as they type them. Values and
the lines of `read` are the same everywhere. `now` and `timeZone` say which day `TODAY()` is; `read` works out what counts
by the day where it is given a `now`, and `change(file, [], { author, now, country })` gives the file back with every
formula worked out for that day and that country, and nothing else of it changed. `compare` and `join` take a `country`
too, and `join` a `now`.

```js
const there = { author: "Jana Kurz", country: "DE", now: new Date(), timeZone: "Europe/Berlin" };
const typed = await change(file, [{ cell: "Hires!D3", typed: "27,50" }, { cell: "Hires!G1", formula: '=TEXT(B3,"TT.MM.JJJJ")' }], there);
if (!typed.ok) throw new Error(typed.refused[0].said);

typed.changes.map((c) => c.holds[0]?.shown); // ["04.04.2027", "27,5", "82,5", …]
```

##### Decks

```js
const file = await readFile("club.pptx");
const deck = await read(file);
if (!deck.ok || deck.format !== "deck") throw new Error("no deck");

deck.facts.slides[1]; // { line: "b66hmv", slide: 2, slideId: 257, title: "What changes", layout: "Title and Content", … }
const on = (slide) => deck.lines.filter((l) => l.slide === slide);
const [slide, title, body, fees] = on(2);
title.text; // "title · x 0.50 y 0.30 w 9.00 h 1.25: What changes"
title.shape; // 2, the id of its shape in the file
fees.text; // "• Fees rise by 3%"
const table = on(3).filter((l) => l.kind === "row");
table[1].cells; // [{ cell: "ktsb0p", text: "Gig" }, { cell: "fgsqbd", text: "120" }, …]
const chart = on(4).find((l) => l.chart);
chart.chart.series; // [{ name: "Boats", values: [12, 30, 44] }, …]

const done = await change(
  file,
  [
    { line: fees.line, text: "• Fees rise by **4%**" },
    { after: fees.line, text: "• The slip stays free" },
    { line: title.line, words: "What changes in May" },
    { cell: table[1].cells[1].cell, value: "125" },
    { chart: chart.line, series: [{ name: "Boats", values: [12, 30, 51] }, chart.chart.series[1]] },
    { like: slide.line, after: slide.line, edits: [{ line: title.line, words: "What stays" }] },
  ],
  { author: "Ann Teal" },
);
if (!done.ok) throw new Error(done.refused[0].said);
await writeFile("club.pptx", done.file);
```

A line of a deck stands on a slide (`slide`, from 1; `slideId`, the file's own id of it) or in its notes, and in a shape
(`shape`, the file's id of it). `{ slide: 3 }` reads one slide's lines alone. In a line's text the places are in inches,
as `ao open` writes them; `box` gives them in points, `[x, y, width, height]` from the slide's top left corner, and
`{ line, box }` sets them. `words` are a line's words as they are read, with no marks and no bullet.

Lines are edited as in a Word file. Where a program has data and no line, it gives that: `{ line, words }`,
`{ cell, value }`, a chart's figures, a picture's bytes, a slide like another one with `edits` that name the lines of the
one it is like. `{ move: line, after: line }` moves a slide, a box, a row or a paragraph. `{ slide, hidden: true }` hides
a slide, `{ slide, layout }` gives it another layout, and `{ move: slide, section }` puts it last in a section.
`{ after: null, text }` puts a new slide first of all, also in a deck that has none yet.

`{ find, text }` changes words that stand once in the deck, with no line named, as in a Word file: in a point, a title, a
cell, the notes, a chart's title and the names in it, or in what a master draws on many slides. `{ find: "£90", text: "£95" }`
changes that cell and nothing else. `part`, "slide" or "notes", seeks in one of the two alone. Words that stand in several
places are refused as `words_in_places` with their `lines`, and words that stand in none as `words_not_found` with the
nearest.

`words` are plain. The words that stay keep their bold, their links and their fields, and new ones take the look of those
they stand for. A chart whose figures cannot be written says why in `chart.readOnly`. One whose figures come from a workbook
elsewhere names it in `chart.source`, and `{ chart, workbook }` takes them anew from that workbook's bytes. The alternative
text that ao gives a chart, "Column chart of Boats a month", follows its title and its kind; one that a person worded stays,
and where it has words that the chart says no more, a note, `words_left`, names the line and the `words`. `{ chart, trim: true }`
takes out of the workbook behind a chart what the chart does not draw, as in a Word file. A cell joined
to another one names that one in `joinedTo`. The words in a SmartArt diagram stand under its box, a line for each of its shapes, and
`{ line, words }` changes them in the diagram and in the picture of it that viewers show.

What stands on many slides by their master or a layout, as a club's name or a stamp, is in `facts.masters`, with the
slides that show it. An edit names it as a line: `{ line, words }`, `{ line, box }` and `{ remove }`.

A comment stands in `comments` on the line of its box or its slide, with its answers:

```js
const { lines } = await read(file);
const asked = lines.find((l) => l.comments !== undefined);
const [first] = asked.comments; // { id: "{62918E78-…}", author: "Karl Wren", date: "2027-05-04T09:00:00.000", text: "Is this agreed?", settled: false, answers: [] }
await change(file, [{ answer: first.id, text: "Since May" }, { settle: first.id }, { comment: title.line, text: "Too long?" }], { author: "Ann Teal" });
```

`{ reopen }` opens one again and `{ uncomment }` takes it out with its answers. New comments are of the kind the deck has,
else of the kind that PowerPoint writes since 2021. The older kind stands on its slide and is answered, but not settled.

Two edits that contradict one another, as a cell's value and the end of its row, are refused in either order.

With `onlyAsked`, as it is unless a call says otherwise, no box, column, row or text size changes that no edit names.

A program hears what does not fit on a slide without looking at one. `read(file, { fits: true })` gives `fits` on the line of
a box where something is wrong with how it stands: its words need more room than it has, it stands over another's words, or
part of it lies off the slide. The lengths are in points, and `said` has it in words, with what mends it where ao knows:

```js
const long = await change(file, [{ after: fees.line, text: twelveMorePoints }], { author: "Ann Teal" });
long.notes[0]; // { code: "words_over", line: "v85c5y", slide: 2, said: "Slide 2, content v85c5y: overflows by 3.10 in (needs 8.00 in): …" }

const { lines } = await read(long.file, { fits: true });
lines.find((l) => l.fits).fits;
// { over: { by: 223.2, needs: 576 }, said: "Overflows by 3.10 in (needs 8.00 in): move its last 6 paragraphs to another slide to keep its words inside." }
// another box may have { covers: [{ line: "v85c5y", wide: 113.6, high: 21.6 }], said } or { outside: { side: "right", by: 36, wholly: false }, said }
```

The `notes` of `change` and `join` tell what is new of it by that call, as `words_over`, `box_covers` and `off_slide`, each
with its line and its slide: of what was so before nothing is said, in a join of what either side had. `check` finds all of
it, and with `against` what is new since. What is meant is not told: a caption on a picture, words on a card, a badge on
its edge, a shape without words that runs off the slide; nor are words that run past a box nobody sees onto empty slide.
Where the file names a face whose widths ao does not know, only words that run over in any face are told, with "about".
Upright words and what a master draws are not measured. `read` measures the slides for it, which is why it is asked for.

##### PDFs

A PDF has pages and places, so its lines and its edits say where on a page they are.

```js
const file = await readFile("mooring.pdf");
const pdf = await read(file);
if (!pdf.ok || pdf.format !== "pdf") throw new Error("no PDF");

const of = (part) => pdf.lines.filter((l) => l.part === part);
of("words")[0]; // { line: "p1x72y65", page: 1, box: [72, 65.5, 148, 18.8], text: "# Mooring licence", … }
of("fields")[0]; // { line: "f8", field: "boat.name", kind: "text", label: "Boat", value: null, required: true, fixed: null, … }
of("marks")[0]; // { line: "m12", kind: "highlight", on: "two days", words: "Three?", author: "Karl Wren", … }
of("pages")[0]; // { line: "p1", page: 1, width: 595, height: 842, turn: 0, holds: "words", … }
pdf.facts.signatures; // [{ by: "Berth office", intact: true, addedSince: false, … }]
pdf.facts.may; // { fill: true, mark: true, words: false, pages: false }
```

Every line has a `page`, from 1, and a `box`, `[x, y, width, height]` in points from the top left corner of the page as a
viewer shows it, so a click on a drawn page needs only its scale. `read(file, { pages: [3] })` reads the words of that page
and of no other, which takes a small part of the time that a long file does: the fields and marks of the whole file are
there with it, and `pages: []` gives them alone, the fields without their labels, to show a long form at once. `read(file, { only: "facts" })` gives the facts of any file alone. `facts` has the links, the headings, the attached files and
who signed it. A file that asks for a password is refused as `encrypted`.

A field is filled by its name. A choice takes its value or the word it shows, a checkbox `true` or `false`, and `null`
empties a field. A number is written with the marks that the field itself writes, and a text is read as a person types it:

```js
const author = "Ann Teal";
const filled = await change(file, [{ field: "boat.name", value: "Heron" }, { field: "insured", value: true }], { author });
for (const c of filled.changes) console.log(c.field, "|", c.now, "|", c.holds.value, c.followed ? "(follows)" : "");
// boat.name | Boat [required]: Heron | Heron
// insured | Insured: checked | true
```

`was` and `now` are the field's whole line, and `held` and `holds` what it held and holds alone, as data in `value` and as
the field shows it in `shown`. Each field is drawn as every viewer shows it, in the form's own typeface, or in one that comes with ao where that lacks a
letter. A sum that the form works out by itself follows; one that only a script knows is named in a note,
`not_worked_out`, as no script is run.

A mark lies on the page and can be moved, changed and taken off again: a note, a highlight, a stamp, and also words, a
tick or a picture put where a person clicked. The page's own size and typeface are taken where none is given:

```js
await change(
  file,
  [
    { mark: "note", page: 1, at: [500, 120], words: "Which berth?" },
    { mark: "highlight", page: 1, on: "two days", words: "Three?" },
    { page: 2, at: [90, 402], text: "4 May 2027" },
    { page: 2, at: [76, 431], tick: "cross" },
    { page: 2, at: [320, 640], picture: await readFile("signature.png"), width: 140 },
    { line: of("marks")[0].line, box: [72, 300, 180, 40] },
    { answer: of("marks")[0].line, words: "Yes, three." },
  ],
  { author },
);
```

A mark's `box` is its place and its size: a picture is drawn as wide and as high as it, and words go on to the next line
in a narrower one. A mark that is taken off takes the answers to it along. `{ back: line, from: earlier }` puts a mark
back as another state of the file has it, one that was taken off, moved or worded otherwise since, and its answers with it.

`pages` is the list of all pages the file has from then on. A page that is not in it goes, and what was on it is gone from
the file; `{ remove: "p3" }` takes out one:

```js
await change(file, [{ pages: [2, { page: 1, turn: 90 }, { from: await readFile("map.pdf") }, { blank: true }] }], { author });
```

A page put elsewhere, turned, taken out or brought in is one change, and the pages that only have another number are none.
In every edit of a call a page is meant by the number it has in the file given, whatever becomes of the pages.

A printed line is changed in its own place, in the page's typeface, and a new one goes under another:

```js
await change(
  file,
  [
    { line: of("words")[3].line, text: "The berth is let until May." },
    { after: of("words")[3].line, text: "It can be renewed in April." },
    { remove: of("words")[5].line },
    { running: "Page 1", pages: [1, 2, 3], at: "bottom centre", numbered: true },
  ],
  { author },
);
```

No word of a PDF moves to another line, so a text that has no room where the old one stood is refused as `no_room`, with
how many characters fit. What stands under a new line goes down for it where the page has room. A page that is a scan
stays as it is: `{ page, at, text }` puts words over it.

Words are blacked out for good, wherever the pages have them or on one page alone, and so is what stands under a box.
They are found in small and capital letters, with and without accents and blanks, and over the end of a line or of a page:

```js
await change(file, [{ blackOut: "Karl Wren" }, { blackOut: [[72, 300, 180, 14]], page: 2 }], { author });
await change(file, [{ blackOut: ["Karl Wren", "20 Slip Road"] }], { author }); // each of them, as by an edit for each
```

The letters, the drawings and the pixels of pictures under the black are taken out of the file, seen or not, with the
marks and fields there and what those held. Copies of the words go from the properties, the bookmarks and what is read
aloud; attached files go as a whole, as any of them may hold one, and `notes` says so. Then the file is read again, and is
given back only if nothing of it is left. Otherwise the call is refused as `not_provable`, with where it is and, for a
drawing that goes on past the box, the box that takes it. The black is as wide as the words were, and a typeface in the
file keeps the shapes of the letters that it had, so somebody may still guess at a short word from a list.

Words are found whole, in large and small letters, and within a sentence where the script sets no blanks. A syllable of
Hangul is one letter, and so is a letter with its vowel signs: 박지수 does not take 박지순. A longer word that holds them
stays, as a name with an ending does, and a note, `longer_words`, names the page. One name is often written in more than
one way: `{ blackOut: "Chloe Wren" }` takes "Chloë Wren" and "ChloeWren" too, from the pages, the marks, the choices of
a list, the address of a link and wherever else the file has them, and a note, `other_spelling`, says on which page and
in how many places, without the words. Up to three figures are a number only where they stand together, and one word,
"Ina", does not take the ordinary words "in a": these stay, and a note, `ordinary_words`, says where. Where the black
lies over a letter that stood beside the words, that letter goes with them, and a note, `letters_beside`, says on which
page.
Before the file is given back all its pages, and every string, name and stream in it, are searched once more, and what is
still found on a page is blacked out too. Many programs number the letters of a typeface in the order in which they first
use them, so that somebody who takes it apart may read the first words of a document there: a note, `typeface_numbered`,
says so where these went black. What went is not said in the answer either: its changes have `…` in its place.

A scan has no words to look for: black out a box on it, and give the words beside it, `{ blackOut: "Karl Wren" }`, to have
them out of the title, the bookmarks and wherever else the file says them. A note, `page_unsearched`, names each page on
which nobody could look, in `line`. Words that are found nowhere refuse the call, as `words_not_found`, or as
`page_unsearched` where such a page may have them.

What a file says of itself beside its pages is a change of the part `"file"`, on no line and no page: `title: Berths`,
`author: Ann Teal`, `bookmark: Berths`, `attached: map.pdf`. `compare` tells of them too, and `join` leaves them as `now`
has them.

A signed file takes what its signatures allow, written after the signed bytes, which stay as they were. An edit that would
break a signature is refused, unless the call has `breakSignature: true`. `written` in the answer says how the file was
written: `"whole"`, with nothing left in it of what was replaced, or `"added"`, with the given bytes first.

#### What changed between two files, and two versions made into one

`compare` and `join` take two or three files of one format: Word files, workbooks, decks or PDFs.

```js
import { compare, cut, join } from "agentic-office/calls";

// `base` was opened in an editor and saved there as `theirs`; meanwhile a script made `now` of it.
const seen = await compare(base, theirs);
if (!seen.ok) throw new Error(seen.refused[0].said);
for (const c of seen.changes) console.log(c.kind, c.was, "→", c.now, c.what ?? "");
// text The loft is swept weekly. → The loft is swept daily.
// moved The gate is shut at dusk. → The gate is shut at dusk.
// format The tar is kept outside. → **The tar is kept outside.** not bold → bold

const one = await join({ base, theirs, now }, { author: "Ann Teal" });
if (!one.ok) throw new Error(one.refused[0].said);
await writeFile("rules.docx", one.file);
for (const c of one.clashes) console.log(c.base, c.theirs, c.now, c.stands);

// One change taken back later, with everything written since staying:
const only = [seen.changes[0].id];
const back = await join({ base: theirs, theirs: base, now: one.file }, { author: "Ann Teal", only });
```

`compare` gives the changes between two files in the shape of `change`'s: for a file that `change` gave back, the same
list. Beside the lines it tells comments, the paper and margins, and styles whose look is another one. A change's `id`
comes from what the change says, so it is the same from `change`, from `compare` with the two files in either order, and
days later; `pending` is what `accept` and `reject` take of a tracked one. A line can have another name in the newer file:
`renamed`, `[{ from, to }]`, in the answers of all three for Word files, says which, so that whoever has read the older one
goes on with the names in it. What a program that writes the whole file anew did to nearly every line is no change: a note,
`written_anew`, names it.

`join` puts what `theirs` did to `base` onto `now`, and leaves every other part of `now` as it is, byte for byte. Where
both changed one line, both changes stand if they are clearly apart: at least three words that nobody changed are between
them, whatever figures are among those. Two words do, or a comma or the end of a sentence, where neither changed a figure.
Where both changed a value in figures, or both one in words as "May" or "two weeks", there are eight words between them, or
the end of a sentence. Nearer to each other they are one clash, from the first changed word to the last: `now` stands there, or
`theirs` with `prefer: "theirs"`. Two changes inside one value are one clash too, however long it is written, as "Monday the
ninth day of the month of May". So no sum, day or number comes out that neither of them wrote. Words that one side
wrote in what the other took out stand in any case, and so does a line, or a row, on which one side put a comment meanwhile.
`clashes` has the texts of all three, and the words of such a comment in `comments`. What comments say is held to the same:
an answer keeps the comment that the other side took off, and a clash with `comment` has the wordings of that comment. Every
join is counted before it is given back. If a word would be missing, stand there twice or be in another line, and no clash
says so, the call is refused as `words_lost` or `words_misplaced`, and `refused[0].words` has the words. A file in which a
comment or a bookmark would have lost its place is refused as `marks_broken`.

A field of a form, a content control or an older one, is one thing in this: what it holds comes whole, with the tick, the
day or the data behind it, however near to other changes it stands, and a value from both sides is a clash. A join that
would give a field what neither side gave it is refused, with `value_lost`.

A comment goes with the line that somebody took out, with the answers to it, and a note, `comment_taken`, names it. What
one side said to a comment that the other had not seen when it took the comment or its line out keeps it, with its line,
and is a clash: `comments` has the new words for which a line stands, and `comment` the id of a comment that itself is what
both changed. A comment over several lines stands on those that are left. Word has no comment in a header or a footer, so
one that `theirs` put there is left out, and a note, `no_comment_here`, has all that it says. A sign of a footnote or
an endnote in `theirs` that leads to no note is refused as `marks_broken`, with the line and the number.

Tracked changes in `theirs` come over under their own authors, each once, and one that `theirs` accepted or rejected
is decided. What it did directly is tracked where `now` tracks changes, or as `tracked` says. Word keeps no tracked
change of some things, as a link, a comment, a style or the paper, and a note, `not_tracked`, names those that came
over, as a tick. `differs` says what a program that shows `theirs` has to change to show the file given back. Words
that wait in `now` are words like others: whoever wrote them can change them or take them out in the next copy.

`only` takes single changes by their ids, and `join({ base: after, theirs: before, now })` takes back what was done
between the two. A footnote goes with its mark. A change that cannot be alone, as a row of a table that came whole or one
half of a line parted with Enter, does nothing, and a note, `not_alone`, says which to name with it; an id that names no
change has a note, `change_unknown`.

A cut can be `base`: `theirs` is then what somebody made of the small file, and `now` the whole one, as it was cut or
changed since. Here an editor shows two paragraphs of a contract and writes the small file at each pause in typing:

```js
let whole = await readFile("contract.docx");
let base = await cut(whole, [{ para: first }, { para: second }]); // two paragraphs, by their w14:paraId

async function paused(theirs) {
  const r = await join({ base, theirs, now: whole }, { author: "Ann Teal" });
  if (!r.ok) throw new Error(r.refused[0].said);
  whole = r.file; // the whole contract, with what was typed
  base = r.cut; // the same lines in it, for the next pause
  return r.differs; // what the editor has to change to show them: nothing, where nobody else changed them
}
```

What stands outside the cut is not looked at, so this takes a small part of a second in a file of any length. Only where
an item, a caption or a note came or went are the numbers that other lines name brought up to date in the whole file; a
note, `numbers_renewed`, says how many lines outside the cut show another one now.

Where the end of a section is taken out of a cut it goes from the whole file, as in Word: the pages before it have the
paper, header and footer of the section after it, and what that one showed only from the section before it stays. A header
that no page shows any more goes with it, and a note, `header_unshown`, says its words. When the end comes back in a later
join it brings back all that the section had, but for such a header: `header_missing` says so.

Lines are found in a `now` that has moved on by the ids of their paragraphs, by their words and by what stands beside
them; a note, `line_gone`, names one that is not there, and words typed into it stand where it stood. What stands in
the small file stands in the whole one: a paragraph of which every word was deleted is an empty line there too, also
when it is the only one of the cut. A Word file has one paragraph at least, so an editor cannot take the only line of
a cut out: a cut made with `{ beside: true }` has the paragraphs before and after its lines too, marked `shown` in
`places`, and in it a line that is taken out goes. Without it, cut the line together with one beside it, or use
`change` with `remove`. Lines that went come back where they stood. A comment that reaches beyond the cut is one
comment: answered or taken off in the cut, it is so in the whole file, and it stays on its other lines where one of
them goes. The changes, clashes and notes of the answer speak of the lines of `cut.file`, and `cut.places` says where
these stand in the file. An editor that writes files its own way gives `join` the small file as it writes it before
anybody types, `{ ...base, shown }`: what is otherwise in that one is no change.

A file that comes back from another program does not say which version it was made from. `origin(theirs, earlier)`, with
the earlier versions in a list, answers with the place of that one, `index`, and whether it is `sure`:

```js
const from = await origin(theirs, [first, second, third]);
if (!from.ok) throw new Error(from.refused[0].said);

from.index; // 1: it was made from the second, and somebody put a line in
from.sure; // true: no other would do as well
from.alike; // [1]
```

It goes by the words, by the order they stand in, and by the looks where the other program left the files' own. Where
nothing in the file tells two versions apart, as when the one word that the later one changed was changed again, or when
they differ in bold alone and the other program writes every paragraph its own way, it is not `sure`: `alike` names all
that would do as well, and `index` is the last of them. `compare` of each with the file says what to choose by.

##### Workbooks compared and joined

Rows and columns are told by what stands in them, not by their numbers. Here a person sorted a list by its fees, put a
row in and corrected a fee:

```js
const seen = await compare(base, theirs); // both hold the list "Hires"
if (!seen.ok) throw new Error(seen.refused[0].said);

for (const c of seen.changes) console.log(c.kind, c.oldLine, c.line, c.now, c.followed ? "(follows)" : "");
// moved Hires!2:4 Hires!2:5 sort rows 2 to 5 by D descending
// added null Hires!3:3 3 | Gig 7 | 8 Apr | 2 | 28 | → 56
// text Hires!2:2 Hires!5:5 D5: 24
// text Hires!2:2 Hires!5:5 E5: =C5*D5 → 72 (follows)

seen.moved[0]; // { sheet: "Hires", axis: "rows", from: 2, count: 1, to: 5 }
```

`line` and `oldLine` are the lines that `read` shows the place on, or its address where `read` has no line for it, and
`cells` and `oldCells` the cells. Looks, sizes, hidden rows and columns, merged cells, filters, rules, comments, links,
tables, names, charts, what a pivot table counts, and how each sheet shows and prints are told the same way, each in the
words that `change` takes.

A sorted list is one change, also where it stands beside another list that nobody sorted, and so is a row put into one
of the two or taken out of it. A cell that only stands elsewhere since rows went in above it is none. `followed` is on a
cell whose formula is the one it was, with another value, and on a sum that got longer with its list. `moved` is for a
program that keeps places in a workbook, as notes beside it: it says where each row, column and sheet of the older file
is in the newer one, with `to: null` for one that is gone; of two lists side by side it gives the rows of one alone,
with `axis: "cells"` and its `columns`. In `join`, `moved` goes from `now` to the file given back, and `movedFromTheirs`
from `theirs` to it. Of two rows that are alike in everything, `compare` cannot tell which one went, and says the last;
`change` knows, and says so.

What only another program's spelling changed is no change: its order of styles, a formula in other letters, a figure's
last digit. `notes` tells what such a program did all over the file: `values_gone` or `values_new`, where one of the two
files holds no formula's value, `worked_out_elsewise`, where results differ though nothing they read does, and `lost`,
what it could not write and left out, as charts or comments. What no line of a workbook has words for, as another
picture, a sheet's protection, groups of rows or a page break, is told by a note too, `no_word`, with its sheet.

`join` puts what `theirs` did to `base` onto `now`, by rows and columns too. A script had written the hours of "Gig 4"
meanwhile; its row went to the end of the sorted list, and the hours stand there:

```js
const both = await join({ base, theirs, now }, { author: "Ann Teal" });
if (!both.ok) throw new Error(both.refused[0].said);

both.changes; // what came over: the same four as above
both.differs.map((c) => c.now); // ["C6: 5", "E6: =C6*D6 → 105"]: what who has `theirs` open must still take in
```

Rows that both sides wrote under one list both stand, and its sum has both; a row that both wrote alike stands once, and
a total that one of them put there stays last. Two lists side by side are joined each as a list of its own: one may be
sorted, or get a row, on the one side while the other side works on any row of the sheet. Formulas go with their rows, and
a balance goes on over the rows of both. One that reads changes of both sides is worked out again; any other keeps the
value that its side had. One that reads a row which the other side took out says `#REF!`, as in Excel, and the note
`reads_gone` tells it. The same cell changed on both sides stands as `prefer`
says, and `clashes` has its three texts. What one side typed into a row, a column or a sheet that the other took out
stands with it, whatever `prefer` says, and is a clash. A change that the file cannot take, as one inside a PivotTable,
is left out and told by a note, `not_brought`. Before it answers, `join` counts what people typed, in cells, comments,
links, titles and footers: were a word missing that nobody took out and that no clash tells, it would refuse with
`words_lost`, and with `words_misplaced` were a value in another row than beside its own.

Looks, widths, merged cells, filters, rules, comments, links, tables, names, charts and the sheets' own settings come over
as cells do, each to where its cells are now. A look is brought by its properties, so a cell that one side made bold and
the other yellow is both. A sheet that is new comes whole, with its pictures and its protection; on a sheet that was
there, what no line has words for stays as `now` has it, and `no_word` says so. Whatever `join` brought is taken back by
joining the other way round, all of it or by `only`.

##### Decks compared and joined

A deck is compared and joined slide by slide and box by box. Each change says where it stands in both files, and a line
with other words in another place is two changes, so that each can be taken back by itself:

```js
// `theirs` is the deck as a person's program saved it whole; meanwhile a script changed slides 3 and 7 of `base`.
const seen = await compare(base, theirs);
for (const c of seen.changes) console.log(c.kind, c.slide, c.what ?? `${c.was} → ${c.now}`);
// text 3 • Fees rise by 3% → • Fees rise by 4%
// place 5 x 0.50 y 2.00 → x 1.50 y 2.00
// moved 6 slide 9 → slide 6

const one = await join({ base, theirs, now }, { author: "Ann Teal" });
one.changes.length; // 3
one.clashes; // [], where the script changed other words
one.differs.map((c) => c.slide); // [3, 7], the slides the person's program has to show anew
```

`change` gives the same list for the file it gives back. A cell's change names the `cell` and has its words; a chart's
title, its axes' titles and each series are a change each; a box or a slide put in or taken out is one change with all its
lines. Numbers of a list that follow from a line put in or taken out are no change: a note, `renumbered`, names them.
Comments, movements, sections, the words and looks of masters and layouts, and the theme are compared and joined too.

Where one side presses Enter in a line, or makes one line of two, each part has the words that the other wrote in it. The
shapes of a SmartArt diagram are joined one by one, by their words. Words that somebody typed in a box stand, with the
group or the slide it is in, where the other side took that out, and so does a box or a slide with a new comment on it.

`join` counts the words of the deck it made against the three it was given, on slides and in their tables, charts,
diagrams, notes, comments and alt texts. If one were lost, doubled or in another line, and no clash said so, it would give
no file: the refusal has the code `words_lost` or `words_misplaced`, and the words in `words`.

`{ base: after, theirs: before, now }` takes back what was done between `before` and `after`, all of it or `only` some,
days later too. A slide copied from another deck brings its pictures, layout, master, theme and packed fonts, and takes
them along when it is taken back.

`moved` is for a program that keeps places in a deck, as notes beside it: it names each slide and box of the older file
that has another number in the newer one, with `to: null` for one that is gone, whose number something new may have by
now. In `join`, `moved` goes from `now` to the file given back, as in `change`, and `movedFromTheirs` from `theirs` to it.
Where both sides put in a slide under one number, that of `now` keeps it, and `movedFromTheirs` says which one that of
`theirs` has: `[{ slideId: 259, shape: null, to: { slideId: 260, shape: null } }]`.

What a program that wrote the whole file anew spells otherwise, as a place its layout gives or a theme's colour as a
figure, is no change where the slide looks the same. What that program lost stays in the file and is named in `notes`.

##### PDFs compared and joined

A form that a person has half filled and a script has filled in elsewhere has both, two people's marks both stand, and
one mark that one moved and the other worded otherwise is moved and has the new words. A field, a mark or a line that
both changed, each its own way, is a clash, but a printed line and a field of several lines have both changes where they
are clearly apart; a sum that the form works out by itself is none, and follows from both. A page
that was taken out of `now` while somebody wrote on it in `theirs` comes back with what they wrote, and the clash is told.
Only the pages that differ are read.

An older copy may still have words that were blacked out since. Nothing of `theirs` comes over that says what stood under
the black of `now`, as the older copy has it: a short text as a whole, a longer one by its names and figures and by any
four words of it together, and nothing that stood there itself. A page comes over whole, so it stays out where anything on
it says the words. A name that only a mark, a field or a property held is known too: the black file lists which of them it
was, and not what they said. `never` keeps other words out, however they are spelt:
`join(files, { author, never: { words: ["Karl Wren"] } })`. A note, `kept_out`, says on which page something stayed out.
Accents and blanks are taken as in a blacking out, with the same note, `other_spelling`.
The words themselves stand nowhere in the answer, as whoever reads it may be the one who is not to see them: its changes,
clashes and notes have `…` in their place. The file made is searched as after a blacking out, and one that has more of the
words than `now` is refused as `not_provable`.

Where `theirs` or `now` is another paper under the same name, nothing comes over, and a note, `another_paper`, says so.

#### New files, and what a file still holds

`make` gives a new file out of what others hold. `as` says what is made. A template and values give a filled Word file:

```js
import { check, make } from "agentic-office/calls";

const made = await make({
  as: "word",
  fill: await readFile("hire.docx"),
  values: {
    Client: "Ann Teal",
    Day: { date: "2027-04-03" },
    Boats: [{ Boat: "Heron", Fee: 40 }, { Boat: "Gig 4", Fee: 27.5 }],
  },
});
if (!made.ok) throw new Error(made.refused[0].said);

made.filled; // [{ name: "Client", place: "typed", mark: "[Client]", count: 3, shows: "Ann Teal" }, …]
made.open; // [{ name: "Berth", place: "merge", mark: "«Berth»", count: 1, sure: true }]
```

A place is a content control or an older form field, by its title or tag, a merge field, or a mark typed as words:
`[Client]`, `«Client»`, `<<Client>>`, `{{Client}}`, `{Client}`. Every place of a name gets the value in its own look. A
list repeats the table row, the paragraph or the repeating section that holds the names of its columns. A day and a number
take the place's own pattern, else the form of the document's language. A value that a place does not take, as a word
that is no choice of its list, refuses the call and says which. What nobody gave a value for is in `open`. Words between
« and », as «The sum», may be a place or a quotation: `sure` is false for them, here and in `check`.

```js
const values = {
  Firm: null, // its line goes too, where nothing else stands on it, and so does a clause; "" leaves the line empty
  Day: ["3 March", "10 March"], // the first place of the name and the second
  Bills: { columns: ["Invoice", "Left"], rows: [] }, // the row with «Invoice» and «Left» goes
};
```

Word files are joined in an order, and a new one is made in the look of another:

```js
const bundle = await make({
  as: "word",
  parts: [
    { file: await readFile("rules.docx"), name: "Rules" },
    { file: await readFile("fees.docx"), name: "Fees", title: false, newPage: false },
  ],
  like: await readFile("house.docx"), // each looks as it did where this is left out
  heads: "one", // the page heads of `like`; "own": each part's own
  pageNumbers: "through",
});
bundle.parts[1]; // { name: "Fees", from: "b66hmv", to: "k2wd9f", title: "Fees 2027" }

await make({ as: "word", like: await readFile("house.docx"), text: "# Notice\nThe slip is shut on Monday.[^1]\n[^1]: For the crane." });
```

`title: false` leaves the title line of a part behind, and `newPage: false` lets it go on where the part before it ends,
under that one's heads. With `pageNumbers: "through"`, and in a part that goes on so, captions count on as well, and the
references to them follow. What does not come along, as macros or a protection, stands in `notes`.

A new file has the styles, paper and heads of `like` and none of its words; with no `like` it is plain, on the paper of its
language. Its `text` is in the notation of `read`: `[^1]` and a line `[^1]: …` make a footnote, `[^e1]` an endnote,
`Table ⟦field SEQ: "1"⟧: Fees` a caption, `⟦field REF: "Table 1"⟧` a reference to it, and `[Client]` a place to fill in
later. `⟦field TOC⟧` is a list of contents: a heading "Contents" over it, in any language of the usual ones, is its title.

A copy to send has none of what its reader is not meant to get:

```js
const copy = await make({ as: "copy", of: await readFile("offer.docx"), changes: "accept" });

copy.took.map((h) => h.said); // ["3 tracked changes by Karl Wren are not decided.", "These words are hidden: …", …]
copy.left; // what a person would still find in it, as `check` gives it: a link to a file on your disk, its title
```

`changes: "reject"` takes them back and `"keep"` leaves them. `keep: ["comments", "names", "hidden", "charts"]` names what
stays all the same: with `"charts"` the workbooks behind charts whole, of which else only the cells drawn are left. Of a workbook the hidden sheets, rows and columns go, but for those that a formula which shows reads: these
are in `left`. Of a deck the hidden slides, boxes beside a slide and the speaker's notes go; of a PDF the notes on its
pages and the earlier states of the file.

PDFs are bound into one, with a bookmark for each and, where asked for, a list of them in front, each line of it a link,
and a number on each page:

```js
const bound = await make({
  as: "pdf",
  papers: [
    { file: await readFile("rules.pdf"), name: "House rules" },
    { file: await readFile("minutes.pdf"), name: "Minutes of May", pages: [1, 3] },
  ],
  contents: { title: "Papers" },
  numbers: { first: "Page 1 of 9" }, // the count of all pages is worked out
});
bound.papers[1]; // { name: "Minutes of May", page: 14, pages: 2 }
```

ao draws nothing here: a file of another kind goes in as the PDF that its own program makes of it.

A workbook is made of sheets with rows, and a deck in the look of another one, with none of its slides:

```js
await make({
  as: "workbook",
  sheets: [
    {
      name: "Hires",
      columns: ["Boat", { heading: "Day", format: "d mmm yyyy" }, { heading: "Fee", format: "#,##0.00" }],
      rows: [["Heron", { date: "2027-04-03" }, 40], { Boat: "Gig 4", Fee: 27.5 }],
    },
  ],
});
await make({ as: "deck", like: await readFile("club.pptx") });
await make({ as: "deck", language: "de-AT" });
```

`language` is what a new deck's words are marked in, so that PowerPoint spells and reads them in it. Left out, the first
words that `change` puts into the deck tell it. In a deck that is there, new slides and boxes take the language that most
of the words round them have.

Words stay words, whatever they look like, "0042" and "=A1" too. The headings are bold and stay in view, and each column
is as wide as what stands in it.

A file of an older or a neighbouring kind, as a `.doc`, `.rtf`, `.odt`, `.xls`, `.ods`, `.ppt` or `.html`, becomes one of
today's by a program of yours. ao counts what stands in both files and names what the new one lacks:

```js
const today = await make({
  as: "word",
  from: await readFile("minutes.doc"),
  convert: async (file, to) => convertedBySomeProgram(file, to), // to is "docx", "xlsx" or "pptx"
});
today.same; // ["1,204 words", "3 tables"]
today.apart; // ["1 of its 2 pictures"], and [] where nothing is missing
today.uncounted; // null, or why ao could not count what the old file holds
```

In a refusal `edit` is the place, from 0, of what stands in the way: in `parts`, `papers`, `sheets` or among the names of
`values`.

`check` says what a file holds beside what its reader sees, as data and without advice:

```js
const seen = await check(made.file);
for (const h of seen.holds) console.log(h.kind, h.said);
// open_place "Berth", a merge field, is still open.
// name The file names Karl Wren as its author.
```

What shows only when somebody points at something, clicks it or has it read out is of the kind `hint`: what a link says
under the mouse, the title beside an alternative text, the alternative text of a table in a Word file and of a box in a
workbook, what a cell asks for. `read` has the same as `hints` of the line it is on.

It reads Word files, workbooks, decks and PDFs. With `against`, the file as it was, `found` says also what a change since
then lost, broke or left as it was, the worst first, by the rules of `ao check` that need nothing but the two files: no
page is drawn, so what only shows on one, as a heading alone at the end of a page, is for `ao check` itself. Of a deck
`found` says also how the boxes do not fit on their slides, and that without `against` too.

```js
const { found } = await check(now, { against: before });
found[0]; // { code: "untrue_sum", line: "Fees!B9", said: "Fees!B9 (…): \"67\" was the sum of the rows … and no longer is …" }
```

`code` tells one kind of finding from another, and `line` is the one it stands on, or null for the whole file. What was not
looked at, as formulas that took longer than `limitMs`, is in `notes`.

### What else it uses

`ao look`, and the drawing of a deck's changed slides, need LibreOffice for Word files, workbooks and decks. Set
`SOFFICE` to its `soffice` when it is not on the PATH. Without it, `ao` edits and saves and says that it drew
nothing.

On a Mac that has Word, Excel and PowerPoint, `ao look <file> --in office` has the program itself draw the file, so the
pages show what a person sees there: tracked changes and comments, the program's own line and page breaks. PDFKit, the
engine of Apple's Preview, draws a PDF. The answer names the program, and says so when it refuses the file or does not
answer in time, as while it shows a dialog. LibreOffice takes less time and stays the default; where it is missing,
`ao look` has the program draw the file without being asked to.

`ao` gives the program a copy under a name of its own, in the background, closes only that copy and quits no program. A
copy that a program had not opened by the look's limit is closed once it has. When a program does not answer, or opens
nothing now, not even a plain file, the answer says so and what frees it, and LibreOffice draws the file where it is
installed. The first time, macOS asks whether the terminal may control the program, and it may ask whether it may use
other apps' data. A workbook that may hold macros (`.xlsm`) is not opened in Excel. On Windows, `ao` does not ask Office
yet.

A drawing shows letters only where a typeface for them is in the file or on the machine. Where a PDF names a font that it
does not hold, `ao look` draws its letters with a typeface of the machine and says which. Letters that nothing here draws
are named beside the pages, as "2 lines of page 1 lack letters in the drawing": they are in the file, and only the drawing
lacks them. The same is said of Word files, workbooks and decks, where LibreOffice puts a box or a gap in their place.

## Build from source

You need pnpm, at the version that `packageManager` in `package.json` names. pnpm installs the Node.js version that
`devEngines` names.

| Command                  | What it does                                                                                                                       |
| ------------------------ | ---------------------------------------------------------------------------------------------------------------------------------- |
| `scripts/check.sh`       | Installs from the lockfile as it is, then runs the type check, the tests and the build. It is the repository's own check.          |
| `pnpm run harness`       | Runs the tests that need LibreOffice (`*.harness.ts`), with the `soffice` that `SOFFICE` names or the PATH holds.                  |
| `scripts/build-local.sh` | Builds `ao` for this machine into `dist/` and writes its path and SHA-256 into this platform's line of the plugin's `release.txt`. |
| `scripts/release.sh`     | Builds a release into `release/v<version>/` and writes the plugin's table of its URLs and SHA-256s.                                |

After `scripts/build-local.sh`, install the plugin from this folder: `claude plugin marketplace add <this folder>`,
then `claude plugin install office@agentic-office`.

`pnpm run build` builds `ao` for this machine and for macOS on arm64, and the library package, into `dist/`. Each
build for another platform starts from Node.js's own binary of the same version, which it downloads from nodejs.org
and checks against the SHA-256 in `pnpm-lock.yaml`. `scripts/release.sh` builds all five that way, and signs the two
macOS ones ad hoc: with `codesign` on macOS, else with `rcodesign`, which it downloads and checks against the
SHA-256 the script pins. It builds the library package too. `node scripts/library.ts <out>` builds the library
package alone, into `<out>/agentic-office-<version>.tgz`.

## Layout

| Folder            | What it holds                                                                                                                |
| ----------------- | ---------------------------------------------------------------------------------------------------------------------------- |
| `kernel/`         | The small shared parts the engine is built on: ids, the tool contract, the worker host, hashing.                             |
| `engine/`         | The four format engines, the session, the save and the folder mapping, as a library.                                         |
| `host/`           | The file on disk as the engine's version door, and the side store beside the file.                                           |
| `calls/`          | `read`, `change`, `compare`, `join`, `make`, `check`: bytes in, lines, changes or a file out, for a program.                    |
| `cli/`            | `ao` itself, and its build into one executable.                                                                              |
| `plugin/`         | The Claude Code plugin: its manifest, its hooks, and `skills/`: `office/` with the launcher, and `like-my-last-one/`.        |
| `bench/`          | The generators that make the decks and workbooks `ao`'s tests run on, and the task files those tests open.                   |
| `.claude-plugin/` | The marketplace that lists the plugin.                                                                                       |
| `scripts/`        | The check, the local build, the release build and the library package's build.                                               |

## Licence

Apache-2.0. See `LICENSE`. `NOTICE` lists the licences of the packages that `ao` is built with, the works the
engine's data is taken from, and the source and licence of the files that are not code. A release carries
`LICENSE`, `NOTICE`, Node.js's licence and IronCalc's third-party notices beside the executables.
