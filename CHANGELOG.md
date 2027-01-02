# Changelog

All notable changes to `@coolms/document-engine` are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

This file starts at the version named below, which is what the registry
currently serves. Earlier alphas are deliberately not reconstructed: entries are written
in the same commit as the work they describe, and inventing the ones that
predate this file would be a worse record than not having them.

## Unreleased

## 0.1.0-alpha.15 (2027-01-03)

- **Letter pairs are set closer from the size the file names on** (`w:kern`), as in Word. Only whether the element stands
  there was read, so small text under a limit for large titles was measured too narrow.
- **A run given to the flow says whether its letter pairs are set closer** (`TextSpan.kerned`), so an editor's pages break
  where its lines do.

## 0.1.0-alpha.14 (2026-12-31)

- **A picture or a table wholly in the margin takes nothing from the lines beside it.** They were counted up to it, wider than
  the text they are drawn in, so a page could end at another line.
- **Beside two of them on one side a line starts after the wider one**, whichever comes first. With the narrower one second
  it began under the wider one.
- **A line that a picture makes taller goes below two floating tables it would reach into**, as in Word. Its
  room was sought with the height of its letters alone, so it was counted above them, and an editor drew its first letters in the
  gap between the tables and the rest below.

## 0.1.0-alpha.13 (2026-12-29)

- **The line after a break that says so starts below the floating tables** (`w:br` with `w:clear`: `all`, `left` or
  `right`), as in Word. The instruction was not read, and the line stood beside them. An editor names it on the span
  of the break (`TextSpan.clear`).
- **A layout comes to its end where a line has no room left beside floating tables as tall as the page**: its paragraph
  moved from page to page for ever. What goes on in the next column is broken again there, without the room above it
  that the tables had taken, and keeps its place in the text, its runs and its line number.
- **A table in the text stands beside a floating table that leaves it its width**, and over one that begins lower down,
  as in Word: it goes below a floating table only where that one lies across its top edge. It went below every floating
  table on its page, often to the next page.
- **An editor hands over the pictures in its text** (`TextSpan.image`, their size alone): a picture makes its line as tall
  as it is, as one read from a file does. Without it a page took more text than it has room for. A line that a picture
  makes taller says how tall it would be with its letters alone (`textLinePx`).
- **A heading goes to the next page with the picture under it.** It is kept with one line of what follows, and that line was
  counted without its picture, so the heading stayed alone at the foot of the page.

## 0.1.0-alpha.12 (2026-12-26)

### Changed

- **A line stands above a floating table when its letters end before the table begins**: the room a line spacing adds
  under them may reach into the table, as in Word 2013 and later. Such a line was squeezed beside the table or put below
  it. The line says how far its letters reach (`lettersPx`). Only where `minLineRoomPx` is given.
- **The least room for a line between two floating tables is one inch** (`MIN_LINE_ROOM_PX`), counted between the tables
  as they are drawn. It was 1235 twips, the room a file without a version of Word states for the same inch.

## 0.1.0-alpha.11 (2026-12-22)

### Added

- **A drawing operation says where it is cut** (`footPx`, `DrawnInside`): the foot of a table cell that holds more than
  its exact row has room for. The SVG page clips there; a renderer of your own should do the same.

### Fixed

- **A row of an exact height stays as it is under a merged cell**: the last row a merged cell covers grew to the cell's
  text whatever its rule. It keeps its height now, no other row grows in its place, and the cell is cut at the foot, as
  OnlyOffice prints it. Text that crossed the foot of any exact row was drawn over what follows the table.
- **A paragraph that says it is in no list** (`w:numId` 0) **starts at the margin**, whatever indent its styles state,
  and keeps its own. It stood at its style's indent, as if only the marker had gone.
- **An empty paragraph is as tall as its mark** (`w:pPr/w:rPr`) in a Word file, as OnlyOffice draws it; it had
  the height of its style's text. A line with text takes nothing from the mark.
- **A style that states both a list and an indent keeps its own indent**, and so does one based on it: the list level's
  stood over it. Named by the paragraph itself, the level still stands over the style.

## 0.1.0-alpha.10 (2026-12-22)

### Added

- **No line in a narrow strip between two floating tables, as Word files are laid out** (`minLineRoomPx`, `MIN_LINE_ROOM_PX`, `lineRoomAt`): a line that two floats would leave less than 1235 twips between their clear spaces goes below them, and the paragraph says how far it dropped (`dropPx` on the line). Measured in OnlyOffice: the room is between the floats' clear spaces and a fixed length (1230 twips below, 1240 beside, the same on A4 and A5, at any font size, for any table widths and any text); beside one float and the margin a line takes any room. Off unless the caller passes `minLineRoomPx`, so a caller that draws its lines another way is unchanged.
- **A flow row says whether its height is exact** (`FlowTableRow.heightRule`): `exact` keeps the row at it whatever its
  cells hold, as Word does; without it the height is a floor, as before.
- **The flow says which lines it moved below two floats** (`FlowPagination.lineDrops`, `FlowLineDrop`): where each
  starts, in the caller's positions, and how far down it went, so an editor can draw the same room.
- **A flow paragraph states its line spacing as a Word file does** (`BlockStyle.lineSpacing`, `LineSpacing`): `auto` is
  a multiple of the font's own line, `exact` a fixed height, `atLeast` a floor. An editor could only say a height in
  pixels, which it has to guess from CSS, where a multiple is of the font's size and comes out shorter.

## 0.1.0-alpha.9 (2026-12-21)

### Added

- A flow paragraph takes its tab stops (`tabStops`) and the document's default tab interval (`defaultTabPx`), so an
  editor laying out its document puts a tab where Word does instead of one tab-width on. `TabStop`, `TabAlign` and
  `TabLeader` are exported.

## 0.1.0-alpha.8 (2026-12-21)

- **A floating table stays on its page**: one placed from its paragraph that would run past the foot of the page goes to the next page with its paragraph, and one lifted above its paragraph stops at the top margin instead of rising onto the page before. Pictures keep to their anchor's page as before.

- **dessert.docx in the test set**: a recipe book written by Word, twenty floating tables laid out two to a row (6 pages in Word and OnlyOffice). Its test is kept as a known mismatch: this reader lays it out on 10 pages today.

## 0.1.0-alpha.7 (2026-12-21)

- **A table in the flow starts below the floats on its page**: placed after a floating table or picture that text keeps clear of, it begins below it instead of across the column over it, as Word, OnlyOffice and CSS clear place it.

## 0.1.0-alpha.6 (2026-12-20)

- **A flow paragraph carries floating tables** (`FlowBlock.floats`, `FlowFloatingTable`: a .docx's `w:tblpPr`): each is
  laid out as a floating box holding the table, placed from the column, the margin, the page or its paragraph before the
  lines near it are broken, and those lines step aside for it.

## 0.1.0-alpha.5 (2026-12-19)

- **An editor's table row can say it moves whole** (`FlowTableRow.cantSplit`, `w:cantSplit`): such a row goes to the next
  page in one piece; a row taller than a whole page still breaks, since no page could hold it. Absent, the row may
  split, as Word does.

- **`engines.node` starts at 22.13 on the 22 line**, the lowest release its build and test tools run on.

### Changed

- `"sideEffects": false`: no module of the package does anything on import (no global, no registration, no font loaded until asked), so a bundler may drop what it does not use.

## 0.1.0-alpha.4 -- 2026-10-22

### Changed

- **Breaking: requires Node 22.12, 24 or 26.** `engines.node` moves from
  `>=20` to `^22.12.0 || ^24.0.0 || ^26.0.0`: exactly the Node lines CI runs,
  each from the highest floor any package in the lockfile declares. Node 20 is
  past its end of life; the odd lines and Node 27 and later are not declared
  until CI runs them, and CI checks the range against its matrix and the
  lockfile. The tests run on vitest 5 with vite 8.3.4, which clears every
  advisory `.github/advisories.txt` listed for the old test toolchain. The
  list is empty now. The published code does not change.
- The README and this changelog name a shipped file by its path from the
  package root: `assets/fonts/fonts.manifest.json`, where they used to give the
  manifest's file name alone, which names no file at that root.

### Added

- **Each font family's licence text travels beside its files.** All 24 faces
  are licensed under the SIL Open Font License 1.1, which requires its text to
  go wherever the fonts go, and the package had shipped none of it:
  `assets/fonts/OFL-Liberation.txt` (Liberation Serif, Sans and Mono),
  `assets/fonts/OFL-Carlito.txt`, `assets/fonts/OFL-Caladea.txt` and
  `assets/fonts/OFL-Gelasio.txt`, each the text its authors publish, copied
  byte for byte. Both registries carry them from this version on: npm in the
  tarball, Packagist in the `coolms/document-fonts` archive. The README's
  Licence section lists them, and says MIT covers this package's code, not the
  fonts.
- Declares `support` (`issues`, `source`) in composer.json and `repository`
  and `bugs` in package.json -- so a page imported from this package, and the
  catalogue, know where a correction is filed. Packagist filled the gap from
  GitHub when the manifest was silent; the declared field is the one that holds
  on any registry.

### Notes

- On npm this version follows 0.1.0-alpha.2: 0.1.0-alpha.3 was published to
  Packagist only.

## 0.1.0-alpha.3 -- 2026-09-04

### Added

**This repository now publishes to Packagist as well as npm.** The engine
stays `@coolms/document-engine` on npm; the font set is `coolms/document-fonts`
on Packagist. Two registries, two names, each true where it appears -- the
composer archive contains no engine, so calling it one would have been a
promise the package could not keep.

```bash
composer require coolms/document-fonts
```

That installs `assets/fonts/` -- the 24 faces and `assets/fonts/fonts.manifest.json` --
and nothing else. No PHP, no autoloader, and **no PHP version constraint**,
because there is no PHP in it to run: constraining a runtime the package
never invokes would refuse installations for no reason.

!! **Why it exists.** The CoolMS application read the manifest from a path
that only exists in a development checkout, so no installed application
could ever have found it. A PHP application needs these files and cannot
fetch them from a registry it does not use.

### Changed

- The composer archive is `assets/fonts` plus the documents that explain it.
  It had been carrying `tools/` -- developer probes in JavaScript and Python
  -- along with the TypeScript config; a PHP project has no use for any of
  it.
- The README opens by saying which of the two packages you installed. Anyone
  arriving from Packagist previously met a Node badge, `npm install` as the
  only install line, and "Requirements: Node >=20".

The npm package is unchanged in content.
## 0.1.0-alpha.2 -- 2026-09-03

**A pre-release, carrying no compatibility promise.** Published under the
`alpha` dist-tag.

A framework-agnostic document layout engine in vanilla TypeScript: the OOXML
model, deterministic text measurement read from the font files themselves, and
pagination with reflow.

**Zero runtime dependencies**, deliberately -- the arithmetic is ours, so the
browser and the server agree by construction rather than by both happening to
call the same library. The fonts are vendored rather than installed for the
same reason: if the browser and the renderer do not shape text from the same
bytes, page boundaries diverge and the document on screen stops agreeing with
the `.docx` it produces.

1285 tests across 22 files (`npm test`).

### Added

- A Licence section in the README, which the package had never carried. It
  names where each vendored font came from, recorded in
  `assets/fonts/fonts.manifest.json`, rather than asserting licence
  identifiers.
