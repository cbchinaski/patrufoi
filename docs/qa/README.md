# How PatruFoi was tested

[Back to the README](../../README.md)

I work in QA, so I treated PatruFoi as a product under test from the first week. One question guided the work:
**can a student trust this app with a file that matters?**

The figures below come from project records and test runs from 24 November to 23 December 2026. Each one names the version
it was measured on.

## The approach

| Risk | How it was checked |
|---|---|
| A file is damaged or loses content on save | Reopen it in PatruFoi, inspect its contents, then open it in Word, Excel or PowerPoint |
| Work is lost after a crash or a failed save | Tests for recovery, locked files, read-only files and simultaneous saves |
| The app connects to the internet | Chromium's network log, recorded and checked by an automated test |
| It is too slow or heavy for a modest PC | Repeated measurements on a laptop; a check on a clean 2 GB virtual machine |
| A beginner gets stuck | Complete everyday tasks done by hand, without a script |
| A fix breaks something else | A regression test where practical, then the full suite before release |

## 1. Automated tests

| Layer | Tests | Result on 1.0.1 |
|---|---:|---|
| Unit (Vitest) | 837 | all passed |
| Rust engine | 115 | all passed |
| End to end (Playwright) | 166 | 165 passed, 1 skipped |

The end-to-end tests start the real Electron app with a fresh profile, click and type like a user, save files to disk and
inspect the result. The skipped test needs real, anonymised school documents, which are not in the repository.

A regression test should fail on the old code. For important fixes this was checked, and in some rounds small faults were
planted on purpose to see whether the tests would catch them.

**What a different machine found.** Before release, the suite passed on the development PC but five tests failed on a GitHub
runner with a smaller screen. One was a test that assumed a large window. The others led to real faults: a context menu cut
off at the bottom of the window, a cell emptied by a quick `Enter` in the formula bar, letters lost after a toolbar click,
and a save that waited for the recent-files list. All are fixed in 1.0.0, each with a test that fails on the old code.
On 1.0.1 the same runner exposed one more: on a slow PC, switching a Writer tab, clicking a button and typing at once lost
the first letters. It is fixed in 1.0.1, also with a test that fails on the old code.

## 2. Manual and exploratory testing

Automated tests confirm what someone already thought of. Using the app by hand found the rest.

- **Complete scenarios.** Write a two-page story with a picture and export it; annotate and extend a PDF; plan a holiday
  budget with charts; build and present three slides. On 0.8.0 this produced 25 findings, from charts that could not be
  placed in a sheet to a signature that appeared far too large.
- **A second, independent audit** on 0.9.0 added another 25 findings. The fixes brought the unit tests from 108 to 268.
- **Free exploration** of 0.9.4 found gaps no test had reported: right-clicking a column header did nothing useful,
  and long text in a cell could not be read in full. Both were fixed. The same session led to more chart types, table
  styles, templates and pivot tables.

## 3. Comparison with Microsoft Office

Passing our own tests proves that PatruFoi understands its own files. It does not prove that Word or Excel will. So public
files, from the Romanian open-data portal and from public GitHub repositories, were put through both.

| Check | Version | Result |
|---|---|---|
| 24 public files opened side by side with Office | 0.9.4 | All opened, but serious save and display defects were found |
| The same 24 files, edited and saved, then opened in Office | 0.10.0 | 24 of 24 opened; the 8 workbooks kept the same objects as the originals |
| 49 documents with three sets of edits | 0.11.0 | All 137 saved files opened in Word |
| 45 workbooks with rows, columns or sheets changed | 0.12.0 | 88 of 88 comparisons with the same edit made in Excel matched |

One of the 45 workbooks could not be opened by Excel even in its original form, so its two saves were not compared.
The downloaded files are not redistributed here.

**What this does not prove:** that every Office file looks identical. These checks focused on content, structure and
whether files open. Page breaks and complex layouts can still differ.

## 4. Real hardware

**A laptop at home, version 0.7.0** (Ryzen 3 3200U, 8 GB RAM, SSD). Median of five runs:

| Measurement | Result |
|---|---:|
| Install | 13 s (one run) |
| Window visible, first start after reboot | 4.0 s |
| Window visible, later starts | 0.53 s |
| Double-click a file until it is shown | 1.4–1.9 s |
| Memory with a document open | 405–490 MB |

**Clean virtual machine, version 0.6.2** (Windows 10 32-bit, 2 GB RAM, 2 virtual CPUs, no network). Installation without
administrator rights, documents, PDF, spreadsheets and offline Romanian spell checking passed. Presentations were not part
of that check, and exact times were not measured. Details, in Romanian: [performanta.md](../performanta.md).

These are older versions. The current one has not been measured again on this hardware.

## Six bugs worth knowing about

### 1. Saving worked, and destroyed the file
**Found by:** comparison with Excel, on 0.9.4.<br>
**Problem:** the app rebuilt each workbook on save. The file opened normally, but images, tables, named ranges and
formatting rules it did not support were gone. Across 8 test workbooks, 24 embedded images became 0.<br>
**Fix:** a new engine that edits the original file and leaves the rest alone. All 24 images now survive.<br>
**Lesson:** "it opens" and "nothing was lost" are two different tests.

### 2. The fix that broke the next case, twice
**Found by:** review with hand-built edge cases.<br>
**Problem:** a running total over 2,000 rows, read from another sheet, returned `#VALUE!`. The first fix reported a
circular reference that did not exist. The second broke the same total on the active sheet.<br>
**Fix:** both attempts were rejected, and the cases were rerun across versions until every one was right.<br>
**Lesson:** the automated suite was green while a new bug was present.

### 3. A page break inside a table
**Found by:** using the app on the laptop.<br>
**Problem:** pressing "New page" in a table cell printed the words "New page" in the cell.<br>
**Fix:** the table now splits, as in Word. Review of the fix then found that pasted text had lost its page breaks, so that
was repaired too.<br>
**Lesson:** test the neighbours of a fix, not only the fix.

### 4. Fine in PatruFoi, refused by Word
**Found by:** opening saved files in Word.<br>
**Problem:** some documents with a new list were missing one XML declaration. PatruFoi read them happily; Word would not.<br>
**Fix:** the declaration was added, and the file is now checked before it is written.<br>
**Lesson:** an app should not be the only judge of its own output.

### 5. One picture out of sixteen
**Found by:** opening a real presentation after installing 0.9.1.<br>
**Problem:** files from PowerPoint 2010 or later can carry extra data that the importer mistook for the picture's size.
In that file, 15 of 16 pictures disappeared.<br>
**Fix:** the importer now reads the right element; all 16 appear. The new test fails on the old code.<br>
**Lesson:** generated test files are cleaner than real ones.

### 6. Settings lost on exit
**Found by:** noticing leftover temporary files in the user profile.<br>
**Problem:** the app could close before it finished saving the window size. It was lost in 2 of 3 attempts.<br>
**Fix:** the app now waits briefly for pending writes. In the next check, 3 of 3 were saved with nothing left behind.<br>
**Lesson:** a small leftover file can point to a real timing bug.

## What is still open

- Repeat the clean-machine check on the current version, 64-bit and 32-bit.
- Repeat the laptop measurements on the current version.
- Run the tests automatically on every change once the repository is public.
- Try the app with more people who did not help build it.
