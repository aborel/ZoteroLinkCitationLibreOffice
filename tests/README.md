# Test suite for ZoteroCiteLinker.bas

This folder holds the tests used to validate the LibreOffice port of the
ZoteroCiteLinker Word macro. They run the *actual* `ZoteroCiteLinker.bas`
(the file one level up, next to `ZoteroCiteLinker.ott`) inside a real,
headless LibreOffice instance - not a mock or a re-implementation - so a
failure here means the macro itself is broken, not the test.

They were written during development specifically because this port turned
out to have several bugs that were invisible from reading the code (see
"What these tests actually caught" below), so I'd recommend keeping them
around and re-running them after any future edit to `ZoteroCiteLinker.bas`.

## What's here

| File                          | What it is                                                              |
|--------------------------------|--------------------------------------------------------------------------|
| `test_harness.py`              | Shared UNO connection helpers. Not run directly.                        |
| `unit_tests.bas`                | Basic code exercising the pure-logic helpers (JSON parser, regex, bookmark-name assembly). No document changes. |
| `run_unit_tests.py`             | Loads `unit_tests.bas` + the real module, runs it, checks the result.   |
| `build_synthetic_document.py`   | Builds a Writer document that mimics what Zotero's LibreOffice plugin leaves behind (see caveat below). |
| `integration_driver.bas`        | Basic code that runs the real linking engine against the synthetic document and reports what happened. |
| `run_integration_tests.py`      | Wires the above together into an end-to-end pass/fail check against the synthetic document. |
| `real_sample.odt`               | An actual document produced by Zotero 9.0.6 + LibreOffice 26.2 (style: angewandte-chemie), not a simulation. |
| `real_sample_driver.bas`        | Basic code that runs the real linking engine against `real_sample.odt`. |
| `run_real_sample_test.py`       | Wires the above together.                                               |
| `real_sample_grouped.odt`       | A second real Zotero-produced document, same style, containing a grouped/multi-item numeric citation ("[3,4]") alongside two single-item citations. |
| `real_sample_grouped_driver.bas`| Basic code that runs the real linking engine against `real_sample_grouped.odt`. |
| `run_real_sample_grouped_test.py`| Wires the above together.                                              |
| `real_sample_no_bibliography.odt` | A third real Zotero-produced document with citations inserted but no bibliography added yet - an error-path test, not a happy-path one. |
| `real_sample_no_bibliography_driver.bas` | Basic code that runs the real linking engine against `real_sample_no_bibliography.odt`. |
| `run_no_bibliography_test.py`   | Wires the above together - this is the test that would have caught the `Err.Raise` bug (see below). |
| `real_sample_title_fallback.odt` | A fourth real Zotero-produced document where one bibliography entry omits the article title, exercising the author-name fallback search. |
| `real_sample_title_fallback_driver.bas` | Basic code that runs the real linking engine against `real_sample_title_fallback.odt`. |
| `run_title_fallback_test.py`    | Wires the above together.                                              |
| `no_url_bibliography_driver.bas` | Basic code that runs `ZCL_LinkBibliographyURLs` against a synthetic bibliography with no URL in it at all - the ordinary case for most references, not an edge case. |
| `run_no_url_bibliography_test.py` | Wires the above together - this is the test that would have caught the "Index out of defined range" crash reported against a real style with no bibliography URLs (see the bug writeup below). |
| `multiref_driver.bas`           | Basic code that calls `ExtractAuthorYearCitations` directly with both values of `multiRefCommaSep` against the same synthetic citation text. |
| `run_multiref_test.py`          | Wires the above together - checks the two calls produce genuinely different citation counts (see the bug writeup below). |
| `grouped_color_driver.bas`      | Basic code that links `real_sample_grouped.odt`'s citations, requests a specific color, and checks every hyperlinked portion actually got it. |
| `run_grouped_color_test.py`     | Wires the above together - the test that would have caught the grouped-citation coloring bug (see the bug writeup below). |

## Prerequisites

- LibreOffice installed, with the `python3-uno` / `python3-libreoffice-script-provider`
  bindings available to whatever `python3` you run these with (on Debian/Ubuntu:
  `sudo apt install libreoffice-script-provider-python python3-uno`).
- Python 3.

## Running

1. Start a headless LibreOffice instance listening on a UNO socket:

   ```bash
   soffice --headless --invisible --nologo --nofirststartwizard --norestore \
     --accept="socket,host=localhost,port=2002;urp;"
   ```

   Leave this running in its own terminal. (In our own development sandbox
   this process kept getting killed between tool calls whenever there was a
   gap between them - if you're scripting this, don't assume the process
   is still alive after a long pause; check and restart it if needed.)

2. In another terminal, from this folder:

   ```bash
   python3 run_unit_tests.py
   python3 run_integration_tests.py
   python3 run_real_sample_test.py
   python3 run_real_sample_grouped_test.py
   python3 run_no_bibliography_test.py
   python3 run_title_fallback_test.py
   python3 run_no_url_bibliography_test.py
   python3 run_multiref_test.py
   python3 run_grouped_color_test.py
   ```

   All nine exit non-zero and print `FAIL ...` lines on failure; add
   `--port 2003` to any of them if you started LibreOffice on a different
   port.

## What's actually verified vs. what isn't

**Covered:**
- The JSON parser correctly extracts title/author/id/year from a realistic
  `CSL_CITATION` payload, including the "de-quoting" behavior the original
  VBA relied on (`bGroup1Bias`).
- The regex helpers (used for JSON tokenizing and URL/email detection) return
  correct matches without cross-contaminating between matches (see the
  array-aliasing bug below).
- Bookmark-name assembly matches the original algorithm's output exactly for
  a representative citation.
- End-to-end against a **synthetic** document: given a ReferenceMark shaped
  like a real Zotero citation mark and a ReferenceMark shaped like a real
  Zotero bibliography mark, the macro finds the right bibliography entry,
  creates a correctly-named bookmark, and hyperlinks the citation text to it.
  Also covers bibliography URL/email auto-linking, and that unlinking a
  citation removes its bookmark/hyperlink while leaving unrelated web/email
  hyperlinks untouched.
- End-to-end against a **real** Zotero-produced document (`real_sample.odt`,
  numeric style "angewandte-chemie", two single-item citations): the macro
  correctly finds both bibliography entries and hyperlinks `[1]` and `[2]`
  to the right bookmarks. This test is what caught the bugs listed under
  "Confirmed against a real Zotero document" below - the synthetic test
  alone had been passing throughout, while being subtly wrong in ways that
  only a real document exposed.
- End-to-end against a **second real** Zotero-produced document
  (`real_sample_grouped.odt`, same style, a grouped citation "[3,4]" - one
  ReferenceMark whose JSON holds two `citationItems` - alongside two
  single-item citations): the macro correctly splits the group into two
  separate bookmarks/hyperlinks, one per underlying item, with each
  hyperlink spanning only its digit (not the shared `[`/`,`/`]`
  punctuation - by design, see `ZoteroCiteLinker.bas`'s top-of-file notes).
  This document's bibliography also has one entry with 300+ authors and an
  embedded `<text:soft-page-break/>` control character mid-paragraph,
  which didn't disrupt the title search. No code changes were needed for
  this one - it's included as a permanent regression test precisely
  because it passed cleanly and should stay that way.

**Not covered:**
- Only one citation style (angewandte-chemie - bracketed superscript
  numeric) has been checked against real Zotero output, in two documents.
  Both single-item citations (`[1]`) and grouped numeric citations
  (`[3,4]`) are now confirmed against real output. **Author-year styles**
  (`ExtractAuthorYearCitations` - apa, chicago-author-date,
  elsevier-harvard, etc.), including grouped author-year citations like
  `(Smith, 2020; Jones, 2021)`, are still only validated against
  hand-constructed synthetic data - please test with a real document using
  one of those styles and send over a sample if something doesn't line up.
- The Ribbon-equivalent toolbar embedded in `ZoteroCiteLinker.ott` is
  verified to survive a save/reload with its buttons pointing at the right
  macros, to have a proper display name ("Zotero Citation Linker"), and -
  as of the fix described in "A twelfth bug" below - to appear once the
  user has enabled/trusted macros for the document (the same one-time
  action required before any of this template's functionality works at
  all), confirmed against a real (non-headless) LibreOffice session on a
  fresh profile, not just a headless one and not a profile contaminated by
  earlier test runs (read that section - an earlier version of this exact
  bullet point reported this as unconditionally fixed, which was itself a
  bug in how it was tested). Nobody has still actually clicked the buttons
  in a real, interactive session, though (only invoked the underlying
  macros directly via the script provider, which is how every other test in
  this suite works too).
- `IsZoteroRunning()`'s cross-platform process-detection shell-out has only
  been smoke-tested for "doesn't crash or hang" - not exercised on Windows,
  and not confirmed to correctly detect Zotero on any platform (it defaults
  to assuming Zotero *is* running if detection fails, so a false negative
  here fails safe rather than blocking you).

## Why result files instead of return values?

You'll notice both `.bas` drivers write their result to a temp file
(`WriteResult`) instead of just `Function`-returning a string. This wasn't
the first approach - it's a workaround. Basic `Function`s invoked through
LibreOffice's `XScriptProvider` (the `vnd.sun.star.script:...` URI mechanism
used to call a macro embedded in a document from outside) did not reliably
marshal a return value back across the bridge in our testing - `invoke()`
came back as `(None, (), ())` even when the Basic side completed
successfully and the `Function` clearly set its return variable. Writing to
a file and reading it back from Python sidesteps that entirely. If you're
extending these tests, follow the same pattern rather than relying on the
script's return value.

## Bugs these tests actually caught

Worth knowing if you modify `ZoteroCiteLinker.bas`, since none of these were
visible from just reading the VBA-to-Basic port line by line - each one only
surfaced by actually running the code:

**Caught by the synthetic tests, before any real Zotero document was available:**

1. **`Optional x As Long = -2`** - StarBasic, unlike VBA, doesn't support
   default values on `Optional` parameters. Silently a compile error.
2. **`InStrRev`** - doesn't exist in StarBasic at all.
3. **Array aliasing** - a loop that built a match array by reusing one
   `Dim row(2) As Variant` across iterations ended up with every "extracted"
   match silently pointing at the same underlying array, so only the *last*
   regex match ever survived. Fixed by using `Array(...)` to allocate a
   fresh array each iteration.
4. **Missing `bGroup1Bias`** - the original VBA's JSON tokenizer
   deliberately extracts regex capture group 1 (the de-quoted string
   content) instead of the whole match, for quoted-string tokens. The first
   port missed this, so every JSON key/value still had its surrounding
   quote characters, silently breaking every lookup.
5. **`com.sun.star.text.ReferenceMarks` doesn't support `createEnumeration()`**
   - only `com.sun.star.text.Text` does. Several loops assumed otherwise.
6. **`bAbsorb=False` doesn't wrap a range on `Bookmark`/`ReferenceMark`
   insertion** - despite text remaining in the document either way, the
   mark's own anchor comes back empty unless you pass `bAbsorb=True`. This
   affected the module's own `AddBookmark` helper (fixed) as well as this
   test suite's own document-construction code (also fixed).

**Caught only once a real Zotero-produced document (`real_sample.odt`) became
available - the synthetic tests above had been green the whole time despite
these:**

7. **The bibliography isn't a ReferenceMark at all.** Real Zotero output
   stores it as a named `TextSection` (`<text:section text:name="ZOTERO_BIBL
   {...} CSL_BIBLIOGRAPHY <random-suffix>">`), a different UNO service
   reached through `getTextSections()`, not `getReferenceMarks()`.
   `FindBibliographyMark()` was silently never finding the bibliography on
   any real document - it just happened to "work" in the synthetic test
   because that test built its fixture as a ReferenceMark (an incorrect
   assumption baked into both the module *and* the test at the same time).
   `FindBibliographyMark()` now checks `getTextSections()` first, with a
   `getReferenceMarks()` fallback for safety.
8. **`fieldType` preference value is `"ReferenceMark"` (singular), not
   `"ReferenceMarks"`.** The module's guard was checking for the plural
   form and would have rejected every real document with a "storage type
   not supported" error. Also fixed in the synthetic test's own fixture
   (`build_synthetic_document.py`), which had made the same wrong
   assumption.
9. **Citation mark names have a random uniqueness suffix appended after the
   JSON** (e.g. `... CSL_CITATION {...} RNDudm7SHLiPO`), to keep mark names
   document-unique. Turned out to need no code change - the JSON parser's
   own recursive brace-matching already stops at the JSON's real closing
   `}` and ignores whatever trailing text follows - but this was confirmed
   by testing, not assumed.
10. **`ZOTERO_PREF_*` properties are split across multiple numbered document
    properties** (`ZOTERO_PREF_1`, `ZOTERO_PREF_2`, ...) once the data gets
    long enough. Confirms `ExtractZoteroPrefData`'s sort-and-concatenate
    approach was necessary, not defensive over-engineering.

**`real_sample_grouped.odt` (grouped numeric citation "[3,4]") found no new
bugs** - `ExtractSerialNumberCitations`'s multi-item splitting worked
correctly on the first try against real output, including correctly
producing per-digit (not per-bracket) hyperlinks and surviving a bibliography
paragraph with an embedded `soft-page-break`. It's kept as a permanent
regression test specifically *because* it's currently green - if a future
change to the character-scanning logic breaks it, this is what will catch it.

**`real_sample_no_bibliography.odt` caught a different class of bug entirely
- one that had been present since the very first version of this port and
invisible to every test up to this point, including both real-sample tests
above:**

11. **`Err.Raise <number>, <source>, <description>` does not work in this
    StarBasic environment.** Calling it does not raise the error you asked
    for - it raises error 91, "Object variable not set", regardless of what
    you actually passed. Every one of the module's five `Err.Raise` call
    sites had this bug. In practice this meant every intended
    "here's what's wrong and how to fix it" message (missing preferences,
    unrecognized citation style, **missing bibliography**) was replaced by
    a confusing, generic runtime error that gave the user no indication of
    what actually went wrong or where. This is what a real user hit: a
    document with citations already inserted but no bibliography added yet
    (a completely ordinary, common state - Zotero's own
    `bibliographyStyleHasBeenSet` preference was `"0"`), which should have
    produced a friendly "please add a bibliography first" message and
    instead crashed the macro entirely. Fixed by removing `Err.Raise`
    everywhere in favor of `Function`s returning `Nothing` (checked
    explicitly by the caller) or, where that's not natural, simply
    degrading gracefully (e.g. producing an empty citation list instead of
    crashing) rather than using StarBasic's exception mechanism.

**`real_sample_title_fallback.odt` found no new bugs either, but confirmed
two things that had only ever been exercised by hand-picked synthetic
data:** the module falls back to matching on the first author's surname
when a bibliography entry has no title at all (a real, common case - some
reference types like arXiv preprints often render without a title in
certain citation styles), and the hand-rolled JSON tokenizer correctly
handles a citation whose `abstract` field is full of LaTeX (backslash
escapes, `$...$` math mode, and literal `{`/`}` characters that are part of
the string's *content*, not JSON structure). This is also the report site
for a "no visible result" question that turned out not to be a bug at all -
see the note in `ZoteroCiteLinker.bas` (and ask if you're unsure): linking a
citation deliberately doesn't change its color or add underline, so a fully
successful run can look like nothing happened unless you Ctrl+click a
citation or run "Change Citation Color" afterward.

Why did the four happy-path real-sample tests all miss the `Err.Raise` bug?
Every one of them was a document where linking should fully succeed - none
of them ever took an error branch. `real_sample_no_bibliography.odt` is the
first test in this suite built specifically to exercise an *expected
failure* path rather than the successful case, and it's why the earlier
tests being green didn't mean the module was correct: they'd simply never
touched roughly a third of its code (every error-signaling path).

Point being: bugs 7-10 were invisible to a synthetic-only test suite because
the same wrong assumption was baked into the test fixture as into the module
it was testing. Bug 11 was invisible to *every* test - including real-sample
ones - because none of them exercised a failure path. A synthetic test can
prove the code does what you *think* Zotero does; a real-sample happy-path
test can prove linking works; neither can prove error handling works unless
you specifically construct a document that's supposed to fail. If you're not
going to keep testing against real documents (including ones designed to
hit error paths) periodically, treat everything outside of what these five
real samples cover as unverified - author-year styles in particular, and any
other error message in the module besides "no bibliography found" (missing
preferences and unrecognized citation style are fixed the same way but have
no dedicated real-sample regression test, since no real document naturally
exercises them - see `unit_tests.bas` if you want to add synthetic coverage
for those instead).

## A twelfth bug: the toolbar existed but was invisible by default

Not caught by any of the `.odt` samples above - this one's specific to
`build_ott_template.py`, not `ZoteroCiteLinker.bas` itself, and was found by
a user asking "where are the buttons?" after everything else started working.

The toolbar `build_ott_template.py` adds to the `.ott` was being created
correctly (right buttons, right macro URLs, survived save/reload) but was
never actually **shown**. LibreOffice, unlike Word's Ribbon customization (a
`.dotm`'s `customUI14.xml` auto-displays its Ribbon tab the moment the
template loads), does not automatically display a document's custom
toolbars just because they exist - a toolbar a document defines starts out
hidden until something shows it, and nothing was doing that.

**This bug took three attempts to actually fix, and the first "fix" was a
false positive that got reported as confirmed working when it wasn't.**
Worth reading in full if you ever touch toolbar handling in
`build_ott_template.py` - each wrong turn here is a real trap, not just
narrative color.

1. **First attempt: call `showElement()` on the toolbar during the build,
   right before saving.** This looked confirmed: build the file, reopen it
   in a real (non-headless) LibreOffice session on a virtual display, and
   `isElementVisible()` came back `True`. That result was real, but the
   conclusion drawn from it was wrong - the same LibreOffice *profile* had
   been reused across several earlier test runs in the same debugging
   session, and it turned out LibreOffice caches a toolbar's last shown/
   hidden state **per user profile, keyed by the toolbar's resource ID**,
   independent of which document is open. A profile that has ever shown
   `private:resource/toolbar/zoterociteLinkerToolbar` before keeps showing
   it for *any* document that defines a toolbar with that same ID -
   including a brand new file that had never been built with the
   "fix" at all. Confirmed directly: pointing the same stale profile at a
   copy of the .ott built *without* the `showElement()` step, and even at a
   file with a totally different filename it had never seen, both still
   showed the toolbar as visible. A genuinely fresh profile - simulating an
   actual new user - showed the unmodified truth: `showElement()` during the
   build has no effect on the saved file at all. Unzipping a built `.ott`
   confirms it: `Configurations2/toolbar/*.xml` stores the toolbar's
   *contents* (which buttons exist), and nothing anywhere in the file
   records whether it should start visible. ODF has no in-document
   mechanism for that.
2. **Second attempt: bind a macro to the document's `OnLoad` event.**
   Compiles, looks correct, never fires. Opening a `.ott` via
   `loadComponentFromURL` creates an untitled document (confirmed by
   checking the resulting document's `URL`, which comes back empty) - i.e.
   it goes through the "new document from a template" path, not "load an
   existing document", and `OnLoad` is for the latter.
3. **Third attempt, the one now in place: bind to `OnNew` instead.** Still
   didn't appear to fire in initial testing - binding it, reopening, and
   checking produced nothing. The actual cause, found by binding several
   candidate events at once with a marker file per event and testing them
   together: LibreOffice's default (Medium) macro security setting silently
   skips **all** document-event-bound macros for a document it doesn't yet
   trust - not just this one, this is the same one-time trust decision Word
   shows via "Enable Content" for a `.dotm`. With macro security lowered
   (simulating a user who has already trusted the document, which is
   required before *any* of this template's macros work, not just the
   toolbar), `OnNew` fires correctly, and the toolbar shows every time
   thereafter. Confirmed end to end: instrumented the actual delivered
   `ZoteroCiteLinker.ott` with marker-file writes inside the bound Sub,
   confirmed `OnNew` fires and `isElementVisible()` reports `True`
   immediately afterward - checked from Python independently of the Basic
   side, on a profile that had never touched this toolbar resource ID
   before, ruling out the exact caching trap from attempt 1.

Two smaller, unambiguous fixes bundled in alongside the above:

- **The toolbar had no display name** (`UIName` was never set), so even a
  user who found it via View > Toolbars would have seen a blank or
  unhelpful entry.
- **This entire class of bug genuinely cannot be checked from a plain
  headless LibreOffice instance**, unlike everything else in this suite.
  Headless mode's `isElementVisible()` always reports `False` regardless of
  what's actually saved or bound, since there's no real window for a
  toolbar to render in - a `False` result there is meaningless, not a
  failing test. Confirming any of this required a *real* (non-headless)
  LibreOffice session against a virtual framebuffer (`Xvfb`), and even then,
  reusing a profile across runs was actively misleading rather than merely
  unhelpful. If you modify toolbar handling in `build_ott_template.py` in
  the future: use a real display, use a **freshly created** profile
  directory for the check that's supposed to be authoritative, and don't
  trust a `True` result from a profile any earlier test in the same session
  has touched.

**What an actual user should expect, accurately, this time:** the very
first time you open a document created from `ZoteroCiteLinker.ott`,
LibreOffice will show its normal "macros have been disabled" warning bar
(default security setting, same as any macro-enabled document) - none of
this template's functionality, including the toolbar, works until you
enable macros for it, same as any other macro-enabled office document. Once
you do, the toolbar appears immediately and reliably on every document
created from the template from then on - confirmed, this time, against a
profile with no prior exposure to this toolbar at all.

## A thirteenth bug: crashing whenever a bibliography had no URLs at all

Caught by a user running `ZCL_LinkBibliographyURLs` against a real citation
style where none of the bibliography entries happen to contain a URL - the
ordinary case for most references, not an edge case, which is exactly why
this one was so overdue to be found.

`RegexFindAllWithPos` (used by both `ConvertTextToHyperlinks` and
`ConvertEmailsToHyperlinks`) needs to return an empty result when a search
finds zero matches. The code for that was:

```basic
Dim empty(-1) As Variant
RegexFindAllWithPos = empty
```

This looks like a reasonable "empty array" idiom - and would work in some
other Basic dialects - but **StarBasic rejects any explicit negative array
bound outright**, for any element type: `Dim x(-1)` or `ReDim x(-1)` always
raises error 9, "Index out of defined range", the moment you try to
construct (or even just reference) the array. So the "no matches" path
itself was the crash - not a corner case within it. The exact same bug,
independently, existed in four more places: the three character-scanning
citation extractors (`ExtractAuthorYearCitations`, `ExtractNumberInBrackets`,
`ExtractSerialNumberCitations`) and `ExtractCitations`'s unsupported-style
fallback all used the equivalent `ReDim citations(0 To -1)` for the same
"return nothing" purpose, and would have crashed the same way if a citation
mark ever produced zero valid citations.

The fix, applied in all five places: declare the array with **no bound at
all** (`Dim x() As Variant`) and, where it needs resetting after already
being sized, `ReDim x()` with empty parentheses - confirmed via direct
testing to produce a genuine zero-length array (`LBound=0`, `UBound=-1`)
without error, for both `Variant` and user-defined `Type` element arrays.
A `For i = LBound(x) To UBound(x)` loop over the result correctly runs zero
iterations, which is all every caller of these functions actually needed.

Why didn't any of the four real-sample regression tests catch this? Every
bibliography entry in all four sample documents happens to contain at least
one URL or one grouped citation with more than zero items - none of them
exercised the "genuinely nothing matched" path in any of the five affected
functions. `run_no_url_bibliography_test.py` is a synthetic test built
specifically to hit that path (a bibliography entry with no URL in it, full
stop), rather than relying on a real document happening to have the right
shape.

## Toolbar buttons now show icons instead of text labels

A user-requested improvement, not a bug fix: `build_ott_template.py` now
generates a small (16px) and large (24px) icon for each of the 8 toolbar
buttons and registers them via LibreOffice's `XImageManager`, with each
toolbar item's `Style` property set to icon-only (`com.sun.star.ui.
ItemStyle.ICON`) so they display as icons regardless of the user's global
toolbar icon/text preference. Confirmed by screenshot on a real (non-
headless) display - `isElementVisible()`/`hasImage()` checks alone don't
prove icons actually *render*, only that they're registered, so this one
genuinely needed a visual check, not just an API-level one.

The icons themselves (`icons/*.png`) were generated once via `gen_icons.py`
(requires Pillow) and are embedded as base64 data directly in
`build_ott_template.py`, so running the build script itself still has no
new dependencies - Pillow is only needed if you want to redesign the icons,
not to build the template. `gen_icons.py` prints ready-to-paste `ICONS_24`/
`ICONS_16` Python dicts when run; the source `icons/*.png` files are
included for reference/editing, not because `build_ott_template.py` reads
them at build time (it doesn't - it only reads the embedded base64).

## A fourteenth bug (and one piece of dead code): a parameter that was never actually respected

Found not by a user hitting a symptom, but by a code-review pass looking
specifically for simplification opportunities - a reminder that "simplify
this" and "is this correct" often turn out to be the same question.

`ExtractAuthorYearCitations` takes a `multiRefCommaSep` parameter that's
supposed to control whether commas *within* a single grouped citation split
it into multiple citations (used differently by different styles - `False`
for molecular-plant/chicago-author-date/modern-language-association, `True`
for apa/elsevier-harvard/etc., per `ExtractCitations`' dispatch table).
Right after the `Optional` parameter declarations, the function had:

```basic
multiRefCommaSep = True ' VBA default; callers below override where needed via param
```

This unconditionally *overwrote* the parameter the instant the function
started, regardless of what the caller passed. The comment describes what
was clearly the original intent (a default that callers can override) but
the code does the opposite - it stomps the override. In practice this meant
the `False` styles never got their intended "leave commas alone, only split
on semicolons/parens" behavior; they always behaved as if `True` had been
passed.

**Why this survived every test in this suite up to now:** every real-sample
document, and the synthetic integration test, exercises styles that
either (a) call with `multiRefCommaSep:=True` already (so the bug had no
effect) or (b) don't hit a citation shape where the difference is visible
(a comma has to appear *after* a digit has already been seen within the same
grouped citation for the two settings to diverge at all - see
`multiref_driver.bas` for the specific text pattern, `"2020a, b,"`,
engineered to trigger exactly that). No existing real sample happens to use
one of the affected styles with that specific shape.

Fixed by deleting the stray line - `multiRefCommaSep` now genuinely comes
from the caller, which is presumably what it was always meant to do. Added
`run_multiref_test.py`, which calls `ExtractAuthorYearCitations` directly
with both parameter values against the same text and checks the resulting
citation counts differ (1 vs 2) - this is a synthetic, not real-document,
test: the affected styles (molecular-plant, chicago-author-date,
modern-language-association) still have no real-sample coverage in this
suite at all, so this only proves the parameter is respected, not that real
Zotero output in one of those styles links correctly end to end.

Also removed while addressing this: `ExtractNumberInBrackets` (defined,
never called - confirmed dead in the original VBA source as well as this
port) and `DicHas` (defined, never called). Deleting dead code has no
behavioral effect and needed no new test - it's here because both were
found and removed in the same pass as the bug above, not because either
was itself broken.

## Consolidating duplicated logic

A follow-up pass, not bug-driven this time - a code-review pass had
previously identified five places where the same logic was duplicated
across 2-3 call sites each. All five were consolidated into shared helpers,
each verified against the full test suite (all 8 tests, unchanged)
immediately after the change, one consolidation at a time rather than as
one large edit:

1. **Citation-metadata population** (`PopulateCitationMetadata`) - the
   ~8-line block building a `CitationRec`'s title/id/author/year from parsed
   JSON was duplicated in `ExtractAuthorYearCitations`,
   `ExtractSerialNumberCitations`, and `ZoteroLinkCitation`'s single-item
   fast path. Now one helper, called from all three (confirmed StarBasic
   correctly supports passing a `Type` array element like `citations(i)` by
   reference into a `Sub` parameter - verified directly before relying on
   it, given this codebase's history of StarBasic behaving unlike VBA in
   ways that only show up at runtime).
2. **Citation-mark iteration** (`GetCitationCursors`) - the "find every
   Zotero citation ReferenceMark, get a cursor for its anchor" search was
   duplicated in `SetZoteroCitationColor` and `SetZoteroCitationStyle`. Now
   one helper returning an array of cursors; each setter just loops over it
   applying its own single property.
3. **URL/email hyperlink conversion** (`ConvertMatchesToHyperlinks`) -
   `ConvertTextToHyperlinks` and `ConvertEmailsToHyperlinks` shared the same
   paragraph-iteration and regex-match loop, differing only in the pattern,
   the URL prefix (`""` vs `"mailto:"`), and whether trailing sentence
   punctuation gets trimmed off a match (URLs only). Both functions still
   exist under their original names as thin wrappers, so nothing calling
   them (`ZCL_LinkBibliographyURLs`, `ZCL_LinkEmails`) needed to change.
4. **Hyperlink removal** (`ClearHyperlinksWhere`) - `FuncZoteroUnlinkCitations`
   and `FuncZoteroUnlinkWebLinks` shared the same paragraph/portion double-
   loop, differing only in which category of link (`CITE_` vs `HTTP`/
   `MAILTO:`) actually gets cleared. The citation-specific bookmark cleanup
   in `FuncZoteroUnlinkCitations` (unique to it) stayed separate.
5. **Regex match scanning** (`FindAllMatchBounds`) - the riskiest of the
   five, and the only one where the two original functions genuinely built
   different result shapes (`RegexFindAll` de-quotes matches via
   `bGroup1Bias`; `RegexFindAllWithPos` returns raw position/length/text
   triples), so a full merge wasn't possible. Instead, just the
   `searchForward` loop itself - including its trickiest part, the zero-
   length-match guard that prevents an infinite loop - was pulled into a
   shared function returning raw match boundaries (including capture-group-1
   offsets), leaving each caller to build its own result shape from those
   boundaries. Given `RegexFindAll` drives JSON tokenizing (used by
   everything downstream, including all real-sample tests) and
   `RegexFindAllWithPos` drives URL/email linking, this one got the most
   scrutiny: full regression suite after the change, no shortcuts.

**Net effect:** total line count barely moved (1386 -> 1377 non-comment
lines) - most of the raw savings from removing duplicate blocks went
straight back into documenting each new shared helper, matching this file's
existing convention of a comment explaining *why* above nearly everything.
The real improvement isn't fewer lines, it's fewer places a future fix has
to be applied more than once: all five of these patterns previously needed
a bug fixed 2-3 times to be fixed everywhere it mattered (arguably how bugs
7-11 above went unnoticed in some code paths after being fixed in others).
Now each one is fixed, or breaks, in exactly one place.

## A fifteenth bug: coloring only ever reached the first citation in a group

Found by a user running "Change Citation Color" after linking: the first
in-text citation took the requested color, the rest didn't.

`SetZoteroCitationColor` (via `GetCitationCursors`, both before and after
the consolidation pass above - this bug predates that refactor, which only
moved the loop, not the underlying cursor strategy) built one `TextCursor`
per Zotero **ReferenceMark's full anchor** and set `CharColor` on it. That
works for a single-item citation, where the whole mark *is* one hyperlink.
It silently failed for a **grouped** citation like `"[3,4]"` - one
ReferenceMark whose anchor spans two separately-hyperlinked sub-portions
(`"3"` links to one bookmark, `"4"` to a different one) plus unlinked
punctuation (`"["`, `","`, `"]"`).

The failure mode is subtle enough to be worth spelling out, since it won't
show up in an API-level check the way most bugs in this project did:
setting `CharColor` on a cursor spanning that mixed-hyperlink range, then
immediately reading `.CharColor` back **from that same cursor**, reports the
newly-requested color correctly. But the actual rendered color of the
individually-hyperlinked `"3"` and `"4"` runs never changes - they stay
whatever LibreOffice's default hyperlink color is (a dark blue, `RGB` value
`128`), forever, regardless of what's requested. The cursor-level read lies;
only checking the actual text portions (`ThisComponent.getText().
createEnumeration()` down to portion level, filtering by `HyperLinkURL`)
reveals the real state. This is why the fix for bug 11 (`Err.Raise`) and
this one both eventually needed the same debugging move: don't trust a
property read back from the object you just wrote to when a citation was
"the first `Sub` you happen to test" - a document with only single-item
citations (as most of this suite's fixtures are, deliberately, since they
came from real, mostly non-grouped, documents) would never surface this.

**Fix:** `GetCitationCursors` now walks the document's actual hyperlinked
text portions directly - the same technique `ClearHyperlinksWhere`
(consolidated for the unlink case above) already used correctly - collecting
every portion whose `HyperLinkURL` targets one of our `Cite_...` bookmarks,
rather than one cursor per ReferenceMark. Each portion then gets its own
property assignment instead of being folded into one assignment over a
range it doesn't uniquely occupy. This also fixes `SetZoteroCitationStyle`
("Set Citation Style"), which shares `GetCitationCursors` via the
consolidation above and would have had the identical failure mode, though
no user had reported it yet.

`run_grouped_color_test.py` links `real_sample_grouped.odt` (already in
this suite), requests a color, and checks every hyperlinked portion actually
received it - including the two individually-linked digits from the grouped
mark, not just whichever citation happened to come first.
