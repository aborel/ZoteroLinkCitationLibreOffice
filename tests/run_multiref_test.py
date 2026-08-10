#!/usr/bin/env python3
"""
Regression test for the multiRefCommaSep bug: ExtractAuthorYearCitations used
to silently discard its multiRefCommaSep argument, always behaving as if it
were True regardless of what was actually passed - defeating the False case
used by molecular-plant, chicago-author-date, and modern-language-association
in ExtractCitations' dispatch table.

Calls ExtractAuthorYearCitations directly against a synthetic citation text
engineered to diverge under the two settings, and checks the resulting
citation counts genuinely differ (1 vs 2). No real Zotero document needed -
this is purely about the character-scanning algorithm respecting its
parameter, independent of any document/citation-mark structure.

Prerequisites: a headless LibreOffice instance listening on a UNO socket.
See README.md for how to start one.

Usage:
    python3 run_multiref_test.py [--port 2002]
"""
import argparse
import os
import tempfile

from test_harness import connect, new_hidden_writer_doc, load_module_into_doc, invoke_macro, read_result_file, remove_if_exists

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_PATH = os.path.join(HERE, "..", "ZoteroCiteLinker.bas")
DRIVER_PATH = os.path.join(HERE, "multiref_driver.bas")
RESULT_PATH = os.path.join(tempfile.gettempdir(), "zcl_multiref_result.txt")

CITATION_TEXT = "See (Smith 2020a, b, Jones 2021) for details."


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=2002)
    args = parser.parse_args()

    with open(MODULE_PATH, "r", encoding="utf-8") as f:
        module_src = f.read()
    with open(DRIVER_PATH, "r", encoding="utf-8") as f:
        driver_src = f.read()

    # ExtractAuthorYearCitations and CitationRec are Private/module-scoped -
    # same requirement as unit_tests.bas - so the driver has to live in the
    # same module, not a separate one.
    combined_src = module_src + "\n\n" + driver_src

    remove_if_exists(RESULT_PATH)

    ctx, smgr, desktop = connect(args.port)
    doc = new_hidden_writer_doc(desktop)
    try:
        text = doc.getText()
        cursor = text.createTextCursor()
        text.insertString(cursor, CITATION_TEXT, False)

        load_module_into_doc(doc, combined_src, library_name="ZCLMultiRefTest", module_name="ZoteroCiteLinker")
        invoke_macro(doc, "ZCLMultiRefTest", "ZoteroCiteLinker", "TestMultiRefFix")
    finally:
        doc.close(False)

    result = read_result_file(RESULT_PATH)
    if result is None:
        print("FAIL: no result file was written (the module likely failed to compile)")
        raise SystemExit(1)

    print(result)

    if result.startswith("ERROR:"):
        print("FAIL: macro raised an error - see above")
        raise SystemExit(1)

    if "countFalse=1" not in result:
        print("FAIL: expected countFalse=1 (comma-splitting should NOT happen when multiRefCommaSep=False)")
        raise SystemExit(1)

    if "countTrue=2" not in result:
        print("FAIL: expected countTrue=2 (comma-splitting SHOULD happen when multiRefCommaSep=True)")
        raise SystemExit(1)

    print("\nALL MULTIREF CHECKS PASSED")


if __name__ == "__main__":
    main()
