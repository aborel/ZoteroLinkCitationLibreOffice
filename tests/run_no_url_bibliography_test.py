#!/usr/bin/env python3
"""
Regression test: ZCL_LinkBibliographyURLs against a bibliography entry that
contains no URL at all - the ordinary, ubiquitous case for most references,
not an edge case. Synthetic (no real Zotero document needed) since the bug
was purely in RegexFindAllWithPos's "zero matches" path.

Prerequisites: a headless LibreOffice instance listening on a UNO socket.
See README.md for how to start one.

Usage:
    python3 run_no_url_bibliography_test.py [--port 2002]
"""
import argparse
import os
import tempfile

import uno
from test_harness import connect, load_module_into_doc, invoke_macro, read_result_file, remove_if_exists, make_prop

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_PATH = os.path.join(HERE, "..", "ZoteroCiteLinker.bas")
DRIVER_PATH = os.path.join(HERE, "no_url_bibliography_driver.bas")
RESULT_PATH = os.path.join(tempfile.gettempdir(), "zcl_no_url_bibliography_result.txt")

PARA_BREAK = uno.getConstantByName("com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK")
BIBLIOGRAPHY_TEXT = "Smith, J. (2020). A paper with no URL at all. Journal of Nothing."


def build_document(desktop):
    doc = desktop.loadComponentFromURL(
        "private:factory/swriter", "_blank", 0, (make_prop("Hidden", True),)
    )
    text = doc.getText()
    cursor = text.createTextCursor()
    text.insertString(cursor, "References", False)
    text.insertControlCharacter(cursor, PARA_BREAK, False)
    text.insertString(cursor, BIBLIOGRAPHY_TEXT, False)

    sd = doc.createSearchDescriptor()
    sd.SearchString = BIBLIOGRAPHY_TEXT
    found = doc.findFirst(sd)
    bibl_range = text.createTextCursorByRange(found)

    biblio_mark = doc.createInstance("com.sun.star.text.ReferenceMark")
    biblio_mark.setName('ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY')
    text.insertTextContent(bibl_range, biblio_mark, True)  # bAbsorb=True - see build_synthetic_document.py

    return doc


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=2002)
    args = parser.parse_args()

    with open(MODULE_PATH, "r", encoding="utf-8") as f:
        module_src = f.read()
    with open(DRIVER_PATH, "r", encoding="utf-8") as f:
        driver_src = f.read()
    combined_src = module_src + "\n\n" + driver_src

    remove_if_exists(RESULT_PATH)

    ctx, smgr, desktop = connect(args.port)
    doc = build_document(desktop)
    try:
        load_module_into_doc(doc, combined_src, library_name="ZCLNoUrlTest", module_name="ZoteroCiteLinker")
        invoke_macro(doc, "ZCLNoUrlTest", "ZoteroCiteLinker", "RunNoUrlBibliographyTest")
    finally:
        doc.close(False)

    result = read_result_file(RESULT_PATH)
    if result is None:
        print("FAIL: no result file was written (the module likely failed to compile)")
        raise SystemExit(1)

    print(result)

    if result.strip() != "NO_ERROR":
        print("FAIL: expected NO_ERROR, got the above instead")
        raise SystemExit(1)

    print("\nALL NO-URL-BIBLIOGRAPHY CHECKS PASSED")


if __name__ == "__main__":
    main()
