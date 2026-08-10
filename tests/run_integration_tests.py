#!/usr/bin/env python3
"""
End-to-end integration test for ZoteroCiteLinker.bas.

Builds a synthetic document that mimics real Zotero-inserted content
(see build_synthetic_document.py), runs the core linking engine against it,
exercises bibliography URL/email activation, then unlinks the citation and
checks that the URL/email links were left alone.

Prerequisites: a headless LibreOffice instance listening on a UNO socket.
See README.md for how to start one.

Usage:
    python3 run_integration_tests.py [--port 2002]
"""
import argparse
import os
import re
import tempfile

from test_harness import connect, load_module_into_doc, invoke_macro, read_result_file, remove_if_exists
from build_synthetic_document import build_synthetic_zotero_document

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_PATH = os.path.join(HERE, "..", "ZoteroCiteLinker.bas")
DRIVER_PATH = os.path.join(HERE, "integration_driver.bas")
RESULT_PATH = os.path.join(tempfile.gettempdir(), "zcl_integration_test_result.txt")

EXPECTED_AFTER_LINK = {
    "citeBookmarkFound=True": "citation bookmark should exist after linking",
    "citeLinkOk=True": "citation text should be hyperlinked after linking",
    "urlLinkOk=True": "bibliography URL should be hyperlinked",
    "mailLinkOk=True": "bibliography email should be hyperlinked",
}
EXPECTED_AFTER_UNLINK = {
    "citeBookmarkFound=False": "citation bookmark should be gone after unlinking",
    "citeLinkOk=False": "citation hyperlink should be gone after unlinking",
    "urlLinkOk=True": "bibliography URL should survive unlinking citations",
    "mailLinkOk=True": "bibliography email should survive unlinking citations",
}


def check(block_text, expectations, label):
    ok = True
    for needle, description in expectations.items():
        if needle not in block_text:
            print("FAIL [%s]: %s (expected %r)" % (label, description, needle))
            ok = False
    return ok


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=2002)
    args = parser.parse_args()

    with open(MODULE_PATH, "r", encoding="utf-8") as f:
        module_src = f.read()
    with open(DRIVER_PATH, "r", encoding="utf-8") as f:
        driver_src = f.read()

    # RunIntegrationTest calls several Private subs in ZoteroCiteLinker.bas
    # directly, so - same as the unit tests - it must live in the same module.
    combined_src = module_src + "\n\n" + driver_src

    remove_if_exists(RESULT_PATH)

    ctx, smgr, desktop = connect(args.port)
    doc = build_synthetic_zotero_document(desktop)
    try:
        load_module_into_doc(doc, combined_src, library_name="ZCLIntegrationTest", module_name="ZoteroCiteLinker")
        invoke_macro(doc, "ZCLIntegrationTest", "ZoteroCiteLinker", "RunIntegrationTest")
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

    blocks = re.split(r"=== (\w+) ===", result)
    # blocks looks like ['', 'AFTER_LINK', '<text>', 'AFTER_UNLINK', '<text>']
    sections = dict(zip(blocks[1::2], blocks[2::2]))

    ok = True
    if "AFTER_LINK" in sections:
        ok &= check(sections["AFTER_LINK"], EXPECTED_AFTER_LINK, "AFTER_LINK")
    else:
        print("FAIL: AFTER_LINK section missing from result")
        ok = False

    if "AFTER_UNLINK" in sections:
        ok &= check(sections["AFTER_UNLINK"], EXPECTED_AFTER_UNLINK, "AFTER_UNLINK")
    else:
        print("FAIL: AFTER_UNLINK section missing from result")
        ok = False

    if ok:
        print("\nALL INTEGRATION CHECKS PASSED")
    else:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
