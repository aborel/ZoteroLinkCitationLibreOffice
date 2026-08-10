#!/usr/bin/env python3
"""
Regression test against real_sample.odt - an actual document produced by
Zotero 9.0.6 + LibreOffice 26.2 (style: angewandte-chemie), not a synthetic
simulation. This is the strongest test in this suite.

Prerequisites: a headless LibreOffice instance listening on a UNO socket.
See README.md for how to start one.

Usage:
    python3 run_real_sample_test.py [--port 2002]
"""
import argparse
import os
import shutil
import tempfile

from test_harness import connect, load_module_into_doc, invoke_macro, read_result_file, remove_if_exists, make_prop

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_PATH = os.path.join(HERE, "..", "ZoteroCiteLinker.bas")
DRIVER_PATH = os.path.join(HERE, "real_sample_driver.bas")
SAMPLE_PATH = os.path.join(HERE, "real_sample.odt")
RESULT_PATH = os.path.join(tempfile.gettempdir(), "zcl_real_sample_result.txt")

# What we expect after linking real_sample.odt: two numeric citations, each
# hyperlinked to a bookmark whose name is derived from the corresponding
# bibliography entry's Zotero item ID.
EXPECTED_BOOKMARKS = ["Cite_id23151_Kidney_spe_2026_Gagnieux", "Cite_id1757_Swimming_w_1997_Banozic"]
EXPECTED_HYPERLINKS = [
    ("[1]", "#Cite_id23151_Kidney_spe_2026_Gagnieux"),
    ("[2]", "#Cite_id1757_Swimming_w_1997_Banozic"),
]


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

    # Work on a throwaway copy so the checked-in sample never gets mutated.
    work_copy = os.path.join(tempfile.gettempdir(), "zcl_real_sample_work.odt")
    shutil.copy(SAMPLE_PATH, work_copy)

    ctx, smgr, desktop = connect(args.port)
    doc = desktop.loadComponentFromURL(
        "file://" + work_copy, "_blank", 0, (make_prop("Hidden", True),)
    )
    try:
        load_module_into_doc(doc, combined_src, library_name="ZCLRealSampleTest", module_name="ZoteroCiteLinker")
        invoke_macro(doc, "ZCLRealSampleTest", "ZoteroCiteLinker", "RunRealSampleTest")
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

    ok = True
    for expected_bookmark in EXPECTED_BOOKMARKS:
        if ("[" + expected_bookmark + "]") not in result:
            print("FAIL: expected bookmark not found: %s" % expected_bookmark)
            ok = False

    for text, url in EXPECTED_HYPERLINKS:
        needle = "PORTION [%s] URL=[%s]" % (text, url)
        if needle not in result:
            print("FAIL: expected hyperlink not found: %s" % needle)
            ok = False

    if ok:
        print("\nALL REAL-SAMPLE CHECKS PASSED")
    else:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
