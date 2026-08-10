#!/usr/bin/env python3
"""
Regression test against real_sample_no_bibliography.odt - an actual Zotero-
produced document with citations inserted but no bibliography added yet.

This is the test that would have caught the Err.Raise bug: every use of
Err.Raise in this module used to crash with a misleading "Object variable
not set" instead of raising the intended custom error, and this is the
specific, completely ordinary scenario (a document mid-draft, before the
bibliography step) that first exposed it in practice.

Prerequisites: a headless LibreOffice instance listening on a UNO socket.
See README.md for how to start one.

Usage:
    python3 run_no_bibliography_test.py [--port 2002]
"""
import argparse
import os
import shutil
import tempfile

from test_harness import connect, load_module_into_doc, invoke_macro, read_result_file, remove_if_exists, make_prop

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_PATH = os.path.join(HERE, "..", "ZoteroCiteLinker.bas")
DRIVER_PATH = os.path.join(HERE, "real_sample_no_bibliography_driver.bas")
SAMPLE_PATH = os.path.join(HERE, "real_sample_no_bibliography.odt")
RESULT_PATH = os.path.join(tempfile.gettempdir(), "zcl_no_bibliography_result.txt")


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

    work_copy = os.path.join(tempfile.gettempdir(), "zcl_no_bibliography_work.odt")
    shutil.copy(SAMPLE_PATH, work_copy)

    ctx, smgr, desktop = connect(args.port)
    doc = desktop.loadComponentFromURL(
        "file://" + work_copy, "_blank", 0, (make_prop("Hidden", True),)
    )
    try:
        load_module_into_doc(doc, combined_src, library_name="ZCLNoBibTest", module_name="ZoteroCiteLinker")
        invoke_macro(doc, "ZCLNoBibTest", "ZoteroCiteLinker", "RunNoBibliographyTest")
    finally:
        doc.close(False)

    result = read_result_file(RESULT_PATH)
    if result is None:
        print("FAIL: no result file was written (the module likely failed to compile)")
        raise SystemExit(1)

    print(result)

    if result.startswith("ERROR:"):
        print("FAIL: macro crashed instead of showing a graceful message - see error above")
        raise SystemExit(1)

    if "NO_ERROR" not in result:
        print("FAIL: unexpected result format")
        raise SystemExit(1)

    if "bookmarkCount=0" not in result:
        print("FAIL: expected no bookmarks to be created (there's no valid bibliography to link against)")
        raise SystemExit(1)

    print("\nALL NO-BIBLIOGRAPHY CHECKS PASSED")


if __name__ == "__main__":
    main()
