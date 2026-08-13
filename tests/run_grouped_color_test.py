#!/usr/bin/env python3
"""
Regression test: SetZoteroCitationColor against a document with a grouped
citation ("[3,4]", split into two individually-hyperlinked digits). Checks
that every hyperlinked citation portion - not just the first one found -
actually receives the requested color.

Uses real_sample_grouped.odt, already in this suite (see
run_real_sample_grouped_test.py) for testing citation-linking correctness;
this test instead exercises coloring on the same document/fixture.

Prerequisites: a headless LibreOffice instance listening on a UNO socket.
See README.md for how to start one.

Usage:
    python3 run_grouped_color_test.py [--port 2002]
"""
import argparse
import os
import shutil
import tempfile

from test_harness import connect, load_module_into_doc, invoke_macro, read_result_file, remove_if_exists, make_prop

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_PATH = os.path.join(HERE, "..", "ZoteroCiteLinker.bas")
DRIVER_PATH = os.path.join(HERE, "grouped_color_driver.bas")
SAMPLE_PATH = os.path.join(HERE, "real_sample_grouped.odt")
RESULT_PATH = os.path.join(tempfile.gettempdir(), "zcl_grouped_color_result.txt")

WANT_COLOR = "16711680"  # RGB(255, 0, 0), matching the driver's RGB(255, 0, 0)
EXPECTED_PORTIONS = ["[1]", "[2]", "3", "4"]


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

    work_copy = os.path.join(tempfile.gettempdir(), "zcl_grouped_color_work.odt")
    shutil.copy(SAMPLE_PATH, work_copy)

    ctx, smgr, desktop = connect(args.port)
    doc = desktop.loadComponentFromURL(
        "file://" + work_copy, "_blank", 0, (make_prop("Hidden", True),)
    )
    try:
        load_module_into_doc(doc, combined_src, library_name="ZCLGroupedColorTest", module_name="ZoteroCiteLinker")
        invoke_macro(doc, "ZCLGroupedColorTest", "ZoteroCiteLinker", "RunGroupedColorTest")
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
    for text in EXPECTED_PORTIONS:
        needle = "PORTION [%s] CharColor=%s" % (text, WANT_COLOR)
        if needle not in result:
            print("FAIL: expected %s" % needle)
            ok = False

    if ok:
        print("\nALL GROUPED-COLOR CHECKS PASSED")
    else:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
