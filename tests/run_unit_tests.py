#!/usr/bin/env python3
"""
Runs the unit tests in unit_tests.bas against ../ZoteroCiteLinker.bas.

Prerequisites: a headless LibreOffice instance listening on a UNO socket.
See README.md for how to start one.

Usage:
    python3 run_unit_tests.py [--port 2002]
"""
import argparse
import os
import tempfile

from test_harness import (
    connect, new_hidden_writer_doc, load_module_into_doc, invoke_macro,
    read_result_file, remove_if_exists,
)

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_PATH = os.path.join(HERE, "..", "ZoteroCiteLinker.bas")
UNIT_TESTS_PATH = os.path.join(HERE, "unit_tests.bas")
RESULT_PATH = os.path.join(tempfile.gettempdir(), "zcl_unit_test_result.txt")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=2002)
    args = parser.parse_args()

    with open(MODULE_PATH, "r", encoding="utf-8") as f:
        module_src = f.read()
    with open(UNIT_TESTS_PATH, "r", encoding="utf-8") as f:
        tests_src = f.read()

    # SelfTest calls several Private helpers in ZoteroCiteLinker.bas, so it has
    # to live in the SAME Basic module (Private symbols aren't visible across
    # modules) - concatenate rather than loading as a separate module.
    combined_src = module_src + "\n\n" + tests_src

    remove_if_exists(RESULT_PATH)

    ctx, smgr, desktop = connect(args.port)
    doc = new_hidden_writer_doc(desktop)
    try:
        lib = load_module_into_doc(doc, combined_src, library_name="ZCLUnitTest", module_name="ZoteroCiteLinker")
        invoke_macro(doc, "ZCLUnitTest", "ZoteroCiteLinker", "SelfTest")
    finally:
        doc.close(False)

    result = read_result_file(RESULT_PATH)
    if result is None:
        print("FAIL: no result file was written (the module likely failed to compile)")
        raise SystemExit(1)

    print(result.strip())
    if result.strip() != "ALL PASS":
        raise SystemExit(1)


if __name__ == "__main__":
    main()
