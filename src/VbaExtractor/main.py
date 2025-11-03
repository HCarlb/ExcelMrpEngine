#!/usr/bin/env python3
"""
extract_vba_from_vbaProject.py

Usage:
    python extract_vba_from_vbaProject.py path/to/vbaProject.bin [out_dir]

Example:
    python extract_vba_from_vbaProject.py ./xl/vbaProject.bin vba_modules
"""
import os
import sys
from tempfile import NamedTemporaryFile

# Requires: pip install oletools olefile
from oletools.olevba import VBA_Parser
import olefile

def list_streams(bin_path):
    if not olefile.isOleFile(bin_path):
        print(f"Not a valid OLE file: {bin_path}")
        return []
    of = olefile.OleFileIO(bin_path)
    streams = of.listdir(streams=True, storages=False)
    of.close()
    return [" / ".join(s) for s in streams]

def extract_modules(bin_path, out_dir="vba_modules"):
    os.makedirs(out_dir, exist_ok=True)

    # Quick stream listing (optional)
    print("OLE streams found in", bin_path)
    for s in list_streams(bin_path):
        print("  ", s)
    print("Extracting modules...")

    # VBA_Parser prefers a filename; use a temporary file if input could be bytes
    vbaparser = VBA_Parser(bin_path)
    try:
        if not vbaparser.detect_vba_macros():
            print("No VBA macros found in", bin_path)
            return

        for (filename, stream_path, vba_filename, vba_code) in vbaparser.extract_macros():
            # filename: original OLE stream name
            # stream_path: path inside container
            # vba_filename: module name from the project (may be None)
            safe_name = None
            if vba_filename:
                safe_name = vba_filename
            elif filename:
                safe_name = filename
            else:
                safe_name = stream_path.replace("/", "_")

            # ensure an extension
            root, ext = os.path.splitext(safe_name)
            if not ext:
                # guess .bas for modules, .cls for classes, .frm for forms
                # heuristic: if name starts with "ThisWorkbook" or "Sheet" keep as .bas
                if safe_name.lower().startswith(("class", "cls")):
                    ext = ".cls"
                else:
                    ext = ".bas"
                safe_name = root + ext

            out_path = os.path.join(out_dir, safe_name)
            # Write with UTF-8; VBA is typically ASCII/ANSI but may contain special chars
            # Use newline="" to disable universal newline translation. VBA_Parser
            # often returns code with CR/LF already present; without this, on
            # Windows Python will translate '\n' into '\r\n' and existing '\r\n'
            # may become '\r\r\n' which shows as blank lines every other line.
            with open(out_path, "w", encoding="utf-8", errors="replace", newline="") as f:
                f.write(vba_code or "")
            print("Saved:", out_path)
    finally:
        vbaparser.close()

def main():
    if len(sys.argv) < 2:
        print("Usage: python extract_vba_from_vbaProject.py path/to/vbaProject.bin [out_dir]")
        sys.exit(1)
    bin_path = sys.argv[1]
    out_dir = sys.argv[2] if len(sys.argv) >= 3 else "vba_modules"
    if not os.path.exists(bin_path):
        print("File not found:", bin_path)
        sys.exit(2)
    extract_modules(bin_path, out_dir)

if __name__ == "__main__":
    main()