"""
Generic .docx integrity checker.
Usage: python verify_docx.py <path_to.docx>

Checks:
- Whether the file is a valid ZIP archive
- Whether internal ZIP paths use forward slashes (required by Word)
- Whether required OOXML parts exist ([Content_Types].xml, _rels/.rels, word/document.xml)
- Whether tracked changes (w:del/w:ins) and comment markers are present
- File size

Reusable across any .docx file — no contract-specific logic.
"""
import sys, os, zipfile


def verify(path):
    if not os.path.exists(path):
        print(f"[FAIL] File not found: {path}")
        return False

    size = os.path.getsize(path)
    print(f"File: {path}")
    print(f"Size: {size:,} bytes")
    print()

    # Check ZIP
    try:
        zf = zipfile.ZipFile(path, 'r')
    except zipfile.BadZipFile:
        print("[FAIL] Not a valid ZIP archive -- file is corrupted")
        return False

    names = zf.namelist()
    print(f"ZIP entries: {len(names)}")

    # Check for backslash in paths (will break Word)
    bad = [n for n in names if '\\' in n]
    if bad:
        print(f"[FAIL] {len(bad)} path(s) use backslash -- Word cannot open this file:")
        for n in bad[:5]:
            print(f"  {n}")
        return False
    else:
        print("[OK] All ZIP paths use forward slashes")

    # Check required parts
    required = [
        '[Content_Types].xml',
        '_rels/.rels',
        'word/document.xml',
    ]
    all_ok = True
    for r in required:
        if r in names:
            print(f"[OK] {r}")
        else:
            print(f"[MISSING] {r}")
            all_ok = False

    # Optional: check comments
    if 'word/comments.xml' in names:
        print("[OK] word/comments.xml (comments present)")
    else:
        print("[--] word/comments.xml (no comments)")

    # Count tracked changes
    try:
        doc = zf.read('word/document.xml').decode('utf-8')
        dels = doc.count('<w:del ')
        inss = doc.count('<w:ins ')
        comments = doc.count('commentRangeStart')
        print(f"\nTracked changes: {dels} deletions, {inss} insertions")
        print(f"Comment markers: {comments}")
    except Exception as e:
        print(f"\n[WARN] Could not parse document.xml: {e}")

    zf.close()

    if all_ok:
        print(f"\n[PASS] File is valid")
    return all_ok


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python verify_docx.py <path_to.docx>")
        print("Example: python verify_docx.py output.docx")
        sys.exit(1)

    ok = verify(sys.argv[1])
    sys.exit(0 if ok else 1)
