"""
Generic .docx integrity checker.
Usage: python verify_docx.py <path_to.docx> [--source <source.docx>]

Checks:
- Whether the file is a valid ZIP archive
- Whether internal ZIP paths use forward slashes (required by Word)
- Whether required OOXML parts exist ([Content_Types].xml, _rels/.rels, word/document.xml)
- Whether tracked changes (w:del/w:ins) and comment markers are present
- Minimal-revision metrics: del/ins character counts, overall changed-char
  ratio, and paragraphs whose changed-char ratio exceeds 60% (review hint)
- File size
- When --source is supplied, exact preservation of every source comment
  (id/author/text XML and range markers) and every source tracked-change block

Reusable across any .docx file — no contract-specific logic.
"""
import sys, os, re, zipfile
from collections import Counter
import xml.etree.ElementTree as ET


def _unesc(s):
    return (s.replace("&lt;", "<").replace("&gt;", ">")
             .replace("&quot;", '"').replace("&amp;", "&"))


def revision_metrics(doc):
    """Compute minimal-revision metrics from document.xml text.
    Returns (total_del, total_ins, visible_chars, hot_paras).
    hot_paras: list of (para_index, ratio, snippet) with ratio > 0.6."""
    paras = re.findall(r'(<w:p(?:\s[^>]*)?>.*?</w:p>)', doc, re.DOTALL)
    total_del = total_ins = visible = 0
    hot = []
    for i, p in enumerate(paras, 1):
        del_chars = sum(len(_unesc(x)) for x in
                        re.findall(r'<w:delText(?:[^>]*)>(.*?)</w:delText>', p, re.DOTALL))
        ins_chars = 0
        for ins_block in re.findall(r'<w:ins\b.*?</w:ins>', p, re.DOTALL):
            ins_chars += sum(len(_unesc(x)) for x in
                             re.findall(r'<w:t(?:[^>]*)>(.*?)</w:t>', ins_block, re.DOTALL))
        vis_chars = sum(len(_unesc(x)) for x in
                        re.findall(r'<w:t(?:[^>]*)>(.*?)</w:t>', p, re.DOTALL))
        total_del += del_chars
        total_ins += ins_chars
        visible += vis_chars
        changed = del_chars + ins_chars
        if changed and vis_chars:
            ratio = changed / vis_chars
            if ratio > 0.6:
                snippet = ''.join(re.findall(r'<w:t(?:[^>]*)>(.*?)</w:t>', p, re.DOTALL))[:40]
                hot.append((i, ratio, _unesc(snippet)))
    return total_del, total_ins, visible, hot


def _revision_blocks(xml):
    blocks = []
    for tag in ("ins", "del"):
        blocks.extend(re.findall(rf'(<w:{tag}\b.*?</w:{tag}>)', xml, re.DOTALL))
    return Counter(blocks)


def _comment_blocks(xml):
    result = {}
    for m in re.finditer(r'(<w:comment\b[^>]*\bw:id="(\d+)"[^>]*>.*?</w:comment>)', xml, re.DOTALL):
        result[int(m.group(2))] = m.group(1)
    return result


def _story_xml(zf):
    """Return XML containing comment/revision markers from all Word story parts."""
    chunks = []
    for name in zf.namelist():
        if not name.startswith("word/") or not name.endswith(".xml"):
            continue
        if "/comments" in name or name == "word/comments.xml":
            continue
        try:
            chunks.append(zf.read(name).decode("utf-8"))
        except UnicodeDecodeError:
            continue
    return "\n".join(chunks)


def _marker_counts(story_xml, comment_id):
    cid = re.escape(str(comment_id))
    return (
        len(re.findall(rf'<w:commentRangeStart\b[^>]*\bw:id="{cid}"', story_xml)),
        len(re.findall(rf'<w:commentRangeEnd\b[^>]*\bw:id="{cid}"', story_xml)),
        len(re.findall(rf'<w:commentReference\b[^>]*\bw:id="{cid}"', story_xml)),
    )


def _read_comments(zf):
    if "word/comments.xml" not in zf.namelist():
        return ""
    return zf.read("word/comments.xml").decode("utf-8")


def verify_source_review_markup(source_path, output_story, output_comments):
    """Compare source review markup against output. Returns True on exact preservation."""
    if not source_path or not os.path.exists(source_path):
        print(f"[FAIL] Source file not found for preservation check: {source_path}")
        return False
    try:
        with zipfile.ZipFile(source_path, "r") as source_zf:
            bad_member = source_zf.testzip()
            if bad_member:
                print(f"[FAIL] Source ZIP CRC check failed: {bad_member}")
                return False
            source_story = _story_xml(source_zf)
            source_comments = _read_comments(source_zf)
    except (zipfile.BadZipFile, KeyError, UnicodeDecodeError) as err:
        print(f"[FAIL] Could not read source review markup: {err}")
        return False

    ok = True
    source_revisions = _revision_blocks(source_story)
    output_revisions = _revision_blocks(output_story)
    missing_revision_blocks = sum(
        count - output_revisions[block]
        for block, count in source_revisions.items()
        if output_revisions[block] < count
    )
    if missing_revision_blocks:
        print(f"[FAIL] {missing_revision_blocks} source tracked-change block(s) changed or disappeared")
        ok = False
    else:
        print(f"[OK] Source tracked changes preserved ({sum(source_revisions.values())} blocks)")

    source_blocks = _comment_blocks(source_comments)
    output_blocks = _comment_blocks(output_comments)
    for cid, block in source_blocks.items():
        if output_blocks.get(cid) != block:
            print(f"[FAIL] Source comment {cid} lost or its author/text metadata changed")
            ok = False
            continue
        before = _marker_counts(source_story, cid)
        after = _marker_counts(output_story, cid)
        if before != after or before[0] != before[1] or before[2] < 1:
            print(f"[FAIL] Source comment {cid} marker mismatch: before={before}, after={after}")
            ok = False
    if ok:
        print(f"[OK] Source comments preserved ({len(source_blocks)} comments)")
    return ok


def verify(path, source_path=None):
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

    bad_member = zf.testzip()
    if bad_member:
        print(f"[FAIL] ZIP CRC check failed: {bad_member}")
        zf.close()
        return False
    print("[OK] ZIP CRC check passed")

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
        try:
            ET.fromstring(zf.read('word/comments.xml'))
            print("[OK] comments.xml is well-formed XML")
        except (ET.ParseError, KeyError) as e:
            print(f"[FAIL] comments.xml is invalid: {e}")
            all_ok = False
    else:
        print("[--] word/comments.xml (no comments)")

    # Count tracked changes + minimal-revision metrics
    try:
        doc = zf.read('word/document.xml').decode('utf-8')
        dels = doc.count('<w:del ')
        inss = doc.count('<w:ins ')
        output_story = _story_xml(zf)
        output_comments = _read_comments(zf)
        comments = output_story.count('commentRangeStart')
        print(f"\nTracked changes: {dels} deletions, {inss} insertions")
        print(f"Comment markers: {comments}")

        try:
            ET.fromstring(doc)
            print("[OK] document.xml is well-formed XML")
        except ET.ParseError as e:
            print(f"[FAIL] document.xml is not well-formed: {e}")
            all_ok = False

        td, ti, vis, hot = revision_metrics(doc)
        if td or ti:
            ratio = (td + ti) / vis if vis else 0
            print(f"\n最小修订度指标:")
            print(f"  修订字符: 删除 {td} 字 / 新增 {ti} 字（全文可见文本 {vis} 字，占比 {ratio:.1%}）")
            if hot:
                print(f"  复核提示: {len(hot)} 个段落修订字符占比超过 60%（可能为整段重写）:")
                for i, r, snip in hot[:5]:
                    print(f"    - 段落 P{i}: {r:.0%} 「{snip}...」")
            else:
                print("  各段落修订占比均在 60% 以下，打痕符合最小修订预期")

        output_comment_blocks = _comment_blocks(output_comments)
        for cid in output_comment_blocks:
            marker_counts = _marker_counts(output_story, cid)
            if marker_counts[0] != marker_counts[1] or marker_counts[2] < 1:
                print(f"[FAIL] Comment {cid} has orphaned markers: {marker_counts}")
                all_ok = False

        if source_path:
            print("\nSource review-markup preservation:")
            if not verify_source_review_markup(source_path, output_story, output_comments):
                all_ok = False
    except Exception as e:
        print(f"\n[FAIL] Could not parse document.xml or review markup: {e}")
        all_ok = False

    zf.close()

    if all_ok:
        print(f"\n[PASS] File is valid")
    return all_ok


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python verify_docx.py <path_to.docx> [--source <source.docx>]")
        print("Example: python verify_docx.py output.docx --source source.docx")
        sys.exit(1)

    source = None
    if len(sys.argv) > 2:
        if len(sys.argv) != 4 or sys.argv[2] != "--source":
            print("Usage: python verify_docx.py <path_to.docx> [--source <source.docx>]")
            sys.exit(1)
        source = sys.argv[3]
    ok = verify(sys.argv[1], source)
    sys.exit(0 if ok else 1)
