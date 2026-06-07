"""
Apply tracked changes and comments to a .docx file (config-driven OOXML editing).

Usage:
    python apply_revisions.py <source.docx> <config.json> [output.docx]

The config.json specifies:
  - author, date
  - tracked_changes: list of {type, anchor, old?, new?, text?, nth?}
  - comments: list of {id, anchor, text, nth?}

This is the reusable core — all contract-specific logic lives in the config file,
not in this script. Only the OOXML manipulation functions are here.

Dependencies: none (Python 3 stdlib only — xml.etree, zipfile, re, json, os, shutil)
"""
import os, sys, re, json, shutil, zipfile, tempfile, copy, xml.etree.ElementTree as ET
from datetime import datetime

# ══════════════════════════════════════════════════════════════════════════════
# XML manipulation functions (reusable across any .docx)
# ══════════════════════════════════════════════════════════════════════════════

def xml_esc(s):
    """Escape special XML characters."""
    return (s.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;"))

def find_para(xml, text, nth=1):
    """
    Find the nth <w:p> whose inner w:t text contains `text`.
    Returns (start_pos, end_pos, para_xml) or (None, None, None).
    """
    pattern = re.compile(r'(<w:p(?:\s[^>]*)?>.*?</w:p>)', re.DOTALL)
    count = 0
    for m in pattern.finditer(xml):
        para = m.group(1)
        ttexts = re.findall(r'<w:t(?:[^>]*)>(.*?)</w:t>', para)
        combined = ''.join(ttexts)
        if text in combined:
            count += 1
            if count == nth:
                return m.start(), m.end(), para
    return None, None, None

def _get_rpr(run_xml):
    """Extract <w:rPr> from a run XML string, or return a minimal default."""
    m = re.search(r'(<w:rPr>.*?</w:rPr>)', run_xml, re.DOTALL)
    return m.group(1) if m else '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'

def tracked_replace(para_xml, old_text, new_text, author, date, change_id_counter):
    """
    Within a paragraph XML string, replace old_text with new_text using
    tracked changes (w:del + w:ins). Works across single or multiple w:r elements.
    Returns (modified_para, success_flag, next_change_id).
    """
    runs = list(re.finditer(r'(<w:r(?:\s[^>]*)?>.*?</w:r>)', para_xml, re.DOTALL))
    if not runs:
        return para_xml, False, change_id_counter

    combined = []
    for rm in runs:
        ttexts = re.findall(r'<w:t(?:[^>]*)>(.*?)</w:t>', rm.group(1))
        combined.append((rm, ''.join(ttexts)))

    full_text = ''.join(c[1] for c in combined)
    idx = full_text.find(old_text)
    if idx == -1:
        return para_xml, False, change_id_counter

    # Find which run and offset
    pos = 0
    start_run = 0
    for i, (rm, t) in enumerate(combined):
        if pos + len(t) > idx:
            start_run = i
            break
        pos += len(t)

    offset_in_run = idx - pos
    run_text = combined[start_run][1]
    rm = combined[start_run][0]
    rpr = _get_rpr(rm.group(1))

    cid = change_id_counter

    if offset_in_run + len(old_text) <= len(run_text):
        # Single-run case
        prefix = run_text[:offset_in_run]
        suffix = run_text[offset_in_run + len(old_text):]

        did = cid; iid = cid + 1; cid += 2

        replacement = ''
        if prefix:
            replacement += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(prefix)}</w:t></w:r>'
        replacement += (
            f'<w:del w:id="{did}" w:author="{author}" w:date="{date}">'
            f'<w:r>{rpr}<w:delText xml:space="preserve">{xml_esc(old_text)}</w:delText></w:r>'
            f'</w:del>'
            f'<w:ins w:id="{iid}" w:author="{author}" w:date="{date}">'
            f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(new_text)}</w:t></w:r>'
            f'</w:ins>'
        )
        if suffix:
            replacement += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(suffix)}</w:t></w:r>'

        new_para = para_xml[:rm.start()] + replacement + para_xml[rm.end():]
        return new_para, True, cid

    else:
        # Multi-run spanning
        involved = []
        remaining = len(old_text)
        cur = start_run
        cur_off = offset_in_run
        while remaining > 0 and cur < len(combined):
            take = min(len(combined[cur][1]) - cur_off, remaining)
            involved.append((cur, cur_off, take))
            remaining -= take
            cur_off = 0
            cur += 1

        first_rm = combined[involved[0][0]]
        last_rm = combined[involved[-1][0]]
        first_text = first_rm[1]
        last_text = last_rm[1]

        did = cid; iid = cid + 1; cid += 2

        inner = ''
        prefix_text = first_text[:involved[0][1]]
        if prefix_text:
            inner += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(prefix_text)}</w:t></w:r>'

        inner += (
            f'<w:del w:id="{did}" w:author="{author}" w:date="{date}">'
            f'<w:r>{rpr}<w:delText xml:space="preserve">{xml_esc(old_text)}</w:delText></w:r>'
            f'</w:del>'
            f'<w:ins w:id="{iid}" w:author="{author}" w:date="{date}">'
            f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(new_text)}</w:t></w:r>'
            f'</w:ins>'
        )

        suffix_text = last_text[involved[-1][1] + involved[-1][2]:]
        if suffix_text:
            inner += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(suffix_text)}</w:t></w:r>'

        new_para = (para_xml[:first_rm[0].start()]
                    + inner
                    + para_xml[last_rm[0].end():])
        return new_para, True, cid

def make_insert_para(text, author, date, change_id_counter):
    """Create a new paragraph with full tracked insertion."""
    iid = change_id_counter
    change_id_counter += 2
    return (
        f'<w:p>'
        f'<w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr>'
        f'<w:ins w:id="{iid}" w:author="{author}" w:date="{date}">'
        f'<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'
        f'<w:t xml:space="preserve">{xml_esc(text)}</w:t></w:r>'
        f'</w:ins></w:p>'
    ), change_id_counter

def add_comment_markers(para_xml, target_text, comment_id):
    """
    Add commentRangeStart/End markers around target_text within a paragraph.
    Markers are placed as siblings of w:r (NOT inside w:t).
    Returns (modified_para, success_flag).
    """
    runs = list(re.finditer(r'(<w:r(?:\s[^>]*)?>.*?</w:r>)', para_xml, re.DOTALL))

    combined = []
    for rm in runs:
        ttexts = re.findall(r'<w:t(?:[^>]*)>(.*?)</w:t>', rm.group(1))
        combined.append((rm, ''.join(ttexts)))

    full_text = ''.join(c[1] for c in combined)
    idx = full_text.find(target_text)
    if idx == -1:
        # Try partial match within individual runs
        for i, (rm, t) in enumerate(combined):
            if target_text in t:
                offset = t.find(target_text)
                prefix = t[:offset]
                suffix = t[offset + len(target_text):]
                rpr = _get_rpr(rm.group(1))

                replacement = ''
                if prefix:
                    replacement += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(prefix)}</w:t></w:r>'
                replacement += (
                    f'<w:commentRangeStart w:id="{comment_id}"/>'
                    f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(target_text)}</w:t></w:r>'
                    f'<w:commentRangeEnd w:id="{comment_id}"/>'
                )
                if suffix:
                    replacement += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(suffix)}</w:t></w:r>'
                replacement += f'<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="{comment_id}"/></w:r>'

                return para_xml[:rm.start()] + replacement + para_xml[rm.end():], True
        return para_xml, False

    # Target found in combined text — determine which runs span it
    pos = 0
    start_run = 0
    for i, (rm, t) in enumerate(combined):
        if pos + len(t) > idx:
            start_run = i
            break
        pos += len(t)

    offset_in_run = idx - pos

    if offset_in_run + len(target_text) <= len(combined[start_run][1]):
        # Single run — split and wrap
        rm = combined[start_run][0]
        t = combined[start_run][1]
        prefix = t[:offset_in_run]
        suffix = t[offset_in_run + len(target_text):]
        rpr = _get_rpr(rm.group(1))

        replacement = ''
        if prefix:
            replacement += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(prefix)}</w:t></w:r>'
        replacement += (
            f'<w:commentRangeStart w:id="{comment_id}"/>'
            f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(target_text)}</w:t></w:r>'
            f'<w:commentRangeEnd w:id="{comment_id}"/>'
        )
        if suffix:
            replacement += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(suffix)}</w:t></w:r>'
        replacement += f'<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="{comment_id}"/></w:r>'

        return para_xml[:rm.start()] + replacement + para_xml[rm.end():], True
    else:
        # Multi-run spanning — wrap at paragraph level
        end_idx = start_run
        consumed = len(combined[start_run][1]) - offset_in_run
        while consumed < len(target_text) and end_idx + 1 < len(combined):
            end_idx += 1
            consumed += len(combined[end_idx][1])

        start_rm = combined[start_run][0]
        end_rm = combined[end_idx][0]

        result = (
            para_xml[:start_rm.start()]
            + f'<w:commentRangeStart w:id="{comment_id}"/>'
            + para_xml[start_rm.start():end_rm.end()]
            + f'<w:commentRangeEnd w:id="{comment_id}"/>'
            + f'<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="{comment_id}"/></w:r>'
            + para_xml[end_rm.end():]
        )
        return result, True

# ══════════════════════════════════════════════════════════════════════════════
# Comments XML generation
# ══════════════════════════════════════════════════════════════════════════════

def _existing_comment_ids(work_dir):
    """Return existing comment ids from comments.xml, if any."""
    comments_path = os.path.join(work_dir, "word", "comments.xml")
    if not os.path.exists(comments_path):
        return []
    with open(comments_path, "r", encoding="utf-8") as f:
        xml = f.read()
    return [int(x) for x in re.findall(r'<w:comment\b[^>]*\bw:id="(\d+)"', xml)]

def _assign_comment_ids(comments_config, existing_ids):
    """Avoid collisions with source comments while preserving config order."""
    comments = [copy.deepcopy(c) for c in comments_config]
    used = set(existing_ids)
    next_id = (max(used) + 1) if used else 0
    for i, c in enumerate(comments):
        requested = c.get("id", i)
        if requested in used:
            while next_id in used:
                next_id += 1
            c["id"] = next_id
            used.add(next_id)
            next_id += 1
        else:
            c["id"] = requested
            used.add(requested)
    return comments

def generate_comments_xml(comments_config, author, date, existing_xml=None):
    """Generate or append comments.xml content from config."""
    items = []
    for c in comments_config:
        cid = c["id"]
        text = xml_esc(c["text"])
        pid = 10000001 + cid

        items.append(
            f'  <w:comment w:id="{cid}" w:author="{author}" w:date="{date}" w:initials="Legal">\n'
            f'    <w:p w14:paraId="{pid}" w14:textId="77777777">\n'
            f'      <w:pPr><w:pStyle w:val="CommentText"/></w:pPr>\n'
            f'      <w:r>\n'
            f'        <w:rPr><w:rFonts w:hint="eastAsia"/><w:sz w:val="20"/></w:rPr>\n'
            f'        <w:t xml:space="preserve">{text}</w:t>\n'
            f'      </w:r>\n'
            f'    </w:p>\n'
            f'  </w:comment>'
        )

    new_items = '\n'.join(items)
    if existing_xml:
        if new_items:
            return existing_xml.replace('</w:comments>', new_items + '\n</w:comments>')
        return existing_xml
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"\n'
        '            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"\n'
        '            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"\n'
        '            xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">\n'
        + new_items + '\n'
        '</w:comments>'
    )

def _append_or_create_xml(path, root_xml, close_tag, lines):
    if not lines:
        return
    addition = '\n'.join(lines)
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            xml = f.read()
        xml = xml.replace(close_tag, addition + '\n' + close_tag)
    else:
        xml = root_xml(addition)
    with open(path, "w", encoding="utf-8") as f:
        f.write(xml)

def generate_comments_extras(comments_config, date, work_dir):
    """Generate or append commentsExtended.xml, commentsIds.xml, commentsExtensible.xml."""
    cids = [c["id"] for c in comments_config]

    # commentsExtended.xml (Word 2013+)
    ex_lines = []
    for cid in cids:
        pid = 10000001 + cid
        ex_lines.append(f'  <w15:commentEx w15:paraId="{pid}" w15:paraIdParent="00000000"/>')
    _append_or_create_xml(
        os.path.join(work_dir, "word", "commentsExtended.xml"),
        lambda body: (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"\n'
            '                xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n'
            + body + '\n</w15:commentsEx>'
        ),
        '</w15:commentsEx>',
        ex_lines,
    )

    # commentsIds.xml (Word 2016+)
    id_lines = []
    for cid in cids:
        pid = 10000001 + cid
        id_lines.append(f'  <w16cid:commentId w16cid:durableId="{cid}" w16cid:paraId="{pid}"/>')
    _append_or_create_xml(
        os.path.join(work_dir, "word", "commentsIds.xml"),
        lambda body: (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"\n'
            '                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
            + body + '\n</w16cid:commentsIds>'
        ),
        '</w16cid:commentsIds>',
        id_lines,
    )

    # commentsExtensible.xml (Word 2019+)
    cex_lines = []
    for cid in cids:
        cex_lines.append(f'  <w16cex:commentExtensible w16cex:durableId="{cid}" w16cex:dateUtc="{date}"/>')
    _append_or_create_xml(
        os.path.join(work_dir, "word", "commentsExtensible.xml"),
        lambda body: (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"\n'
            '                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
            + body + '\n</w16cex:commentsExtensible>'
        ),
        '</w16cex:commentsExtensible>',
        cex_lines,
    )

# ══════════════════════════════════════════════════════════════════════════════
# Content_Types and rels updates
# ══════════════════════════════════════════════════════════════════════════════

def update_content_types(work_dir):
    """Add comment part overrides to [Content_Types].xml."""
    ct_path = os.path.join(work_dir, "[Content_Types].xml")
    with open(ct_path, 'r', encoding='utf-8') as f:
        ct = f.read()

    for part, ctype in [
        ('/word/comments.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'),
        ('/word/commentsExtended.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml'),
        ('/word/commentsIds.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml'),
        ('/word/commentsExtensible.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml'),
    ]:
        if part not in ct:
            override = f'<Override PartName="{part}" ContentType="{ctype}"/>'
            ct = ct.replace('</Types>', '  ' + override + '\n</Types>')

    with open(ct_path, 'w', encoding='utf-8') as f:
        f.write(ct)

def update_rels(work_dir):
    """Add comment relationships to word/_rels/document.xml.rels."""
    rels_path = os.path.join(work_dir, "word", "_rels", "document.xml.rels")
    with open(rels_path, 'r', encoding='utf-8') as f:
        rels = f.read()

    rids = re.findall(r'rId(\d+)', rels)
    max_rid = max(int(x) for x in rids) if rids else 0

    for target, rel_type in [
        ('comments.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'),
        ('commentsExtended.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentsExtended'),
        ('commentsIds.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentsIds'),
        ('commentsExtensible.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentsExtensible'),
    ]:
        if target not in rels:
            max_rid += 1
            r = f'<Relationship Id="rId{max_rid}" Type="{rel_type}" Target="{target}"/>'
            rels = rels.replace('</Relationships>', '  ' + r + '\n</Relationships>')

    with open(rels_path, 'w', encoding='utf-8') as f:
        f.write(rels)

# ══════════════════════════════════════════════════════════════════════════════
# ZIP repacking
# ══════════════════════════════════════════════════════════════════════════════

def repack_docx(work_dir, output_path):
    """Repack work directory into a .docx with forward-slash ZIP paths."""
    if os.path.exists(output_path):
        os.remove(output_path)

    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, dirs, files in os.walk(work_dir):
            for fn in files:
                fp = os.path.join(root, fn)
                arc = os.path.relpath(fp, work_dir).replace('\\', '/')
                zf.write(fp, arc)

# ══════════════════════════════════════════════════════════════════════════════
# Main processing
# ══════════════════════════════════════════════════════════════════════════════

def process(source_docx, config, output_docx):
    """Apply all revisions from config to source_docx, produce output_docx."""
    author = config.get("author", "Reviewer")
    date = config.get("date", "2026-01-01T00:00:00Z")
    tracked_changes = config.get("tracked_changes", [])
    comments = config.get("comments", [])

    # Unpack source .docx (read directly from ZIP)
    work_dir = tempfile.mkdtemp(prefix="docx_work_")

    with zipfile.ZipFile(source_docx, 'r') as zf:
        zf.extractall(work_dir)

    existing_comment_ids = _existing_comment_ids(work_dir)
    comments = _assign_comment_ids(comments, existing_comment_ids)

    # Read document.xml
    doc_path = os.path.join(work_dir, "word", "document.xml")
    with open(doc_path, 'r', encoding='utf-8') as f:
        doc = f.read()

    # ID counter for tracked changes — start high to avoid conflicts
    change_id = 100
    changes_applied = 0
    warnings = []

    # Apply tracked changes
    for i, tc in enumerate(tracked_changes):
        tc_type = tc.get("type", "replace")
        anchor = tc.get("anchor", "")
        nth = tc.get("nth", 1)

        s, e, para = find_para(doc, anchor, nth)
        if s is None:
            warnings.append(f"Change {i+1}: anchor '{anchor[:30]}...' (nth={nth}) not found")
            continue

        if tc_type == "replace":
            old = tc.get("old", "")
            new = tc.get("new", "")
            new_para, ok, change_id = tracked_replace(para, old, new, author, date, change_id)
            if ok:
                doc = doc[:s] + new_para + doc[e:]
                changes_applied += 1
                print(f"  [OK] Replace #{i+1}: anchored on '{anchor[:40]}...'")
            else:
                warnings.append(f"Change {i+1}: old_text not found within paragraph")

        elif tc_type == "insert_after":
            text = tc.get("text", "")
            new_p, change_id = make_insert_para(text, author, date, change_id)
            doc = doc[:e] + new_p + doc[e:]
            changes_applied += 1
            print(f"  [OK] Insert #{i+1}: after '{anchor[:40]}...'")

    # Apply comments
    comments_added = 0
    placed_comments = []
    for i, cmt in enumerate(comments):
        anchor = cmt.get("anchor", "")
        nth = cmt.get("nth", 1)
        cid = cmt.get("id", i)

        s, e, para = find_para(doc, anchor, nth)
        if s is not None:
            new_para, ok = add_comment_markers(para, anchor, cid)
            if ok:
                doc = doc[:s] + new_para + doc[e:]
                comments_added += 1
                placed_comments.append(cmt)
                print(f"  [OK] Comment {cid}: anchored on '{anchor[:40]}...'")
            else:
                warnings.append(f"Comment {cid}: could not anchor '{anchor[:30]}...' in paragraph")
        else:
            warnings.append(f"Comment {cid}: paragraph with '{anchor[:30]}...' not found")

    # Write updated document.xml
    with open(doc_path, 'w', encoding='utf-8') as f:
        f.write(doc)

    # Validate XML well-formedness
    try:
        ET.parse(doc_path)
        print("  [OK] document.xml is well-formed")
    except ET.ParseError as err:
        print(f"  [WARN] document.xml parse error (file may still work): {err}")

    # Generate comment XML files
    if placed_comments:
        comments_path = os.path.join(work_dir, "word", "comments.xml")
        existing_xml = None
        if os.path.exists(comments_path):
            with open(comments_path, 'r', encoding='utf-8') as f:
                existing_xml = f.read()
        comments_xml = generate_comments_xml(placed_comments, author, date, existing_xml)
        with open(comments_path, 'w', encoding='utf-8') as f:
            f.write(comments_xml)
        generate_comments_extras(placed_comments, date, work_dir)
        update_content_types(work_dir)
        update_rels(work_dir)
        print(f"  Comments generated: {len(comments)} configured, {comments_added} placed")

    # Repack
    repack_docx(work_dir, output_docx)

    # Cleanup
    shutil.rmtree(work_dir)

    # Summary
    print(f"\n{'='*50}")
    print(f"SUMMARY")
    print(f"{'='*50}")
    print(f"Tracked changes: {changes_applied}/{len(tracked_changes)}")
    print(f"Comments placed:  {comments_added}/{len(comments)}")
    if warnings:
        print(f"Warnings ({len(warnings)}):")
        for w in warnings:
            print(f"  - {w}")
    print(f"\nOutput: {output_docx}")
    print(f"Size:   {os.path.getsize(output_docx):,} bytes")

    return changes_applied, comments_added, warnings

# ══════════════════════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python apply_revisions.py <source.docx> <config.json> [output.docx]")
        print()
        print("Config JSON format:")
        print("  {")
        print('    "author": "Reviewer Name",')
        print('    "date": "2026-05-03T00:00:00Z",')
        print('    "tracked_changes": [')
        print('      {"type": "replace", "anchor": "text to find paragraph",')
        print('       "old": "text to delete", "new": "text to insert", "nth": 1},')
        print('      {"type": "insert_after", "anchor": "text in preceding paragraph",')
        print('       "text": "new paragraph content", "nth": 1}')
        print('    ],')
        print('    "comments": [')
        print('      {"id": 0, "anchor": "text to comment on",')
        print('       "text": "Comment content", "nth": 1}')
        print('    ]')
        print('  }')
        sys.exit(1)

    src = sys.argv[1]
    cfg_path = sys.argv[2]

    with open(cfg_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)

    if len(sys.argv) > 3:
        out = sys.argv[3]
    else:
        raw_date = str(cfg.get("date", ""))
        match = re.search(r"(\d{4})-?(\d{2})-?(\d{2})", raw_date)
        stamp = "".join(match.groups()) if match else datetime.now().strftime("%Y%m%d")
        root, ext = os.path.splitext(src)
        out = f"{root}-Legal{stamp}{ext or '.docx'}"

    process(src, cfg, out)
