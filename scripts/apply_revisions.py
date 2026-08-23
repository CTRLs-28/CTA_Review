"""
Apply tracked changes and comments to a .docx file (config-driven OOXML editing).

Usage:
    python apply_revisions.py <source.docx> <config.json> [output.docx]
    python apply_revisions.py <source.docx> <config.json> --dry-run

The config.json specifies:
  - author, initials, output_label, date
  - tracked_changes: list of {type, anchor, old?, new?, text?, nth?}
  - comments: list of {id, anchor, text, nth?}

Key behaviors:
  - Minimal-diff enforcement: before writing XML, old/new are stripped of their
    common prefix/suffix and the remaining core is segmented via difflib opcodes,
    so Word shows only the truly changed characters (human-editor-style redline),
    even if the config supplies whole-sentence replacements.
  - Anchor tolerance: matching normalizes full/half-width punctuation and extra
    whitespace (used ONLY for locating text; the document itself is never altered
    by normalization).
  - --dry-run: validates every anchor/change, prints warnings, and writes an HTML
    preview (<config>_preview.html) showing ONLY the paragraphs that would change.

This is the reusable core — all contract-specific logic lives in the config file,
not in this script. Only the OOXML manipulation functions are here.

Dependencies: none (Python 3 stdlib only)
"""
import os, sys, re, json, shutil, zipfile, tempfile, copy, difflib
from collections import Counter
from datetime import datetime, timezone
import html as _html
import xml.etree.ElementTree as ET


def resolve_metadata(config):
    """Resolve portable review metadata without machine-specific defaults."""
    author = str(config.get("author") or "Legal").strip() or "Legal"
    initials = str(config.get("initials") or author).strip() or author
    output_label = str(config.get("output_label") or author).strip() or author
    date = str(config.get("date") or "").strip()
    if not date:
        date = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    return author, initials, output_label, date


def safe_filename_label(value):
    """Return a filesystem-safe output label while preserving readable text."""
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value)).strip().rstrip(".")
    return value or "Legal"

# ══════════════════════════════════════════════════════════════════════════════
# Text helpers: escaping, normalization-tolerant search, minimal diff
# ══════════════════════════════════════════════════════════════════════════════

def xml_esc(s):
    """Escape special XML characters."""
    return (s.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;"))

_NORM_MAP = {
    '（': '(', '）': ')', '，': ',', '。': '.', '：': ':', '；': ';',
    '“': '"', '”': '"', '‘': "'", '’': "'", '！': '!', '？': '?',
    '、': ',', '【': '[', '】': ']', '　': ' ',
}

def _norm_char(c):
    if c.isspace():
        return ' '
    return _NORM_MAP.get(c, c)

def _norm_with_map(text):
    """Return (normalized_text, orig_indices): full/half-width punctuation unified,
    whitespace collapsed. orig_indices maps each normalized char back to its
    index in the original text."""
    out, idx = [], []
    prev_space = False
    for i, c in enumerate(text):
        nc = _norm_char(c)
        if nc == ' ':
            if prev_space:
                continue
            prev_space = True
        else:
            prev_space = False
        out.append(nc)
        idx.append(i)
    return ''.join(out), idx

def flex_find(haystack, needle):
    """Locate needle in haystack: exact match first, then punctuation/whitespace
    normalized match. Returns (orig_start, orig_end) or (-1, -1).
    Normalization is used ONLY for locating; returned offsets refer to the
    original haystack."""
    if not needle:
        return -1, -1
    p = haystack.find(needle)
    if p != -1:
        return p, p + len(needle)
    nh, imap = _norm_with_map(haystack)
    nn, _ = _norm_with_map(needle)
    if not nn:
        return -1, -1
    q = nh.find(nn)
    if q == -1:
        return -1, -1
    return imap[q], imap[q + len(nn) - 1] + 1

def seg_diff(old, new):
    """Split (old -> new) into minimal segments: list of (tag, text).
    tag: 'eq' (unchanged), 'del' (old chars removed), 'ins' (new chars added).
    Common prefix/suffix are stripped first; the remaining core is segmented
    with difflib opcodes so only real differences become tracked marks."""
    pre = 0
    limit = min(len(old), len(new))
    while pre < limit and old[pre] == new[pre]:
        pre += 1
    suf = 0
    while suf < (limit - pre) and old[len(old) - 1 - suf] == new[len(new) - 1 - suf]:
        suf += 1
    core_o = old[pre:len(old) - suf]
    core_n = new[pre:len(new) - suf]
    segs = []
    if pre:
        segs.append(('eq', old[:pre]))
    sm = difflib.SequenceMatcher(None, core_o, core_n, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            segs.append(('eq', core_o[i1:i2]))
        elif tag == 'delete':
            segs.append(('del', core_o[i1:i2]))
        elif tag == 'insert':
            segs.append(('ins', core_n[j1:j2]))
        else:  # replace -> del + ins
            segs.append(('del', core_o[i1:i2]))
            segs.append(('ins', core_n[j1:j2]))
    if suf:
        segs.append(('eq', old[len(old) - suf:]))
    merged = []
    for t, s in segs:
        if not s:
            continue
        if merged and merged[-1][0] == t:
            merged[-1] = (t, merged[-1][1] + s)
        else:
            merged.append((t, s))
    return merged

# ══════════════════════════════════════════════════════════════════════════════
# XML manipulation functions (reusable across any .docx)
# ══════════════════════════════════════════════════════════════════════════════

_PARA_RE = r'(<w:p(?:\s[^>]*)?>.*?</w:p>)'
_RUN_RE = r'(<w:r(?:\s[^>]*)?>.*?</w:r>)'
_WT_RE = r'<w:t(?:[^>]*)>(.*?)</w:t>'


class RevisionApplyError(RuntimeError):
    """Raised when a configured edit cannot be applied without data loss."""


def _revision_ids(xml):
    return {
        int(x) for x in re.findall(
            r'<w:(?:ins|del|moveFrom|moveTo)\b[^>]*\bw:id="(\d+)"', xml
        )
    }


def _revision_blocks(xml):
    blocks = []
    for tag in ("ins", "del"):
        blocks.extend(re.findall(rf'(<w:{tag}\b.*?</w:{tag}>)', xml, re.DOTALL))
    return Counter(blocks)


def _has_protected_markup(para_xml, generated_revision_ids=None):
    """Return True if editing this paragraph could damage source review markup.

    Revisions created during the current run may be edited again, but source
    revisions, move markup, and all existing comment ranges are protected.
    """
    generated_revision_ids = generated_revision_ids or set()
    if re.search(r'<w:(?:moveFrom|moveTo)\b', para_xml):
        return True
    if re.search(r'<w:comment(?:RangeStart|RangeEnd|Reference)\b', para_xml):
        return True
    ids = {
        int(x) for x in re.findall(r'<w:(?:ins|del)\b[^>]*\bw:id="(\d+)"', para_xml)
    }
    return bool(ids - generated_revision_ids)


def _comment_blocks(xml):
    if not xml:
        return {}
    result = {}
    for m in re.finditer(r'(<w:comment\b[^>]*\bw:id="(\d+)"[^>]*>.*?</w:comment>)', xml, re.DOTALL):
        result[int(m.group(2))] = m.group(1)
    return result


def _comment_marker_counts(doc_xml, comment_id):
    cid = re.escape(str(comment_id))
    return (
        len(re.findall(rf'<w:commentRangeStart\b[^>]*\bw:id="{cid}"', doc_xml)),
        len(re.findall(rf'<w:commentRangeEnd\b[^>]*\bw:id="{cid}"', doc_xml)),
        len(re.findall(rf'<w:commentReference\b[^>]*\bw:id="{cid}"', doc_xml)),
    )


def _assert_source_review_markup_preserved(source_doc, source_comments, output_doc, output_comments):
    """Fail if a source revision or source comment changed or became orphaned."""
    source_revisions = _revision_blocks(source_doc)
    output_revisions = _revision_blocks(output_doc)
    missing_revisions = [block for block, count in source_revisions.items()
                         if output_revisions[block] < count]
    if missing_revisions:
        raise RevisionApplyError(
            f"source tracked-change preservation failed: {len(missing_revisions)} block(s) changed or disappeared"
        )

    source_blocks = _comment_blocks(source_comments)
    output_blocks = _comment_blocks(output_comments)
    for cid, block in source_blocks.items():
        if output_blocks.get(cid) != block:
            raise RevisionApplyError(
                f"source comment {cid} changed, disappeared, or lost author/text metadata"
            )
        before = _comment_marker_counts(source_doc, cid)
        after = _comment_marker_counts(output_doc, cid)
        if before != after or before[0] != before[1] or before[2] < 1:
            raise RevisionApplyError(
                f"source comment {cid} marker integrity failed: before={before}, after={after}"
            )

def _para_text(para_xml):
    return ''.join(re.findall(_WT_RE, para_xml))

def find_para(xml, text, nth=1):
    """Find the nth <w:p> whose combined w:t text contains `text`
    (normalization-tolerant). Returns (start_pos, end_pos, para_xml)."""
    count = 0
    for m in re.finditer(_PARA_RE, xml, re.DOTALL):
        para = m.group(1)
        s, _e = flex_find(_para_text(para), text)
        if s != -1:
            count += 1
            if count == nth:
                return m.start(), m.end(), para
    return None, None, None


def count_para_matches(xml, text):
    """Count paragraphs containing text using the same tolerant matching rules."""
    return sum(
        1 for m in re.finditer(_PARA_RE, xml, re.DOTALL)
        if flex_find(_para_text(m.group(1)), text)[0] != -1
    )

def _get_rpr(run_xml):
    """Extract <w:rPr> from a run XML string, or return a minimal default."""
    m = re.search(r'(<w:rPr>.*?</w:rPr>)', run_xml, re.DOTALL)
    return m.group(1) if m else '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'

def _detect_body_rpr(para_xml):
    """Detect the body run properties (font + size) from a paragraph's runs, to
    reuse for newly inserted runs so inserted text matches the surrounding body
    text. Prefer a run whose rPr carries an explicit font or size; fall back to
    the first run's rPr, then to the minimal eastAsia hint."""
    runs = list(re.finditer(_RUN_RE, para_xml, re.DOTALL))
    fallback = None
    for rm in runs:
        m = re.search(r'<w:rPr>.*?</w:rPr>', rm.group(1), re.DOTALL)
        if not m:
            continue
        rpr = m.group(0)
        if fallback is None:
            fallback = rpr
        if re.search(r'<w:(?:rFonts|sz|szCs)\b', rpr):
            return rpr
    return fallback or '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'

def _anchor_ppr(para_xml):
    """Extract a paragraph's <w:pPr> for reuse in inserted paragraphs, stripping
    numbering and named style so inserted list items do not inherit unintended
    numbering. Falls back to a body default when no pPr is present."""
    m = re.search(r'<w:pPr>.*?</w:pPr>', para_xml, re.DOTALL)
    if not m:
        return '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr>'
    ppr = re.sub(r'<w:numPr>.*?</w:numPr>', '', m.group(0), flags=re.DOTALL)
    ppr = re.sub(r'<w:pStyle\b[^>]*/>', '', ppr)
    return ppr

def _segs_to_xml(segs, rpr, author, date, cid):
    """Emit OOXML for minimal diff segments. Returns (xml, next_cid)."""
    out = []
    for t, s in segs:
        if t == 'eq':
            out.append(f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(s)}</w:t></w:r>')
        elif t == 'del':
            out.append(
                f'<w:del w:id="{cid}" w:author="{author}" w:date="{date}">'
                f'<w:r>{rpr}<w:delText xml:space="preserve">{xml_esc(s)}</w:delText></w:r>'
                f'</w:del>')
            cid += 1
        else:  # ins
            out.append(
                f'<w:ins w:id="{cid}" w:author="{author}" w:date="{date}">'
                f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(s)}</w:t></w:r>'
                f'</w:ins>')
            cid += 1
    return ''.join(out), cid

def tracked_replace(para_xml, old_text, new_text, author, date, change_id_counter):
    """
    Within a paragraph XML string, replace old_text with new_text using tracked
    changes. The emitted marks are automatically minimized: common affixes stay
    as plain runs; only differing cores become w:del/w:ins segments.
    Returns (modified_para, ok_flag, next_change_id, segs_or_None).
    segs is None when old_text was not found; ok_flag False when not found or
    when the change is a no-op.
    """
    runs = list(re.finditer(_RUN_RE, para_xml, re.DOTALL))
    if not runs:
        return para_xml, False, change_id_counter, None

    combined = []
    for rm in runs:
        combined.append((rm, ''.join(re.findall(_WT_RE, rm.group(1)))))

    full_text = ''.join(c[1] for c in combined)
    s0, s1 = flex_find(full_text, old_text)
    if s0 == -1:
        return para_xml, False, change_id_counter, None

    # Minimal segments computed against the DOCUMENT's actual span text, so
    # deleted/kept characters always match the source bytes even when the
    # match was made via normalization.
    doc_span = full_text[s0:s1]
    segs = seg_diff(doc_span, new_text)
    if all(t == 'eq' for t, _ in segs):
        return para_xml, False, change_id_counter, segs  # no-op

    # Map char span [s0, s1) onto runs
    pos = 0
    start_run = end_run = 0
    start_off = end_off = 0
    for i, (_rm, t) in enumerate(combined):
        if pos + len(t) > s0:
            start_run = i
            start_off = s0 - pos
            break
        pos += len(t)
    pos = 0
    for i, (_rm, t) in enumerate(combined):
        if pos + len(t) >= s1:
            end_run = i
            end_off = s1 - pos
            break
        pos += len(t)

    first_rm, first_text = combined[start_run]
    last_rm, last_text = combined[end_run]
    rpr = _get_rpr(first_rm.group(1))
    cid = change_id_counter

    inner = ''
    prefix_text = first_text[:start_off]
    if prefix_text:
        inner += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(prefix_text)}</w:t></w:r>'
    segs_xml, cid = _segs_to_xml(segs, rpr, author, date, cid)
    inner += segs_xml
    suffix_text = last_text[end_off:]
    if suffix_text:
        inner += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(suffix_text)}</w:t></w:r>'

    new_para = para_xml[:first_rm.start()] + inner + para_xml[last_rm.end():]
    return new_para, True, cid, segs

def make_insert_para(text, author, date, change_id_counter, rpr=None, ppr=None):
    """Create a new paragraph with full tracked insertion.

    rpr: run properties (font + size) applied to the inserted text so it matches
    the surrounding body text; defaults to a minimal eastAsia hint.
    ppr: paragraph properties copied from the anchor paragraph so indentation,
    spacing and alignment match the body; defaults to a body-friendly fallback.
    """
    if not rpr:
        rpr = '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'
    if not ppr:
        ppr = '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr>'
    iid = change_id_counter
    change_id_counter += 2
    return (
        f'<w:p>'
        f'{ppr}'
        f'<w:ins w:id="{iid}" w:author="{author}" w:date="{date}">'
        f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(text)}</w:t></w:r>'
        f'</w:ins></w:p>'
    ), change_id_counter

def add_comment_markers(para_xml, target_text, comment_id):
    """
    Add commentRangeStart/End markers around target_text within a paragraph.
    Markers are placed as siblings of w:r (NOT inside w:t).
    Returns (modified_para, success_flag).
    """
    runs = list(re.finditer(_RUN_RE, para_xml, re.DOTALL))

    combined = []
    for rm in runs:
        combined.append((rm, ''.join(re.findall(_WT_RE, rm.group(1)))))

    full_text = ''.join(c[1] for c in combined)
    idx, end_pos = flex_find(full_text, target_text)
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

    if offset_in_run + (end_pos - idx) <= len(combined[start_run][1]):
        # Single run — split and wrap
        rm = combined[start_run][0]
        t = combined[start_run][1]
        prefix = t[:offset_in_run]
        target_actual = t[offset_in_run:offset_in_run + (end_pos - idx)]
        suffix = t[offset_in_run + (end_pos - idx):]
        rpr = _get_rpr(rm.group(1))

        replacement = ''
        if prefix:
            replacement += f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(prefix)}</w:t></w:r>'
        replacement += (
            f'<w:commentRangeStart w:id="{comment_id}"/>'
            f'<w:r>{rpr}<w:t xml:space="preserve">{xml_esc(target_actual)}</w:t></w:r>'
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
        while consumed < (end_pos - idx) and end_idx + 1 < len(combined):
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

def _existing_hex_attributes(work_dir, filenames, attribute):
    """Return hexadecimal OOXML attribute values already used by the source."""
    values = set()
    pattern = re.compile(
        rf'\b(?:[A-Za-z0-9_]+:)?{re.escape(attribute)}="([0-9A-Fa-f]{{1,8}})"'
    )
    for filename in filenames:
        path = os.path.join(work_dir, "word", filename)
        if not os.path.exists(path):
            continue
        with open(path, "r", encoding="utf-8") as f:
            values.update(int(value, 16) for value in pattern.findall(f.read()))
    return values

def _next_unique_hex(used, start):
    """Allocate a positive eight-digit hex id allowed by ST_LongHexNumber."""
    value = start
    while value in used:
        value += 1
    if value <= 0 or value >= 0x7FFFFFFF:
        raise RevisionApplyError("no valid OOXML comment metadata id is available")
    used.add(value)
    return f"{value:08X}"

def _assign_comment_metadata(comments_config, work_dir):
    """Assign unique paragraph and durable ids without colliding with source comments."""
    comments = [copy.deepcopy(c) for c in comments_config]
    para_files = ("comments.xml", "commentsExtended.xml", "commentsIds.xml")
    durable_files = ("commentsIds.xml", "commentsExtensible.xml")
    used_para_ids = _existing_hex_attributes(work_dir, para_files, "paraId")
    used_durable_ids = _existing_hex_attributes(work_dir, durable_files, "durableId")
    next_para_id = 0x10000001
    next_durable_id = 0x20000001

    for comment in comments:
        comment["_para_id"] = _next_unique_hex(used_para_ids, next_para_id)
        next_para_id = int(comment["_para_id"], 16) + 1
        comment["_durable_id"] = _next_unique_hex(used_durable_ids, next_durable_id)
        next_durable_id = int(comment["_durable_id"], 16) + 1
    return comments

def generate_comments_xml(comments_config, author, initials, date, existing_xml=None):
    """Generate or append comments.xml content from config."""
    items = []
    for c in comments_config:
        cid = c["id"]
        text = xml_esc(c["text"])
        pid = c["_para_id"]

        items.append(
            f'  <w:comment w:id="{cid}" w:author="{xml_esc(author)}" w:date="{date}" w:initials="{xml_esc(initials)}">\n'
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
        if 'xmlns:w14=' not in existing_xml:
            existing_xml = existing_xml.replace(
                '<w:comments',
                '<w:comments xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
                1,
            )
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
    # commentsExtended.xml (Word 2013+)
    ex_lines = []
    for comment in comments_config:
        pid = comment["_para_id"]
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
    for comment in comments_config:
        pid = comment["_para_id"]
        durable_id = comment["_durable_id"]
        id_lines.append(
            f'  <w16cid:commentId w16cid:durableId="{durable_id}" w16cid:paraId="{pid}"/>'
        )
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
    for comment in comments_config:
        durable_id = comment["_durable_id"]
        cex_lines.append(
            f'  <w16cex:commentExtensible w16cex:durableId="{durable_id}" w16cex:dateUtc="{date}"/>'
        )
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
# Dry-run: validation + HTML preview (only changed paragraphs)
# ══════════════════════════════════════════════════════════════════════════════

_PREVIEW_CSS = """
body{font-family:"Microsoft YaHei","PingFang SC",sans-serif;margin:32px;color:#222;line-height:1.7}
h1{font-size:20px;border-bottom:2px solid #c00000;padding-bottom:8px}
h2{font-size:16px;margin-top:28px}
.sum{background:#f7f7f7;border:1px solid #ddd;border-radius:6px;padding:12px 16px;font-size:13px}
.card{border:1px solid #ddd;border-radius:6px;margin:14px 0;padding:12px 16px}
.card-h{font-size:12px;color:#666;margin-bottom:8px}
.para{font-size:14px;background:#fcfcfc;padding:10px;border-radius:4px;white-space:pre-wrap}
.del{color:#c00000;text-decoration:line-through;background:#fdecec}
.ins{color:#c00000;text-decoration:underline;background:#fff6e0}
.warn{color:#b26a00;font-size:12px;margin-top:6px}
.err{color:#c00000;font-size:12px;margin-top:6px}
.cmt{font-size:13px;background:#f0f6ff;border-left:3px solid #2f6fd0;padding:8px 12px;margin:8px 0}
table{border-collapse:collapse;font-size:12px;margin-top:8px}
td,th{border:1px solid #ddd;padding:4px 10px}
th{background:#f0f0f0}
.legend{font-size:12px;color:#666;margin-top:6px}
"""

def _render_change_card(idx, tc_type, para_no, anchor, before_text, s0, s1, segs, warns, new_para_text=None):
    """Render one preview card. For replace: annotated before-text. For
    insert_after: anchor paragraph + inserted paragraph."""
    esc = _html.escape
    parts = [f'<div class="card"><div class="card-h">修订 #{idx} · {esc(tc_type)} · 段落 P{para_no} · 锚点「{esc(anchor[:30])}」</div>']
    if tc_type == 'insert_after':
        parts.append(f'<div class="para">{esc(before_text)}</div>')
        parts.append(f'<div class="para" style="margin-top:6px"><span class="ins">{esc(new_para_text or "")}</span></div>')
    else:
        annotated = esc(before_text[:s0])
        for t, s in segs:
            if t == 'eq':
                annotated += esc(s)
            elif t == 'del':
                annotated += f'<span class="del">{esc(s)}</span>'
            else:
                annotated += f'<span class="ins">{esc(s)}</span>'
        annotated += esc(before_text[s1:])
        parts.append(f'<div class="para">{annotated}</div>')
    for w in warns:
        parts.append(f'<div class="warn">⚠ {esc(w)}</div>')
    parts.append('</div>')
    return ''.join(parts)

def dry_run(source_docx, config, cfg_path):
    """Validate the config against source_docx without writing a .docx.
    Prints a report and writes an HTML preview of ONLY the changed paragraphs."""
    tracked_changes = config.get("tracked_changes", [])
    comments = config.get("comments", [])

    with zipfile.ZipFile(source_docx, 'r') as zf:
        doc = zf.read('word/document.xml').decode('utf-8')

    paras = []
    for m in re.finditer(_PARA_RE, doc, re.DOTALL):
        paras.append(_para_text(m.group(1)))
    # accepted-view simulation state (text only)
    state = list(paras)

    cards = []
    warnings = []
    total_del = total_ins = 0
    applied = 0

    def match_para(anchor, nth, explicit_nth, label):
        matches = [pi for pi, t in enumerate(state) if flex_find(t, anchor)[0] != -1]
        if not matches:
            warnings.append(f"{label}: 锚点 '{anchor[:30]}' 未命中任何段落")
            return None
        if len(matches) > 1 and not explicit_nth:
            warnings.append(f"{label}: 锚点 '{anchor[:30]}' 命中 {len(matches)} 个段落但未指定 nth，已阻止执行")
            return None
        if nth > len(matches):
            warnings.append(f"{label}: 锚点 '{anchor[:30]}' 仅命中 {len(matches)} 段，nth={nth} 超出范围")
            return None
        return matches[nth - 1]

    for i, tc in enumerate(tracked_changes):
        label = f"Change {i+1}"
        tc_type = tc.get("type", "replace")
        anchor = tc.get("anchor", "")
        nth = tc.get("nth", 1)
        explicit_nth = "nth" in tc

        pi = match_para(anchor, nth, explicit_nth, label)
        if pi is None:
            continue

        if tc_type == "replace":
            old = tc.get("old", "")
            new = tc.get("new", "")
            text = state[pi]
            s0, s1 = flex_find(text, old)
            if s0 == -1:
                warnings.append(f"{label}: old 文本在段落 P{pi+1} 内未找到")
                continue
            doc_span = text[s0:s1]
            segs = seg_diff(doc_span, new)
            ch_del = sum(len(s) for t, s in segs if t == 'del')
            ch_ins = sum(len(s) for t, s in segs if t == 'ins')
            changed = ch_del + ch_ins
            ratio = changed / max(len(text), 1)
            sim = difflib.SequenceMatcher(None, doc_span, new, autojunk=False).ratio() if (doc_span or new) else 1.0
            w = []
            if doc_span == new:
                w.append("替换后无实质变化（old 与 new 相同），建议删除该条配置")
            if len(doc_span) > 80 and sim > 0.85:
                w.append(f"old/new 相似度 {sim:.0%} 且 old 长达 {len(doc_span)} 字，建议缩小 old 范围（执行器仍会按最小差异打痕）")
            accepted = text[:s0] + ''.join(s for t, s in segs if t in ('eq', 'ins')) + text[s1:]
            if not accepted.strip():
                w.append("删除后段落为空，请确认是否应整段删除")
            if ratio > 0.6:
                w.append(f"该段修订字符占比 {ratio:.0%} 超过 60%，建议复核是否为整段重写")
            warnings.extend(f"{label}: {x}" for x in w)
            total_del += ch_del
            total_ins += ch_ins
            if doc_span != new:
                applied += 1
            cards.append(_render_change_card(i + 1, tc_type, pi + 1, anchor, text, s0, s1, segs, w))
            state[pi] = accepted
        elif tc_type == "insert_after":
            text_new = tc.get("text", "")
            if not text_new:
                warnings.append(f"{label}: insert_after 的 text 为空")
                continue
            total_ins += len(text_new)
            applied += 1
            cards.append(_render_change_card(i + 1, tc_type, pi + 1, anchor, state[pi], 0, 0, [], [], new_para_text=text_new))
            state.insert(pi + 1, text_new)
        else:
            warnings.append(f"{label}: 不支持的 type '{tc_type}'")

    placed_comments = []
    for i, cmt in enumerate(comments):
        label = f"Comment {cmt.get('id', i)}"
        anchor = cmt.get("anchor", "")
        nth = cmt.get("nth", 1)
        pi = match_para(anchor, nth, "nth" in cmt, label)
        if pi is None:
            continue
        placed_comments.append((anchor, cmt.get("text", "")))

    # ── console report ──
    print(f"DRY-RUN: {source_docx}")
    print(f"  tracked_changes: {applied}/{len(tracked_changes)} 可应用")
    print(f"  comments:        {len(placed_comments)}/{len(comments)} 可锚定")
    print(f"  预计打痕字符:    删除 {total_del} 字 / 新增 {total_ins} 字")
    if warnings:
        print(f"  警告 ({len(warnings)}):")
        for x in warnings:
            print(f"    - {x}")
    else:
        print("  警告: 无")

    # ── HTML preview (only changed paragraphs) ──
    base = os.path.splitext(os.path.basename(cfg_path))[0]
    out_html = os.path.join(os.path.dirname(os.path.abspath(source_docx)), f"{base}_preview.html")
    esc = _html.escape
    rows = []
    body = [
        '<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">',
        f'<title>修订对照预览 - {esc(base)}</title><style>{_PREVIEW_CSS}</style></head><body>',
        f'<h1>修订对照预览（仅展示有修订的段落）</h1>',
        f'<div class="sum">源文件：{esc(os.path.basename(source_docx))}　|　配置：{esc(os.path.basename(cfg_path))}　|　'
        f'可应用修订 {applied}/{len(tracked_changes)}　批注 {len(placed_comments)}/{len(comments)}　|　'
        f'预计打痕：删除 {total_del} 字 / 新增 {total_ins} 字'
        f'<div class="legend">图例：<span class="del">删除</span>　<span class="ins">新增</span></div></div>',
    ]
    if warnings:
        body.append('<h2>预检警告</h2>')
        for x in warnings:
            body.append(f'<div class="err">⚠ {esc(x)}</div>')
    body.append('<h2>修订对照</h2>')
    body.extend(cards)
    if placed_comments:
        body.append('<h2>批注</h2>')
        for a, t in placed_comments:
            body.append(f'<div class="cmt"><b>锚点「{esc(a[:40])}」</b><br>{esc(t)}</div>')
    body.append('</body></html>')
    with open(out_html, 'w', encoding='utf-8') as f:
        f.write(''.join(body))
    print(f"  HTML 预览: {out_html}")
    complete = applied == len(tracked_changes) and len(placed_comments) == len(comments)
    return 0 if complete else 1

# ══════════════════════════════════════════════════════════════════════════════
# Main processing
# ══════════════════════════════════════════════════════════════════════════════

def process(source_docx, config, output_docx):
    """Apply all revisions from config to source_docx, produce output_docx."""
    author, initials, _output_label, date = resolve_metadata(config)
    tracked_changes = config.get("tracked_changes", [])
    comments = config.get("comments", [])
    if not isinstance(tracked_changes, list) or not isinstance(comments, list):
        raise RevisionApplyError("tracked_changes and comments must be lists")
    if not zipfile.is_zipfile(source_docx):
        raise RevisionApplyError(f"source is not a valid docx ZIP archive: {source_docx}")

    if not os.path.isabs(output_docx):
        output_docx = os.path.join(os.path.dirname(os.path.abspath(source_docx)), output_docx)
    output_docx = os.path.abspath(output_docx)
    output_dir = os.path.dirname(output_docx) or os.getcwd()
    if not os.path.isdir(output_dir):
        raise RevisionApplyError(f"output directory does not exist: {output_dir}")

    work_dir = tempfile.mkdtemp(prefix="docx_work_")
    temp_output = None
    try:
        with zipfile.ZipFile(source_docx, 'r') as zf:
            bad_member = zf.testzip()
            if bad_member:
                raise RevisionApplyError(f"source ZIP CRC check failed: {bad_member}")
            zf.extractall(work_dir)

        existing_comment_ids = _existing_comment_ids(work_dir)
        comments = _assign_comment_ids(comments, existing_comment_ids)

        doc_path = os.path.join(work_dir, "word", "document.xml")
        with open(doc_path, 'r', encoding='utf-8') as f:
            source_doc = f.read()
        doc = source_doc

        comments_path = os.path.join(work_dir, "word", "comments.xml")
        source_comments = ""
        if os.path.exists(comments_path):
            with open(comments_path, 'r', encoding='utf-8') as f:
                source_comments = f.read()

        source_ids = _revision_ids(source_doc)
        change_id = max(source_ids, default=-1) + 1
        generated_revision_ids = set()
        changes_applied = 0
        errors = []

        # Detect the body font/size from the first revision point so that
        # inserted runs reuse it and match the surrounding body text.
        body_rpr = None
        for _tc in tracked_changes:
            if not isinstance(_tc, dict):
                continue
            _anchor = _tc.get("anchor", "")
            if not _anchor:
                continue
            _s, _e, _para = find_para(doc, _anchor, _tc.get("nth", 1))
            if _para is not None:
                body_rpr = _detect_body_rpr(_para)
                break

        for i, tc in enumerate(tracked_changes):
            label = f"Change {i+1}"
            if not isinstance(tc, dict):
                errors.append(f"{label}: configuration item must be an object")
                continue
            tc_type = tc.get("type", "replace")
            anchor = tc.get("anchor", "")
            nth = tc.get("nth", 1)
            if not isinstance(anchor, str) or not anchor:
                errors.append(f"{label}: non-empty anchor is required")
                continue
            if not isinstance(nth, int) or nth < 1:
                errors.append(f"{label}: nth must be a positive integer")
                continue

            match_count = count_para_matches(doc, anchor)
            if "nth" not in tc and match_count > 1:
                errors.append(
                    f"{label}: anchor '{anchor[:30]}' matches {match_count} paragraphs; specify nth"
                )
                continue

            s, e, para = find_para(doc, anchor, nth)
            if s is None:
                errors.append(f"{label}: anchor '{anchor[:30]}' (nth={nth}) not found")
                continue

            if tc_type == "replace":
                old = tc.get("old")
                new = tc.get("new")
                if not isinstance(old, str) or not old or not isinstance(new, str):
                    errors.append(f"{label}: replace requires non-empty string old and string new")
                    continue
                if _has_protected_markup(para, generated_revision_ids):
                    errors.append(
                        f"{label}: target paragraph contains source revisions/comments; "
                        "automatic replacement was blocked to preserve review markup"
                    )
                    continue
                first_new_id = change_id
                new_para, ok, change_id, segs = tracked_replace(
                    para, old, new, author, date, change_id
                )
                if not ok:
                    reason = "no-op (old equals new)" if segs is not None else "old text not found"
                    errors.append(f"{label}: {reason}")
                    continue
                generated_revision_ids.update(range(first_new_id, change_id))
                doc = doc[:s] + new_para + doc[e:]
                changes_applied += 1
                print(f"  [OK] Replace #{i+1}: anchored on '{anchor[:40]}...'")

            elif tc_type == "insert_after":
                text = tc.get("text")
                if not isinstance(text, str) or not text:
                    errors.append(f"{label}: insert_after requires non-empty string text")
                    continue
                first_new_id = change_id
                new_p, change_id = make_insert_para(
                    text, author, date, change_id,
                    rpr=body_rpr, ppr=_anchor_ppr(para),
                )
                generated_revision_ids.update(range(first_new_id, change_id))
                doc = doc[:e] + new_p + doc[e:]
                changes_applied += 1
                print(f"  [OK] Insert #{i+1}: after '{anchor[:40]}...'")
            else:
                errors.append(f"{label}: unsupported type '{tc_type}'")

        comments_added = 0
        placed_comments = []
        for i, cmt in enumerate(comments):
            label = f"Comment {cmt.get('id', i) if isinstance(cmt, dict) else i}"
            if not isinstance(cmt, dict):
                errors.append(f"{label}: configuration item must be an object")
                continue
            anchor = cmt.get("anchor", "")
            nth = cmt.get("nth", 1)
            cid = cmt.get("id", i)
            text_value = cmt.get("text")
            if not isinstance(anchor, str) or not anchor or not isinstance(text_value, str) or not text_value:
                errors.append(f"{label}: non-empty anchor and text are required")
                continue
            if not isinstance(nth, int) or nth < 1:
                errors.append(f"{label}: nth must be a positive integer")
                continue

            match_count = count_para_matches(doc, anchor)
            if "nth" not in cmt and match_count > 1:
                errors.append(
                    f"{label}: anchor '{anchor[:30]}' matches {match_count} paragraphs; specify nth"
                )
                continue

            s, e, para = find_para(doc, anchor, nth)
            if s is None:
                errors.append(f"{label}: paragraph with '{anchor[:30]}' not found")
                continue
            if _has_protected_markup(para):
                errors.append(
                    f"{label}: target paragraph contains revisions/comments; "
                    "automatic comment placement was blocked to preserve review markup"
                )
                continue
            new_para, ok = add_comment_markers(para, anchor, cid)
            if not ok:
                errors.append(f"{label}: could not anchor '{anchor[:30]}' in paragraph")
                continue
            doc = doc[:s] + new_para + doc[e:]
            comments_added += 1
            placed_comments.append(cmt)
            print(f"  [OK] Comment {cid}: anchored on '{anchor[:40]}...'")

        if errors:
            raise RevisionApplyError("\n".join(errors))

        with open(doc_path, 'w', encoding='utf-8') as f:
            f.write(doc)
        try:
            ET.parse(doc_path)
        except ET.ParseError as err:
            raise RevisionApplyError(f"document.xml is not well-formed: {err}") from err
        print("  [OK] document.xml is well-formed")

        if placed_comments:
            placed_comments = _assign_comment_metadata(placed_comments, work_dir)
            existing_xml = source_comments or None
            comments_xml = generate_comments_xml(placed_comments, author, initials, date, existing_xml)
            with open(comments_path, 'w', encoding='utf-8') as f:
                f.write(comments_xml)
            generate_comments_extras(placed_comments, date, work_dir)
            update_content_types(work_dir)
            update_rels(work_dir)
            print(f"  Comments generated: {len(comments)} configured, {comments_added} placed")

        output_comments = ""
        if os.path.exists(comments_path):
            with open(comments_path, 'r', encoding='utf-8') as f:
                output_comments = f.read()
            try:
                ET.fromstring(output_comments)
            except ET.ParseError as err:
                raise RevisionApplyError(f"comments.xml is not well-formed: {err}") from err

        _assert_source_review_markup_preserved(
            source_doc, source_comments, doc, output_comments
        )
        print("  [OK] Source revisions and comments are preserved")

        fd, temp_output = tempfile.mkstemp(prefix="cta_review_", suffix=".docx")
        os.close(fd)
        repack_docx(work_dir, temp_output)
        with zipfile.ZipFile(temp_output, 'r') as zf:
            bad_member = zf.testzip()
            if bad_member:
                raise RevisionApplyError(f"output ZIP CRC check failed: {bad_member}")
            ET.fromstring(zf.read("word/document.xml"))
            if "word/comments.xml" in zf.namelist():
                ET.fromstring(zf.read("word/comments.xml"))

        try:
            os.replace(temp_output, output_docx)
        except OSError:
            shutil.move(temp_output, output_docx)
        temp_output = None

        print(f"\n{'='*50}")
        print("SUMMARY")
        print(f"{'='*50}")
        print(f"Tracked changes: {changes_applied}/{len(tracked_changes)}")
        print(f"Comments placed:  {comments_added}/{len(comments)}")
        print("Source review markup: preserved")
        print(f"\nOutput: {output_docx}")
        print(f"Size:   {os.path.getsize(output_docx):,} bytes")
        return changes_applied, comments_added, []
    finally:
        if temp_output and os.path.exists(temp_output):
            try:
                os.remove(temp_output)
            except OSError:
                pass
        shutil.rmtree(work_dir, ignore_errors=True)

# ══════════════════════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python apply_revisions.py <source.docx> <config.json> [output.docx]")
        print("       python apply_revisions.py <source.docx> <config.json> --dry-run")
        print()
        print("--dry-run: validate anchors/changes and write <config>_preview.html")
        print("           (only paragraphs with changes), without writing a .docx.")
        print()
        print("Config JSON format:")
        print("  {")
        print('    "author": "Legal",')
        print('    "initials": "",  // blank inherits author')
        print('    "output_label": "",  // blank inherits author')
        print('    "date": "",  // blank uses current UTC time')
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

    if len(sys.argv) > 3 and sys.argv[3] == "--dry-run":
        sys.exit(dry_run(src, cfg, cfg_path))

    if len(sys.argv) > 3:
        out = sys.argv[3]
    else:
        _author, _initials, output_label, date = resolve_metadata(cfg)
        match = re.search(r"(\d{4})-?(\d{2})-?(\d{2})", date)
        stamp = "".join(match.groups()) if match else datetime.now().strftime("%Y%m%d")
        root, ext = os.path.splitext(src)
        out = f"{root}-{safe_filename_label(output_label)}{stamp}{ext or '.docx'}"
    try:
        process(src, cfg, out)
    except (RevisionApplyError, OSError, zipfile.BadZipFile, ET.ParseError) as err:
        print(f"[FAIL] {err}", file=sys.stderr)
        sys.exit(1)
