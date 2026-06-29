import re
import html as html_mod
import tempfile, os
from datetime import timedelta

IST_OFFSET = timedelta(hours=5, minutes=30)

# Format 3: ** Count of TABLE_NAME **
TABLE_HEADER_RE = re.compile(r'Count\s+of\s+([A-Za-z0-9_#\$]+)\*{0,2}', re.IGNORECASE)

# Format 2 SOURCE: schema.table:count  (no @ sign)
NOT_SYNC_SRC_RE = re.compile(r'^([A-Za-z0-9_]+)\.([A-Za-z0-9_]+):(\d+)\s*$')
# Format 2 TARGET: schema.table@remote:count
NOT_SYNC_TGT_RE = re.compile(r'^([A-Za-z0-9_]+)\.([A-Za-z0-9_]+)@[^:]+:(\d+)\s*$')

# Format 4 HTML: Count_Diffrence | TableName | NumRows | TableName | NumRows
HTML_TABLE_RE   = re.compile(r'<table[^>]*>(.*?)</table>', re.IGNORECASE | re.DOTALL)
HTML_ROW_RE     = re.compile(r'<tr[^>]*>(.*?)</tr>',      re.IGNORECASE | re.DOTALL)
HTML_CELL_RE    = re.compile(r'<t[dh][^>]*>(.*?)</t[dh]>', re.IGNORECASE | re.DOTALL)


def strip_tags(text):
    text = re.sub(r'<[^>]+>', '', text)
    return html_mod.unescape(text).strip()


def extract_stream(subject):
    if not subject:
        return ''
    s = re.sub(r'^(FW|RE|FWD)\s*:\s*', '', subject, flags=re.IGNORECASE).strip()
    s = re.sub(r'^(NOT\s*SYNC|SYNC)\s*:\s*', '', s, flags=re.IGNORECASE).strip()
    s = re.sub(r'\s*-\s*\d{2}-\w{3}-\d{4}.*$', '', s).strip()
    s = re.sub(r'-?GG-COUNT.*$',  '', s, flags=re.IGNORECASE).strip()
    s = re.sub(r'-?DMS-COUNT.*$', '', s, flags=re.IGNORECASE).strip()
    return s.strip()


def stream_to_source_db(stream):
    """CTS-PRD-TO-CDB-PRD  →  CTSPRD"""
    s = stream.upper()
    if '-TO-' in s:
        return s.split('-TO-')[0].replace('-', '')
    return s.replace('-', '')


def is_separator(line):
    return bool(re.match(r'^[\*\-=\s]+$', line))


# ── Format 2: NOT-SYNC replication_ro lines ──────────────────────────────────
def parse_format2(lines, stream, subject):
    """
    Parses lines like:
      apcts.PROP_NOTES :166010540          <- source (no @ sign)
      apcdb.PROP_NOTES@db_info_gg...:166010579  <- target (has @ sign)

    Handles:
    - Mixed case (PROP_NOTES vs prop_notes)
    - Split lines where number wraps to next line
    - Space before colon: "apcts.PROP_NOTES :166010540"
    """
    full_lines = []
    i = 0
    while i < len(lines):
        ln = lines[i]
        while (i + 1 < len(lines)
               and re.match(r'^\d+\s*$', lines[i+1])
               and re.search(r':\d+$', ln.rstrip())):
            ln = ln.rstrip() + lines[i+1].strip()
            i += 1
        full_lines.append(ln)
        i += 1

    SRC_RE = re.compile(
        r'^([A-Za-z0-9_]+)\.([A-Za-z0-9_]+)\s*:(\d+)\s*$'
    )
    TGT_RE = re.compile(
        r'^([A-Za-z0-9_]+)\.([A-Za-z0-9_]+)@[A-Za-z0-9_\.\-]+:(\d+)\s*$'
    )

    source_map = {}
    target_map = {}

    for ln in full_lines:
        ln = ln.strip()
        m = TGT_RE.match(ln)
        if m:
            tbl = m.group(2).upper()
            target_map[tbl] = (m.group(1).upper(), int(m.group(3)))
            continue
        m = SRC_RE.match(ln)
        if m:
            tbl = m.group(2).upper()
            source_map[tbl] = (m.group(1).upper(), int(m.group(3)))

    rows = []
    seen = set()
    for tbl, (ss, sc) in source_map.items():
        if tbl in seen:
            continue
        seen.add(tbl)
        if tbl in target_map:
            ts, tc = target_map[tbl]
        else:
            ts, tc = ss, sc
        diff = sc - tc
        rows.append({
            "schema_table": f"{ss}.{tbl}",
            "source_count": sc,
            "target_count": tc,
            "diff":         diff,
            "remark":       "SYNC" if diff == 0 else "NOT-SYNC",
            "stream":       stream,
            "subject":      subject
        })
    return rows


# ── Format 3: ** Count of TABLE ** blocks ────────────────────────────────────
def parse_format3(lines, stream, subject):
    rows = []
    i = 0
    while i < len(lines):
        m = TABLE_HEADER_RE.search(lines[i])
        if m:
            tbl_name = m.group(1).rstrip('*').strip()
            counts = []; db_names = []; j = i + 1
            while j < len(lines) and len(counts) < 2:
                ln = lines[j]
                if TABLE_HEADER_RE.search(ln): break
                if ln.upper() == 'NAME':
                    j += 1
                    while j < len(lines) and is_separator(lines[j]): j += 1
                    if j < len(lines) and not is_separator(lines[j]):
                        db_names.append(lines[j].strip()); j += 1
                    continue
                if ln.upper().startswith('COUNT'):
                    j += 1
                    while j < len(lines) and is_separator(lines[j]): j += 1
                    if j < len(lines):
                        num = lines[j].replace(',', '').strip()
                        if num.isdigit():
                            counts.append(int(num)); j += 1
                    continue
                j += 1
            if len(counts) == 2:
                sc, tc = counts[0], counts[1]
                diff   = sc - tc
                rows.append({'schema_table': tbl_name.upper(),
                             'source_count': sc, 'target_count': tc, 'diff': diff,
                             'remark': 'SYNC' if diff == 0 else 'NOT-SYNC',
                             'stream': stream, 'subject': subject})
            i = j
        else:
            i += 1
    return rows


# ── Format 4: HTML attachment with Count_Diffrence table ─────────────────────
def parse_format4_html(html_content, stream, subject):
    """
    Parses HTML tables with columns:
    Count_Diffrence | TableName(src) | NumRows(src) | TableName(tgt) | NumRows(tgt)
    """
    rows = []
    html_content = re.sub(r'<style[^>]*>.*?</style>', '', html_content, flags=re.DOTALL|re.IGNORECASE)
    html_content = re.sub(r'<script[^>]*>.*?</script>', '', html_content, flags=re.DOTALL|re.IGNORECASE)

    for tbl_match in HTML_TABLE_RE.finditer(html_content):
        tbl_html = tbl_match.group(1)
        tbl_rows = HTML_ROW_RE.findall(tbl_html)
        if not tbl_rows:
            continue

        header_cells = [strip_tags(c.group(1)).strip().lower()
                        for c in HTML_CELL_RE.finditer(tbl_rows[0])]

        if not any('count' in h and ('diff' in h or 'diff' in h) for h in header_cells):
            if not any('diffr' in h or 'difference' in h for h in header_cells):
                continue

        diff_idx    = next((i for i, h in enumerate(header_cells) if 'diff' in h), 0)
        tbl_indices = [i for i, h in enumerate(header_cells) if 'table' in h or 'name' in h]
        num_indices = [i for i, h in enumerate(header_cells) if 'num' in h or 'row' in h or 'count' in h.replace('count_diff','')]

        if len(tbl_indices) >= 2:
            src_tbl_idx = tbl_indices[0]
            tgt_tbl_idx = tbl_indices[1]
        else:
            src_tbl_idx, tgt_tbl_idx = 1, 3

        if len(num_indices) >= 2:
            src_num_idx = num_indices[0]
            tgt_num_idx = num_indices[1]
        else:
            src_num_idx, tgt_num_idx = 2, 4

        for tr in tbl_rows[1:]:
            cells = [strip_tags(c.group(1)).strip() for c in HTML_CELL_RE.finditer(tr)]
            if len(cells) < 4:
                continue
            try:
                src_tbl  = cells[src_tbl_idx] if src_tbl_idx < len(cells) else ''
                tgt_tbl  = cells[tgt_tbl_idx] if tgt_tbl_idx < len(cells) else ''
                src_str  = cells[src_num_idx].replace(',', '').replace(' ', '') if src_num_idx < len(cells) else ''
                tgt_str  = cells[tgt_num_idx].replace(',', '').replace(' ', '') if tgt_num_idx < len(cells) else ''

                if not src_str.lstrip('-').isdigit() or not tgt_str.lstrip('-').isdigit():
                    continue

                src_cnt  = int(src_str)
                tgt_cnt  = int(tgt_str)

                raw_diff = cells[diff_idx] if diff_idx < len(cells) else ''
                diff_str = ''.join(c for c in raw_diff if c.isdigit() or c == '-')
                try:
                    diff = int(diff_str) if diff_str else (src_cnt - tgt_cnt)
                except Exception:
                    diff = src_cnt - tgt_cnt

                tbl_name = src_tbl.upper().split('.')[-1].strip()
                if not tbl_name or tbl_name in ('TABLENAME', 'TABLE', 'NAME', ''):
                    continue

                rows.append({
                    'schema_table': tbl_name,
                    'source_count': src_cnt,
                    'target_count': tgt_cnt,
                    'diff':         diff,
                    'remark':       'SYNC' if diff == 0 else 'NOT-SYNC',
                    'stream':       stream,
                    'subject':      subject
                })
            except Exception:
                continue

    return rows


def _parse_mail_inner(mail, subject, htmlbody):
    stream   = extract_stream(subject)
    subj_up  = subject.upper()

    is_pure_sync = (
        re.search(r'(^FW\s*:\s*)?SYNC\s*:', subject, re.IGNORECASE) and
        'NOT' not in subj_up
    )
    plain = re.sub(r'<[^>]+>', '\n', htmlbody)
    plain = html_mod.unescape(plain).replace('\xa0', ' ')
    lines = [l.strip() for l in plain.splitlines() if l.strip()]

    if is_pure_sync or 'ALL THE GOLDENGATE TABLES ARE IN SYNC' in plain.upper():
        return [{'schema_table': f"{stream}.ALL_TABLES",
                 'source_count': 1, 'target_count': 1, 'diff': 0,
                 'remark': 'SYNC', 'stream': stream, 'subject': subject}]

    try:
        for i in range(1, mail.Attachments.Count + 1):
            att  = mail.Attachments.Item(i)
            name = (att.FileName or '').lower()
            if name.endswith('.htm') or name.endswith('.html'):
                tmp = tempfile.mktemp(suffix='.html')
                try:
                    att.SaveAsFile(tmp)
                    with open(tmp, 'r', encoding='utf-8', errors='ignore') as f:
                        html_content = f.read()
                    os.remove(tmp)
                    rows = parse_format4_html(html_content, stream, subject)
                    if rows:
                        print(f"    \U0001f4ce Parsed {len(rows)} row(s) from HTML attachment: {att.FileName}")
                        return rows
                except Exception as e:
                    print(f"    \u26a0\ufe0f  Attachment read error: {e}")
    except Exception:
        pass

    if 'NOT SYNC' in subj_up or 'NOT-SYNC' in subj_up:
        rows = parse_format2(lines, stream, subject)
        return rows

    if any(TABLE_HEADER_RE.search(l) for l in lines):
        rows = parse_format3(lines, stream, subject)
        if rows: return rows

    return []


def parse_mail(mail):
    subject       = ''
    htmlbody      = ''
    received_time = ''       # Display string in IST
    received_dt   = None     # IST datetime object (for sorting if needed)
    entry_id      = ''
    try:
        subject  = mail.Subject  or ''
        htmlbody = mail.HTMLBody or ''
    except Exception:
        pass
    try:
        # mail.ReceivedTime is UTC-aware (pywintypes.datetime).
        # Convert to IST by adding 5:30, then strip tzinfo for display.
        rt_utc = mail.ReceivedTime
        rt_ist = rt_utc.replace(tzinfo=None) + IST_OFFSET
        received_dt   = rt_ist
        received_time = rt_ist.strftime('%d-%b-%Y %H:%M') + ' IST'
    except Exception:
        received_time = ''
    try:
        entry_id = mail.EntryID or ''
    except Exception:
        entry_id = ''

    rows = _parse_mail_inner(mail, subject, htmlbody)
    email_id = entry_id or f"{subject}__{received_time}"
    for r in rows:
        r['received_time'] = received_time   # e.g. "23-Jun-2026 13:33 IST"
        r['received_dt']   = received_dt
        r['email_id']      = email_id
    return rows


def parse_emails(mail_items):
    """
    Parse all emails. Show ALL emails including Format-3 even when
    a NOT-SYNC email exists for the same stream — they have different tables.
    """
    all_rows          = []
    not_sync_subjects = []

    for m in mail_items:
        try:
            parsed = parse_mail(m)
            for r in parsed:
                if r['remark'] == 'NOT-SYNC':
                    subj = r.get('subject', '')
                    if subj and subj not in not_sync_subjects:
                        not_sync_subjects.append(subj)
            all_rows.extend(parsed)
        except Exception:
            continue

    return all_rows, not_sync_subjects