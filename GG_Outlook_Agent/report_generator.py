from datetime import datetime
import re
import os


def generate_report(rows, mail_subjects=None, report_date=None,
                    start_dt=None, end_dt=None, emails_scanned=0, folder='GG_Mails'):
    """Plain text report for email body fallback."""
    if report_date is None:
        report_date = datetime.now()
    date_str = report_date.strftime('%d-%m-%Y')
    sync_streams     = list(dict.fromkeys(r.get('stream','') for r in rows if r.get('remark')=='SYNC'     and r.get('stream')))
    not_sync_streams = list(dict.fromkeys(r.get('stream','') for r in rows if r.get('remark')=='NOT-SYNC' and r.get('stream')))
    out = []
    out.append(f"GoldenGate (GG_Mails) - Daily AI Summary ({date_str})")
    out.append(f"Emails Scanned: {emails_scanned}  |  SYNC: {len(sync_streams)}  |  NOT-SYNC: {len(not_sync_streams)}")
    out.append("")
    if not_sync_streams:
        out.append("NOT-SYNC streams: " + ", ".join(not_sync_streams))
        out.append("")
    all_streams = list(dict.fromkeys(r.get('stream','') for r in rows if r.get('stream')))
    for i, stream in enumerate(all_streams, 1):
        stream_rows = [r for r in rows if r.get('stream')==stream and not r['schema_table'].endswith('.ALL_TABLES')]
        pure_sync   = [r for r in rows if r.get('stream')==stream and r['schema_table'].endswith('.ALL_TABLES')]
        status = "NOT-SYNC" if stream in not_sync_streams else "SYNC"
        out.append(f"{i}. {stream}  [{status}]")
        if pure_sync and not stream_rows:
            out.append("   ALL TABLES IN SYNC")
        else:
            for idx, r in enumerate(stream_rows, 1):
                diff = r.get('diff', r['source_count'] - r['target_count'])
                out.append(f"   {idx}. {r['schema_table']}  src:{r['source_count']:,}  tgt:{r['target_count']:,}  diff:{diff:,}")
        out.append("")
    return '\n'.join(out)


def generate_html_report(rows, mail_subjects=None, report_date=None,
                         start_dt=None, end_dt=None, emails_scanned=0,
                         folder='GG_Mails', output_path='.'):
    """Generate beautiful HTML report - shown directly in Outlook email body.

    KEY DESIGN: rows are grouped by `email_id` (one per actual email),
    NOT by `stream` name. Two different emails can share the same stream
    name (e.g. one NOT-SYNC email and one regular GG-COUNT email for the
    same CTS-PRD-TO-CDB-PRD pair) and they must NEVER be merged into one
    box - each email gets its own separate table with its own header.

    NOTE: start_dt / end_dt passed in here are IST datetimes (already
    converted from UTC by main.py). All times are labeled IST throughout.
    """
    if report_date is None:
        report_date = datetime.now()

    date_str     = report_date.strftime('%d-%m-%Y')
    generated_at = report_date.strftime('%d-%b-%Y %H:%M') + ' IST'
    date_range   = ''
    if start_dt and end_dt:
        date_range = (
            f"{start_dt.strftime('%d-%b-%Y %H:%M')} \u2192 "
            f"{end_dt.strftime('%d-%b-%Y %H:%M')} (IST)"
        )

    # ── Group rows by individual email (email_id), not by stream ─────────────
    email_ids_order = list(dict.fromkeys(r.get('email_id','') for r in rows if r.get('email_id')))

    email_meta = {}   # email_id -> {subject, stream, time, is_not_sync, rows}
    for eid in email_ids_order:
        e_rows = [r for r in rows if r.get('email_id') == eid]
        first  = e_rows[0]
        is_ns  = any(r.get('remark') == 'NOT-SYNC' for r in e_rows)
        email_meta[eid] = {
            'subject':     first.get('subject', ''),
            'stream':      first.get('stream', ''),
            'time':        first.get('received_time', ''),
            'is_not_sync': is_ns,
            'rows':        [r for r in e_rows if not r['schema_table'].endswith('.ALL_TABLES')],
            'pure_sync':   [r for r in e_rows if r['schema_table'].endswith('.ALL_TABLES')],
        }

    # ── Overall counts (stream-based, for summary cards) ─────────────────────
    sync_all         = [r for r in rows if r.get('remark') == 'SYNC']
    not_sync_rows    = [r for r in rows if r.get('remark') == 'NOT-SYNC']
    not_sync_streams = list(dict.fromkeys(r.get('stream','') for r in not_sync_rows if r.get('stream')))
    sync_streams     = list(dict.fromkeys(
        r.get('stream','') for r in sync_all
        if r.get('stream') and r.get('stream') not in not_sync_streams
    ))
    sync_count     = len(sync_streams)
    not_sync_count = len(not_sync_streams)

    def clean_subject(s):
        return re.sub(r'^(FW|RE|FWD)\s*:\s*', '', s, flags=re.IGNORECASE).strip()

    def time_badge(tm, color):
        if not tm:
            return ''
        return f'&nbsp;&nbsp;<span style="opacity:0.7;font-size:11px;color:{color};">(&#128337; {tm})</span>'

    # ── Build one HTML table block for a single email ─────────────────────────
    def build_email_table(eid, serial):
        meta   = email_meta[eid]
        subj   = clean_subject(meta['subject'])
        tm     = meta['time']
        is_ns  = meta['is_not_sync']
        e_rows = meta['rows']
        pure   = meta['pure_sync']

        hdr_bg  = '#fee2e2' if is_ns else '#dcfce7'
        hdr_txt = '#7f1d1d' if is_ns else '#14532d'
        badge   = '&#9888; NOT-SYNC' if is_ns else '&#10003; SYNC'
        icon    = '&#128680;' if is_ns else '&#9989;'
        bdg_bg  = '#fca5a5' if is_ns else '#86efac'

        title_bar = (
            f'<div style="background:{hdr_bg};padding:12px 16px;display:flex;'
            f'align-items:center;justify-content:space-between;">'
            f'<span style="font-weight:700;font-size:13px;color:{hdr_txt};">'
            f'{icon} {serial}. {subj}{time_badge(tm, hdr_txt)}</span>'
            f'<span style="background:{bdg_bg};color:{hdr_txt};padding:3px 10px;'
            f'border-radius:12px;font-size:12px;font-weight:700;">{badge}</span>'
            f'</div>'
        )

        if pure and not e_rows:
            inner = (
                '<table style="width:100%;border-collapse:collapse;">'
                '<tr><td colspan="6" style="padding:16px;text-align:center;'
                'color:#14532d;background:#f0fdf4;font-weight:600;font-size:14px;">'
                '&#10003; ALL THE GOLDENGATE TABLES ARE IN SYNC</td></tr></table>'
            )
        else:
            hdr_row = (
                f'<tr style="background:{hdr_bg};">'
                f'<th style="padding:10px 12px;color:{hdr_txt};font-size:12px;text-align:center;">S.NO</th>'
                f'<th style="padding:10px 12px;color:{hdr_txt};font-size:12px;text-align:left;">TABLE NAME</th>'
                f'<th style="padding:10px 12px;color:{hdr_txt};font-size:12px;text-align:right;">SOURCE COUNT</th>'
                f'<th style="padding:10px 12px;color:{hdr_txt};font-size:12px;text-align:right;">TARGET COUNT</th>'
                f'<th style="padding:10px 12px;color:{hdr_txt};font-size:12px;text-align:right;">DIFFERENCE</th>'
                f'<th style="padding:10px 12px;color:{hdr_txt};font-size:12px;text-align:left;">REMARK</th>'
                f'</tr>'
            )
            body = ''
            for i2, r in enumerate(e_rows):
                diff = r.get('diff', r['source_count'] - r['target_count'])
                rem  = r.get('remark', 'SYNC')
                dcol = '#b91c1c' if rem == 'NOT-SYNC' else '#15803d'
                dfw  = 'bold'    if rem == 'NOT-SYNC' else 'normal'
                rcol = '#b91c1c' if rem == 'NOT-SYNC' else '#15803d'
                rbg  = ('#fef2f2' if rem == 'NOT-SYNC' and i2 % 2 == 0 else
                        '#fff7f7' if rem == 'NOT-SYNC' else
                        '#f9fafb' if i2 % 2 == 0 else '#ffffff')
                body += (
                    f'<tr style="background:{rbg};">'
                    f'<td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;text-align:center;">{i2+1}</td>'
                    f'<td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;font-family:monospace;font-size:13px;">{r["schema_table"]}</td>'
                    f'<td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;text-align:right;">{r["source_count"]:,}</td>'
                    f'<td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;text-align:right;">{r["target_count"]:,}</td>'
                    f'<td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;text-align:right;color:{dcol};font-weight:{dfw};">{diff:,}</td>'
                    f'<td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;color:{rcol};font-weight:600;">{rem}</td>'
                    f'</tr>'
                )
            inner = (
                f'<table style="width:100%;border-collapse:collapse;font-size:13px;'
                f'font-family:Arial,sans-serif;">{hdr_row}{body}</table>'
            )

        return (
            f'<div style="margin-bottom:20px;border-radius:8px;overflow:hidden;'
            f'box-shadow:0 1px 4px rgba(0,0,0,0.08);border:1px solid #e5e7eb;">'
            f'{title_bar}{inner}</div>'
        )

    def section_hdr(roman, title, color, bg):
        return (
            f'<div style="background:{bg};border-left:5px solid {color};'
            f'padding:12px 18px;margin:28px 0 14px;border-radius:6px;">'
            f'<span style="font-size:16px;font-weight:700;color:{color};">{roman} {title}</span>'
            f'</div>'
        )

    def email_subject_list(eids, color, border_color):
        html = (
            f'<div style="background:#fff;border:1px solid {border_color};'
            f'border-radius:8px;padding:14px 18px;margin-bottom:16px;">'
        )
        for i, eid in enumerate(eids, 1):
            meta = email_meta[eid]
            subj = clean_subject(meta['subject'])
            html += (
                f'<div style="padding:4px 0;color:{color};font-size:13px;'
                f'font-family:Arial,sans-serif;"><b>{i}.</b>&nbsp;&nbsp;{subj}'
                f'{time_badge(meta["time"], color)}</div>'
            )
        html += '</div>'
        return html

    # ── Categorise EACH EMAIL (not stream) into 3 groups ──────────────────────
    not_sync_emails = sorted(
        [eid for eid in email_ids_order if email_meta[eid]['is_not_sync']],
        key=lambda eid: 0 if 'NOT SYNC' in email_meta[eid]['subject'].upper() else 1
    )
    gg_sync_emails = [eid for eid in email_ids_order
                      if not email_meta[eid]['is_not_sync']
                      and 'DMS' not in email_meta[eid]['subject'].upper()]
    dms_emails     = [eid for eid in email_ids_order
                      if not email_meta[eid]['is_not_sync']
                      and 'DMS' in email_meta[eid]['subject'].upper()]

    stream_sections = ''

    if not_sync_emails:
        stream_sections += section_hdr('I)', 'NOT-SYNC Streams', '#b91c1c', '#fff1f2')
        stream_sections += email_subject_list(not_sync_emails, '#7f1d1d', '#fecaca')
        for i, eid in enumerate(not_sync_emails, 1):
            stream_sections += build_email_table(eid, i)

    if gg_sync_emails:
        stream_sections += section_hdr('II)', 'GG-COUNT Streams (SYNC)', '#15803d', '#f0fdf4')
        stream_sections += email_subject_list(gg_sync_emails, '#14532d', '#86efac')
        for i, eid in enumerate(gg_sync_emails, 1):
            stream_sections += build_email_table(eid, i)

    if dms_emails:
        stream_sections += section_hdr('III)', 'DMS Streams', '#1d4ed8', '#eff6ff')
        stream_sections += email_subject_list(dms_emails, '#1d4ed8', '#93c5fd')
        for i, eid in enumerate(dms_emails, 1):
            stream_sections += build_email_table(eid, i)

    # ── Top summary lists (NOT-SYNC Action Required / SYNC Healthy) ──────────
    _subj_map = {}
    _time_map = {}
    for r in rows:
        _st = r.get('stream', '')
        _sj = r.get('subject', '')
        _tm = r.get('received_time', '')
        if _st and _sj and _st not in _subj_map:
            _subj_map[_st] = _sj
        if _st and _tm and _st not in _time_map:
            _time_map[_st] = _tm

    if not_sync_streams:
        _items = []
        for i, s in enumerate(not_sync_streams, 1):
            subj = clean_subject(_subj_map.get(s, f'NOT SYNC:{s}-GG-COUNT-Check-Status'))
            tm   = _time_map.get(s, '')
            _items.append(
                f'<div style="padding:5px 0;color:#7f1d1d;font-size:13px;'
                f'font-family:Arial,sans-serif;"><b>{i}.</b>&nbsp;&nbsp;{subj}'
                f'{time_badge(tm, "#7f1d1d")}</div>'
            )
        not_sync_list = ''.join(_items)
    else:
        not_sync_list = '<span style="color:#15803d;">None</span>'

    if sync_streams:
        _items = []
        for i, s in enumerate(sync_streams, 1):
            subj = clean_subject(_subj_map.get(s, f'SYNC:{s}-GG-COUNT-Check-Status'))
            tm   = _time_map.get(s, '')
            _items.append(
                f'<div style="padding:5px 0;color:#14532d;font-size:13px;'
                f'font-family:Arial,sans-serif;"><b>{i}.</b>&nbsp;&nbsp;{subj}'
                f'{time_badge(tm, "#14532d")}</div>'
            )
        sync_list = ''.join(_items)
    else:
        sync_list = '<span style="color:#6b7280;">None</span>'

    # ── Final HTML ─────────────────────────────────────────────────────────
    html = f'''<!DOCTYPE html>
<html>
<head><meta charset="UTF-8">
<style>
  body{{font-family:Arial,sans-serif;background:#f3f4f6;margin:0;padding:0;}}
  .wrap{{max-width:960px;margin:0 auto;padding:20px;}}
  .card{{background:#fff;border-radius:10px;padding:20px;margin-bottom:20px;
         box-shadow:0 1px 4px rgba(0,0,0,0.08);border:1px solid #e5e7eb;}}
</style>
</head>
<body>
<div class="wrap">

  <!-- Header -->
  <div style="background:#1e3a5f;border-radius:10px;padding:24px 28px;
       margin-bottom:20px;color:#fff;">
    <div style="font-size:22px;font-weight:700;margin-bottom:6px;">
      &#128202; GoldenGate (GG_Mails) &ndash; Daily AI Summary
    </div>
    <div style="font-size:13px;opacity:0.85;">
      Report Date: {date_str} &nbsp;|&nbsp; Generated: {generated_at}
      {f"&nbsp;|&nbsp; Scan Period: {date_range}" if date_range else ""}
    </div>
  </div>

  <!-- Summary Cards -->
  <div style="display:flex;gap:16px;margin-bottom:20px;flex-wrap:wrap;">
    <div style="flex:1;min-width:160px;background:#fff;border-radius:10px;
         padding:20px;text-align:center;border:2px solid #e5e7eb;
         box-shadow:0 1px 4px rgba(0,0,0,0.06);">
      <div style="font-size:36px;font-weight:800;color:#1e3a5f;">{emails_scanned}</div>
      <div style="font-size:12px;font-weight:700;color:#6b7280;letter-spacing:1px;margin-top:4px;">TOTAL EMAILS</div>
    </div>
    <div style="flex:1;min-width:160px;background:#fff;border-radius:10px;
         padding:20px;text-align:center;border:2px solid #86efac;
         box-shadow:0 1px 4px rgba(0,0,0,0.06);">
      <div style="font-size:36px;font-weight:800;color:#15803d;">{sync_count}</div>
      <div style="font-size:12px;font-weight:700;color:#15803d;letter-spacing:1px;margin-top:4px;">SYNC &#10003;</div>
    </div>
    <div style="flex:1;min-width:160px;background:#fff;border-radius:10px;
         padding:20px;text-align:center;
         border:2px solid {"#fca5a5" if not_sync_count>0 else "#e5e7eb"};
         box-shadow:0 1px 4px rgba(0,0,0,0.06);">
      <div style="font-size:36px;font-weight:800;color:{"#b91c1c" if not_sync_count>0 else "#6b7280"};">{not_sync_count}</div>
      <div style="font-size:12px;font-weight:700;color:{"#b91c1c" if not_sync_count>0 else "#6b7280"};letter-spacing:1px;margin-top:4px;">NOT-SYNC {"&#9888;" if not_sync_count>0 else ""}</div>
    </div>
  </div>

  <!-- NOT-SYNC Alert -->
  {"" if not not_sync_count else f'''
  <div class="card" style="border-left:4px solid #b91c1c;background:#fff7f7;">
    <div style="font-size:15px;font-weight:700;color:#7f1d1d;margin-bottom:10px;">
      &#128680; NOT-SYNC Streams &ndash; Action Required
    </div>
    <div>{not_sync_list}</div>
  </div>'''}

  <!-- SYNC Streams -->
  <div class="card" style="border-left:4px solid #15803d;background:#f0fdf4;">
    <div style="font-size:15px;font-weight:700;color:#14532d;margin-bottom:10px;">
      &#9989; SYNC &ndash; Healthy Replication
    </div>
    <div>{sync_list}</div>
  </div>

  <!-- Detailed per-email tables -->
  <div style="font-size:17px;font-weight:700;color:#1e3a5f;
       margin:24px 0 16px;border-bottom:2px solid #1e3a5f;padding-bottom:8px;">
    &#128203; Detailed Report Per Email
  </div>

  {stream_sections}

  <!-- Footer -->
  <div style="text-align:center;font-size:11px;color:#9ca3af;margin-top:24px;">
    GoldenGate Daily AI Summary &bull; Folder: {folder} &bull; All times shown in IST &bull; Generated: {generated_at}
  </div>

</div>
</body>
</html>'''

    os.makedirs(output_path, exist_ok=True)
    date_str2  = report_date.strftime('%d-%m-%Y')
    html_file  = os.path.join(output_path, f'GG_Daily_Summary_{date_str2}.html')
    with open(html_file, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"  \u2705 HTML report saved \u2192 {html_file}")
    return html_file, html