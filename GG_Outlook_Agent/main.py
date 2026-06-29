import argparse
import os
from datetime import datetime, timedelta, timezone

import win32com.client as win32

from email_parser import parse_emails
from report_generator import generate_report
from send_email import send_report_via_outlook

IST_OFFSET = timedelta(hours=5, minutes=30)


def find_folder(ns, folder_path):
    parts = [p for p in folder_path.replace('/', '\\').split('\\') if p]
    try:
        cur = ns.Folders[parts[0]]
        for p in parts[1:]:
            cur = cur.Folders[p]
        return cur
    except Exception:
        pass
    try:
        root_folder = ns.GetDefaultFolder(6)
        cur = root_folder
        for p in parts:
            cur = cur.Folders[p]
        return cur
    except Exception:
        pass
    for f in ns.Folders:
        try:
            if ns.Folders[f.Name].Name == parts[-1]:
                return ns.Folders[f.Name]
        except Exception:
            continue
    return None


def get_mails_from_folder(folder, start_dt=None, end_dt=None, limit=200):
    """
    start_dt/end_dt are UTC naive datetimes (already converted from IST).
    Filters by mail.ReceivedTime which pywin32 returns as UTC-aware.
    """
    items = []
    try:
        messages = folder.Items
        messages = messages.Restrict("[MessageClass] = 'IPM.Note'")
        messages.Sort('[ReceivedTime]', True)
        total = messages.Count
        print(f"  \U0001f4ec Total emails in folder: {total} \u2014 reading up to {limit}")
        for i in range(1, min(limit, total) + 1):
            try:
                mail = messages[i]
                if start_dt or end_dt:
                    try:
                        rt = mail.ReceivedTime
                        if hasattr(rt, 'utcoffset') and rt.utcoffset() is not None:
                            rt_naive = rt.replace(tzinfo=None) - rt.utcoffset()
                        else:
                            rt_naive = rt.replace(tzinfo=None)
                        if start_dt and rt_naive < start_dt:
                            continue
                        if end_dt and rt_naive > end_dt:
                            continue
                    except Exception:
                        pass
                items.append(mail)
            except Exception:
                continue
        print(f"  \U0001f4ec Matched {len(items)} email(s) after date filter")
    except Exception as e:
        print(f"  \u26a0\ufe0f  Error reading folder: {e}")
    return items


def main():
    p = argparse.ArgumentParser(description='GG Outlook Agent')
    p.add_argument('--folder',     default='GG_Mails')
    p.add_argument('--start-date', default=None)
    p.add_argument('--end-date',   default=None)
    p.add_argument('--start-time', default='00:00')
    p.add_argument('--end-time',   default='23:59')
    p.add_argument('--limit',      type=int, default=200)
    p.add_argument('--send-email', action='store_true')
    p.add_argument('--recipient',  default=None)
    p.add_argument('--cc',         default=None)
    p.add_argument('--output',     default='.')
    args = p.parse_args()

    # ── Interactive terminal prompts (all times entered are IST) ─────────────
    # Default window: yesterday 00:00 IST -> today 23:59 IST (48hr safety net)
    now_ist     = datetime.now(timezone.utc) + IST_OFFSET
    today_ist   = now_ist.strftime('%d-%m-%Y')
    yesterday_ist = (now_ist - timedelta(days=1)).strftime('%d-%m-%Y')

    print("\n" + "=" * 62)
    print("  \U0001f916 GG Outlook Agent  \u2013  Enter Scan Parameters (IST)")
    print("  \U0001f4a1 Tip: just press Enter for a safe 2-day window")
    print("=" * 62)

    if not args.start_date:
        v = input(f"  \U0001f4c5 Start Date  (DD-MM-YYYY, IST)  [default: {yesterday_ist}] : ").strip()
        args.start_date = v if v else yesterday_ist

    if not args.end_date:
        v = input(f"  \U0001f4c5 End Date    (DD-MM-YYYY, IST)  [default: {today_ist}] : ").strip()
        args.end_date = v if v else today_ist

    v = input(f"  \U0001f550 Start Time  (HH:MM, IST)       [default: 00:00]      : ").strip()
    if v: args.start_time = v

    v = input(f"  \U0001f550 End Time    (HH:MM, IST)       [default: 23:59]      : ").strip()
    if v: args.end_time = v

    v = input(f"  \U0001f522 Max Emails  (number)            [default: {args.limit}]         : ").strip()
    if v.isdigit(): args.limit = int(v)

    if not args.recipient:
        v = input(f"  \U0001f4e7 Send To     (email)             [Enter to skip]       : ").strip()
        if v:
            args.recipient = v
            args.send_email = True

    if not args.cc:
        v = input(f"  \U0001f4e7 CC          (email)             [Enter to skip]       : ").strip()
        if v: args.cc = v

    print("=" * 62 + "\n")

    # ── Parse dates as IST, then convert to UTC for Outlook filtering ────────
    try:
        start_ist = datetime.strptime(f"{args.start_date} {args.start_time}", '%d-%m-%Y %H:%M')
    except ValueError as e:
        print(f"\u274c Invalid start date/time: {e}"); return
    try:
        end_ist = datetime.strptime(f"{args.end_date} {args.end_time}", '%d-%m-%Y %H:%M')
    except ValueError as e:
        print(f"\u274c Invalid end date/time: {e}"); return

    if end_ist < start_ist:
        print("\u274c End datetime cannot be before start datetime."); return

    # Convert IST -> UTC (subtract 5:30)
    start_utc = start_ist - IST_OFFSET
    end_utc   = end_ist   - IST_OFFSET

    # ── Summary ───────────────────────────────────────────────────────────────
    print(f"  \U0001f4c2 Folder        : {args.folder}")
    print(f"  \U0001f4c5 Start (IST)   : {start_ist.strftime('%d-%m-%Y  %H:%M')}  \u2192  UTC: {start_utc.strftime('%d-%m-%Y  %H:%M')}")
    print(f"  \U0001f4c5 End   (IST)   : {end_ist.strftime('%d-%m-%Y  %H:%M')}  \u2192  UTC: {end_utc.strftime('%d-%m-%Y  %H:%M')}")
    print(f"  \U0001f522 Max Emails    : {args.limit}")
    if args.recipient: print(f"  \U0001f4e7 To            : {args.recipient}")
    if args.cc:        print(f"  \U0001f4e7 CC            : {args.cc}")
    print()

    # ── Connect Outlook ───────────────────────────────────────────────────────
    try:
        ns = win32.Dispatch('Outlook.Application').GetNamespace('MAPI')
    except Exception as e:
        print(f"\u274c Could not connect to Outlook: {e}"); return

    folder = find_folder(ns, args.folder)
    if folder is None:
        print(f"\u274c Folder not found: '{args.folder}'"); return
    print(f"  \u2705 Connected to folder: {folder.Name}")

    # ── Fetch emails (filter using UTC times) ─────────────────────────────────
    mails = get_mails_from_folder(folder, start_dt=start_utc, end_dt=end_utc, limit=args.limit)
    if not mails:
        print("\n  \u26a0\ufe0f  No emails matched. Try a wider date range or increase Max Emails.\n")
        return

    # ── Parse & Report ────────────────────────────────────────────────────────
    rows, not_sync_subjects = parse_emails(mails)

    sync_streams     = list(dict.fromkeys(r.get('stream','') for r in rows if r.get('remark') == 'SYNC'     and r.get('stream')))
    not_sync_streams = list(dict.fromkeys(r.get('stream','') for r in rows if r.get('remark') == 'NOT-SYNC' and r.get('stream')))

    report = generate_report(
        rows,
        mail_subjects=not_sync_subjects,
        report_date=datetime.now(),
        start_dt=start_ist,
        end_dt=end_ist,
        emails_scanned=len(mails),
        folder=args.folder
    )

    os.makedirs(args.output, exist_ok=True)
    date_str = datetime.now().strftime('%d-%m-%Y')
    filename = os.path.join(args.output, f'GG_Daily_Summary_{date_str}.txt')
    with open(filename, 'w', encoding='utf-8') as f:
        f.write(report)

    print(f"\n  \u2705 Done!")
    print(f"  \U0001f4ca Emails scanned   : {len(mails)}")
    print(f"  \u2705 SYNC streams     : {len(sync_streams)}")
    print(f"  \U0001f534 NOT-SYNC streams : {len(not_sync_streams)}")
    print(f"  \U0001f4c1 Report saved     : {filename}")

    # ── Generate HTML report with coloured tables ────────────────────────────
    html_file   = None
    html_body   = None
    try:
        from report_generator import generate_html_report
        html_file, html_body = generate_html_report(
            rows,
            mail_subjects=not_sync_subjects,
            report_date=datetime.now(),
            start_dt=start_ist,
            end_dt=end_ist,
            emails_scanned=len(mails),
            folder=args.folder,
            output_path=args.output
        )
    except Exception as e:
        print(f"  \u26a0\ufe0f  HTML report error: {e}")

    # ── Send Email with HTML body ─────────────────────────────────────────────
    if args.send_email and args.recipient:
        subject = f"GG Daily Summary ({date_str})"

        attachments = []
        for f_path in [filename, html_file]:
            if f_path:
                abs_path = os.path.abspath(f_path)
                if os.path.exists(abs_path):
                    attachments.append(abs_path)
                    print(f"  \U0001f4ce Attaching: {abs_path}")

        try:
            import win32com.client as _win32
            outlook = _win32.Dispatch('Outlook.Application')
            mail    = outlook.CreateItem(0)
            mail.Subject = subject
            if html_body:
                mail.HTMLBody = html_body
            else:
                mail.Body = report
            mail.To = args.recipient
            if args.cc:
                mail.CC = args.cc
            for a in attachments:
                try:
                    mail.Attachments.Add(a)
                    print(f"  \u2705 Attached: {os.path.basename(a)}")
                except Exception as ae:
                    print(f"  \u26a0\ufe0f  Could not attach {a}: {ae}")
            mail.Send()
            print(f"  \U0001f4e7 HTML report emailed : {args.recipient}" + (f" | CC: {args.cc}" if args.cc else ""))
        except Exception as e:
            print(f"  \u274c Failed to send email: {e}")
    print()


if __name__ == '__main__':
    main()


    