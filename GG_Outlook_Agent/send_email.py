import win32com.client as win32


def send_report_via_outlook(subject, body, to=None, cc=None, attachments=None):
    outlook = win32.Dispatch('Outlook.Application')
    mail = outlook.CreateItem(0)
    mail.Subject = subject
    mail.Body = body
    if to:
        mail.To = to
    if cc:
        mail.CC = cc
    if attachments:
        for a in attachments:
            try:
                mail.Attachments.Add(a)
            except Exception as e:
                print(f"  ⚠️  Could not attach {a}: {e}")
    mail.Send()