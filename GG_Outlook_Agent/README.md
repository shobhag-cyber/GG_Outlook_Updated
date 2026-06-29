# GG Outlook Agent - GoldenGate (GG_Mails) Daily AI Summary

This Python agent reads emails from an Outlook folder named `GG_Mails`, parses GoldenGate table sync information, generates a daily summary report in the format you requested, saves it to the workspace, and emails the report back via Outlook.

## Quick start

1. Create and activate a Python 3.8+ virtual environment.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

2. Run the agent (reads `GG_Mails` folder by default):

```powershell
python main.py --folder "GG_Mails" --send-email --recipient "you@domain.com"
```

3. To limit the number of emails parsed, use `--limit`:

```powershell
python main.py --folder "GG_Mails" --send-email --limit 200
```

4. To schedule daily runs, use Windows Task Scheduler to invoke the same command at your chosen time.

## Notes
- This uses COM via `pywin32` to access Outlook on Windows.
- The parser uses heuristics; you may need to adapt `email_parser.py` if your emails have a different structure.
- Use `--recipient` to set the report recipient, or omit it to send from the default Outlook account without explicit recipients.
