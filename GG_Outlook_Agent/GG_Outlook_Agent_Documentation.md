# GG_Outlook_Agent Documentation

## 1. Purpose

`GG_Outlook_Agent` is a Windows-based Python automation agent that:

- Reads Outlook emails from a folder named `GG_Mails`
- Parses GoldenGate replication sync summary details
- Generates a daily text report
- Saves the report locally
- Optionally sends the report by Outlook email

This document explains how the agent was created and how it works.

---

## 2. Prerequisites

Before using the agent, you need:

- Windows OS
- Microsoft Outlook installed and configured
- Python 3.8 or newer
- The `pywin32` library installed

If you want to run the agent from a clean environment, use a virtual environment:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

---

## 3. Files Included

The agent is built from these main files:

- `main.py` — orchestrates the overall workflow
- `email_parser.py` — parses Outlook email content
- `report_generator.py` — builds the daily summary report text
- `send_email.py` — sends the report via Outlook
- `requirements.txt` — Python package dependencies
- `README.md` — quick start instructions

---

## 4. Setup Steps

### Step 1: Create a virtual environment

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

### Step 2: Install dependencies

```powershell
pip install -r requirements.txt
```

### Step 3: Verify Outlook access

The agent uses COM automation through `pywin32` to access Outlook.
Make sure Outlook is installed and configured with an account that can access the `GG_Mails` folder.

### Step 4: Run the agent

Use the command below from the project folder:

```powershell
python main.py --folder "GG_Mails" --send-email --recipient "you@domain.com" --output ".\output"
```

If you omit `--recipient`, the script prompts you for an email address.

---

## 5. How the Agent Works

### 5.1 `main.py`

This is the entry point. It performs these tasks:

1. Read command-line options
2. Prompt for missing values if necessary
3. Connect to Outlook using COM
4. Find the configured Outlook folder
5. Read emails from the selected folder
6. Parse email contents with `email_parser.py`
7. Generate a report with `report_generator.py`
8. Save the report to disk
9. Optionally send the report via Outlook using `send_email.py`

Key functions in `main.py`:

- `find_folder(ns, folder_path)` — locates the Outlook folder by name or path
- `get_mails_from_folder(folder, start_dt, end_dt, limit)` — filters and collects email items
- `main()` — executes the workflow

### 5.2 `email_parser.py`

This file extracts data from each Outlook email and handles multiple email formats.
The parser supports:

- pure `SYNC` subject emails
- `NOT-SYNC` source/target count lines
- `Count of TABLE_NAME` summary blocks
- HTML attachment tables

The parser outputs rows with these fields:

- `schema_table`
- `source_count`
- `target_count`
- `diff`
- `remark` (`SYNC` or `NOT-SYNC`)
- `stream`
- `subject`

Important functions:

- `extract_stream(subject)` — extracts the GoldenGate stream name from the email subject
- `parse_format2(lines, stream, subject)` — parses line-based source/target counts
- `parse_format3(lines, stream, subject)` — parses block-based count summaries
- `parse_format4_html(html_content, stream, subject)` — parses HTML table attachments
- `parse_mail(mail)` — chooses the correct parsing strategy for each email

### 5.3 `report_generator.py`

This file builds the final daily summary report text.

It groups parsed rows into:

- `SYNC` streams
- `NOT-SYNC` streams

The report includes:

- metadata header
- overall status
- sync summary
- detailed per-email breakdown
- critical NOT-SYNC sections

The output is plain text and can be saved as `.txt`.

### 5.4 `send_email.py`

This file sends the generated report through Outlook:

- Creates a new Outlook mail item
- Sets subject, body, To, CC
- Attaches the report file
- Sends the email

The function used is `send_report_via_outlook(...)`.

---

## 6. Running the Agent

### Example command

```powershell
python main.py --folder "GG_Mails" --send-email --recipient "gollapalli.shobha@incedoinc.com" --output ".\output"
```

### Optional arguments

- `--folder` — Outlook folder name or path (default: `GG_Mails`)
- `--start-date` — start date in `DD-MM-YYYY` format
- `--end-date` — end date in `DD-MM-YYYY` format
- `--start-time` — start time `HH:MM` (default `00:00`)
- `--end-time` — end time `HH:MM` (default `23:59`)
- `--limit` — maximum number of emails to scan
- `--send-email` — send the report after generation
- `--recipient` — recipient email address
- `--cc` — CC email address
- `--output` — local output folder for the report

### Interactive mode

If command-line values are missing, `main.py` prompts the user for:

- start date
- end date
- start time
- end time
- maximum emails
- recipient address
- CC address

---

## 7. Output

Reports are saved under the specified `--output` folder.

The default report filename is:

```
GG_Daily_Summary_<dd-mm-yyyy>.txt
```

Example:

```
output\GG_Daily_Summary_11-06-2026.txt
```

---

## 8. Customization

### If your email format changes

Update `email_parser.py` to recognize the new structure.

### If your Outlook folder path changes

Change the `--folder` argument or modify `find_folder()` in `main.py`.

### If you want a different report layout

Edit `report_generator.py` to change the text sections and formatting.

### If you want scheduled daily execution

Use Windows Task Scheduler to run the same command daily.

---

## 9. Notes and Tips

- The parser is heuristic-based and may need adjustment for new email styles.
- The agent relies on Outlook COM automation, so it works only on Windows with Outlook installed.
- Test with a smaller `--limit` first before scanning large inbox folders.
- Keep the report folder path available and writable.

---

## 10. Summary

This agent was created by:

1. Designing a workflow to read Outlook emails, parse GG status, and summarize results.
2. Using `pywin32` to connect to Outlook and access the `GG_Mails` folder.
3. Building flexible email parsing logic in `email_parser.py`.
4. Formatting output in `report_generator.py`.
5. Saving the summary and optionally sending it through Outlook in `main.py` and `send_email.py`.

You can open this document in any text editor or convert it into Word if needed.