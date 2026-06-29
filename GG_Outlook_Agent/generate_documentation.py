"""
Generate comprehensive GG_Outlook_Agent documentation in Word (.docx) and PDF formats.
"""

import os
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("⚠️  python-docx not found. Install with: pip install python-docx")


def create_word_document():
    """Create a comprehensive Word document."""
    if not DOCX_AVAILABLE:
        print("❌ Cannot create Word document without python-docx")
        return
    
    doc = Document()
    
    # Title Page
    title = doc.add_paragraph()
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    title_run = title.add_run("GG_Outlook_Agent")
    title_run.font.size = Pt(36)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(0, 51, 102)
    
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    subtitle_run = subtitle.add_run("Complete Architecture & Creation Guide")
    subtitle_run.font.size = Pt(18)
    subtitle_run.font.color.rgb = RGBColor(70, 70, 70)
    
    doc.add_paragraph()
    
    date_para = doc.add_paragraph()
    date_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    date_para.add_run(f"Generated: {datetime.now().strftime('%B %d, %Y')}").font.size = Pt(11)
    
    # Page break
    doc.add_page_break()
    
    # Table of Contents
    toc = doc.add_heading("Table of Contents", level=1)
    toc.style = 'Heading 1'
    
    toc_items = [
        "1. Executive Summary",
        "2. Project Overview",
        "3. Workspace Structure",
        "4. Technology Stack & Dependencies",
        "5. Step-by-Step Creation Process",
        "6. File Architecture",
        "7. Setup & Installation",
        "8. Usage Guide",
        "9. Output Examples",
        "10. Customization & Extension",
        "11. Troubleshooting",
        "12. Appendix"
    ]
    
    for item in toc_items:
        doc.add_paragraph(item, style='List Bullet')
    
    doc.add_page_break()
    
    # 1. Executive Summary
    doc.add_heading("1. Executive Summary", level=1)
    
    doc.add_paragraph(
        "GG_Outlook_Agent is a Windows-based Python automation agent designed to streamline "
        "GoldenGate replication monitoring and reporting. It automatically reads Outlook emails, "
        "parses GoldenGate synchronization data, generates daily summary reports, and sends them "
        "via email without manual intervention."
    )
    
    doc.add_heading("Key Features:", level=2)
    features = [
        "Automated Outlook email reading from custom folders",
        "Intelligent parsing of multiple email formats",
        "Daily summary report generation",
        "Automated email distribution",
        "Flexible date/time filtering",
        "Windows Task Scheduler integration ready",
        "Extensible architecture for custom parsing rules"
    ]
    for feature in features:
        doc.add_paragraph(feature, style='List Bullet')
    
    doc.add_page_break()
    
    # 2. Project Overview
    doc.add_heading("2. Project Overview", level=1)
    
    doc.add_heading("Purpose", level=2)
    doc.add_paragraph(
        "This agent automates the collection and summarization of GoldenGate replication status "
        "from Outlook emails, eliminating manual report creation and enabling stakeholders to stay "
        "informed of replication health through daily automated summaries."
    )
    
    doc.add_heading("Problem Solved", level=2)
    doc.add_paragraph(
        "Manual collection and consolidation of GoldenGate replication statuses from multiple emails "
        "is time-consuming and error-prone. This agent automates the entire process."
    )
    
    doc.add_heading("Target Users", level=2)
    users = [
        "Database Administrators (DBAs)",
        "Replication Engineers",
        "Operations Teams",
        "Management & Leadership"
    ]
    for user in users:
        doc.add_paragraph(user, style='List Bullet')
    
    doc.add_page_break()
    
    # 3. Workspace Structure
    doc.add_heading("3. Workspace Structure", level=1)
    
    workspace_text = """
Agent-GG-Mails (Workspace Root)
├── GG_Outlook_Agent/
│   ├── main.py
│   ├── email_parser.py
│   ├── report_generator.py
│   ├── send_email.py
│   ├── requirements.txt
│   ├── README.md
│   ├── GG_Outlook_Agent_Documentation.md
│   ├── generate_documentation.py
│   ├── .venv/ (Virtual Environment)
│   └── output/
│       ├── GG_Daily_Summary_09-06-2026.txt
│       ├── GG_Daily_Summary_10-06-2026.txt
│       ├── GG_Daily_Summary_11-06-2026.txt
│       └── GG_Daily_Summary_12-06-2026.txt
└── Agent-GG-Mails/ (Workspace folder)
    """
    
    code_para = doc.add_paragraph()
    code_para.paragraph_format.left_indent = Inches(0.25)
    code_run = code_para.add_run(workspace_text)
    code_run.font.name = 'Courier New'
    code_run.font.size = Pt(9)
    
    doc.add_page_break()
    
    # 4. Technology Stack & Dependencies
    doc.add_heading("4. Technology Stack & Dependencies", level=1)
    
    doc.add_heading("Core Technologies", level=2)
    
    tech_table = doc.add_table(rows=6, cols=2)
    tech_table.style = 'Light Grid Accent 1'
    
    headers = tech_table.rows[0].cells
    headers[0].text = "Technology"
    headers[1].text = "Purpose"
    
    technologies = [
        ("Python 3.8+", "Programming language"),
        ("pywin32", "Windows COM access to Outlook"),
        ("Outlook (COM)", "Email source & distribution"),
        ("Windows", "Operating System")
    ]
    
    for i, (tech, purpose) in enumerate(technologies, start=1):
        row = tech_table.rows[i].cells
        row[0].text = tech
        row[1].text = purpose
    
    doc.add_heading("Python Dependencies", level=2)
    
    deps_table = doc.add_table(rows=2, cols=3)
    deps_table.style = 'Light Grid Accent 1'
    
    deps_headers = deps_table.rows[0].cells
    deps_headers[0].text = "Package"
    deps_headers[1].text = "Version"
    deps_headers[2].text = "Purpose"
    
    deps_row = deps_table.rows[1].cells
    deps_row[0].text = "pywin32"
    deps_row[1].text = ">=305"
    deps_row[2].text = "Windows COM interface for Outlook"
    
    doc.add_paragraph(
        "Optional: APScheduler (for local scheduling without Task Scheduler)"
    )
    
    doc.add_page_break()
    
    # 5. Step-by-Step Creation Process
    doc.add_heading("5. Step-by-Step Creation Process", level=1)
    
    doc.add_heading("Phase 1: Environment Setup", level=2)
    
    steps_1 = [
        ("Create Virtual Environment", "python -m venv .venv"),
        ("Activate Virtual Environment", ".venv\\Scripts\\Activate.ps1"),
        ("Install Dependencies", "pip install pywin32"),
        ("Download Outlook COM Type Library", "pywin32_postinstall.py -install")
    ]
    
    for step_num, (desc, cmd) in enumerate(steps_1, 1):
        p = doc.add_paragraph(f"Step {step_num}: {desc}", style='List Number')
        cmd_para = doc.add_paragraph(cmd)
        cmd_para.paragraph_format.left_indent = Inches(0.5)
        cmd_run = cmd_para.runs[0]
        cmd_run.font.name = 'Courier New'
        cmd_run.font.color.rgb = RGBColor(0, 100, 0)
    
    doc.add_heading("Phase 2: Core Module Development", level=2)
    
    modules = [
        {
            "name": "email_parser.py",
            "description": "Email content extraction and parsing",
            "functions": [
                "extract_stream() - Extract stream names from subjects",
                "parse_mail() - Route to correct format parser",
                "parse_format2() - Parse source/target count lines",
                "parse_format3() - Parse COUNT OF TABLE blocks",
                "parse_format4_html() - Parse HTML table attachments"
            ]
        },
        {
            "name": "report_generator.py",
            "description": "Report text generation",
            "functions": [
                "generate_report() - Main report generation function",
                "Separates SYNC and NOT-SYNC rows",
                "Formats metadata, summary, and detailed sections"
            ]
        },
        {
            "name": "send_email.py",
            "description": "Email sending functionality",
            "functions": [
                "send_report_via_outlook() - Send via Outlook COM"
            ]
        },
        {
            "name": "main.py",
            "description": "Orchestration and workflow",
            "functions": [
                "find_folder() - Locate Outlook folder",
                "get_mails_from_folder() - Fetch filtered emails",
                "main() - Execute complete workflow"
            ]
        }
    ]
    
    for mod in modules:
        doc.add_heading(mod["name"], level=3)
        doc.add_paragraph(mod["description"])
        for func in mod["functions"]:
            doc.add_paragraph(func, style='List Bullet')
    
    doc.add_page_break()
    
    # 6. File Architecture
    doc.add_heading("6. File Architecture", level=1)
    
    files_desc = [
        {
            "file": "main.py",
            "lines": "~250",
            "description": "Entry point. Handles Outlook connection, folder navigation, workflow orchestration.",
            "key_functions": "find_folder(), get_mails_from_folder(), main()"
        },
        {
            "file": "email_parser.py",
            "lines": "~350",
            "description": "Parses multiple GoldenGate email formats. Handles source/target counts, HTML tables, text blocks.",
            "key_functions": "parse_mail(), parse_format2(), parse_format3(), parse_format4_html()"
        },
        {
            "file": "report_generator.py",
            "lines": "~150",
            "description": "Generates formatted daily summary report from parsed email data.",
            "key_functions": "generate_report()"
        },
        {
            "file": "send_email.py",
            "lines": "~20",
            "description": "Sends generated report via Outlook with attachments.",
            "key_functions": "send_report_via_outlook()"
        },
        {
            "file": "requirements.txt",
            "lines": "5",
            "description": "Python package dependencies.",
            "key_functions": "N/A"
        }
    ]
    
    for file_info in files_desc:
        doc.add_heading(file_info["file"], level=2)
        doc.add_paragraph(f"Lines of Code: {file_info['lines']}")
        doc.add_paragraph(f"Description: {file_info['description']}")
        doc.add_paragraph(f"Key Functions: {file_info['key_functions']}")
        doc.add_paragraph()
    
    doc.add_page_break()
    
    # 7. Setup & Installation
    doc.add_heading("7. Setup & Installation", level=1)
    
    doc.add_heading("Prerequisites", level=2)
    prereqs = [
        "Windows OS (10 or later)",
        "Microsoft Outlook installed and configured",
        "Python 3.8 or later",
        "Administrator access for Windows COM"
    ]
    for prereq in prereqs:
        doc.add_paragraph(prereq, style='List Bullet')
    
    doc.add_heading("Installation Steps", level=2)
    
    inst_steps = [
        "Navigate to GG_Outlook_Agent folder",
        "Create virtual environment: python -m venv .venv",
        "Activate: .venv\\Scripts\\Activate.ps1",
        "Install dependencies: pip install -r requirements.txt",
        "Run post-install: python Scripts/pywin32_postinstall.py -install",
        "Verify Outlook folder exists: Check for GG_Mails folder in Outlook"
    ]
    
    for step_num, step in enumerate(inst_steps, 1):
        doc.add_paragraph(f"{step_num}. {step}", style='List Number')
    
    doc.add_page_break()
    
    # 8. Usage Guide
    doc.add_heading("8. Usage Guide", level=1)
    
    doc.add_heading("Basic Execution", level=2)
    
    basic_cmd = "python main.py --folder \"GG_Mails\" --send-email --recipient \"user@domain.com\" --output \".\\output\""
    basic_para = doc.add_paragraph()
    basic_run = basic_para.add_run(basic_cmd)
    basic_run.font.name = 'Courier New'
    basic_run.font.color.rgb = RGBColor(0, 100, 0)
    
    doc.add_heading("Command-Line Arguments", level=2)
    
    args_table = doc.add_table(rows=11, cols=3)
    args_table.style = 'Light Grid Accent 1'
    
    args_header = args_table.rows[0].cells
    args_header[0].text = "Argument"
    args_header[1].text = "Default"
    args_header[2].text = "Description"
    
    args = [
        ("--folder", "GG_Mails", "Outlook folder to scan"),
        ("--start-date", "Today (UTC)", "Start date (DD-MM-YYYY)"),
        ("--end-date", "Today (UTC)", "End date (DD-MM-YYYY)"),
        ("--start-time", "00:00", "Start time (HH:MM)"),
        ("--end-time", "23:59", "End time (HH:MM)"),
        ("--limit", "200", "Max emails to scan"),
        ("--send-email", "False", "Send report via Outlook"),
        ("--recipient", "None", "Email recipient"),
        ("--cc", "None", "CC recipient"),
        ("--output", ".", "Output folder for report")
    ]
    
    for i, (arg, default, desc) in enumerate(args, 1):
        row = args_table.rows[i].cells
        row[0].text = arg
        row[1].text = default
        row[2].text = desc
    
    doc.add_heading("Interactive Mode", level=2)
    doc.add_paragraph(
        "If command-line arguments are omitted, the script prompts for values interactively. "
        "This is useful for one-time runs or testing."
    )
    
    doc.add_page_break()
    
    # 9. Output Examples
    doc.add_heading("9. Output Examples", level=1)
    
    doc.add_heading("Report Filename Format", level=2)
    doc.add_paragraph("GG_Daily_Summary_DD-MM-YYYY.txt")
    doc.add_paragraph("Example: GG_Daily_Summary_12-06-2026.txt")
    
    doc.add_heading("Report Structure", level=2)
    
    report_sections = [
        "Meta Header (date range, emails scanned, generated at)",
        "Overall Status (total sync vs not-sync count)",
        "Action Required (summary of issues)",
        "Detailed Per-Email Breakdown (table format)",
        "NOT-SYNC Critical Details (if any)"
    ]
    
    for section in report_sections:
        doc.add_paragraph(section, style='List Bullet')
    
    doc.add_heading("Sample Report Header", level=2)
    
    sample = """
=================================================================
  📊 GoldenGate Replication – Daily AI Summary Report
=================================================================
  Date Range    : 2026-06-12 00:00 → 2026-06-12 23:59 (UTC)
  Emails Scanned: 15
  Folder        : GG_Mails
  Generated At  : 2026-06-12 14:30
=================================================================
"""
    
    sample_para = doc.add_paragraph()
    sample_run = sample_para.add_run(sample)
    sample_run.font.name = 'Courier New'
    sample_run.font.size = Pt(9)
    
    doc.add_page_break()
    
    # 10. Customization & Extension
    doc.add_heading("10. Customization & Extension", level=1)
    
    customizations = [
        {
            "title": "Change Email Format Parsing",
            "description": "If your GoldenGate emails have a different structure, modify email_parser.py",
            "location": "email_parser.py - parse_mail() function"
        },
        {
            "title": "Modify Report Layout",
            "description": "Customize report sections and formatting",
            "location": "report_generator.py - generate_report() function"
        },
        {
            "title": "Add Folder Filtering",
            "description": "Support multiple Outlook folders or subfolders",
            "location": "main.py - find_folder() function"
        },
        {
            "title": "Schedule Daily Runs",
            "description": "Use Windows Task Scheduler to run automatically",
            "location": "N/A - External configuration"
        },
        {
            "title": "Add Database Logging",
            "description": "Log results to a database instead of just emailing",
            "location": "Add new module or extend main.py"
        }
    ]
    
    for custom in customizations:
        doc.add_heading(custom["title"], level=2)
        doc.add_paragraph(custom["description"])
        doc.add_paragraph(f"Location: {custom['location']}")
    
    doc.add_page_break()
    
    # 11. Troubleshooting
    doc.add_heading("11. Troubleshooting", level=1)
    
    issues = [
        {
            "issue": "Cannot connect to Outlook",
            "causes": ["Outlook not installed", "Outlook COM not properly registered"],
            "solution": "Run pywin32_postinstall.py -install and restart VS Code"
        },
        {
            "issue": "Folder not found",
            "causes": ["Folder name is case-sensitive", "Folder path is incorrect"],
            "solution": "Verify GG_Mails folder exists in Outlook and use correct name"
        },
        {
            "issue": "No emails matched",
            "causes": ["Date range too narrow", "Email limit too low", "Emails in different folder"],
            "solution": "Widen date range, increase --limit, or check folder location"
        },
        {
            "issue": "Email not sent",
            "causes": ["Recipient address invalid", "Outlook security prompt not accepted"],
            "solution": "Verify recipient email, check Outlook security settings"
        },
        {
            "issue": "Parser not recognizing email format",
            "causes": ["New email format from GG", "Unexpected HTML structure"],
            "solution": "Check debug_email.txt and update parsing regex in email_parser.py"
        }
    ]
    
    for idx, issue_info in enumerate(issues, 1):
        doc.add_heading(f"{idx}. {issue_info['issue']}", level=2)
        
        doc.add_paragraph("Possible Causes:", style='List Bullet')
        for cause in issue_info['causes']:
            doc.add_paragraph(cause, style='List Bullet 2')
        
        doc.add_paragraph(f"Solution: {issue_info['solution']}")
    
    doc.add_page_break()
    
    # 12. Appendix
    doc.add_heading("12. Appendix", level=1)
    
    doc.add_heading("Email Parsing Formats Supported", level=2)
    
    formats = [
        ("Format 1", "Pure SYNC subject", "Subject contains 'SYNC:' without 'NOT'"),
        ("Format 2", "NOT-SYNC counts", "Lines like 'schema.table:count' and 'schema.table@remote:count'"),
        ("Format 3", "COUNT OF TABLE blocks", "Blocks starting with 'Count of TABLE_NAME**'"),
        ("Format 4", "HTML attachments", "HTML tables with Count_Diffrence column")
    ]
    
    for fmt, name, desc in formats:
        doc.add_paragraph(f"{fmt} - {name}: {desc}", style='List Bullet')
    
    doc.add_heading("Environment Variables", level=2)
    doc.add_paragraph(
        "The agent does not use environment variables. All configuration is via command-line arguments."
    )
    
    doc.add_heading("Security Considerations", level=2)
    security_points = [
        "Outlook COM access requires local Windows authentication",
        "Report files contain email addresses—store securely",
        "Consider encrypting output folder for production use",
        "Test email recipient validation to prevent unintended sends"
    ]
    for point in security_points:
        doc.add_paragraph(point, style='List Bullet')
    
    doc.add_heading("Future Enhancements", level=2)
    enhancements = [
        "Support for cloud Outlook (Office 365 / Exchange Online)",
        "Database integration for historical tracking",
        "Dashboard UI for real-time monitoring",
        "Slack/Teams integration for instant alerts",
        "ML-based anomaly detection for sync issues",
        "Multi-language report generation"
    ]
    for enhancement in enhancements:
        doc.add_paragraph(enhancement, style='List Bullet')
    
    # Save document
    doc_path = r"c:\Users\gollapalli.shobha\GG_Outlook_Agent\GG_Outlook_Agent_Complete_Documentation.docx"
    doc.save(doc_path)
    print(f"✅ Word document created: {doc_path}")
    return doc_path


def create_text_version():
    """Create a plain text version for reference."""
    
    text_content = """
================================================================================
                    GG_OUTLOOK_AGENT
            Complete Architecture & Creation Guide
================================================================================

Generated: """ + datetime.now().strftime('%B %d, %Y') + """

================================================================================
EXECUTIVE SUMMARY
================================================================================

GG_Outlook_Agent is a Windows-based Python automation agent designed to 
streamline GoldenGate replication monitoring and reporting. It automatically 
reads Outlook emails, parses GoldenGate synchronization data, generates daily 
summary reports, and sends them via email.

KEY FEATURES:
- Automated Outlook email reading from custom folders
- Intelligent parsing of multiple email formats
- Daily summary report generation
- Automated email distribution
- Flexible date/time filtering
- Windows Task Scheduler integration ready
- Extensible architecture for custom parsing rules

================================================================================
WORKSPACE STRUCTURE
================================================================================

Agent-GG-Mails (Workspace Root)
├── GG_Outlook_Agent/
│   ├── main.py
│   ├── email_parser.py
│   ├── report_generator.py
│   ├── send_email.py
│   ├── requirements.txt
│   ├── README.md
│   ├── GG_Outlook_Agent_Documentation.md
│   ├── generate_documentation.py
│   ├── .venv/ (Virtual Environment)
│   └── output/
│       ├── GG_Daily_Summary_09-06-2026.txt
│       ├── GG_Daily_Summary_10-06-2026.txt
│       ├── GG_Daily_Summary_11-06-2026.txt
│       └── GG_Daily_Summary_12-06-2026.txt
└── Agent-GG-Mails/ (Workspace folder)

================================================================================
TECHNOLOGY STACK
================================================================================

Core Technologies:
- Python 3.8+ (Programming Language)
- pywin32 (Windows COM access to Outlook)
- Outlook (Email source & distribution)
- Windows (Operating System)

Python Dependencies:
- pywin32 >= 305 (Windows COM interface for Outlook)
- Optional: APScheduler (for local scheduling)

================================================================================
FILE ARCHITECTURE
================================================================================

1. main.py (~250 lines)
   - Entry point
   - Handles Outlook connection
   - Folder navigation
   - Workflow orchestration
   - Key Functions: find_folder(), get_mails_from_folder(), main()

2. email_parser.py (~350 lines)
   - Parses multiple GoldenGate email formats
   - Handles source/target counts
   - Supports HTML tables and text blocks
   - Key Functions: parse_mail(), parse_format2/3/4()

3. report_generator.py (~150 lines)
   - Generates formatted daily summary report
   - Organizes SYNC vs NOT-SYNC results
   - Key Function: generate_report()

4. send_email.py (~20 lines)
   - Sends report via Outlook
   - Handles attachments
   - Key Function: send_report_via_outlook()

5. requirements.txt (~5 lines)
   - Python package dependencies

================================================================================
SETUP & INSTALLATION
================================================================================

Prerequisites:
- Windows OS (10 or later)
- Microsoft Outlook installed
- Python 3.8 or later
- Administrator access for Windows COM

Installation Steps:
1. Navigate to GG_Outlook_Agent folder
2. Create virtual environment: python -m venv .venv
3. Activate: .venv\\Scripts\\Activate.ps1
4. Install dependencies: pip install -r requirements.txt
5. Run post-install: python Scripts/pywin32_postinstall.py -install
6. Verify Outlook folder: Check for GG_Mails folder in Outlook

================================================================================
USAGE GUIDE
================================================================================

Basic Execution:
python main.py --folder "GG_Mails" --send-email --recipient "user@domain.com" --output ".\\output"

Command-Line Arguments:
--folder         : Outlook folder to scan (default: GG_Mails)
--start-date     : Start date DD-MM-YYYY (default: Today)
--end-date       : End date DD-MM-YYYY (default: Today)
--start-time     : Start time HH:MM (default: 00:00)
--end-time       : End time HH:MM (default: 23:59)
--limit          : Max emails to scan (default: 200)
--send-email     : Send report via Outlook (flag)
--recipient      : Email recipient address
--cc             : CC recipient address
--output         : Output folder for report (default: .)

================================================================================
OUTPUT
================================================================================

Report Filename Format:
GG_Daily_Summary_DD-MM-YYYY.txt

Example:
GG_Daily_Summary_12-06-2026.txt

Report Sections:
1. Meta Header (date range, emails scanned, generated at)
2. Overall Status (total sync vs not-sync count)
3. Action Required (summary of issues)
4. Detailed Per-Email Breakdown (table format)
5. NOT-SYNC Critical Details (if any)

================================================================================
EMAIL PARSING FORMATS SUPPORTED
================================================================================

Format 1 - Pure SYNC
  Subject contains 'SYNC:' without 'NOT'
  Indicates all tables are in sync

Format 2 - NOT-SYNC Counts
  Lines like: schema.table:count (source)
              schema.table@remote:count (target)

Format 3 - COUNT OF TABLE Blocks
  Blocks starting with 'Count of TABLE_NAME**'
  Contains source/target counts

Format 4 - HTML Attachments
  HTML tables with Count_Diffrence column
  Multi-row detailed comparison data

================================================================================
CUSTOMIZATION & EXTENSION
================================================================================

1. Change Email Format Parsing
   File: email_parser.py (parse_mail function)
   If your GoldenGate emails have a different structure

2. Modify Report Layout
   File: report_generator.py (generate_report function)
   Customize sections and formatting

3. Add Folder Filtering
   File: main.py (find_folder function)
   Support multiple Outlook folders or subfolders

4. Schedule Daily Runs
   Tool: Windows Task Scheduler
   Automate the agent to run at specific times

5. Add Database Logging
   Create new module or extend main.py
   Log results to a database instead of just emailing

================================================================================
TROUBLESHOOTING
================================================================================

Issue 1: Cannot connect to Outlook
  Causes: Outlook not installed, COM not registered
  Solution: Run pywin32_postinstall.py -install and restart VS Code

Issue 2: Folder not found
  Causes: Case-sensitive name, incorrect path
  Solution: Verify GG_Mails folder exists in Outlook

Issue 3: No emails matched
  Causes: Date range too narrow, low limit, wrong folder
  Solution: Widen date range, increase --limit, check folder

Issue 4: Email not sent
  Causes: Invalid recipient, security prompt not accepted
  Solution: Verify recipient email, check Outlook security

Issue 5: Parser not recognizing format
  Causes: New email format, unexpected HTML structure
  Solution: Check debug_email.txt, update parsing regex

================================================================================
SECURITY CONSIDERATIONS
================================================================================

- Outlook COM access requires local Windows authentication
- Report files contain email addresses—store securely
- Consider encrypting output folder for production use
- Test email recipient validation to prevent unintended sends
- Implement logging for audit trails

================================================================================
FUTURE ENHANCEMENTS
================================================================================

- Support for cloud Outlook (Office 365 / Exchange Online)
- Database integration for historical tracking
- Dashboard UI for real-time monitoring
- Slack/Teams integration for instant alerts
- ML-based anomaly detection for sync issues
- Multi-language report generation

================================================================================
END OF DOCUMENT
================================================================================
"""
    
    text_path = r"c:\Users\gollapalli.shobha\GG_Outlook_Agent\GG_Outlook_Agent_Complete_Documentation.txt"
    with open(text_path, 'w', encoding='utf-8') as f:
        f.write(text_content)
    print(f"✅ Text document created: {text_path}")
    return text_path


if __name__ == "__main__":
    print("\n" + "="*70)
    print("  📄 GG_Outlook_Agent Documentation Generator")
    print("="*70 + "\n")
    
    if DOCX_AVAILABLE:
        print("  ✓ Creating Word document (.docx)...")
        docx_file = create_word_document()
        print(f"  ✓ Saved: {docx_file}")
    else:
        print("  ⚠️  python-docx not available. Skipping Word document.")
        print("     Install with: pip install python-docx")
    
    print("\n  ✓ Creating Text document...")
    text_file = create_text_version()
    print(f"  ✓ Saved: {text_file}")
    
    print("\n" + "="*70)
    print("  📊 Documentation Generated Successfully!")
    print("="*70 + "\n")
    
    if DOCX_AVAILABLE:
        print("  Files created:")
        print(f"  1. {docx_file}")
        print(f"  2. {text_file}")
    else:
        print(f"  File created: {text_file}")
    
    print("\n  📌 To generate PDF, convert the Word document using:")
    print("     - Microsoft Word")
    print("     - LibreOffice")
    print("     - Online tools (CloudConvert, etc.)")
    print("\n")
