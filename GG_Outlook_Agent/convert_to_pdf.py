"""
Convert DOCX to PDF using python-docx and reportlab.
"""

import os
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
from reportlab.lib import colors
from datetime import datetime
from docx import Document


def docx_to_pdf():
    """Convert the generated DOCX to PDF."""
    
    pdf_path = r"c:\Users\gollapalli.shobha\GG_Outlook_Agent\GG_Outlook_Agent_Complete_Documentation.pdf"
    
    # Create PDF document
    doc = SimpleDocTemplate(pdf_path, pagesize=letter)
    styles = getSampleStyleSheet()
    story = []
    
    # Define custom styles
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#003366'),
        spaceAfter=30,
        alignment=1  # Center
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading1'],
        fontSize=14,
        textColor=colors.HexColor('#003366'),
        spaceAfter=12,
        spaceBefore=12
    )
    
    # Title
    story.append(Paragraph("GG_Outlook_Agent", title_style))
    story.append(Paragraph("Complete Architecture & Creation Guide", styles['Heading2']))
    story.append(Spacer(1, 0.3*inch))
    
    # Date
    date_str = datetime.now().strftime('%B %d, %Y')
    story.append(Paragraph(f"Generated: {date_str}", styles['Normal']))
    story.append(Spacer(1, 0.5*inch))
    
    # Executive Summary Section
    story.append(Paragraph("EXECUTIVE SUMMARY", heading_style))
    story.append(Paragraph(
        "GG_Outlook_Agent is a Windows-based Python automation agent designed to streamline "
        "GoldenGate replication monitoring and reporting. It automatically reads Outlook emails, "
        "parses GoldenGate synchronization data, generates daily summary reports, and sends them "
        "via email without manual intervention.",
        styles['Normal']
    ))
    story.append(Spacer(1, 0.2*inch))
    
    # Key Features
    story.append(Paragraph("Key Features:", styles['Heading3']))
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
        story.append(Paragraph(f"• {feature}", styles['Normal']))
    
    story.append(PageBreak())
    
    # PROJECT OVERVIEW
    story.append(Paragraph("PROJECT OVERVIEW", heading_style))
    story.append(Paragraph("Purpose", styles['Heading3']))
    story.append(Paragraph(
        "This agent automates the collection and summarization of GoldenGate replication status "
        "from Outlook emails, eliminating manual report creation and enabling stakeholders to stay "
        "informed of replication health through daily automated summaries.",
        styles['Normal']
    ))
    story.append(Spacer(1, 0.2*inch))
    
    story.append(Paragraph("Problem Solved", styles['Heading3']))
    story.append(Paragraph(
        "Manual collection and consolidation of GoldenGate replication statuses from multiple emails "
        "is time-consuming and error-prone. This agent automates the entire process.",
        styles['Normal']
    ))
    story.append(Spacer(1, 0.2*inch))
    
    story.append(Paragraph("Target Users", styles['Heading3']))
    users = [
        "Database Administrators (DBAs)",
        "Replication Engineers",
        "Operations Teams",
        "Management & Leadership"
    ]
    for user in users:
        story.append(Paragraph(f"• {user}", styles['Normal']))
    
    story.append(PageBreak())
    
    # TECHNOLOGY STACK
    story.append(Paragraph("TECHNOLOGY STACK", heading_style))
    
    story.append(Paragraph("Core Technologies:", styles['Heading3']))
    
    # Technology table
    tech_data = [
        ['Technology', 'Purpose'],
        ['Python 3.8+', 'Programming language'],
        ['pywin32', 'Windows COM access to Outlook'],
        ['Outlook (COM)', 'Email source & distribution'],
        ['Windows', 'Operating System']
    ]
    
    tech_table = Table(tech_data, colWidths=[2*inch, 4*inch])
    tech_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#003366')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 12),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black)
    ]))
    
    story.append(tech_table)
    story.append(Spacer(1, 0.2*inch))
    
    story.append(Paragraph("Python Dependencies:", styles['Heading3']))
    story.append(Paragraph("• pywin32 >= 305 (Windows COM interface for Outlook)", styles['Normal']))
    story.append(Paragraph("• Optional: APScheduler (for local scheduling)", styles['Normal']))
    
    story.append(PageBreak())
    
    # FILE ARCHITECTURE
    story.append(Paragraph("FILE ARCHITECTURE", heading_style))
    
    files = [
        {
            "name": "main.py",
            "lines": "~250",
            "desc": "Entry point. Handles Outlook connection, folder navigation, workflow orchestration."
        },
        {
            "name": "email_parser.py",
            "lines": "~350",
            "desc": "Parses multiple GoldenGate email formats. Handles source/target counts, HTML tables, text blocks."
        },
        {
            "name": "report_generator.py",
            "lines": "~150",
            "desc": "Generates formatted daily summary report from parsed email data."
        },
        {
            "name": "send_email.py",
            "lines": "~20",
            "desc": "Sends generated report via Outlook with attachments."
        },
        {
            "name": "requirements.txt",
            "lines": "5",
            "desc": "Python package dependencies."
        }
    ]
    
    for file_info in files:
        story.append(Paragraph(f"{file_info['name']} ({file_info['lines']} lines)", styles['Heading3']))
        story.append(Paragraph(file_info['desc'], styles['Normal']))
        story.append(Spacer(1, 0.1*inch))
    
    story.append(PageBreak())
    
    # SETUP & INSTALLATION
    story.append(Paragraph("SETUP & INSTALLATION", heading_style))
    
    story.append(Paragraph("Prerequisites:", styles['Heading3']))
    prereqs = [
        "Windows OS (10 or later)",
        "Microsoft Outlook installed and configured",
        "Python 3.8 or later",
        "Administrator access for Windows COM"
    ]
    for prereq in prereqs:
        story.append(Paragraph(f"• {prereq}", styles['Normal']))
    
    story.append(Spacer(1, 0.2*inch))
    
    story.append(Paragraph("Installation Steps:", styles['Heading3']))
    steps = [
        "Navigate to GG_Outlook_Agent folder",
        "Create virtual environment: python -m venv .venv",
        "Activate: .venv\\Scripts\\Activate.ps1",
        "Install dependencies: pip install -r requirements.txt",
        "Run post-install: python Scripts/pywin32_postinstall.py -install",
        "Verify Outlook folder exists: Check for GG_Mails folder in Outlook"
    ]
    
    for idx, step in enumerate(steps, 1):
        story.append(Paragraph(f"{idx}. {step}", styles['Normal']))
    
    story.append(PageBreak())
    
    # USAGE GUIDE
    story.append(Paragraph("USAGE GUIDE", heading_style))
    
    story.append(Paragraph("Basic Execution:", styles['Heading3']))
    cmd = 'python main.py --folder "GG_Mails" --send-email --recipient "user@domain.com" --output ".\\output"'
    story.append(Paragraph(cmd, styles['Code']))
    
    story.append(Spacer(1, 0.2*inch))
    
    story.append(Paragraph("Command-Line Arguments:", styles['Heading3']))
    
    args_data = [
        ['Argument', 'Default', 'Description'],
        ['--folder', 'GG_Mails', 'Outlook folder to scan'],
        ['--start-date', 'Today', 'Start date (DD-MM-YYYY)'],
        ['--end-date', 'Today', 'End date (DD-MM-YYYY)'],
        ['--limit', '200', 'Max emails to scan'],
        ['--send-email', 'False', 'Send report via Outlook'],
        ['--recipient', 'None', 'Email recipient'],
        ['--output', '.', 'Output folder for report']
    ]
    
    args_table = Table(args_data, colWidths=[1.5*inch, 1.2*inch, 3.3*inch])
    args_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#003366')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black)
    ]))
    
    story.append(args_table)
    
    story.append(PageBreak())
    
    # OUTPUT
    story.append(Paragraph("OUTPUT", heading_style))
    
    story.append(Paragraph("Report Filename Format:", styles['Heading3']))
    story.append(Paragraph("GG_Daily_Summary_DD-MM-YYYY.txt", styles['Code']))
    story.append(Paragraph("Example: GG_Daily_Summary_12-06-2026.txt", styles['Normal']))
    
    story.append(Spacer(1, 0.2*inch))
    
    story.append(Paragraph("Report Sections:", styles['Heading3']))
    sections = [
        "Meta Header (date range, emails scanned, generated at)",
        "Overall Status (total sync vs not-sync count)",
        "Action Required (summary of issues)",
        "Detailed Per-Email Breakdown (table format)",
        "NOT-SYNC Critical Details (if any)"
    ]
    for section in sections:
        story.append(Paragraph(f"• {section}", styles['Normal']))
    
    story.append(PageBreak())
    
    # TROUBLESHOOTING
    story.append(Paragraph("TROUBLESHOOTING", heading_style))
    
    issues = [
        {
            "issue": "Cannot connect to Outlook",
            "solution": "Run pywin32_postinstall.py -install and restart VS Code"
        },
        {
            "issue": "Folder not found",
            "solution": "Verify GG_Mails folder exists in Outlook"
        },
        {
            "issue": "No emails matched",
            "solution": "Widen date range, increase --limit, or check folder location"
        },
        {
            "issue": "Email not sent",
            "solution": "Verify recipient email, check Outlook security settings"
        },
        {
            "issue": "Parser not recognizing email format",
            "solution": "Check debug_email.txt and update parsing regex"
        }
    ]
    
    for idx, issue_info in enumerate(issues, 1):
        story.append(Paragraph(f"{idx}. {issue_info['issue']}", styles['Heading3']))
        story.append(Paragraph(f"Solution: {issue_info['solution']}", styles['Normal']))
        story.append(Spacer(1, 0.1*inch))
    
    story.append(PageBreak())
    
    # FUTURE ENHANCEMENTS
    story.append(Paragraph("FUTURE ENHANCEMENTS", heading_style))
    
    enhancements = [
        "Support for cloud Outlook (Office 365 / Exchange Online)",
        "Database integration for historical tracking",
        "Dashboard UI for real-time monitoring",
        "Slack/Teams integration for instant alerts",
        "ML-based anomaly detection for sync issues",
        "Multi-language report generation"
    ]
    
    for enhancement in enhancements:
        story.append(Paragraph(f"• {enhancement}", styles['Normal']))
    
    # Build PDF
    doc.build(story)
    print(f"✅ PDF document created: {pdf_path}")
    return pdf_path


if __name__ == "__main__":
    print("\n" + "="*70)
    print("  📄 Converting to PDF...")
    print("="*70 + "\n")
    
    pdf_file = docx_to_pdf()
    
    print("\n" + "="*70)
    print("  ✅ PDF Generated Successfully!")
    print("="*70)
    print(f"\n  File: {pdf_file}\n")
