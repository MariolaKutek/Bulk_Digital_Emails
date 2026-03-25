# Bulk Digital Emails Automation

## Overview
Bulk Digital Emails is a Python automation project designed to send test emails through Outlook using the `pywin32` library.  
It attaches sample files, injects skill/channel metadata into the email body, and helps validate how inbound emails are displayed in NICE CXone Agent.  
The script also supports logging results into CSV for comparison against CXone interaction records, making it easier to spot discrepancies in skill/channel mapping.

---

## Features
- Automated sending of test emails via Outlook COM.
- HTML‑formatted email body with skill, channel, and legacy skill metadata.
- Attachment handling with file path references.
- CSV logging of all sent emails (Skill, Channel, Legacy Skill, Recipient, Status).
- Supports validation workflow by comparing logs against CXone exports.

---

## Requirements
- Windows with Outlook installed and logged in.
- Python 3.13+

