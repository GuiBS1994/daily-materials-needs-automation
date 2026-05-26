# Daily Materials Needs Automation

Automates the daily calculation of raw-material needs and sends email notifications/reports to the relevant teams.

This project was built to eliminate a recurring manual workflow that used to take **~2 hours every day**. With this automation in place, **one analyst gets those ~2 daily hours back** to focus on higher-value analysis instead of repetitive processing.

---

## Overview

**What it does**
- Runs a Python script that calculates daily material needs (MRP-style output / procurement needs).
- Generates the output (e.g., tables/files) and sends it by email to predefined recipients.
- Designed to run automatically on a schedule (e.g., twice a day).

**Main entry point**
- `necessidade_mp.py`

---

## Requirements

- Windows (recommended when using Task Scheduler + Outlook automation)
- Python 3.x
- Git
- (Optional) A dedicated virtual environment (`venv`)

If your email sending relies on Outlook integration, Outlook must be available/configured for the Windows user running the task.

---

## Project Structure (suggested)
