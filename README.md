# HR Leave Request Automation

A Google Apps Script automation system that eliminates manual HR leave management by automating notifications, approvals, and tracking on Google Workspace.

## Problem Solved
HR teams manually inform managers about leave requests and notify employees about approval/rejection — consuming hours every week. This system automates the entire communication flow.

## What It Does
- Reads leave requests from Google Sheets
- Sends automatic email to manager when a new request is Pending
- Sends confirmation email to employee on submission
- Notifies employee automatically when leave is Approved or Rejected
- Logs every action with timestamp in a Logs sheet
- Updates live Dashboard with Pending / Approved / Rejected counts daily

## Tech Stack
- Google Apps Script (JavaScript)
- Google Sheets (data layer)
- Gmail via MailApp API

## How It Works
1. HR/employee adds request to Requests sheet
2. Script runs daily at 9 AM automatically
3. Emails are triggered based on Status column value
4. All actions logged in Logs sheet
5. Dashboard updates with latest counts

## Sheets Structure
- **Requests** — Employee name, email, manager email, leave type, dates, status
- **Logs** — Timestamp, employee name, action taken, details
- **Dashboard** — Live count of Pending, Approved, Rejected requests

## Business Impact
- Saves 3-4 hours/week of manual HR communication
- Zero missed notifications
- Full audit trail via Logs sheet
- Scalable — works for any team size

## Author
Varun Kumar | [LinkedIn](https://linkedin.com/in/varunkumar-ai)
