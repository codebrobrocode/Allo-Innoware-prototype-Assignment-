# Allo-Innoware-prototype-Assignment-# Recurring Task Tracking & Escalation Automation

An operational prototype built in Google Sheets and Google Apps Script to manage recurring tasks, track completions, and automate SLA escalations.

## 🎯 Business Problem
Operational tasks repeat on various cycles (Daily, 7, 15, 30 days). Teams need a simple way to see pending tasks, update ticket IDs, and alert management if SLAs are breached, without duplicating data entry.

## 🛠 Features & Tech Stack
- **Google Sheets:** Used as the database and user interface.
- **Google Apps Script:** Used for the automated email alert system.
- **Formulas:** `QUERY` and `IF` statements for dynamic views and status updates.

## ⚙️ How It Works
1. **Task Master:** A backend sheet that defines the task frequency, calculates the next due date, and tracks status.
2. **Employee Portal:** A single-point frontend where employees view pending tasks. They enter the Ticket ID/Proof and type "YES" to complete.
3. **Automated Alerts:** An hourly trigger checks for "Overdue" tasks. If found, it emails the manager and logs the alert timestamp to prevent duplicate spam.

## 🧪 Test Cases Demonstrated
- Single-point completion updates.
- Daily task proof without ticket IDs.
- Overdue manager alerting with no-duplicate logic.
- Defined SLA escalation logic.

## 🔗 Live Prototype
[Click here to view the live Google Sheet Prototype](https://docs.google.com/spreadsheets/d/10o4ly0pqeroaR_v52snQCispDc0tzEicDHGC1qwK0sI/edit?usp=sharing)
