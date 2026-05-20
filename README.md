# Healthcare Monthly Scorecard Automation

## Overview
Automated an end-to-end monthly operational scorecard reporting pipeline 
that replaced a fully manual 4-6 hour process. The script connects to a 
SQL Server database, pulls clinical operational data, calculates key 
metrics, generates a professionally formatted Excel report, and 
distributes it automatically via email — zero manual involvement.

## Business Context
In a multi-clinic ambulatory healthcare environment, clinic operations 
managers and medical directors needed monthly visibility into provider 
productivity, access to care, referral completion, and telehealth 
utilization. The previous process required an analyst to manually run 
SQL queries, copy results into Excel, calculate metrics, format the 
output, and email it — every single month.

This automation eliminated that manual effort entirely.

## How It Works
## Features
- Connects to SQL Server using secure authentication
- Reads SQL queries from separate .sql files — analysts can update 
  query logic without touching Python code
- Calculates wRVU attainment vs target, month over month change, 
  and provider status flags
- Generates professionally formatted Excel with color coded rows:
  - Red — below 80% wRVU attainment
  - Yellow — between 80-95% attainment
  - Green — above 95% attainment
- Distributes automatically via email to distribution list
- Logs every run with timestamp — success or failure
- Validates data before sending — catches empty results

## Tech Stack
- Python 3.x
- pyodbc — SQL Server connection
- pandas — data transformation
- openpyxl — Excel formatting
- smtplib — email distribution
- SQL Server (Epic Clarity/Caboodle)
- Windows Task Scheduler — scheduling

## Project Structure
## Key Metrics Covered
- Provider Productivity — wRVU attainment vs target
- Access to Care — appointment wait times and no-show rates
- Referral Completion Rate — referrals resulting in completed 
  specialist visits within 90 days
- Telehealth Utilization — virtual visit volume and completion rate

## Impact
- Eliminated 4-6 hours of manual work per month
- Consistent output every cycle — same logic, same formatting
- Increased stakeholder trust through repeatable, reliable delivery
- Report delivered automatically before business hours on the 1st 
  of every month

## Notes
Server names, database names, credentials, and email addresses have 
been removed and replaced with placeholders for security purposes. 
This project was developed in a healthcare analytics environment 
supporting Epic Clarity and Caboodle data models.