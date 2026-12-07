# Changelog

## 2026-12-07 - v2.1 Automatic builds
- Added scripts/build.py: the Word report, Excel planner, data/planner.json and README are generated from the CSV files in data/.
- Added a GitHub Action (.github/workflows/build.yml): on every change to data/, scripts/ or assets/ it rebuilds the files, commits them and publishes them to the 'latest' release.
- Stable download links: releases/latest/download/AWIVEST-Report-of-Work-Done.docx and AWIVEST-Task-Planner.xlsx.
- Renamed docs to AWIVEST-Report-of-Work-Done.docx and AWIVEST-Task-Planner.xlsx; added download buttons to the web planner.

## 2026-12-07 - v2.0
- Report of Work Done extended to January - December 2026 (77 deliverables), rebuilt to an international report format (cover, document control, contents, executive summary, scope, Members Portal, registrations, workstreams, timeline, payments, open items, recommendations, sign-off, appendices).
- Task Planner rebuilt: Cover & Guide, Dashboard, Task Planner with 18-week timeline, Work Log, Members Portal, Registrations, Services Map, Document Register.
- Added the Members Portal (awiportal/membersportal, June - November 2026; ready pending approval).
- Safaricom corporate line registration marked completed (3 lines); M-PESA Paybill marked pending.
- Added 66 deliverable files under deliverables/; 19 sensitive files withheld from the public repository.
- Added data/document-register.csv.

## 2026-12-07 - v1.0
- First report (June - December 2026), Excel planner, web planner and data files.
