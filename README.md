# Firm Automation Kit

A Microsoft 365 native prototype for an Israeli accounting or audit firm: SharePoint business records and documents, Planner task execution, Power Automate orchestration, and Excel-to-Outlook drafts.

**Start by opening START-HERE.html.** Installation and everyday use require no Node.js or command line. The browser page prepares seven real-format Power Automate non-solution flow packages; you import them into your own test environment and connect your accounts.

These are generated native workflow definitions with the Microsoft package structure. They have not been exported from, imported into, or executed in a live Microsoft 365 tenant during this build. Local test results and the required tenant acceptance gate are reported separately in TESTING.md.

## Files

| Item | Who uses it |
| --- | --- |
| START-HERE.html | Everyone: configure the kit, read the guide, inspect exported existing flows |
| QUICK-START.md | Installer: numbered browser steps |
| GUIDE.md | Owner: options, operation, recovery and client adaptation |
| TESTING.md | Owner and tester: measured local results and tenant acceptance |
| packages | Generated generic flow packages; configure them through the start page before import |
| examples | Mail workbook, template reference, existing-flow inventory and acceptance record |
| maintainer | Optional source and evaluation tools; not required for staff |


The maintainer build and tests use Node.js 24 with built-in modules. The production flows do not use Node, a local server, SQLite, custom connectors or an AI model. No mail is sent by the kit.
