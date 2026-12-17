# Metropolitan HR Onboarding Portal

A React + Vite prototype for the Metropolitan HR onboarding tracker.

## Features in this first version

- HR dashboard with employee, pending, completed and checklist progress summaries.
- Employee tracker with search, status filtering and CSV export.
- Excel workbook import for the existing onboarding tracker (2025, 2026, 2027 and subsidiary tabs), plus CSV import.
- Add employee form with dependent Company, SBU and Department dropdowns.
- Ten onboarding checklist fields based on the existing HR tracker.
- Automatic onboarding status and pending-step calculations.
- Employee-number matching against the uploaded Employee Master List; employees not found in the master list and names marked `(R)` are excluded when a master list has been loaded.\n- Company, SBU and Department are populated from the master list.\n- Browser-local storage for preview/testing.

## Organisation dropdown source

The Company, SBU and Department dropdowns were prepared from the Employee Master List dated 16 December 2026. The file contains six company names and 73 distinct Company–SBU–Department combinations. Only this organisational structure is included here; employee names, NIC numbers, contact details and other personal records are not included.

## Load the HR tracker in the preview\n\n1. Open the website.\n2. In Employee Tracker, choose **Import Master List** and select the current Employee Master List Excel workbook. This file is read in your browser; it is not uploaded to GitHub.\n3. Choose **Import Tracker (Excel/CSV)** and select the current onboarding tracker workbook.\n4. The preview matches employee numbers to the master list, excludes names marked `(R)`, and fills Company, SBU and Department from the master data.\n\nThe app keeps imported records in the current browser only. Re-import the latest workbooks when the source files change.\n\n## Run locally

1. Install Node.js (only if developing locally).
2. Run `npm install`.
3. Run `npm run dev`.
4. Open the local URL shown by Vite.

## Important limitations

This is a **prototype**, not a production HR system. Records are saved in the current browser only. They are not synchronised between HR users or devices. The public GitHub repository must not contain real employee master sheets, onboarding trackers, personal information, passwords, API keys or database credentials.

Before using real employee information, Metropolitan IT/security must approve the hosting and storage design. Production requires organisation-approved authentication, a secure database, role-based access, row-level security, audit logging, backups and testing. GitHub Pages is suitable for a static demonstration only; it is not a secure employee database.

## Deploying

The included GitHub Actions workflow builds the Vite site and publishes the static prototype to GitHub Pages after Pages is configured to use **GitHub Actions** in repository Settings.
