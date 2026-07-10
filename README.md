# Result Hub Excel Add-in

Result Hub is an Excel VBA add-in for student result evaluation and institutional performance analysis. It helps departments import result sheets, normalize marks into structured Excel Tables, calculate student and subject metrics, generate analysis dashboards, and produce explainable AI-style teaching insights inside Excel.

This repository contains only the Excel add-in version. The separate desktop and web application folders are intentionally not included.

## Features

- Excel ribbon tab for Result Hub workflows.
- First-time setup form for departments, terms, subjects, teachers, and components.
- Input template generation for configured semester structures.
- Import and normalization of class result sheets into structured tables.
- Student, subject, class, topper, ATKT, and pass/fail analysis.
- Dashboard chart generation.
- Validation log for skipped sheets, missing headers, and processing issues.
- Local AI-style insights for at-risk students, learning gaps, fairness review, lesson-plan prompts, and teacher intervention actions.
- Repeatable PowerShell build script for creating the `.xlam` add-in from source modules.

## Repository Structure

```text
ResultHubAddIn/
  customUI/
    customUI14.xml
  vba/
    modResultHubGlobals.bas
    modResultHubUtilities.bas
    modResultHubEngine.bas
    modResultHubSetup.bas
    modResultHubValidation.bas
    modResultHubImport.bas
    modResultHubAnalysis.bas
    modResultHubAI.bas
    modResultHubCharts.bas
    modResultHubDemo.bas
    modResultHubRibbon.bas
  build/
    Create-ResultHubAddIn.ps1
  dist/
    ResultHub.xlam
```

Generated test workbooks and private result data are not committed.

## Install The Add-in

1. Download or clone this repository.
2. Open Excel.
3. Go to `File -> Options -> Add-ins`.
4. Choose `Excel Add-ins` from the Manage dropdown and click `Go`.
5. Click `Browse`.
6. Select `dist\ResultHub.xlam`.
7. Enable the add-in and confirm the `Result Hub` ribbon tab appears.

If Excel blocks macros, enable the add-in from the Trust Center according to your institution's macro security policy.

## Build From Source

Requirements:

- Windows
- Microsoft Excel desktop app
- PowerShell 5.1+
- Excel Trust Center setting enabled:
  `File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings -> Trust access to the VBA project object model`

Build:

```powershell
cd .\build
.\Create-ResultHubAddIn.ps1
```

The script imports the VBA modules, adds the ribbon XML, and writes the add-in to:

```text
dist\ResultHub.xlam
```

## Typical Workflow

1. Open Excel with the Result Hub add-in enabled.
2. Use `Setup Form` to configure academic year, department, classes, semesters, subjects, teachers, and marks components.
3. Generate input templates or import existing result sheets.
4. Normalize imported sheets into Result Hub tables.
5. Generate analysis tables and charts.
6. Review validation messages and AI-style insight sheets.

## Privacy Notes

This repository does not include private student result workbooks, institution datasets, generated reports, or personal files. Keep real academic data outside GitHub unless it is anonymized and approved for publication.

The AI-style insight module runs locally inside Excel using workbook tables and explainable rules. It does not call an external cloud AI API.
