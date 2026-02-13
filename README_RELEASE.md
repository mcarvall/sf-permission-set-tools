# SF Permission Set Tools

![License](https://img.shields.io/badge/license-MIT-green)
![Python](https://img.shields.io/badge/python-3.9+-blue)
![Excel](https://img.shields.io/badge/Excel-VBA-orange)
![Status](https://img.shields.io/badge/status-active-success)

Toolkit to **analyze, edit, sort and convert Salesforce Permission Set
XML files** into Excel and back.

------------------------------------------------------------------------

# Download Ready Builds

## Excel Tool (Ready to Use)

Download compiled macro workbook:

    Releases → ExcelTool → PermissionSetExcelTool.xlsm

Open and click:

    Enable Macros

Done.

No installation required.

------------------------------------------------------------------------

## Python Tool (Release Version)

Download packaged executable:

    Releases → PythonTool → ps-tools.exe

Run:

    ps-tools.exe

No Python installation required.

------------------------------------------------------------------------

# Features

-   XML → Excel converter
-   Excel → XML exporter
-   Section auto‑split sheets
-   Editable permission matrix
-   XML sorter
-   Configurable parser
-   Offline safe

------------------------------------------------------------------------

# Project Structure

    sf-permission-set-tools/
    │
    ├── releases/
    │   ├── python/
    │   └── excel/
    │
    ├── src/
    │   ├── python/
    │   └── vba/
    │
    ├── examples/
    ├── docs/
    └── README.md

------------------------------------------------------------------------

# Python Developer Setup

Install deps:

    pip install lxml openpyxl

Run:

    python PermissionSet_to_Excel.py

------------------------------------------------------------------------

# Build Python Executable

Generate distributable EXE:

    pip install pyinstaller
    pyinstaller --onefile PermissionSet_to_Excel.py

Output:

    dist/PermissionSet_to_Excel.exe

Move into:

    releases/python/

------------------------------------------------------------------------

# Build Excel Release File

1.  Open Excel macro file
2.  Press ALT+F11
3.  Import VBA module
4.  Save as:

```{=html}
<!-- -->
```
    PermissionSetExcelTool.xlsm

Place into:

    releases/excel/

------------------------------------------------------------------------

# Recommended Release Versioning

    v1.0.0
    v1.1.0
    v1.2.0

Rules:

  Change          Version
  --------------- ---------
  Bug fix         +0.0.1
  Feature         +0.1.0
  Major rewrite   +1.0.0

------------------------------------------------------------------------

# Suggested Git Tags

    python-v1.0.0
    excel-v1.0.0

------------------------------------------------------------------------

# GIF Demo Section (Optional)

Create demo GIF using:

    ShareX → Screen Recording → GIF

Save to:

    docs/demo.gif

Add to README:

    ![Demo](docs/demo.gif)

------------------------------------------------------------------------

# Security Notes

-   Always keep XML backup
-   Excel export overwrites file
-   Do not edit sheet names

------------------------------------------------------------------------

# Roadmap

-   GUI desktop version
-   Drag & drop XML
-   Diff viewer
-   VSCode extension
-   Metadata deploy mode

------------------------------------------------------------------------

# Contributing

Branch model:

    feature/*
    fix/*
    release/*

Merge flow:

    feature → dev → main

------------------------------------------------------------------------

# License

MIT
