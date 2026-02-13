# Salesforce Permission Set Tools

A toolkit to **analyze, edit, sort and convert Salesforce Permission Set
XML files** into Excel and back.

This project provides **two implementations**:

- Python CLI Tool
- Excel VBA Tool

Both tools allow admins and developers to work with Permission Sets in a
readable and editable format.

---

## Features

- Convert PermissionSet XML → Excel\
- Edit permissions in spreadsheet format\
- Export Excel → XML\
- Sort XML sections automatically\
- Configurable structure via JSON (Python version)\
- No Salesforce login required\
- Works offline

---

## Project Structure

    sf-permission-set-tools/
    │
    ├── python/
    │   ├── PermissionSet_to_Excel.py
    │   └── permissionset_config.json
    │
    ├── excel-vba/
    │   ├── PermissionSetExcelTool.xlsm
    │   └── src_vba_code.bas
    │
    ├── examples/
    │   ├── sample.permissionset-meta.xml
    │   └── sample_output.xlsx
    │
    ├── docs/
    │   └── screenshots/
    │
    └── README.md

---

# Python Version

## Requirements

Install dependencies:

    pip install lxml openpyxl

---

## Usage

Edit configuration file:

    python/permissionset_config.json

Run script:

    python PermissionSet_to_Excel.py

Output will be generated inside:

    /output/`<branch>`/

---

## Configuration File

You can control:

- Sections to parse
- Sorting keys
- Fields exported
- Excel generation
- XML sorting

Example:

```json
{
  "generate_sorted_xml": true,
  "generate_excel": true,
  "label": {
    "simple": true
  },
  "description": {
    "simple": true
  },
  "hasActivationRequired": {
    "simple": true
  },
  "license": {
    "simple": true
  },
  "userLicense": {
    "simple": true
  },
  "agentAccesses": {
    "key": "agentName",
    "values": ["enabled"]
  },
  "applicationVisibilities": {
    "key": "application",
    "values": ["visible"]
  },
  "classAccesses": {
    "key": "apexClass",
    "values": ["enabled"]
  },
  "customMetadataTypeAccesses": {
    "key": "name",
    "values": ["enabled"]
  },
  "customPermissions": {
    "key": "name",
    "values": ["enabled"]
  },
  "customSettingAccesses": {
    "key": "name",
    "values": ["enabled"]
  },
  "emailRoutingAddressAccesses": {
    "key": "name",
    "values": ["enabled"]
  },
  "externalCredentialPrincipalAccesses": {
    "key": "externalCredentialPrincipal",
    "values": ["enabled"]
  },
  "externalDataSourceAccesses": {
    "key": "externalDataSource",
    "values": ["enabled"]
  },
  "fieldPermissions": {
    "key": "field",
    "values": ["readable", "editable"]
  },
  "flowAccesses": {
    "key": "flow",
    "values": ["enabled"]
  },
  "objectPermissions": {
    "key": "object",
    "values": [
      "allowRead",
      "allowCreate",
      "allowEdit",
      "allowDelete",
      "viewAllRecords",
      "viewAllFields",
      "modifyAllRecords"
    ]
  },
  "pageAccesses": {
    "key": "apexPage",
    "values": ["enabled"]
  },
  "recordTypeVisibilities": {
    "key": "recordType",
    "values": ["visible"]
  },
  "ServicePresenceStatusAccesses": {
    "key": "servicePresenceStatus",
    "values": ["enabled"]
  },
  "tabSettings": {
    "key": "tab",
    "values": ["visibility"]
  },
  "userPermissions": {
    "key": "name",
    "values": ["enabled"]
  }
}

```

---

# Excel VBA Version

## Installation

1. Open Excel
2. Press ALT + F11
3. Import file:

```{=html}
<!-- -->
```

    excel-vba/src_vba_code.bas

4. Save as:

```{=html}
<!-- -->
```

    .xlsm

---

## Usage

After opening Excel:

Menu appears:

    PermissionSet Tools
        ├── Import XML
        └── Export XML

---

### Import XML

Loads a Permission Set XML and converts each section into a worksheet.

---

### Edit

Modify values directly in cells.

---

### Export XML

Rebuilds the XML file from spreadsheet data.

---

# When Should You Use Each Version?

  Scenario              Recommended Tool

---

  Bulk automation       Python
  CI/CD pipeline        Python
  Manual editing        Excel
  Non-technical users   Excel
  Quick review          Excel

---

# Safety Notes

- Always keep a backup XML before exporting
- Excel tool overwrites original file
- Sorting may change element order

---

# Roadmap Ideas

- JSON validation for Excel version
- Permission diff mode
- Git diff integration
- Metadata API deploy option
- CLI flags
- GUI desktop version

---

# Contributing

Pull requests welcome.

Recommended workflow:

    feature → dev → main

---

# License

MIT License
