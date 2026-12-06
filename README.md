# Certificate Generation System (ACME)

![Excel](https://img.shields.io/badge/Excel-VBA-217346?logo=microsoftexcel&logoColor=white)
![Word](https://img.shields.io/badge/Word-templates-2B579A?logo=microsoftword&logoColor=white)
![Outlook](https://img.shields.io/badge/Outlook-email-0078D4?logo=microsoftoutlook&logoColor=white)

**Version:** 1.0.0 | **Last updated:** Dec 6, 2026 | **Author:** Ahmed Alghazali

## Overview

A sanitized, white-labeled toolkit for generating official digital certificates in bulk. VBA macros inside an Excel workbook read a list of participants, fill Microsoft Word templates, export each certificate as a PDF, and optionally prepare an email in Outlook.

> **Security warning:** Do not use this code with live production data until all placeholders and configuration values are updated as described below.

## Screenshot

![Sample generated certificate](docs/screenshots/certificate.png)

## How it works

```mermaid
flowchart LR
    A["Excel sheet<br/>one row per person"] --> B["VBA macro<br/>Module1.bas"]
    B --> C{"Certificate type"}
    C --> D["COC template<br/>Completion"]
    C --> E["COP template<br/>Participation"]
    C --> F["COT template<br/>Training"]
    C --> G["COE template<br/>Excellence"]
    D & E & F & G --> H["Word fills placeholders<br/>and verification link"]
    H --> I["Export as PDF"]
    I --> J["PDF link saved in Excel"]
    I --> K["Outlook email draft"]
```

## Prerequisites

- **Microsoft Excel** (latest version recommended for macro support)
- **Microsoft Word** (template filling and PDF export)
- **Outlook** (optional, for email drafts; the macro falls back gracefully if it is missing)

## Setup

1. Make sure all certificate templates (`*.docx`) are in the templates folder.
2. Check any environment settings that affect template paths or URLs.

### Templates

| File | Purpose | Notes |
| --- | --- | --- |
| `COC_TEMPLATE.docx` | Certificate of Completion | Final qualification completion |
| `COP_TEMPLATE.docx` | Certificate of Participation | Attendance-based participation |
| `COT_TEMPLATE.docx` | Certificate of Training | Skill acquisition / training units |
| `COE_TEMPLATE.docx` | Certificate of Excellence | Top performance awards |

Any change to branding, layout or fields must be made in these templates first.

### Configuration (`src/Module1.bas`)

| Constant | Description | Action required |
| --- | --- | --- |
| `VERIFY_BASE_URL` | Public URL used for certificate verification | Must point to your live verification page, for example `https://mycompany.com/verify/` |
| `EMAIL_SIGNATURE` | Name and title used in automated emails | Update with your signing department |

## Usage

1. Open the workbook and fill one row per certificate on the **Certificates** sheet.
   - Required columns: Employee ID, Name, Email, Program Name, Completion Date, Certificate ID, Trainer Name.
2. Go to **Developer tab > Macros** and run the macro, for example `Generate_Participation_Certificates`.
3. Check the results in the same sheet:
   - **Column H:** certificate type used
   - **Column I:** clickable link to the generated PDF
   - **Column J:** email status (for example `Email buffered (DRAFT)`) or an error

## Technical reference

The core routine is:

```vb
Private Sub Certificate_Engine(ByVal TemplateFileName As String, ByVal CertTypeName As String)
```

It creates the document, replaces placeholders and exports the PDF.

> **Cleanup note:** Always call `WordApp.Quit` and release COM objects, otherwise Word can keep running in the background.

## Pairs well with

The generated certificates can be verified publicly with the companion project **[certificate-verification-system](https://github.com/ahmed-idriss-alghazali/certificate-verification-system)**.

## Disclaimer

This code is provided for educational or internal use only. Secure the final environment according to your organization's policies.
