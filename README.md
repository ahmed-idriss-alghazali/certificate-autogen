# Certificate Generation System (ACME)

**Version:** 1.0.0
**Last Updated:** Dec 6, 2026
**Author:** [Your Company/Team Name]

## Overview

This repository contains a sanitized and white-labeled suite of tools for programmatically generating official digital certificates. The system uses VBA macros embedded within an Excel workbook to drive Microsoft Word templates, which in turn handle PDF export and optional email dispatch via Outlook.

***⚠️ SECURITY WARNING: DO NOT DISTRIBUTE OR USE THIS CODE WITH LIVE PRODUCTION DATA UNTIL ALL PLACEHOLDERS AND CONFIGURATIONS ARE UPDATED ACCORDING TO THE GUIDELINES BELOW.***

## Prerequisites (Developer Machine)

To run this system, the developer's machine must have:
1.  **Microsoft Excel:** (Latest version recommended for macro compatibility).
2.  **Microsoft Word:** (Required for template manipulation and PDF export).
3.  **Outlook Client:** (Recommended if email dispatch is required. The VBA can fall back gracefully if unavailable.)

## 🛠️ Developer Setup & Maintenance

### 1. Initial Setup

*   **Dependencies:** Ensure all necessary templates (`*.docx`) are present in the `templates/` subdirectory.
*   **Environment Variables:** Check any global environment variables that might influence template paths or URLs.

### 2. Template Management (The Core Asset)

This folder contains your master, editable certificate designs. Any changes to branding, layout, or included fields **must** be made here first.

| File | Purpose | Notes |
| :--- | :--- | :--- |
| `COC_TEMPLATE.docx` | Certificate of Completion (COC) | For final qualification completion. |
| `COP_TEMPLATE.docx` | Certificate of Participation (COP) | For attendance-based participation. |
| `COT_TEMPLATE.docx` | Certificate of Training (COT) | For skill acquisition/training units. |
| `COE_TEMPLATE.docx` | Certificate of Excellence (COE) | Reserved for top performance awards. |

### 3. Customization Points (Inside `src/Module1.bas`)

The macro is designed to be highly configurable via constants at the top of `Module1.bas`.

| Constant | Description | Action Required |
| :--- | :--- | :--- |
| `VERIFY_BASE_URL` | The public URL endpoint for certificate verification. | **MUST** point to your live, publicly accessible API route (e.g., `https://mycompany.com/verify/`). |
| `EMAIL_SIGNATURE` | Name and Title used in automated emails. | Update with the official signing department name. |

### 4. Execution Workflow (Running the Generation)

1.  **Populate Data:** Open your main workbook (`[WorkbookName].xlsm`) and fill out a row for every certificate required on the **`Certificates`** sheet.
    *   **Required Columns:** Employee ID, Name, Email, Program Name, Completion Date, Certificate ID, Trainer Name.
2.  **Run Macro:** Navigate to `Developer Tab > Macros > [MacroName]` (e.g., `Generate_Participation_Certificates`).
3.  **Review Output:** Check the following columns in the same sheet:
    *   **H (Certificate Type):** Confirms which template was used.
    *   **I (PDF Path):** Contains a clickable link to the generated PDF file.
    *   **J (Email Status):** Shows if the email was successfully buffered (`Email buffered (DRAFT)`) or failed.

### 🚀 Technical Reference for Developers

For debugging, referencing the module directly via VBA is recommended:

*   `Private Sub Certificate_Engine(ByVal TemplateFileName As String, ByVal CertTypeName As String)`
    *(This core function handles document creation, placeholder replacement, and PDF export.)*

**Cleanup Note:** Always ensure you run `WordApp.Quit` and release COM objects to prevent the Word application from hanging in the background.

---
***Disclaimer:*** *This code is provided for educational or internal use only. The final operational environment must be secured according to organizational policies.*