# Azure Automation Project Guide

Welcome! This project automates monthly reporting of connectivity products using Azure Automation, SharePoint, and Power BI.  
Even if you are new to automation or Python, this guide will help you easily understand, run, and modify the workflow.

---

## 📖 Index

1. [Introduction](#1-introduction)
2. [Project Structure Overview](#2-project-structure-overview)
3. [Preparing Your Environment](#3-preparing-your-environment)
   - [A. Azure Automation Setup](#a-azure-automation-setup)
   - [B. SharePoint Document Library Setup](#b-sharepoint-document-library-setup)
   - [C. Power BI Setup](#c-power-bi-setup)
   - [D. Python Libraries](#d-python-libraries)
4. [How the Automation Works](#4-how-the-automation-works)
5. [How to Run the Automation](#5-how-to-run-the-automation)
6. [Input File Naming Requirements](#6-input-file-naming-requirements)
7. [Output File Name – Important for Power BI](#7-output-file-name--important-for-power-bi)
8. [Troubleshooting & Common Questions](#8-troubleshooting--common-questions)
9. [How to Change Input/Output Locations](#9-how-to-change-inputoutput-locations)
10. [How to Schedule the Runbook](#10-how-to-schedule-the-runbook)
11. [Glossary](#11-glossary)
12. [Contact & Support](#12-contact--support)

---

## 1. Introduction

This project uses Python scripts in Azure Automation to:
- Collect monthly service data files (Excel/CSV) from SharePoint.
- Process and merge them into one master Excel report.
- Save the report back to SharePoint.
- (Optionally) Refresh Power BI to display updated results.

---

## 2. Project Structure Overview

- **Azure Runbook:** The main Python automation script.
- **SharePoint Document Library:** Where input files are stored and where the output report is saved.
- **Power BI Report:** Connects to the master Excel report for visualization.
- **Supporting Assets:** Credentials, certificates, and configuration variables.

---

## 3. Preparing Your Environment

### A. Azure Automation Setup
1. **Create an Azure Automation Account** if you don’t have one.
2. **Import Python 3.8 or newer as a runtime.**
3. **Upload the main script (`connectivityProductReport.py`) as a Python Runbook.**
4. **Add Automation Assets:**
   - Variables: `TENANT_ID`, `CLIENT_ID`, `CERT_NAME`, `SHAREPOINT_SITE_URL`, `INPUT_LIBRARY`, `OUTPUT_LIBRARY`, `OUTPUT_FILENAME`, etc.
   - Certificate: Upload the required certificate asset for SharePoint authentication.

### B. SharePoint Document Library Setup
- **Create a document library** for input files (e.g. `Input`).
- **Create a document library** for output reports (e.g. `Output`).
- **Upload your monthly service data files** to the input library.

### C. Power BI Setup
- **Create or update a Power BI workspace/report.**
- **Connect Power BI to the output Excel file stored in SharePoint.**
- **Enable scheduled refresh in Power BI (optional, after automation runs).**

### D. Python Libraries
The script uses these Python libraries (installed in Azure Automation by default):
- `pandas` – Data processing
- `openpyxl` – Excel file handling
- `msal` – Azure authentication
- `office365-rest-python-client` – SharePoint integration
- `cryptography` – Certificate handling
- `jwt` – Token handling
- `re` – Regular expressions
- `io`
- `datetime`
- `automationassets`

| Package Name                  | Version      | Size (KB)   |
|-------------------------------|-------------|-------------|
| certifi                       | 2025.8.3    | 157.4       |
| cffi                          | 1.17.1      | 435.6       |
| charset_normalizer            | 3.4.3       | 148.8       |
| cryptography                  | 5.0.6       | 4,317.6     |
| et_xmlfile                    | 2.0         | 17.6        |
| idna                          | 3.10        | 68.8        |
| msal                          | 1.33.0      | 114.1       |
| numpy                         | 1.26.4      | 17,813.4    |
| Office365_REST_Python_Client  | 2.6.2       | 1,305.8     |
| openpyxl                      | 1.5         | 245         |
| pandas                        | 2.31        | 12,053.1    |
| pyasn1                        | 0.6.1       | 81.2        |
| pycparser                     | 2.22        | 114.8       |
| PyJWT                         | 2.101       | 22.5        |
| python_dateutil               | 2.8.0.post0 | 224.5       |
| pytz                          | 2025.2      | 997.3       |
| requests                      | 2.3.2       | 99.3        |
| ~~rsa~~                       | ~~9.91~~    | ~~33.9~~    |
| ~~rsa_python~~                | ~~0.1.1~~   | ~~3.3~~     |
| six                           | 1.17.0      | 10.8        |
| typing_extensions             | 4.14.1      | 42.9        |
| urllib3                       | 2.5.0       | 126.8       |

---

## 4. How the Automation Works

1. **Script logs in to SharePoint** using Azure credentials & certificate.
2. **Downloads all monthly service files** from the input folder.
3. **Processes files:** Converts bandwidth units, extracts months, cleans data.
4. **Merges all results** into one Excel report.
5. **Deletes any previous output report** to avoid duplication.
6. **Uploads the new report** to the output folder in SharePoint.
7. **(Optional) Triggers Power BI refresh** to update reports.

---

## 5. How to Run the Automation

- Go to **Azure Portal > Automation Account > Runbooks**.
- Select your Python Runbook (e.g. `connectivityProductReport`).
- Click **Start** to run manually, or schedule (see below).
- Check output logs for progress and any errors.

---

## 6. Input File Naming Requirements

**There is no strict filename requirement for input files, but for best results:**

- **Always start input filenames with the month and year in the format `YYYY-MM`.**
    - Example: `2025-09_MyServiceData.xlsx`
    - Example: `2025-09.csv`
    - Example: `2025-09_SCON_Report.csv`
- Only files ending with `.csv` or `.xlsx` in the input folder are processed.
- If the filename does not start with `YYYY-MM`, the report's "Month" column will show `"Unknown"` for that file.

**Required columns inside each input file:**
- `"SCON: Service Name"`
- `"SCON: Bandwidth"`

**Why this is important:**  
The script automatically extracts the month from the filename. This helps organize and filter results in the final report.

---

## 7. Output File Name – Important for Power BI

**Keep the output file name (set by `OUTPUT_FILENAME` variable) the same, unless you intentionally update your Power BI setup.**

- **Why?** Power BI is set up to refresh its data from the specific Excel file in the SharePoint output folder. If you change the output file name, Power BI will not find the new file and refresh will fail.
- **How to set this:**  
  - In Azure Automation, go to **Assets > Variables**.
  - The variable `OUTPUT_FILENAME` should be set (for example) as `Final_processed_data_all_months.xlsx`.
  - Do **not** change this filename unless you also update the connection in Power BI.

### Power BI Scheduled Refresh Setup

1. **Connect Power BI to the SharePoint folder and output file:**
   - Use "Get Data" > "SharePoint Folder" or "SharePoint Online List" in Power BI Desktop.
   - Filter for your output folder and file name.
   - Load the table from your output Excel file.

2. **Publish the Power BI report to Power BI Service.**

3. **Set up scheduled refresh:**
   - In the Power BI Service, go to your dataset > "Scheduled refresh".
   - Enter refresh credentials (must have access to SharePoint).
   - Choose refresh frequency (e.g. daily, after runbook execution).

4. **Verify refresh:**
   - After your runbook runs and uploads the new file, Power BI will automatically update with the latest data.

**Tip:**  
If you change the output file name (in the script or variable), you must update the dataset source in Power BI to point to the new file.

---

## 8. Troubleshooting & Common Questions

- **Missing input files:** Make sure your files are uploaded to the SharePoint `Input` library.
- **Script errors:** Read output logs for details. Common issues are missing columns or wrong file formats.
- **Power BI not updating:** Check the connection to the SharePoint output file and refresh settings. Verify the filename and folder match.

---

## 9. How to Change Input/Output Locations

- Go to **Azure Automation > Assets > Variables**.
- Update `INPUT_LIBRARY` or `OUTPUT_LIBRARY` to the new SharePoint folder path.
- Update `OUTPUT_FILENAME` if you want a new report name (remember to update Power BI as well).

---

## 10. How to Schedule the Runbook

- In **Azure Automation Account**, open your Runbook.
- Click **Schedules** > **Add a schedule**.
- Set up time and frequency (e.g. monthly).
- Link the schedule to your Runbook.

---

## 11. Glossary

- **Runbook:** An automated script run by Azure Automation.
- **SharePoint Library:** A folder in SharePoint for documents.
- **Power BI:** Tool for data visualization and reporting.
- **Asset:** Secure stored variable or certificate in Azure Automation.
- **Bandwidth:** The speed in Kbit/s, Mbit/s, or Gbit/s processed by the script.

---

## 12. Contact & Support

- For help, contact your IT/cloud administrator or refer to Azure and SharePoint documentation.
- If new locations or runbooks are created, update the variables as described above.

---

**You do not need advanced technical skills to run or update this project.  
Just follow the steps in this guide and use the Azure Portal’s interface for changes.**
