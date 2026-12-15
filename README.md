# Automated Invoice Processing Bot (UiPath RPA)

An end-to-end Robotic Process Automation (RPA) workflow built in **UiPath Studio** that automates batch PDF invoice reading, structured field extraction using Regular Expressions (Regex), consolidated Excel report generation, and post-processing file management.

## Problem Statement
Finance and accounts teams spend significant manual effort opening individual PDF invoices, copying key billing fields into Excel spreadsheets, and tracking which files have already been processed. This workflow automates the entire pipeline to reduce processing time and eliminate manual transcription errors.

## Architecture & Workflow Design
The project follows a **modular workflow architecture** to separate orchestration from document parsing:

1. **Orchestrator (`Main.xaml`)**:
   - Initializes an in-memory `DataTable` (`dtInvoices`) with typed columns: `InvoiceNumber`, `InvoiceDate`, `VendorName`, and `TotalAmount`.
   - Iterates through all PDF invoices inside `Data/Input/` using **For Each File in Folder**.
   - Invokes the child workflow (`ExtractInvoiceData.xaml`) via **Invoke Workflow File**, passing the file path (`In` argument) and receiving extracted fields (`Out` arguments).
   - Appends each record to `dtInvoices` via **Add Data Row**.
   - Moves each processed PDF to `Data/Processed/` using **Move File** to prevent duplicate processing.
   - Exports the consolidated report to `Data/Output/Invoices.xlsx` via **Write Range Workbook** (with headers).

2. **Extraction Module (`ExtractInvoiceData.xaml`)**:
   - Reads raw text from digital PDFs using **Read PDF Text**.
   - Applies targeted **Regex** patterns via VB.NET expressions to isolate only the four required fields while ignoring extraneous layout elements (GSTIN, addresses, itemized tables, payment terms, notes).

## Project Structure
```text
Automated_Invoice_Processor/
├── Main.xaml                      # Main orchestration workflow
├── ExtractInvoiceData.xaml        # Modular PDF parsing & Regex workflow
├── project.json                   # UiPath dependencies & runtime config
└── Data/
    ├── Input/                     # Incoming unprocessed PDF invoices
    ├── Processed/                 # Sample processed invoices (Invoice1–5.pdf)
    └── Output/
        └── Invoices.xlsx          # Consolidated Excel summary report
