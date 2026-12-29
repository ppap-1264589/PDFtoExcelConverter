[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

# Latest Update v0.3.1 -> v0.3.2

## Release Notes 29/12/2026: v0.3.2
- Dependency Update: Pinned PyMuPDF to version 1.27.2.3. This keeps the application build lightweight by excluding unnecessary AI features introduced in newer releases.

## Release Notes 09/10/2026: v0.3.1
- Fixed several issues when writing Vietnamese text from PDF files to Excel and CSV.
- Automatically removes unsupported or potentially problematic characters (such as null characters) from the converted output for improved compatibility.
- Fixed duplicate log messages in the console
- Fixed problem when temporary files remain after converting PDFs.

# PDF to Excel Converter

## Introduction

<img width="1248" height="622" alt="system" src="https://github.com/user-attachments/assets/118b0e61-bf36-4efd-bc90-3cc092d03fb4"/>

#

The pdf-to-excel-converter repository provides a web application designed to convert PDF documents into Excel spreadsheets. This application allows users to upload PDF files through a web interface and select specific conversion options, ultimately enabling them to download the processed data as an Excel file.

The core functionality of the application is centered around two primary extraction modes:

### All Text + Tables: 
This mode extracts all textual content and tabular data from the PDF and consolidates it into a single Excel worksheet. This process involves merging diverse data types into a coherent output.
### Tables Only: 
This mode focuses exclusively on identifying and extracting tabular data from the PDF. Each detected table is then organized into a separate sheet within the generated Excel workbook. This is particularly useful for PDFs where structured data in tables is the main interest.
Users interact with the application by navigating to the main page, where they can upload a PDF file and choose their preferred extraction mode. Upon submission, the application processes the PDF, extracts the relevant content, generates an Excel file, and then offers it for download. The web application handles the file upload, initiates the conversion process, and manages the delivery of the final Excel output. The overall architecture is built around a Flask web application, which orchestrates these operations. For more details on the web application's structure and workflow, see Flask Application Structure and Workflow.

# Architectural details

The application uses Flask to provide a local web interface for uploading PDF files and downloading converted results.

For PDF processing, `pdfplumber` detects table structures and cell boundaries, while PyMuPDF (imported as `fitz`) extracts text from the document and detected cells. `pandas` organizes table data, and `openpyxl` creates Excel workbooks. CSV and JSON files are generated using `pandas` and Python’s built-in `json` module.

The desktop launcher runs the Flask application with Waitress. When multiple files are converted, the application packages the results into a ZIP archive. The project does not use Tabula-py and does not currently perform OCR on scanned PDFs.

<img width="1683" height="530" alt="system details" src="https://github.com/user-attachments/assets/9d616c1a-fd21-4a8e-8345-d180943b303f" />

# Design / UI / Screenshot

<img width="690" height="700" alt="Screenshot 2026-07-04 030341" src="https://github.com/user-attachments/assets/783f7315-92e6-4288-ba89-385175bec40f" />


## Table of Contents

- [Latest Update v0.3.1 → v0.3.2](#latest-update-v031---v032)
  - [Release Notes 29/12/2026: v0.3.2](#release-notes-29122026-v032) 
  - [Release Notes 09/10/2026: v0.3.1](#release-notes-09102026-v031)
- [PDF to Excel Converter](#pdf-to-excel-converter)
  - [Introduction](#introduction)
  - [Architectural Details](#architectural-details)
- [Design / UI / Screenshot](#design--ui--screenshot)
- [Features](#features)
- [Installation for users](#installation-for-users)
- [Installation for developers](#installation-for-developers)
  - [Usage](#usage)
- [Acknowledgements](#acknowledgements)

## Features

- Convert entire PDF text content into Excel format.
- Extract tables from PDF pages and export them as separate sheets in Excel.
- Easy-to-use web interface for uploading PDF files.
- Supports multiple processing options for different user needs.
- Well-structured codebase for easy customization and extension.


## Installation for users:

You can download the ready-to-use executable file in latest [releases](https://github.com/ppap-1264589/PDFtoExcelConverter/releases)

## Installation for developers:

1. Clone the repository:

    ```bash
    git clone https://github.com/ppap-1264589/PDFtoExcelConverter.git
    ```

2. Navigate to the project directory:

    ```bash
    cd PDFtoExcelConverter/ConverterApp
    ```

3. Install dependencies:

    ```bash
    pip install -r requirements.txt
    ```

### Usage

1. Start the Flask server:

    ```bash
    python pdftoexcel.py
    ```

2. Open your web browser and navigate to http://localhost:5000.

3. Upload a PDF file using the provided form.

4. Choose the processing option:
    - All Text: Convert entire text content of the PDF into an Excel file.
    - Tables Only: Extract tables from the PDF and export them as separate sheets in Excel.

5. Click on the "Convert" button and wait for the conversion to complete.

6. Download the generated Excel file.

## Acknowledgements

- [Previous version by TsvetanG2](https://github.com/TsvetanG2/PDF-To-Excel-Converter)
- [pdfplumber](https://github.com/jsvine/pdfplumber)
- [pymupdf](https://github.com/pymupdf/pymupdf)
- [Flask](https://flask.palletsprojects.com/)

