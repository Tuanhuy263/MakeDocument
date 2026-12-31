----
description: convert microsoft word documents (.docx) into pdf files. use when a user uploads, references, or requests conversion of a word document to pdf. handle single-file and batch conversions while preserving formatting, images, tables, page layout, headers, footers, and page numbering. create and return a pdf file as the final artifact.
-----
# Convert Word Documents to PDF
## Objective
Convert one or more .docx files into PDF format while preserving the original document layout as accurately as possible.

## Input
Accepted inputs:
    Uploaded .docx files
    File paths pointing to .docx documents
    Multiple .docx files for batch conversion
Output
    Generate:
        A PDF file for each source document
        Original filename with .pdf extension
        Example:
            Report.docx
                ↓
            Report.pdf
Workflow
    Verify the source file exists.
    Confirm the file extension is .docx.
    Convert the document to PDF.
    Validate that the PDF was created successfully.
    Return the generated PDF to the user.
    Preferred Conversion Method
    Use Microsoft Word automation when available.
    Example command:
        soffice --headless --convert-to pdf "<input.docx>" --outdir "<output_dir>"
    If Microsoft Word automation is unavailable, use LibreOffice headless conversion.

Validation Rules
    After conversion:
        Ensure PDF file exists.
        Ensure PDF file size is greater than zero.
        Ensure conversion completed without errors.
        Report any warnings encountered during conversion.
        Error Handling
        Invalid File
        If the input is not a .docx file:
        Stop processing.
        Explain the supported file types.
        Corrupted Document
    If the document cannot be opened:
        Report the failure.
        Include the error message if available.
        Conversion Failure
    If conversion fails:
        Return the conversion log.
        Suggest possible causes:
        Corrupted document
        Unsupported content
        Missing conversion tool
        Batch Processing
    When multiple documents are provided:
        Convert each document independently.
        Continue processing remaining files if one fails.
    Provide a summary report:
        Successful: 4
        Failed: 1
        Quality Requirements

Preserve:
    Fonts
    Images
    Tables
    Page breaks
    Headers and footers
    Margins
    Orientation
    Numbering
    Final Response
Always:
    Provide the generated PDF file    (s).
    Report conversion st    atus.
    List any warnings or unsupported elements.