# Crear Honorario Esperado

## Overview

This project creates the expected honorarios file for each promoter using Python. It reads the original honorarios input file, cleans the data, transforms the structure, and generates a final output file ready for validation and reporting.

## Business Problem

The expected honorarios file is important for comparing what should be paid against actual payment information. However, the original files may have different formats, missing folders, missing files, or values that need to be cleaned before they can be used.

This project automates that process and creates a standardized output.

## Tools Used

- Python
- pandas
- pathlib
- openpyxl
- Excel files

## What I Did

- Created a Python method to process expected honorarios by promoter
- Built dynamic input and output paths
- Checked if the input folder exists
- Created the output folder when needed
- Validated if the source Excel file exists
- Cleaned text, numeric, and date columns
- Created a `periodo_corte` field using start and end cutoff dates
- Avoided date formatting problems with unnecessary time values
- Generated an empty output with headers if the source file was missing

## Main Features

- Dynamic processing by promoter
- Automatic folder creation
- Missing file handling
- Date cleaning and formatting
- Numeric value conversion
- Standardized Excel output
- Empty file generation when no source data exists

## Example Output

The project creates a file similar to:

```text
Honorario esperado.xlsx
