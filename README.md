# Excel Data Cleaning Automation Tool

A Python-based GUI application for automated Excel data cleaning with comprehensive data processing capabilities.

## Features

- **Duplicate Removal**: Automatically removes duplicate rows from your Excel data
- **Text Cleaning**: Trims extra spaces from all text cells
- **Date Standardization**: Converts date formats to YYYY-MM-DD standard
- **Header Standardization**: Converts column headers to lowercase with underscores
- **Missing Value Handling**: 
  - Replaces empty numeric cells with 0
  - Replaces empty text cells with "N/A"
- **Timestamped Output**: Saves cleaned files with timestamp for version control
- **User-Friendly GUI**: PyQt-based interface with file selection dialog and progress tracking

## Installation

1. **Install Python** (3.7 or higher recommended)

2. **Install required packages**:
   ```bash
   pip install -r requirements.txt
   ```

   Or install individually:
   ```bash
   pip install pandas openpyxl PyQt5 numpy
   ```

## Usage

1. **Run the application**:
   ```bash
   python excel_data_cleaner.py
   ```

2. **Using the GUI**:
   - Click "Select Excel File to Clean" to choose your Excel file (.xlsx or .xls)
   - Click "Clean Data" to start the automated cleaning process
   - Monitor progress in the text area
   - A confirmation message will appear when cleaning is complete

3. **Output**:
   - Cleaned file will be saved in the same directory as the original file
   - Filename format: `cleaned_output_YYYYMMDD_HHMMSS.xlsx`
   - Progress area shows detailed summary of changes made

## Data Cleaning Process

The tool performs the following operations in sequence:

1. **Load Excel File**: Reads the selected Excel file using pandas
2. **Remove Duplicates**: Identifies and removes duplicate rows
3. **Trim Spaces**: Removes leading/trailing spaces from text cells
4. **Standardize Headers**: Converts column names to lowercase_with_underscores format
5. **Date Formatting**: Detects and converts date columns to YYYY-MM-DD format
6. **Handle Missing Values**: Fills empty cells based on data type
7. **Save Results**: Exports cleaned data with timestamp

## File Support

- **Input**: Excel files (.xlsx, .xls)
- **Output**: Excel files (.xlsx) with timestamp

## Requirements

- Python 3.7+
- pandas >= 1.5.0
- openpyxl >= 3.0.0
- PyQt5 >= 5.15.0
- numpy >= 1.21.0

## Future Enhancements

This is the first feature of a comprehensive Excel automation tool. Future features may include:
- Data validation and quality checks
- Advanced formatting options
- Batch processing capabilities
- Custom cleaning rules
- Data analysis and reporting features