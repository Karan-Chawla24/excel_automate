"""
Excel Data Cleaning Automation Tool

This tool provides automated data cleaning functionality for Excel files including:
- Removing duplicate rows
- Trimming extra spaces from text cells
- Standardizing date formats to YYYY-MM-DD
- Converting column headers to lowercase with underscores
- Handling missing values (0 for numeric, "N/A" for text)
- Saving cleaned files with timestamp
"""

import pandas as pd
import numpy as np
import sys
import os
from datetime import datetime
import re
from PyQt5.QtWidgets import (QApplication, QMainWindow, QVBoxLayout, QHBoxLayout, 
                             QPushButton, QLabel, QFileDialog, QMessageBox, QWidget,
                             QProgressBar, QTextEdit)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont


class DataCleaningWorker(QThread):
    """Worker thread for data cleaning operations to prevent UI freezing"""
    progress = pyqtSignal(str)
    finished = pyqtSignal(str, bool)
    
    def __init__(self, file_path):
        super().__init__()
        self.file_path = file_path
    
    def run(self):
        try:
            result_path = self.clean_excel_data(self.file_path)
            self.finished.emit(result_path, True)
        except Exception as e:
            self.finished.emit(str(e), False)
    
    def clean_excel_data(self, file_path):
        """
        Main data cleaning function that processes Excel files
        """
        self.progress.emit("Loading Excel file...")
        
        # Read the Excel file
        df = pd.read_excel(file_path)
        original_rows = len(df)
        
        self.progress.emit(f"Loaded {original_rows} rows. Starting data cleaning...")
        
        # 1. Remove duplicate rows
        self.progress.emit("Removing duplicate rows...")
        df = df.drop_duplicates()
        duplicates_removed = original_rows - len(df)
        
        # 2. Trim extra spaces from text cells
        self.progress.emit("Trimming extra spaces from text cells...")
        for col in df.columns:
            if df[col].dtype == 'object':  # Text columns
                df[col] = df[col].astype(str).str.strip()
        
        # 3. Convert column headers to lowercase with underscores
        self.progress.emit("Standardizing column headers...")
        new_columns = []
        for col in df.columns:
            # Convert to lowercase and replace spaces/special chars with underscores
            new_col = re.sub(r'[^a-zA-Z0-9]', '_', str(col).lower())
            # Remove multiple consecutive underscores
            new_col = re.sub(r'_+', '_', new_col)
            # Remove leading/trailing underscores
            new_col = new_col.strip('_')
            new_columns.append(new_col)
        
        df.columns = new_columns
        
        # 4. Standardize date formats to YYYY-MM-DD
        self.progress.emit("Standardizing date formats...")
        date_columns_converted = 0
        for col in df.columns:
            # Try to detect and convert date columns
            if df[col].dtype == 'object':
                # Sample a few non-null values to check if they might be dates
                sample_values = df[col].dropna().head(10)
                if len(sample_values) > 0:
                    try:
                        # Try to parse as dates
                        pd.to_datetime(sample_values, errors='raise')
                        # If successful, convert the entire column
                        df[col] = pd.to_datetime(df[col], errors='coerce').dt.strftime('%Y-%m-%d')
                        date_columns_converted += 1
                    except:
                        # Not a date column, continue
                        pass
        
        # 5. Handle missing values
        self.progress.emit("Handling missing values...")
        missing_handled = 0
        for col in df.columns:
            if df[col].isnull().any():
                if pd.api.types.is_numeric_dtype(df[col]):
                    # Replace empty numeric cells with 0
                    df[col] = df[col].fillna(0)
                else:
                    # Replace empty text cells with "N/A"
                    df[col] = df[col].fillna("N/A")
                missing_handled += df[col].isnull().sum()
        
        # 6. Save the cleaned file with timestamp
        self.progress.emit("Saving cleaned file...")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"cleaned_output_{timestamp}.xlsx"
        output_path = os.path.join(os.path.dirname(file_path), output_filename)
        
        df.to_excel(output_path, index=False)
        
        # Create summary message
        summary = f"""Data cleaning completed successfully!

Original file: {os.path.basename(file_path)}
Cleaned file: {output_filename}

Summary of changes:
- Original rows: {original_rows}
- Final rows: {len(df)} (removed {duplicates_removed} duplicates)
- Date columns standardized: {date_columns_converted}
- Missing values handled: {missing_handled}
- Column headers standardized: {len(df.columns)}

File saved to: {output_path}"""
        
        self.progress.emit(summary)
        return output_path


class ExcelCleanerGUI(QMainWindow):
    """Main GUI application for Excel data cleaning"""
    
    def __init__(self):
        super().__init__()
        self.init_ui()
        self.worker = None
    
    def init_ui(self):
        """Initialize the user interface"""
        self.setWindowTitle("Excel Data Cleaning Automation Tool")
        self.setGeometry(100, 100, 600, 500)
        
        # Create central widget and layout
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)
        
        # Title
        title_label = QLabel("Excel Data Cleaning Automation Tool")
        title_label.setAlignment(Qt.AlignCenter)
        title_font = QFont()
        title_font.setPointSize(16)
        title_font.setBold(True)
        title_label.setFont(title_font)
        layout.addWidget(title_label)
        
        # Description
        desc_label = QLabel("""
This tool automatically cleans Excel data by:
• Removing duplicate rows
• Trimming extra spaces from text cells
• Standardizing date formats to YYYY-MM-DD
• Converting column headers to lowercase with underscores
• Handling missing values (0 for numeric, "N/A" for text)
• Saving cleaned files with timestamp
        """)
        desc_label.setWordWrap(True)
        layout.addWidget(desc_label)
        
        # File selection button
        self.select_button = QPushButton("Select Excel File to Clean")
        self.select_button.clicked.connect(self.select_file)
        layout.addWidget(self.select_button)
        
        # Selected file label
        self.file_label = QLabel("No file selected")
        self.file_label.setStyleSheet("color: gray; font-style: italic;")
        layout.addWidget(self.file_label)
        
        # Clean button
        self.clean_button = QPushButton("Clean Data")
        self.clean_button.clicked.connect(self.clean_data)
        self.clean_button.setEnabled(False)
        layout.addWidget(self.clean_button)
        
        # Progress text area
        self.progress_text = QTextEdit()
        self.progress_text.setMaximumHeight(200)
        self.progress_text.setReadOnly(True)
        layout.addWidget(self.progress_text)
        
        # Status label
        self.status_label = QLabel("Ready")
        layout.addWidget(self.status_label)
        
        self.selected_file = None
    
    def select_file(self):
        """Open file dialog to select Excel file"""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Excel File",
            "",
            "Excel Files (*.xlsx *.xls);;All Files (*)"
        )
        
        if file_path:
            self.selected_file = file_path
            self.file_label.setText(f"Selected: {os.path.basename(file_path)}")
            self.file_label.setStyleSheet("color: green;")
            self.clean_button.setEnabled(True)
            self.progress_text.clear()
            self.status_label.setText("File selected - Ready to clean")
    
    def clean_data(self):
        """Start the data cleaning process"""
        if not self.selected_file:
            QMessageBox.warning(self, "Warning", "Please select an Excel file first.")
            return
        
        # Disable buttons during processing
        self.clean_button.setEnabled(False)
        self.select_button.setEnabled(False)
        self.status_label.setText("Processing...")
        self.progress_text.clear()
        
        # Start worker thread
        self.worker = DataCleaningWorker(self.selected_file)
        self.worker.progress.connect(self.update_progress)
        self.worker.finished.connect(self.cleaning_finished)
        self.worker.start()
    
    def update_progress(self, message):
        """Update progress text area"""
        self.progress_text.append(message)
        self.progress_text.ensureCursorVisible()
    
    def cleaning_finished(self, result, success):
        """Handle completion of data cleaning"""
        # Re-enable buttons
        self.clean_button.setEnabled(True)
        self.select_button.setEnabled(True)
        
        if success:
            self.status_label.setText("Cleaning completed successfully!")
            QMessageBox.information(
                self,
                "Success",
                "Data cleaning completed successfully!\n\n" + 
                "Check the progress area for detailed results."
            )
        else:
            self.status_label.setText("Error occurred during cleaning")
            QMessageBox.critical(
                self,
                "Error",
                f"An error occurred during data cleaning:\n\n{result}"
            )


def main():
    """Main function to run the application"""
    app = QApplication(sys.argv)
    
    # Set application style
    app.setStyle('Fusion')
    
    # Create and show the main window
    window = ExcelCleanerGUI()
    window.show()
    
    # Run the application
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()