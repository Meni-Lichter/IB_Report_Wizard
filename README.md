# IB Report Wizard

A Python-based desktop application that automates the process of merging, filtering, and enriching Installed Base (IB) reports from multiple data sources.

## 📋 Overview

The IB Report Wizard streamlines the creation of comprehensive installed base reports by:
- Consolidating data from 5 different source files
- Applying intelligent filters and data cleaning
- Enriching data with information from multiple systems (HP, SAP MP1, MBP)
- Automatically assigning Field Service Engineers (FSE) based on geography
- Generating timestamped Excel reports with summary sheets

## ✨ Key Features

### Data Integration
- **Multi-Source Merging**: Combines data from Avnet, HP, SAP MP1, MBP, and Target IB Products reports
- **Smart Column Matching**: User-selectable column mapping with visual configuration
- **Data Cleaning**: Automatic normalization of:
  - 12NC codes (12-digit standardization with zero-padding)
  - OA (Order Acknowledgment) Numbers
  - Serial Numbers

### Filtering & Processing
- **Date Range Filtering**: Filter Avnet report by year and month
- **Product Filtering**: Keep only records matching Target IB Products list
- **Multi-Column Lookup**: Bring in multiple related columns from each data source
- **Duplicate Handling**: Intelligent handling of multiple matches per key

### User Interface
- **Wizard-Style UI**: Step-by-step guided configuration
- **Visual Column Selection**: Pick & reorder columns with drag-and-drop style interface
- **Custom Field Renaming**: Rename output columns before generating the report
- **Progress Tracking**: Real-time status updates during processing

### Output Features
- **Multi-Sheet Excel Output**: 
  - Final Report (consolidated data)
  - Summary (metrics and row counts)
  - Configuration (complete settings used)
- **Timestamped Results**: Each run creates a unique folder with timestamp
- **Detailed Logging**: Complete log file for troubleshooting
- **Auto-Open**: Results folder opens automatically upon completion

## 🚀 Getting Started

### Prerequisites

```bash
Python 3.8 or higher
```

### Required Libraries

```bash
pip install pandas openpyxl xlrd xlsxwriter python-dateutil
```

### Installation

1. Clone or download this repository
2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
3. Run the application:
   ```bash
   python IB_Report_Wizard.py
   ```

## 📖 Usage Guide

### Step 1: File Selection
The wizard will prompt you to select 5 files in order:
1. **Avnet Report** (primary/base report)
2. **HP Report** (for technical information)
3. **SAP MP1 Report** (for line item data)
4. **MBP Report** (for material and country information)
5. **Target IB Products List** (filter criteria)

**Supported Formats**: CSV, XLSX, XLSM, XLS, XLSB

### Step 2: Field Configuration
Configure the data processing rules:

#### Avnet Report Options
- **Columns to Keep**: Select which columns to include in the final output
- **Date Filter**: Enable/disable date filtering by year and month
- **Product Filter**: Enable/disable filtering by Target IB Products values

#### Data Enrichment Settings
Configure lookups for each external data source:

**HP Report Lookup**
- Match key in base report (e.g., SerialNo)
- Match key in HP report (e.g., SerialNumber)
- Column to bring (e.g., TechInfo_PrimMACAddr)

**SAP MP1 Lookup**
- Match key in base report (e.g., OA Number)
- Match key in MP1 report (e.g., SD Document)
- Column to bring (e.g., Item (SD))

**MBP Report Lookup**
- Match key in base report (e.g., OA Number)
- Match key in MBP report (e.g., SSD Sales Order)
- Multiple columns to bring (e.g., Material, Serial Number, Country)

#### FSE Assignment
Configure Field Service Engineer assignments by country:
- **Country Column**: Which column contains country codes
- **Primary FSE (US/CA)**: Names for primary coverage
- **Secondary FSE (US/CA)**: Names for backup coverage

### Step 3: Column Renaming
Rename the columns that will be brought in from external sources to create clearer output headers.

### Step 4: Processing
The wizard will:
1. Validate all input files are not locked/open
2. Load and clean all data sources
3. Apply filters
4. Perform data lookups and enrichment
5. Add FSE columns
6. Generate Excel output with multiple sheets

### Output Structure

```
Results_MM-DD-YYYY__HH-MM-SS/
├── Final_Report_MM-DD-YYYY__HH-MM-SS.xlsx
│   ├── Final Report (consolidated data)
│   ├── Summary (metrics and counts)
│   └── Configuration (settings used)
└── log_MM-DD-YYYY__HH-MM-SS.txt
```

## 🔧 Technical Details

### Data Cleaning Rules

**12NC Normalization**
- Removes hyphens and whitespace
- Strips to digits only
- Zero-pads to exactly 12 digits
- Validates final format

**OA Number Normalization**
- Removes hyphens and whitespace
- Keeps digits only

**Serial Number Normalization**
- Removes hyphens and whitespace
- Preserves alphanumeric characters

### Merge Behavior
- **Block Expansion Prevention**: Base rows are filled only once, with multiple matches shown in subsequent rows
- **All Matches Preserved**: All matching records from lookup tables are included
- **Non-Destructive**: Original data integrity maintained with optional fallback to CSV

### File Lock Protection
The application checks if input files are open/locked before processing to prevent data corruption or read errors.

## 📊 Configuration Options

The application uses a default configuration that can be customized through the UI:

### Default Settings
- **Date Filter**: Enabled, starting from January 2025
- **Product Filter**: Enabled
- **HP Lookup**: SerialNo → SerialNumber → TechInfo_PrimMACAddr (renamed to TechID)
- **MP1 Lookup**: OA Number → SD Document → Item (SD) (renamed to Line)
- **MBP Lookup**: OA Number → SSD Sales Order → Material, Serial Number, Country (renamed to 6N, SN, Country)
- **FSE Assignments**:
  - US Primary: Shane Zundel
  - US Secondary: Gregory Gorring
  - CA Primary & Secondary: Ben Knappett

## 🛡️ Error Handling

The application includes comprehensive error handling for:
- Missing columns
- File format issues
- Locked/open files
- Empty datasets
- Invalid date formats
- Duplicate column names
- Data type mismatches

All errors are logged to the timestamped log file in the results folder.

## 🔍 Troubleshooting

### Common Issues

**"File appears locked/open"**
- Close the file in Excel or any other application
- Ensure no other process is accessing the file

**"Missing required column"**
- Verify the column name exactly matches (including spaces/capitalization)
- Check that you're selecting the correct file type
- Ensure the file contains data on the first worksheet

**"Empty after filtering"**
- Check your date filter settings
- Verify Target IB Products list contains matching values
- Review the log file for specific filter results

**Excel save fails**
- Application will automatically fall back to CSV format
- Check available disk space
- Verify you have write permissions to the output folder

## 📝 Metrics & Reporting

The Summary sheet includes:
- Timestamp of run
- All input file names
- Raw row counts for each input file
- Row count after filters applied
- Match counts for each enrichment lookup (non-null values)

## 🏗️ Architecture

### Components
- **Utility Functions**: Data loading, cleaning, type coercion
- **Custom Widgets**: ScrollFrame, PickAndOrder list selector
- **Main Pipeline**: Sequential processing with checkpoints
- **Logging System**: File-based logging with timestamps

### Processing Flow
```
File Selection → Configuration UI → Validation → 
Data Loading → Cleaning → Filtering → 
Base Building → Enrichment → FSE Assignment → 
Excel Export → Auto-Open Results
```

## 📦 Build Information

The project includes pre-built executable distributions created with PyInstaller:
- **build_dist/**: Contains the compiled Windows executable
- **build_spec/**: PyInstaller specification files
- **build_work/**: Intermediate build artifacts

## 🎯 Use Cases

- **IT Asset Management**: Track installed hardware across customer sites
- **Service Planning**: Assign field engineers based on geography
- **Compliance Reporting**: Generate audit trails with complete data lineage
- **Data Consolidation**: Merge multiple SAP/ERP exports into unified reports

## 💡 Tips for Best Results

1. **Use the first worksheet**: Ensure data is on the first sheet of Excel workbooks
2. **Close files before processing**: All input files must be closed
3. **Consistent date formats**: Use standard date formats in the Avnet report
4. **Clean product codes**: Ensure 12NC codes are numeric in Target IB Products list
5. **Back up original data**: Keep copies of source files before processing

## ✉️ Support

For issues or questions:
1. Check the timestamped log file in the results folder
2. Review the Configuration sheet in the output Excel file
3. Verify all input files have the expected column headers
4. Contact your IT support team or application administrator

---

**Last Updated**: 2026  
**Python Version**: 3.12+  
**GUI Framework**: tkinter
