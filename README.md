# Excel Merger Tool

A Python utility that merges multiple Excel files containing 'expressreport' worksheets into a single formatted Excel file.

## 🚀 Features

- **Automatic File Detection**: Scans the current directory for all `.xlsx` files
- **Worksheet-Specific Merging**: Specifically looks for and merges 'expressreport' worksheets
- **Professional Formatting**: Applies styled headers with:
  - Bold text
  - Gray background (#6F6F6F)
  - White font color
  - Centered alignment
  - Border formatting
- **Auto-Column Sizing**: Automatically adjusts column widths based on content
- **Error Handling**: Robust error handling for missing worksheets, file permissions, and memory issues
- **Progress Reporting**: Detailed console output showing merge progress

## 📋 Requirements

- Python 3.6+
- pandas
- xlsxwriter

## 🔧 Installation

1. **Clone or download** this repository
2. **Install required dependencies**:
   ```bash
   pip install pandas xlsxwriter
   ```

## 📖 Usage

### Basic Usage

1. Place the `excel_merder.py` script in the folder containing your Excel files
2. Ensure your Excel files contain a worksheet named 'expressreport'
3. Run the script:
   ```bash
   python excel_merder.py
   ```

The merged file will be created as `merge File.xlsx` in the same directory.

### Advanced Usage

You can modify the script to customize:
- Input folder path
- Output file name
- Worksheet name to merge
- Header formatting styles

```python
# Example customization
input_folder = "path/to/your/excel/files"
output_file = "custom_merged_file.xlsx"
merge_excel_files(input_folder, output_file)
```

## 📁 File Structure

```
your-project-folder/
├── excel_merder.py          # Main script
├── README.md               # This file
├── file1.xlsx             # Excel file with 'expressreport' sheet
├── file2.xlsx             # Excel file with 'expressreport' sheet
├── file3.xlsx             # Excel file with 'expressreport' sheet
└── merge File.xlsx        # Generated merged output
```

## ⚙️ How It Works

1. **File Discovery**: The script scans the current directory for all `.xlsx` files
2. **Data Extraction**: Reads the 'expressreport' worksheet from each file
3. **Data Consolidation**: Combines all data using pandas concatenation
4. **Formatting**: Applies professional styling to the header row
5. **Output**: Saves the merged data to a new Excel file with formatting

## 🛠️ Function Reference

### `merge_excel_files(input_folder, output_file)`

Merges Excel files from the specified folder into a single output file.

**Parameters:**
- `input_folder` (str): Path to the folder containing Excel files
- `output_file` (str): Path for the output merged file

**Returns:**
- None (creates output file and prints status messages)

## 🚨 Error Handling

The script handles various error scenarios:

- **Missing Worksheets**: Skips files that don't contain 'expressreport' worksheet
- **File Permission Errors**: Alerts if output file is open in another application
- **Memory Errors**: Handles large file merging issues
- **General Exceptions**: Catches and reports unexpected errors

## 📊 Example Output

```
███████╗██╗  ██╗ ██████╗███████╗██╗     ███╗   ███╗███████╗██████╗  ██████╗ ███████╗██████╗
██╔════╝╚██╗██╔╝██╔════╝██╔════╝██║     ████╗ ████║██╔════╝██╔══██╗██╔═══██╗██╔════╝██╔══██╗
█████╗   ╚███╔╝ ██║     █████╗  ██║     ██╔████╔██║█████╗  ██████╔╝██║   ██║█████╗  ██████╔╝
██╔══╝   ██╔██╗ ██║     ██╔══╝  ██║     ██║╚██╔╝██║██╔══╝  ██╔══██╗██║   ██║██╔══╝  ██╔══██╗
███████╗██╔╝ ██╗╚██████╗███████╗███████╗██║ ╚═╝ ██║███████╗██║  ██║╚██████╔╝███████╗██║  ██║
╚══════╝╚═╝  ╚═╝ ╚═════╝╚══════╝╚══════╝╚═╝     ╚═╝╚══════╝╚═╝  ╚═╝ ╚═════╝ ╚══════╝╚═╝  ╚═╝

Script running in: C:\Your\Current\Directory
------------------------------------------------------------
Found 3 Excel files in 'C:\Your\Current\Directory'
Reading 'ExpressReport' from: file1.xlsx
  Successfully read 150 rows.
Reading 'ExpressReport' from: file2.xlsx
  Successfully read 200 rows.
Reading 'ExpressReport' from: file3.xlsx
  Successfully read 175 rows.

Starting merge process...
Successfully merged 525 total rows from all files.
Attempting to save and format the file as 'merge File.xlsx'...

Checking if file was created...
Success! Output file created: C:\Your\Current\Directory\merge File.xlsx
File size: 2.34 MB
```

## 🔍 Troubleshooting

### Common Issues

1. **"No Excel files found"**
   - Ensure `.xlsx` files are in the same directory as the script
   - Check file extensions are exactly `.xlsx`

2. **"Worksheet 'expressreport' not found"**
   - Verify worksheet names in your Excel files
   - Note: worksheet names are case-sensitive

3. **"Permission denied"**
   - Close the output file if it's open in Excel
   - Ensure you have write permissions in the directory

4. **Memory errors with large files**
   - Process fewer files at once
   - Consider splitting large Excel files

## 🤝 Contributing

Feel free to submit issues, feature requests, or pull requests to improve this tool.

## 📄 License

This project is open source and available under the [MIT License](LICENSE).

## 📧 Support

If you encounter any issues or have questions, please create an issue in the repository or contact the maintainer.
