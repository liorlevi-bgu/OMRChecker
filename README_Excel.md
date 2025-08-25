# Excel Integration for OMRChecker - תוסף אקסל עבור OMRChecker

## Overview - סקירה כללית

This module provides Excel integration for OMRChecker, allowing automatic lookup of student names based on their ID numbers. The system can read an Excel column containing student IDs, look them up in a database, and fill in the corresponding names.

המודול הזה מספק שילוב עם אקסל עבור OMRChecker, המאפשר חיפוש אוטומטי של שמות סטודנטים על בסיס מספרי תעודת הזהות שלהם. המערכת יכולה לקרוא עמודת אקסל המכילה תעודות זהות של סטודנטים, לחפש אותן במסד נתונים, ולמלא את השמות המתאימים.

## Features - תכונות

- ✅ Read student IDs from Excel columns / קריאת תעודות זהות מעמודות אקסל
- ✅ Automatic name lookup from database / חיפוש אוטומטי של שמות ממסד נתונים
- ✅ Support for Hebrew names / תמיכה בשמות עבריים
- ✅ Excel add-in compatibility / תאימות עם תוסף אקסל
- ✅ Command-line interface / ממשק שורת פקודה
- ✅ VBA integration / שילוב VBA
- ✅ Sample data generation / יצירת נתונים לדוגמה

## Quick Start - התחלה מהירה

### 1. Setup Database - הגדרת מסד נתונים

```bash
# Create sample database
python excel_lookup_tool.py --create-database

# Or create sample Excel file with database
python excel_lookup_tool.py --create-sample
```

### 2. Process Excel File - עיבוד קובץ אקסל

```bash
# Basic usage
python excel_lookup_tool.py students.xlsx

# With Hebrew output
python excel_lookup_tool.py students.xlsx --hebrew

# Specify columns
python excel_lookup_tool.py students.xlsx --id-col "תעודת זהות" --name-col "שם"
```

### 3. Excel VBA Integration - שילוב VBA באקסל

1. Open Excel and press `Alt+F11` to open VBA editor
2. Insert a new module (`Insert > Module`)
3. Copy the code from `excel_vba_code.vba`
4. Update the `PYTHON_SCRIPT_PATH` constant
5. Add a button and assign the `LookupStudentNames` macro

## File Structure - מבנה קבצים

```
OMRChecker/
├── student_database.py      # Student database management
├── excel_integration.py     # Excel file processing
├── excel_lookup_tool.py     # Command-line interface
├── excel_vba_code.vba       # VBA code for Excel
├── vba_integration.py       # VBA-Python interface
├── student_database.csv     # Student database (auto-generated)
└── README_Excel.md          # This documentation
```

## Database Format - פורמט מסד נתונים

The student database is stored in CSV format with two columns:

```csv
id,name
123456789,יוחנן כהן
987654321,שרה לוי
111222333,דוד ישראלי
```

מסד הנתונים של הסטודנטים נשמר בפורמט CSV עם שתי עמודות:
- `id`: תעודת זהות
- `name`: שם הסטודנט

## Excel File Format - פורמט קובץ אקסל

Your Excel file should have columns for:
- Student IDs (can be named "ID", "תעודת זהות", etc.)
- Names (can be named "Name", "שם", etc.)

Example:
```
| ID        | Name     | Score |
|-----------|----------|-------|
| 123456789 |          | 85    |
| 987654321 |          | 92    |
```

## Command Line Usage - שימוש בשורת פקודה

### Basic Commands - פקודות בסיסיות

```bash
# Show help
python excel_lookup_tool.py --help

# Process Excel file
python excel_lookup_tool.py students.xlsx

# Create sample files
python excel_lookup_tool.py --create-sample

# Use custom database
python excel_lookup_tool.py students.xlsx --database my_students.csv

# Hebrew interface
python excel_lookup_tool.py students.xlsx --hebrew
```

### Advanced Options - אפשרויות מתקדמות

```bash
# Specify worksheet
python excel_lookup_tool.py students.xlsx --sheet "Sheet2"

# Custom column names
python excel_lookup_tool.py students.xlsx --id-col "StudentID" --name-col "FullName"

# Quiet mode (minimal output)
python excel_lookup_tool.py students.xlsx --quiet
```

## VBA Integration - שילוב VBA

### Setup Steps - שלבי הגדרה

1. **Install Python and dependencies:**
   ```bash
   pip install pandas openpyxl
   ```

2. **Update VBA code paths:**
   ```vba
   Const PYTHON_SCRIPT_PATH As String = "C:\Path\To\OMRChecker\excel_lookup_tool.py"
   Const PYTHON_EXE_PATH As String = "python"
   ```

3. **Add VBA code to Excel:**
   - Open Excel
   - Press `Alt+F11`
   - Insert > Module
   - Paste code from `excel_vba_code.vba`

4. **Create button:**
   - Insert > Shapes > Button
   - Assign macro: `LookupStudentNames`

### VBA Functions - פונקציות VBA

- `LookupStudentNames()` - Main lookup function / פונקציה ראשית לחיפוש
- `LookupStudentNamesSimple()` - Simple cell-by-cell lookup / חיפוש פשוט תא אחר תא
- `SetupOMRDatabase()` - Database setup helper / עזרה להגדרת מסד נתונים

## API Reference - מדריך API

### StudentDatabase Class

```python
from student_database import StudentDatabase

# Initialize
db = StudentDatabase("students.csv")

# Lookup single name
name = db.lookup_name("123456789")

# Lookup multiple names
names = db.lookup_multiple_names(["123456789", "987654321"])

# Add student
db.add_student("555666777", "דוד לוי")
db.save_database()
```

### ExcelIntegrator Class

```python
from excel_integration import ExcelIntegrator

# Initialize
integrator = ExcelIntegrator("students.csv")

# Process Excel file
success, message = integrator.process_excel_file("students.xlsx")

# Create sample
integrator.create_sample_excel("sample.xlsx")
```

## Troubleshooting - פתרון בעיות

### Common Issues - בעיות נפוצות

1. **"Module not found" error:**
   ```bash
   pip install pandas openpyxl
   ```

2. **Hebrew text not displaying correctly:**
   - Ensure Excel file is saved with UTF-8 encoding
   - Check that database CSV uses UTF-8

3. **VBA permission errors:**
   - Enable macros in Excel
   - Check Python path in VBA code

4. **Database not found:**
   ```bash
   python excel_lookup_tool.py --create-database
   ```

### Error Messages - הודעות שגיאה

| Error | Solution |
|-------|----------|
| "Excel file not found" | Check file path |
| "Column 'ID' not found" | Verify column names |
| "Database file not found" | Run with `--create-database` |

## Configuration - הגדרות

### Database Configuration - הגדרות מסד נתונים

You can use different database formats:

```python
# CSV database
db = StudentDatabase("students.csv")

# JSON database  
db = StudentDatabase("students.json")
```

### Excel Configuration - הגדרות אקסל

Default column names can be customized:

```bash
# Hebrew column names
python excel_lookup_tool.py file.xlsx --id-col "תעודת זהות" --name-col "שם מלא"

# English column names
python excel_lookup_tool.py file.xlsx --id-col "StudentID" --name-col "FullName"
```

## Examples - דוגמאות

### Example 1: Basic Workflow

```bash
# 1. Create sample database and Excel file
python excel_lookup_tool.py --create-sample

# 2. Process the file
python excel_lookup_tool.py sample_students.xlsx

# 3. Check output file: sample_students_with_names.xlsx
```

### Example 2: Custom Database

```python
from student_database import StudentDatabase

# Create custom database
db = StudentDatabase("my_students.csv")
db.add_student("111111111", "אליס כהן")
db.add_student("222222222", "בוב לוי")
db.save_database()

# Use with Excel
python excel_lookup_tool.py students.xlsx --database my_students.csv
```

### Example 3: VBA Integration

```vba
' In Excel VBA
Sub ProcessStudents()
    ' This will call the Python script and process the current workbook
    LookupStudentNames
End Sub
```

## Support - תמיכה

For support and questions:
- Check the troubleshooting section
- Ensure all dependencies are installed
- Verify file paths and permissions
- Test with sample data first

עבור תמיכה ושאלות:
- בדוק את סעיף פתרון הבעיות
- וודא שכל התלויות מותקנות
- אמת נתיבי קבצים והרשאות
- בדוק תחילה עם נתוני דוגמה