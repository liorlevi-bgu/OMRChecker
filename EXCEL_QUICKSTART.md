# Excel Integration Quick Start Guide - מדריך התחלה מהיר לשילוב אקסל

## Overview - סקירה

This implementation provides a complete Excel add-in solution for OMRChecker that automatically looks up student names based on their ID numbers. The system reads an ID column from Excel, searches a student database, and fills in the corresponding names.

המימוש הזה מספק פתרון שלם לתוסף אקסל עבור OMRChecker שמחפש אוטומטית שמות סטודנטים על בסיס מספרי תעודת הזהות שלהם. המערכת קוראת עמודת תעודות זהות מאקסל, מחפשת במסד נתונים של סטודנטים, וממלאת את השמות המתאימים.

## Quick Setup - הגדרה מהירה

### 1. Create Sample Data - יצירת נתוני דוגמה

```bash
python excel_lookup_tool.py --create-sample
```

This creates:
- `sample_students.xlsx` - Excel file with sample student IDs
- `student_database.csv` - Database with ID-to-name mappings

### 2. Process Excel File - עיבוד קובץ אקסל

```bash
# English interface
python excel_lookup_tool.py sample_students.xlsx

# Hebrew interface  
python excel_lookup_tool.py sample_students.xlsx --hebrew
```

### 3. View Results - צפייה בתוצאות

The processed file will be saved as `sample_students_with_names.xlsx` with names filled in.

## Excel Button Integration - שילוב כפתור באקסל

### Method 1: VBA Button (Recommended)

1. **Open Excel and enable macros**
2. **Press Alt+F11 to open VBA editor**
3. **Insert → Module**
4. **Copy code from `excel_vba_code.vba`**
5. **Update the Python path:**
   ```vba
   Const PYTHON_SCRIPT_PATH As String = "C:\Path\To\OMRChecker\excel_lookup_tool.py"
   ```
6. **Insert a button in Excel:**
   - Insert → Shapes → Button
   - Assign macro: `LookupStudentNames`

### Method 2: Direct Command Line

Create a batch file that Excel can run:

```batch
@echo off
cd "C:\Path\To\OMRChecker"
python excel_lookup_tool.py "%1" --hebrew
pause
```

## Example Workflow - דוגמת תהליך עבודה

### Input Excel File:
```
| ID        | Name | Course  | Score |
|-----------|------|---------|-------|
| 123456789 |      | Math    | 85    |
| 987654321 |      | Science | 92    |
| 200300400 |      | English | 78    |
```

### After Processing:
```
| ID        | Name           | Course  | Score |
|-----------|----------------|---------|-------|
| 123456789 | יוחנן כהן      | Math    | 85    |
| 987654321 | שרה לוי        | Science | 92    |
| 200300400 | אסתר גולדשטיין | English | 78    |
```

## Custom Database - מסד נתונים מותאם

### Create Custom Database:

```python
from student_database import StudentDatabase

# Create custom database
db = StudentDatabase("my_students.csv")
db.add_student("111111111", "אליס כהן")
db.add_student("222222222", "בוב לוי") 
db.add_student("333333333", "גמליאל דוד")
db.save_database()
```

### Use Custom Database:
```bash
python excel_lookup_tool.py students.xlsx --database my_students.csv
```

## Advanced Features - תכונות מתקדמות

### Custom Column Names:
```bash
python excel_lookup_tool.py file.xlsx --id-col "תעודת זהות" --name-col "שם מלא"
```

### Specific Worksheet:
```bash
python excel_lookup_tool.py file.xlsx --sheet "Sheet2"
```

### Quiet Mode:
```bash
python excel_lookup_tool.py file.xlsx --quiet
```

## Troubleshooting - פתרון בעיות

### Common Issues:

1. **"Module not found" error:**
   ```bash
   pip install pandas openpyxl
   ```

2. **Hebrew display issues:**
   - Save Excel as UTF-8
   - Ensure database CSV is UTF-8 encoded

3. **VBA macro disabled:**
   - Enable macros in Excel settings
   - Check macro security settings

4. **Column not found:**
   - Verify column names match exactly
   - Use `--id-col` and `--name-col` parameters

### Debug Mode:

```bash
# Run with verbose output
python excel_lookup_tool.py file.xlsx --hebrew

# Test with demo data
python demo_excel_integration.py
```

## Integration with OMRChecker - שילוב עם OMRChecker

This Excel integration complements the main OMRChecker functionality:

1. **Scan OMR sheets** → Extract student IDs
2. **Use Excel integration** → Fill in student names  
3. **Process with OMRChecker** → Grade responses

### Workflow Example:
```bash
# 1. Process OMR scans (existing OMRChecker)
python main.py -i scanned_sheets/

# 2. Add names to results Excel file
python excel_lookup_tool.py outputs/Results_*.csv --hebrew

# 3. Review completed results with names
```

## Support - תמיכה

For issues or questions:
- Check troubleshooting section above
- Ensure all dependencies are installed  
- Test with sample data first
- Verify file paths and permissions

Need help? The demo script shows the complete workflow:
```bash
python demo_excel_integration.py
```