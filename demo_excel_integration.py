#!/usr/bin/env python3
"""
Demo script for Excel Integration with OMRChecker

This script demonstrates the complete workflow for ID-to-name lookup
in Excel files using the OMRChecker Excel integration.

תסריט הדגמה לשילוב אקסל עם OMRChecker
"""

import os
import pandas as pd
from student_database import StudentDatabase
from excel_integration import ExcelIntegrator

def main():
    print("=== OMRChecker Excel Integration Demo ===")
    print("=== הדגמת שילוב אקסל עם OMRChecker ===\n")
    
    # Step 1: Create and setup student database
    print("Step 1: Creating student database...")
    print("שלב 1: יצירת מסד נתונים לסטודנטים...")
    
    db = StudentDatabase("demo_students.csv")
    
    # Add some additional students for demo
    demo_students = {
        "200300400": "אסתר גולדשטיין",
        "300400500": "יוסף ברגמן", 
        "400500600": "מירי אורן",
        "500600700": "אברהם שטרן",
        "600700800": "לאה קפלן"
    }
    
    for student_id, name in demo_students.items():
        db.add_student(student_id, name)
    
    db.save_database()
    stats = db.get_statistics()
    print(f"✓ Database created with {stats['total_students']} students")
    print(f"✓ מסד נתונים נוצר עם {stats['total_students']} סטודנטים\n")
    
    # Step 2: Create demo Excel file
    print("Step 2: Creating demo Excel file...")
    print("שלב 2: יצירת קובץ אקסל לדמו...")
    
    demo_data = {
        'ID': ['123456789', '987654321', '200300400', '999888777', '300400500', '111000999'],
        'Name': ['', '', '', '', '', ''],  # Empty names to be filled
        'Course': ['Math', 'Science', 'English', 'History', 'Art', 'Music'],
        'Score': [85, 92, 78, 91, 88, 76]
    }
    
    df = pd.DataFrame(demo_data)
    excel_file = "demo_students.xlsx"
    df.to_excel(excel_file, index=False)
    print(f"✓ Excel file created: {excel_file}")
    print(f"✓ קובץ אקסל נוצר: {excel_file}")
    
    # Display the original data
    print("\nOriginal Excel data:")
    print("נתוני אקסל מקוריים:")
    print(df.to_string(index=False))
    
    # Step 3: Process Excel file for name lookup
    print("\n" + "="*50)
    print("Step 3: Processing Excel file for name lookup...")
    print("שלב 3: עיבוד קובץ אקסל לחיפוש שמות...")
    
    integrator = ExcelIntegrator("demo_students.csv")
    success, message = integrator.process_excel_file(excel_file, "ID", "Name")
    
    print(message)
    
    # Step 4: Display results
    print("\n" + "="*50)
    print("Step 4: Results / שלב 4: תוצאות")
    
    output_file = "demo_students_with_names.xlsx"
    if os.path.exists(output_file):
        result_df = pd.read_excel(output_file)
        print("\nProcessed Excel data:")
        print("נתוני אקסל מעובדים:")
        print(result_df.to_string(index=False))
        
        # Show lookup statistics
        total_ids = len(result_df)
        found_names = len(result_df[result_df['Name'].notna() & (result_df['Name'] != '') & (result_df['Name'] != 'לא נמצא')])
        not_found = total_ids - found_names
        
        print(f"\n📊 Lookup Statistics / סטטיסטיקות חיפוש:")
        print(f"   Total IDs processed / סה\"כ תעודות זהות: {total_ids}")
        print(f"   Names found / שמות נמצאו: {found_names}")
        print(f"   Not found / לא נמצאו: {not_found}")
        print(f"   Success rate / אחוז הצלחה: {(found_names/total_ids)*100:.1f}%")
    
    # Step 5: Show database contents
    print("\n" + "="*50)
    print("Step 5: Current database contents")
    print("שלב 5: תוכן מסד הנתונים הנוכחי")
    
    all_students = db.get_all_students()
    print("\nStudent Database:")
    print("מסד נתונים סטודנטים:")
    for student_id, name in all_students.items():
        print(f"  {student_id}: {name}")
    
    # Step 6: Command line examples
    print("\n" + "="*50)
    print("Step 6: Command line usage examples")
    print("שלב 6: דוגמאות שימוש בשורת פקודה")
    
    print("\n📝 To use from command line:")
    print("   להשתמש משורת הפקודה:")
    print(f"   python excel_lookup_tool.py {excel_file}")
    print(f"   python excel_lookup_tool.py {excel_file} --hebrew")
    print(f"   python excel_lookup_tool.py {excel_file} --database demo_students.csv")
    
    print("\n📝 To create new samples:")
    print("   ליצירת דוגמאות חדשות:")
    print("   python excel_lookup_tool.py --create-sample")
    print("   python excel_lookup_tool.py --create-database")
    
    print("\n✅ Demo completed successfully!")
    print("✅ הדמו הושלם בהצלחה!")
    
    print(f"\n📂 Files created / קבצים שנוצרו:")
    for filename in ["demo_students.csv", "demo_students.xlsx", "demo_students_with_names.xlsx"]:
        if os.path.exists(filename):
            print(f"   ✓ {filename}")

def cleanup_demo_files():
    """Clean up demo files"""
    demo_files = ["demo_students.csv", "demo_students.xlsx", "demo_students_with_names.xlsx"]
    
    print("Cleaning up demo files...")
    for filename in demo_files:
        if os.path.exists(filename):
            os.remove(filename)
            print(f"✓ Removed {filename}")

if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1 and sys.argv[1] == "--cleanup":
        cleanup_demo_files()
    else:
        main()
        
        # Ask if user wants to clean up
        try:
            response = input("\nClean up demo files? (y/N): ")
            if response.lower() in ['y', 'yes']:
                cleanup_demo_files()
        except KeyboardInterrupt:
            print("\nDemo completed.")