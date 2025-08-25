#!/usr/bin/env python3
"""
OMRChecker Excel Lookup Tool

Simple command-line tool for Excel integration that can be called from VBA
or used directly to process Excel files for student ID-to-name lookup.

Usage:
    python excel_lookup_tool.py <excel_file> [options]
    
Example:
    python excel_lookup_tool.py students.xlsx --id-col A --name-col B
"""

import sys
import os
import argparse
from pathlib import Path
from excel_integration import ExcelIntegrator

def main():
    parser = argparse.ArgumentParser(
        description='OMRChecker Excel ID-to-Name Lookup Tool',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
Examples:
  %(prog)s students.xlsx
  %(prog)s students.xlsx --id-col A --name-col B
  %(prog)s students.xlsx --database custom_db.csv --sheet "Sheet1"
  %(prog)s --create-sample
        '''
    )
    
    parser.add_argument('excel_file', nargs='?', 
                       help='Path to the Excel file to process')
    parser.add_argument('--database', '-d', default='student_database.csv',
                       help='Path to student database file (default: student_database.csv)')
    parser.add_argument('--id-col', default='ID',
                       help='Name of column containing student IDs (default: ID)')
    parser.add_argument('--name-col', default='Name', 
                       help='Name of column for student names (default: Name)')
    parser.add_argument('--sheet', '-s',
                       help='Name of worksheet to process (default: first sheet)')
    parser.add_argument('--create-sample', action='store_true',
                       help='Create sample Excel file for testing')
    parser.add_argument('--create-database', action='store_true',
                       help='Create sample student database')
    parser.add_argument('--quiet', '-q', action='store_true',
                       help='Suppress informational output')
    parser.add_argument('--hebrew', action='store_true',
                       help='Use Hebrew messages (default: English)')
    
    args = parser.parse_args()
    
    # Handle sample creation
    if args.create_sample:
        create_sample_files(args.quiet, args.hebrew)
        return 0
    
    if args.create_database:
        create_sample_database(args.quiet, args.hebrew)
        return 0
    
    # Validate Excel file
    if not args.excel_file:
        print("Error: Excel file path is required" if not args.hebrew else "שגיאה: נדרש נתיב לקובץ אקסל")
        parser.print_help()
        return 1
    
    if not os.path.exists(args.excel_file):
        print(f"Error: Excel file '{args.excel_file}' not found" if not args.hebrew 
              else f"שגיאה: קובץ אקסל '{args.excel_file}' לא נמצא")
        return 1
    
    # Process the Excel file
    return process_excel_file(args)

def process_excel_file(args):
    """Process the Excel file for ID-to-name lookup"""
    try:
        if not args.quiet:
            print("Initializing OMRChecker Excel Integration..." if not args.hebrew
                  else "מתחיל את השילוב של OMRChecker עם אקסל...")
        
        # Initialize integrator
        integrator = ExcelIntegrator(args.database)
        
        if not args.quiet:
            stats = integrator.get_database_stats()
            print(f"Database loaded: {stats['total_students']} students" if not args.hebrew
                  else f"בסיס נתונים נטען: {stats['total_students']} סטודנטים")
        
        # Process the file
        success, message = integrator.process_excel_file(
            args.excel_file,
            args.id_col,
            args.name_col, 
            args.sheet
        )
        
        if args.hebrew:
            # Translate key parts of the message to Hebrew
            message = translate_message_to_hebrew(message)
        
        print(message)
        
        return 0 if success else 1
        
    except Exception as e:
        error_msg = f"Error processing Excel file: {str(e)}" if not args.hebrew else f"שגיאה בעיבוד קובץ אקסל: {str(e)}"
        print(error_msg)
        return 1

def create_sample_files(quiet=False, hebrew=False):
    """Create sample Excel and database files"""
    try:
        integrator = ExcelIntegrator()
        
        # Create sample Excel file
        excel_file = "sample_students.xlsx"
        integrator.create_sample_excel(excel_file)
        
        if not quiet:
            print(f"Sample Excel file created: {excel_file}" if not hebrew
                  else f"קובץ אקסל לדוגמה נוצר: {excel_file}")
        
        # Show database stats
        stats = integrator.get_database_stats()
        if not quiet:
            print(f"Student database ready with {stats['total_students']} students" if not hebrew
                  else f"בסיס נתונים לסטודנטים מוכן עם {stats['total_students']} סטודנטים")
        
    except Exception as e:
        error_msg = f"Error creating sample files: {str(e)}" if not hebrew else f"שגיאה ביצירת קבצי דוגמה: {str(e)}"
        print(error_msg)

def create_sample_database(quiet=False, hebrew=False):
    """Create a sample student database"""
    from student_database import StudentDatabase
    
    try:
        db = StudentDatabase()
        stats = db.get_statistics()
        
        if not quiet:
            print(f"Sample database created with {stats['total_students']} students" if not hebrew
                  else f"בסיס נתונים לדוגמה נוצר עם {stats['total_students']} סטודנטים")
            print(f"Database file: {db.database_path}" if not hebrew
                  else f"קובץ בסיס נתונים: {db.database_path}")
        
    except Exception as e:
        error_msg = f"Error creating database: {str(e)}" if not hebrew else f"שגיאה ביצירת בסיס נתונים: {str(e)}"
        print(error_msg)

def translate_message_to_hebrew(message):
    """Translate key English phrases to Hebrew"""
    translations = {
        "Processing completed!": "עיבוד הושלם!",
        "Input file:": "קובץ קלט:",
        "Output file:": "קובץ פלט:",
        "Processed": "עובד",
        "Found": "נמצא",
        "Not found:": "לא נמצא:",
        "IDs": "תעודות זהות",
        "names": "שמות"
    }
    
    for english, hebrew in translations.items():
        message = message.replace(english, hebrew)
    
    return message

if __name__ == "__main__":
    exit_code = main()
    sys.exit(exit_code)