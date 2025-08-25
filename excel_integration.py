"""
Excel Integration Module for ID-to-Name Lookup

Designed and Developed by-
OMRChecker Team

This module provides Excel integration functionality for looking up student names
based on their IDs. It can read Excel files, process ID columns, and write back
the corresponding names.
"""

import pandas as pd
import os
import sys
from typing import List, Dict, Optional, Tuple
from student_database import StudentDatabase

class ExcelIntegrator:
    """
    Handles Excel file operations for student ID-to-name lookup
    """
    
    def __init__(self, database_path: str = None):
        """
        Initialize the Excel integrator
        
        Args:
            database_path (str): Path to the student database file
        """
        self.student_db = StudentDatabase(database_path)
        
    def process_excel_file(self, excel_path: str, id_column: str = 'ID', 
                          name_column: str = 'Name', sheet_name: str = None) -> Tuple[bool, str]:
        """
        Process an Excel file to fill in student names based on IDs
        
        Args:
            excel_path (str): Path to the Excel file
            id_column (str): Name of the column containing student IDs
            name_column (str): Name of the column to fill with student names
            sheet_name (str): Name of the sheet to process (None for first sheet)
            
        Returns:
            Tuple[bool, str]: (Success status, message)
        """
        try:
            # Read the Excel file
            if sheet_name:
                df = pd.read_excel(excel_path, sheet_name=sheet_name, dtype=str)
            else:
                df = pd.read_excel(excel_path, dtype=str)
            
            # Check if ID column exists
            if id_column not in df.columns:
                return False, f"Column '{id_column}' not found in the Excel file. Available columns: {list(df.columns)}"
            
            # Add name column if it doesn't exist
            if name_column not in df.columns:
                df[name_column] = ''
            
            # Process each ID
            processed_count = 0
            found_count = 0
            
            for index, row in df.iterrows():
                student_id = row[id_column]
                if pd.notna(student_id) and str(student_id).strip():
                    processed_count += 1
                    name = self.student_db.lookup_name(str(student_id).strip())
                    if name:
                        df.at[index, name_column] = name
                        found_count += 1
                    else:
                        df.at[index, name_column] = 'לא נמצא'  # "Not found" in Hebrew
            
            # Save the updated Excel file
            output_path = self._get_output_path(excel_path)
            df.to_excel(output_path, index=False, sheet_name=sheet_name or 'Sheet1')
            
            message = f"Processing completed!\n"
            message += f"Input file: {excel_path}\n"
            message += f"Output file: {output_path}\n"
            message += f"Processed {processed_count} IDs\n"
            message += f"Found {found_count} names\n"
            message += f"Not found: {processed_count - found_count}"
            
            return True, message
            
        except Exception as e:
            return False, f"Error processing Excel file: {str(e)}"
    
    def read_ids_from_excel(self, excel_path: str, id_column: str = 'ID', 
                           sheet_name: str = None) -> List[str]:
        """
        Read student IDs from an Excel file
        
        Args:
            excel_path (str): Path to the Excel file
            id_column (str): Name of the column containing student IDs
            sheet_name (str): Name of the sheet to read (None for first sheet)
            
        Returns:
            List[str]: List of student IDs
        """
        try:
            if sheet_name:
                df = pd.read_excel(excel_path, sheet_name=sheet_name, dtype=str)
            else:
                df = pd.read_excel(excel_path, dtype=str)
            
            if id_column not in df.columns:
                print(f"Warning: Column '{id_column}' not found. Available columns: {list(df.columns)}")
                return []
            
            # Extract IDs and remove empty/null values
            ids = df[id_column].dropna().astype(str).str.strip().tolist()
            return [id for id in ids if id]  # Remove empty strings
            
        except Exception as e:
            print(f"Error reading Excel file: {e}")
            return []
    
    def write_names_to_excel(self, excel_path: str, id_name_mapping: Dict[str, str], 
                            id_column: str = 'ID', name_column: str = 'Name',
                            sheet_name: str = None) -> bool:
        """
        Write student names to an Excel file based on ID mapping
        
        Args:
            excel_path (str): Path to the Excel file
            id_name_mapping (Dict[str, str]): Dictionary mapping IDs to names
            id_column (str): Name of the column containing student IDs
            name_column (str): Name of the column to fill with student names
            sheet_name (str): Name of the sheet to modify
            
        Returns:
            bool: Success status
        """
        try:
            if sheet_name:
                df = pd.read_excel(excel_path, sheet_name=sheet_name, dtype=str)
            else:
                df = pd.read_excel(excel_path, dtype=str)
            
            if id_column not in df.columns:
                print(f"Error: Column '{id_column}' not found")
                return False
            
            # Add name column if it doesn't exist
            if name_column not in df.columns:
                df[name_column] = ''
            
            # Fill in names based on mapping
            for index, row in df.iterrows():
                student_id = str(row[id_column]).strip()
                if student_id in id_name_mapping:
                    df.at[index, name_column] = id_name_mapping[student_id]
            
            # Save the file
            output_path = self._get_output_path(excel_path)
            df.to_excel(output_path, index=False)
            print(f"Names written to {output_path}")
            return True
            
        except Exception as e:
            print(f"Error writing to Excel file: {e}")
            return False
    
    def create_sample_excel(self, output_path: str = "sample_students.xlsx"):
        """
        Create a sample Excel file for testing
        
        Args:
            output_path (str): Path for the output Excel file
        """
        try:
            # Get some sample data from the database
            sample_ids = list(self.student_db.get_all_students().keys())[:5]
            
            # Add some IDs that don't exist in the database for testing
            sample_ids.extend(["999888777", "111000999", "555666777"])
            
            df = pd.DataFrame({
                'ID': sample_ids,
                'Name': [''] * len(sample_ids),  # Empty names to be filled
                'Score': [85, 92, 78, 91, 88, 76, 83, 95]  # Sample scores
            })
            
            df.to_excel(output_path, index=False)
            print(f"Sample Excel file created: {output_path}")
            
        except Exception as e:
            print(f"Error creating sample Excel file: {e}")
    
    def _get_output_path(self, input_path: str) -> str:
        """
        Generate output path for processed file
        
        Args:
            input_path (str): Original file path
            
        Returns:
            str: Output file path
        """
        directory = os.path.dirname(input_path)
        filename = os.path.basename(input_path)
        name, ext = os.path.splitext(filename)
        
        return os.path.join(directory, f"{name}_with_names{ext}")
    
    def get_database_stats(self) -> Dict[str, int]:
        """Get statistics about the student database"""
        return self.student_db.get_statistics()

def process_excel_command_line():
    """
    Command line interface for Excel processing
    """
    import argparse
    
    parser = argparse.ArgumentParser(description='Process Excel file to fill student names based on IDs')
    parser.add_argument('excel_file', help='Path to the Excel file to process')
    parser.add_argument('-d', '--database', default='student_database.csv', 
                       help='Path to the student database file')
    parser.add_argument('-i', '--id-column', default='ID', 
                       help='Name of the column containing student IDs')
    parser.add_argument('-n', '--name-column', default='Name', 
                       help='Name of the column to fill with student names')
    parser.add_argument('-s', '--sheet', help='Name of the sheet to process')
    parser.add_argument('--create-sample', action='store_true',
                       help='Create a sample Excel file for testing')
    
    args = parser.parse_args()
    
    integrator = ExcelIntegrator(args.database)
    
    if args.create_sample:
        integrator.create_sample_excel()
        return
    
    if not os.path.exists(args.excel_file):
        print(f"Error: Excel file '{args.excel_file}' not found")
        return
    
    success, message = integrator.process_excel_file(
        args.excel_file, 
        args.id_column, 
        args.name_column, 
        args.sheet
    )
    
    print(message)
    
    if success:
        print("\nDatabase statistics:")
        stats = integrator.get_database_stats()
        for key, value in stats.items():
            print(f"  {key}: {value}")

# Simple function for VBA/Excel integration
def lookup_student_names(excel_file_path: str, id_column: str = 'ID', 
                        name_column: str = 'Name') -> str:
    """
    Simple function that can be called from VBA or other Excel integrations
    
    Args:
        excel_file_path (str): Path to the Excel file
        id_column (str): Name of the ID column
        name_column (str): Name of the name column
        
    Returns:
        str: Status message
    """
    try:
        integrator = ExcelIntegrator()
        success, message = integrator.process_excel_file(excel_file_path, id_column, name_column)
        return message
    except Exception as e:
        return f"Error: {str(e)}"

if __name__ == "__main__":
    if len(sys.argv) > 1:
        # Command line mode
        process_excel_command_line()
    else:
        # Interactive test mode
        print("Excel Integration Test")
        
        integrator = ExcelIntegrator()
        
        # Create sample Excel file
        print("Creating sample Excel file...")
        integrator.create_sample_excel("test_students.xlsx")
        
        # Process the sample file
        print("\nProcessing sample Excel file...")
        success, message = integrator.process_excel_file("test_students.xlsx")
        print(message)
        
        # Show database statistics
        print(f"\nDatabase statistics: {integrator.get_database_stats()}")