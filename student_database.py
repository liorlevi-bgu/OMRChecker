"""
Student Database Module for ID-to-Name Lookup

Designed and Developed by-
OMRChecker Team

"""

import pandas as pd
import os
import json
from typing import Dict, Optional, List

class StudentDatabase:
    """
    Handles student ID to name mapping and database operations
    """
    
    def __init__(self, database_path: str = None):
        """
        Initialize the student database
        
        Args:
            database_path (str): Path to the student database file (CSV or JSON)
        """
        self.database_path = database_path or "student_database.csv"
        self.student_data = {}
        self.load_database()
    
    def load_database(self):
        """Load student data from the database file"""
        try:
            if os.path.exists(self.database_path):
                if self.database_path.endswith('.csv'):
                    df = pd.read_csv(self.database_path, dtype=str)
                    # Ensure we have the required columns
                    if 'id' in df.columns and 'name' in df.columns:
                        self.student_data = dict(zip(df['id'], df['name']))
                        print(f"Loaded {len(self.student_data)} students from {self.database_path}")
                    else:
                        print(f"Warning: Database file {self.database_path} missing required columns 'id' and 'name'")
                        self.create_sample_database()
                elif self.database_path.endswith('.json'):
                    with open(self.database_path, 'r', encoding='utf-8') as f:
                        self.student_data = json.load(f)
                    print(f"Loaded {len(self.student_data)} students from {self.database_path}")
            else:
                print(f"Database file {self.database_path} not found. Creating sample database.")
                self.create_sample_database()
        except Exception as e:
            print(f"Error loading database: {e}")
            self.create_sample_database()
    
    def create_sample_database(self):
        """Create a sample database for testing"""
        sample_data = {
            "123456789": "יוחנן כהן",      # Yohanan Cohen
            "987654321": "שרה לוי",        # Sarah Levi  
            "111222333": "דוד ישראלי",     # David Israeli
            "444555666": "רחל אברהם",      # Rachel Abraham
            "777888999": "משה דוד",        # Moshe David
            "555444333": "מרים רוזן",      # Miriam Rosen
            "222111000": "אלי גולד",       # Eli Gold
            "666777888": "תמר ברק",        # Tamar Barak
            "999000111": "אבי שמש",        # Avi Shemesh
            "333222111": "נועה כרמי"       # Noa Karmi
        }
        
        self.student_data = sample_data
        self.save_database()
        print(f"Created sample database with {len(sample_data)} students")
    
    def save_database(self):
        """Save the current student data to the database file"""
        try:
            if self.database_path.endswith('.csv'):
                df = pd.DataFrame(list(self.student_data.items()), columns=['id', 'name'])
                df.to_csv(self.database_path, index=False, encoding='utf-8')
            elif self.database_path.endswith('.json'):
                with open(self.database_path, 'w', encoding='utf-8') as f:
                    json.dump(self.student_data, f, ensure_ascii=False, indent=2)
            print(f"Database saved to {self.database_path}")
        except Exception as e:
            print(f"Error saving database: {e}")
    
    def lookup_name(self, student_id: str) -> Optional[str]:
        """
        Look up a student's name by their ID
        
        Args:
            student_id (str): The student ID to look up
            
        Returns:
            str: The student's name if found, None otherwise
        """
        # Clean the ID (remove spaces, ensure it's a string)
        clean_id = str(student_id).strip()
        return self.student_data.get(clean_id)
    
    def lookup_multiple_names(self, student_ids: List[str]) -> Dict[str, Optional[str]]:
        """
        Look up multiple student names by their IDs
        
        Args:
            student_ids (List[str]): List of student IDs to look up
            
        Returns:
            Dict[str, Optional[str]]: Dictionary mapping IDs to names
        """
        results = {}
        for student_id in student_ids:
            results[student_id] = self.lookup_name(student_id)
        return results
    
    def add_student(self, student_id: str, name: str):
        """
        Add a new student to the database
        
        Args:
            student_id (str): The student ID
            name (str): The student's name
        """
        clean_id = str(student_id).strip()
        self.student_data[clean_id] = name.strip()
    
    def update_student(self, student_id: str, name: str):
        """
        Update an existing student's name
        
        Args:
            student_id (str): The student ID
            name (str): The new name for the student
        """
        self.add_student(student_id, name)  # Same operation as add
    
    def remove_student(self, student_id: str):
        """
        Remove a student from the database
        
        Args:
            student_id (str): The student ID to remove
        """
        clean_id = str(student_id).strip()
        if clean_id in self.student_data:
            del self.student_data[clean_id]
    
    def get_all_students(self) -> Dict[str, str]:
        """
        Get all students in the database
        
        Returns:
            Dict[str, str]: Dictionary of all students {id: name}
        """
        return self.student_data.copy()
    
    def search_by_name(self, name_query: str) -> Dict[str, str]:
        """
        Search for students by name (partial match)
        
        Args:
            name_query (str): The name or partial name to search for
            
        Returns:
            Dict[str, str]: Dictionary of matching students {id: name}
        """
        query = name_query.lower().strip()
        results = {}
        for student_id, name in self.student_data.items():
            if query in name.lower():
                results[student_id] = name
        return results
    
    def get_statistics(self) -> Dict[str, int]:
        """
        Get database statistics
        
        Returns:
            Dict[str, int]: Statistics about the database
        """
        return {
            "total_students": len(self.student_data),
            "unique_names": len(set(self.student_data.values()))
        }

# Convenience function for quick access
def get_student_name(student_id: str, database_path: str = None) -> Optional[str]:
    """
    Quick function to get a student name by ID
    
    Args:
        student_id (str): The student ID to look up
        database_path (str): Optional path to database file
        
    Returns:
        str: The student's name if found, None otherwise
    """
    db = StudentDatabase(database_path)
    return db.lookup_name(student_id)

if __name__ == "__main__":
    # Test the database functionality
    print("Testing Student Database...")
    
    db = StudentDatabase()
    
    # Test lookups
    test_ids = ["123456789", "987654321", "999999999"]
    print("\nTesting lookups:")
    for test_id in test_ids:
        name = db.lookup_name(test_id)
        print(f"ID {test_id}: {name if name else 'Not found'}")
    
    # Test multiple lookups
    print("\nTesting multiple lookups:")
    results = db.lookup_multiple_names(test_ids)
    for student_id, name in results.items():
        print(f"ID {student_id}: {name if name else 'Not found'}")
    
    # Test statistics
    print(f"\nDatabase statistics: {db.get_statistics()}")