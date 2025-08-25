"""
VBA Integration for OMRChecker Excel Add-in

This script provides the interface between Excel VBA and the Python modules.
It can be called from VBA to perform ID-to-name lookups.
"""

import sys
import os
import json
from excel_integration import ExcelIntegrator

def excel_lookup_names(workbook_path: str, worksheet_name: str = None, 
                      id_column: str = "A", name_column: str = "B",
                      start_row: int = 2) -> str:
    """
    Function to be called from Excel VBA for ID-to-name lookup
    
    Args:
        workbook_path (str): Full path to the Excel workbook
        worksheet_name (str): Name of the worksheet (None for active sheet)
        id_column (str): Column letter for IDs (e.g., "A")
        name_column (str): Column letter for names (e.g., "B") 
        start_row (int): Row number to start processing (1-based)
    
    Returns:
        str: JSON result with status and message
    """
    try:
        # Convert column letters to column names for pandas
        id_col_name = f"Col_{id_column}"
        name_col_name = f"Col_{name_column}"
        
        integrator = ExcelIntegrator()
        
        # For now, we'll use the default column names approach
        # In a real implementation, you'd want to handle column letters properly
        success, message = integrator.process_excel_file(
            workbook_path, 
            "ID",  # Assuming column header is "ID"
            "Name"  # Assuming column header is "Name"
        )
        
        result = {
            "success": success,
            "message": message,
            "timestamp": str(pd.Timestamp.now())
        }
        
        return json.dumps(result, ensure_ascii=False)
        
    except Exception as e:
        error_result = {
            "success": False,
            "message": f"Error: {str(e)}",
            "timestamp": str(pd.Timestamp.now())
        }
        return json.dumps(error_result, ensure_ascii=False)

def test_vba_integration():
    """Test the VBA integration functionality"""
    print("Testing VBA Integration...")
    
    # Create a test Excel file
    integrator = ExcelIntegrator()
    test_file = "vba_test.xlsx"
    integrator.create_sample_excel(test_file)
    
    # Test the VBA function
    result_json = excel_lookup_names(test_file)
    result = json.loads(result_json)
    
    print(f"Result: {result}")
    
    return result["success"]

if __name__ == "__main__":
    if len(sys.argv) > 1:
        # Called with arguments (from VBA)
        workbook_path = sys.argv[1]
        worksheet_name = sys.argv[2] if len(sys.argv) > 2 else None
        id_column = sys.argv[3] if len(sys.argv) > 3 else "A"
        name_column = sys.argv[4] if len(sys.argv) > 4 else "B"
        start_row = int(sys.argv[5]) if len(sys.argv) > 5 else 2
        
        result = excel_lookup_names(workbook_path, worksheet_name, id_column, name_column, start_row)
        print(result)
    else:
        # Test mode
        test_vba_integration()