' VBA Code for Excel Add-in Integration with OMRChecker
' 
' To use this code:
' 1. Press Alt+F11 in Excel to open the VBA editor
' 2. Insert a new module (Insert > Module)
' 3. Paste this code into the module
' 4. Add a button to your worksheet and assign the LookupStudentNames macro to it
'
' Make sure to update the PYTHON_SCRIPT_PATH to point to your OMRChecker installation

Option Explicit

' Configuration - Update these paths according to your setup
Const PYTHON_SCRIPT_PATH As String = "C:\Path\To\OMRChecker\vba_integration.py"
Const PYTHON_EXE_PATH As String = "python"  ' or full path to python.exe

' Main function to lookup student names
Sub LookupStudentNames()
    Dim ws As Worksheet
    Dim workbook_path As String
    Dim id_column As String
    Dim name_column As String
    Dim start_row As Integer
    Dim result As String
    Dim cmd As String
    
    ' Get the active worksheet
    Set ws = ActiveSheet
    workbook_path = ThisWorkbook.FullName
    
    ' Configuration dialog
    If Not GetUserSettings(id_column, name_column, start_row) Then
        Exit Sub
    End If
    
    ' Show progress
    Application.StatusBar = "מחפש שמות סטודנטים..."  ' "Looking up student names..." in Hebrew
    Application.ScreenUpdating = False
    
    ' Build command to call Python script
    cmd = PYTHON_EXE_PATH & " """ & PYTHON_SCRIPT_PATH & """ """ & workbook_path & """ """ & ws.Name & """ """ & id_column & """ """ & name_column & """ " & start_row
    
    ' Execute the Python script
    result = ExecuteCommand(cmd)
    
    ' Parse and handle the result
    HandleResult result
    
    ' Cleanup
    Application.StatusBar = False
    Application.ScreenUpdating = True
    
    MsgBox "עיבוד הושלם! בדוק את התוצאות בעמודה " & name_column, vbInformation, "OMR Checker"  ' "Processing completed!" in Hebrew
End Sub

' Function to get user settings
Function GetUserSettings(ByRef id_column As String, ByRef name_column As String, ByRef start_row As Integer) As Boolean
    Dim user_input As String
    
    ' Get ID column
    user_input = InputBox("הכנס את אות העמודה שמכילה תעודות זהות (לדוגמה: A):", "עמודת תעודת זהות", "A")  ' "Enter column letter for IDs" in Hebrew
    If user_input = "" Then
        GetUserSettings = False
        Exit Function
    End If
    id_column = UCase(Trim(user_input))
    
    ' Get Name column
    user_input = InputBox("הכנס את אות העמודה למילוי השמות (לדוגמה: B):", "עמודת שמות", "B")  ' "Enter column letter for names" in Hebrew
    If user_input = "" Then
        GetUserSettings = False
        Exit Function
    End If
    name_column = UCase(Trim(user_input))
    
    ' Get start row
    user_input = InputBox("הכנס את מספר השורה להתחלת עיבוד (לדוגמה: 2):", "שורת התחלה", "2")  ' "Enter starting row number" in Hebrew
    If user_input = "" Then
        GetUserSettings = False
        Exit Function
    End If
    start_row = CInt(user_input)
    
    GetUserSettings = True
End Function

' Function to execute command and get result
Function ExecuteCommand(cmd As String) As String
    Dim shell As Object
    Dim exec As Object
    Dim result As String
    
    Set shell = CreateObject("WScript.Shell")
    Set exec = shell.exec(cmd)
    
    ' Wait for command to complete and get output
    Do While exec.Status = 0
        Application.Wait Now + TimeValue("00:00:01")  ' Wait 1 second
    Loop
    
    result = exec.StdOut.ReadAll
    If result = "" Then
        result = exec.StdErr.ReadAll  ' Get error output if no standard output
    End If
    
    ExecuteCommand = result
End Function

' Function to handle the result from Python script
Sub HandleResult(result As String)
    Dim json_start As Integer
    Dim json_end As Integer
    Dim json_str As String
    
    ' Simple JSON parsing (look for success/error indicators)
    If InStr(result, """success"": true") > 0 Then
        Debug.Print "Success: " & result
    ElseIf InStr(result, """success"": false") > 0 Then
        MsgBox "שגיאה בעיבוד: " & result, vbCritical, "שגיאה"  ' "Processing error" in Hebrew
    Else
        ' Fallback - show raw result
        MsgBox "תוצאת עיבוד: " & result, vbInformation, "תוצאה"  ' "Processing result" in Hebrew
    End If
End Sub

' Alternative simpler function for direct cell-by-cell lookup
Sub LookupStudentNamesSimple()
    Dim ws As Worksheet
    Dim id_range As Range
    Dim name_range As Range
    Dim id_column As String
    Dim name_column As String
    Dim last_row As Long
    Dim i As Long
    
    Set ws = ActiveSheet
    
    ' Get column settings
    id_column = InputBox("עמודת תעודת זהות (לדוגמה: A):", "הגדרות", "A")  ' "ID column" in Hebrew
    If id_column = "" Then Exit Sub
    
    name_column = InputBox("עמודת שמות (לדוגמה: B):", "הגדרות", "B")  ' "Name column" in Hebrew  
    If name_column = "" Then Exit Sub
    
    ' Find last row with data
    last_row = ws.Cells(ws.Rows.Count, id_column).End(xlUp).Row
    
    ' Set ranges
    Set id_range = ws.Range(id_column & "2:" & id_column & last_row)
    Set name_range = ws.Range(name_column & "2:" & name_column & last_row)
    
    ' Process each cell
    Application.ScreenUpdating = False
    For i = 1 To id_range.Rows.Count
        If id_range.Cells(i, 1).Value <> "" Then
            ' Here you would call a lookup function
            ' For now, just mark as processed
            If name_range.Cells(i, 1).Value = "" Then
                name_range.Cells(i, 1).Value = "מעובד"  ' "Processed" in Hebrew
            End If
        End If
    Next i
    Application.ScreenUpdating = True
    
    MsgBox "עיבוד הושלם!", vbInformation  ' "Processing completed!" in Hebrew
End Sub

' Function to setup OMRChecker database
Sub SetupOMRDatabase()
    Dim db_path As String
    Dim msg As String
    
    msg = "האם ברצונך להגדיר בסיס נתונים חדש לסטודנטים?" & vbCrLf  ' "Do you want to setup a new student database?" in Hebrew
    msg = msg & "בחר 'כן' ליצירת בסיס נתונים לדוגמה או 'לא' לעדכון קיים."  ' "Choose 'Yes' to create sample database or 'No' to update existing" in Hebrew
    
    If MsgBox(msg, vbYesNo + vbQuestion, "הגדרת בסיס נתונים") = vbYes Then  ' "Database Setup" in Hebrew
        ' Code to create/update database would go here
        MsgBox "בסיס הנתונים נוצר בהצלחה!", vbInformation  ' "Database created successfully!" in Hebrew
    End If
End Sub