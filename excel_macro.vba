Sub CreateQuickBooksEstimate()
    '
    ' VBA Macro to call Python script for QuickBooks integration
    ' This macro runs the Python script that creates customer and estimate
    '
    
    Dim scriptPath As String
    Dim pythonExe As String
    Dim command As String
    Dim result As String
    
    ' Get the directory where this Excel file is located
    scriptPath = ThisWorkbook.Path & "\quickbooks_integration.py"
    
    ' Common Python executable paths (adjust as needed)
    ' Try different Python paths
    If Dir("C:\Python\python.exe") <> "" Then
        pythonExe = "C:\Python\python.exe"
    ElseIf Dir("C:\Python39\python.exe") <> "" Then
        pythonExe = "C:\Python39\python.exe"
    ElseIf Dir("C:\Python310\python.exe") <> "" Then
        pythonExe = "C:\Python310\python.exe"
    ElseIf Dir("C:\Python311\python.exe") <> "" Then
        pythonExe = "C:\Python311\python.exe"
    ElseIf Dir("C:\Python312\python.exe") <> "" Then
        pythonExe = "C:\Python312\python.exe"
    ElseIf Dir("C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python39\python.exe") <> "" Then
        pythonExe = "C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python39\python.exe"
    ElseIf Dir("C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python310\python.exe") <> "" Then
        pythonExe = "C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python310\python.exe"
    ElseIf Dir("C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python311\python.exe") <> "" Then
        pythonExe = "C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python311\python.exe"
    ElseIf Dir("C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python312\python.exe") <> "" Then
        pythonExe = "C:\Users\" & Environ("USERNAME") & "\AppData\Local\Programs\Python\Python312\python.exe"
    Else
        ' Try to find Python in PATH
        pythonExe = "python"
    End If
    
    ' Check if script file exists
    If Dir(scriptPath) = "" Then
        MsgBox "Python script not found at: " & scriptPath & vbCrLf & _
               "Please ensure quickbooks_integration.py is in the same folder as this Excel file.", _
               vbCritical, "Script Not Found"
        Exit Sub
    End If
    
    ' Build command
    command = """" & pythonExe & """ """ & scriptPath & """"
    
    ' Change to script directory
    ChDir ThisWorkbook.Path
    
    ' Show message
    MsgBox "Starting QuickBooks integration..." & vbCrLf & vbCrLf & _
           "Python: " & pythonExe & vbCrLf & _
           "Script: " & scriptPath, vbInformation, "QuickBooks Integration"
    
    ' Run Python script
    On Error GoTo ErrorHandler
    
    Dim wsh As Object
    Set wsh = VBA.CreateObject("WScript.Shell")
    
    ' Run the script and wait for completion
    Dim exitCode As Integer
    exitCode = wsh.Run(command, 1, True)
    
    If exitCode = 0 Then
        MsgBox "QuickBooks integration completed successfully!", vbInformation, "Success"
    Else
        MsgBox "QuickBooks integration completed with errors." & vbCrLf & _
               "Exit code: " & exitCode & vbCrLf & vbCrLf & _
               "Please check the Python output for details.", vbExclamation, "Warning"
    End If
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error running Python script:" & vbCrLf & Err.Description & vbCrLf & vbCrLf & _
           "Command: " & command, vbCritical, "Error"
End Sub

