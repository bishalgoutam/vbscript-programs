' COM Objects in VBScript
' This script demonstrates working with Component Object Model (COM) objects
' Shows how to automate applications and system components

Option Explicit

' =============================================================================
' MAIN PROGRAM
' =============================================================================

WScript.Echo "=== COM Objects in VBScript ==="
WScript.Echo "Component Object Model Demonstrations"
WScript.Echo ""

' Demonstrate various COM objects
Call DemonstrateFileSystemObject()
Call DemonstrateWScriptShell()
Call DemonstrateExcelAutomation()
Call DemonstrateWordAutomation()
Call DemonstrateInternetExplorer()
Call DemonstrateADODatabase()
Call DemonstrateWMIObjects()
Call DemonstrateRegistryOperations()

WScript.Echo ""
WScript.Echo "COM Objects demonstration completed!"

' =============================================================================
' DEMONSTRATION: FILESYSTEM OBJECT
' =============================================================================

Sub DemonstrateFileSystemObject()
    WScript.Echo "1. FileSystemObject (Scripting.FileSystemObject):"
    
    On Error Resume Next
    Dim fso, drives, drive, folders, files
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Get drive information
    Set drives = fso.Drives
    WScript.Echo "Available Drives:"
    For Each drive In drives
        If drive.IsReady Then
            WScript.Echo "  " & drive.DriveLetter & ": " & drive.DriveType & " - " & _
                        FormatNumber(drive.TotalSize / (1024^3), 2) & " GB"
        End If
    Next
    
    ' File operations example
    Dim tempFile, textStream
    tempFile = "C:\temp_vbscript_demo.txt"
    
    ' Create and write to file
    Set textStream = fso.CreateTextFile(tempFile, True)
    textStream.WriteLine("COM Object Demo File")
    textStream.WriteLine("Created on: " & Now())
    textStream.WriteLine("File operations with FileSystemObject")
    textStream.Close
    
    ' Read from file
    If fso.FileExists(tempFile) Then
        Set textStream = fso.OpenTextFile(tempFile, 1) ' ForReading
        WScript.Echo "File Contents:"
        Do While Not textStream.AtEndOfStream
            WScript.Echo "  " & textStream.ReadLine
        Loop
        textStream.Close
        
        ' Get file properties
        Dim file
        Set file = fso.GetFile(tempFile)
        WScript.Echo "File Size: " & file.Size & " bytes"
        WScript.Echo "Date Created: " & file.DateCreated
        WScript.Echo "Date Modified: " & file.DateLastModified
        
        ' Clean up
        fso.DeleteFile tempFile
        WScript.Echo "Demo file deleted."
    End If
    
    Set fso = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' DEMONSTRATION: WSCRIPT.SHELL
' =============================================================================

Sub DemonstrateWScriptShell()
    WScript.Echo "2. WScript.Shell (WScript.Shell):"
    
    On Error Resume Next
    Dim shell, envVars, shortcut, desktopPath
    Set shell = CreateObject("WScript.Shell")
    
    ' Environment variables
    WScript.Echo "Environment Variables:"
    WScript.Echo "  Computer Name: " & shell.ExpandEnvironmentStrings("%COMPUTERNAME%")
    WScript.Echo "  User Name: " & shell.ExpandEnvironmentStrings("%USERNAME%")
    WScript.Echo "  Windows Directory: " & shell.ExpandEnvironmentStrings("%WINDIR%")
    WScript.Echo "  Program Files: " & shell.ExpandEnvironmentStrings("%PROGRAMFILES%")
    
    ' Registry operations (safe read operations)
    Dim regValue
    regValue = shell.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName")
    WScript.Echo "  OS Product Name: " & regValue
    
    ' Create desktop shortcut example
    desktopPath = shell.SpecialFolders("Desktop")
    Set shortcut = shell.CreateShortcut(desktopPath & "\VBScript Demo.lnk")
    shortcut.TargetPath = "notepad.exe"
    shortcut.Description = "VBScript Demo Shortcut"
    shortcut.Save
    WScript.Echo "Shortcut created on desktop: VBScript Demo.lnk"
    
    ' Execute applications (be careful with this)
    WScript.Echo "Launching Calculator..."
    shell.Run "calc.exe", 1, False
    
    Set shell = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' DEMONSTRATION: EXCEL AUTOMATION
' =============================================================================

Sub DemonstrateExcelAutomation()
    WScript.Echo "3. Excel Automation (Excel.Application):"
    
    On Error Resume Next
    Dim excel, workbook, worksheet, range
    Set excel = CreateObject("Excel.Application")
    
    If Err.Number <> 0 Then
        WScript.Echo "Excel not installed or not available."
        WScript.Echo ""
        Err.Clear
        Exit Sub
    End If
    
    ' Make Excel visible (optional)
    excel.Visible = False
    
    ' Create new workbook
    Set workbook = excel.Workbooks.Add
    Set worksheet = workbook.Worksheets(1)
    
    ' Add data to cells
    worksheet.Cells(1, 1).Value = "VBScript Excel Demo"
    worksheet.Cells(2, 1).Value = "Date:"
    worksheet.Cells(2, 2).Value = Now()
    worksheet.Cells(4, 1).Value = "Sample Data:"
    
    ' Add sample data
    Dim i
    For i = 1 To 5
        worksheet.Cells(4 + i, 1).Value = "Item " & i
        worksheet.Cells(4 + i, 2).Value = i * 10
        worksheet.Cells(4 + i, 3).Value = i * 15
    Next
    
    ' Format cells
    Set range = worksheet.Range("A1:C1")
    range.Font.Bold = True
    range.Font.Size = 14
    
    ' Add formula
    worksheet.Cells(11, 2).Formula = "=SUM(B5:B9)"
    worksheet.Cells(11, 3).Formula = "=SUM(C5:C9)"
    
    ' Auto-fit columns
    worksheet.Columns("A:C").AutoFit
    
    ' Save workbook
    Dim filePath
    filePath = "C:\VBScript_Excel_Demo.xlsx"
    workbook.SaveAs filePath
    WScript.Echo "Excel file created: " & filePath
    
    ' Close Excel
    workbook.Close
    excel.Quit
    
    Set range = Nothing
    Set worksheet = Nothing
    Set workbook = Nothing
    Set excel = Nothing
    
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' DEMONSTRATION: WORD AUTOMATION
' =============================================================================

Sub DemonstrateWordAutomation()
    WScript.Echo "4. Word Automation (Word.Application):"
    
    On Error Resume Next
    Dim word, document, paragraph
    Set word = CreateObject("Word.Application")
    
    If Err.Number <> 0 Then
        WScript.Echo "Word not installed or not available."
        WScript.Echo ""
        Err.Clear
        Exit Sub
    End If
    
    ' Make Word visible (optional)
    word.Visible = False
    
    ' Create new document
    Set document = word.Documents.Add
    
    ' Add content
    Set paragraph = document.Paragraphs.Add
    paragraph.Range.Text = "VBScript Word Automation Demo" & vbCrLf
    paragraph.Range.Font.Size = 16
    paragraph.Range.Font.Bold = True
    paragraph.Range.ParagraphFormat.Alignment = 1 ' Center
    
    Set paragraph = document.Paragraphs.Add
    paragraph.Range.Text = vbCrLf & "This document was created using VBScript COM automation." & vbCrLf & _
                          "Date created: " & Now() & vbCrLf & vbCrLf
    
    Set paragraph = document.Paragraphs.Add
    paragraph.Range.Text = "Sample formatted text with different styles:" & vbCrLf
    paragraph.Range.Font.Bold = True
    
    ' Add a table
    Dim table
    Set table = document.Tables.Add(document.Range, 3, 3)
    table.Cell(1, 1).Range.Text = "Header 1"
    table.Cell(1, 2).Range.Text = "Header 2"
    table.Cell(1, 3).Range.Text = "Header 3"
    table.Cell(2, 1).Range.Text = "Data 1"
    table.Cell(2, 2).Range.Text = "Data 2"
    table.Cell(2, 3).Range.Text = "Data 3"
    table.Cell(3, 1).Range.Text = "Total"
    table.Cell(3, 2).Range.Text = "Sum"
    table.Cell(3, 3).Range.Text = "100"
    
    ' Format table
    table.Rows(1).Range.Font.Bold = True
    table.AutoFormat 16 ' Professional format
    
    ' Save document
    Dim filePath
    filePath = "C:\VBScript_Word_Demo.docx"
    document.SaveAs filePath
    WScript.Echo "Word document created: " & filePath
    
    ' Close Word
    document.Close
    word.Quit
    
    Set table = Nothing
    Set paragraph = Nothing
    Set document = Nothing
    Set word = Nothing
    
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' DEMONSTRATION: INTERNET EXPLORER
' =============================================================================

Sub DemonstrateInternetExplorer()
    WScript.Echo "5. Internet Explorer Automation (InternetExplorer.Application):"
    
    On Error Resume Next
    Dim ie
    Set ie = CreateObject("InternetExplorer.Application")
    
    If Err.Number <> 0 Then
        WScript.Echo "Internet Explorer not available."
        WScript.Echo ""
        Err.Clear
        Exit Sub
    End If
    
    ' Configure IE
    ie.Visible = True
    ie.Navigate "about:blank"
    
    ' Wait for IE to load
    Do While ie.Busy Or ie.ReadyState <> 4
        WScript.Sleep 100
    Loop
    
    ' Create HTML content
    Dim htmlContent
    htmlContent = "<html><head><title>VBScript IE Demo</title></head>" & _
                  "<body style='font-family: Arial; margin: 20px;'>" & _
                  "<h1>VBScript Internet Explorer Automation</h1>" & _
                  "<p>This page was created using VBScript COM automation.</p>" & _
                  "<p>Current time: " & Now() & "</p>" & _
                  "<ul>" & _
                  "<li>Created with VBScript</li>" & _
                  "<li>Using COM automation</li>" & _
                  "<li>Demonstrates HTML generation</li>" & _
                  "</ul>" & _
                  "<button onclick='alert(""Hello from VBScript!"")'>Click Me</button>" & _
                  "</body></html>"
    
    ' Write content to IE
    ie.Document.Write htmlContent
    ie.Document.Close
    
    WScript.Echo "Internet Explorer window opened with demo content."
    WScript.Echo "The IE window will close automatically in 10 seconds..."
    
    ' Wait then close
    WScript.Sleep 10000
    ie.Quit
    
    Set ie = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' DEMONSTRATION: ADO DATABASE
' =============================================================================

Sub DemonstrateADODatabase()
    WScript.Echo "6. ADO Database Operations (ADODB.Connection):"
    
    On Error Resume Next
    Dim connection, recordset, sql
    Set connection = CreateObject("ADODB.Connection")
    Set recordset = CreateObject("ADODB.Recordset")
    
    If Err.Number <> 0 Then
        WScript.Echo "ADO not available."
        WScript.Echo ""
        Err.Clear
        Exit Sub
    End If
    
    ' Create a simple Access database (if Access is available)
    Dim dbPath
    dbPath = "C:\VBScript_Demo.mdb"
    
    ' Connection string for Access
    Dim connectionString
    connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbPath & ";Jet OLEDB:Engine Type=5"
    
    ' Alternative: Use SQL Server connection
    ' connectionString = "Provider=SQLOLEDB;Server=localhost;Database=TestDB;Trusted_Connection=yes"
    
    WScript.Echo "Attempting database connection..."
    WScript.Echo "Connection String: " & connectionString
    
    ' Try to connect (this may fail if Access/ACE drivers not installed)
    connection.Open connectionString
    
    If Err.Number <> 0 Then
        WScript.Echo "Database connection failed: " & Err.Description
        WScript.Echo "This is normal if Access drivers are not installed."
        Err.Clear
    Else
        WScript.Echo "Database connected successfully!"
        
        ' Execute a simple query (example)
        sql = "SELECT * FROM MSysObjects WHERE Type=1"
        recordset.Open sql, connection
        
        If Not recordset.EOF Then
            WScript.Echo "Sample database objects found:"
            Dim count
            count = 0
            Do While Not recordset.EOF And count < 5
                WScript.Echo "  " & recordset.Fields("Name").Value
                recordset.MoveNext
                count = count + 1
            Loop
        End If
        
        recordset.Close
        connection.Close
    End If
    
    Set recordset = Nothing
    Set connection = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' DEMONSTRATION: WMI OBJECTS
' =============================================================================

Sub DemonstrateWMIObjects()
    WScript.Echo "7. WMI Objects (Windows Management Instrumentation):"
    
    On Error Resume Next
    Dim wmi, processes, process, processCount
    Set wmi = GetObject("winmgmts:")
    
    ' Get top 5 processes by memory usage
    Set processes = wmi.ExecQuery("SELECT * FROM Win32_Process")
    
    WScript.Echo "Top processes by memory usage:"
    processCount = 0
    For Each process In processes
        If processCount < 5 And Not IsNull(process.WorkingSetSize) Then
            If CLng(process.WorkingSetSize) > 10000000 Then ' > 10MB
                WScript.Echo "  " & process.Name & " (PID: " & process.ProcessId & ") - " & _
                            FormatNumber(process.WorkingSetSize / (1024^2), 1) & " MB"
                processCount = processCount + 1
            End If
        End If
    Next
    
    ' Get system information
    Dim computer
    Set computer = wmi.ExecQuery("SELECT * FROM Win32_ComputerSystem").ItemIndex(0)
    WScript.Echo "Computer: " & computer.Name & " (" & computer.Manufacturer & " " & computer.Model & ")"
    
    ' Get OS information
    Dim os
    Set os = wmi.ExecQuery("SELECT * FROM Win32_OperatingSystem").ItemIndex(0)
    WScript.Echo "OS: " & os.Caption & " " & os.Version
    
    Set os = Nothing
    Set computer = Nothing
    Set processes = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' DEMONSTRATION: REGISTRY OPERATIONS
' =============================================================================

Sub DemonstrateRegistryOperations()
    WScript.Echo "8. Registry Operations (WScript.Shell):"
    
    On Error Resume Next
    Dim shell, regKey, regValue
    Set shell = CreateObject("WScript.Shell")
    
    ' Read registry values (safe operations)
    WScript.Echo "Reading registry values:"
    
    ' Windows version
    regValue = shell.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName")
    WScript.Echo "  Windows Version: " & regValue
    
    ' Current user
    regValue = shell.RegRead("HKEY_CURRENT_USER\Volatile Environment\USERNAME")
    WScript.Echo "  Current User: " & regValue
    
    ' Internet Explorer version
    regValue = shell.RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Internet Explorer\Version")
    WScript.Echo "  IE Version: " & regValue
    
    ' Processor information
    regValue = shell.RegRead("HKEY_LOCAL_MACHINE\HARDWARE\DESCRIPTION\System\CentralProcessor\0\ProcessorNameString")
    WScript.Echo "  Processor: " & regValue
    
    ' Create/Write/Delete registry key (in safe location)
    regKey = "HKEY_CURRENT_USER\SOFTWARE\VBScriptDemo\"
    
    ' Write values
    shell.RegWrite regKey & "TestString", "Hello VBScript!", "REG_SZ"
    shell.RegWrite regKey & "TestNumber", 12345, "REG_DWORD"
    shell.RegWrite regKey & "TestDate", Now(), "REG_SZ"
    
    WScript.Echo "Registry demo keys created in: " & regKey
    
    ' Read back the values
    WScript.Echo "Reading back created values:"
    WScript.Echo "  TestString: " & shell.RegRead(regKey & "TestString")
    WScript.Echo "  TestNumber: " & shell.RegRead(regKey & "TestNumber")
    WScript.Echo "  TestDate: " & shell.RegRead(regKey & "TestDate")
    
    ' Clean up - delete the demo keys
    shell.RegDelete regKey & "TestString"
    shell.RegDelete regKey & "TestNumber"
    shell.RegDelete regKey & "TestDate"
    shell.RegDelete regKey
    
    WScript.Echo "Demo registry keys cleaned up."
    
    Set shell = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub