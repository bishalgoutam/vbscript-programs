' Error Handling in VBScript
' This script demonstrates comprehensive error handling techniques
' Shows how to handle errors gracefully and provide meaningful feedback

Option Explicit

' =============================================================================
' MAIN PROGRAM
' =============================================================================

WScript.Echo "=== Error Handling in VBScript ==="
WScript.Echo "Comprehensive Error Handling Demonstrations"
WScript.Echo ""

' Demonstrate various error handling techniques
Call DemonstrateBasicErrorHandling()
Call DemonstrateOnErrorResumeNext()
Call DemonstrateOnErrorGoto()
Call DemonstrateErrorObject()
Call DemonstrateCustomErrorHandling()
Call DemonstrateFileOperationErrors()
Call DemonstrateNetworkErrors()
Call DemonstrateRegistryErrors()
Call DemonstrateErrorLogging()

WScript.Echo ""
WScript.Echo "Error handling demonstrations completed!"

' =============================================================================
' DEMONSTRATION: BASIC ERROR HANDLING
' =============================================================================

Sub DemonstrateBasicErrorHandling()
    WScript.Echo "1. Basic Error Handling:"
    
    ' Without error handling - this would cause script to terminate
    On Error Resume Next
    
    Dim result
    result = 10 / 0  ' Division by zero
    
    If Err.Number <> 0 Then
        WScript.Echo "Error occurred: " & Err.Description
        WScript.Echo "Error number: " & Err.Number
        WScript.Echo "Error source: " & Err.Source
        Err.Clear
    Else
        WScript.Echo "Result: " & result
    End If
    
    ' Reset error handling
    On Error GoTo 0
    WScript.Echo ""
End Sub

' =============================================================================
' DEMONSTRATION: ON ERROR RESUME NEXT
' =============================================================================

Sub DemonstrateOnErrorResumeNext()
    WScript.Echo "2. On Error Resume Next:"
    
    On Error Resume Next
    
    ' Multiple operations that might fail
    Dim fso, file, content
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Try to open a non-existent file
    Set file = fso.OpenTextFile("C:\NonExistentFile.txt", 1)
    If Err.Number <> 0 Then
        WScript.Echo "Failed to open file: " & Err.Description
        Err.Clear
    End If
    
    ' Try to create object that might not exist
    Dim excel
    Set excel = CreateObject("Excel.Application")
    If Err.Number <> 0 Then
        WScript.Echo "Failed to create Excel object: " & Err.Description
        Err.Clear
    Else
        WScript.Echo "Excel object created successfully"
        excel.Quit
        Set excel = Nothing
    End If
    
    ' Try invalid registry operation
    Dim shell
    Set shell = CreateObject("WScript.Shell")
    Dim regValue
    regValue = shell.RegRead("HKEY_LOCAL_MACHINE\InvalidKey\InvalidValue")
    If Err.Number <> 0 Then
        WScript.Echo "Failed to read registry: " & Err.Description
        Err.Clear
    End If
    
    Set shell = Nothing
    Set fso = Nothing
    On Error GoTo 0
    WScript.Echo ""
End Sub

' =============================================================================
' DEMONSTRATION: ON ERROR GOTO
' =============================================================================

Sub DemonstrateOnErrorGoto()
    WScript.Echo "3. On Error GoTo (Simulated):"
    
    ' VBScript doesn't support "On Error GoTo label" like VBA
    ' But we can simulate it with structured error handling
    
    Call AttemptRiskyOperation()
    WScript.Echo ""
End Sub

Sub AttemptRiskyOperation()
    On Error Resume Next
    
    WScript.Echo "Attempting risky operation..."
    
    ' Simulate various types of errors
    Dim operations
    operations = Array("Division by zero", "Invalid file access", "COM object creation", "Type conversion")
    
    Dim i
    For i = 0 To UBound(operations)
        WScript.Echo "Operation " & (i + 1) & ": " & operations(i)
        
        Select Case i
            Case 0
                ' Division by zero
                Dim result
                result = 100 / 0
                
            Case 1
                ' Invalid file access
                Dim fso, file
                Set fso = CreateObject("Scripting.FileSystemObject")
                Set file = fso.OpenTextFile("Z:\Invalid\Path\File.txt", 1)
                
            Case 2
                ' COM object that might not exist
                Dim obj
                Set obj = CreateObject("NonExistent.Application")
                
            Case 3
                ' Type conversion error
                Dim num
                num = CInt("Not a number")
        End Select
        
        If Err.Number <> 0 Then
            Call HandleError("Operation " & (i + 1), operations(i))
        Else
            WScript.Echo "  Success!"
        End If
    Next
    
    On Error GoTo 0
End Sub

Sub HandleError(context, operation)
    WScript.Echo "  Error in " & context & " (" & operation & "):"
    WScript.Echo "    Number: " & Err.Number
    WScript.Echo "    Description: " & Err.Description
    WScript.Echo "    Source: " & Err.Source
    
    ' Log error details
    Call LogError(context, Err.Number, Err.Description)
    
    Err.Clear
End Sub

' =============================================================================
' DEMONSTRATION: ERROR OBJECT
' =============================================================================

Sub DemonstrateErrorObject()
    WScript.Echo "4. Error Object Properties:"
    
    On Error Resume Next
    
    ' Cause an error to examine the Error object
    Dim invalidArray(5)
    Dim value
    value = invalidArray(10)  ' Array subscript out of bounds
    
    If Err.Number <> 0 Then
        WScript.Echo "Error Object Properties:"
        WScript.Echo "  Number: " & Err.Number & " (0x" & Hex(Err.Number) & ")"
        WScript.Echo "  Description: " & Err.Description
        WScript.Echo "  Source: " & Err.Source
        WScript.Echo "  HelpFile: " & Err.HelpFile
        WScript.Echo "  HelpContext: " & Err.HelpContext
        
        ' Demonstrate error categorization
        WScript.Echo "  Error Category: " & CategorizeError(Err.Number)
        WScript.Echo "  Severity: " & GetErrorSeverity(Err.Number)
        
        Err.Clear
    End If
    
    On Error GoTo 0
    WScript.Echo ""
End Sub

' =============================================================================
' DEMONSTRATION: CUSTOM ERROR HANDLING
' =============================================================================

Sub DemonstrateCustomErrorHandling()
    WScript.Echo "5. Custom Error Handling Functions:"
    
    ' Demonstrate custom error handling wrapper
    Call SafeExecute("FileOperation", "ProcessFile", Array("C:\TestFile.txt"))
    Call SafeExecute("MathOperation", "CalculateSquareRoot", Array(-25))
    Call SafeExecute("ObjectCreation", "CreateCOMObject", Array("Excel.Application"))
    
    WScript.Echo ""
End Sub

Sub SafeExecute(operationType, functionName, parameters)
    On Error Resume Next
    
    WScript.Echo "Executing: " & operationType & " -> " & functionName
    
    ' Call appropriate function based on name
    Select Case functionName
        Case "ProcessFile"
            Call ProcessFile(parameters(0))
        Case "CalculateSquareRoot"
            Call CalculateSquareRoot(parameters(0))
        Case "CreateCOMObject"
            Call CreateCOMObject(parameters(0))
    End Select
    
    If Err.Number <> 0 Then
        Call LogAndDisplayError(operationType, functionName, parameters)
    Else
        WScript.Echo "  Operation completed successfully"
    End If
    
    On Error GoTo 0
End Sub

Sub ProcessFile(filePath)
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FileExists(filePath) Then
        Err.Raise 53, "ProcessFile", "File not found: " & filePath
    End If
    
    ' Process file...
    WScript.Echo "  Processing file: " & filePath
    
    Set fso = Nothing
End Sub

Sub CalculateSquareRoot(number)
    If number < 0 Then
        Err.Raise 5, "CalculateSquareRoot", "Cannot calculate square root of negative number: " & number
    End If
    
    Dim result
    result = Sqr(number)
    WScript.Echo "  Square root of " & number & " is " & result
End Sub

Sub CreateCOMObject(progId)
    Dim obj
    Set obj = CreateObject(progId)
    
    ' If we get here, object was created successfully
    WScript.Echo "  Successfully created: " & progId
    
    ' Clean up
    If progId = "Excel.Application" Then
        obj.Quit
    End If
    Set obj = Nothing
End Sub

Sub LogAndDisplayError(operationType, functionName, parameters)
    WScript.Echo "  ERROR in " & operationType & ":"
    WScript.Echo "    Function: " & functionName
    WScript.Echo "    Parameters: " & Join(parameters, ", ")
    WScript.Echo "    Error: " & Err.Number & " - " & Err.Description
    WScript.Echo "    Recommended Action: " & GetRecommendedAction(Err.Number)
    
    Err.Clear
End Sub

' =============================================================================
' DEMONSTRATION: FILE OPERATION ERRORS
' =============================================================================

Sub DemonstrateFileOperationErrors()
    WScript.Echo "6. File Operation Error Handling:"
    
    On Error Resume Next
    
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Test various file operations that might fail
    Dim testOperations
    testOperations = Array( _
        Array("Read non-existent file", "C:\NonExistent\File.txt", "read"), _
        Array("Write to protected location", "C:\Windows\System32\TestFile.txt", "write"), _
        Array("Delete non-existent file", "C:\DoesNotExist.txt", "delete"), _
        Array("Copy to invalid destination", "C:\Windows\notepad.exe", "Z:\Invalid\Path\") _
    )
    
    Dim i, operation, filePath, action
    For i = 0 To UBound(testOperations)
        operation = testOperations(i)(0)
        filePath = testOperations(i)(1)
        action = testOperations(i)(2)
        
        WScript.Echo "Testing: " & operation
        
        Select Case action
            Case "read"
                Dim file
                Set file = fso.OpenTextFile(filePath, 1)
                
            Case "write"
                Set file = fso.CreateTextFile(filePath, True)
                
            Case "delete"
                fso.DeleteFile filePath
                
            Case "copy"
                fso.CopyFile filePath, testOperations(i)(3)
        End Select
        
        If Err.Number <> 0 Then
            WScript.Echo "  Error: " & GetFileErrorDescription(Err.Number)
            WScript.Echo "  Solution: " & GetFileSolution(Err.Number)
            Err.Clear
        Else
            WScript.Echo "  Success (unexpected!)"
        End If
    Next
    
    Set fso = Nothing
    On Error GoTo 0
    WScript.Echo ""
End Sub

' =============================================================================
' DEMONSTRATION: NETWORK ERRORS
' =============================================================================

Sub DemonstrateNetworkErrors()
    WScript.Echo "7. Network Operation Error Handling:"
    
    On Error Resume Next
    
    ' Test network-related operations
    Dim shell
    Set shell = CreateObject("WScript.Shell")
    
    ' Try to ping non-existent hosts
    Dim hosts
    hosts = Array("192.168.999.999", "nonexistent.invalid.domain.com", "10.0.0.1")
    
    Dim i, host, result
    For i = 0 To UBound(hosts)
        host = hosts(i)
        WScript.Echo "Testing connectivity to: " & host
        
        ' Use ping command (this might timeout)
        result = shell.Run("ping -n 1 -w 1000 " & host, 0, True)
        
        If result = 0 Then
            WScript.Echo "  Host reachable"
        Else
            WScript.Echo "  Host unreachable (Exit code: " & result & ")"
            Call HandleNetworkError(host, result)
        End If
    Next
    
    Set shell = Nothing
    On Error GoTo 0
    WScript.Echo ""
End Sub

Sub HandleNetworkError(host, exitCode)
    Select Case exitCode
        Case 1
            WScript.Echo "    Issue: Host unreachable or request timed out"
        Case 2
            WScript.Echo "    Issue: Invalid hostname or DNS resolution failed"
        Case Else
            WScript.Echo "    Issue: Network error (code " & exitCode & ")"
    End Select
    
    WScript.Echo "    Suggestion: Check network connection and host availability"
End Sub

' =============================================================================
' DEMONSTRATION: REGISTRY ERRORS
' =============================================================================

Sub DemonstrateRegistryErrors()
    WScript.Echo "8. Registry Operation Error Handling:"
    
    On Error Resume Next
    
    Dim shell
    Set shell = CreateObject("WScript.Shell")
    
    ' Test various registry operations that might fail
    Dim regOperations
    regOperations = Array( _
        Array("Read non-existent key", "HKEY_LOCAL_MACHINE\SOFTWARE\NonExistentKey\Value"), _
        Array("Read protected key", "HKEY_LOCAL_MACHINE\SAM\SAM\Domains\Account\Users"), _
        Array("Write to protected location", "HKEY_LOCAL_MACHINE\SYSTEM\Test") _
    )
    
    Dim i, operation, regKey
    For i = 0 To UBound(regOperations)
        operation = regOperations(i)(0)
        regKey = regOperations(i)(1)
        
        WScript.Echo "Testing: " & operation
        WScript.Echo "  Key: " & regKey
        
        If InStr(operation, "Write") > 0 Then
            shell.RegWrite regKey, "Test Value", "REG_SZ"
        Else
            Dim value
            value = shell.RegRead(regKey)
        End If
        
        If Err.Number <> 0 Then
            WScript.Echo "  Error: " & GetRegistryErrorDescription(Err.Number)
            Err.Clear
        Else
            WScript.Echo "  Success"
        End If
    Next
    
    Set shell = Nothing
    On Error GoTo 0
    WScript.Echo ""
End Sub

' =============================================================================
' DEMONSTRATION: ERROR LOGGING
' =============================================================================

Sub DemonstrateErrorLogging()
    WScript.Echo "9. Error Logging System:"
    
    ' Initialize error log
    Call InitializeErrorLog()
    
    ' Generate some test errors for logging
    Call GenerateTestErrors()
    
    ' Display error log summary
    Call DisplayErrorLogSummary()
    
    WScript.Echo ""
End Sub

Sub InitializeErrorLog()
    On Error Resume Next
    
    Dim fso, logFile
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Create error log file
    Set logFile = fso.CreateTextFile("C:\VBScript_Error_Log.txt", True)
    logFile.WriteLine "=== VBScript Error Log ==="
    logFile.WriteLine "Session started: " & Now()
    logFile.WriteLine String(50, "=")
    logFile.Close
    
    Set logFile = Nothing
    Set fso = Nothing
    
    WScript.Echo "Error logging initialized: C:\VBScript_Error_Log.txt"
    On Error GoTo 0
End Sub

Sub GenerateTestErrors()
    On Error Resume Next
    
    ' Generate different types of errors for logging
    Dim errorTests
    errorTests = Array( _
        Array("Math Error", "10/0"), _
        Array("Type Error", "CInt('abc')"), _
        Array("Object Error", "CreateObject('Invalid.Object')"), _
        Array("Array Error", "Access invalid array index") _
    )
    
    Dim i, testName, testCode, result
    For i = 0 To UBound(errorTests)
        testName = errorTests(i)(0)
        testCode = errorTests(i)(1)
        
        ' Execute test code that will generate error
        Select Case i
            Case 0
                result = 10 / 0
            Case 1
                result = CInt("abc")
            Case 2
                Dim obj
                Set obj = CreateObject("Invalid.Object")
            Case 3
                Dim arr(5)
                result = arr(10)
        End Select
        
        If Err.Number <> 0 Then
            Call LogError(testName, Err.Number, Err.Description)
            Err.Clear
        End If
    Next
    
    On Error GoTo 0
End Sub

Sub LogError(context, errorNumber, errorDescription)
    On Error Resume Next
    
    Dim fso, logFile
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Append to error log
    Set logFile = fso.OpenTextFile("C:\VBScript_Error_Log.txt", 8, True) ' ForAppending
    
    logFile.WriteLine Now() & " | " & context & " | Error " & errorNumber & " | " & errorDescription
    logFile.Close
    
    Set logFile = Nothing
    Set fso = Nothing
    
    On Error GoTo 0
End Sub

Sub DisplayErrorLogSummary()
    On Error Resume Next
    
    Dim fso, logFile, content, lines, errorCount
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If fso.FileExists("C:\VBScript_Error_Log.txt") Then
        Set logFile = fso.OpenTextFile("C:\VBScript_Error_Log.txt", 1)
        content = logFile.ReadAll
        logFile.Close
        
        lines = Split(content, vbCrLf)
        errorCount = 0
        
        Dim i
        For i = 0 To UBound(lines)
            If InStr(lines(i), " | Error ") > 0 Then
                errorCount = errorCount + 1
            End If
        Next
        
        WScript.Echo "Error Log Summary:"
        WScript.Echo "  Total errors logged: " & errorCount
        WScript.Echo "  Log file size: " & fso.GetFile("C:\VBScript_Error_Log.txt").Size & " bytes"
        WScript.Echo "  Log location: C:\VBScript_Error_Log.txt"
    End If
    
    Set fso = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' HELPER FUNCTIONS
' =============================================================================

Function CategorizeError(errorNumber)
    Select Case errorNumber
        Case 5, 6, 11, 13
            CategorizeError = "Type/Conversion Error"
        Case 9, 35
            CategorizeError = "Array/Subscript Error"
        Case 53, 70, 71, 75, 76
            CategorizeError = "File/Path Error"
        Case 429, 432
            CategorizeError = "COM/Object Error"
        Case 424, 438
            CategorizeError = "Method/Property Error"
        Case Else
            CategorizeError = "General Error"
    End Select
End Function

Function GetErrorSeverity(errorNumber)
    Select Case errorNumber
        Case 6, 11  ' Overflow, Division by zero
            GetErrorSeverity = "High"
        Case 9, 13  ' Subscript out of range, Type mismatch
            GetErrorSeverity = "Medium"
        Case 53, 429  ' File not found, Object not available
            GetErrorSeverity = "Low"
        Case Else
            GetErrorSeverity = "Medium"
    End Select
End Function

Function GetRecommendedAction(errorNumber)
    Select Case errorNumber
        Case 5
            GetRecommendedAction = "Check variable types and conversion logic"
        Case 6
            GetRecommendedAction = "Verify numeric ranges and calculations"
        Case 9
            GetRecommendedAction = "Check array bounds and indices"
        Case 11
            GetRecommendedAction = "Avoid division by zero, check denominators"
        Case 13
            GetRecommendedAction = "Ensure compatible data types"
        Case 53
            GetRecommendedAction = "Verify file path and file existence"
        Case 429
            GetRecommendedAction = "Check if required application/component is installed"
        Case Else
            GetRecommendedAction = "Review code logic and error context"
    End Select
End Function

Function GetFileErrorDescription(errorNumber)
    Select Case errorNumber
        Case 53
            GetFileErrorDescription = "File or path not found"
        Case 70
            GetFileErrorDescription = "Permission denied (file may be read-only or in use)"
        Case 71
            GetFileErrorDescription = "Disk not ready or media error"
        Case 75
            GetFileErrorDescription = "Path/file access error"
        Case 76
            GetFileErrorDescription = "Path not found"
        Case Else
            GetFileErrorDescription = "File system error (" & errorNumber & ")"
    End Select
End Function

Function GetFileSolution(errorNumber)
    Select Case errorNumber
        Case 53
            GetFileSolution = "Check file path spelling and file existence"
        Case 70
            GetFileSolution = "Run as administrator or check file permissions"
        Case 71
            GetFileSolution = "Check disk/drive availability and media"
        Case 75, 76
            GetFileSolution = "Verify path exists and is accessible"
        Case Else
            GetFileSolution = "Check file system and permissions"
    End Select
End Function

Function GetRegistryErrorDescription(errorNumber)
    Select Case errorNumber
        Case -2147024894  ' 0x80070002
            GetRegistryErrorDescription = "Registry key or value not found"
        Case -2147024891  ' 0x80070005
            GetRegistryErrorDescription = "Access denied (insufficient permissions)"
        Case -2147024809  ' 0x80070057
            GetRegistryErrorDescription = "Invalid parameter or key format"
        Case Else
            GetRegistryErrorDescription = "Registry access error (" & errorNumber & ")"
    End Select
End Function