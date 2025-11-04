' File Management Utility
' This script demonstrates practical file and folder operations in VBScript
' Includes file searching, copying, organizing, and reporting functionality

Option Explicit

' =============================================================================
' MAIN PROGRAM
' =============================================================================

WScript.Echo "=== File Management Utility ==="
WScript.Echo "Advanced VBScript File Operations Demo"
WScript.Echo ""

' Create File System Object
Dim fso
Set fso = CreateObject("Scripting.FileSystemObject")

' Create a test directory structure for demonstration
Call CreateTestEnvironment()

' Demonstrate various file operations
Call DemonstrateFileOperations()
Call DemonstrateFileSearching()
Call DemonstrateFileOrganization()
Call GenerateFileReport()

WScript.Echo ""
WScript.Echo "File management demo completed!"

' Clean up
Set fso = Nothing

' =============================================================================
' SUBROUTINE: CREATE TEST ENVIRONMENT
' =============================================================================

Sub CreateTestEnvironment()
    WScript.Echo "1. Creating test environment..."
    
    Dim testDir, subDir1, subDir2
    testDir = "C:\VBScriptDemo"
    subDir1 = testDir & "\Documents"
    subDir2 = testDir & "\Images"
    
    ' Create directories if they don't exist
    If Not fso.FolderExists(testDir) Then
        fso.CreateFolder(testDir)
        WScript.Echo "Created: " & testDir
    End If
    
    If Not fso.FolderExists(subDir1) Then
        fso.CreateFolder(subDir1)
        WScript.Echo "Created: " & subDir1
    End If
    
    If Not fso.FolderExists(subDir2) Then
        fso.CreateFolder(subDir2)
        WScript.Echo "Created: " & subDir2
    End If
    
    ' Create sample files
    Call CreateSampleFile(testDir & "\readme.txt", "This is a readme file for VBScript demo.")
    Call CreateSampleFile(subDir1 & "\document1.txt", "Sample document content 1.")
    Call CreateSampleFile(subDir1 & "\document2.doc", "Sample Word document content.")
    Call CreateSampleFile(subDir1 & "\spreadsheet.xls", "Sample Excel file content.")
    Call CreateSampleFile(subDir2 & "\image1.jpg", "Sample image file 1.")
    Call CreateSampleFile(subDir2 & "\image2.png", "Sample image file 2.")
    
    WScript.Echo "Test environment created successfully!"
    WScript.Echo ""
End Sub

' =============================================================================
' SUBROUTINE: CREATE SAMPLE FILE
' =============================================================================

Sub CreateSampleFile(filePath, content)
    If Not fso.FileExists(filePath) Then
        Dim file
        Set file = fso.CreateTextFile(filePath, True)
        file.WriteLine(content)
        file.WriteLine("Created on: " & Now())
        file.WriteLine("Size: " & Len(content) & " characters")
        file.Close
        Set file = Nothing
        WScript.Echo "Created file: " & fso.GetFileName(filePath)
    End If
End Sub

' =============================================================================
' SUBROUTINE: DEMONSTRATE FILE OPERATIONS
' =============================================================================

Sub DemonstrateFileOperations()
    WScript.Echo "2. File Operations Demo:"
    
    Dim sourceFile, backupFile, file
    sourceFile = "C:\VBScriptDemo\readme.txt"
    backupFile = "C:\VBScriptDemo\readme_backup.txt"
    
    ' Check if file exists
    If fso.FileExists(sourceFile) Then
        Set file = fso.GetFile(sourceFile)
        
        ' Display file properties
        WScript.Echo "File: " & file.Name
        WScript.Echo "Size: " & file.Size & " bytes"
        WScript.Echo "Created: " & file.DateCreated
        WScript.Echo "Modified: " & file.DateLastModified
        WScript.Echo "Path: " & file.Path
        
        ' Copy file
        fso.CopyFile sourceFile, backupFile
        WScript.Echo "File copied to: " & backupFile
        
        ' Read file content
        Dim textFile, content
        Set textFile = fso.OpenTextFile(sourceFile, 1)
        content = textFile.ReadAll
        textFile.Close
        Set textFile = Nothing
        
        WScript.Echo "File content preview: " & Left(content, 50) & "..."
        
        Set file = Nothing
    End If
    
    WScript.Echo ""
End Sub

' =============================================================================
' SUBROUTINE: DEMONSTRATE FILE SEARCHING
' =============================================================================

Sub DemonstrateFileSearching()
    WScript.Echo "3. File Searching Demo:"
    
    Dim searchPath
    searchPath = "C:\VBScriptDemo"
    
    ' Search for all .txt files
    WScript.Echo "Searching for .txt files in: " & searchPath
    Call SearchFiles(searchPath, "*.txt")
    
    ' Search for all image files
    WScript.Echo "Searching for image files:"
    Call SearchFiles(searchPath & "\Images", "*.jpg")
    Call SearchFiles(searchPath & "\Images", "*.png")
    
    ' Search for files larger than specific size
    WScript.Echo "Files larger than 50 bytes:"
    Call FindLargeFiles(searchPath, 50)
    
    WScript.Echo ""
End Sub

' =============================================================================
' FUNCTION: SEARCH FILES
' =============================================================================

Sub SearchFiles(folderPath, pattern)
    If fso.FolderExists(folderPath) Then
        Dim folder, files, file
        Set folder = fso.GetFolder(folderPath)
        Set files = folder.Files
        
        For Each file In files
            If file.Name Like pattern Then
                WScript.Echo "Found: " & file.Name & " (" & file.Size & " bytes)"
            End If
        Next
        
        Set files = Nothing
        Set folder = Nothing
    End If
End Sub

' =============================================================================
' FUNCTION: FIND LARGE FILES
' =============================================================================

Sub FindLargeFiles(folderPath, minSize)
    If fso.FolderExists(folderPath) Then
        Dim folder, subFolders, files, file, subFolder
        Set folder = fso.GetFolder(folderPath)
        
        ' Check files in current folder
        Set files = folder.Files
        For Each file In files
            If file.Size > minSize Then
                WScript.Echo "Large file: " & file.Name & " (" & file.Size & " bytes)"
            End If
        Next
        
        ' Recursively check subfolders
        Set subFolders = folder.SubFolders
        For Each subFolder In subFolders
            Call FindLargeFiles(subFolder.Path, minSize)
        Next
        
        Set subFolders = Nothing
        Set files = Nothing
        Set folder = Nothing
    End If
End Sub

' =============================================================================
' SUBROUTINE: DEMONSTRATE FILE ORGANIZATION
' =============================================================================

Sub DemonstrateFileOrganization()
    WScript.Echo "4. File Organization Demo:"
    
    Dim basePath, archiveDir
    basePath = "C:\VBScriptDemo"
    archiveDir = basePath & "\Archive"
    
    ' Create archive directory
    If Not fso.FolderExists(archiveDir) Then
        fso.CreateFolder(archiveDir)
        WScript.Echo "Created archive directory: " & archiveDir
    End If
    
    ' Organize files by extension
    Call OrganizeFilesByExtension(basePath & "\Documents")
    
    ' Archive old files (simulate by copying)
    Call ArchiveOldFiles(basePath, archiveDir, 0) ' 0 days old (all files for demo)
    
    WScript.Echo ""
End Sub

' =============================================================================
' FUNCTION: ORGANIZE FILES BY EXTENSION
' =============================================================================

Sub OrganizeFilesByExtension(folderPath)
    If fso.FolderExists(folderPath) Then
        Dim folder, files, file, extension, extFolder
        Set folder = fso.GetFolder(folderPath)
        Set files = folder.Files
        
        WScript.Echo "Organizing files by extension in: " & folderPath
        
        For Each file In files
            extension = LCase(fso.GetExtensionName(file.Name))
            If extension <> "" Then
                extFolder = folderPath & "\" & extension & "_files"
                
                ' Create extension folder if it doesn't exist
                If Not fso.FolderExists(extFolder) Then
                    fso.CreateFolder(extFolder)
                    WScript.Echo "Created folder: " & extFolder
                End If
                
                ' This would move the file in a real scenario
                ' fso.MoveFile file.Path, extFolder & "\" & file.Name
                WScript.Echo "Would organize: " & file.Name & " -> " & extFolder
            End If
        Next
        
        Set files = Nothing
        Set folder = Nothing
    End If
End Sub

' =============================================================================
' FUNCTION: ARCHIVE OLD FILES
' =============================================================================

Sub ArchiveOldFiles(sourcePath, archivePath, daysOld)
    If fso.FolderExists(sourcePath) Then
        Dim folder, files, file, cutoffDate
        Set folder = fso.GetFolder(sourcePath)
        Set files = folder.Files
        
        cutoffDate = DateAdd("d", -daysOld, Now())
        WScript.Echo "Archiving files older than: " & cutoffDate
        
        For Each file In files
            ' For demo, we'll just copy files instead of moving them
            If file.DateLastModified < cutoffDate Or daysOld = 0 Then
                Dim archiveFile
                archiveFile = archivePath & "\" & file.Name
                
                If Not fso.FileExists(archiveFile) Then
                    fso.CopyFile file.Path, archiveFile
                    WScript.Echo "Archived: " & file.Name
                End If
            End If
        Next
        
        Set files = Nothing
        Set folder = Nothing
    End If
End Sub

' =============================================================================
' SUBROUTINE: GENERATE FILE REPORT
' =============================================================================

Sub GenerateFileReport()
    WScript.Echo "5. Generating File Report:"
    
    Dim reportPath, reportFile
    reportPath = "C:\VBScriptDemo\file_report.txt"
    
    Set reportFile = fso.CreateTextFile(reportPath, True)
    
    ' Write report header
    reportFile.WriteLine("=== FILE SYSTEM REPORT ===")
    reportFile.WriteLine("Generated on: " & Now())
    reportFile.WriteLine("Report by: VBScript File Management Utility")
    reportFile.WriteLine("")
    
    ' Generate report content
    Call WriteDirectoryReport(reportFile, "C:\VBScriptDemo")
    
    reportFile.Close
    Set reportFile = Nothing
    
    WScript.Echo "Report generated: " & reportPath
    
    ' Display summary
    Call DisplayReportSummary("C:\VBScriptDemo")
End Sub

' =============================================================================
' FUNCTION: WRITE DIRECTORY REPORT
' =============================================================================

Sub WriteDirectoryReport(reportFile, dirPath)
    If fso.FolderExists(dirPath) Then
        Dim folder, files, subFolders, file, subFolder
        Set folder = fso.GetFolder(dirPath)
        
        reportFile.WriteLine("Directory: " & folder.Path)
        reportFile.WriteLine("Created: " & folder.DateCreated)
        reportFile.WriteLine("")
        
        ' List files
        Set files = folder.Files
        reportFile.WriteLine("Files (" & files.Count & "):")
        For Each file In files
            reportFile.WriteLine("  " & file.Name & " (" & file.Size & " bytes, " & file.DateLastModified & ")")
        Next
        reportFile.WriteLine("")
        
        ' List subdirectories
        Set subFolders = folder.SubFolders
        If subFolders.Count > 0 Then
            reportFile.WriteLine("Subdirectories (" & subFolders.Count & "):")
            For Each subFolder In subFolders
                reportFile.WriteLine("  " & subFolder.Name)
            Next
            reportFile.WriteLine("")
            
            ' Recursively report on subdirectories
            For Each subFolder In subFolders
                Call WriteDirectoryReport(reportFile, subFolder.Path)
            Next
        End If
        
        Set subFolders = Nothing
        Set files = Nothing
        Set folder = Nothing
    End If
End Sub

' =============================================================================
' FUNCTION: DISPLAY REPORT SUMMARY
' =============================================================================

Sub DisplayReportSummary(dirPath)
    Dim totalFiles, totalSize, totalFolders
    totalFiles = 0
    totalSize = 0
    totalFolders = 0
    
    Call CountDirectoryContents(dirPath, totalFiles, totalSize, totalFolders)
    
    WScript.Echo "=== SUMMARY ==="
    WScript.Echo "Total Folders: " & totalFolders
    WScript.Echo "Total Files: " & totalFiles
    WScript.Echo "Total Size: " & FormatNumber(totalSize, 0) & " bytes"
    WScript.Echo "Average File Size: " & FormatNumber(totalSize / totalFiles, 2) & " bytes"
End Sub

' =============================================================================
' FUNCTION: COUNT DIRECTORY CONTENTS (RECURSIVE)
' =============================================================================

Sub CountDirectoryContents(dirPath, ByRef fileCount, ByRef totalSize, ByRef folderCount)
    If fso.FolderExists(dirPath) Then
        Dim folder, files, subFolders, file, subFolder
        Set folder = fso.GetFolder(dirPath)
        
        folderCount = folderCount + 1
        
        Set files = folder.Files
        For Each file In files
            fileCount = fileCount + 1
            totalSize = totalSize + file.Size
        Next
        
        Set subFolders = folder.SubFolders
        For Each subFolder In subFolders
            Call CountDirectoryContents(subFolder.Path, fileCount, totalSize, folderCount)
        Next
        
        Set subFolders = Nothing
        Set files = Nothing
        Set folder = Nothing
    End If
End Sub