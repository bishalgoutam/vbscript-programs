' System Information Utility
' This script demonstrates WMI usage for system administration tasks
' Collects comprehensive system information and generates reports

Option Explicit

' =============================================================================
' MAIN PROGRAM
' =============================================================================

WScript.Echo "=== System Information Utility ==="
WScript.Echo "Advanced VBScript System Administration Demo"
WScript.Echo ""

' Get Computer Information
Call GetComputerInfo()
Call GetOperatingSystemInfo()
Call GetProcessorInfo()
Call GetMemoryInfo()
Call GetDiskInfo()
Call GetNetworkInfo()
Call GetInstalledSoftware()
Call GetRunningProcesses()
Call GetSystemServices()
Call GenerateSystemReport()

WScript.Echo ""
WScript.Echo "System information gathering completed!"

' =============================================================================
' SUBROUTINE: GET COMPUTER INFO
' =============================================================================

Sub GetComputerInfo()
    WScript.Echo "1. Computer Information:"
    
    On Error Resume Next
    Dim wmi, computers, computer
    Set wmi = GetObject("winmgmts:")
    Set computers = wmi.ExecQuery("SELECT * FROM Win32_ComputerSystem")
    
    For Each computer In computers
        WScript.Echo "Computer Name: " & computer.Name
        WScript.Echo "Manufacturer: " & computer.Manufacturer
        WScript.Echo "Model: " & computer.Model
        WScript.Echo "Domain: " & computer.Domain
        WScript.Echo "Owner: " & computer.PrimaryOwnerName
        WScript.Echo "Total Physical Memory: " & FormatNumber(computer.TotalPhysicalMemory / (1024^3), 2) & " GB"
        WScript.Echo "Number of Processors: " & computer.NumberOfProcessors
    Next
    
    Set computers = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET OPERATING SYSTEM INFO
' =============================================================================

Sub GetOperatingSystemInfo()
    WScript.Echo "2. Operating System Information:"
    
    On Error Resume Next
    Dim wmi, oses, os
    Set wmi = GetObject("winmgmts:")
    Set oses = wmi.ExecQuery("SELECT * FROM Win32_OperatingSystem")
    
    For Each os In oses
        WScript.Echo "OS Name: " & os.Caption
        WScript.Echo "Version: " & os.Version
        WScript.Echo "Build Number: " & os.BuildNumber
        WScript.Echo "Service Pack: " & os.ServicePackMajorVersion & "." & os.ServicePackMinorVersion
        WScript.Echo "Architecture: " & os.OSArchitecture
        WScript.Echo "Install Date: " & ConvertWMIDate(os.InstallDate)
        WScript.Echo "Last Boot: " & ConvertWMIDate(os.LastBootUpTime)
        WScript.Echo "System Directory: " & os.SystemDirectory
        WScript.Echo "Available Memory: " & FormatNumber(os.AvailablePhysicalMemory / 1024, 0) & " MB"
    Next
    
    Set oses = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET PROCESSOR INFO
' =============================================================================

Sub GetProcessorInfo()
    WScript.Echo "3. Processor Information:"
    
    On Error Resume Next
    Dim wmi, processors, processor, processorCount
    Set wmi = GetObject("winmgmts:")
    Set processors = wmi.ExecQuery("SELECT * FROM Win32_Processor")
    
    processorCount = 0
    For Each processor In processors
        processorCount = processorCount + 1
        WScript.Echo "Processor " & processorCount & ":"
        WScript.Echo "  Name: " & processor.Name
        WScript.Echo "  Manufacturer: " & processor.Manufacturer
        WScript.Echo "  Architecture: " & GetProcessorArchitecture(processor.Architecture)
        WScript.Echo "  Max Clock Speed: " & processor.MaxClockSpeed & " MHz"
        WScript.Echo "  Current Clock Speed: " & processor.CurrentClockSpeed & " MHz"
        WScript.Echo "  Number of Cores: " & processor.NumberOfCores
        WScript.Echo "  Number of Logical Processors: " & processor.NumberOfLogicalProcessors
        WScript.Echo "  L2 Cache Size: " & processor.L2CacheSize & " KB"
        WScript.Echo "  L3 Cache Size: " & processor.L3CacheSize & " KB"
    Next
    
    Set processors = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET MEMORY INFO
' =============================================================================

Sub GetMemoryInfo()
    WScript.Echo "4. Memory Information:"
    
    On Error Resume Next
    Dim wmi, memoryModules, memory, totalMemory, moduleCount
    Set wmi = GetObject("winmgmts:")
    Set memoryModules = wmi.ExecQuery("SELECT * FROM Win32_PhysicalMemory")
    
    totalMemory = 0
    moduleCount = 0
    
    For Each memory In memoryModules
        moduleCount = moduleCount + 1
        totalMemory = totalMemory + memory.Capacity
        
        WScript.Echo "Memory Module " & moduleCount & ":"
        WScript.Echo "  Capacity: " & FormatNumber(memory.Capacity / (1024^3), 2) & " GB"
        WScript.Echo "  Speed: " & memory.Speed & " MHz"
        WScript.Echo "  Type: " & GetMemoryType(memory.MemoryType)
        WScript.Echo "  Manufacturer: " & memory.Manufacturer
        WScript.Echo "  Part Number: " & memory.PartNumber
        WScript.Echo "  Serial Number: " & memory.SerialNumber
    Next
    
    WScript.Echo "Total Installed Memory: " & FormatNumber(totalMemory / (1024^3), 2) & " GB"
    
    Set memoryModules = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET DISK INFO
' =============================================================================

Sub GetDiskInfo()
    WScript.Echo "5. Disk Information:"
    
    On Error Resume Next
    Dim wmi, disks, disk
    Set wmi = GetObject("winmgmts:")
    Set disks = wmi.ExecQuery("SELECT * FROM Win32_LogicalDisk")
    
    For Each disk In disks
        If disk.DriveType = 3 Then ' Fixed disk
            WScript.Echo "Drive " & disk.DeviceID
            WScript.Echo "  Label: " & disk.VolumeName
            WScript.Echo "  File System: " & disk.FileSystem
            WScript.Echo "  Total Size: " & FormatNumber(disk.Size / (1024^3), 2) & " GB"
            WScript.Echo "  Free Space: " & FormatNumber(disk.FreeSpace / (1024^3), 2) & " GB"
            WScript.Echo "  Used Space: " & FormatNumber((disk.Size - disk.FreeSpace) / (1024^3), 2) & " GB"
            WScript.Echo "  % Free: " & FormatNumber((disk.FreeSpace / disk.Size) * 100, 1) & "%"
        End If
    Next
    
    ' Physical disk information
    Set disks = wmi.ExecQuery("SELECT * FROM Win32_DiskDrive")
    For Each disk In disks
        WScript.Echo "Physical Disk: " & disk.Model
        WScript.Echo "  Size: " & FormatNumber(disk.Size / (1024^3), 2) & " GB"
        WScript.Echo "  Interface: " & disk.InterfaceType
        WScript.Echo "  Serial Number: " & disk.SerialNumber
    Next
    
    Set disks = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET NETWORK INFO
' =============================================================================

Sub GetNetworkInfo()
    WScript.Echo "6. Network Information:"
    
    On Error Resume Next
    Dim wmi, adapters, adapter
    Set wmi = GetObject("winmgmts:")
    Set adapters = wmi.ExecQuery("SELECT * FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled = True")
    
    For Each adapter In adapters
        WScript.Echo "Network Adapter: " & adapter.Description
        If Not IsNull(adapter.IPAddress) Then
            WScript.Echo "  IP Address: " & Join(adapter.IPAddress, ", ")
        End If
        If Not IsNull(adapter.IPSubnet) Then
            WScript.Echo "  Subnet Mask: " & Join(adapter.IPSubnet, ", ")
        End If
        If Not IsNull(adapter.DefaultIPGateway) Then
            WScript.Echo "  Default Gateway: " & Join(adapter.DefaultIPGateway, ", ")
        End If
        If Not IsNull(adapter.DNSServerSearchOrder) Then
            WScript.Echo "  DNS Servers: " & Join(adapter.DNSServerSearchOrder, ", ")
        End If
        WScript.Echo "  DHCP Enabled: " & adapter.DHCPEnabled
        WScript.Echo "  MAC Address: " & adapter.MACAddress
    Next
    
    Set adapters = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET INSTALLED SOFTWARE
' =============================================================================

Sub GetInstalledSoftware()
    WScript.Echo "7. Installed Software (Top 10):"
    
    On Error Resume Next
    Dim wmi, software, app, count
    Set wmi = GetObject("winmgmts:")
    Set software = wmi.ExecQuery("SELECT * FROM Win32_Product")
    
    count = 0
    For Each app In software
        If count < 10 Then
            WScript.Echo "  " & app.Name & " (Version: " & app.Version & ")"
            count = count + 1
        Else
            Exit For
        End If
    Next
    
    WScript.Echo "  ... and more (showing first 10 only)"
    
    Set software = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET RUNNING PROCESSES
' =============================================================================

Sub GetRunningProcesses()
    WScript.Echo "8. Running Processes (Top 10 by Memory Usage):"
    
    On Error Resume Next
    Dim wmi, processes, process, processArray(), i, j, temp
    Set wmi = GetObject("winmgmts:")
    Set processes = wmi.ExecQuery("SELECT * FROM Win32_Process")
    
    ' Collect processes into array for sorting
    i = 0
    For Each process In processes
        ReDim Preserve processArray(i)
        Set processArray(i) = process
        i = i + 1
    Next
    
    ' Simple bubble sort by memory usage (top 10)
    For i = 0 To UBound(processArray) - 1
        For j = i + 1 To UBound(processArray)
            If CLng(processArray(i).WorkingSetSize) < CLng(processArray(j).WorkingSetSize) Then
                Set temp = processArray(i)
                Set processArray(i) = processArray(j)
                Set processArray(j) = temp
            End If
        Next
        
        ' Display top 10
        If i < 10 Then
            WScript.Echo "  " & processArray(i).Name & " (PID: " & processArray(i).ProcessId & _
                        ", Memory: " & FormatNumber(processArray(i).WorkingSetSize / (1024^2), 1) & " MB)"
        End If
    Next
    
    Set processes = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET SYSTEM SERVICES
' =============================================================================

Sub GetSystemServices()
    WScript.Echo "9. System Services Status:"
    
    On Error Resume Next
    Dim wmi, services, service, runningCount, stoppedCount
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service")
    
    runningCount = 0
    stoppedCount = 0
    
    For Each service In services
        If service.State = "Running" Then
            runningCount = runningCount + 1
        Else
            stoppedCount = stoppedCount + 1
        End If
    Next
    
    WScript.Echo "  Total Services: " & (runningCount + stoppedCount)
    WScript.Echo "  Running Services: " & runningCount
    WScript.Echo "  Stopped Services: " & stoppedCount
    
    ' Show some critical services
    WScript.Echo "  Critical Service Status:"
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service WHERE Name IN ('Spooler', 'Themes', 'AudioSrv', 'BITS', 'Netlogon')")
    For Each service In services
        WScript.Echo "    " & service.DisplayName & ": " & service.State
    Next
    
    Set services = Nothing
    Set wmi = Nothing
    WScript.Echo ""
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GENERATE SYSTEM REPORT
' =============================================================================

Sub GenerateSystemReport()
    WScript.Echo "10. Generating System Report..."
    
    Dim fso, reportFile, reportPath
    Set fso = CreateObject("Scripting.FileSystemObject")
    reportPath = "C:\SystemReport_" & Year(Now()) & Month(Now()) & Day(Now()) & "_" & _
                 Hour(Now()) & Minute(Now()) & ".txt"
    
    Set reportFile = fso.CreateTextFile(reportPath, True)
    
    reportFile.WriteLine("=== SYSTEM INFORMATION REPORT ===")
    reportFile.WriteLine("Generated on: " & Now())
    reportFile.WriteLine("Generated by: VBScript System Information Utility")
    reportFile.WriteLine("")
    
    ' Add system summary
    Call WriteSystemSummary(reportFile)
    
    reportFile.Close
    Set reportFile = Nothing
    Set fso = Nothing
    
    WScript.Echo "System report saved to: " & reportPath
End Sub

' =============================================================================
' FUNCTION: WRITE SYSTEM SUMMARY
' =============================================================================

Sub WriteSystemSummary(reportFile)
    On Error Resume Next
    
    Dim wmi, computer, os
    Set wmi = GetObject("winmgmts:")
    
    ' Computer info
    Set computer = wmi.ExecQuery("SELECT * FROM Win32_ComputerSystem").ItemIndex(0)
    reportFile.WriteLine("COMPUTER INFORMATION:")
    reportFile.WriteLine("Name: " & computer.Name)
    reportFile.WriteLine("Manufacturer: " & computer.Manufacturer)
    reportFile.WriteLine("Model: " & computer.Model)
    reportFile.WriteLine("")
    
    ' OS info
    Set os = wmi.ExecQuery("SELECT * FROM Win32_OperatingSystem").ItemIndex(0)
    reportFile.WriteLine("OPERATING SYSTEM:")
    reportFile.WriteLine("Name: " & os.Caption)
    reportFile.WriteLine("Version: " & os.Version)
    reportFile.WriteLine("Architecture: " & os.OSArchitecture)
    reportFile.WriteLine("Install Date: " & ConvertWMIDate(os.InstallDate))
    reportFile.WriteLine("")
    
    reportFile.WriteLine("SYSTEM PERFORMANCE:")
    reportFile.WriteLine("Total Memory: " & FormatNumber(computer.TotalPhysicalMemory / (1024^3), 2) & " GB")
    reportFile.WriteLine("Available Memory: " & FormatNumber(os.AvailablePhysicalMemory / 1024, 0) & " MB")
    reportFile.WriteLine("Memory Usage: " & FormatNumber(((computer.TotalPhysicalMemory - (os.AvailablePhysicalMemory * 1024)) / computer.TotalPhysicalMemory) * 100, 1) & "%")
    
    Set os = Nothing
    Set computer = Nothing
    Set wmi = Nothing
    
    On Error GoTo 0
End Sub

' =============================================================================
' HELPER FUNCTIONS
' =============================================================================

Function ConvertWMIDate(wmiDate)
    If IsNull(wmiDate) Or wmiDate = "" Then
        ConvertWMIDate = "N/A"
        Exit Function
    End If
    
    Dim year, month, day, hour, minute, second
    year = Left(wmiDate, 4)
    month = Mid(wmiDate, 5, 2)
    day = Mid(wmiDate, 7, 2)
    hour = Mid(wmiDate, 9, 2)
    minute = Mid(wmiDate, 11, 2)
    second = Mid(wmiDate, 13, 2)
    
    ConvertWMIDate = month & "/" & day & "/" & year & " " & hour & ":" & minute & ":" & second
End Function

Function GetProcessorArchitecture(arch)
    Select Case arch
        Case 0
            GetProcessorArchitecture = "x86"
        Case 1
            GetProcessorArchitecture = "MIPS"
        Case 2
            GetProcessorArchitecture = "Alpha"
        Case 3
            GetProcessorArchitecture = "PowerPC"
        Case 6
            GetProcessorArchitecture = "Intel Itanium"
        Case 9
            GetProcessorArchitecture = "x64"
        Case Else
            GetProcessorArchitecture = "Unknown"
    End Select
End Function

Function GetMemoryType(memType)
    Select Case memType
        Case 20
            GetMemoryType = "DDR"
        Case 21
            GetMemoryType = "DDR2"
        Case 24
            GetMemoryType = "DDR3"
        Case 26
            GetMemoryType = "DDR4"
        Case Else
            GetMemoryType = "Unknown"
    End Select
End Function