' Windows Service Manager
' This script demonstrates service management operations
' Can start, stop, query, and configure Windows services

Option Explicit

' =============================================================================
' MAIN PROGRAM
' =============================================================================

WScript.Echo "=== Windows Service Manager ==="
WScript.Echo "VBScript Service Administration Tool"
WScript.Echo ""

' Menu-driven service management
Call DisplayMenu()

' =============================================================================
' SUBROUTINE: DISPLAY MENU
' =============================================================================

Sub DisplayMenu()
    Dim choice
    
    Do
        WScript.Echo "Service Management Options:"
        WScript.Echo "1. List all services"
        WScript.Echo "2. List running services only"
        WScript.Echo "3. List stopped services only"
        WScript.Echo "4. Get service details"
        WScript.Echo "5. Start a service"
        WScript.Echo "6. Stop a service"
        WScript.Echo "7. Restart a service"
        WScript.Echo "8. Change service startup type"
        WScript.Echo "9. Search services by name"
        WScript.Echo "10. Monitor service status"
        WScript.Echo "11. Export service list to file"
        WScript.Echo "0. Exit"
        WScript.Echo ""
        
        choice = InputBox("Enter your choice (0-11):", "Service Manager")
        
        If choice = "" Or choice = "0" Then
            Exit Do
        End If
        
        WScript.Echo ""
        
        Select Case CInt(choice)
            Case 1
                Call ListAllServices()
            Case 2
                Call ListServicesByState("Running")
            Case 3
                Call ListServicesByState("Stopped")
            Case 4
                Call GetServiceDetails()
            Case 5
                Call StartService()
            Case 6
                Call StopService()
            Case 7
                Call RestartService()
            Case 8
                Call ChangeServiceStartupType()
            Case 9
                Call SearchServices()
            Case 10
                Call MonitorServiceStatus()
            Case 11
                Call ExportServiceList()
            Case Else
                WScript.Echo "Invalid choice. Please try again."
        End Select
        
        WScript.Echo ""
        WScript.Echo String(50, "-")
        WScript.Echo ""
        
    Loop
    
    WScript.Echo "Service Manager exiting..."
End Sub

' =============================================================================
' SUBROUTINE: LIST ALL SERVICES
' =============================================================================

Sub ListAllServices()
    WScript.Echo "All Windows Services:"
    WScript.Echo ""
    
    On Error Resume Next
    Dim wmi, services, service, count
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service ORDER BY DisplayName")
    
    count = 0
    For Each service In services
        count = count + 1
        WScript.Echo count & ". " & service.DisplayName
        WScript.Echo "   Service Name: " & service.Name
        WScript.Echo "   Status: " & service.State
        WScript.Echo "   Startup Type: " & service.StartMode
        WScript.Echo "   Account: " & service.StartName
        WScript.Echo ""
    Next
    
    WScript.Echo "Total services found: " & count
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: LIST SERVICES BY STATE
' =============================================================================

Sub ListServicesByState(targetState)
    WScript.Echo targetState & " Services:"
    WScript.Echo ""
    
    On Error Resume Next
    Dim wmi, services, service, count
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service WHERE State = '" & targetState & "' ORDER BY DisplayName")
    
    count = 0
    For Each service In services
        count = count + 1
        WScript.Echo count & ". " & service.DisplayName & " (" & service.Name & ")"
        WScript.Echo "   Startup Type: " & service.StartMode
        If targetState = "Running" Then
            WScript.Echo "   Process ID: " & service.ProcessId
        End If
        WScript.Echo ""
    Next
    
    WScript.Echo "Total " & LCase(targetState) & " services: " & count
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: GET SERVICE DETAILS
' =============================================================================

Sub GetServiceDetails()
    Dim serviceName
    serviceName = InputBox("Enter service name:", "Service Details")
    
    If serviceName = "" Then Exit Sub
    
    On Error Resume Next
    Dim wmi, services, service
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service WHERE Name = '" & serviceName & "'")
    
    If services.Count = 0 Then
        WScript.Echo "Service '" & serviceName & "' not found."
        Exit Sub
    End If
    
    For Each service In services
        WScript.Echo "=== Service Details ==="
        WScript.Echo "Display Name: " & service.DisplayName
        WScript.Echo "Service Name: " & service.Name
        WScript.Echo "Description: " & service.Description
        WScript.Echo "Status: " & service.State
        WScript.Echo "Startup Type: " & service.StartMode
        WScript.Echo "Service Account: " & service.StartName
        WScript.Echo "Executable Path: " & service.PathName
        WScript.Echo "Service Type: " & GetServiceType(service.ServiceType)
        WScript.Echo "Accept Stop: " & service.AcceptStop
        WScript.Echo "Accept Pause: " & service.AcceptPause
        
        If service.State = "Running" Then
            WScript.Echo "Process ID: " & service.ProcessId
            Call GetProcessInfo(service.ProcessId)
        End If
        
        WScript.Echo "Started: " & service.Started
        WScript.Echo "Error Control: " & GetErrorControl(service.ErrorControl)
        WScript.Echo "Tag ID: " & service.TagId
        
        ' Get dependencies
        Call GetServiceDependencies(service.Name)
    Next
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: START SERVICE
' =============================================================================

Sub StartService()
    Dim serviceName
    serviceName = InputBox("Enter service name to start:", "Start Service")
    
    If serviceName = "" Then Exit Sub
    
    On Error Resume Next
    Dim wmi, services, service, result
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service WHERE Name = '" & serviceName & "'")
    
    If services.Count = 0 Then
        WScript.Echo "Service '" & serviceName & "' not found."
        Exit Sub
    End If
    
    For Each service In services
        If service.State = "Running" Then
            WScript.Echo "Service '" & service.DisplayName & "' is already running."
        Else
            WScript.Echo "Starting service '" & service.DisplayName & "'..."
            result = service.StartService()
            
            Select Case result
                Case 0
                    WScript.Echo "Service started successfully."
                Case 2
                    WScript.Echo "Access denied. Run as administrator."
                Case 3
                    WScript.Echo "Service has dependent services."
                Case 5
                    WScript.Echo "Service cannot accept control messages."
                Case 10
                    WScript.Echo "Service is already running."
                Case Else
                    WScript.Echo "Error starting service. Error code: " & result
            End Select
        End If
    Next
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: STOP SERVICE
' =============================================================================

Sub StopService()
    Dim serviceName
    serviceName = InputBox("Enter service name to stop:", "Stop Service")
    
    If serviceName = "" Then Exit Sub
    
    On Error Resume Next
    Dim wmi, services, service, result
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service WHERE Name = '" & serviceName & "'")
    
    If services.Count = 0 Then
        WScript.Echo "Service '" & serviceName & "' not found."
        Exit Sub
    End If
    
    For Each service In services
        If service.State = "Stopped" Then
            WScript.Echo "Service '" & service.DisplayName & "' is already stopped."
        Else
            If Not service.AcceptStop Then
                WScript.Echo "Service '" & service.DisplayName & "' cannot be stopped."
                Exit Sub
            End If
            
            WScript.Echo "Stopping service '" & service.DisplayName & "'..."
            result = service.StopService()
            
            Select Case result
                Case 0
                    WScript.Echo "Service stopped successfully."
                Case 2
                    WScript.Echo "Access denied. Run as administrator."
                Case 3
                    WScript.Echo "Service has dependent services."
                Case 5
                    WScript.Echo "Service cannot accept control messages."
                Case Else
                    WScript.Echo "Error stopping service. Error code: " & result
            End Select
        End If
    Next
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: RESTART SERVICE
' =============================================================================

Sub RestartService()
    Dim serviceName
    serviceName = InputBox("Enter service name to restart:", "Restart Service")
    
    If serviceName = "" Then Exit Sub
    
    WScript.Echo "Restarting service '" & serviceName & "'..."
    
    ' First stop the service
    Call StopServiceByName(serviceName)
    
    ' Wait a moment
    WScript.Sleep(2000)
    
    ' Then start the service
    Call StartServiceByName(serviceName)
End Sub

' =============================================================================
' SUBROUTINE: CHANGE SERVICE STARTUP TYPE
' =============================================================================

Sub ChangeServiceStartupType()
    Dim serviceName, startupType
    serviceName = InputBox("Enter service name:", "Change Startup Type")
    
    If serviceName = "" Then Exit Sub
    
    WScript.Echo "Startup Types:"
    WScript.Echo "1. Automatic"
    WScript.Echo "2. Manual"
    WScript.Echo "3. Disabled"
    
    startupType = InputBox("Enter startup type (1-3):", "Startup Type")
    
    Dim startMode
    Select Case startupType
        Case "1"
            startMode = "Automatic"
        Case "2"
            startMode = "Manual"
        Case "3"
            startMode = "Disabled"
        Case Else
            WScript.Echo "Invalid startup type."
            Exit Sub
    End Select
    
    On Error Resume Next
    Dim wmi, services, service, result
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service WHERE Name = '" & serviceName & "'")
    
    If services.Count = 0 Then
        WScript.Echo "Service '" & serviceName & "' not found."
        Exit Sub
    End If
    
    For Each service In services
        WScript.Echo "Changing startup type for '" & service.DisplayName & "' to " & startMode & "..."
        result = service.ChangeStartMode(startMode)
        
        Select Case result
            Case 0
                WScript.Echo "Startup type changed successfully."
            Case 2
                WScript.Echo "Access denied. Run as administrator."
            Case Else
                WScript.Echo "Error changing startup type. Error code: " & result
        End Select
    Next
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: SEARCH SERVICES
' =============================================================================

Sub SearchServices()
    Dim searchTerm
    searchTerm = InputBox("Enter search term:", "Search Services")
    
    If searchTerm = "" Then Exit Sub
    
    WScript.Echo "Searching for services containing '" & searchTerm & "'..."
    WScript.Echo ""
    
    On Error Resume Next
    Dim wmi, services, service, count
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service")
    
    count = 0
    For Each service In services
        If InStr(LCase(service.DisplayName), LCase(searchTerm)) > 0 Or _
           InStr(LCase(service.Name), LCase(searchTerm)) > 0 Or _
           InStr(LCase(service.Description), LCase(searchTerm)) > 0 Then
            count = count + 1
            WScript.Echo count & ". " & service.DisplayName & " (" & service.Name & ")"
            WScript.Echo "   Status: " & service.State
            WScript.Echo "   Description: " & Left(service.Description, 80) & "..."
            WScript.Echo ""
        End If
    Next
    
    If count = 0 Then
        WScript.Echo "No services found matching '" & searchTerm & "'."
    Else
        WScript.Echo "Found " & count & " services matching '" & searchTerm & "'."
    End If
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

' =============================================================================
' SUBROUTINE: MONITOR SERVICE STATUS
' =============================================================================

Sub MonitorServiceStatus()
    Dim serviceName, duration, interval
    serviceName = InputBox("Enter service name to monitor:", "Monitor Service")
    
    If serviceName = "" Then Exit Sub
    
    duration = InputBox("Enter monitoring duration in seconds (default 60):", "Monitor Duration", "60")
    If duration = "" Then duration = 60
    
    interval = InputBox("Enter check interval in seconds (default 5):", "Check Interval", "5")
    If interval = "" Then interval = 5
    
    WScript.Echo "Monitoring service '" & serviceName & "' for " & duration & " seconds..."
    WScript.Echo "Check interval: " & interval & " seconds"
    WScript.Echo ""
    
    Dim startTime, currentTime, checks
    startTime = Timer
    checks = 0
    
    Do While (Timer - startTime) < CDbl(duration)
        checks = checks + 1
        WScript.Echo "Check #" & checks & " at " & Now() & ":"
        Call DisplayServiceStatus(serviceName)
        WScript.Echo ""
        
        WScript.Sleep(CLng(interval) * 1000)
    Loop
    
    WScript.Echo "Monitoring completed. Total checks: " & checks
End Sub

' =============================================================================
' SUBROUTINE: EXPORT SERVICE LIST
' =============================================================================

Sub ExportServiceList()
    Dim filePath
    filePath = "C:\ServiceList_" & Year(Now()) & Month(Now()) & Day(Now()) & ".csv"
    
    On Error Resume Next
    Dim fso, file
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set file = fso.CreateTextFile(filePath, True)
    
    ' Write CSV header
    file.WriteLine("Display Name,Service Name,Status,Startup Type,Account,Description")
    
    Dim wmi, services, service
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service ORDER BY DisplayName")
    
    For Each service In services
        file.WriteLine(Chr(34) & service.DisplayName & Chr(34) & "," & _
                      Chr(34) & service.Name & Chr(34) & "," & _
                      Chr(34) & service.State & Chr(34) & "," & _
                      Chr(34) & service.StartMode & Chr(34) & "," & _
                      Chr(34) & service.StartName & Chr(34) & "," & _
                      Chr(34) & Replace(service.Description, Chr(34), Chr(34) & Chr(34)) & Chr(34))
    Next
    
    file.Close
    Set file = Nothing
    Set fso = Nothing
    Set services = Nothing
    Set wmi = Nothing
    
    WScript.Echo "Service list exported to: " & filePath
    On Error GoTo 0
End Sub

' =============================================================================
' HELPER FUNCTIONS
' =============================================================================

Sub DisplayServiceStatus(serviceName)
    On Error Resume Next
    Dim wmi, services, service
    Set wmi = GetObject("winmgmts:")
    Set services = wmi.ExecQuery("SELECT * FROM Win32_Service WHERE Name = '" & serviceName & "'")
    
    If services.Count = 0 Then
        WScript.Echo "Service '" & serviceName & "' not found."
    Else
        For Each service In services
            WScript.Echo "  " & service.DisplayName & ": " & service.State
        Next
    End If
    
    Set services = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

Sub StopServiceByName(serviceName)
    On Error Resume Next
    Dim wmi, service
    Set wmi = GetObject("winmgmts:")
    Set service = wmi.Get("Win32_Service.Name='" & serviceName & "'")
    
    If Not service Is Nothing Then
        service.StopService()
    End If
    
    Set service = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

Sub StartServiceByName(serviceName)
    On Error Resume Next
    Dim wmi, service
    Set wmi = GetObject("winmgmts:")
    Set service = wmi.Get("Win32_Service.Name='" & serviceName & "'")
    
    If Not service Is Nothing Then
        service.StartService()
    End If
    
    Set service = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

Sub GetServiceDependencies(serviceName)
    On Error Resume Next
    Dim wmi, dependencies, dependency
    Set wmi = GetObject("winmgmts:")
    Set dependencies = wmi.ExecQuery("SELECT * FROM Win32_DependentService WHERE Antecedent LIKE '%Name=" & Chr(34) & serviceName & Chr(34) & "%'")
    
    If dependencies.Count > 0 Then
        WScript.Echo "Dependencies:"
        For Each dependency In dependencies
            WScript.Echo "  - " & dependency.Dependent
        Next
    End If
    
    Set dependencies = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

Sub GetProcessInfo(processId)
    If processId = 0 Then Exit Sub
    
    On Error Resume Next
    Dim wmi, processes, process
    Set wmi = GetObject("winmgmts:")
    Set processes = wmi.ExecQuery("SELECT * FROM Win32_Process WHERE ProcessId = " & processId)
    
    For Each process In processes
        WScript.Echo "Memory Usage: " & FormatNumber(process.WorkingSetSize / (1024^2), 1) & " MB"
        WScript.Echo "CPU Time: " & process.UserModeTime
    Next
    
    Set processes = Nothing
    Set wmi = Nothing
    On Error GoTo 0
End Sub

Function GetServiceType(serviceType)
    Select Case serviceType
        Case 1
            GetServiceType = "Kernel Driver"
        Case 2
            GetServiceType = "File System Driver"
        Case 4
            GetServiceType = "Adapter"
        Case 16
            GetServiceType = "Own Process"
        Case 32
            GetServiceType = "Share Process"
        Case Else
            GetServiceType = "Unknown (" & serviceType & ")"
    End Select
End Function

Function GetErrorControl(errorControl)
    Select Case errorControl
        Case 0
            GetErrorControl = "Ignore"
        Case 1
            GetErrorControl = "Normal"
        Case 2
            GetErrorControl = "Severe"
        Case 3
            GetErrorControl = "Critical"
        Case Else
            GetErrorControl = "Unknown"
    End Select
End Function