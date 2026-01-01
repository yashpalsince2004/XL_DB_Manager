Attribute VB_Name = "LoadDataLauncher"
' ========================================================
' PURPOSE: Launch Python LoadData UI from Excel (Mac/Win)
' ========================================================
Option Explicit

Public Sub LaunchLoadData()
    Dim folder As String
    Dim pyScript As String
    Dim scriptFile As String
    Dim result As String
    
    ' 1. Determine local folder of this workbook
    ' NOTE: On Mac Sandbox, ThisWorkbook.Path might be restricted, but usually readable.
    folder = ThisWorkbook.path
    
    #If Mac Then
        ' ========================================================
        ' MAC OS SPECIFIC LAUNCHER
        ' Uses AppleScriptTask to break sandbox.
        ' REQUIRES:
        '   1. run_loaddata.sh to be executable (chmod +x)
        '   2. LoadDataLauncher.scpt in ~/Library/Application Scripts/com.microsoft.Excel/
        ' ========================================================
        
        ' Ensure the shell script path is correct
        scriptFile = folder & "/run_loaddata.sh"
        
        ' Call the AppleScript file 'LoadDataLauncher.scpt', handler 'runLoader'
        ' Pass the path to the shell script as argument
        On Error Resume Next
        result = AppleScriptTask("LoadDataLauncher.scpt", "runLoader", scriptFile)
        
        If Err.Number <> 0 Then
            MsgBox "Mac Launch Error: " & Err.Description & vbCrLf & vbCrLf & _
                   "Ensure 'LoadDataLauncher.scpt' is in '~/Library/Application Scripts/com.microsoft.Excel/'", vbCritical
        Else
            ' Optional success message (or silence)
            ' MsgBox "Launched: " & result
        End If
        On Error GoTo 0
        
    #Else
        ' ========================================================
        ' WINDOWS SPECIFIC LAUNCHER
        ' ========================================================
        Dim wsh As Object
        Dim cmd As String
        Dim pyExe As String
        
        pyScript = folder & "\LoadData.py"
        pyExe = folder & "\venv\Scripts\pythonw.exe"
        
        If Dir(pyExe) = "" Then pyExe = folder & "\pythonw.exe"
        If Dir(pyExe) = "" Then pyExe = "pythonw"
        
        If Dir(pyScript) = "" Then
            MsgBox "File not found: " & pyScript, vbCritical
            Exit Sub
        End If
        
        cmd = """" & pyExe & """ """ & pyScript & """"
        
        On Error Resume Next
        Set wsh = CreateObject("WScript.Shell")
        wsh.Run cmd, 1, False
        If Err.Number <> 0 Then MsgBox "Win Launch Error: " & Err.Description, vbCritical
        On Error GoTo 0
        
    #End If

End Sub
