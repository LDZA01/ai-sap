Option Explicit

'====================================================
' SAP Login Automation
' Read config from Excel
' Handle Multiple Logon Popup
'====================================================

Dim fso
Dim scriptFolder
Dim excelPath

Set fso = CreateObject("Scripting.FileSystemObject")

scriptFolder = fso.GetParentFolderName(WScript.ScriptFullName)
excelPath = scriptFolder & "\config.xlsx"

If Not fso.FileExists(excelPath) Then
MsgBox "Config file not found : " & excelPath, vbCritical
WScript.Quit
End If

'====================================================
' Read Excel Config
'====================================================

Dim xl
Dim wb
Dim ws

On Error Resume Next

Set xl = CreateObject("Excel.Application")
xl.Visible = False

Set wb = xl.Workbooks.Open(excelPath)

If Err.Number <> 0 Then
MsgBox "Cannot open Excel file : " & excelPath, vbCritical
WScript.Quit
End If

Set ws = wb.Worksheets(1)

Dim SAP_LOGON_PATH
Dim CONNECTION_NAME
Dim SAP_CLIENT
Dim SAP_USER
Dim SAP_PASSWORD
Dim SAP_LANGUAGE

SAP_LOGON_PATH  = Trim(ws.Range("B1").Value)
CONNECTION_NAME = Trim(ws.Range("B2").Value)
SAP_CLIENT      = Trim(ws.Range("B3").Value)
SAP_USER        = Trim(ws.Range("B4").Value)
SAP_PASSWORD    = Trim(ws.Range("B5").Value)
SAP_LANGUAGE    = Trim(ws.Range("B6").Value)

wb.Close False
xl.Quit

Set ws = Nothing
Set wb = Nothing
Set xl = Nothing

On Error GoTo 0

'====================================================
' Validate Config
'====================================================

If SAP_LOGON_PATH = "" Then
    MsgBox "SAP_LOGON_PATH is empty", vbCritical
    WScript.Quit
End If

If CONNECTION_NAME = "" Then
    MsgBox "CONNECTION_NAME is empty", vbCritical
    WScript.Quit
End If

If Not fso.FileExists(SAP_LOGON_PATH) Then
    MsgBox "SAP Logon not found : " & SAP_LOGON_PATH, vbCritical
    WScript.Quit
End If

'====================================================
' Open SAP Logon
'====================================================

Dim shell

Set shell = CreateObject("WScript.Shell")

If Not IsProcessRunning("saplogon.exe") Then

    shell.Run Chr(34) & SAP_LOGON_PATH & Chr(34), 1, False
    WScript.Sleep 5000

End If

'====================================================
' Connect SAP GUI
'====================================================

Dim SapGuiAuto
Dim application
Dim connection
Dim session

On Error Resume Next

Set SapGuiAuto = GetObject("SAPGUI")

If Err.Number <> 0 Then

    MsgBox "SAP GUI Scripting is not available", vbCritical
    WScript.Quit

End If

On Error GoTo 0

Set application = SapGuiAuto.GetScriptingEngine

'====================================================
' Open Connection
'====================================================

Set connection = application.OpenConnection(CONNECTION_NAME, True)

If connection Is Nothing Then

    MsgBox "Cannot open connection : " & CONNECTION_NAME, vbCritical
    WScript.Quit

End If

WScript.Sleep 3000

Set session = connection.Children(0)

'====================================================
' Fill Login Screen
'====================================================

session.findById("wnd[0]/usr/txtRSYST-MANDT").Text = SAP_CLIENT
session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = SAP_USER
session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = SAP_PASSWORD
session.findById("wnd[0]/usr/txtRSYST-LANGU").Text = SAP_LANGUAGE

session.findById("wnd[0]").sendVKey 0

WScript.Sleep 2000

'====================================================
' Handle Multiple Logon Popup
'====================================================

On Error Resume Next

If session.Children.Count > 1 Then

    If InStr(1, session.findById("wnd[1]").Text, "License Information", vbTextCompare) > 0 Then

        ' Option 2
        ' Continue with this logon,
        ' without ending any other logons
        session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2").Select
        session.findById("wnd[1]/tbar[0]/btn[0]").Press

    End If

End If

On Error GoTo 0

WScript.Sleep 1500

' Maximize SAP window after login
session.findById("wnd[0]").maximize

MsgBox "SAP Login completed.", vbInformation

'====================================================
' Function
'====================================================

Function IsProcessRunning(processName)

Dim objWMIService
Dim colProcesses

Set objWMIService = GetObject("winmgmts:\\.\root\cimv2")

Set colProcesses = objWMIService.ExecQuery( _
    "Select * from Win32_Process Where Name='" _
    & processName & "'" _
)

IsProcessRunning = (colProcesses.Count > 0)

End Function