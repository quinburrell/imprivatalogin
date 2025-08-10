'----------------------------------------------------------------------
'Created by Quin Burrell 14/7/2025
'
'Script that runs when new SSO user logs into a kiosk workstation.
'Closes all windows the previous SSO user had open, then opens Vitro 
'login page and runs Papercut client in the background.
'----------------------------------------------------------------------

'Define all functions

Function CloseApps()
    'Closes open windows of edge, explorer, and Papercut
    ProcessTerminate "msedge.exe"
    ProcessClose "explorer.exe"
    ProcessTerminate "PC-Client.exe"
End Function

Function OpenPapercut()
    'Opens Papercut client and logs in the current SSO user
    Dim Shell
    Set Shell = Wscript.CreateObject("WScript.Shell")
    papercutpath = """C:\Program Files\PaperCut MF Client\pc-client.exe"""
    sharedsecretpath = """C:\Program Files\PaperCut MF Client\pc-shared-secret.dat"""
    userargs = " -u {var ssousr}"
    ppcmd = papercutpath & sharedsecretpath & userargs
    startpapercut = shell.Run (ppcmd, 1, False)
    set Shell = Nothing
End Function

Function OpenVitro()
    'Opens a maximised window of the Vitro login page in msedge
    Dim Shell, vitrourl
    Const ForReading = 1, TristateTrue = -1, KeepQuiet = 0
    Set Shell = WScript.CreateObject("WScript.Shell")
    vitrourl = "https://dmr.stgeorges.org.nz/Vitro/#"
    'Run the launch command and maximise the window
    startvitro = shell.Run (vitrourl, 3, False)
    set Shell = Nothing
End Function

Sub ProcessTerminate(Process)
    'Terminates any windows with the title Process
    Const StrComputer = "."
    Dim ObjWMIService, ProcessList, ObjProcess
    Set ObjWMIService = GetObject("winmgmts:" & "{impersonationLevel=impersonate}!\\" & StrComputer & "\root\cimv2")
    Set ProcessList = ObjWMIService.ExecQuery("SELECT * FROM Win32_Process WHERE Name = '" & Process & "'")
    For Each ObjProcess in ProcessList
        On Error Resume Next
        ObjProcess.Terminate
    Next
End Sub

Sub ProcessClose(Process)
    'Used to close explorer nicely (ProcessTerminate also kills the taskbar)
    Dim Shell
    Set Shell = Wscript.CreateObject("WScript.Shell")
    sEXE = "powershell -windowstyle hidden -command ""while ($true){Try{$process=Get-Process " & Process & " -ErrorAction Stop}Catch [Microsoft.PowerShell.Commands.ProcessCommandException]{break;}if ($process) {$whateva=$process.CloseMainWindow()}else {break;}Start-Sleep -m 100}"
    Shell.run sEXE,0	
    Set Shell = Nothing	
End Sub

'Main line of execution

CloseApps()
OpenVitro()
OpenPapercut()