<%
'===================================================
' File: error_handler.inc
' Centralized error handling and logging
'===================================================

' Global error handler
Sub HandleError(errorNumber, errorDescription, errorSource, errorLine)
    Dim errorMsg, logPath, fso, logFile
    
    errorMsg = "Error: " & errorNumber & " - " & errorDescription & _
               " in " & errorSource & " at line " & errorLine

    dd errorMsg, "errorMsg"
    
    ' Log to file
    On Error Resume Next
    Set fso = Server.CreateObject("Scripting.FileSystemObject")
    logPath = Server.MapPath("logs/error_log.txt")
    
    If Not fso.FolderExists(Server.MapPath("logs")) Then
        fso.CreateFolder(Server.MapPath("logs"))
    End If
    
    Set logFile = fso.OpenTextFile(logPath, 8, True)
    logFile.WriteLine Now() & " - " & errorMsg
    logFile.Close
    Set logFile = Nothing
    Set fso = Nothing
    
    ' Log to database if available
    On Error Resume Next
    Dim conn
    Set conn = GetConnection()
    If Not conn Is Nothing Then
        Dim cmd
        Set cmd = Server.CreateObject("ADODB.Command")
        cmd.ActiveConnection = conn
        cmd.CommandText = "INSERT INTO test.dbo.import_logs (lab, filename, user_name, rows_processed, rows_failed, duration_seconds) VALUES (?, ?, ?, ?, ?, ?)"
        cmd.Parameters.Append cmd.CreateParameter("@lab", 200, 1, 50, "error")
        cmd.Parameters.Append cmd.CreateParameter("@filename", 200, 1, 500, errorMsg)
        cmd.Parameters.Append cmd.CreateParameter("@user_name", 200, 1, 200, Session("username"))
        cmd.Parameters.Append cmd.CreateParameter("@rows_processed", 3, 1, 0, 0)
        cmd.Parameters.Append cmd.CreateParameter("@rows_failed", 3, 1, 0, 1)
        cmd.Parameters.Append cmd.CreateParameter("@duration_seconds", 3, 1, 0, 0)
        cmd.Execute
        CloseConnection conn
    End If
    On Error GoTo 0
    
    ' If in debug mode, display error
    If Application("debug_mode") Then
        Response.Write "<div style='background:#ffebee; color:#c62828; padding:15px; margin:10px; border-left:4px solid #f44336;'>"
        Response.Write "<strong>Error:</strong> " & errorDescription & "<br>"
        Response.Write "<strong>Source:</strong> " & errorSource & "<br>"
        Response.Write "<strong>Line:</strong> " & errorLine
        Response.Write "</div>"
    End If
End Sub

' Custom error handler for JSON responses (AJAX)
Sub HandleJSONError(errorMsg)
    Response.ContentType = "application/json"
    Response.Write "{"
    Response.Write """success"":false,"
    Response.Write """error"":""" & Server.HTMLEncode(errorMsg) & """"
    Response.Write "}"
    Response.End
End Sub

' Log import/export operations
Sub LogOperation(lab, filename, rowsProcessed, rowsFailed, durationSeconds)
    Dim conn, cmd
    
    On Error Resume Next
    Set conn = GetConnection()
    If Not conn Is Nothing Then
        Set cmd = Server.CreateObject("ADODB.Command")
        cmd.ActiveConnection = conn
        cmd.CommandText = "INSERT INTO test.dbo.import_logs (lab, filename, user_name, rows_processed, rows_failed, duration_seconds) VALUES (?, ?, ?, ?, ?, ?)"
        cmd.Parameters.Append cmd.CreateParameter("@lab", 200, 1, 50, lab)
        cmd.Parameters.Append cmd.CreateParameter("@filename", 200, 1, 500, filename)
        cmd.Parameters.Append cmd.CreateParameter("@user_name", 200, 1, 200, Session("username"))
        cmd.Parameters.Append cmd.CreateParameter("@rows_processed", 3, 1, 0, rowsProcessed)
        cmd.Parameters.Append cmd.CreateParameter("@rows_failed", 3, 1, 0, rowsFailed)
        cmd.Parameters.Append cmd.CreateParameter("@duration_seconds", 3, 1, 0, durationSeconds)
        cmd.Execute
        CloseConnection conn
    End If
    On Error GoTo 0
End Sub
%>
