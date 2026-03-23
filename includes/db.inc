<%

Dim DB_CONNECTION_STRING
Dim DB_CONNECTION
DB_CONNECTION_STRING = "Provider=SQLOLEDB;Data Source=DESKTOP-UDG2N1V\SQLEXPRESS;Initial Catalog=test;User ID=sa;Password=Thohuynh@96;TrustServerCertificate=True;"

Function GetConnection()
    Dim conn
    Set conn = Server.CreateObject("ADODB.Connection")
    conn.ConnectionString = DB_CONNECTION_STRING
    conn.Open
    Set GetConnection = conn
End Function

Sub InsertLog(lab_name, message, status)
    Dim conn, cmd
    On Error Resume Next
    
    Set conn = GetConnection()
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO test.dbo.import_logs (lab_name, message, status, created_at) VALUES (?, ?, ?, GETDATE())"
    cmd.Parameters.Append cmd.CreateParameter("@lab_name", 200, 1, 50, lab_name)
    cmd.Parameters.Append cmd.CreateParameter("@message", 200, 1, 255, message)
    cmd.Parameters.Append cmd.CreateParameter("@status", 200, 1, 20, status)
    cmd.Execute
    
    If Err.Number <> 0 Then
        WriteLog lab_name, "DB Error: " & Err.Description & " - " & message
    End If
    
    Set cmd = Nothing
    conn.Close
    Set conn = Nothing
    On Error GoTo 0
End Sub

' Hàm đóng connection an toàn
Sub CloseConnection(conn)
    If IsObject(conn) Then
        On Error Resume Next
        conn.Close
        On Error GoTo 0
    End If
    Set conn = Nothing
End Sub
%>