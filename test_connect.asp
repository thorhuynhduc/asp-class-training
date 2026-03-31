<%
Dim conn, connString, dbPath

dbPath = Server.MapPath("db/training_access.accdb")
connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbPath & ";"

Set conn = Server.CreateObject("ADODB.Connection")

On Error Resume Next
conn.Open connString

Response.Write "<h2>Access Connection Test</h2>"
Response.Write "<p>Database: <code>" & Server.HTMLEncode(dbPath) & "</code></p>"
Response.Write "<p>Provider: <code>Microsoft.ACE.OLEDB.12.0</code></p>"

If Err.Number = 0 And conn.State = 1 Then
    Response.Write "<p style='color:green;'>Connection successful.</p>"
    conn.Close
Else
    Response.Write "<p style='color:red;'>Connection failed.</p>"
    Response.Write "<p>Error " & Err.Number & ": " & Server.HTMLEncode(Err.Description) & "</p>"
End If

On Error GoTo 0
Set conn = Nothing
%>
