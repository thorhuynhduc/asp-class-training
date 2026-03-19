<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->

<%
Dim userId, format, profile
userId = Request.QueryString("userId")
format = LCase(Request.QueryString("format"))

If format = "" Then format = "json"

' Kiểm tra userId hợp lệ
If Not IsNumeric(userId) Then
    Response.Status = "400 Bad Request"
    Response.Write "Invalid user ID"
    Response.End
End If

' Lấy thông tin profile (không bao gồm password_hash)
Dim conn, cmd, rs
Set conn = GetConnection()

If conn Is Nothing Then
    Response.Status = "500 Internal Server Error"
    Response.Write "Database connection failed"
    Response.End
End If

Set cmd = Server.CreateObject("ADODB.Command")
cmd.ActiveConnection = conn
cmd.CommandText = "SELECT id, username, last_login, is_locked FROM test.dbo.accounts WHERE id = ?"
cmd.Parameters.Append cmd.CreateParameter("@id", 3, 1, 0, userId)

Set rs = cmd.Execute()

If rs.EOF Then
    Response.Status = "404 Not Found"
    Response.Write "User not found"
    Response.End
End If

' Tạo đối tượng profile
Dim profileData
Set profileData = Server.CreateObject("Scripting.Dictionary")
profileData.Add "id", rs("id")
profileData.Add "username", rs("username")
profileData.Add "last_login", rs("last_login")
profileData.Add "is_locked", CBool(rs("is_locked"))
profileData.Add "exported_at", Now()

Select Case format
    Case "json"
        Response.ContentType = "application/json"
        Response.AddHeader "Content-Disposition", "attachment; filename=profile_" & userId & ".json"
        
        ' Tạo JSON
        Response.Write "{"
        Response.Write """id"":" & profileData("id") & ","
        Response.Write """username"":""" & profileData("username") & ""","
        
        If Not IsNull(profileData("last_login")) Then
            Response.Write """last_login"":""" & profileData("last_login") & ""","
        Else
            Response.Write """last_login"":null,"
        End If
        
        Response.Write """is_locked"":" & LCase(profileData("is_locked")) & ","
        Response.Write """exported_at"":""" & profileData("exported_at") & """"
        Response.Write "}"
        
    Case "csv"
        Response.ContentType = "text/csv"
        Response.AddHeader "Content-Disposition", "attachment; filename=profile_" & userId & ".csv"
        
        ' Header
        Response.Write "id,username,last_login,is_locked,exported_at" & vbCrLf
        
        ' Data
        Response.Write profileData("id") & ","
        Response.Write """" & profileData("username") & ""","
        
        If Not IsNull(profileData("last_login")) Then
            Response.Write """" & profileData("last_login") & ""","
        Else
            Response.Write "NULL,"
        End If
        
        Response.Write profileData("is_locked") & ","
        Response.Write """" & profileData("exported_at") & """"
        Response.Write vbCrLf
        
    Case Else
        Response.Status = "400 Bad Request"
        Response.Write "Unsupported format. Use ?format=json or ?format=csv"
End Select

' Ghi log
InsertLog "lab2", "Exported profile: user " & userId & " as " & format, "SUCCESS"

rs.Close
Set rs = Nothing
Set cmd = Nothing
CloseConnection conn
%>