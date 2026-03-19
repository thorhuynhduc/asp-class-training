<%
'===================================================
' File: auth.inc
' Xử lý xác thực người dùng
'===================================================

' Hàm kiểm tra đăng nhập
Function AuthenticateUser(username, password)
    Dim conn, cmd, rs, result
    result = False
    
    On Error Resume Next
    
    Set conn = GetConnection()
    If conn Is Nothing Then
        AuthenticateUser = False
        Exit Function
    End If
    
    ' Sử dụng parameterized query
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "SELECT id, username, password_hash, salt, is_locked FROM test.dbo.accounts WHERE username = ?"
    cmd.CommandType = 1 ' adCmdText
    
    ' Thêm parameter
    cmd.Parameters.Append cmd.CreateParameter("@username", 200, 1, 100, username)
    
    Set rs = cmd.Execute()
    
    If Not rs.EOF Then
        ' Kiểm tra tài khoản bị khóa
        If rs("is_locked") = True Then
            InsertLog "lab2", "Login failed - Account locked: " & username, "WARNING"
            AuthenticateUser = False
            Exit Function
        End If
        
        ' Verify password
        If VerifyPassword(password, rs("password_hash"), rs("salt")) Then
            ' Đăng nhập thành công
            Session("userId") = rs("id")
            Session("username") = rs("username")
            Session("login_time") = Now()
            
            ' Tạo CSRF token mới
            Session("csrf_token") = GenerateSessionToken()
            
            ' Cập nhật last_login
            Dim updateCmd
            Set updateCmd = Server.CreateObject("ADODB.Command")
            updateCmd.ActiveConnection = conn
            updateCmd.CommandText = "UPDATE test.dbo.accounts SET last_login = GETDATE() WHERE id = ?"
            updateCmd.Parameters.Append updateCmd.CreateParameter("@id", 3, 1, 0, rs("id"))
            updateCmd.Execute
            
            Set updateCmd = Nothing
            
           ' ' InsertLog "lab2", "Login successful: " & username, "SUCCESS"

           WriteLog "lab2", "Login successful: " & username & " and id: " & Session("userId")
            result = True
        Else
            'InsertLog "lab2", "Login failed - Wrong password: " & username, "WARNING"
            WriteLog "lab2", "Login failed - Wrong password: " & username
        End If
    Else
        'InsertLog "lab2", "Login failed - User not found: " & username, "WARNING"
        WriteLog "lab2", "Login failed - User not found: " & username
    End If
    
    Set rs = Nothing
    Set cmd = Nothing
    CloseConnection conn
    
    On Error GoTo 0
    AuthenticateUser = result
End Function

' Hàm kiểm tra session
Function IsAuthenticated()
    IsAuthenticated = (Session("userId") <> "" And Not IsNull(Session("userId")))
End Function

' Hàm lấy thông tin profile
Function GetUserProfile(userId)
    Dim conn, cmd, rs, profile
    
    Set profile = Server.CreateObject("Scripting.Dictionary")
    
    On Error Resume Next
    
    Set conn = GetConnection()
    If conn Is Nothing Then
        Set GetUserProfile = Nothing
        Exit Function
    End If
    
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "SELECT id, username, last_login, is_locked FROM test.dbo.accounts WHERE id = ?"
    cmd.Parameters.Append cmd.CreateParameter("@id", 3, 1, 0, userId)
    
    Set rs = cmd.Execute()
    
    If Not rs.EOF Then
        profile.Add "id", CInt(rs("id"))
        profile.Add "username", CStr(rs("username"))
        profile.Add "last_login", CStr(rs("last_login"))
        profile.Add "is_locked", CStr(rs("is_locked"))
    End If
    
    Set rs = Nothing
    Set cmd = Nothing
    CloseConnection conn
    
    On Error GoTo 0
    Set GetUserProfile = profile
End Function

' Hàm đăng xuất
Sub Logout()
    ' Xóa session
    Session.Contents.Remove("userId")
    Session.Contents.Remove("username")
    Session.Contents.Remove("login_time")
    Session.Contents.Remove("csrf_token")
    Session.Abandon
    
    ' Xóa cookie
    'ClearCookie "remember_me"
End Sub
%>