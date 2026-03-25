<%

' Hàm tạo salt ngẫu nhiên
Function GenerateSalt()
    Dim chars, salt, i, randomNum
    chars = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789!@#$%^&*()"
    
    Randomize
    salt = ""
    For i = 1 To 32
        randomNum = Int((Len(chars) * Rnd) + 1)
        salt = salt & Mid(chars, randomNum, 1)
    Next
    
    GenerateSalt = salt
End Function

' Hàm hash password với SHA256
Function HashPassword(password, salt)
    Dim utf8, sha256, hashBytes, hashString, i
    
    ' Tạo object mã hóa
    Set sha256 = Server.CreateObject("System.Security.Cryptography.SHA256CryptoServiceProvider")
    Set utf8 = Server.CreateObject("System.Text.UTF8Encoding")
    
    ' Kết hợp password + salt và hash
    hashBytes = sha256.ComputeHash_2(utf8.GetBytes_4(password & salt))
    
    ' Chuyển sang hex string
    hashString = ""
    For i = 1 To LenB(hashBytes)
        hashString = hashString & LCase(Right("0" & Hex(AscB(MidB(hashBytes, i, 1))), 2))
    Next
    
    HashPassword = hashString
    
    Set sha256 = Nothing
    Set utf8 = Nothing
End Function

' Hàm verify password
Function VerifyPassword(inputPassword, storedHash, salt)
    Dim inputHash
    inputHash = HashPassword(inputPassword, salt)
    VerifyPassword = (inputHash = storedHash)
End Function

' Hàm tạo session token an toàn
Function GenerateSessionToken()
    Dim guid
    Set guid = Server.CreateObject("Scriptlet.TypeLib")
    GenerateSessionToken = Replace(guid.Guid, "-", "")
    Set guid = Nothing
End Function

' Hàm set cookie an toàn
Sub SetSecureCookie(name, value, expiryDays)
    Dim expiryDate
    expiryDate = DateAdd("d", expiryDays, Now())
    
    ' Set cookie với HttpOnly
    Response.Cookies(name) = value
    Response.Cookies(name).Expires = expiryDate
    Response.Cookies(name).Path = "/"
    Response.Cookies(name).Secure = False ' Set True nếu dùng HTTPS
    Response.Cookies(name).HttpOnly = True
End Sub

' Hàm xóa cookie
Sub ClearCookie(name)
    Response.Cookies(name).Expires = DateAdd("yyyy", -1, Now())
    Response.Cookies(name).Path = "/"
End Sub

' Hàm kiểm tra CSRF token
Function ValidateCSRFToken()
    Dim sessionToken, formToken, uploader

    If Request.TotalBytes > 0 Then
        Set uploader = New FreeASPUpload
        uploader.Upload()

        formToken = ""
        If uploader.Form("csrf_token") <> "" Then
            formToken = Trim(uploader.Form("csrf_token"))
        Else
            formToken = Trim(Request.Form("csrf_token"))
        End If
    Else
        formToken = ""
    End If

    sessionToken = Trim(Session("csrf_token"))

    ' Normalize: loại bỏ ký tự null và ký tự không phải hex
    sessionToken = CleanToken(sessionToken)
    formToken = CleanToken(formToken)

    If sessionToken = "" Or formToken = "" Then
        ValidateCSRFToken = False
    Else
        ValidateCSRFToken = (sessionToken = formToken)
    End If
End Function

' Hàm làm sạch token: loại bỏ ký tự null và chỉ giữ hex + dấu ngoặc
Function CleanToken(token)
    Dim clean, i, ch
    clean = ""
    For i = 1 To Len(token)
        ch = Mid(token, i, 1)
        If (Asc(ch) >= 48 And Asc(ch) <= 57) Or (Asc(ch) >= 65 And Asc(ch) <= 70) Or (Asc(ch) >= 97 And Asc(ch) <= 102) Or Asc(ch) = 123 Or Asc(ch) = 125 Then
            clean = clean & ch
        End If
    Next
    CleanToken = clean
End Function

' Hàm tạo CSRF token
Function GenerateCSRFToken()
    If Session("csrf_token") = "" Then
        Session("csrf_token") = GenerateSessionToken()
    End If
    GenerateCSRFToken = Session("csrf_token")
End Function
%>