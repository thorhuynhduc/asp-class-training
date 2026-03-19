<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/auth.inc"-->
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Login</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            height: 100vh;
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .login-container {
            background: white;
            border-radius: 10px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.1);
            width: 100%;
            max-width: 400px;
            padding: 40px;
        }
        h1 {
            color: #333;
            font-size: 28px;
            margin-bottom: 10px;
            text-align: center;
        }
        .subtitle {
            color: #666;
            text-align: center;
            margin-bottom: 30px;
            font-size: 14px;
        }
        .form-group {
            margin-bottom: 20px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            color: #555;
            font-weight: 500;
            font-size: 14px;
        }
        input[type="text"],
        input[type="password"] {
            width: 100%;
            padding: 12px 15px;
            border: 2px solid #e0e0e0;
            border-radius: 6px;
            font-size: 15px;
            transition: border-color 0.3s;
        }
        input[type="text"]:focus,
        input[type="password"]:focus {
            border-color: #667eea;
            outline: none;
        }
        .checkbox-group {
            display: flex;
            align-items: center;
            margin-bottom: 20px;
        }
        .checkbox-group input {
            margin-right: 8px;
        }
        .btn-login {
            width: 100%;
            padding: 14px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            border-radius: 6px;
            font-size: 16px;
            font-weight: 600;
            cursor: pointer;
            transition: transform 0.2s;
        }
        .btn-login:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 20px rgba(102, 126, 234, 0.4);
        }
        .error-message {
            background: #ffebee;
            color: #c62828;
            padding: 12px;
            border-radius: 6px;
            margin-bottom: 20px;
            border-left: 4px solid #f44336;
            font-size: 14px;
        }
        .success-message {
            background: #e8f5e9;
            color: #2e7d32;
            padding: 12px;
            border-radius: 6px;
            margin-bottom: 20px;
            border-left: 4px solid #4caf50;
        }
        .demo-account {
            margin-top: 20px;
            padding: 15px;
            background: #f5f5f5;
            border-radius: 6px;
            font-size: 13px;
            color: #666;
        }
        .demo-account p {
            margin: 5px 0;
        }
    </style>
</head>
<body>
    <div class="login-container">
        <h1>🔐 Welcome Back</h1>
        <div class="subtitle">Đăng nhập để quản lý tài khoản</div>
        
        <%
        Dim errorMsg, successMsg
        errorMsg = ""
        successMsg = ""
        
        ' Xử lý đăng nhập
        If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
            Dim username, password, remember
            username = Trim(Request.Form("username"))
            password = Request.Form("password")
            remember = Request.Form("remember")
            
            If username = "" Or password = "" Then
                errorMsg = "Vui lòng nhập đầy đủ tên đăng nhập và mật khẩu."
            Else
                ' Thử đăng nhập
                If AuthenticateUser(username, password) Then

                    ' Set remember me cookie
                    If remember = "on" Then
                        SetSecureCookie "remember_me", Session("userId"), 30
                    End If
                    
                    successMsg = "Đăng nhập thành công! Đang chuyển hướng..."
                    Response.AddHeader "REFRESH", "2;URL=profile.asp"
                Else
                    errorMsg = "Tên đăng nhập hoặc mật khẩu không đúng."
                End If
            End If
        End If
        
        ' Hiển thị thông báo
        If errorMsg <> "" Then
            Response.Write "<div class='error-message'>" & errorMsg & "</div>"
        End If
        
        If successMsg <> "" Then
            Response.Write "<div class='success-message'>" & successMsg & "</div>"
        End If
        %>
        
        <form method="post" action="login.asp">
            <div class="form-group">
                <label for="username">👤 Tên đăng nhập</label>
                <input type="text" id="username" name="username" 
                       value="<%= SafeOutput(Request.Form("username")) %>" required>
            </div>
            
            <div class="form-group">
                <label for="password">🔒 Mật khẩu</label>
                <input type="password" id="password" name="password" required>
            </div>
            
            <!-- <div class="checkbox-group">
                <input type="checkbox" id="remember" name="remember">
                <label for="remember">Ghi nhớ đăng nhập</label>
            </div> -->
            
            <button type="submit" class="btn-login">Đăng nhập</button>
        </form>
        
        <div class="demo-account">
            <p><strong>📝 Tài khoản demo:</strong></p>
            <p>Username: <code>admin</code></p>
            <p>Password: <code>password</code></p>
            <p><small>(Tài khoản sẽ được tạo tự động khi import CSV)</small></p>
        </div>
    </div>
</body>
</html>