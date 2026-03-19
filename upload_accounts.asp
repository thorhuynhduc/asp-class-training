<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/auth.inc"-->
<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Upload Accounts</title>
    <style>
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: #f5f5f5;
            margin: 0;
            padding: 20px;
        }
        .container {
            max-width: 800px;
            margin: 0 auto;
        }
        .header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            border-radius: 10px 10px 0 0;
        }
        .content {
            background: white;
            padding: 30px;
            border-radius: 0 0 10px 10px;
            box-shadow: 0 5px 20px rgba(0,0,0,0.1);
        }
        h1 {
            margin: 0 0 10px 0;
        }
        .info-box {
            background: #e3f2fd;
            border-left: 4px solid #2196F3;
            padding: 20px;
            margin: 20px 0;
            border-radius: 4px;
        }
        .info-box h3 {
            margin: 0 0 10px 0;
            color: #1976D2;
        }
        .csv-sample {
            background: #1e1e1e;
            color: #d4d4d4;
            padding: 15px;
            border-radius: 6px;
            font-family: 'Courier New', monospace;
            margin: 10px 0;
        }
        .upload-form {
            margin: 30px 0;
        }
        .form-group {
            margin-bottom: 20px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            font-weight: 600;
            color: #333;
        }
        input[type="file"] {
            width: 100%;
            padding: 10px;
            border: 2px dashed #e0e0e0;
            border-radius: 6px;
            background: #fafafa;
            cursor: pointer;
        }
        input[type="file"]:hover {
            border-color: #667eea;
        }
        .btn-upload {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 14px 28px;
            border: none;
            border-radius: 6px;
            font-size: 16px;
            font-weight: 600;
            cursor: pointer;
            transition: transform 0.2s;
        }
        .btn-upload:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 20px rgba(102, 126, 234, 0.4);
        }
        .batch-info {
            background: #f5f5f5;
            padding: 15px;
            border-radius: 6px;
            margin-top: 20px;
        }
        .nav-links {
            margin-top: 30px;
            padding-top: 20px;
            border-top: 2px solid #f0f0f0;
        }
        .nav-links a {
            color: #667eea;
            text-decoration: none;
            margin-right: 15px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📤 Upload Accounts CSV</h1>
            <p>Import nhiều tài khoản từ file CSV</p>
        </div>
        
        <div class="content">
            <div class="info-box">
                <h3>📋 Hướng dẫn</h3>
                <p>File CSV phải có header chính xác và dữ liệu hợp lệ:</p>
                <div class="csv-sample">
username,password_hash,last_login,is_locked<br>
admin,5e884898da28047151d0e56f8dc6292773603d0d6aabbdd62a11ef721d1542d8,2024-01-15 10:30:00,0<br>
john_doe,5e884898da28047151d0e56f8dc6292773603d0d6aabbdd62a11ef721d1542d8,2024-01-16 14:20:00,0
                </div>
                <p><small>password_hash là SHA256 hash của password. Ví dụ: "password" hash = 5e884898da28047151d0e56f8dc6292773603d0d6aabbdd62a11ef721d1542d8</small></p>
            </div>
            
            <div class="batch-info">
                <strong>⚡ Performance Info:</strong>
                <ul>
                    <li>Import theo batch: 1000 rows/batch</li>
                    <li>Hỗ trợ tối đa: 200,000 rows</li>
                    <li>RAM tối đa: &lt; 400MB</li>
                </ul>
            </div>
            
            <form action="import_accounts.asp" method="post" enctype="multipart/form-data" class="upload-form">
                <div class="form-group">
                    <label for="csvFile">Chọn file CSV:</label>
                    <input type="file" name="csvFile" id="csvFile" accept=".csv" required>
                </div>
                
                <input type="hidden" name="csrf_token" value="<%= GenerateCSRFToken() %>">
                
                <button type="submit" class="btn-upload">
                    🚀 Upload và Import
                </button>
            </form>
            
            <div class="nav-links">
                <a href="profile.asp">← Quay lại Profile</a>
                <a href="export_profile.asp?userId=<%= Session("userId") %>">📥 Export Profile</a>
            </div>
        </div>
    </div>
</body>
</html>