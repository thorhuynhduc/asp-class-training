<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/auth.inc"-->
<%
' Kiểm tra đăng nhập
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim profile
Set profile = GetUserProfile(Session("userId"))
%>

<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Profile</title>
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
        .profile-header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            border-radius: 10px 10px 0 0;
        }
        .profile-content {
            background: white;
            padding: 30px;
            border-radius: 0 0 10px 10px;
            box-shadow: 0 5px 20px rgba(0,0,0,0.1);
        }
        h1 {
            margin: 0 0 10px 0;
            font-size: 32px;
        }
        .profile-info {
            display: grid;
            grid-template-columns: 150px 1fr;
            gap: 15px;
            margin: 20px 0;
        }
        .info-label {
            font-weight: 600;
            color: #666;
        }
        .info-value {
            color: #333;
        }
        .status-active {
            color: #4caf50;
            font-weight: 600;
        }
        .status-locked {
            color: #f44336;
            font-weight: 600;
        }
        .actions {
            margin-top: 30px;
            padding-top: 20px;
            border-top: 2px solid #f0f0f0;
            display: flex;
            gap: 15px;
        }
        .btn {
            padding: 12px 24px;
            border-radius: 6px;
            text-decoration: none;
            font-weight: 500;
            transition: all 0.3s;
        }
        .btn-primary {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }
        .btn-primary:hover {
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(102, 126, 234, 0.4);
        }
        .btn-secondary {
            background: #f0f0f0;
            color: #666;
        }
        .btn-secondary:hover {
            background: #e0e0e0;
        }
        .btn-danger {
            background: #ffebee;
            color: #f44336;
        }
        .btn-danger:hover {
            background: #ffcdd2;
        }
        .session-info {
            background: #e3f2fd;
            padding: 15px;
            border-radius: 6px;
            margin-top: 20px;
            font-size: 14px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="profile-header">
            <h1>👤 User Profile</h1>
            <p>Xin chào, <strong><%= SafeOutput(profile("username")) %></strong>!</p>
        </div>
        
        <div class="profile-content">
            <h2>Thông tin cá nhân</h2>
            
            <div class="profile-info">
                <div class="info-label">User ID:</div>
                <div class="info-value">#<%= profile("id") %></div>
                
                <div class="info-label">Username:</div>
                <div class="info-value"><%= SafeOutput(profile("username")) %></div>
                
                <div class="info-label">Last Login:</div>
                <div class="info-value">
                    <% 
                    If Not IsNull(profile("last_login")) Then
                        Response.Write FormatDateTime(profile("last_login"), 1) & " " & FormatDateTime(profile("last_login"), 4)
                    Else
                        Response.Write "Chưa đăng nhập lần nào"
                    End If
                    %>
                </div>
                
                <div class="info-label">Status:</div>
                <div class="info-value">
                    <% If profile("is_locked") Then %>
                        <span class="status-locked">🔒 Tài khoản bị khóa</span>
                    <% Else %>
                        <span class="status-active">✅ Tài khoản hoạt động</span>
                    <% End If %>
                </div>
            </div>
            
            <div class="session-info">
                <strong>📊 Session Info:</strong><br>
                Login time: <%= FormatDateTime(Session("login_time"), 1) & " " & FormatDateTime(Session("login_time"), 4) %><br>
                Session ID: <%= Session.SessionID %>
            </div>

            <div class="actions">
                <a href="upload_categories.asp" class="btn btn-primary">
                    Upload Categories
                </a>
                <a href="upload_products.asp" class="btn btn-primary">
                    Upload Products
                </a>
                <a href="upload_orders.asp" class="btn btn-primary">
                    Upload Orders
                </a>
                <a href="upload_articles.asp" class="btn btn-primary">
                    Upload Articles
                </a>
                <a href="upload_accounts.asp" class="btn btn-secondary">
                    📤 Upload Accounts
                </a>
            </div>

            <div class="actions">
                <a href="upload_categories.asp" class="btn btn-primary">
                    Upload Categories
                </a>
                <a href="upload_products.asp" class="btn btn-primary">
                    Upload Products to Microft
                 Access
                </a>
                <a href="upload_orders.asp" class="btn btn-primary">
                    Upload Orders
                </a>
                <a href="upload_articles.asp" class="btn btn-primary">
                    Upload Articles
                </a>
                <a href="upload_accounts.asp" class="btn btn-secondary">
                    📤 Upload Accounts
                </a>
            </div>
            
            <div class="actions">
                <a href="orders_list.asp" class="btn btn-primary">
                    Go to Orders List
                </a>
                <a href="sales_report.asp" class="btn btn-primary">
                    Go to Sales Report
                </a>
                <a href="search.asp" class="btn btn-primary">
                    Go to Article Search
                </a>
            </div>
            <div class="actions">
                <a href="export_profile.asp?userId=<%= profile("id") %>" class="btn btn-primary">
                    📥 Export Profile
                </a>
                <a href="logout.asp" class="btn btn-danger">
                    🚪 Đăng xuất
                </a>
            </div>
        </div>
    </div>
</body>
</html>