<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Hello</title>
    <style>
        body {
            font-family: Arial, sans-serif;
            max-width: 800px;
            margin: 50px auto;
            padding: 20px;
            background-color: #f5f5f5;
        }
        .container {
            background-color: white;
            border-radius: 8px;
            padding: 30px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .greeting {
            font-size: 24px;
            color: #333;
            margin: 20px 0;
            padding: 15px;
            background-color: #e8f5e9;
            border-radius: 5px;
        }
        .nav-link {
            display: inline-block;
            margin-top: 20px;
            color: #2196F3;
            text-decoration: none;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>Hello World - ASP Classic</h1>
        
        <%
        Dim name, greeting
        
        ' Lấy và xử lý an toàn tham số name từ query string
        name = Request.QueryString("name")
        
        If name <> "" Then
            greeting = "Xin chào, " & SafeOutput(name) & "!"
            
            ' Ghi log
            WriteLog "lab1", "Hello page accessed with name: " & name
            'InsertLog "lab1", "Hello page accessed", "SUCCESS"
        Else
            greeting = "Xin chào bạn! Vui lòng thêm ?name=yourname vào URL."
        End If
        %>
        
        <div class="greeting">
            <%= greeting %>
        </div>
        
        <p>Thử nghiệm với các giá trị:</p>
        <ul>
            <li><a href="Default.asp?name=John">John</a></li>
            <li><a href="Default.asp?name=<script>alert('XSS')</script>">Test XSS (sẽ được encode an toàn)</a></li>
        </ul>
        
        <a href="upload_users_demo.asp" class="nav-link">→ Đi đến Upload CSV</a>
    </div>
</body>
</html>