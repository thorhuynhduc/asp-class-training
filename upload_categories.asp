<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/security.inc"-->
<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If
%>
<!DOCTYPE html>
<html>
<head>
    <title>Upload Categories</title>
    <style>
        body { font-family: Arial; padding: 20px; }
        .container { max-width: 800px; margin: 0 auto; }
        .header { background: #667eea; color: white; padding: 20px; border-radius: 10px 10px 0 0; }
        .content { background: white; padding: 30px; border-radius: 0 0 10px 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
        .csv-sample { background: #1e1e1e; color: #d4d4d4; padding: 15px; border-radius: 5px; font-family: monospace; }
        .btn { background: #667eea; color: white; padding: 10px 20px; border: none; border-radius: 5px; cursor: pointer; }
        input[type="file"] { margin: 10px 0; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>Upload Categories</h1>
        </div>
        <div class="content">
            <div class="csv-sample">
                category_id,name<br>
                1,Electronics<br>
                2,Clothing<br>
                3,Books
            </div>
            <form action="import_categories.asp" method="post" enctype="multipart/form-data">
                <input type="file" name="csvFile" accept=".csv" required>
                <button type="submit" class="btn">Upload</button>
                <input type="hidden" name="csrf_token" value="<%= GenerateCSRFToken() %>">
            </form>
            <a href="sales_report.asp">Back</a>
        </div>
    </div>
</body>
</html>