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
    <title>Upload Products</title>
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
            <h1>Upload Products</h1>
        </div>
        <div class="content">
            <div class="csv-sample">
                product_id,name,category_id,price<br>
                1,Laptop Pro,1,1299.99<br>
                2,Smartphone X,1,899.99<br>
                3,Wireless Headphones,1,199.99<br>
                4,Smart Watch,1,299.99<br>
                5,Men's T-Shirt,2,29.99<br>
                6,Women's Jeans,2,79.99<br>
                7,Winter Jacket,2,149.99<br>
                8,Python Programming,3,49.99<br>
                9,ASP Classic Guide,3,39.99
            </div>
            <form action="import_products.asp" method="post" enctype="multipart/form-data">
                <input type="file" name="csvFile" accept=".csv" required>
                <button type="submit" class="btn">Upload</button>
                <input type="hidden" name="csrf_token" value="<%= GenerateCSRFToken() %>">
            </form>
            <a href="sales_report.asp">Back</a>
        </div>
    </div>
</body>
</html>