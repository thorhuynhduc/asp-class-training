<!--#include file="includes/common.inc"-->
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
    <title><%= SafeOutput(SITE_NAME) %> - Bulk Import Orders</title>
    <style>
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: #f5f5f5;
            padding: 20px;
        }
        .container {
            max-width: 900px;
            margin: 0 auto;
        }
        .header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 20px 30px;
            border-radius: 10px 10px 0 0;
        }
        .content {
            background: white;
            padding: 30px;
            border-radius: 0 0 10px 10px;
            box-shadow: 0 5px 20px rgba(0,0,0,0.1);
        }
        .info-box {
            background: #e3f2fd;
            border-left: 4px solid #2196F3;
            padding: 20px;
            margin: 20px 0;
            border-radius: 4px;
        }
        .csv-sample {
            background: #1e1e1e;
            color: #d4d4d4;
            padding: 15px;
            border-radius: 6px;
            font-family: monospace;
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
        }
        input[type="file"] {
            width: 100%;
            padding: 10px;
            border: 2px dashed #e0e0e0;
            border-radius: 6px;
        }
        .btn-upload {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 12px 28px;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            font-size: 16px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📤 Bulk Import Orders</h1>
            <p>Import orders và order items từ CSV files</p>
        </div>
        
        <div class="content">
            <div class="info-box">
                <h3>📋 Instructions</h3>
                <p>Upload CSV files with the following format:</p>
                
                <h4>Orders CSV:</h4>
                <div class="csv-sample">
order_id,user_id,total_amount,status,created_at,updated_at<br>
1,1001,250.50,1,2024-01-15 10:30:00,2024-01-15 10:30:00<br>
2,1002,189.99,2,2024-01-16 14:20:00,2024-01-16 14:20:00
                </div>
                
                <h4>Order Items CSV:</h4>
                <div class="csv-sample">
item_id,order_id,product_id,qty,price,created_at<br>
1,1,101,2,75.00,2024-01-15 10:30:00<br>
2,1,102,1,100.50,2024-01-15 10:30:00
                </div>
                <p><small>Note: order_id must exist in orders table before importing items</small></p>
            </div>
            
            <form action="import_orders.asp" method="post" enctype="multipart/form-data" class="upload-form">
                <div class="form-group">
                    <label for="ordersFile">Orders CSV File:</label>
                    <input type="file" name="ordersFile" id="ordersFile" accept=".csv" required>
                </div>
                
                <div class="form-group">
                    <label for="itemsFile">Order Items CSV File (optional):</label>
                    <input type="file" name="itemsFile" id="itemsFile" accept=".csv">
                </div>
            
                
                <button type="submit" class="btn-upload">🚀 Start Import</button>
            </form>
            
            <div style="margin-top: 20px;">
                <a href="orders_list.asp">← Back to Orders List</a>
            </div>
        </div>
    </div>
</body>
</html>