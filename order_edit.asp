<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/pagination.inc"-->
<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim action, orderId, userId, totalAmount, status, resultMsg, errorMsg
action = Request.QueryString("action")
orderId = Request.QueryString("order_id")

' Xử lý form submit
If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
    action = Request.Form("action")
    orderId = Request.Form("order_id")
    userId = Request.Form("user_id")
    totalAmount = Request.Form("total_amount")
    status = Request.Form("status")
    
    If IsNumeric(userId) And IsNumeric(totalAmount) And IsNumeric(status) Then
        If action = "create" Then
            Dim newId
            newId = CreateOrder(CInt(userId), CDbl(totalAmount), CInt(status))

            If CInt(newId) > 0 Then
                Response.Redirect "order_detail.asp?order_id=" & newId
            Else
                errorMsg = "Failed to create order"
            End If
        ElseIf action = "edit" And IsNumeric(orderId) Then
            If UpdateOrder(CLng(orderId), CInt(userId), CDbl(totalAmount), CInt(status)) Then
                Response.Redirect "order_detail.asp?order_id=" & orderId
            Else
                errorMsg = "Failed to update order"
            End If
        End If
    Else
        errorMsg = "Invalid input data"
    End If
End If

' Lấy dữ liệu nếu là edit
Dim orderData
If action = "edit" And IsNumeric(orderId) Then
    Set orderData = GetOrderDetail(CLng(orderId))
    If orderData.Count > 0 Then
        userId = orderData("user_id")
        totalAmount = orderData("total_amount")
        status = orderData("status")
    Else
        Response.Redirect "orders_list.asp?error=notfound"
    End If
End If

%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - <%= UCase(action) %> Order</title>
    <style>
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: #f5f5f5;
            padding: 20px;
        }
        .container {
            max-width: 600px;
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
        .form-group {
            margin-bottom: 20px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            font-weight: 600;
            color: #555;
        }
        input, select {
            width: 100%;
            padding: 10px;
            border: 2px solid #e0e0e0;
            border-radius: 6px;
            font-size: 14px;
        }
        input:focus, select:focus {
            border-color: #667eea;
            outline: none;
        }
        .btn {
            padding: 12px 24px;
            border-radius: 6px;
            border: none;
            cursor: pointer;
            font-size: 16px;
            font-weight: 600;
            margin-right: 10px;
        }
        .btn-primary {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }
        .btn-secondary {
            background: #f0f0f0;
            color: #666;
        }
        .error-message {
            background: #ffebee;
            color: #c62828;
            padding: 12px;
            border-radius: 6px;
            margin-bottom: 20px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1><%= UCase(action) %> Order</h1>
            <p><%= IIf(action = "create", "Create new order", "Edit order #" & orderId) %></p>
        </div>
        
        <div class="content">
            <% If errorMsg <> "" Then %>
                <div class="error-message"><%= errorMsg %></div>
            <% End If %>
            
            <form method="post">
                <input type="hidden" name="action" value="<%= action %>">
                <% If action = "edit" Then %>
                    <input type="hidden" name="order_id" value="<%= orderId %>">
                <% End If %>
                
                <div class="form-group">
                    <label for="user_id">User ID *</label>
                    <input type="number" id="user_id" name="user_id" required 
                           value="<%= IIf(userId <> "", userId, "") %>">
                </div>
                
                <div class="form-group">
                    <label for="total_amount">Total Amount *</label>
                    <input type="number" step="0.01" id="total_amount" name="total_amount" required 
                           value="<%= IIf(totalAmount <> "", totalAmount, "") %>">
                </div>
                
                <div class="form-group">
                    <label for="status">Status *</label>
                    <select id="status" name="status" required>
                        <option value="1" <% If status = 1 Then Response.Write "selected" %>>Pending</option>
                        <option value="2" <% If status = 2 Then Response.Write "selected" %>>Processing</option>
                        <option value="3" <% If status = 3 Then Response.Write "selected" %>>Shipped</option>
                        <option value="4" <% If status = 4 Then Response.Write "selected" %>>Delivered</option>
                    </select>
                </div>
                
                <div>
                    <button type="submit" class="btn btn-primary">Save Order</button>
                    <a href="orders_list.asp" class="btn btn-secondary">Cancel</a>
                </div>
            </form>
        </div>
    </div>
</body>
</html>