<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/pagination.inc"-->
<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim orderId, orderDetail, orderDetailResult, key 
orderId = Request.QueryString("order_id")

If Not IsNumeric(orderId) Then
    Response.Redirect "orders_list.asp?error=invalidid"
End If

Set orderDetail = GetOrderDetail(CLng(orderId))

On Error Resume Next

' Code của bạn ở đây

If Err.Number <> 0 Then
    Response.Write "<h3>Error Details:</h3>"
    Response.Write "Error Number: " & Err.Number & "<br>"
    Response.Write "Error Description: " & Err.Description & "<br>"
    Response.Write "Error Source: " & Err.Source & "<br>"
    Response.Write "Line: 35 (approx)<br>"
    Response.End
End If
%>

<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Order #<%= orderId %></title>
    <style>
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: #f5f5f5;
            padding: 20px;
        }
        .container {
            max-width: 1200px;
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
        .info-section {
            background: #f8f9fa;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 30px;
        }
        .info-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 15px;
        }
        .info-label {
            font-weight: 600;
            color: #666;
            font-size: 12px;
            text-transform: uppercase;
        }
        .info-value {
            font-size: 16px;
            color: #333;
            margin-top: 5px;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin: 20px 0;
        }
        th, td {
            padding: 12px;
            text-align: left;
            border-bottom: 1px solid #e0e0e0;
        }
        th {
            background: #f8f9fa;
            font-weight: 600;
        }
        .total-row {
            background: #f8f9fa;
            font-weight: bold;
        }
        .btn {
            padding: 10px 20px;
            border-radius: 6px;
            text-decoration: none;
            display: inline-block;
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
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>Order Details #<%= orderId %></h1>
            <p>View and manage order information</p>
        </div>
        
        <div class="content">
            <div class="info-section">
                <h3>Order Information</h3>
                <div class="info-grid">
                    <div>
                        <div class="info-label">Order ID</div>
                        <div class="info-value">#<%= orderDetail("order_id") %></div>
                    </div>
                    <div>
                        <div class="info-label">User ID</div>
                        <div class="info-value"><%= orderDetail("user_id") %></div>
                    </div>
                    <div>
                        <div class="info-label">Status</div>
                        <div class="info-value">
                            <% Select Case orderDetail("status")
                                Case 1: Response.Write "Pending"
                                Case 2: Response.Write "Processing"
                                Case 3: Response.Write "Shipped"
                                Case 4: Response.Write "Delivered"
                            End Select %>
                        </div>
                    </div>
                    <div>
                        <div class="info-label">Total Amount</div>
                        <div class="info-value">$<%= FormatNumber(orderDetail("total_amount"), 2) %></div>
                    </div>
                    <div>
                        <div class="info-label">Created At</div>
                        <div class="info-value"><%= FormatDateTime(orderDetail("created_at"), 1) & " " & FormatDateTime(orderDetail("created_at"), 4) %></div>
                    </div>
                    <div>
                        <div class="info-label">Updated At</div>
                        <div class="info-value"><%= IIf(Not IsNull(orderDetail("updated_at")), FormatDateTime(orderDetail("updated_at"), 1) & " " & FormatDateTime(orderDetail("updated_at"), 4), "-") %></div>
                    </div>
                </div>
            </div>
            
            <h3>Order Items</h3>
            <% If itemCount = 0 Then %>
                <p>No items in this order</p>
            <% Else %>
                <table>
                    <thead>
                        <tr>
                            <th>Item ID</th>
                            <th>Product ID</th>
                            <th>Quantity</th>
                            <th>Unit Price</th>
                            <th>Subtotal</th>
                            <th>Created At</th>
                        </tr>
                    </thead>
                    <tbody>
                        <% Dim total: total = 0 %>
                        <% For i = 0 To itemCount - 1 %>
                        <% Dim item: Set item = items(i) %>
                        <% Dim subtotal: subtotal = item("qty") * item("price") %>
                        <% total = total + subtotal %>
                        <tr>
                            <td><%= item("item_id") %></td>
                            <td><%= item("product_id") %></td>
                            <td><%= item("qty") %></td>
                            <td>$<%= FormatNumber(item("price"), 2) %></td>
                            <td>$<%= FormatNumber(subtotal, 2) %></td>
                            <td><%= FormatDateTime(item("created_at"), 2) %></td>
                        </tr>
                        <% Next %>
                        <tr class="total-row">
                            <td colspan="4" style="text-align: right;"><strong>Order Total:</strong></td>
                            <td><strong>$<%= FormatNumber(total, 2) %></strong></td>
                            <td></td>
                        </tr>
                    </tbody>
                </table>
            <% End If %>
            
            <div style="margin-top: 30px;">
                <a href="order_edit.asp?order_id=<%= orderId %>" class="btn btn-primary">Edit Order</a>
                <a href="orders_list.asp" class="btn btn-secondary">Back to List</a>
            </div>
        </div>
    </div>
</body>
</html>

<%
Function IIf(condition, truePart, falsePart)
    If condition Then IIf = truePart Else IIf = falsePart
End Function
%>