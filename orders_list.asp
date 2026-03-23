<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/pagination.inc"-->
<%
' Kiểm tra đăng nhập
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim pageSize, lastId, currentPage, ordersPage
Dim hasMore, i

' Lấy parameters
pageSize = Request.QueryString("pageSize")
If pageSize = "" Or Not IsNumeric(pageSize) Then pageSize = 50
pageSize = CInt(pageSize)
If pageSize < 1 Or pageSize > 500 Then pageSize = 50

lastId = Request.QueryString("lastId")
If lastId = "" Or Not IsNumeric(lastId) Then lastId = 0
lastId = CLng(lastId)

currentPage = Request.QueryString("page")
If currentPage = "" Or Not IsNumeric(currentPage) Then currentPage = 1
currentPage = CInt(currentPage)

' Lấy dữ liệu
Set ordersPage = GetOrdersPage(lastId, pageSize)

If ordersPage Is Nothing Then
    Response.Write "Cannot load orders"
    Response.End
End If

Dim ordersData, orderCount
ordersData = ordersPage("data")
orderCount = ordersPage("count")
hasMore = (orderCount = pageSize)
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Orders Management</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            font-family: 'Segoe UI', Arial, sans-serif;
            background: #f5f5f5;
            padding: 20px;
        }
        .container {
            max-width: 1400px;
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
        .toolbar {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 20px;
            flex-wrap: wrap;
            gap: 15px;
        }
        .btn {
            padding: 10px 20px;
            border-radius: 6px;
            text-decoration: none;
            font-weight: 500;
            transition: all 0.3s;
            display: inline-block;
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
        .btn-danger {
            background: #ffebee;
            color: #f44336;
        }
        .btn-info {
            background: #e3f2fd;
            color: #2196F3;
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
            color: #555;
        }
        tr:hover {
            background: #f5f5f5;
        }
        .status {
            display: inline-block;
            padding: 4px 8px;
            border-radius: 4px;
            font-size: 12px;
            font-weight: 600;
        }
        .status-1 { background: #e3f2fd; color: #2196F3; }
        .status-2 { background: #e8f5e9; color: #4caf50; }
        .status-3 { background: #fff3e0; color: #ff9800; }
        .status-4 { background: #ffebee; color: #f44336; }
        .pagination {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-top: 20px;
            padding-top: 20px;
            border-top: 1px solid #e0e0e0;
        }
        .page-size-selector {
            display: inline-block;
            margin-left: 10px;
        }
        .action-buttons {
            display: flex;
            gap: 8px;
        }
        .action-btn {
            padding: 4px 8px;
            font-size: 12px;
            text-decoration: none;
            border-radius: 4px;
        }
        .export-section {
            display: flex;
            gap: 10px;
            align-items: center;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📦 Orders Management</h1>
            <p>Quản lý đơn hàng với keyset pagination</p>
        </div>
        
        <div class="content">
            <div class="toolbar">
                <div>
                    <a href="order_edit.asp?action=create" class="btn btn-primary">+ Create New Order</a>
                    <a href="upload_orders.asp" class="btn btn-secondary">📤 Bulk Import</a>
                </div>
                <div class="export-section">
                    <span>Export current page:</span>
                    <a href="export_orders_page.asp?page=<%= currentPage %>&pageSize=<%= pageSize %>&format=csv" 
                       class="btn btn-info">CSV</a>
                    <a href="export_orders_page.asp?page=<%= currentPage %>&pageSize=<%= pageSize %>&format=json" 
                       class="btn btn-info">JSON</a>
                </div>
            </div>
            
            <% If orderCount = 0 Then %>
                <div style="text-align: center; padding: 50px; color: #999;">
                    <h3>No orders found</h3>
                    <p>Click "Create New Order" to get started</p>
                </div>
            <% Else %>
                <table>
                    <thead>
                        <tr>
                            <th>Order ID</th>
                            <th>User ID</th>
                            <th>Total Amount</th>
                            <th>Status</th>
                            <th>Created At</th>
                            <th>Updated At</th>
                            <th>Actions</th>
                        </tr>
                    </thead>
                    <tbody>
                        <% For i = 0 To orderCount - 1 %>
                        <% Dim order: Set order = ordersData(i) %>
                        <tr>
                            <td>#<%= order("order_id") %></td>
                            <td><%= order("user_id") %></td>
                            <td>$<%= FormatNumber(order("total_amount"), 2) %></td>
                            <td>
                                <span class="status status-<%= order("status") %>">
                                    <% Select Case order("status")
                                        Case 1: Response.Write "Pending"
                                        Case 2: Response.Write "Processing"
                                        Case 3: Response.Write "Shipped"
                                        Case 4: Response.Write "Delivered"
                                        Case Else: Response.Write "Unknown"
                                    End Select %>
                                </span>
                            </td>
                            <td><%= FormatDateTime(order("created_at"), 2) %></td>
                            <td><%= IIf(Not IsNull(order("updated_at")), FormatDateTime(order("updated_at"), 2), "-") %></td>
                            <td class="action-buttons">
                                <a href="order_detail.asp?order_id=<%= order("order_id") %>" class="action-btn btn-info">View</a>
                                <a href="order_edit.asp?action=edit&order_id=<%= order("order_id") %>" class="action-btn btn-secondary">Edit</a>
                                <a href="order_delete.asp?order_id=<%= order("order_id") %>" 
                                   class="action-btn btn-danger" 
                                   onclick="return confirm('Are you sure?')">Delete</a>
                            </td>
                        </tr>
                        <% Next %>
                    </tbody>
                </table>
                
                <div class="pagination">
                    <div>
                        <strong>Page <%= currentPage %></strong> | 
                        Showing <%= orderCount %> records
                        <div class="page-size-selector">
                            <label>Page size:</label>
                            <select onchange="window.location.href='?pageSize='+this.value+'&lastId=0'">
                                <option value="25" <% If pageSize=25 Then Response.Write "selected" %>>25</option>
                                <option value="50" <% If pageSize=50 Then Response.Write "selected" %>>50</option>
                                <option value="100" <% If pageSize=100 Then Response.Write "selected" %>>100</option>
                                <option value="200" <% If pageSize=200 Then Response.Write "selected" %>>200</option>
                            </select>
                        </div>
                    </div>
                    <div>
                        <% If lastId > 0 Then %>
                            <a href="?lastId=0&pageSize=<%= pageSize %>&page=1" class="btn btn-secondary">« First</a>
                            <a href="?lastId=<%= ordersData(0)("order_id") - pageSize %>&pageSize=<%= pageSize %>&page=<%= currentPage - 1 %>" 
                               class="btn btn-secondary" onclick="return <%= currentPage > 1 %>">‹ Previous</a>
                        <% End If %>
                        
                        <% If hasMore Then %>
                            <a href="?lastId=<%= ordersData(orderCount-1)("order_id") %>&pageSize=<%= pageSize %>&page=<%= currentPage + 1 %>" 
                               class="btn btn-primary">Next ›</a>
                        <% End If %>
                    </div>
                </div>
            <% End If %>
        </div>
    </div>
</body>
</html>