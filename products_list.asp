<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/access_db.inc"-->
<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

' Initialize Access database if needed
Call InitializeAccessDatabase()

' Get initial products from Access
Dim products, pageSize, lastId, hasProducts, initialLastProductId, lastProduct, i
pageSize = 5
lastId = 0

Set products = AccessGetProducts(pageSize, lastId)
hasProducts = False
initialLastProductId = 0
Set lastProduct = Nothing

If Not products Is Nothing Then
    If products.Count > 0 Then
        hasProducts = True
        Set lastProduct = products(products.Count - 1)
        If Not lastProduct Is Nothing Then
            initialLastProductId = lastProduct("product_id")
        End If
    End If
End If
%>
<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(Application("app_name")) %> - Products</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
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
        .stats-bar {
            background: #f8f9fa;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .stats-item {
            font-size: 14px;
            color: #666;
        }
        .stats-value {
            font-weight: bold;
            color: #667eea;
        }
        .product-list {
            margin: 20px 0;
        }
        .product-item {
            background: #f8f9fa;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 15px;
            transition: all 0.3s;
            border-left: 4px solid #667eea;
        }
        .product-item:hover {
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
            transform: translateX(5px);
        }
        .product-info h3 {
            color: #333;
            margin-bottom: 10px;
        }
        .product-info p {
            color: #666;
            margin: 5px 0;
        }
        .product-meta {
            font-size: 12px;
            color: #999;
            margin-top: 10px;
        }
        .loader {
            text-align: center;
            padding: 20px;
            color: #667eea;
            font-weight: bold;
        }
        .end-message {
            text-align: center;
            padding: 20px;
            color: #999;
            font-style: italic;
        }
        .error-message {
            background: #ffebee;
            color: #c62828;
            padding: 15px;
            margin: 10px;
            border-radius: 8px;
            border-left: 4px solid #f44336;
        }
        .btn {
            padding: 10px 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            text-decoration: none;
            border-radius: 5px;
            display: inline-block;
        }
        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        .loader:before {
            content: '';
            display: inline-block;
            width: 20px;
            height: 20px;
            border: 2px solid #667eea;
            border-top-color: transparent;
            border-radius: 50%;
            animation: spin 1s linear infinite;
            margin-right: 10px;
            vertical-align: middle;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🛍️ Products with Infinite Scroll</h1>
            <p>Scroll down to load more products automatically via AJAX</p>
        </div>
        
        <div class="content">
            <div class="stats-bar">
                <div class="stats-item">
                    Application: <span class="stats-value"><%= Application("app_name") %></span>
                </div>
                <div class="stats-item">
                    Active Sessions: <span class="stats-value"><%= Application("active_sessions") %></span>
                </div>
                <div class="stats-item">
                    Total Visits: <span class="stats-value"><%= Application("total_visits") %></span>
                </div>
                <div class="stats-item">
                    Database: <span class="stats-value">Microsoft Access</span>
                </div>
            </div>
            
            <div id="product-list" class="product-list">
                <% If hasProducts Then %>
                    <% For i = 0 To products.Count - 1 %>
                    <% Dim product: Set product = products(i) %>
                    <div class="product-item" data-id="<%= product("product_id") %>">
                        <div class="product-info">
                            <h3><%= SafeOutput(product("name")) %></h3>
                            <p>Category: <%= SafeOutput(product("category") & "") %></p>
                            <p>Price: $<%= FormatNumber(product("price"), 2) %></p>
                            <div class="product-meta">
                                Product ID: <%= product("product_id") %> | 
                                Created: <%= SafeDisplayDate(product("created_at")) %>
                            </div>
                        </div>
                    </div>
                    <% Next %>
                <% Else %>
                    <div class="end-message">No products found. Upload some products to get started.</div>
                <% End If %>
            </div>
            
            <div style="margin-top: 20px; text-align: center;">
                <a href="import_access.asp" class="btn">📤 Import to Access</a>
                <a href="export_utf8.asp" class="btn">📥 Export UTF-8 CSV</a>
            </div>
        </div>
    </div>
    
    <script src="js/infinite_scroll.js"></script>
    <script>
        // Pass initial data to JavaScript
        var initialLastId = <%= initialLastProductId %>;
        InfiniteScroll.init({
            containerId: 'product-list',
            endpoint: 'ajax_handler.asp',
            pageSize: 5,
            lastId: initialLastId,
            threshold: 200
        });
    </script>
</body>
</html>
<%
Function SafeDisplayDate(value)
    If IsDate(value) Then
        SafeDisplayDate = FormatDateTime(CDate(value), 2)
    Else
        SafeDisplayDate = ""
    End If
End Function
%>
