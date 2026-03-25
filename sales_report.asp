<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/reporting.inc"-->
<%
' Kiểm tra đăng nhập
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

' Khởi tạo biến
Dim fromDate, toDate, topN, maxDays, errorMsg
Dim topProducts, categoryData, dailyData, summaryStats
Dim startTime, endTime, queryTime

maxDays = 365 ' Giới hạn 365 ngày để tránh full table scan

' Lấy parameters
fromDate = Request.QueryString("from")
toDate = Request.QueryString("to")
topN = Request.QueryString("topN")

If fromDate = "" Then
    fromDate = DateAdd("m", -1, Date()) ' Mặc định 1 tháng trước
Else
    fromDate = CDate(fromDate)
End If

If toDate = "" Then
    toDate = Date() ' Mặc định hôm nay
Else
    toDate = CDate(toDate)
End If

If topN = "" Or Not IsNumeric(topN) Then
    topN = 10
Else
    topN = CInt(topN)
    If topN < 1 Then topN = 10
    If topN > 100 Then topN = 100
End If

' Validate date range
If Not ValidateDateRange(fromDate, toDate, maxDays) Then
    errorMsg = "Invalid date range. Maximum range is " & maxDays & " days."
End If

' Bắt đầu đo thời gian
startTime = Timer()

' Lấy dữ liệu nếu không có lỗi
If errorMsg = "" Then
    Set topProducts = GetTopProducts(fromDate, toDate, topN)
    Set categoryData = GetCategoryBreakdown(fromDate, toDate)
    Set dailyData = GetDailyRunningTotal(fromDate, toDate)
    Set summaryStats = GetSummaryStats(fromDate, toDate)
End If

' Kết thúc đo thời gian
endTime = Timer()
queryTime = endTime - startTime

' Ghi log
If errorMsg = "" Then
    WriteLog "lab4", "Sales report generated: " & FormatDateTime(fromDate, 2) & " to " & FormatDateTime(toDate, 2) & " (Time: " & FormatNumber(queryTime, 3) & "s)"
Else
    WriteLog "lab4", "Sales report error: " & errorMsg
End If
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Sales Report</title>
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
        .filter-form {
            background: #f8f9fa;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 30px;
        }
        .form-group {
            display: inline-block;
            margin-right: 15px;
            margin-bottom: 10px;
        }
        label {
            display: block;
            margin-bottom: 5px;
            font-weight: 600;
            font-size: 12px;
            color: #666;
        }
        input, select {
            padding: 8px 12px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 14px;
        }
        .btn {
            padding: 8px 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            border-radius: 4px;
            cursor: pointer;
        }
        .btn-export {
            background: #4caf50;
            margin-left: 10px;
        }
        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }
        .stat-card {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 20px;
            border-radius: 10px;
            text-align: center;
        }
        .stat-value {
            font-size: 28px;
            font-weight: bold;
        }
        .stat-label {
            font-size: 12px;
            opacity: 0.9;
            margin-top: 5px;
        }
        .section {
            margin-bottom: 40px;
        }
        .section-title {
            font-size: 20px;
            font-weight: bold;
            margin-bottom: 15px;
            padding-bottom: 10px;
            border-bottom: 2px solid #667eea;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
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
        .text-right {
            text-align: right;
        }
        .progress-bar {
            background: #e0e0e0;
            border-radius: 10px;
            overflow: hidden;
            height: 8px;
            width: 100%;
        }
        .progress-fill {
            background: #4caf50;
            height: 100%;
            transition: width 0.3s;
        }
        .error-message {
            background: #ffebee;
            color: #c62828;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
            border-left: 4px solid #f44336;
        }
        .performance-note {
            background: #e3f2fd;
            padding: 10px;
            border-radius: 4px;
            font-size: 12px;
            color: #1976d2;
            margin-top: 20px;
            text-align: center;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📊 Sales Report</h1>
            <p>Phân tích doanh số với aggregation và window functions</p>
        </div>
        
        <div class="content">
            <!-- Filter Form -->
            <div class="filter-form">
                <form method="get" action="sales_report.asp">
                    <div class="form-group">
                        <label>From Date</label>
                        <input type="date" name="from" value="<%= FormatDateTime(fromDate, 2) %>">
                    </div>
                    <div class="form-group">
                        <label>To Date</label>
                        <input type="date" name="to" value="<%= FormatDateTime(toDate, 2) %>">
                    </div>
                    <div class="form-group">
                        <label>Top N Products</label>
                        <select name="topN">
                            <% For i = 5 To 50 Step 5 %>
                                <option value="<%= i %>" <% If topN = i Then Response.Write "selected" %>><%= i %></option>
                            <% Next %>
                        </select>
                    </div>
                    <div class="form-group">
                        <label>&nbsp;</label>
                        <button type="submit" class="btn">🔍 Generate Report</button>
                        <a href="export_sales_report.asp?from=<%= fromDate %>&to=<%= toDate %>&topN=<%= topN %>" class="btn btn-export">📥 Export CSV</a>
                    </div>
                </form>
            </div>
            
            <% If errorMsg <> "" Then %>
                <div class="error-message">
                    <strong>❌ Error:</strong> <%= Server.HTMLEncode(errorMsg) %>
                </div>
            <% Else %>
            
            <!-- Summary Statistics -->
            <div class="stats-grid">
                <div class="stat-card">
                    <div class="stat-value">$<%= SafeNumber(summaryStats("total_revenue"), 0, 0) %></div>
                    <div class="stat-label">Total Revenue</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value"><%= SafeNumber(summaryStats("total_orders"), 0, 0) %></div>
                    <div class="stat-label">Total Orders</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value"><%= SafeNumber(summaryStats("total_items_sold"), 0, 0) %></div>
                    <div class="stat-label">Items Sold</div>
                </div>
                <div class="stat-card">
                    <div class="stat-value">$<%= SafeNumber(summaryStats("avg_order_value"), 2, 0) %></div>
                    <div class="stat-label">Avg Order Value</div>
                </div>
            </div>
            
            <!-- Top Products -->
            <div class="section">
                <div class="section-title">🏆 Top <%= topN %> Products by Revenue</div>
                <table>
                    <thead>
                        <tr>
                            <th>Rank</th>
                            <th>Product Name</th>
                            <th class="text-right">Quantity Sold</th>
                            <th class="text-right">Orders</th>
                            <th class="text-right">Revenue</th>
                            <th class="text-right">% of Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        <% 
                        Dim i, product, totalRevenue
                        totalRevenue = summaryStats("total_revenue")
                        For i = 0 To topProducts.Count - 1
                            Set product = topProducts(i)
                            Dim percentage

                            If CDbl(totalRevenue) > 0 Then
                                percentage = (CDbl(product("total_revenue")) / CDbl(totalRevenue)) * 100
                            Else
                                percentage = 0
                            End If
                        %>
                        <tr>
                            <td><%= product("rank") %></td>
                            <td><%= SafeOutput(product("product_name")) %></td>
                            <td class="text-right"><%= SafeNumber(product("total_quantity"), 0, 0) %></td>
                            <td class="text-right"><%= SafeNumber(product("order_count"), 0, 0) %></td>
                            <td class="text-right">$<%= SafeNumber(product("total_revenue"), 2, 0) %></td>
                            <td class="text-right">
                                <%= SafeNumber(percentage, 1, 0) %>% 
                                <div class="progress-bar">
                                    <div class="progress-fill" style="width: <%= SafeNumber(percentage, 1, 0) %>%"></div>
                                </div>
                            </td>
                        </tr>
                        <% Next %>
                    </tbody>
                </table>
            </div>
            
            <!-- Category Breakdown -->
            <div class="section">
                <div class="section-title">📁 Revenue by Category</div>
                <table>
                    <thead>
                        <tr>
                            <th>Category</th>
                            <th class="text-right">Products</th>
                            <th class="text-right">Orders</th>
                            <th class="text-right">Quantity</th>
                            <th class="text-right">Revenue</th>
                            <th class="text-right">% of Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        <% 
                        Dim categories, cat
                        Set categories = categoryData("categories")
                        For i = 0 To categoryData("category_count") - 1
                            Set cat = categories(i)
                        %>
                        <tr>
                            <td><%= SafeOutput(cat("category_name")) %></td>
                            <td class="text-right"><%= SafeNumber(cat("product_count"), 0, 0) %></td>
                            <td class="text-right"><%= SafeNumber(cat("order_count"), 0, 0) %></td>
                            <td class="text-right"><%= SafeNumber(cat("total_quantity"), 0, 0) %></td>
                            <td class="text-right">$<%= SafeNumber(cat("category_revenue"), 2, 0) %></td>
                            <td class="text-right">
                                <%= SafeNumber(cat("percentage"), 1, 0) %>%
                                <div class="progress-bar">
                                    <div class="progress-fill" style="width: <%= SafeNumber(cat("percentage"), 1, 0) %>%"></div>
                                </div>
                            </td>
                        </tr>
                        <% Next %>
                        <tr style="background: #f8f9fa; font-weight: bold;">
                            <td><strong>TOTAL</strong></td>
                            <td class="text-right"><strong>-</strong></td>
                            <td class="text-right"><strong><%= SafeNumber(summaryStats("total_orders"), 0, 0) %></strong></td>
                            <td class="text-right"><strong><%= SafeNumber(summaryStats("total_items_sold"), 0, 0) %></strong></td>
                            <td class="text-right"><strong>$<%= SafeNumber(categoryData("total_revenue"), 2, 0) %></strong></td>
                            <td class="text-right"><strong>100%</strong></td>
                        </tr>
                    </tbody>
                </table>
            </div>
            
            <!-- Daily Running Total (Window Function) -->
            <div class="section">
                <div class="section-title">📈 Daily Sales & Running Total (Window Function)</div>
                <table>
                    <thead>
                        <tr>
                            <th>Date</th>
                            <th class="text-right">Orders</th>
                            <th class="text-right">Items</th>
                            <th class="text-right">Daily Revenue</th>
                            <th class="text-right">Running Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        <% 
                        Dim dayData
                        For i = 0 To dailyData.Count - 1
                            Set dayData = dailyData(i)
                        %>
                        <tr>
                            <td><%= FormatDateTime(dayData("sale_date"), 2) %></td>
                            <td class="text-right"><%= SafeNumber(dayData("daily_orders"), 0, 0) %></td>
                            <td class="text-right"><%= SafeNumber(dayData("daily_items"), 0, 0) %></td>
                            <td class="text-right">$<%= SafeNumber(dayData("daily_revenue"), 2, 0) %></td>
                            <td class="text-right"><strong>$<%= SafeNumber(dayData("running_total"), 2, 0) %></strong></td>
                        </tr>
                        <% Next %>
                    </tbody>
                </table>
            </div>
            
            <!-- Performance Note -->
            <div class="performance-note">
                ⚡ Query execution time: <strong><%= SafeNumber(queryTime, 3, 0) %> seconds</strong> | 
                Date range: <%= FormatDateTime(fromDate, 2) %> to <%= FormatDateTime(toDate, 2) %> (<%= DateDiff("d", fromDate, toDate) + 1 %> days) |
                Top N: <%= topN %> products
            </div>
            
            <% End If %>
        </div>
    </div>
</body>
</html>