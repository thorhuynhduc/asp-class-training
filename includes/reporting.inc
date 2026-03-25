<%
'===================================================
' File: reporting.inc
' Hàm xử lý báo cáo và aggregation
'===================================================

' Hàm lấy Top N products by revenue
Function GetTopProducts(fromDate, toDate, topN)
    Dim conn, cmd, rs, products, count
    
    Set products = Server.CreateObject("Scripting.Dictionary")
    Set conn = GetConnection()
    
    If conn Is Nothing Then
        Set GetTopProducts = Nothing
        Exit Function
    End If
    
    ' Parameterized query với window function
    Dim sql
    sql = "SELECT TOP " & topN & " " & _
          "    p.product_id, " & _
          "    p.name AS product_name, " & _
          "    ISNULL(SUM(oi.qty * oi.price), 0) AS total_revenue, " & _
          "    ISNULL(SUM(oi.qty), 0) AS total_quantity, " & _
          "    COUNT(DISTINCT oi.order_id) AS order_count " & _
          "FROM test.dbo.products p " & _
          "LEFT JOIN test.dbo.order_items oi ON p.product_id = oi.product_id " & _
          "    AND oi.created_at BETWEEN ? AND ? " & _
          "GROUP BY p.product_id, p.name " & _
          "ORDER BY total_revenue DESC"

    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = sql
    cmd.Parameters.Append cmd.CreateParameter("@fromDate", 7, 1, 0, ConvertToSQLDate(fromDate) & " 00:00:00")
    cmd.Parameters.Append cmd.CreateParameter("@toDate", 7, 1, 0, ConvertToSQLDate(toDate) & " 23:59:59")
    
    Set rs = cmd.Execute()
    
    Dim i
    i = 0
    Do While Not rs.EOF
        Dim product
        Set product = Server.CreateObject("Scripting.Dictionary")

        product.Add "rank", i + 1
        product.Add "product_id", rs("product_id").Value
        product.Add "product_name", rs("product_name").Value
        product.Add "total_revenue", CDbl(rs("total_revenue").Value)
        product.Add "total_quantity", rs("total_quantity").Value
        product.Add "order_count", rs("order_count").Value
        
        products.Add i, product
        i = i + 1
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
    Set cmd = Nothing
    CloseConnection conn
    
    Set GetTopProducts = products
End Function

' Hàm lấy revenue per category và % tổng
Function GetCategoryBreakdown(fromDate, toDate)
    Dim conn, cmd, rs, categories, totalRevenue, count, percentage
    
    Set categories = Server.CreateObject("Scripting.Dictionary")
    Set conn = GetConnection()
    
    If conn Is Nothing Then
        Set GetCategoryBreakdown = Nothing
        Exit Function
    End If
    
    ' Lấy tổng revenue trước
    Dim sqlTotal
    sqlTotal = "SELECT ISNULL(SUM(oi.qty * oi.price), 0) AS total_revenue " & _
               "FROM test.dbo.order_items oi " & _
               "WHERE oi.created_at BETWEEN ? AND ?"
    
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = sqlTotal
    cmd.Parameters.Append cmd.CreateParameter("@fromDate", 7, 1, 0, ConvertToSQLDate(fromDate) & " 00:00:00")
    cmd.Parameters.Append cmd.CreateParameter("@toDate", 7, 1, 0, ConvertToSQLDate(toDate) & " 23:59:59")
    
    Set rs = cmd.Execute()
    totalRevenue = CDbl(rs("total_revenue"))
    rs.Close
    
    ' Lấy breakdown theo category
    Dim sql
    sql = "SELECT " & _
          "    c.category_id, " & _
          "    c.name AS category_name, " & _
          "    ISNULL(SUM(oi.qty * oi.price), 0) AS category_revenue, " & _
          "    ISNULL(SUM(oi.qty), 0) AS total_quantity, " & _
          "    COUNT(DISTINCT oi.order_id) AS order_count, " & _
          "    COUNT(DISTINCT p.product_id) AS product_count " & _
          "FROM test.dbo.categories c " & _
          "LEFT JOIN test.dbo.products p ON c.category_id = p.category_id " & _
          "LEFT JOIN test.dbo.order_items oi ON p.product_id = oi.product_id " & _
          "    AND oi.created_at BETWEEN ? AND ? " & _
          "GROUP BY c.category_id, c.name " & _
          "ORDER BY category_revenue DESC"
    
    cmd.CommandText = sql
    ClearCommandParameters cmd
    cmd.Parameters.Append cmd.CreateParameter("@fromDate", 7, 1, 0, ConvertToSQLDate(fromDate) & " 00:00:00")
    cmd.Parameters.Append cmd.CreateParameter("@toDate", 7, 1, 0, ConvertToSQLDate(toDate) & " 23:59:59")
    
    Set rs = cmd.Execute()
    
    count = 0
    Do While Not rs.EOF
        Dim category

        If totalRevenue > 0 Then
            percentage = (CDbl(rs("category_revenue")) / totalRevenue) * 100
        Else
            percentage = 0
        End If

        Set category = Server.CreateObject("Scripting.Dictionary")
        category.Add "category_id", rs("category_id").Value
        category.Add "category_name", rs("category_name").Value
        category.Add "category_revenue", CDbl(rs("category_revenue").Value)
        category.Add "percentage", percentage
        category.Add "total_quantity", CInt(rs("total_quantity").Value)
        category.Add "order_count", CInt(rs("order_count").Value)
        category.Add "product_count", CInt(rs("product_count").Value)
        
        categories.Add count, category
        count = count + 1
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
    Set cmd = Nothing
    CloseConnection conn
    
    ' Thêm total revenue vào dictionary
    Dim result
    Set result = Server.CreateObject("Scripting.Dictionary")
    result.Add "total_revenue", totalRevenue
    result.Add "categories", categories
    result.Add "category_count", count
    
    Set GetCategoryBreakdown = result
End Function

' Hàm lấy running total per day (window function)
Function GetDailyRunningTotal(fromDate, toDate)
    Dim conn, cmd, rs, dailyData, count
    
    Set dailyData = Server.CreateObject("Scripting.Dictionary")
    Set conn = GetConnection()
    
    If conn Is Nothing Then
        Set GetDailyRunningTotal = Nothing
        Exit Function
    End If
    
    ' Sử dụng window function cho running total
    Dim sql
    sql = "SELECT " & _
          "    sale_date_only, " & _
          "    daily_revenue, " & _
          "    SUM(daily_revenue) OVER (ORDER BY sale_date_only) AS running_total, " & _
          "    daily_orders, " & _
          "    daily_items " & _
          "FROM ( " & _
          "    SELECT " & _
          "        CAST(created_at AS DATE) AS sale_date_only, " & _
          "        ISNULL(SUM(qty * price), 0) AS daily_revenue, " & _
          "        COUNT(DISTINCT order_id) AS daily_orders, " & _
          "        SUM(qty) AS daily_items " & _
          "    FROM test.dbo.order_items " & _
          "    WHERE created_at BETWEEN ? AND ? " & _
          "    GROUP BY CAST(created_at AS DATE) " & _
          ") AS daily " & _
          "ORDER BY sale_date_only"
    
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = sql
    cmd.Parameters.Append cmd.CreateParameter("@fromDate", 7, 1, 0, ConvertToSQLDate(fromDate) & " 00:00:00")
    cmd.Parameters.Append cmd.CreateParameter("@toDate", 7, 1, 0, ConvertToSQLDate(toDate) & " 23:59:59")
    
    Set rs = cmd.Execute()
    
    count = 0
    Do While Not rs.EOF
        Dim dayData
        Set dayData = Server.CreateObject("Scripting.Dictionary")
        dayData.Add "sale_date", rs("sale_date_only").Value
        dayData.Add "daily_revenue", CDbl(rs("daily_revenue").Value)
        dayData.Add "running_total", CDbl(rs("running_total").Value)
        dayData.Add "daily_orders", CInt(rs("daily_orders").Value)
        dayData.Add "daily_items", CInt(rs("daily_items").Value)
        
        dailyData.Add count, dayData
        count = count + 1
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
    Set cmd = Nothing
    CloseConnection conn
    
    Set GetDailyRunningTotal = dailyData
End Function

' Hàm validate date range
Function ValidateDateRange(fromDate, toDate, maxDays)
    Dim isValid
    isValid = True
    
    If Not IsDate(fromDate) Or Not IsDate(toDate) Then
        isValid = False
    Else
        Dim dayDiff
        dayDiff = DateDiff("d", CDate(fromDate), CDate(toDate))
        If dayDiff < 0 Or dayDiff > maxDays Then
            isValid = False
        End If
    End If
    
    ValidateDateRange = isValid
End Function

' Hàm lấy summary statistics
Function GetSummaryStats(fromDate, toDate)
    Dim conn, cmd, rs, stats

    On Error Resume Next
    
    Set stats = Server.CreateObject("Scripting.Dictionary")
    Set conn = GetConnection()
    
    If conn Is Nothing Then
        Set GetSummaryStats = Nothing
        Exit Function
    End If
    
    Dim sql
    sql = "SELECT " & _
          "    COUNT(DISTINCT oi.order_id) AS total_orders, " & _
          "    SUM(oi.qty * oi.price) AS total_revenue, " & _
          "    SUM(oi.qty) AS total_items_sold, " & _
          "    AVG(oi.qty * oi.price) AS avg_order_value, " & _
          "    COUNT(DISTINCT p.product_id) AS products_sold, " & _
          "    COUNT(DISTINCT c.category_id) AS categories_sold " & _
          "FROM test.dbo.order_items oi " & _
          "INNER JOIN test.dbo.products p ON oi.product_id = p.product_id " & _
          "INNER JOIN test.dbo.categories c ON p.category_id = c.category_id " & _
          "WHERE oi.created_at BETWEEN ? AND ?"
    
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = sql
    cmd.Parameters.Append cmd.CreateParameter("@fromDate", 7, 1, 0, ConvertToSQLDate(fromDate) & " 00:00:00")
    cmd.Parameters.Append cmd.CreateParameter("@toDate", 7, 1, 0, ConvertToSQLDate(toDate) & " 23:59:59")
    
    Set rs = cmd.Execute()

        ' Kiểm tra lỗi sau execute
    If Err.Number <> 0 Then
        WriteLog "lab4", "GetSummaryStats error: " & Err.Description
        Err.Clear
    ElseIf Not rs.EOF Then
        stats.Add "total_orders", rs("total_orders").Value
        stats.Add "total_revenue", CDbl(rs("total_revenue").Value)
        stats.Add "total_items_sold", rs("total_items_sold").Value
        stats.Add "avg_order_value", CDbl(rs("avg_order_value").Value)
        stats.Add "products_sold", rs("products_sold").Value
        stats.Add "categories_sold", rs("categories_sold").Value
    End If

    On Error GoTo 0
    Set GetSummaryStats = stats

    rs.Close
    Set rs = Nothing
    Set cmd = Nothing
    CloseConnection conn
End Function
%>