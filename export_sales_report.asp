<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/reporting.inc"-->

<%
' Kiểm tra đăng nhập
If Not IsAuthenticated() Then
    Response.Status = "401 Unauthorized"
    Response.End
End If

' ====================================================
' HÀM XỬ LÝ DATE TỪ URL
' ====================================================
Function ParseDateFromString(dateString)
    Dim result
    
    On Error Resume Next
    
    ' Thử parse trực tiếp
    result = CDate(dateString)
    
    If Err.Number <> 0 Then
        ' Nếu lỗi, thử parse với định dạng MM/DD/YYYY
        Err.Clear
        
        Dim parts
        parts = Split(dateString, "/")
        If UBound(parts) = 2 Then
            result = DateSerial(parts(2), parts(0), parts(1))
        Else
            result = Date()
        End If
    End If
    
    On Error GoTo 0
    
    ParseDateFromString = result
End Function

' Lấy parameters
Dim fromDate, toDate, topN, maxDays, errorMsg
Dim topProducts, categoryData, dailyData, summaryStats

maxDays = 365
errorMsg = ""

' Lấy và xử lý fromDate
Dim fromDateRaw, toDateRaw
fromDateRaw = Request.QueryString("from")
toDateRaw = Request.QueryString("to")
topN = Request.QueryString("topN")

' Parse date
If fromDateRaw <> "" Then
    fromDate = ParseDateFromString(fromDateRaw)
Else
    fromDate = DateAdd("m", -1, Date())
End If

If toDateRaw <> "" Then
    toDate = ParseDateFromString(toDateRaw)
Else
    toDate = Date()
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

' Lấy dữ liệu nếu không có lỗi
If errorMsg = "" Then
    On Error Resume Next
    
    Set topProducts = GetTopProducts(fromDate, toDate, topN)
    If Err.Number <> 0 Then
        errorMsg = "Error getting top products: " & Err.Description
    End If
    
    Set categoryData = GetCategoryBreakdown(fromDate, toDate)
    If Err.Number <> 0 And errorMsg = "" Then
        errorMsg = "Error getting category breakdown: " & Err.Description
    End If
    
    Set dailyData = GetDailyRunningTotal(fromDate, toDate)
    If Err.Number <> 0 And errorMsg = "" Then
        errorMsg = "Error getting daily data: " & Err.Description
    End If
    
    Set summaryStats = GetSummaryStats(fromDate, toDate)
    If Err.Number <> 0 And errorMsg = "" Then
        errorMsg = "Error getting summary stats: " & Err.Description
    End If
    
    On Error GoTo 0
End If

' Nếu có lỗi, hiển thị thông báo thay vì crash
If errorMsg <> "" Then
    Response.ContentType = "text/plain"
    Response.Write "Error: " & errorMsg
    Response.End
End If

' Set headers cho CSV
Response.ContentType = "text/csv"
Response.AddHeader "Content-Disposition", "attachment; filename=sales_report_" & Replace(fromDate, "/", "-") & "_to_" & Replace(toDate, "/", "-") & ".csv"

' Ghi CSV
Response.Write "SALES REPORT" & vbCrLf
Response.Write "Generated:," & Now() & vbCrLf
Response.Write "Date Range:," & fromDate & "," & toDate & vbCrLf
Response.Write vbCrLf

' Summary
Response.Write "SUMMARY STATISTICS" & vbCrLf
Response.Write "Total Revenue,Total Orders,Total Items,Avg Order Value,Products Sold,Categories Sold" & vbCrLf
Response.Write """" & SafeNumber(summaryStats("total_revenue"), 2, 0) & ""","
Response.Write summaryStats("total_orders") & ","
Response.Write summaryStats("total_items_sold") & ","
Response.Write """" & SafeNumber(summaryStats("avg_order_value"), 2, 0) & ""","
Response.Write summaryStats("products_sold") & ","
Response.Write summaryStats("categories_sold")
Response.Write vbCrLf & vbCrLf

' Top Products
Response.Write "TOP " & topN & " PRODUCTS BY REVENUE" & vbCrLf
Response.Write "Rank,Product ID,Product Name,Quantity Sold,Orders,Revenue,% of Total" & vbCrLf

Dim i, product, totalRevenueAmt
totalRevenueAmt = summaryStats("total_revenue")
For i = 0 To topProducts.Count - 1
    Set product = topProducts(i)
    Dim percentage

    If totalRevenueAmt > 0 Then
        percentage = (CInt(product("total_revenue")) / totalRevenueAmt) * 100
    Else
        percentage = 0
    End If
    
    Response.Write product("rank") & ","
    Response.Write product("product_id") & ","
    Response.Write """" & product("product_name") & ""","
    Response.Write product("total_quantity") & ","
    Response.Write product("order_count") & ","
    Response.Write """" & SafeNumber(product("total_revenue"), 2, 0) & ""","
    Response.Write SafeNumber(percentage, 2, 0) & "%"
    Response.Write vbCrLf
Next
Response.Write vbCrLf

' Category Breakdown
Response.Write "REVENUE BY CATEGORY" & vbCrLf
Response.Write "Category,Products,Orders,Quantity,Revenue,% of Total" & vbCrLf

Dim categories, cat
Set categories = categoryData("categories")
For i = 0 To categoryData("category_count") - 1
    Set cat = categories(i)
    Response.Write """" & cat("category_name") & ""","
    Response.Write cat("product_count") & ","
    Response.Write cat("order_count") & ","
    Response.Write cat("total_quantity") & ","
    Response.Write """" & SafeNumber(cat("category_revenue"), 2, 0) & ""","
    Response.Write SafeNumber(cat("percentage"), 2, 0) & "%"
    Response.Write vbCrLf
Next
Response.Write "TOTAL,,,," & SafeNumber(categoryData("total_revenue"), 2, 0) & ",100%"
Response.Write vbCrLf & vbCrLf

' Daily Running Total
Response.Write "DAILY SALES & RUNNING TOTAL" & vbCrLf
Response.Write "Date,Orders,Items,Daily Revenue,Running Total" & vbCrLf

Dim dayData
For i = 0 To dailyData.Count - 1
    Set dayData = dailyData(i)
    Response.Write """" & dayData("sale_date") & ""","
    Response.Write dayData("daily_orders") & ","
    Response.Write dayData("daily_items") & ","
    Response.Write """" & SafeNumber(dayData("daily_revenue"), 2, 0) & ""","
    Response.Write """" & SafeNumber(dayData("running_total"), 2, 0) & """"
    Response.Write vbCrLf
Next

' Ghi log
InsertLog "lab4", "Sales report exported: " & fromDate & " to " & toDate, "SUCCESS"
%>