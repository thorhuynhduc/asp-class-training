<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/pagination.inc"-->

<%
If Not IsAuthenticated() Then
    Response.Status = "401 Unauthorized"
    Response.End
End If

Dim pageNum, pageSize, format, lastId, ordersPage
pageNum = Request.QueryString("page")
pageSize = Request.QueryString("pageSize")
format = LCase(Request.QueryString("format"))

If pageNum = "" Or Not IsNumeric(pageNum) Then pageNum = 1
If pageSize = "" Or Not IsNumeric(pageSize) Then pageSize = 50
If format = "" Then format = "csv"

pageNum = CInt(pageNum)
pageSize = CInt(pageSize)

' Tính lastId cho keyset pagination
lastId = (pageNum - 1) * pageSize

Set ordersPage = GetOrdersPage(lastId, pageSize)

If ordersPage Is Nothing Or ordersPage("count") = 0 Then
    Response.Status = "404 Not Found"
    Response.Write "No data found"
    Response.End
End If

Dim ordersData, orderCount
ordersData = ordersPage("data")
orderCount = ordersPage("count")

Select Case format
    Case "csv"
        Response.ContentType = "text/csv"
        Response.AddHeader "Content-Disposition", "attachment; filename=orders_page_" & pageNum & ".csv"
        
        ' Header
        Response.Write "order_id,user_id,total_amount,status,created_at,updated_at" & vbCrLf
        
        ' Data
        Dim i
        For i = 0 To orderCount - 1
            Dim order: Set order = ordersData(i)
            Response.Write order("order_id") & ","
            Response.Write order("user_id") & ","
            Response.Write order("total_amount") & ","
            Response.Write order("status") & ","
            Response.Write """" & order("created_at") & ""","
            Response.Write """" & IIf(Not IsNull(order("updated_at")), order("updated_at"), "") & """"
            Response.Write vbCrLf
        Next
        
    Case "json"
        Response.ContentType = "application/json"
        Response.AddHeader "Content-Disposition", "attachment; filename=orders_page_" & pageNum & ".json"
        
        Response.Write "{"
        Response.Write """page"":" & pageNum & ","
        Response.Write """pageSize"":" & pageSize & ","
        Response.Write """count"":" & orderCount & ","
        Response.Write """data"":["
        
        For i = 0 To orderCount - 1
            Set order = ordersData(i)
            If i > 0 Then Response.Write ","
            Response.Write "{"
            Response.Write """order_id"":" & order("order_id") & ","
            Response.Write """user_id"":" & order("user_id") & ","
            Response.Write """total_amount"":" & order("total_amount") & ","
            Response.Write """status"":" & order("status") & ","
            Response.Write """created_at"":" & """" & order("created_at") & """" & ","
            If IsNull(order("updated_at")) Or order("updated_at") = "" Then
                Response.Write """updated_at"":null"
            Else
                Response.Write """updated_at"":" & """" & order("updated_at") & """"
            End If
            Response.Write "}"
        Next
        
        Response.Write "]}"
        
    Case Else
        Response.Status = "400 Bad Request"
        Response.Write "Unsupported format. Use ?format=csv or ?format=json"
End Select

WriteLog "lab3", "Exported page " & pageNum & " as " & format
%>