<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/error_handler.inc"-->
<!--#include file="includes/access_db.inc"-->

<%
' Set JSON content type
Response.ContentType = "application/json"
Response.CharSet = "UTF-8"

' Check authentication
If Not IsAuthenticated() Then
    Response.Write "{""success"":false,""error"":""Not authenticated""}"
    Response.End
End If

Dim action, pageSize, lastId, products
action = Request.QueryString("action")
pageSize = Request.QueryString("pageSize")
lastId = Request.QueryString("lastId")

' Validate parameters
If pageSize = "" Or Not IsNumeric(pageSize) Then pageSize = 50
pageSize = CInt(pageSize)
If pageSize < 1 Then pageSize = 50
If pageSize > 200 Then pageSize = 200

If lastId = "" Or Not IsNumeric(lastId) Then lastId = 0
lastId = CLng(lastId)

Select Case action
    Case "load_products"
        Call LoadProducts()
    Case "load_orders"
        Call LoadOrders()
    Case Else
        Response.Write "{""success"":false,""error"":""Invalid action""}"
End Select

Sub LoadProducts()
    Dim products, items, i
    
    On Error Resume Next
    
    Set products = AccessGetProducts(pageSize, lastId)
    
    If Err.Number <> 0 Then
        Call HandleJSONError("Database error: " & Err.Description)
        Exit Sub
    End If
    
    If products Is Nothing Then
        Response.Write "{""success"":true,""data"":[],""lastId"":0,""hasMore"":false}"
        Exit Sub
    End If
    
    ' Build JSON response
    Response.Write "{"
    Response.Write """success"":true,"
    Response.Write """data"":["
    
    For i = 0 To products.Count - 1
        Dim p: Set p = products(i)
        
        If i > 0 Then Response.Write ","
        Response.Write "{"
        Response.Write """product_id"":" & p("product_id") & ","
        Response.Write """name"":""" & EscapeJSON(p("name")) & ""","
        Response.Write """category"":""" & EscapeJSON(p("category")) & ""","
        Response.Write """price"":" & p("price") & ","
        Response.Write """created_at"":""" & p("created_at") & """"
        Response.Write "}"
    Next
    
    Dim newLastId
    If products.Count > 0 Then
        newLastId = products(products.Count - 1)("product_id")
    Else
        newLastId = lastId
    End If
    
    Response.Write "],"
    Response.Write """lastId"":" & newLastId & ","
    Response.Write """hasMore"":" & IIf(products.Count = pageSize, "true", "false")
    Response.Write "}"
    
    Set products = Nothing
    On Error GoTo 0
End Sub

Sub LoadOrders()
    ' Similar implementation for orders
    Response.Write "{""success"":true,""data"":[],""lastId"":0,""hasMore"":false}"
End Sub

Function EscapeJSON(str)
    If IsNull(str) Or IsEmpty(str) Then
        EscapeJSON = ""
    Else
        EscapeJSON = Replace(Replace(Replace(Replace(str, "\", "\\"), """", "\"""), vbCrLf, "\n"), vbCr, "\n")
    End If
End Function
%>