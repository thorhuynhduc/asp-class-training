<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/access_db.inc"-->

<%
If Not IsAuthenticated() Then
    Response.Status = "401 Unauthorized"
    Response.End
End If

' Set UTF-8 headers with BOM
Response.ContentType = "text/csv"
Response.CharSet = "UTF-8"
Response.AddHeader "Content-Disposition", "attachment; filename=products_export_" & Replace(Now(), ":", "-") & ".csv"

' Write UTF-8 BOM (Byte Order Mark) - EF BB BF
Response.BinaryWrite(ChrB(&HEF) & ChrB(&HBB) & ChrB(&HBF))

' Get all products from Access
Dim products, i
Set products = AccessGetProducts(10000, 0) ' Get up to 10,000 products

' Write CSV header
Response.Write "product_id,name,category,price,created_at" & vbCrLf

' Write data
If Not products Is Nothing Then
    For i = 0 To products.Count - 1
        Dim p: Set p = products(i)
        
        Response.Write p("product_id") & ","
        Response.Write """" & Replace(p("name"), """", """""") & ""","
        Response.Write """" & Replace(p("category"), """", """""") & ""","
        Response.Write p("price") & ","
        Response.Write """" & p("created_at") & """"
        Response.Write vbCrLf
    Next
End If

' Log export
Call LogOperation("lab6", "products_export", products.Count, 0, 0)
%>