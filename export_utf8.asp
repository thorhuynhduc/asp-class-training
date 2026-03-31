<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/access_db.inc"-->

<%
If Not IsAuthenticated() Then
    Response.Status = "401 Unauthorized"
    Response.End
End If

Dim products, i, exportedCount
Dim csvLine, createdAtText

exportedCount = 0
Set products = AccessGetProducts(10000, 0)

Response.Clear
Response.Buffer = True
Response.CodePage = 65001
Response.CharSet = "UTF-8"
Response.ContentType = "text/csv"
Response.AddHeader "Content-Disposition", "attachment; filename=products_export.csv"

' UTF-8 BOM
Response.Write ChrW(&HFEFF)

' Header
Response.Write "product_id,name,category,price,created_at" & vbCrLf

' Data
If Not products Is Nothing Then
    For i = 0 To products.Count - 1
        Dim p: Set p = products(i)

        If IsDate(p("created_at")) Then
            createdAtText = Month(CDate(p("created_at"))) & "/" & Day(CDate(p("created_at"))) & "/" & Year(CDate(p("created_at")))
        Else
            createdAtText = CStr(p("created_at") & "")
        End If

        csvLine = p("product_id") & "," & _
                  QuoteCSVValue(p("name")) & "," & _
                  QuoteCSVValue(p("category")) & "," & _
                  p("price") & "," & _
                  QuoteCSVValue(createdAtText)
        Response.Write csvLine & vbCrLf
        exportedCount = exportedCount + 1
    Next
End If

' Call LogOperation("lab6", "products_export", exportedCount, 0, 0)

Response.End

Function QuoteCSVValue(value)
    Dim textValue

    If IsNull(value) Or IsEmpty(value) Then
        textValue = ""
    Else
        textValue = CStr(value)
    End If

    QuoteCSVValue = """" & Replace(textValue, """", """""") & """"
End Function
%>
