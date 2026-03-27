<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/search.inc"-->

<%
If Not IsAuthenticated() Then
    Response.Status = "401 Unauthorized"
    Response.End
End If

' Lấy parameters
Dim q, tags, authorId, startDate, endDate, pageSize, lastId, sortBy, sortDir
Dim searchResults, startTime, endTime

q = Trim(Request.QueryString("q"))
tags = Trim(Request.QueryString("tags"))
authorId = Request.QueryString("author_id")
startDate = Request.QueryString("from")
endDate = Request.QueryString("to")
pageSize = Request.QueryString("pageSize")
lastId = Request.QueryString("lastId")
sortBy = Request.QueryString("sort_by")
sortDir = Request.QueryString("sort_dir")

' Set defaults
If pageSize = "" Or Not IsNumeric(pageSize) Then pageSize = 1000
pageSize = CInt(pageSize)
If pageSize > 10000 Then pageSize = 10000

If lastId = "" Or Not IsNumeric(lastId) Then lastId = 0
If sortBy = "" Then sortBy = "date"
If sortDir = "" Then sortDir = "DESC"

' Bắt đầu đo thời gian
startTime = Timer()

' Execute search
Set searchResults = SearchArticles(q, tags, authorId, startDate, endDate, pageSize, lastId, sortBy, sortDir)

' Kết thúc đo thời gian
endTime = Timer()

' Kiểm tra lỗi nghiêm trọng
If Not searchResults Is Nothing And searchResults.Exists("error") Then
    Response.ContentType = "text/plain"
    Response.Write "Export failed: " & searchResults("error")
    WriteLog "lab5", "Export failed: " & searchResults("error")
    Response.End
End If

' Set CSV headers
Response.ContentType = "text/csv"
Response.AddHeader "Content-Disposition", "attachment; filename=search_results_" & Replace(Now(), ":", "-") & ".csv"

' Write CSV
Response.Write "SEARCH RESULTS" & vbCrLf
Response.Write "Generated:," & Now() & vbCrLf
Response.Write "Search Criteria:," & IIf(q <> "", q, "All") & vbCrLf
Response.Write "Tags:," & IIf(tags <> "", tags, "All") & vbCrLf
Response.Write "Date Range:," & IIf(startDate <> "", startDate, "All") & "," & IIf(endDate <> "", endDate, "All") & vbCrLf
Response.Write "Total Results:," & searchResults("count") & vbCrLf
Response.Write "Export Time:," & FormatNumber(endTime - startTime, 3) & " seconds" & vbCrLf
Response.Write vbCrLf

' CSV Header
Response.Write "Article ID,Title,Snippet,Tags,Author ID,Published At" & vbCrLf

' Escape CSV helper
Function CsvEscape(val)
    If IsNull(val) Then val = ""
    val = CStr(val)
    If InStr(val, ",") > 0 Or InStr(val, Chr(10)) > 0 Or InStr(val, Chr(13)) > 0 Or InStr(val, """") > 0 Then
        val = """" & Replace(val, """", """""") & """"
    End If
    CsvEscape = val
End Function

' Write data
Dim articles, article, i
Set articles = searchResults.Item("articles")
For i = 0 To searchResults("count") - 1
    Set article = articles(i)
    Response.Write CsvEscape(article("article_id")) & ","
    Response.Write CsvEscape(article("title")) & ","
    Response.Write CsvEscape(Left(article("snippet"), 500)) & ","
    Response.Write CsvEscape(article("tags")) & ","
    Response.Write CsvEscape(article("author_id")) & ","
    Response.Write CsvEscape(article("published_at"))
    Response.Write vbCrLf
Next

' Ghi log
WriteLog "lab5", "Search results exported: " & searchResults("count") & " rows"
%>
