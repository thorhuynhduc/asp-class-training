<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/search.inc"-->

<%
' Kiểm tra đăng nhập
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

' Lấy parameters
Dim q, tags, authorId, startDate, endDate, pageSize, lastId, sortBy, sortDir
Dim searchResults, totalCount, hasMore, errorMsg
Dim startTime, endTime, queryTime
Dim i
Dim canExport, hasLastId
Dim resultCount, resultLastId, articles, article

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
If pageSize = "" Or Not IsNumeric(pageSize) Then pageSize = 20
pageSize = CInt(pageSize)

If sortBy = "" Then sortBy = "date"
If sortDir = "" Then sortDir = "DESC"
Set searchResults = Nothing
Set articles = Nothing
totalCount = 0
hasMore = False
canExport = False
hasLastId = False
resultCount = 0
resultLastId = 0

' Validate dates
If startDate <> "" And Not IsDate(startDate) Then
    errorMsg = "Invalid start date format"
End If

If endDate <> "" And Not IsDate(endDate) Then
    errorMsg = "Invalid end date format"
End If

' Bắt đầu đo thời gian
startTime = Timer()

' Execute search if no error
If errorMsg = "" Then
    On Error Resume Next
    Set searchResults = SearchArticles(q, tags, authorId, startDate, endDate, pageSize, lastId, sortBy, sortDir)
    If IsObject(searchResults) Then
        If searchResults.Exists("error") Then
            errorMsg = searchResults("error")
            WriteLog "lab5", errorMsg
        Else
            totalCount = searchResults("total_count")
            hasMore = searchResults("has_more")
            resultCount = searchResults("count")
            resultLastId = searchResults("last_id")
            Set articles = searchResults.Item("articles")
            canExport = (resultCount > 0)
            WriteLog "lab5", "Search performed: q=" & q & ", results=" & resultCount
        End If
    ElseIf Err.Number <> 0 Then
        errorMsg = "Search error: " & Err.Description
        WriteLog "lab5", errorMsg
    Else
        errorMsg = "Unable to perform search. Database connection error."
    End If
    On Error GoTo 0
End If

If lastId <> "" And IsNumeric(lastId) Then
    hasLastId = (CLng(lastId) > 0)
End If

' Kết thúc đo thời gian
endTime = Timer()
queryTime = endTime - startTime
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><%= SafeOutput(SITE_NAME) %> - Article Search</title>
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
        .search-form {
            background: #f8f9fa;
            padding: 20px;
            border-radius: 8px;
            margin-bottom: 30px;
        }
        .form-row {
            display: flex;
            flex-wrap: wrap;
            gap: 15px;
            margin-bottom: 15px;
        }
        .form-group {
            flex: 1;
            min-width: 150px;
        }
        label {
            display: block;
            margin-bottom: 5px;
            font-weight: 600;
            font-size: 12px;
            color: #666;
        }
        input, select {
            width: 100%;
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
        }
        .btn-reset {
            background: #757575;
        }
        .results-info {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 20px;
            padding-bottom: 10px;
            border-bottom: 1px solid #e0e0e0;
        }
        .article-card {
            background: #f8f9fa;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 15px;
            transition: box-shadow 0.3s;
        }
        .article-card:hover {
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .article-title {
            font-size: 18px;
            font-weight: 600;
            margin-bottom: 10px;
        }
        .article-title a {
            color: #667eea;
            text-decoration: none;
        }
        .article-title a:hover {
            text-decoration: underline;
        }
        .article-meta {
            font-size: 12px;
            color: #999;
            margin-bottom: 10px;
        }
        .article-snippet {
            color: #666;
            margin-bottom: 10px;
            line-height: 1.5;
        }
        .article-tags {
            display: flex;
            flex-wrap: wrap;
            gap: 5px;
        }
        .tag {
            background: #e3f2fd;
            color: #1976d2;
            padding: 2px 8px;
            border-radius: 12px;
            font-size: 11px;
        }
        mark {
            background: #ffeb3b;
            padding: 0 2px;
            border-radius: 2px;
        }
        .pagination {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-top: 20px;
            padding-top: 20px;
            border-top: 1px solid #e0e0e0;
        }
        .error-message {
            background: #ffebee;
            color: #c62828;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
            border-left: 4px solid #f44336;
        }
        .no-results {
            text-align: center;
            padding: 40px;
            color: #999;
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
        .sort-options {
            display: flex;
            gap: 10px;
            align-items: center;
        }
        .sort-link {
            color: #667eea;
            text-decoration: none;
            font-size: 12px;
        }
        .sort-link.active {
            font-weight: bold;
            text-decoration: underline;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🔍 Article Search</h1>
            <p>Tìm kiếm nâng cao với stored procedure và keyset pagination</p>
        </div>
        
        <div class="content">
            <!-- Search Form -->
            <div class="search-form">
                <form method="get" action="search.asp" id="searchForm">
                    <div class="form-row">
                        <div class="form-group" style="flex: 2;">
                            <label>Search Keywords</label>
                            <input type="text" name="q" value="<%= SafeOutput(q) %>" 
                                   placeholder="Enter keywords...">
                        </div>
                        <div class="form-group">
                            <label>Tags</label>
                            <input type="text" name="tags" value="<%= SafeOutput(tags) %>" 
                                   placeholder="e.g., sql,performance">
                        </div>
                        <div class="form-group">
                            <label>Author ID</label>
                            <input type="number" name="author_id" value="<%= SafeOutput(authorId) %>" 
                                   placeholder="Author ID">
                        </div>
                    </div>
                    <div class="form-row">
                        <div class="form-group">
                            <label>From Date</label>
                            <input type="date" name="from" value="<%= startDate %>">
                        </div>
                        <div class="form-group">
                            <label>To Date</label>
                            <input type="date" name="to" value="<%= endDate %>">
                        </div>
                        <div class="form-group">
                            <label>Results per page</label>
                            <select name="pageSize">
                                <% For i = 10 To 100 Step 10 %>
                                    <option value="<%= i %>" <% If pageSize = i Then Response.Write "selected" %>><%= i %></option>
                                <% Next %>
                            </select>
                        </div>
                        <br>
                        <div>
                            <label>&nbsp;</label>
                            <button type="submit" class="btn">🔍 Search</button>
                            <a href="search.asp" class="btn btn-reset">Reset</a>
                            <% If canExport Then %>
                                <a href="export_search_results.asp?<%= Request.QueryString %>" class="btn btn-export">Export CSV</a>
                            <% End If %>
                        </div>
                    </div>
                    <div class="form-row">
                        <div class="sort-options">
                            <span>Sort by:</span>
                            <a href="<%= UpdateSortParam("date") %>" class="sort-link <%= IIf(sortBy = "date", "active", "") %>">
                                Date <%= IIf(sortBy = "date", IIf(sortDir = "DESC", "↓", "↑"), "") %>
                            </a>
                            <a href="<%= UpdateSortParam("title") %>" class="sort-link <%= IIf(sortBy = "title", "active", "") %>">
                                Title <%= IIf(sortBy = "title", IIf(sortDir = "DESC", "↓", "↑"), "") %>
                            </a>
                            <a href="<%= UpdateSortParam("author") %>" class="sort-link <%= IIf(sortBy = "author", "active", "") %>">
                                Author <%= IIf(sortBy = "author", IIf(sortDir = "DESC", "↓", "↑"), "") %>
                            </a>
                        </div>
                    </div>
                </form>
            </div>
            
            <% If errorMsg <> "" Then %>
                <div class="error-message">
                    <strong>❌ Error:</strong> <%= Server.HTMLEncode(errorMsg) %>
                </div>
            <% End If %>
            
            <% If IsObject(articles) Then %>
                <div class="results-info">
                    <div>
                        <strong><%= resultCount %></strong> results found
                        <% If totalCount > 0 Then %>
                            (Total: <%= totalCount %>)
                        <% End If %>
                    </div>
                    <div>Page size: <%= pageSize %></div>
                </div>
                
                <% If resultCount = 0 Then %>
                    <div class="no-results">
                        <p>No articles found matching your criteria.</p>
                        <p>Try adjusting your search terms or filters.</p>
                    </div>
                <% Else %>
                    <% 
                    For i = 0 To resultCount - 1
                        Set article = articles(i)
                    %>
                    <div class="article-card">
                        <div class="article-title">
                            <a href="article_detail.asp?id=<%= article("article_id") %>">
                                <%= HighlightText(article("title"), q) %>
                            </a>
                        </div>
                        <div class="article-meta">
                            Article ID: <%= article("article_id") %> | 
                            Author: <%= article("author_id") %> | 
                            Published: <%= FormatDateTime(article("published_at"), 2) %>
                        </div>
                        <div class="article-snippet">
                            <%= HighlightText(article("snippet"), q) %>...
                        </div>
                        <% If article("tags") <> "" Then %>
                            <div class="article-tags">
                                <% 
                                Dim tagList, tag
                                tagList = Split(article("tags"), ",")
                                For Each tag In tagList
                                %>
                                    <span class="tag"><%= Trim(tag) %></span>
                                <% Next %>
                                </div>
                        <% End If %>
                    </div>
                    <% Next %>
                    
                    <!-- Pagination -->
                    <div class="pagination">
                        <div>
                            <% If hasLastId Then %>
                                <a href="<%= UpdatePageParam(0) %>" class="btn">« First</a>
                            <% End If %>
                        </div>
                        <div>
                            <% If hasMore Then %>
                                <a href="<%= UpdatePageParam(resultLastId) %>" class="btn">Next ›</a>
                            <% End If %>
                        </div>
                    </div>
                <% End If %>
            <% End If %>
            
            <!-- Performance Note -->
            <div class="performance-note">
                ⚡ Query execution time: <strong><%= FormatNumber(queryTime, 3) %> seconds</strong> | 
                Stored procedure: <strong>dbo.sp_SearchArticles</strong> | 
                Pagination: <strong>Keyset</strong>
            </div>
            
            <div style="margin-top: 20px;">
                <a href="upload_articles.asp" class="btn">📤 Bulk Import Articles</a>
                <a href="profile.asp" class="btn">👤 Back to Profile</a>
            </div>
        </div>
    </div>
</body>
</html>

<%
' Helper function to update sort parameters
Function UpdateSortParam(newSortBy)
    Dim params, key, value
    
    If newSortBy = sortBy Then
        sortDir = IIf(sortDir = "DESC", "ASC", "DESC")
    Else
        sortBy = newSortBy
        sortDir = "DESC"
    End If
    
    params = "?"
    For Each key In Request.QueryString
        If key <> "sort_by" And key <> "sort_dir" And key <> "lastId" Then
            value = Request.QueryString(key)
            If value <> "" Then
                params = params & key & "=" & Server.URLEncode(value) & "&"
            End If
        End If
    Next
    
    params = params & "sort_by=" & sortBy & "&sort_dir=" & sortDir
    UpdateSortParam = params
End Function

Function UpdatePageParam(newLastId)
    Dim params, key, value
    
    params = "?"
    For Each key In Request.QueryString
        If key <> "lastId" Then
            value = Request.QueryString(key)
            If value <> "" Then
                params = params & key & "=" & Server.URLEncode(value) & "&"
            End If
        End If
    Next
    
    params = params & "lastId=" & newLastId
    UpdatePageParam = params
End Function

Function IIf(condition, truePart, falsePart)
    If condition Then IIf = truePart Else IIf = falsePart
End Function
%>
