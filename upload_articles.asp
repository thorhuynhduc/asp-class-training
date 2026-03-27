<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/security.inc"-->
<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If
%>
<!DOCTYPE html>
<html>
<head>
    <title>Upload Articles</title>
    <style>
        body { font-family: 'Segoe UI', Arial, sans-serif; background: #f5f5f5; padding: 20px; }
        .container { max-width: 900px; margin: 0 auto; }
        .header { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 20px 30px; border-radius: 10px 10px 0 0; }
        .content { background: white; padding: 30px; border-radius: 0 0 10px 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
        .csv-sample { background: #1e1e1e; color: #d4d4d4; padding: 15px; border-radius: 5px; font-family: monospace; overflow-x: auto; }
        .info-box { background: #e3f2fd; border-left: 4px solid #2196F3; padding: 15px; margin: 20px 0; border-radius: 4px; }
        .btn { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 10px 20px; border: none; border-radius: 5px; cursor: pointer; }
        input[type="file"] { margin: 10px 0; padding: 10px; border: 2px dashed #ddd; width: 100%; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>Bulk Import Articles</h1>
            <p>Streaming import articles from CSV file</p>
        </div>
        <div class="content">
            <div class="info-box">
                <strong>CSV Format Requirements:</strong>
                <p>File must have the following header row:</p>
                <div class="csv-sample">
article_id,title,body,tags,author_id,published_at<br>
1,Getting Started with SQL,This is a long article body...,sql,performance,101,2024-01-15 10:30:00<br>
2,ASP Classic Tips,Article body content...,asp,classic,102,2024-01-16 14:20:00
                </div>
                <p><small>Note: article_id is optional (will be auto-generated if omitted). For updates, include article_id.</small></p>
            </div>
            
            <div class="info-box">
                <strong>Performance Notes:</strong>
                <ul>
                    <li>Streaming processing - no full file load</li>
                    <li>Batch insert: 1000 rows per batch</li>
                    <li>Supports up to millions of rows</li>
                    <li>Memory usage: ~50-100MB</li>
                </ul>
            </div>
            
            <form action="import_articles.asp" method="post" enctype="multipart/form-data">
                <input type="file" name="csvFile" accept=".csv" required>
                <input type="hidden" name="csrf_token" value="<%= GenerateCSRFToken() %>">
                <button type="submit" class="btn">Start Import</button>
            </form>
            <a href="search.asp">Back to Search</a>
        </div>
    </div>
</body>
</html>