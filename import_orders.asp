<!--#include file="includes/common.inc"-->
<!--#include file="includes/db.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/FreeASPUpload.asp"-->

<%
If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

Dim fso, uploadFolder, uploader, fileItem, safeTimestamp
Dim ordersFile, itemsFile, ordersPath, itemsPath
Dim ordersProcessed, ordersSuccess, ordersFail
Dim itemsProcessed, itemsSuccess, itemsFail
Dim startTime, endTime, processTime
Dim batchSize, batchData, conn, cmd, sql
Dim i, lineCount, hasOrders, hasItems

' Cấu hình
batchSize = 5000
ordersProcessed = 0
ordersSuccess = 0
ordersFail = 0
itemsProcessed = 0
itemsSuccess = 0
itemsFail = 0
hasOrders = False
hasItems = False

' Tạo thư mục uploads
uploadFolder = Server.MapPath("uploads/")
Set fso = Server.CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists(uploadFolder) Then
    fso.CreateFolder(uploadFolder)
End If

' Bắt đầu đo thời gian
startTime = Timer()

' Xử lý upload
If Request.TotalBytes > 0 Then
    Set uploader = New FreeASPUpload
    uploader.Upload()
    safeTimestamp = GetSafeTimestamp()
    
    ' Lấy file orders
    If uploader.UploadedFiles.Exists("ordersFile") Then
        Set fileItem = uploader.UploadedFiles.Item("ordersFile")
        ordersFile = fileItem.FileName
        ordersPath = CleanFilePath(uploadFolder, "orders_import", safeTimestamp, GenerateSessionToken()) & ".csv"
        SafeOutput(ordersPath)
        fileItem.SaveAs ordersPath
        hasOrders = True
    End If
    
    ' Lấy file items
    If uploader.UploadedFiles.Exists("itemsFile") Then
        Set fileItem = uploader.UploadedFiles.Item("itemsFile")
        itemsFile = fileItem.FileName
        itemsPath = CleanFilePath(uploadFolder, "items_import", safeTimestamp, GenerateSessionToken()) & ".csv"
        fileItem.SaveAs itemsPath
        hasItems = True
    End If
    
    ' Import orders
    If hasOrders And fso.FileExists(ordersPath) Then
        Call ImportOrders(ordersPath)
        fso.DeleteFile ordersPath
    End If
    
    ' Import order items
    If hasItems And fso.FileExists(itemsPath) Then
        Call ImportOrderItems(itemsPath)
        fso.DeleteFile itemsPath
    End If
    
    Set uploader = Nothing
End If

' Kết thúc đo thời gian
endTime = Timer()
processTime = endTime - startTime

' Ghi log
' WriteLog "lab3", sprintf("Import completed: Orders(%d/%d) Items(%d/%d) Time: %.2fs", _
    'Array(ordersSuccess, ordersProcessed, itemsSuccess, itemsProcessed, processTime))

' Hàm import orders
Sub ImportOrders(filePath)
    Dim csvFile, content, lines, headers, lineData
    Dim sqlInsert, cmdInsert, batchValues, batchCount
    
    Set csvFile = fso.OpenTextFile(filePath, 1, False)
    content = csvFile.ReadAll
    csvFile.Close
    
    lines = Split(content, vbCrLf)
    lineCount = UBound(lines) - LBound(lines) + 1
    
    If lineCount <= 1 Then
        ordersFail = ordersFail + 1
        Exit Sub
    End If
    
    ' Kiểm tra header
    headers = Split(LCase(lines(0)), ",")
    If UBound(headers) < 5 Or headers(0) <> "order_id" Or headers(1) <> "user_id" Then
        ordersFail = ordersFail + (lineCount - 1)
        Exit Sub
    End If
    
    ' Kết nối database
    Set conn = GetConnection()
    If conn Is Nothing Then
        ordersFail = ordersFail + (lineCount - 1)
        Exit Sub
    End If
    
    ' Tạo command
    Set cmdInsert = Server.CreateObject("ADODB.Command")
    cmdInsert.ActiveConnection = conn
    cmdInsert.CommandType = 1
    
    ' Batch insert
    batchValues = ""
    batchCount = 0
    ordersProcessed = lineCount - 1
    
    For i = 1 To UBound(lines)
        lineData = Split(lines(i), ",")
        If UBound(lineData) >= 5 Then
            Dim orderId, userId, totalAmount, status, createdAt, updatedAt
            
            orderId = Trim(lineData(0))
            userId = Trim(lineData(1))
            totalAmount = Trim(lineData(2))
            status = Trim(lineData(3))
            createdAt = Trim(lineData(4))
            updatedAt = Trim(lineData(5))
            
            If IsNumeric(orderId) And IsNumeric(userId) And IsNumeric(totalAmount) And IsNumeric(status) Then
                ' Thêm vào batch
                If batchValues <> "" Then batchValues = batchValues & ","
                batchValues = batchValues & sprintf("(%s, %s, %s, %s, '%s', '%s')", _
                    Array(orderId, userId, totalAmount, status, createdAt, updatedAt))
                batchCount = batchCount + 1
                
                ' Execute batch
                If batchCount >= batchSize Then
                    Call ExecuteBatchInsert(batchValues)
                    batchValues = ""
                    batchCount = 0
                End If
            Else
                ordersFail = ordersFail + 1
            End If
        Else
            ordersFail = ordersFail + 1
        End If
    Next
    
    ' Execute batch cuối
    If batchValues <> "" Then
        Call ExecuteBatchInsert(batchValues)
    End If
    
    If IsObject(conn) Then
        conn.Close
        Set conn = Nothing
    End If
    
    Set cmdInsert = Nothing
End Sub

' Execute batch insert
Sub ExecuteBatchInsert(values)
    Dim sql
    On Error Resume Next
    
    sql = "SET IDENTITY_INSERT test.dbo.orders ON; " & _
          "INSERT INTO test.dbo.orders (order_id, user_id, total_amount, status, created_at, updated_at) VALUES " & values & "; " & _
          "SET IDENTITY_INSERT test.dbo.orders OFF;"
    
    conn.Execute sql
    
    If Err.Number = 0 Then
        ordersSuccess = ordersSuccess + batchCount
    Else
        ordersFail = ordersFail + batchCount
        'WriteLog "lab3", "Batch insert error: " & Err.Description
    End If
    
    On Error GoTo 0
End Sub

' Hàm import order items
Sub ImportOrderItems(filePath)
    Dim csvFile, content, lines, headers, lineData
    Dim batchValues, batchCount
    
    Set csvFile = fso.OpenTextFile(filePath, 1, False)
    content = csvFile.ReadAll
    csvFile.Close
    
    lines = Split(content, vbCrLf)
    lineCount = UBound(lines) - LBound(lines) + 1
    
    If lineCount <= 1 Then
        itemsFail = itemsFail + 1
        Exit Sub
    End If
    
    ' Kiểm tra header
    headers = Split(LCase(lines(0)), ",")
    If UBound(headers) < 5 Or headers(1) <> "order_id" Then
        itemsFail = itemsFail + (lineCount - 1)
        Exit Sub
    End If

    ' Kết nối database
    Set conn = GetConnection()
    If conn Is Nothing Then
        itemsFail = itemsFail + (lineCount - 1)
        Exit Sub
    End If
    
    ' Batch insert
    batchValues = ""
    batchCount = 0
    itemsProcessed = lineCount - 1
    
    For i = 1 To UBound(lines)
        lineData = Split(lines(i), ",")
        If UBound(lineData) >= 5 Then
            Dim itemId, orderId, productId, qty, price, createdAt
            
            itemId = Trim(lineData(0))
            orderId = Trim(lineData(1))
            productId = Trim(lineData(2))
            qty = Trim(lineData(3))
            price = Trim(lineData(4))
            createdAt = Trim(lineData(5))
            
            If IsNumeric(itemId) And IsNumeric(orderId) And IsNumeric(productId) And IsNumeric(qty) And IsNumeric(price) Then
                batchValues = batchValues & IIf(batchValues <> "", ",", "")
                batchValues = batchValues & sprintf("(%s, %s, %s, %s, %s, '%s')", _
                    Array(itemId, orderId, productId, qty, price, createdAt))
                batchCount = batchCount + 1
                
                If batchCount >= batchSize Then
                    Call ExecuteItemsBatchInsert(batchValues)
                    batchValues = ""
                    batchCount = 0
                End If
            Else
                itemsFail = itemsFail + 1
            End If
        Else
            itemsFail = itemsFail + 1
        End If
    Next
    
    If batchValues <> "" Then
        Call ExecuteItemsBatchInsert(batchValues)
    End If
    
    If IsObject(conn) Then
        conn.Close
        Set conn = Nothing
    End If
End Sub

Sub ExecuteItemsBatchInsert(values)
    Dim sqlInsertItem

    On Error Resume Next
    Response.Buffer = True
    Response.Expires = 0

    sqlInsertItem = "SET IDENTITY_INSERT test.dbo.order_items ON; " & _
          "INSERT INTO test.dbo.order_items (item_id, order_id, product_id, qty, price, created_at) VALUES " & values & "; " & _
          "SET IDENTITY_INSERT test.dbo.order_items OFF;"
    
    conn.Execute sqlInsertItem
    
    If Err.Number = 0 Then
        itemsSuccess = itemsSuccess + batchCount
    Else
        itemsFail = itemsFail + batchCount

        dd Err.Description, Err.Number
    End If
    
    On Error GoTo 0
End Sub

' Helper function
Function sprintf(format, args)
    Dim i
    For i = 0 To UBound(args)
        format = Replace(format, "%s", args(i), 1, 1)
    Next
    sprintf = format
End Function

%>

<!DOCTYPE html>
<html>
<head>
    <title>Import Results</title>
    <style>
        body { font-family: Arial; padding: 20px; }
        .success { background: #e8f5e9; border-left: 4px solid #4caf50; padding: 15px; margin: 10px 0; }
        .error { background: #ffebee; border-left: 4px solid #f44336; padding: 15px; margin: 10px 0; }
        .stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 15px; margin: 20px 0; }
        .stat { background: #f5f5f5; padding: 15px; text-align: center; border-radius: 8px; }
        .stat-value { font-size: 28px; font-weight: bold; }
        .btn { display: inline-block; padding: 10px 20px; background: #667eea; color: white; text-decoration: none; border-radius: 5px; }
    </style>
</head>
<body>
    <div class="container">
        <h1>Import Results</h1>
        
        <div class="stats">
            <div class="stat">
                <div class="stat-value"><%= ordersProcessed %></div>
                <div>Orders Processed</div>
            </div>
            <div class="stat">
                <div class="stat-value" style="color: #4caf50;"><%= ordersSuccess %></div>
                <div>Orders Success</div>
            </div>
            <div class="stat">
                <div class="stat-value" style="color: #f44336;"><%= ordersFail %></div>
                <div>Orders Failed</div>
            </div>
            <div class="stat">
                <div class="stat-value"><%= itemsProcessed %></div>
                <div>Items Processed</div>
            </div>
        </div>
        
        <div class="stats">
            <div class="stat">
                <div class="stat-value" style="color: #4caf50;"><%= itemsSuccess %></div>
                <div>Items Success</div>
            </div>
            <div class="stat">
                <div class="stat-value" style="color: #f44336;"><%= itemsFail %></div>
                <div>Items Failed</div>
            </div>
            <div class="stat">
                <div class="stat-value"><%= FormatNumber(processTime, 2) %>s</div>
                <div>Processing Time</div>
            </div>
            <div class="stat">
                <div class="stat-value"><%= FormatNumber((ordersSuccess + itemsSuccess) / processTime, 0) %></div>
                <div>Rows/sec</div>
            </div>
        </div>
        
        <div class="success">
            <strong>✅ Import Completed!</strong><br>
            Orders: <%= ordersSuccess %> successful, <%= ordersFail %> failed<br>
            Items: <%= itemsSuccess %> successful, <%= itemsFail %> failed<br>
            Total time: <%= FormatNumber(processTime, 2) %> seconds<br>
            Throughput: <%= FormatNumber((ordersSuccess + itemsSuccess) / processTime, 0) %> rows/second
        </div>
        
        <a href="orders_list.asp" class="btn">Back to Orders List</a>
    </div>
</body>
</html>

<%
Set fso = Nothing
%>