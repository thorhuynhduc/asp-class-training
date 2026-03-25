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
Dim csvFile, content, lines

' Cấu hình
batchSize = 1000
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
        
        WriteLog "lab3", "Orders file saved, size: " & fso.GetFile(ordersPath).Size
    End If
    
    ' Lấy file items
    If uploader.UploadedFiles.Exists("itemsFile") Then
        Set fileItem = uploader.UploadedFiles.Item("itemsFile")
        itemsFile = fileItem.FileName
        itemsPath = CleanFilePath(uploadFolder, "items_import", safeTimestamp, GenerateSessionToken()) & ".csv"
        fileItem.SaveAs itemsPath
        hasItems = True
        ' Count items for reporting
        Set csvFile = fso.OpenTextFile(itemsPath, 1, False)
        content = csvFile.ReadAll
        csvFile.Close
        lines = Split(content, vbCrLf)
        itemsProcessed = UBound(lines) - LBound(lines)
        If itemsProcessed > 0 Then itemsProcessed = itemsProcessed - 1 ' Exclude header
    End If
    
    ' Get connection and start transaction
    Set conn = GetConnection()
    If Not conn Is Nothing Then
        ' On Error Resume Next
        ' conn.BeginTrans
        
        ' Import orders
        If hasOrders And fso.FileExists(ordersPath) Then
            WriteLog "lab3", "Starting import orders, hasOrders: " & hasOrders & ", path: " & ordersPath
            Call ImportOrders(ordersPath, conn)
            fso.DeleteFile ordersPath
        Else
            WriteLog "lab3", "Not importing orders, hasOrders: " & hasOrders & ", path exists: " & fso.FileExists(ordersPath)
        End If
        
        ' Import order items if any orders were imported successfully
        If hasItems And fso.FileExists(itemsPath) And ordersSuccess > 0 Then
            Call ImportOrderItems(itemsPath, conn)
            fso.DeleteFile itemsPath
        ElseIf hasItems Then
            ' Skip importing items if no orders were imported successfully
            itemsFail = itemsProcessed
            WriteLog "lab3", "Skipped importing order items because no orders were imported successfully. Orders: " & ordersSuccess & "/" & ordersProcessed & " success, " & ordersFail & " failed."
        End If
        
        ' Commit or rollback
        ' If Err.Number = 0 And ordersFail = 0 And (Not hasItems Or itemsFail = 0) Then
        '     conn.CommitTrans
        ' Else
        '     conn.RollbackTrans
        '     WriteLog "lab3", "Transaction rolled back due to errors."
        ' End If
        
        conn.Close
        Set conn = Nothing
        ' On Error GoTo 0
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
Sub ImportOrders(filePath, conn)
    WriteLog "lab3", "In ImportOrders start"
    Dim stream, content, lines, headers, lineData
    Dim sqlInsert, cmdInsert, batchValues, batchCount
    
    ' Read file as UTF-8 with BOM handling
    Set stream = Server.CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    content = stream.ReadText
    stream.Close
    Set stream = Nothing
    
    WriteLog "lab3", "Content read for orders, length: " & Len(content)
    
    lines = Split(content, vbCrLf)
    lineCount = UBound(lines) - LBound(lines) + 1
    
    If lineCount <= 1 Then
        ordersFail = ordersFail + 1
        Exit Sub
    End If
    
    ' Kiểm tra header
    Dim headerLine
    headerLine = lines(0)
    WriteLog "lab3", "Raw header: '" & headerLine & "'"
    headerLine = Replace(headerLine, ChrW(&HFEFF), "") ' Remove BOM
    WriteLog "lab3", "Header after BOM removal: '" & headerLine & "'"
    headers = Split(LCase(headerLine), ",")
    WriteLog "lab3", "Header check for orders, headers: " & Join(headers, ",")
    If UBound(headers) < 5 Or headers(0) <> "order_id" Or headers(1) <> "user_id" Then
        ordersFail = ordersFail + (lineCount - 1)
        WriteLog "lab3", "Header invalid for orders"
        Exit Sub
    End If
    WriteLog "lab3", "Header ok for orders"
    
    ' Connection passed from caller
    
    ' Tạo command
    Set cmdInsert = Server.CreateObject("ADODB.Command")
    cmdInsert.ActiveConnection = conn
    cmdInsert.CommandType = 1
    
    ' Batch insert
    batchValues = ""
    batchCount = 0
    ordersProcessed = 0
    
    For i = 1 To UBound(lines)
        If Trim(lines(i)) <> "" Then
            ordersProcessed = ordersProcessed + 1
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
                        Call ExecuteBatchInsert(batchValues, batchCount)
                        batchValues = ""
                        batchCount = 0
                    End If
                Else
                    ordersFail = ordersFail + 1
                End If
            Else
                ordersFail = ordersFail + 1
            End If
        End If
    Next
    
    WriteLog "lab3", "After for orders, ordersSuccess: " & ordersSuccess & ", ordersFail: " & ordersFail
    
    ' Execute batch cuối
    If batchValues <> "" Then
        Call ExecuteBatchInsert(batchValues, batchCount)
    End If
    
    Set cmdInsert = Nothing
End Sub

' Execute batch insert
Sub ExecuteBatchInsert(values, batchCount)
    Dim sql
    On Error Resume Next
    
    sql = "SET IDENTITY_INSERT test.dbo.orders ON; " & _
          "INSERT INTO test.dbo.orders (order_id, user_id, total_amount, status, created_at, updated_at) VALUES " & values & "; " & _
          "SET IDENTITY_INSERT test.dbo.orders OFF;"
    
    WriteLog "lab3", "Executing orders batch insert, sql length: " & Len(sql) & ", batchCount: " & batchCount
    
    conn.Execute sql
    
    If Err.Number = 0 Then
        ordersSuccess = ordersSuccess + batchCount
        WriteLog "lab3", "Orders batch success, added: " & batchCount
    Else
        ordersFail = ordersFail + batchCount
        WriteLog "lab3", "Batch insert error: " & Err.Description
    End If
    
    On Error GoTo 0
End Sub

' Hàm import order items
Sub ImportOrderItems(filePath, conn)
    Dim stream, content, lines, headers, lineData
    Dim batchValues, batchCount
    
    ' Read file as UTF-8 with BOM handling
    Set stream = Server.CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    content = stream.ReadText
    stream.Close
    Set stream = Nothing
    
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
    
    ' Collect unique IDs from CSV for pre-check
    Dim requiredOrders, requiredProducts, key
    Set requiredOrders = Server.CreateObject("Scripting.Dictionary")
    Set requiredProducts = Server.CreateObject("Scripting.Dictionary")
    For i = 1 To UBound(lines)
        lineData = Split(lines(i), ",")
        If UBound(lineData) >= 2 Then
            key = Trim(lineData(1))
            If IsNumeric(key) Then requiredOrders(key) = True
            key = Trim(lineData(2))
            If IsNumeric(key) Then requiredProducts(key) = True
        End If
    Next
    
    ' Fetch existing orders in batch (IN clauses chunked to <=1000)
    Dim existingOrders, existingProducts, ids, chunkSql, rs
    Set existingOrders = Server.CreateObject("Scripting.Dictionary")
    Set existingProducts = Server.CreateObject("Scripting.Dictionary")
    If requiredOrders.Count > 0 Then
        ids = requiredOrders.Keys
        For i = 0 To UBound(ids) Step 1000
            Dim endIdx, inIds
            endIdx = i + 999
            If endIdx > UBound(ids) Then endIdx = UBound(ids)
            inIds = JoinArray(ids, i, endIdx)
            chunkSql = "SELECT order_id FROM test.dbo.orders WHERE order_id IN (" & inIds & ")"
            Set rs = conn.Execute(chunkSql)
            While Not rs.EOF
                existingOrders(CStr(rs("order_id"))) = True
                rs.MoveNext
            Wend
            rs.Close
            Set rs = Nothing
        Next
    End If
    If requiredProducts.Count > 0 Then
        ids = requiredProducts.Keys
        For i = 0 To UBound(ids) Step 1000
            Dim endIdx2, inIds2
            endIdx2 = i + 999
            If endIdx2 > UBound(ids) Then endIdx2 = UBound(ids)
            inIds2 = JoinArray(ids, i, endIdx2)
            chunkSql = "SELECT product_id FROM test.dbo.products WHERE product_id IN (" & inIds2 & ")"
            Set rs = conn.Execute(chunkSql)
            While Not rs.EOF
                existingProducts(CStr(rs("product_id"))) = True
                rs.MoveNext
            Wend
            rs.Close
            Set rs = Nothing
        Next
    End If
    
    ' Batch insert
    batchValues = ""
    batchCount = 0
    itemsProcessed = 0
    
    For i = 1 To UBound(lines)
        If Trim(lines(i)) <> "" Then
            itemsProcessed = itemsProcessed + 1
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
                    ' Check if order and product exist using preloaded dictionaries
                    If existingOrders.Exists(orderId) And existingProducts.Exists(productId) Then
                        batchValues = batchValues & IIf(batchValues <> "", ",", "")
                        batchValues = batchValues & sprintf("(%s, %s, %s, %s, %s, '%s')", _
                            Array(itemId, orderId, productId, qty, price, createdAt))
                        batchCount = batchCount + 1

                        If batchCount >= batchSize Then
                            Call ExecuteItemsBatchInsert(batchValues, batchCount)
                            batchValues = ""
                            batchCount = 0
                        End If
                    Else
                        itemsFail = itemsFail + 1
                    End If
                Else
                    itemsFail = itemsFail + 1
                End If
            Else
                itemsFail = itemsFail + 1
            End If
        End If
    Next
    
    If batchValues <> "" Then
        Call ExecuteItemsBatchInsert(batchValues, batchCount)
    End If
End Sub

Sub ExecuteItemsBatchInsert(values, batchCount)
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

        WriteLog "lab3", "Batch insert items error: " & Err.Description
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

Function JoinArray(values, startIdx, endIdx)
    Dim result, j
    result = ""
    For j = startIdx To endIdx
        If result <> "" Then result = result & ","
        result = result & values(j)
    Next
    JoinArray = result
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
            <strong>Import Completed!</strong><br>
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