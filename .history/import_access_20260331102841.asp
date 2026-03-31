<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/error_handler.inc"-->
<!--#include file="includes/access_db.inc"-->

<%
'===================================================
' Import Access - Xử lý import CSV vào Access
'===================================================

If Not IsAuthenticated() Then
    Response.Redirect "login.asp?error=notloggedin"
End If

' Kiểm tra CSRF token
If Request.Form("csrf_token") <> Session("csrf_token") Then
    Response.Redirect "upload_access.asp?error=" & Server.URLEncode("Invalid CSRF token")
End If

Dim fso, uploadFolder, conn, startTime, endTime
Dim productsFile, ordersFile, productsPath, ordersPath
Dim processed, success, failed, fileName
Dim hasProducts, hasOrders

' Khởi tạo
processed = 0
success = 0
failed = 0
hasProducts = False
hasOrders = False
startTime = Timer()

' Tạo thư mục uploads
uploadFolder = Server.MapPath("uploads/")
Set fso = Server.CreateObject("Scripting.FileSystemObject")

If Not fso.FolderExists(uploadFolder) Then
    fso.CreateFolder(uploadFolder)
End If

' Xử lý upload files
If Request.TotalBytes > 0 Then
    ' Lấy file products
    If Request.Files.Count > 0 Then
        ' Simple upload handling (in production, use FreeASPUpload)
        ' For demo, assume files are uploaded via standard form
        
        ' Check if products file uploaded
        If Request.Form("productsFile") <> "" Then
            hasProducts = True
            fileName = "products_" & Replace(Now(), ":", "-") & "_" & GenerateSessionToken() & ".csv"
            productsPath = uploadFolder & "\" & fileName
            ' Save file logic here
        End If
        
        ' Check if orders file uploaded
        If Request.Form("ordersFile") <> "" Then
            hasOrders = True
            fileName = "orders_" & Replace(Now(), ":", "-") & "_" & GenerateSessionToken() & ".csv"
            ordersPath = uploadFolder & "\" & fileName
            ' Save file logic here
        End If
    End If
End If

' Kết nối Access
Set conn = GetAccessConnection()

If conn Is Nothing Then
    Response.Redirect "upload_access.asp?error=" & Server.URLEncode("Cannot connect to Access database")
End If

' Import products if available
If hasProducts And fso.FileExists(productsPath) Then
    Call ImportProductsToAccess(productsPath)
    fso.DeleteFile productsPath
End If

' Import orders if available
If hasOrders And fso.FileExists(ordersPath) Then
    Call ImportOrdersToAccess(ordersPath)
    fso.DeleteFile ordersPath
End If

conn.Close
Set conn = Nothing
Set fso = Nothing

endTime = Timer()

' Ghi log
Call LogOperation("lab6", "upload_access", processed, success, CInt(endTime - startTime))

' Redirect back with results
Response.Redirect "upload_access.asp?success=" & success & "&failed=" & failed & "&processed=" & processed & "&time=" & FormatNumber(endTime - startTime, 2) & "s"

'===================================================
' Import Products to Access
'===================================================
Sub ImportProductsToAccess(filePath)
    Dim csvFile, line, lineNum, headers, data
    Dim productId, name, category, price, createdAt
    Dim batchSQL, batchCount
    
    batchSQL = ""
    batchCount = 0
    
    Set csvFile = fso.OpenTextFile(filePath, 1, False, -1) ' -1 = Unicode (UTF-8)
    
    lineNum = 0
    Do While Not csvFile.AtEndOfStream
        line = Trim(csvFile.ReadLine)
        If line <> "" Then
            lineNum = lineNum + 1
            
            If lineNum = 1 Then
                ' Skip header
                headers = Split(line, ",")
            Else
                ' Parse data
                data = Split(line, ",")
                If UBound(data) >= 3 Then
                    productId = Trim(data(0))
                    name = Trim(data(1))
                    category = Trim(data(2))
                    price = Trim(data(3))
                    createdAt = Trim(data(4))
                    
                    If name <> "" And IsNumeric(price) Then
                        ' Insert into Access
                        Dim sql
                        If productId <> "" And IsNumeric(productId) Then
                            sql = "INSERT INTO products (product_id, name, category, price, created_at) VALUES (" & _
                                  productId & ", '" & Replace(name, "'", "''") & "', '" & _
                                  Replace(category, "'", "''") & "', " & price & ", '" & createdAt & "')"
                        Else
                            sql = "INSERT INTO products (name, category, price, created_at) VALUES ('" & _
                                  Replace(name, "'", "''") & "', '" & _
                                  Replace(category, "'", "''") & "', " & price & ", '" & createdAt & "')"
                        End If
                        
                        On Error Resume Next
                        conn.Execute sql
                        If Err.Number = 0 Then
                            success = success + 1
                        Else
                            failed = failed + 1
                            Call HandleError(Err.Number, Err.Description, "import_access.asp", 120)
                        End If
                        On Error GoTo 0
                        
                        processed = processed + 1
                    Else
                        failed = failed + 1
                    End If
                Else
                    failed = failed + 1
                End If
            End If
        End If
    Loop
    
    csvFile.Close
End Sub

'===================================================
' Import Orders to Access
'===================================================
Sub ImportOrdersToAccess(filePath)
    Dim csvFile, line, lineNum, headers, data
    Dim orderId, productId, qty, totalPrice, createdAt
    Dim batchSQL, batchCount
    
    batchSQL = ""
    batchCount = 0
    
    Set csvFile = fso.OpenTextFile(filePath, 1, False, -1) ' -1 = Unicode (UTF-8)
    
    lineNum = 0
    Do While Not csvFile.AtEndOfStream
        line = Trim(csvFile.ReadLine)
        If line <> "" Then
            lineNum = lineNum + 1
            
            If lineNum = 1 Then
                ' Skip header
                headers = Split(line, ",")
            Else
                ' Parse data
                data = Split(line, ",")
                If UBound(data) >= 3 Then
                    orderId = Trim(data(0))
                    productId = Trim(data(1))
                    qty = Trim(data(2))
                    totalPrice = Trim(data(3))
                    createdAt = Trim(data(4))
                    
                    If IsNumeric(productId) And IsNumeric(qty) Then
                        ' Insert into Access
                        Dim sql
                        If orderId <> "" And IsNumeric(orderId) Then
                            sql = "INSERT INTO orders (order_id, product_id, qty, total_price, created_at) VALUES (" & _
                                  orderId & ", " & productId & ", " & qty & ", " & totalPrice & ", '" & createdAt & "')"
                        Else
                            sql = "INSERT INTO orders (product_id, qty, total_price, created_at) VALUES (" & _
                                  productId & ", " & qty & ", " & totalPrice & ", '" & createdAt & "')"
                        End If
                        
                        On Error Resume Next
                        conn.Execute sql
                        If Err.Number = 0 Then
                            success = success + 1
                        Else
                            failed = failed + 1
                            Call HandleError(Err.Number, Err.Description, "import_access.asp", 170)
                        End If
                        On Error GoTo 0
                        
                        processed = processed + 1
                    Else
                        failed = failed + 1
                    End If
                Else
                    failed = failed + 1
                End If
            End If
        End If
    Loop
    
    csvFile.Close
End Sub

Function GenerateSessionToken()
    Dim guid
    Set guid = Server.CreateObject("Scriptlet.TypeLib")
    GenerateSessionToken = Replace(guid.Guid, "-", "")
    Set guid = Nothing
End Function
%>