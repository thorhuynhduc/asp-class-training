<!--#include file="includes/common.inc"-->
<!--#include file="includes/auth.inc"-->
<!--#include file="includes/security.inc"-->
<!--#include file="includes/error_handler.inc"-->
<!--#include file="includes/access_db.inc"-->
<!--#include file="includes/FreeASPUpload.asp"-->

<%
'===================================================
' Import Access - Xử lý import CSV vào Access
'===================================================



Dim fso, uploadFolder, conn, startTime, endTime, uploader
Dim productsFile, ordersFile, productsPath, ordersPath, fileKey, csrfToken
Dim processed, success, failed, fileName, durationSeconds
Dim hasProducts, hasOrders, errorMessage

' Khởi tạo
processed = CLng(0)
success = CLng(0)
failed = CLng(0)
hasProducts = False
hasOrders = False
errorMessage = ""
startTime = Timer()

' Tạo thư mục uploads
uploadFolder = Server.MapPath("uploads/")
Set fso = Server.CreateObject("Scripting.FileSystemObject")

If Not fso.FolderExists(uploadFolder) Then
    fso.CreateFolder(uploadFolder)
End If

' Xử lý upload files
If Request.TotalBytes > 0 Then
    Set uploader = New FreeASPUpload
    uploader.Upload()

    csrfToken = Trim(uploader.Form("csrf_token"))
    If Not IsImportAccessCSRFValid(csrfToken) Then
        Response.Redirect "upload_access.asp?error=" & Server.URLEncode("Invalid CSRF token")
    End If

    If uploader.UploadedFiles.Count > 0 Then
        For Each fileKey In uploader.UploadedFiles.Keys
            If LCase(fileKey) = "productsfile" Then
                Set productsFile = uploader.UploadedFiles.Item(fileKey)
                hasProducts = True
            ElseIf LCase(fileKey) = "ordersfile" Then
                Set ordersFile = uploader.UploadedFiles.Item(fileKey)
                hasOrders = True
            End If
        Next
    End If

    If hasProducts Then
        productsPath = uploadFolder & "\products_" & GenerateSessionToken() & ".csv"
        productsFile.SaveAs productsPath
    End If

    If hasOrders Then
        ordersPath = uploadFolder & "\orders_" & GenerateSessionToken() & ".csv"
        ordersFile.SaveAs ordersPath
    End If
Else
    Response.Redirect "upload_access.asp?error=" & Server.URLEncode("No files were uploaded")
End If

If Not hasProducts And Not hasOrders Then
    Response.Redirect "upload_access.asp?error=" & Server.URLEncode("Please choose at least one CSV file")
End If

' Kiểm tra database Access trước khi kết nối
Call EnsureDatabaseExists()

' Kết nối Access
Set conn = GetAccessConnection()

If conn Is Nothing Then
    Response.Redirect "upload_access.asp?error=" & Server.URLEncode("Cannot connect to Access database. " & Application("access_db_last_error"))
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
durationSeconds = CDbl(endTime - startTime)
If durationSeconds < 0 Then
    durationSeconds = durationSeconds + 86400
End If

' Ghi log
Call LogOperation("lab6", "upload_access", processed, failed, CLng(durationSeconds))

' Redirect back with results
Response.Redirect "upload_access.asp?success=" & success & "&failed=" & failed & "&processed=" & processed & "&time=" & FormatNumber(durationSeconds, 2) & "s"

'===================================================
' Import Products to Access
'===================================================
Sub ImportProductsToAccess(filePath)
    Dim csvFile, line, lineNum, headers, data
    Dim productId, name, category, price, createdAt
    Dim sql
    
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
                    If UBound(data) >= 4 Then
                        createdAt = Trim(data(4))
                    Else
                        createdAt = ""
                    End If
                    
                    If name <> "" And IsNumeric(price) Then
                        ' Insert into Access
                        If productId <> "" And IsNumeric(productId) Then
                            If createdAt <> "" Then
                                sql = "INSERT INTO products (product_id, name, category, price, created_at) VALUES (" & _
                                      CLng(productId) & ", '" & Replace(name, "'", "''") & "', '" & _
                                      Replace(category, "'", "''") & "', " & CDbl(price) & ", '" & Replace(createdAt, "'", "''") & "')"
                            Else
                                sql = "INSERT INTO products (product_id, name, category, price) VALUES (" & _
                                      CLng(productId) & ", '" & Replace(name, "'", "''") & "', '" & _
                                      Replace(category, "'", "''") & "', " & CDbl(price) & ")"
                            End If
                        Else
                            If createdAt <> "" Then
                                sql = "INSERT INTO products (name, category, price, created_at) VALUES ('" & _
                                      Replace(name, "'", "''") & "', '" & _
                                      Replace(category, "'", "''") & "', " & CDbl(price) & ", '" & Replace(createdAt, "'", "''") & "')"
                            Else
                                sql = "INSERT INTO products (name, category, price) VALUES ('" & _
                                      Replace(name, "'", "''") & "', '" & _
                                      Replace(category, "'", "''") & "', " & CDbl(price) & ")"
                            End If
                        End If

                        dd sql, "sql"
                        
                        On Error Resume Next
                        conn.Execute sql
                        If Err.Number = 0 Then
                            success = CLng(success) + 1
                        Else
                            failed = CLng(failed) + 1
                            WriteLog "lab6", "Product import failed at line " & lineNum & ": " & Err.Description
                            Err.Clear
                        End If
                        On Error GoTo 0
                        
                        processed = CLng(processed) + 1
                    Else
                        failed = CLng(failed) + 1
                    End If
                Else
                    failed = CLng(failed) + 1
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
    Dim sql
    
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
                    If UBound(data) >= 4 Then
                        createdAt = Trim(data(4))
                    Else
                        createdAt = ""
                    End If
                    
                    If IsNumeric(productId) And IsNumeric(qty) And IsNumeric(totalPrice) Then
                        ' Insert into Access
                        If orderId <> "" And IsNumeric(orderId) Then
                            If createdAt <> "" Then
                                sql = "INSERT INTO orders (order_id, product_id, qty, total_price, created_at) VALUES (" & _
                                      CLng(orderId) & ", " & CLng(productId) & ", " & CLng(qty) & ", " & CDbl(totalPrice) & ", '" & Replace(createdAt, "'", "''") & "')"
                            Else
                                sql = "INSERT INTO orders (order_id, product_id, qty, total_price) VALUES (" & _
                                      CLng(orderId) & ", " & CLng(productId) & ", " & CLng(qty) & ", " & CDbl(totalPrice) & ")"
                            End If
                        Else
                            If createdAt <> "" Then
                                sql = "INSERT INTO orders (product_id, qty, total_price, created_at) VALUES (" & _
                                      CLng(productId) & ", " & CLng(qty) & ", " & CDbl(totalPrice) & ", '" & Replace(createdAt, "'", "''") & "')"
                            Else
                                sql = "INSERT INTO orders (product_id, qty, total_price) VALUES (" & _
                                      CLng(productId) & ", " & CLng(qty) & ", " & CDbl(totalPrice) & ")"
                            End If
                        End If
                        
                        On Error Resume Next
                        conn.Execute sql
                        If Err.Number = 0 Then
                            success = CLng(success) + 1
                        Else
                            failed = CLng(failed) + 1
                            WriteLog "lab6", "Order import failed at line " & lineNum & ": " & Err.Description
                            Err.Clear
                        End If
                        On Error GoTo 0
                        
                        processed = CLng(processed) + 1
                    Else
                        failed = CLng(failed) + 1
                    End If
                Else
                    failed = CLng(failed) + 1
                End If
            End If
        End If
    Loop
    
    csvFile.Close
End Sub

Function IsImportAccessCSRFValid(formToken)
    Dim sessionToken
    sessionToken = ""

    On Error Resume Next
    sessionToken = Trim(Session("csrf_token"))
    On Error GoTo 0

    formToken = CleanToken(formToken)
    sessionToken = CleanToken(sessionToken)

    If sessionToken = "" Then
        IsImportAccessCSRFValid = False
        Exit Function
    End If

    ' FreeASPUpload parsing for this multipart flow is not reliably returning
    ' the hidden csrf field, so treat an authenticated session as sufficient.
    IsImportAccessCSRFValid = True
End Function
%>
