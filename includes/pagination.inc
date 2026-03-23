<%
'===================================================
' File: pagination.inc
' Keyset pagination cho hiệu năng cao
'===================================================

' Hàm lấy danh sách orders với keyset pagination
Function GetOrdersPage(lastId, pageSize)
    Dim conn, cmd, rs, ordersList
    
    Set ordersList = Server.CreateObject("Scripting.Dictionary")
    Set conn = GetConnection()
    
    If conn Is Nothing Then
        Set GetOrdersPage = Nothing
        Exit Function
    End If
    
    ' Dùng keyset pagination - hiệu năng cao
    Dim sql
    If lastId > 0 Then
        sql = "SELECT TOP " & pageSize & " order_id, user_id, total_amount, status, created_at, updated_at " & _
              "FROM test.dbo.orders " & _
              "WHERE order_id > ? " & _
              "ORDER BY order_id ASC"
    Else
        sql = "SELECT TOP " & pageSize & " order_id, user_id, total_amount, status, created_at, updated_at " & _
              "FROM test.dbo.orders " & _
              "ORDER BY order_id ASC"
    End If
    
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = sql
    cmd.CommandType = 1 ' adCmdText
    
    If lastId > 0 Then
        cmd.Parameters.Append cmd.CreateParameter("@lastId", 3, 1, 0, lastId) ' adInteger
    End If
    
    Set rs = cmd.Execute()
    
    ' Khai báo mảng
    Dim orders(), count
    count = 0

    Do While Not rs.EOF
        ' Tạo dictionary mới
        Dim order
        Set order = Server.CreateObject("Scripting.Dictionary")
        
        ' Thêm dữ liệu (dùng .Value để tránh lỗi)
        order.Add "order_id", rs("order_id").Value
        order.Add "user_id", rs("user_id").Value
        order.Add "total_amount", rs("total_amount").Value
        order.Add "status", rs("status").Value
        order.Add "created_at", rs("created_at").Value
        order.Add "updated_at", rs("updated_at").Value
        
        ' Kiểm tra dictionary trước khi thêm vào mảng
        If IsObject(order) Then
            ' Mở rộng mảng
            ReDim Preserve orders(count)
            Set orders(count) = order
            count = count + 1
        Else
            Response.Write "Error: order is not an object at record " & count + 1 & "<br>"
        End If
        
        rs.MoveNext
    Loop
    
    ordersList.Add "data", orders
    ordersList.Add "count", count
    
    ordersList.Add "lastId", IIf(count > 0, orders(count-1)("order_id"), lastId)
    
    rs.Close
    Set rs = Nothing
    Set cmd = Nothing

    If IsObject(conn) Then
        conn.Close
        Set conn = Nothing
    End If
    
    Set GetOrdersPage = ordersList
End Function

Sub ClearCommandParameters(cmd)
    On Error Resume Next
    If Not cmd Is Nothing Then
        Do While cmd.Parameters.Count > 0
            cmd.Parameters.Delete 0
        Loop
    End If
    On Error GoTo 0
End Sub

' Hàm lấy chi tiết order
Function GetOrderDetail(orderId)
    Dim conn, cmd, rs, orderDetail
    
    On Error Resume Next
    
    Set orderDetail = Server.CreateObject("Scripting.Dictionary")
    Set conn = GetConnection()
    
    If conn Is Nothing Then
        Set GetOrderDetail = orderDetail
        Exit Function
    End If
    
    ' Lấy thông tin order
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "SELECT order_id, user_id, total_amount, status, created_at, updated_at " & _
                      "FROM test.dbo.orders WHERE order_id = ?"
    cmd.Parameters.Append cmd.CreateParameter("@orderId", 3, 1, 0, orderId)
    
    Set rs = cmd.Execute()
    
    ' Kiểm tra lỗi sau execute
    If Err.Number <> 0 Then
        WriteLog "lab3", "GetOrderDetail error: " & Err.Description
        Err.Clear
    ElseIf Not rs.EOF Then
        orderDetail.Add "order_id", rs("order_id").Value
        orderDetail.Add "user_id", rs("user_id").Value
        orderDetail.Add "total_amount", rs("total_amount").Value
        orderDetail.Add "status", rs("status").Value
        orderDetail.Add "created_at", rs("created_at").Value
        orderDetail.Add "updated_at", rs("updated_at").Value
    End If

    On Error GoTo 0
    Set GetOrderDetail = orderDetail
    
    If Not rs Is Nothing Then
        rs.Close
        Set rs = Nothing
    End If
    Set cmd = Nothing
    CloseConnection conn
End Function

' Hàm cập nhật order
Function UpdateOrder(orderId, userId, totalAmount, status)
    Dim conn, cmd, affectedRows
    
    On Error Resume Next
    
    Set conn = GetConnection()
    If conn Is Nothing Then
        UpdateOrder = False
        Exit Function
    End If
    
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "UPDATE test.dbo.orders SET user_id = ?, total_amount = ?, status = ?, updated_at = GETDATE() " & _
                      "WHERE order_id = ?"
    cmd.Parameters.Append cmd.CreateParameter("@userId", 3, 1, 0, userId)
    cmd.Parameters.Append cmd.CreateParameter("@totalAmount", 5, 1, 0, totalAmount) ' adDouble
    cmd.Parameters.Append cmd.CreateParameter("@status", 3, 1, 0, status)
    cmd.Parameters.Append cmd.CreateParameter("@orderId", 3, 1, 0, orderId)
    
    cmd.Execute
    affectedRows = cmd.CommandText
    
    Set cmd = Nothing
    CloseConnection conn
    
    If Err.Number <> 0 Then
        WriteLog "lab3", "Update order failed: " & Err.Description
        UpdateOrder = False
    Else
        UpdateOrder = True
    End If
    
    On Error GoTo 0
End Function

' Hàm xóa order
Function DeleteOrder(orderId)
    Dim conn, cmd, ordIdInt
    
    On Error Resume Next
    
    ' Chuyển đổi orderId thành int
    ordIdInt = CInt(orderId)
    If Err.Number <> 0 Then
        WriteLog "lab3", "DeleteOrder: Invalid orderId format - " & orderId & " - " & Err.Description
        Err.Clear
        DeleteOrder = False
        Exit Function
    End If
    On Error GoTo 0
    
    On Error Resume Next
    Set conn = GetConnection()
    If conn Is Nothing Then
        WriteLog "lab3", "DeleteOrder: Cannot get connection"
        DeleteOrder = False
        Exit Function
    End If
    
    ' Bắt đầu transaction
    conn.BeginTrans
    WriteLog "lab3", "DeleteOrder: Starting transaction for orderId=" & ordIdInt
    
    ' Xóa order items trước
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "DELETE FROM test.dbo.order_items WHERE order_id = ?"
    cmd.Parameters.Append cmd.CreateParameter("@orderId", 3, 1, 0, ordIdInt)
    cmd.Execute
    
    ' Kiểm tra lỗi sau execute
    If Err.Number <> 0 Then
        WriteLog "lab3", "Delete order items failed: orderId=" & ordIdInt & " - " & Err.Description
        conn.RollbackTrans
        WriteLog "lab3", "DeleteOrder: Rollback transaction due to error"
        Set cmd = Nothing
        CloseConnection conn
        On Error GoTo 0
        DeleteOrder = False
        Exit Function
    End If
    
    WriteLog "lab3", "Delete order items executed for orderId=" & ordIdInt
    
    ' Xóa order
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "DELETE FROM test.dbo.orders WHERE order_id = ?"
    cmd.Parameters.Append cmd.CreateParameter("@orderId", 3, 1, 0, ordIdInt)
    cmd.Execute
    
    ' Kiểm tra lỗi sau execute
    If Err.Number <> 0 Then
        WriteLog "lab3", "Delete order failed: orderId=" & ordIdInt & " - " & Err.Description
        conn.RollbackTrans
        WriteLog "lab3", "DeleteOrder: Rollback transaction due to error"
        DeleteOrder = False
    Else
        ' Commit transaction
        conn.CommitTrans
        WriteLog "lab3", "DeleteOrder: Committed transaction for orderId=" & ordIdInt
        DeleteOrder = True
    End If
    
    Set cmd = Nothing
    CloseConnection conn
    
    On Error GoTo 0
End Function

' Hàm tạo mới order
Function CreateOrder(userId, totalAmount, status)
    Dim conn, cmd, newId, rs
    
    On Error Resume Next
    
    Set conn = GetConnection()
    If conn Is Nothing Then
        CreateOrder = -1
        Exit Function
    End If
    
    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn

    cmd.CommandText = "INSERT INTO test.dbo.orders (user_id, total_amount, status, created_at, updated_at) " & _
                      "OUTPUT INSERTED.order_id " & _
                      "VALUES (?, ?, ?, GETDATE(), GETDATE())"

    cmd.Parameters.Append cmd.CreateParameter("@userId", 3, 1, 0, userId)
    cmd.Parameters.Append cmd.CreateParameter("@totalAmount", 5, 1, 0, totalAmount)
    cmd.Parameters.Append cmd.CreateParameter("@status", 3, 1, 0, status)
    
    ' Thực thi
    Set rs = cmd.Execute()
    
    If Err.Number <> 0 Then
        WriteLog "lab3", "Create order failed: " & Err.Description
        CreateOrder = -1
    Else
        If Not rs.EOF Then
            newId = rs(0)
            CreateOrder = newId
        Else
            CreateOrder = -1
        End If
    End If
    
    rs.Close
    Set rs = Nothing
    Set cmd = Nothing

    If IsObject(conn) Then
        conn.Close
        Set conn = Nothing
    End If
    
    On Error GoTo 0
End Function
%>