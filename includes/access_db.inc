<%
'===================================================
' Microsoft Access database helpers
'===================================================

Function GetAccessDatabasePath()
    Dim dbPath

    dbPath = ""
    On Error Resume Next
    dbPath = Application("access_db_path")
    On Error GoTo 0

    If dbPath = "" Then
        dbPath = Server.MapPath("db/training_access.accdb")
    End If

    GetAccessDatabasePath = dbPath
End Function

Function GetAccessProviderList(dbPath)
    If LCase(Right(dbPath, 4)) = ".mdb" Then
        GetAccessProviderList = Array("Microsoft.Jet.OLEDB.4.0", "Microsoft.ACE.OLEDB.12.0")
    Else
        GetAccessProviderList = Array("Microsoft.ACE.OLEDB.12.0")
    End If
End Function

Function GetAccessConnection()
    Dim conn, dbPath, fso, dbFile
    Dim providers, i, provider, lastError

    dbPath = GetAccessDatabasePath()
    Set fso = Server.CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(dbPath) Then
        Application("access_db_last_error") = "Database file not found: " & dbPath
        Set fso = Nothing
        Set GetAccessConnection = Nothing

        Exit Function
    End If

    Set dbFile = fso.GetFile(dbPath)
    If CLng(dbFile.Size) = 0 Then
        Application("access_db_last_error") = "Database file is empty: " & dbPath
        Set dbFile = Nothing
        Set fso = Nothing
        Set GetAccessConnection = Nothing

        Exit Function
    End If

    Set dbFile = Nothing
    Set fso = Nothing

    providers = GetAccessProviderList(dbPath)
    lastError = ""

    For i = 0 To UBound(providers)
        provider = providers(i)
        Set conn = Server.CreateObject("ADODB.Connection")

        On Error Resume Next
        conn.Open "Provider=" & provider & ";Data Source=" & dbPath & ";"
        If Err.Number = 0 Then
            On Error GoTo 0
            Application("access_db_last_error") = ""
            Application("access_db_last_provider") = provider
            Set GetAccessConnection = conn
            Exit Function
        End If

        lastError = "Provider " & provider & " failed: " & Err.Description
        Err.Clear
        Set conn = Nothing
        On Error GoTo 0
    Next

    If LCase(Right(dbPath, 6)) = ".accdb" And InStr(1, lastError, "Provider cannot be found", vbTextCompare) > 0 Then
        lastError = "Microsoft.ACE.OLEDB.12.0 is required to open .accdb files but is not installed for IIS."
    End If

    Application("access_db_last_error") = lastError
    Set GetAccessConnection = Nothing
End Function

Sub EnsureDatabaseExists()
    Dim dbPath, fso, dbFile

    dbPath = GetAccessDatabasePath()
    Set fso = Server.CreateObject("Scripting.FileSystemObject")

    If Not fso.FileExists(dbPath) Then
        Response.Write "<div style='background:#fff3cd; border:1px solid #ffc107; padding:20px; margin:20px; border-radius:5px;'>"
        Response.Write "<h3>Database Not Found</h3>"
        Response.Write "<p>The Access database file does not exist at: <code>" & dbPath & "</code></p>"
        Response.Write "<p>Please create it by running <a href='create_access_db.asp'>create_access_db.asp</a>.</p>"
        Response.Write "</div>"
        Response.End
    End If

    Set dbFile = fso.GetFile(dbPath)
    If CLng(dbFile.Size) = 0 Then
        Response.Write "<div style='background:#fff3cd; border:1px solid #ffc107; padding:20px; margin:20px; border-radius:5px;'>"
        Response.Write "<h3>Database File Is Invalid</h3>"
        Response.Write "<p>The Access database file exists but is empty: <code>" & dbPath & "</code></p>"
        Response.Write "<p>Please recreate it by running <a href='create_access_db.asp'>create_access_db.asp</a>.</p>"
        Response.Write "</div>"
        Response.End
    End If

    Set dbFile = Nothing
    Set fso = Nothing
End Sub

Sub InitializeAccessDatabase()
    Call EnsureDatabaseExists()
End Sub

Function AccessCreateProduct(name, category, price)
    Dim conn, cmd, rs, newId

    AccessCreateProduct = -1
    Set rs = Nothing

    Set conn = GetAccessConnection()
    If conn Is Nothing Then Exit Function

    On Error Resume Next

    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "INSERT INTO products (name, category, price, created_at) VALUES (?, ?, ?, Now())"
    cmd.Parameters.Append cmd.CreateParameter("@name", 200, 1, 200, name)
    cmd.Parameters.Append cmd.CreateParameter("@category", 200, 1, 100, category)
    cmd.Parameters.Append cmd.CreateParameter("@price", 5, 1, 0, price)
    cmd.Execute

    If Err.Number = 0 Then
        Set cmd = Server.CreateObject("ADODB.Command")
        cmd.ActiveConnection = conn
        cmd.CommandText = "SELECT @@IDENTITY AS new_id"
        Set rs = cmd.Execute()

        If Not rs.EOF Then
            newId = rs("new_id")
            AccessCreateProduct = newId
        End If
    Else
        Err.Clear
    End If

    If Not rs Is Nothing Then
        If rs.State <> 0 Then rs.Close
    End If

    conn.Close
    Set rs = Nothing
    Set cmd = Nothing
    Set conn = Nothing
    On Error GoTo 0
End Function

Function AccessGetProducts(pageSize, lastId)
    Dim conn, cmd, rs, products, count, sql, product
    Dim productIdValue, nameValue, categoryValue, priceValue, createdAtValue

    Set products = Server.CreateObject("Scripting.Dictionary")
    Set conn = GetAccessConnection()

    If conn Is Nothing Then
        Set AccessGetProducts = Nothing
        Exit Function
    End If

    If lastId > 0 Then
        sql = "SELECT TOP " & CLng(pageSize) & " product_id, name, category, price, created_at " & _
              "FROM products WHERE product_id > ? ORDER BY product_id ASC"
    Else
        sql = "SELECT TOP " & CLng(pageSize) & " product_id, name, category, price, created_at " & _
              "FROM products ORDER BY product_id ASC"
    End If

    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = sql

    If lastId > 0 Then
        cmd.Parameters.Append cmd.CreateParameter("@lastId", 3, 1, 0, CLng(lastId))
    End If

    Set rs = cmd.Execute()

    count = 0
    Do While Not rs.EOF
        Set product = Server.CreateObject("Scripting.Dictionary")

        productIdValue = rs.Fields("product_id").Value
        nameValue = rs.Fields("name").Value
        categoryValue = rs.Fields("category").Value
        priceValue = rs.Fields("price").Value
        createdAtValue = rs.Fields("created_at").Value

        If IsNull(productIdValue) Then productIdValue = 0
        If IsNull(nameValue) Then nameValue = ""
        If IsNull(categoryValue) Then categoryValue = ""
        If IsNull(priceValue) Then priceValue = 0
        If IsNull(createdAtValue) Then createdAtValue = ""

        product.Add "product_id", CLng(productIdValue)
        product.Add "name", CStr(nameValue)
        product.Add "category", CStr(categoryValue)
        product.Add "price", CDbl(priceValue)
        product.Add "created_at", createdAtValue

        products.Add count, product
        count = count + 1
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    Set cmd = Nothing
    conn.Close
    Set conn = Nothing

    Set AccessGetProducts = products
End Function

Sub AccessUpdateProduct(productId, name, category, price)
    Dim conn, cmd

    Set conn = GetAccessConnection()
    If conn Is Nothing Then Exit Sub

    On Error Resume Next

    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "UPDATE products SET name = ?, category = ?, price = ? WHERE product_id = ?"
    cmd.Parameters.Append cmd.CreateParameter("@name", 200, 1, 200, name)
    cmd.Parameters.Append cmd.CreateParameter("@category", 200, 1, 100, category)
    cmd.Parameters.Append cmd.CreateParameter("@price", 5, 1, 0, price)
    cmd.Parameters.Append cmd.CreateParameter("@productId", 3, 1, 0, CLng(productId))
    cmd.Execute

    conn.Close
    Set cmd = Nothing
    Set conn = Nothing
    On Error GoTo 0
End Sub

Sub AccessDeleteProduct(productId)
    Dim conn, cmd

    Set conn = GetAccessConnection()
    If conn Is Nothing Then Exit Sub

    On Error Resume Next

    Set cmd = Server.CreateObject("ADODB.Command")
    cmd.ActiveConnection = conn
    cmd.CommandText = "DELETE FROM products WHERE product_id = ?"
    cmd.Parameters.Append cmd.CreateParameter("@productId", 3, 1, 0, CLng(productId))
    cmd.Execute

    conn.Close
    Set cmd = Nothing
    Set conn = Nothing
    On Error GoTo 0
End Sub
%>
