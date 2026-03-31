<!--#include file="includes/common.inc"-->
<%
'===================================================
' Script tự động tạo Access database
'===================================================

Dim dbPath, fso, conn, sql, dbFile
Dim provider, createError, openError
Dim providers, i, created

dbPath = Server.MapPath("db/training_access.accdb")
Set fso = Server.CreateObject("Scripting.FileSystemObject")

' Kiểm tra database đã tồn tại chưa
If fso.FileExists(dbPath) Then
    Set dbFile = fso.GetFile(dbPath)
    If CLng(dbFile.Size) > 0 Then
        Response.Write "<h2>Database already exists</h2>"
        Response.Write "Location: " & dbPath & "<br>"
        Response.Write "<a href='products_list.asp'>Go to Products List</a>"
        Response.End
    Else
        Set dbFile = Nothing
        fso.DeleteFile dbPath, True
    End If
End If

providers = Array("Microsoft.Jet.OLEDB.4.0", "Microsoft.ACE.OLEDB.12.0")
created = False
provider = ""
createError = ""
openError = ""

For i = 0 To UBound(providers)
    provider = providers(i)
    If TryCreateAccessDatabase(dbPath, provider, createError) Then
        created = True
        Exit For
    End If
Next

If Not created Then
    Response.Write "<h2>Cannot create Access database</h2>"
    Response.Write "<p>Path: <code>" & dbPath & "</code></p>"
    Response.Write "<p>Last provider tried: <code>" & provider & "</code></p>"
    Response.Write "<p>Error: " & Server.HTMLEncode(createError) & "</p>"
    Response.Write "<p>Likely causes:</p>"
    Response.Write "<ul>"
    Response.Write "<li>IIS App Pool bitness does not match the installed OLEDB provider.</li>"
    Response.Write "<li><code>Microsoft.Jet.OLEDB.4.0</code> is unavailable on this machine.</li>"
    Response.Write "<li><code>Microsoft.ACE.OLEDB.12.0</code> is not installed.</li>"
    Response.Write "<li>The IIS identity cannot write to the <code>db</code> folder.</li>"
    Response.Write "</ul>"
    Response.Write "<p>Next step: create <code>training_access.accdb</code> manually in Microsoft Access, or install a working Access OLEDB provider for IIS.</p>"
    Response.End
End If

Set conn = Server.CreateObject("ADODB.Connection")
On Error Resume Next
conn.Open "Provider=" & provider & ";Data Source=" & dbPath & ";"
If Err.Number <> 0 Then
    openError = Err.Description
    On Error GoTo 0
    Response.Write "<h2>Database file was created but cannot be opened</h2>"
    Response.Write "<p>Provider: <code>" & provider & "</code></p>"
    Response.Write "<p>Error: " & Server.HTMLEncode(openError) & "</p>"
    Response.End
End If
On Error GoTo 0

' Tạo bảng products
sql = "CREATE TABLE products (" & _
      "product_id COUNTER PRIMARY KEY, " & _
      "name TEXT(200) NOT NULL, " & _
      "category TEXT(100), " & _
      "price CURRENCY, " & _
      "created_at DATETIME DEFAULT Now()" & _
      ")"
conn.Execute sql

' Tạo bảng orders
sql = "CREATE TABLE orders (" & _
      "order_id COUNTER PRIMARY KEY, " & _
      "product_id LONG NOT NULL, " & _
      "qty LONG NOT NULL, " & _
      "total_price CURRENCY, " & _
      "created_at DATETIME DEFAULT Now()" & _
      ")"
conn.Execute sql

' Chèn dữ liệu mẫu
Dim products
products = Array( _
    Array("Ao thun nam - Cotton 100%", "Thoi trang nam", 29.99), _
    Array("Quan jean nu cao cap", "Thoi trang nu", 79.99), _
    Array("May tinh xach tay Dell XPS 13", "Dien tu", 1299.99), _
    Array("Dien thoai Samsung Galaxy S24", "Dien tu", 899.99), _
    Array("Sach 'Lap trinh ASP Classic'", "Sach", 49.99), _
    Array("Tai nghe khong day Sony WH-1000XM5", "Phu kien", 299.99), _
    Array("Ban phim co Logitech MX Mechanical", "Phu kien", 159.99), _
    Array("Chuot khong day Logitech MX Master 3S", "Phu kien", 89.99), _
    Array("Man hinh Dell UltraSharp 27"" 4K", "Dien tu", 599.99), _
    Array("O cung SSD Samsung 1TB", "Linh kien", 129.99) _
)

For i = 0 To UBound(products)
    sql = "INSERT INTO products (name, category, price) VALUES ('" & _
          Replace(products(i)(0), "'", "''") & "', '" & _
          Replace(products(i)(1), "'", "''") & "', " & _
          products(i)(2) & ")"
    conn.Execute sql
Next

conn.Close
Set conn = Nothing

Response.Write "<h2>Database created successfully</h2>"
Response.Write "Provider: <code>" & provider & "</code><br>"
Response.Write "Location: <code>" & dbPath & "</code><br>"
Response.Write "Products added: " & (UBound(products) + 1) & "<br>"
Response.Write "<a href='products_list.asp'>Go to Products List</a>"

Function TryCreateAccessDatabase(targetPath, providerName, ByRef errorMessage)
    Dim cat

    errorMessage = ""
    TryCreateAccessDatabase = False

    On Error Resume Next
    Set cat = Server.CreateObject("ADOX.Catalog")
    cat.Create "Provider=" & providerName & ";Data Source=" & targetPath

    If Err.Number <> 0 Then
        errorMessage = Err.Description
        Err.Clear
    Else
        TryCreateAccessDatabase = True
    End If

    Set cat = Nothing
    On Error GoTo 0
End Function
%>
