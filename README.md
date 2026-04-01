## Lab 6 Full Spec

**Tieu de**:

**"Classic ASP Advanced Features"**

**Muc tieu hoc**

- Nam va ap dung **Global.asa**: Application / Session lifecycle.
- Su dung **AJAX + XMLHttpRequest / Fetch** trong ASP Classic de update page ma khong reload toan bo.
- Ket noi va thao tac voi **Microsoft Access (.mdb/.accdb)** bang ADODB.
- Xu ly **UTF-8 / BOM** trong import/export CSV va hien thi HTML.
- Implement **scroll loading / infinite scrolling** cho list data lon.

---

## 1) Yeu cau chuc nang

### A. Global.asa + Session / Application

- `global.asa`:
    - `Application("app_name")` khoi tao luc App start.
    - `Session_OnStart` log user login hoac set default session vars.
    - `Session_OnEnd` log khi session ket thuc.
- Dev se hoc cach **centralize logic** khi session/app lifecycle thay doi.

### B. AJAX Integration

- `products_list.asp`:
    - Hien thi danh sach.
    - Scroll / Load More bang **AJAX**:
        - Khi scroll den cuoi page, tu dong goi ASP de lay them 50-100 rows.
        - JSON response tu ASP (`Response.ContentType = "application/json"`).
        - Cap nhat DOM bang JS thuan (khong jQuery bat buoc, vi target la AJAX co ban).
- Nop kem file JS mau dung `XMLHttpRequest` hoac `fetch`.

### C. Microsoft Access

- Tao bang sample trong `.mdb`:
    - `training_access.products`.
- ASP ket noi:

```
Set conn = Server.CreateObject("ADODB.Connection")
conn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Server.MapPath("db/training_access.mdb") & ";"
```

- Thuc hanh:
    - CRUD data.
    - Export CSV streaming tu Access.
    - Parameterized queries van bat buoc.

### D. UTF-8 / BOM

- Import/export CSV:
    - File UTF-8 co BOM.
    - ASP parse UTF-8 an toan.
    - HTML output charset UTF-8.
- Dev phai handle **accents / Unicode** (Vietnamese names, etc).

### E. Scroll Loading / Infinite Scroll

- Large dataset simulation:
    - 10k-100k rows products.
    - Scroll down -> AJAX call -> append rows.
    - Performance target: moi batch load < 500ms P95.

### F. Logging + Error Handling

- Ghi bang `training.import_logs` sau import/export.
- Ghi loi vao file hoac DB khi AJAX load loi.
- Validate inputs, sanitize query string / parameters.

---

## 2) Pages / Endpoints goi y

| Page | Muc dich |
| --- | --- |
| `products_list.asp` | Display list + infinite scroll (AJAX) |
| `import_access.asp` | Import data tu Access -> SQL Server |
| `export_utf8.asp` | Export CSV UTF-8 |
| `global.asa` | Application / Session lifecycle |
| `ajax_handler.asp` | Endpoint tra JSON cho scroll loading |

---

## 3) CSV / Access Handling

- UTF-8 CSV import/export.
- Validate header.
- Streaming line-by-line.
- Batch insert lon (1k-10k rows/batch).
- Access connection: read + write sample data.

**CSV Header mau**:

```
product_id,name,category,price
```

---

## 4) Performance / Security Targets

| Feature | P95 / Target |
| --- | --- |
| Scroll loading batch 50-100 rows | < 500ms |
| Import CSV 100k rows UTF-8 | RAM < 400MB |
| AJAX endpoint error handling | Return JSON error safely |
| Access CRUD | Parameterized queries, no injection |

**Security**:

- Parameterized queries van bat buoc.
- XSS: Server.HTMLEncode output.
- AJAX input validate.
- CSV filename sanitize.
- Session secure / cookie HttpOnly.

---

## 5) Deliverables

- `global.asa` + includes/error_handler.inc
- ASP pages + AJAX JS file
- Sample Access DB (`.mdb`) + script
- Sample UTF-8 CSV files
- README chay + cau hinh IIS / Access driver
- Logs: import_logs, IIS logs
- Screenshot ket qua scroll loading
- `report.md`: performance P50/P95, errors, rows processed

---

## 6) Acceptance Criteria

- Dev nam va apply:
    - Global.asa lifecycle
    - AJAX call + JSON response + scroll loading
    - Microsoft Access CRUD
    - UTF-8 safe import/export
- Performance va security dat muc tieu.
- Log va error handling day du.