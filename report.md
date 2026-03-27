# Lab 5 - Search Articles, Stored Procedure, Streaming Import

## 1. Muc tieu va tong quan
Lab 5 trien khai chuc nang tim kiem nang cao cho `test.dbo.articles`, gom:
- Search theo tu khoa trong `title` va `body`.
- Filter theo `tags`, `author_id`, khoang ngay `published_at`.
- Sap xep theo `date`, `title`, `author`.
- Keyset pagination voi `last_id`.
- Streaming import CSV lon cho articles.
- Export CSV cho search result hien tai.

## 2. Thanh phan da trien khai
- `sql/sp_SearchArticles.sql`: stored procedure tim kiem articles tren SQL Server.
- `search.asp`: giao dien search va hien thi ket qua.
- `includes/search.inc`: helper goi stored procedure bang `ADODB.Command`.
- `export_search_results.asp`: export CSV cho ket qua search.
- `upload_articles.asp`, `import_articles.asp`: upload va import articles theo batch.
- `sample_data/articles_sample.csv`: du lieu mau de test import va search.

## 3. Database schema
```sql
CREATE TABLE test.dbo.articles (
    article_id BIGINT IDENTITY PRIMARY KEY,
    title NVARCHAR(400) NOT NULL,
    body NVARCHAR(MAX) NOT NULL,
    tags NVARCHAR(400) NULL,
    author_id INT NULL,
    published_at DATETIME NOT NULL
);
```

## 4. Stored procedure
Stored procedure hien tai:
```sql
CREATE PROCEDURE dbo.sp_SearchArticles
    @q NVARCHAR(400) = NULL,
    @tags NVARCHAR(400) = NULL,
    @author_id INT = NULL,
    @start_date DATETIME = NULL,
    @end_date DATETIME = NULL,
    @page_size INT = 20,
    @last_id BIGINT = NULL,
    @sort_by NVARCHAR(50) = 'date',
    @sort_dir NVARCHAR(4) = 'DESC',
    @debug BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    -- Dynamic SQL via sp_executesql
END
```

Procedure ho tro:
- Search theo `@q` tren `title` va `body`.
- Filter tags bang tag list phan tach boi dau phay.
- Filter theo `author_id`, `start_date`, `end_date`.
- Keyset paging voi `@last_id`.
- Sort theo whitelist `date`, `title`, `author`.
- Tra result set article va `total_count` o result set thu 2 cho trang dau.

## 5. Logic tim kiem ASP
`includes/search.inc`:
- Validate `pageSize`, `lastId`, `sortBy`, `sortDir`.
- Goi `dbo.sp_SearchArticles` bang `ADODB.Command`.
- Truyen parameter hoa day du thay vi noi chuoi SQL.
- Doc result set article vao `Scripting.Dictionary`.
- Doc `total_count` tu result set tiep theo.

`search.asp`:
- Nhan query string `q`, `tags`, `from`, `to`, `pageSize`, `lastId`, `sort_by`, `sort_dir`.
- Hien thi ket qua search.
- Ho tro sort link va keyset pagination.
- Ho tro export page hien tai qua `export_search_results.asp`.

## 6. Import va export
### 6.1 Streaming import
`import_articles.asp`:
- Luu file upload tam vao `uploads/`.
- Doc line-by-line de tranh load toan bo file vao memory.
- Validate field bat buoc, ngay, `author_id`.
- Tach batch co `article_id` va khong co `article_id`.
- Dung `MERGE` cho rows co `article_id`.
- Dung `INSERT` thuong cho rows khong co `article_id`.
- Ghi log vao `logs/import_logs.txt` va `test.dbo.import_logs` qua helper log.

### 6.2 Export CSV
`export_search_results.asp`:
- Goi lai `SearchArticles(...)` voi bo filter hien tai.
- Xuat CSV cho page hien tai.
- Escape gia tri CSV an toan khi co dau phay, xuong dong, dau nhay kep.

## 7. Toi uu va performance
Da ap dung:
- Dynamic SQL dung `sp_executesql` de tan dung parameterization.
- Keyset pagination de tranh `OFFSET` tren tap du lieu lon.
- Sort whitelist de tranh dynamic `ORDER BY` khong an toan.
- Index trong `sql/sp_SearchArticles.sql`:
```sql
CREATE INDEX IX_Articles_PublishedAt ON test.dbo.articles(published_at);
CREATE INDEX IX_Articles_Tags ON test.dbo.articles(tags)
    INCLUDE (title, author_id, published_at);
CREATE INDEX IX_Articles_Title ON test.dbo.articles(title)
    INCLUDE (published_at, tags, author_id);
CREATE INDEX IX_Articles_AuthorId ON test.dbo.articles(author_id)
    INCLUDE (title, published_at, tags);
```

Khuyen nghi tiep theo:
- Them benchmark P95 tren du lieu lon hon.
- Bat full-text search neu body lon va truy van keyword nang.
- Capture execution plan cho worst-case query.

## 8. Bao mat va validation
- Stored procedure dung parameterized SQL.
- ASP goi stored procedure bang `ADODB.Command`.
- Validate `sort_by` theo whitelist.
- Validate date inputs tren ASP.
- Validate upload file CSV va du lieu tung dong khi import.
- Yeu cau `IsAuthenticated()` cho cac trang lien quan.

## 9. Ket qua va ghi chu debug
Da xu ly cac van de trong qua trinh trien khai:
- Sua schema insert log cho phu hop `test.dbo.import_logs`.
- Tach batch import co/khong co `article_id` de tranh loi `IDENTITY_INSERT`.
- Sua stored procedure de hop le voi SQL Server (`dbo.sp_SearchArticles`, `USE test`).
- Sua filter tags va keyset paging.
- Sua flow doc result set trong ASP.
- Sua export CSV helper va object access trong `Scripting.Dictionary`.

## 10. Deliverables
- `sql/sp_SearchArticles.sql`
- `search.asp`
- `includes/search.inc`
- `export_search_results.asp`
- `upload_articles.asp`
- `import_articles.asp`
- `sample_data/articles_sample.csv`
- `logs/import_logs.txt`
- `README.md`
- `report.md`

## 11. Ket luan
Lab 5 da duoc cap nhat theo huong:
- Search articles bang stored procedure tren SQL Server.
- ASP goi SP qua `ADODB.Command`.
- Ho tro filter, sort, keyset paging, export CSV.
- Import articles theo streaming batch.
- Tai lieu README va report dong bo voi code hien tai.
