-- ====================================================
-- Stored Procedure: test.dbo.sp_SearchArticles
-- Description: Advanced search for articles with pagination
-- ====================================================

USE test;
GO

-- Drop existing procedure if exists
IF OBJECT_ID('dbo.sp_SearchArticles', 'P') IS NOT NULL
    DROP PROCEDURE dbo.sp_SearchArticles;
GO

CREATE PROCEDURE dbo.sp_SearchArticles
    @q NVARCHAR(400) = NULL,           -- Search keyword in title or body
    @tags NVARCHAR(400) = NULL,        -- Comma-separated tags filter
    @author_id INT = NULL,             -- Filter by author
    @start_date DATETIME = NULL,       -- Date range start
    @end_date DATETIME = NULL,         -- Date range end
    @page_size INT = 20,               -- Rows per page
    @last_id BIGINT = NULL,            -- Keyset pagination (article_id)
    @sort_by NVARCHAR(50) = 'date',    -- Sort: date, title, author
    @sort_dir NVARCHAR(4) = 'DESC',    -- Sort direction: ASC or DESC
    @debug BIT = 0
AS
BEGIN
    SET NOCOUNT ON;
    
    -- ====================================================
    -- VALIDATE AND WHITELIST SORT PARAMETERS
    -- ====================================================
    -- Whitelist for @sort_by to prevent SQL injection
    IF @sort_by NOT IN ('date', 'title', 'author')
    BEGIN
        SET @sort_by = 'date';
    END
    
    -- Whitelist for @sort_dir
    IF UPPER(@sort_dir) NOT IN ('ASC', 'DESC')
    BEGIN
        SET @sort_dir = 'DESC';
    END
    ELSE
    BEGIN
        SET @sort_dir = UPPER(@sort_dir);
    END
    
    -- ====================================================
    -- BUILD DYNAMIC SQL WITH sp_executesql
    -- ====================================================
    DECLARE @sql NVARCHAR(MAX);
    DECLARE @params NVARCHAR(MAX);
    DECLARE @whereClause NVARCHAR(MAX);
    DECLARE @orderByClause NVARCHAR(MAX);
    DECLARE @cursor_published_at DATETIME;
    DECLARE @cursor_title NVARCHAR(255);
    DECLARE @cursor_author_id INT;
    
    -- Build WHERE clause dynamically
    SET @whereClause = ' WHERE 1=1';
    
    -- Search keyword (title or body)
    IF @q IS NOT NULL AND @q <> ''
    BEGIN
        -- Escape single quotes and add wildcards
        SET @q = REPLACE(@q, '''', '''''');
        SET @whereClause = @whereClause + ' AND (a.title LIKE ''%'' + @q + ''%'' OR a.body LIKE ''%'' + @q + ''%'')';
    END
    
    -- Tags filter (comma-separated, tối ưu: kiểm tra từng tag)
    IF @tags IS NOT NULL AND @tags <> ''
    BEGIN
        DECLARE @tagList NVARCHAR(MAX) = @tags;
        DECLARE @tag NVARCHAR(100);
        DECLARE @len INT;
        WHILE LEN(@tagList) > 0
        BEGIN
            SET @len = CHARINDEX(',', @tagList);
            IF @len = 0
            BEGIN
                SET @tag = LTRIM(RTRIM(@tagList));
                SET @tagList = '';
            END
            ELSE
            BEGIN
                SET @tag = LTRIM(RTRIM(LEFT(@tagList, @len - 1)));
                SET @tagList = RIGHT(@tagList, LEN(@tagList) - @len);
            END

            IF @tag <> ''
            BEGIN
                SET @tag = REPLACE(@tag, '''', '''''');
                SET @whereClause = @whereClause + ' AND ('','' + ISNULL(a.tags, '''') + '','' LIKE ''%,' + @tag + ',%'')';
            END
        END
    END
    
    -- Author filter
    IF @author_id IS NOT NULL
    BEGIN
        SET @whereClause = @whereClause + ' AND a.author_id = @author_id';
    END
    
    -- Date range filter
    IF @start_date IS NOT NULL
    BEGIN
        SET @whereClause = @whereClause + ' AND a.published_at >= @start_date';
    END
    
    IF @end_date IS NOT NULL
    BEGIN
        SET @whereClause = @whereClause + ' AND a.published_at < DATEADD(day, 1, @end_date)';
    END
    
    -- Keyset pagination
    IF @last_id IS NOT NULL AND @last_id > 0
    BEGIN
        SELECT
            @cursor_published_at = published_at,
            @cursor_title = title,
            @cursor_author_id = author_id
        FROM test.dbo.articles
        WHERE article_id = @last_id;

        -- Only apply keyset filter when the anchor row exists
        IF @cursor_published_at IS NOT NULL OR @cursor_title IS NOT NULL OR @cursor_author_id IS NOT NULL
        BEGIN
            IF @sort_by = 'date' AND @sort_dir = 'DESC'
            BEGIN
                SET @whereClause = @whereClause + ' AND (a.published_at < @cursor_published_at OR (a.published_at = @cursor_published_at AND a.article_id < @last_id))';
            END
            ELSE IF @sort_by = 'date' AND @sort_dir = 'ASC'
            BEGIN
                SET @whereClause = @whereClause + ' AND (a.published_at > @cursor_published_at OR (a.published_at = @cursor_published_at AND a.article_id > @last_id))';
            END
            ELSE IF @sort_by = 'title' AND @sort_dir = 'ASC'
            BEGIN
                SET @whereClause = @whereClause + ' AND (a.title > @cursor_title OR (a.title = @cursor_title AND a.article_id > @last_id))';
            END
            ELSE IF @sort_by = 'title' AND @sort_dir = 'DESC'
            BEGIN
                SET @whereClause = @whereClause + ' AND (a.title < @cursor_title OR (a.title = @cursor_title AND a.article_id < @last_id))';
            END
            ELSE IF @sort_by = 'author' AND @sort_dir = 'ASC'
            BEGIN
                SET @whereClause = @whereClause + ' AND (a.author_id > @cursor_author_id OR (a.author_id = @cursor_author_id AND a.article_id > @last_id))';
            END
            ELSE IF @sort_by = 'author' AND @sort_dir = 'DESC'
            BEGIN
                SET @whereClause = @whereClause + ' AND (a.author_id < @cursor_author_id OR (a.author_id = @cursor_author_id AND a.article_id < @last_id))';
            END
        END
    END
    
    -- Build ORDER BY clause
    SET @orderByClause = ' ORDER BY ';
    
    IF @sort_by = 'date'
    BEGIN
        SET @orderByClause = @orderByClause + 'a.published_at ' + @sort_dir;
    END
    ELSE IF @sort_by = 'title'
    BEGIN
        SET @orderByClause = @orderByClause + 'a.title ' + @sort_dir;
    END
    ELSE IF @sort_by = 'author'
    BEGIN
        SET @orderByClause = @orderByClause + 'a.author_id ' + @sort_dir;
    END
    
    -- Add secondary sort for consistency
    SET @orderByClause = @orderByClause + ', a.article_id ' + @sort_dir;
    
    -- Build final SQL
    SET @sql = '
        SELECT TOP (@page_size)
            a.article_id,
            a.title,
            LEFT(a.body, 200) AS snippet,
            a.tags,
            a.author_id,
            a.published_at,
            CASE 
                WHEN a.title LIKE ''%'' + @q + ''%'' THEN 1 
                ELSE 0 
            END AS match_score_title
        FROM test.dbo.articles a
        ' + @whereClause + '
        ' + @orderByClause;

    DECLARE @countSql NVARCHAR(MAX);
    SET @countSql = '
        SELECT COUNT(*) AS total_count
        FROM test.dbo.articles a
        ' + @whereClause;
    
    -- Parameters for sp_executesql
    SET @params = '
        @page_size INT,
        @last_id BIGINT,
        @q NVARCHAR(400),
        @tags NVARCHAR(400),
        @author_id INT,
        @start_date DATETIME,
        @end_date DATETIME,
        @cursor_published_at DATETIME,
        @cursor_title NVARCHAR(255),
        @cursor_author_id INT';

    IF @debug = 1
    BEGIN
        DECLARE @debug_script NVARCHAR(MAX);
        SET @debug_script =
            'DECLARE @page_size INT = ' + CAST(@page_size AS NVARCHAR(20)) + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @last_id BIGINT = ' + CAST(ISNULL(@last_id, 0) AS NVARCHAR(20)) + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @q NVARCHAR(400) = ' + CASE WHEN @q IS NULL THEN 'NULL' ELSE 'N''' + REPLACE(@q, '''', '''''') + '''' END + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @tags NVARCHAR(400) = ' + CASE WHEN @tags IS NULL THEN 'NULL' ELSE 'N''' + REPLACE(@tags, '''', '''''') + '''' END + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @author_id INT = ' + CASE WHEN @author_id IS NULL THEN 'NULL' ELSE CAST(@author_id AS NVARCHAR(20)) END + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @start_date DATETIME = ' + CASE WHEN @start_date IS NULL THEN 'NULL' ELSE '''' + CONVERT(NVARCHAR(19), @start_date, 120) + '''' END + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @end_date DATETIME = ' + CASE WHEN @end_date IS NULL THEN 'NULL' ELSE '''' + CONVERT(NVARCHAR(19), @end_date, 120) + '''' END + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @cursor_published_at DATETIME = ' + CASE WHEN @cursor_published_at IS NULL THEN 'NULL' ELSE '''' + CONVERT(NVARCHAR(19), @cursor_published_at, 120) + '''' END + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @cursor_title NVARCHAR(255) = ' + CASE WHEN @cursor_title IS NULL THEN 'NULL' ELSE 'N''' + REPLACE(@cursor_title, '''', '''''') + '''' END + ';' + CHAR(13) + CHAR(10) +
            'DECLARE @cursor_author_id INT = ' + CASE WHEN @cursor_author_id IS NULL THEN 'NULL' ELSE CAST(@cursor_author_id AS NVARCHAR(20)) END + ';' + CHAR(13) + CHAR(10) +
            'EXEC sp_executesql N''' + REPLACE(@sql, '''', '''''') + ''', N''' + REPLACE(@params, '''', '''''') + ''', ' +
            '@page_size=@page_size, @last_id=@last_id, @q=@q, @tags=@tags, @author_id=@author_id, @start_date=@start_date, @end_date=@end_date, ' +
            '@cursor_published_at=@cursor_published_at, @cursor_title=@cursor_title, @cursor_author_id=@cursor_author_id;';

        SELECT
            @sql AS search_sql,
            @countSql AS count_sql,
            @debug_script AS debug_script,
            @params AS params_definition,
            @q AS param_q,
            @tags AS param_tags,
            @author_id AS param_author_id,
            @start_date AS param_start_date,
            @end_date AS param_end_date,
            @page_size AS param_page_size,
            @last_id AS param_last_id,
            @sort_by AS param_sort_by,
            @sort_dir AS param_sort_dir,
            @cursor_published_at AS cursor_published_at,
            @cursor_title AS cursor_title,
            @cursor_author_id AS cursor_author_id;
    END
    
    -- Execute dynamic SQL safely with parameters
    EXEC sp_executesql 
        @sql, 
        @params,
        @page_size = @page_size,
        @last_id = @last_id,
        @q = @q,
        @tags = @tags,
        @author_id = @author_id,
        @start_date = @start_date,
        @end_date = @end_date,
        @cursor_published_at = @cursor_published_at,
        @cursor_title = @cursor_title,
        @cursor_author_id = @cursor_author_id;
    
    -- Return total count as second result set (optional)
    -- For performance, this can be omitted or done separately
    IF @last_id IS NULL OR @last_id <= 0
    BEGIN
        EXEC sp_executesql 
            @countSql,
            @params,
            @page_size = @page_size,
            @last_id = @last_id,
            @q = @q,
            @tags = @tags,
            @author_id = @author_id,
            @start_date = @start_date,
            @end_date = @end_date,
            @cursor_published_at = @cursor_published_at,
            @cursor_title = @cursor_title,
            @cursor_author_id = @cursor_author_id;
    END
END
GO

-- ====================================================
-- CREATE INDEXES FOR PERFORMANCE
-- ====================================================

-- Clustered index already on article_id (primary key)

-- Index for date sorting and filtering
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Articles_PublishedAt' AND object_id = OBJECT_ID('test.dbo.articles'))
    CREATE INDEX IX_Articles_PublishedAt ON test.dbo.articles(published_at);

-- Index for tags (tối ưu filter tags)
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Articles_Tags' AND object_id = OBJECT_ID('test.dbo.articles'))
    CREATE INDEX IX_Articles_Tags ON test.dbo.articles(tags)
    INCLUDE (title, author_id, published_at);

-- Index for title sorting
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Articles_Title' AND object_id = OBJECT_ID('test.dbo.articles'))
    CREATE INDEX IX_Articles_Title ON test.dbo.articles(title)
    INCLUDE (published_at, tags, author_id);

-- Index for author filtering
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_Articles_AuthorId' AND object_id = OBJECT_ID('test.dbo.articles'))
    CREATE INDEX IX_Articles_AuthorId ON test.dbo.articles(author_id)
    INCLUDE (title, published_at, tags);

-- Full-text index for better search performance (optional)
-- Uncomment if you have full-text search enabled
/*
CREATE FULLTEXT CATALOG ft_articles AS DEFAULT;
CREATE FULLTEXT INDEX ON test.dbo.articles(title, body) 
    KEY INDEX PK__articles__article_id 
    WITH STOPLIST = SYSTEM;
*/

PRINT 'Stored procedure and indexes created successfully!';
GO

-- ====================================================
-- TEST THE STORED PROCEDURE
-- ====================================================

-- Test 1: Basic search
EXEC dbo.sp_SearchArticles @q = 'test', @page_size = 10;

-- Test 2: With tags and date range
EXEC dbo.sp_SearchArticles 
    @tags = 'sql performance',
    @start_date = '2024-01-01',
    @end_date = '2024-12-31',
    @page_size = 20;

-- Test 3: With keyset pagination
EXEC dbo.sp_SearchArticles 
    @q = 'database',
    @page_size = 10,
    @last_id = 6,
    @sort_by = 'date',
    @sort_dir = 'DESC';

-- Debug SQL text
EXEC dbo.sp_SearchArticles
    @q = 'database',
    @page_size = 10,
    @last_id = 6,
    @sort_by = 'date',
    @sort_dir = 'DESC',
    @debug = 1;
