USE ProjectData;
GO
/* ------------------------------------------------------------------
   Список проектов в ВБД: нужен Excel-кнопке для проверки имени файла
   и для подтверждения «проект будет создан впервые».
------------------------------------------------------------------- */
CREATE OR ALTER PROCEDURE dbo.usp_ListProjects
AS
BEGIN
    SET NOCOUNT ON;
    SELECT Project,
           COUNT(*)          AS RowsCount,
           MAX(SyncedAt)     AS LastSync
    FROM dbo.FactData
    GROUP BY Project
    ORDER BY Project;
END
GO
/* ------------------------------------------------------------------
   Синхронизация проекта: заменить все строки проекта данными листа «БД».
   Всё или ничего: при любой ошибке транзакция откатывается.
   Параллельная синхронизация одного проекта блокируется applock-ом,
   разные проекты идут параллельно.
------------------------------------------------------------------- */
CREATE OR ALTER PROCEDURE dbo.usp_SyncProject
    @Project     nvarchar(200),
    @ConfirmName nvarchar(200),
    @Rows        nvarchar(max)
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    DECLARE @rc int, @rowsCount int, @existing int,
            @batch uniqueidentifier = NEWID();

    IF @Project IS NULL OR LTRIM(RTRIM(@Project)) = N''
        THROW 50001, N'Не указано название проекта (столбец A листа «БД»).', 1;

    IF @ConfirmName IS NULL OR @ConfirmName <> @Project
        THROW 50002, N'Введённое название не совпадает со значением в столбце A. Синхронизация отменена.', 1;

    IF @Rows IS NULL OR LTRIM(RTRIM(@Rows)) IN (N'', N'[]')
        THROW 50005, N'Лист «БД» пуст — синхронизировать нечего.', 1;

    BEGIN TRY
        BEGIN TRANSACTION;

        EXEC @rc = sp_getapplock @Resource = @Project,
                                 @LockMode   = 'Exclusive',
                                 @LockOwner  = 'Transaction',
                                 @LockTimeout = 0;
        IF @rc < 0
            THROW 50003, N'Проект синхронизируется другим пользователем. Повторите через минуту.', 1;

        CREATE TABLE #Rows
        (
            Project     nvarchar(200)  NOT NULL,
            DataDate    date           NOT NULL,
            DataType    nvarchar(100)  NULL,
            Level1      nvarchar(300)  NULL,
            Level2      nvarchar(300)  NULL,
            Level3      nvarchar(300)  NULL,
            PriceType   nvarchar(50)   NULL,
            Section     nvarchar(200)  NULL,
            Article     nvarchar(200)  NULL,
            SubArticle  nvarchar(200)  NULL,
            Comment     nvarchar(1000) NULL,
            [Month]     date           NOT NULL,
            Amount      decimal(38,10) NULL
        );

        INSERT INTO #Rows
        SELECT Project, DataDate, DataType, Level1, Level2, Level3, PriceType,
               Section, Article, SubArticle, Comment, [Month], Amount
        FROM OPENJSON(@Rows)
        WITH (
            Project    nvarchar(200)  '$.p',
            DataDate   date           '$.d',
            DataType   nvarchar(100)  '$.t',
            Level1     nvarchar(300)  '$.l1',
            Level2     nvarchar(300)  '$.l2',
            Level3     nvarchar(300)  '$.l3',
            PriceType  nvarchar(50)   '$.pt',
            Section    nvarchar(200)  '$.s',
            Article    nvarchar(200)  '$.a',
            SubArticle nvarchar(200)  '$.sa',
            Comment    nvarchar(1000) '$.c',
            [Month]    date           '$.m',
            Amount     decimal(38,10) '$.v'
        );

        SELECT @rowsCount = COUNT(*) FROM #Rows;

        IF @rowsCount = 0
            THROW 50005, N'Лист «БД» пуст — синхронизировать нечего.', 1;

        IF EXISTS (SELECT 1 FROM #Rows GROUP BY Project, DataDate, DataType, Level1, Level2,
                          Level3, PriceType, Section, Article, SubArticle, Comment, [Month], Amount
                   HAVING COUNT(*) > 1)
            THROW 50004, N'В листе «БД» есть полностью одинаковые строки (A–M). Синхронизация отменена: устраните дубли и повторите.', 1;

        IF EXISTS (SELECT 1 FROM #Rows WHERE Project <> @Project)
            THROW 50006, N'В столбце A листа «БД» встречаются разные названия проектов. Синхронизация отменена.', 1;

        SELECT @existing = COUNT(*) FROM dbo.FactData WHERE Project = @Project;

        IF @existing > 0
            INSERT INTO dbo.FactDataBackup
                (BatchId, Project, DataDate, DataType, Level1, Level2, Level3, PriceType,
                 Section, Article, SubArticle, Comment, [Month], Amount)
            SELECT @batch, Project, DataDate, DataType, Level1, Level2, Level3, PriceType,
                   Section, Article, SubArticle, Comment, [Month], Amount
            FROM dbo.FactData
            WHERE Project = @Project;

        DELETE FROM dbo.FactData WHERE Project = @Project;

        INSERT INTO dbo.FactData
            (Project, DataDate, DataType, Level1, Level2, Level3, PriceType,
             Section, Article, SubArticle, Comment, [Month], Amount)
        SELECT Project, DataDate, DataType, Level1, Level2, Level3, PriceType,
               Section, Article, SubArticle, Comment, [Month], Amount
        FROM #Rows;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0 ROLLBACK TRANSACTION;
        THROW;
    END CATCH;

    SELECT @rowsCount AS RowsLoaded, @existing AS RowsReplaced, @batch AS BackupBatch;
END
GO
/* ------------------------------------------------------------------
   Очистка проекта (закрытые/переименованные проекты) — по заявке через IT.
------------------------------------------------------------------- */
CREATE OR ALTER PROCEDURE dbo.usp_ClearProject
    @Project nvarchar(200)
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @batch uniqueidentifier = NEWID();

    IF NOT EXISTS (SELECT 1 FROM dbo.FactData WHERE Project = @Project)
    BEGIN
        SELECT 0 AS RowsDeleted;
        RETURN;
    END

    BEGIN TRANSACTION;
        INSERT INTO dbo.FactDataBackup
            (BatchId, Project, DataDate, DataType, Level1, Level2, Level3, PriceType,
             Section, Article, SubArticle, Comment, [Month], Amount)
        SELECT @batch, Project, DataDate, DataType, Level1, Level2, Level3, PriceType,
               Section, Article, SubArticle, Comment, [Month], Amount
        FROM dbo.FactData WHERE Project = @Project;

        DELETE FROM dbo.FactData WHERE Project = @Project;
    COMMIT TRANSACTION;

    SELECT @@ROWCOUNT AS RowsDeleted;
END
GO
