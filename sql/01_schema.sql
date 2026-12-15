/* Единая внешняя БД (ВБД) для выгрузки Excel-моделей проектов. MS SQL Server 2016+. */
IF DB_ID(N'ProjectData') IS NULL
    CREATE DATABASE ProjectData;
GO
USE ProjectData;
GO
IF OBJECT_ID(N'dbo.FactData', N'U') IS NULL
CREATE TABLE dbo.FactData
(
    Id          bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_FactData PRIMARY KEY,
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
    Amount      decimal(38,10) NULL,
    SyncedAt    datetime2(0)   NOT NULL CONSTRAINT DF_FactData_SyncedAt DEFAULT SYSUTCDATETIME()
);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_FactData_Project' AND object_id = OBJECT_ID(N'dbo.FactData'))
    CREATE INDEX IX_FactData_Project ON dbo.FactData(Project, [Month]) INCLUDE (Amount);
GO
/* Резервная копия: каждая синхронизация сохраняет предыдущую версию проекта. */
IF OBJECT_ID(N'dbo.FactDataBackup', N'U') IS NULL
CREATE TABLE dbo.FactDataBackup
(
    BackupId   bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_FactDataBackup PRIMARY KEY,
    BatchId    uniqueidentifier NOT NULL,
    BackupAt   datetime2(0)      NOT NULL CONSTRAINT DF_Backup_At DEFAULT SYSUTCDATETIME(),
    Project    nvarchar(200)     NOT NULL,
    DataDate   date              NOT NULL,
    DataType   nvarchar(100)     NULL,
    Level1     nvarchar(300)     NULL,
    Level2     nvarchar(300)     NULL,
    Level3     nvarchar(300)     NULL,
    PriceType  nvarchar(50)      NULL,
    Section    nvarchar(200)     NULL,
    Article    nvarchar(200)     NULL,
    SubArticle nvarchar(200)     NULL,
    Comment    nvarchar(1000)    NULL,
    [Month]    date              NOT NULL,
    Amount     decimal(38,10)    NULL
);
GO
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Backup_Project' AND object_id = OBJECT_ID(N'dbo.FactDataBackup'))
    CREATE INDEX IX_Backup_Project ON dbo.FactDataBackup(Project, BackupAt);
GO
