-- ============================================================
--  MailToSheet Collector 站点数据库脚本（SQL Server）
--  在 trae 库中执行一次即可；已存在的表不会被删改，只补缺失的列/索引
-- ============================================================

-- ------------------------------------------------------------
-- 1. 注册表 t_regist（与既有站点同表，字段保持一致）
-- ------------------------------------------------------------
IF OBJECT_ID(N'dbo.t_regist', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.t_regist (
        id          INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        uname       NVARCHAR(40)  NOT NULL,
        company     NVARCHAR(80)  NOT NULL,
        contact     NVARCHAR(80)  NOT NULL,
        source      NVARCHAR(40)  NULL,
        tools       NVARCHAR(120) NULL,
        created_at  DATETIME      NOT NULL CONSTRAINT DF_t_regist_ct DEFAULT (GETDATE())
    );
    PRINT '已创建表 t_regist';
END
ELSE
    PRINT '表 t_regist 已存在，跳过';

-- 联系方式索引：查重与后台检索都要用
IF OBJECT_ID(N'dbo.t_regist', N'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_t_regist_contact' AND object_id = OBJECT_ID(N'dbo.t_regist'))
BEGIN
    CREATE INDEX IX_t_regist_contact ON dbo.t_regist(contact);
    PRINT '已创建索引 IX_t_regist_contact';
END

-- 老表若缺 created_at / tools，这里补上（避免插入报错）
IF COL_LENGTH('dbo.t_regist', 'created_at') IS NULL
    ALTER TABLE dbo.t_regist ADD created_at DATETIME NOT NULL CONSTRAINT DF_t_regist_ct2 DEFAULT (GETDATE());
IF COL_LENGTH('dbo.t_regist', 'tools') IS NULL
    ALTER TABLE dbo.t_regist ADD tools NVARCHAR(120) NULL;
IF COL_LENGTH('dbo.t_regist', 'source') IS NULL
    ALTER TABLE dbo.t_regist ADD source NVARCHAR(40) NULL;
IF COL_LENGTH('dbo.t_regist', 'company') IS NULL
    ALTER TABLE dbo.t_regist ADD company NVARCHAR(80) NULL;


-- ------------------------------------------------------------
-- 2. 问题反馈表 t_feedback
-- ------------------------------------------------------------
IF OBJECT_ID(N'dbo.t_feedback', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.t_feedback (
        id            INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        uname         NVARCHAR(40)   NOT NULL,
        contact       NVARCHAR(80)   NOT NULL,
        problem_type  NVARCHAR(40)   NOT NULL,
        problem_desc  NVARCHAR(MAX)  NOT NULL,
        urgency       NVARCHAR(20)   NULL,
        version       NVARCHAR(40)   NULL,
        tools         NVARCHAR(120)  NULL,
        created_at    DATETIME       NOT NULL CONSTRAINT DF_t_feedback_ct DEFAULT (GETDATE())
    );
    PRINT '已创建表 t_feedback';
END
ELSE
    PRINT '表 t_feedback 已存在，跳过';

IF OBJECT_ID(N'dbo.t_feedback', N'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_t_feedback_created' AND object_id = OBJECT_ID(N'dbo.t_feedback'))
BEGIN
    CREATE INDEX IX_t_feedback_created ON dbo.t_feedback(created_at DESC);
    PRINT '已创建索引 IX_t_feedback_created';
END


-- ------------------------------------------------------------
-- 3. 备注：反馈表字段与 feedback_save.asp 一一对应
--    problem_desc 用 NVARCHAR(MAX)，客户长描述不会被截断
-- ------------------------------------------------------------

-- 常用查询（后台巡检用）
-- 最近 7 天的注册：
--   SELECT CONVERT(date, created_at) AS 日期, COUNT(*) AS 人数
--   FROM dbo.t_regist WHERE created_at >= DATEADD(day,-7,GETDATE())
--   GROUP BY CONVERT(date, created_at) ORDER BY 日期 DESC;
-- 待处理的紧急反馈：
--   SELECT TOP 50 uname, contact, problem_type, urgency, created_at
--   FROM dbo.t_feedback WHERE urgency = N'紧急' ORDER BY created_at DESC;
