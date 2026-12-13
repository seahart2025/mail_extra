-- ============================================================
--  MailToSheet Collector 站点数据库脚本（SQL Server）
--  与现有库结构一致：t_regist / t_feedback
--
--  说明：脚本对「已存在的表」只补索引，不动结构、不加多余列。
--        新建分支里用的是推荐类型（nvarchar），比现有表的 varchar 更稳。
-- ============================================================

-- ------------------------------------------------------------
-- 1. 注册表 t_regist
--    实际结构：id / uname / company / contact / source / reg_time / tools
-- ------------------------------------------------------------
IF OBJECT_ID(N'dbo.t_regist', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.t_regist (
        id        INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        uname     NVARCHAR(50)  NOT NULL,
        company   NVARCHAR(500) NOT NULL,
        contact   NVARCHAR(50)  NOT NULL,
        source    NVARCHAR(200) NOT NULL,
        reg_time  DATETIME      NULL,
        tools     NVARCHAR(50)  NULL
    );
    PRINT '已创建表 t_regist';
END
ELSE
    PRINT '表 t_regist 已存在，跳过建表';

-- 联系方式索引：查重与后台检索都要用
IF OBJECT_ID(N'dbo.t_regist', N'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.indexes
                   WHERE name = N'IX_t_regist_contact'
                     AND object_id = OBJECT_ID(N'dbo.t_regist'))
BEGIN
    CREATE INDEX IX_t_regist_contact ON dbo.t_regist(contact);
    PRINT '已创建索引 IX_t_regist_contact';
END

-- 只在缺列时补，且补的是现有结构里的列名（reg_time，不是 created_at）
IF OBJECT_ID(N'dbo.t_regist', N'U') IS NOT NULL AND COL_LENGTH('dbo.t_regist', 'reg_time') IS NULL
    ALTER TABLE dbo.t_regist ADD reg_time DATETIME NULL;
IF OBJECT_ID(N'dbo.t_regist', N'U') IS NOT NULL AND COL_LENGTH('dbo.t_regist', 'tools') IS NULL
    ALTER TABLE dbo.t_regist ADD tools NVARCHAR(50) NULL;


-- ------------------------------------------------------------
-- 2. 问题反馈表 t_feedback
--    实际结构：id / uname / contact / problem_type / problem_desc / feedback_time / tools
--    注意：现有库的 problem_desc 是 text、uname/contact/problem_type 是 varchar，
--          程序按这些列名写入，不依赖多余列；紧急程度与版本号拼在 problem_desc 前缀里。
-- ------------------------------------------------------------
IF OBJECT_ID(N'dbo.t_feedback', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.t_feedback (
        id            INT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        uname         NVARCHAR(50)   NOT NULL,
        contact       NVARCHAR(50)   NOT NULL,
        problem_type  NVARCHAR(50)   NOT NULL,
        problem_desc  NVARCHAR(MAX)  NOT NULL,
        feedback_time DATETIME       NULL,
        tools         NVARCHAR(50)   NULL
    );
    PRINT '已创建表 t_feedback';
END
ELSE
    PRINT '表 t_feedback 已存在，跳过建表';

IF OBJECT_ID(N'dbo.t_feedback', N'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM sys.indexes
                   WHERE name = N'IX_t_feedback_time'
                     AND object_id = OBJECT_ID(N'dbo.t_feedback'))
BEGIN
    CREATE INDEX IX_t_feedback_time ON dbo.t_feedback(feedback_time DESC);
    PRINT '已创建索引 IX_t_feedback_time';
END

IF OBJECT_ID(N'dbo.t_feedback', N'U') IS NOT NULL AND COL_LENGTH('dbo.t_feedback', 'feedback_time') IS NULL
    ALTER TABLE dbo.t_feedback ADD feedback_time DATETIME NULL;
IF OBJECT_ID(N'dbo.t_feedback', N'U') IS NOT NULL AND COL_LENGTH('dbo.t_feedback', 'tools') IS NULL
    ALTER TABLE dbo.t_feedback ADD tools NVARCHAR(50) NULL;


-- ------------------------------------------------------------
-- 3. 可选优化（现有表也能用，但建议找时间改）
--    varchar 列存中文，依赖数据库排序规则的代码页；
--    若服务器不是中文排序规则，姓名与问题类型会变成问号。
--    想彻底避免，执行下面两条（会重建表，数据先备份）：
--
--    ALTER TABLE dbo.t_feedback ALTER COLUMN uname        NVARCHAR(50) NOT NULL;
--    ALTER TABLE dbo.t_feedback ALTER COLUMN contact      NVARCHAR(50) NOT NULL;
--    ALTER TABLE dbo.t_feedback ALTER COLUMN problem_type NVARCHAR(50) NOT NULL;
--    ALTER TABLE dbo.t_feedback ALTER COLUMN problem_desc NVARCHAR(MAX) NOT NULL;
-- ------------------------------------------------------------

-- 后台巡检常用查询
-- 最近 7 天注册：
--   SELECT CONVERT(date, reg_time) AS 日期, COUNT(*) AS 人数
--   FROM dbo.t_regist WHERE reg_time >= DATEADD(day,-7,GETDATE())
--   GROUP BY CONVERT(date, reg_time) ORDER BY 日期 DESC;
-- 最近反馈：
--   SELECT TOP 50 uname, contact, problem_type, feedback_time, LEFT(problem_desc, 60) AS 摘要
--   FROM dbo.t_feedback ORDER BY feedback_time DESC;
-- 只看紧急（靠前缀识别）：
--   SELECT TOP 50 uname, contact, problem_type, feedback_time, problem_desc
--   FROM dbo.t_feedback WHERE problem_desc LIKE N'【紧急】%' ORDER BY feedback_time DESC;
