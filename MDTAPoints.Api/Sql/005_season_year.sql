-- State qualifier marks and head-to-head results belong to one season, July 1 through June 30.
-- Existing rows go to the season of the latest published tournament.
SET XACT_ABORT ON;
BEGIN TRANSACTION;

IF COL_LENGTH(N'dbo.StudentQualifications', N'SeasonYear') IS NULL
BEGIN
    ALTER TABLE dbo.StudentQualifications ADD SeasonYear int NOT NULL
        CONSTRAINT DF_StudentQualifications_SeasonYear DEFAULT YEAR(DATEADD(month, -6, SYSUTCDATETIME()));
    EXEC(N'
    UPDATE dbo.StudentQualifications
    SET SeasonYear = latest.SeasonYear
    FROM (SELECT YEAR(DATEADD(month, -6, MAX(StartDate))) AS SeasonYear FROM dbo.Tournaments WHERE Status = N''Published'') latest
    WHERE latest.SeasonYear IS NOT NULL;
    ALTER TABLE dbo.StudentQualifications DROP CONSTRAINT PK_StudentQualifications;
    ALTER TABLE dbo.StudentQualifications ADD CONSTRAINT PK_StudentQualifications PRIMARY KEY (StudentId, SeasonYear, EventKind);
    ');
END;

IF COL_LENGTH(N'dbo.HeadToHead', N'SeasonYear') IS NULL
BEGIN
    ALTER TABLE dbo.HeadToHead ADD SeasonYear int NOT NULL
        CONSTRAINT DF_HeadToHead_SeasonYear DEFAULT YEAR(DATEADD(month, -6, SYSUTCDATETIME()));
    EXEC(N'
    UPDATE dbo.HeadToHead
    SET SeasonYear = latest.SeasonYear
    FROM (SELECT YEAR(DATEADD(month, -6, MAX(StartDate))) AS SeasonYear FROM dbo.Tournaments WHERE Status = N''Published'') latest
    WHERE latest.SeasonYear IS NOT NULL;
    ALTER TABLE dbo.HeadToHead DROP CONSTRAINT PK_HeadToHead;
    ALTER TABLE dbo.HeadToHead ADD CONSTRAINT PK_HeadToHead PRIMARY KEY (SeasonYear, WinnerStudentId, LoserStudentId);
    ');
END;

COMMIT TRANSACTION;
