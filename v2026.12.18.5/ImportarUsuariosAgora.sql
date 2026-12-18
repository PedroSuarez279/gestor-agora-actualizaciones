SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @payload xml = CONVERT(xml, ?);
CREATE TABLE #created (Id int, Name nvarchar(120), ProfileId int);
DECLARE @schemaVersion nvarchar(80);
SELECT TOP (1) @schemaVersion=version FROM dbo.DBVersion WHERE version IS NOT NULL
ORDER BY TRY_CONVERT(int,PARSENAME(version,3)) DESC,
         TRY_CONVERT(int,PARSENAME(version,2)) DESC,
         TRY_CONVERT(int,PARSENAME(version,1)) DESC;
IF ISNULL(@schemaVersion,N'') NOT IN (N'873.0.0',N'910.0.0')
    THROW 51080, 'La importación de usuarios requiere un esquema de Ágora 873.0.0 o 910.0.0.', 1;

CREATE TABLE #users (Name nvarchar(120) COLLATE DATABASE_DEFAULT PRIMARY KEY, ProfileId int NOT NULL,
                      Pos nvarchar(12) NOT NULL, Mobile nvarchar(12) NOT NULL, Admin nvarchar(30) NOT NULL);
INSERT #users
SELECT n.value('(@Name)[1]', 'nvarchar(120)'), n.value('(@ProfileId)[1]', 'int'),
       n.value('(@Pos)[1]', 'nvarchar(12)'), n.value('(@Mobile)[1]', 'nvarchar(12)'), n.value('(@Admin)[1]', 'nvarchar(30)')
FROM @payload.nodes('/users/user') items(n);

BEGIN TRY
    BEGIN TRANSACTION;
    IF EXISTS (SELECT 1 FROM #users u WHERE NOT EXISTS
        (SELECT 1 FROM dbo.UserProfile p WHERE p.Id=u.ProfileId AND p.DeletionDate IS NULL))
        THROW 51081, 'Uno de los perfiles ha dejado de estar activo.', 1;

    DECLARE @hasDashboard bit=CASE WHEN COL_LENGTH(N'dbo.User',N'FavoriteDashboardId') IS NULL THEN 0 ELSE 1 END;
    DECLARE @insert nvarchar(max)=N'INSERT dbo.[User] (
        Name, Password, SmartphonePassword, WebAdminPassword, CardNumber, CardNumber2,
        ShowInPos, ShowInClockings, IsTrainee, SocialSecurityNumber, Nif, Telephone, Email,
        Priority, IsDeliveryPerson, UseDeliveryPlatform, AssignOrderUrl, UnassignOrderUrl,
        FullName, CompanyName, CompanyCif, CompanyCCC, UseCompanyInfoInClockingReports,
        Street, City, Region, ZipCode, ProfileId, StyleText, StyleBackColor, StyleImageId,
        ValidForAllPosGroups' + CASE WHEN @hasDashboard=1 THEN N', FavoriteDashboardId' ELSE N'' END + N'
    )
    OUTPUT inserted.Id, inserted.Name, inserted.ProfileId INTO #created
    SELECT u.Name, u.Pos, u.Mobile, u.Admin, N'''', N'''',
           CASE WHEN u.Pos <> N'''' THEN 1 ELSE 0 END, 0, 0, N'''', N'''', N'''', N'''',
           0, 0, 0, N'''', N'''',
           u.Name, N'''', N'''', N'''', 0,
           N'''', N'''', N'''', N'''', u.ProfileId, LEFT(u.Name, 100), N''0xFFEBEDEF'',
           ''00000000-0000-0000-0000-000000000000'', 1' + CASE WHEN @hasDashboard=1 THEN N', 0' ELSE N'' END + N'
    FROM #users u
    WHERE NOT EXISTS (
        SELECT 1 FROM dbo.[User] existing WITH (UPDLOCK, HOLDLOCK)
        WHERE existing.Name = u.Name AND existing.DeletionDate IS NULL
    );';
    EXEC sys.sp_executesql @insert;

    COMMIT TRANSACTION;
    SELECT Id, Name, ProfileId FROM #created ORDER BY Id FOR JSON PATH;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
