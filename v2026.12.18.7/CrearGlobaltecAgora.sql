SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @secret nvarchar(12) = ?, @profile int, @created int = 0;
DECLARE @schemaVersion nvarchar(80);
SELECT TOP (1) @schemaVersion = version FROM dbo.DBVersion
WHERE version IS NOT NULL
ORDER BY TRY_CONVERT(int,PARSENAME(version,3)) DESC,
         TRY_CONVERT(int,PARSENAME(version,2)) DESC,
         TRY_CONVERT(int,PARSENAME(version,1)) DESC;
IF ISNULL(@schemaVersion,N'') NOT IN (N'873.0.0', N'910.0.0')
    THROW 51060, 'El esquema de Ágora no coincide con el verificado.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF NOT EXISTS (SELECT 1 FROM dbo.[User] WITH (UPDLOCK, HOLDLOCK) WHERE LOWER(Name)=N'globaltec' AND DeletionDate IS NULL)
    BEGIN
        SELECT @profile=MIN(Id) FROM dbo.UserProfile
        WHERE DeletionDate IS NULL AND UPPER(Name)=N'ADMINISTRADOR' HAVING COUNT(*)=1;
        IF @profile IS NULL
            THROW 51061, 'Ágora debe tener un perfil activo único llamado Administrador.', 1;

        DECLARE @hasDashboard bit = CASE WHEN COL_LENGTH(N'dbo.User',N'FavoriteDashboardId') IS NULL THEN 0 ELSE 1 END;
        DECLARE @insert nvarchar(max) = N'INSERT dbo.[User] (
            Name, Password, SmartphonePassword, WebAdminPassword, CardNumber, CardNumber2,
            ShowInPos, ShowInClockings, IsTrainee, SocialSecurityNumber, Nif, Telephone, Email,
            Priority, IsDeliveryPerson, UseDeliveryPlatform, AssignOrderUrl, UnassignOrderUrl,
            FullName, CompanyName, CompanyCif, CompanyCCC, UseCompanyInfoInClockingReports,
            Street, City, Region, ZipCode, ProfileId, StyleText, StyleBackColor, StyleImageId,
            ValidForAllPosGroups' + CASE WHEN @hasDashboard=1 THEN N', FavoriteDashboardId' ELSE N'' END + N'
        )
        VALUES (
            N''Globaltec'', @secret, @secret, @secret, N'''', N'''',
            1, 0, 0, N'''', N'''', N'''', N'''',
            0, 0, 0, N'''', N'''',
            N''Globaltec'', N'''', N'''', N'''', 0,
            N'''', N'''', N'''', N'''', @profile, N''Globaltec'', N''0xFF0FF955'',
            ''00000000-0000-0000-0000-000000000000'', 1' + CASE WHEN @hasDashboard=1 THEN N', 0' ELSE N'' END + N'
        );';
        EXEC sys.sp_executesql @insert, N'@secret nvarchar(12), @profile int', @secret=@secret, @profile=@profile;
        SET @created=1;
    END
    COMMIT TRANSACTION;
    SELECT @created;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
