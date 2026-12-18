SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @change xml = CONVERT(xml, ?);
DECLARE @id int = @change.value('(/change/@id)[1]', 'int'),
        @profile int = @change.value('(/change/@profile)[1]', 'int'),
        @previousProfile int = @change.value('(/change/@previousProfile)[1]', 'int'),
        @all bit = @change.value('(/change/@all)[1]', 'bit'),
        @previousAll bit = @change.value('(/change/@previousAll)[1]', 'bit'),
        @action varchar(12) = @change.value('(/change/@action)[1]', 'varchar(12)');
DECLARE @groups table (Id int PRIMARY KEY);
DECLARE @previousGroups table (Id int PRIMARY KEY);
INSERT @groups SELECT g.n.value('(@id)[1]', 'int') FROM @change.nodes('/change/group') g(n);
INSERT @previousGroups SELECT g.n.value('(@id)[1]', 'int') FROM @change.nodes('/change/previous') g(n);
IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51082, 'El esquema de Ágora no coincide con el verificado.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF NOT EXISTS (SELECT 1 FROM dbo.[User] WITH (UPDLOCK, HOLDLOCK)
                   WHERE Id=@id AND ProfileId=@previousProfile AND DeletionDate IS NULL)
        THROW 51083, 'La cuenta ha cambiado. Actualiza la lista y vuelve a intentarlo.', 1;

    IF @action IN ('profile','disable')
       AND EXISTS (SELECT 1 FROM dbo.UserProfile WHERE Id=@previousProfile AND Name=N'Administrador')
       AND NOT EXISTS (SELECT 1 FROM dbo.[User] u JOIN dbo.UserProfile p ON p.Id=u.ProfileId
                       WHERE u.Id<>@id AND u.DeletionDate IS NULL AND p.DeletionDate IS NULL AND p.Name=N'Administrador'
                         AND NULLIF(u.WebAdminPassword,N'') IS NOT NULL)
        THROW 51084, 'Debe quedar otra cuenta Administrador con clave de Administración.', 1;

    IF @action='profile'
    BEGIN
        IF NOT EXISTS (SELECT 1 FROM dbo.UserProfile WHERE Id=@profile AND DeletionDate IS NULL)
            THROW 51081, 'El perfil ya no está activo.', 1;
        UPDATE dbo.[User] SET ProfileId=@profile WHERE Id=@id;
    END
    ELSE IF @action='disable'
        UPDATE dbo.[User] SET DeletionDate=SYSUTCDATETIME() WHERE Id=@id;
    ELSE IF @action='access'
    BEGIN
        IF EXISTS (SELECT 1 FROM dbo.[User] WHERE Id=@id AND ValidForAllPosGroups<>@previousAll)
           OR EXISTS (SELECT PosGroupId FROM dbo.UserPosGroups WHERE UserId=@id EXCEPT SELECT Id FROM @previousGroups)
           OR EXISTS (SELECT Id FROM @previousGroups EXCEPT SELECT PosGroupId FROM dbo.UserPosGroups WHERE UserId=@id)
            THROW 51085, 'Los accesos han cambiado. Actualiza la lista y vuelve a intentarlo.', 1;

        IF EXISTS (SELECT 1 FROM @groups g WHERE NOT EXISTS
                   (SELECT 1 FROM dbo.PosGroup pg WHERE pg.Id=g.Id AND pg.DeletionDate IS NULL))
            THROW 51086, 'Uno de los grupos de TPV ya no está activo.', 1;

        UPDATE dbo.[User] SET ValidForAllPosGroups=@all WHERE Id=@id;
        DELETE FROM dbo.UserPosGroups WHERE UserId=@id;
        IF @all=0 INSERT dbo.UserPosGroups (UserId,PosGroupId) SELECT @id, Id FROM @groups;
    END
    ELSE THROW 51087, 'Operación de usuario desconocida.', 1;

    COMMIT TRANSACTION;
    SELECT 1;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
