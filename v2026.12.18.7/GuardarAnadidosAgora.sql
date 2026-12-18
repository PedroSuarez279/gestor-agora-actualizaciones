SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @template int = ?, @required int = ?, @options xml = CONVERT(xml, ?);
DECLARE @mode int, @preparation int;
DECLARE @selected table (Id int PRIMARY KEY, Position int NOT NULL);
CREATE TABLE #targets (Id int PRIMARY KEY, FormatLabel nvarchar(10) NOT NULL, MaxAddins int NOT NULL);
CREATE TABLE #created (Id int NOT NULL, CupId int NOT NULL);
DECLARE @priced table (Id int PRIMARY KEY, Amount decimal(18,3) NOT NULL);
DECLARE @priceChanges table (FormatId int, TariffId int, Previous decimal(18,3), CurrentPrice decimal(18,3), HadRow bit, UpdatedAt datetime2);
INSERT @selected SELECT n.value('(@id)[1]', 'int'), n.value('(@position)[1]', 'int')
FROM @options.nodes('/options/option') AS selected(n);
INSERT #targets SELECT n.value('(@id)[1]', 'int'), N'Copa', 1 FROM @options.nodes('/options/cup') AS cups(n)
UNION ALL SELECT n.value('(@id)[1]', 'int'), N'Botella', 10 FROM @options.nodes('/options/bottle') AS bottles(n);

IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51030, 'La versión de esquema de Ágora no coincide con la verificada.', 1;
IF @required NOT IN (0, 1) OR NOT EXISTS (SELECT 1 FROM #targets)
    THROW 51031, 'Selecciona al menos una copa o botella.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF EXISTS (
        SELECT 1 FROM #targets cup WHERE NOT EXISTS (
            SELECT 1 FROM dbo.SaleFormat f WITH (UPDLOCK, HOLDLOCK)
            JOIN dbo.Product p ON p.Id = f.ProductId
            WHERE f.Id = cup.Id AND f.DeletionDate IS NULL AND p.DeletionDate IS NULL
              AND f.SaleableAsMain = 1 AND (UPPER(LTRIM(RTRIM(f.StyleText))) = UPPER(cup.FormatLabel) OR UPPER(f.Name) LIKE N'% · ' + UPPER(cup.FormatLabel))
        )
    ) THROW 51032, 'Algún formato de copa o botella ya no está disponible.', 1;

    SET @mode=0; SET @preparation=0;
    SELECT @mode = r.AdditionMode, @preparation = r.UsePreparationType
    FROM dbo.AddinRole r JOIN dbo.SaleFormat f ON f.Id = r.SaleFormatId AND f.DeletionDate IS NULL
    JOIN dbo.Product p ON p.Id = f.ProductId AND p.DeletionDate IS NULL
    WHERE r.Id = @template;
    IF EXISTS (SELECT 1 FROM #targets cup WHERE NOT EXISTS
        (SELECT 1 FROM dbo.AddinRole r WHERE r.SaleFormatId = cup.Id AND UPPER(r.Name) = N'REFRESCOS'))
        AND (@mode IS NULL OR @preparation IS NULL OR NOT EXISTS (SELECT 1 FROM @selected))
        THROW 51033, 'Los formatos nuevos requieren un grupo de referencia y al menos un refresco.', 1;
    IF EXISTS (
        SELECT 1 FROM @selected s
        LEFT JOIN dbo.SaleFormat f ON f.Id = s.Id AND f.DeletionDate IS NULL
        LEFT JOIN dbo.Product p ON p.Id = f.ProductId AND p.DeletionDate IS NULL
        WHERE p.Id IS NULL OR EXISTS (SELECT 1 FROM #targets cup JOIN dbo.SaleFormat cf ON cf.Id = cup.Id WHERE cf.ProductId = f.ProductId)
    ) THROW 51034, 'Algún refresco ya no está disponible o pertenece al mismo producto que la copa.', 1;

    DECLARE @columns nvarchar(max)=N'', @values nvarchar(max)=N'';
    IF COL_LENGTH(N'dbo.AddinRole',N'StyleText') IS NOT NULL
    BEGIN
        SET @columns += N',StyleText,StyleBackColor,StyleImageId';
        SET @values += N',N''Refrescos'',N''0xFFBACDE2'',''00000000-0000-0000-0000-000000000000''';
    END;
    IF COL_LENGTH(N'dbo.AddinRole',N'AllowRepeat') IS NOT NULL
    BEGIN
        SET @columns += N',AllowRepeat';
        SET @values += N',0';
    END;
    DECLARE @insert nvarchar(max)=N'
    INSERT dbo.AddinRole (Name,MaxAddins,MinAddins,AdditionMode,UsePreparationType,SaleFormatId,AddinRoleIndex'+@columns+N')
    OUTPUT inserted.Id,inserted.SaleFormatId INTO #created
    SELECT N''Refrescos'',cup.MaxAddins,CASE WHEN cup.FormatLabel=N''Botella'' THEN 1 ELSE @min END,@mode,@prep,cup.Id,
           (SELECT COALESCE(MAX(g.AddinRoleIndex),-1)+1 FROM dbo.AddinRole g WHERE g.SaleFormatId=cup.Id)'+@values+N'
    FROM #targets cup WHERE NOT EXISTS (SELECT 1 FROM dbo.AddinRole g WHERE g.SaleFormatId=cup.Id AND UPPER(g.Name)=N''REFRESCOS'');';
    EXEC sys.sp_executesql @insert,N'@min int,@mode int,@prep int',@min=@required,@mode=@mode,@prep=@preparation;

    INSERT dbo.AddinRoleAddin (AddinRoleId, AddinId, AddinIndex)
    SELECT g.Id,s.Id,
        (SELECT COALESCE(MAX(a.AddinIndex),-1)+1 FROM dbo.AddinRoleAddin a WHERE a.AddinRoleId=g.Id)
        + ROW_NUMBER() OVER(PARTITION BY g.Id ORDER BY s.Position)-1
    FROM #targets cup JOIN dbo.AddinRole g ON g.SaleFormatId=cup.Id AND UPPER(g.Name)=N'REFRESCOS'
    CROSS JOIN @selected s
    WHERE NOT EXISTS (SELECT 1 FROM dbo.AddinRoleAddin a WHERE a.AddinRoleId=g.Id AND a.AddinId=s.Id);

    INSERT @priced (Id, Amount)
    SELECT DISTINCT f.Id, CASE WHEN CONCAT(p.Name,N' ',f.Name,N' ',f.StyleText) COLLATE Latin1_General_CI_AI LIKE N'%monster%'
          OR CONCAT(p.Name,N' ',f.Name,N' ',f.StyleText) COLLATE Latin1_General_CI_AI LIKE N'%monter%'
          THEN 1 ELSE 0 END
    FROM #targets cup JOIN dbo.AddinRole g ON g.SaleFormatId = cup.Id AND UPPER(g.Name) = N'REFRESCOS'
    JOIN dbo.AddinRoleAddin a ON a.AddinRoleId = g.Id
    JOIN dbo.SaleFormat f ON f.Id = a.AddinId AND f.DeletionDate IS NULL
    JOIN dbo.Product p ON p.Id = f.ProductId AND p.DeletionDate IS NULL;

    UPDATE f SET SaleableAsAddin = 1 FROM dbo.SaleFormat f JOIN @priced s ON f.Id = s.Id
    WHERE f.SaleableAsAddin = 0;
    UPDATE fp SET Addin = s.Amount, UpdatedAt = SYSUTCDATETIME()
    OUTPUT inserted.SaleFormatId, inserted.PriceListId, deleted.Addin, inserted.Addin, 1, inserted.UpdatedAt INTO @priceChanges
    FROM dbo.SaleFormatPrice fp JOIN @priced s ON fp.SaleFormatId = s.Id
    JOIN dbo.PriceList p ON p.Id = fp.PriceListId AND p.DeletionDate IS NULL
    WHERE fp.Addin IS NULL OR fp.Addin <> s.Amount;
    INSERT dbo.SaleFormatPrice (PriceListId, SaleFormatId, Addin, MenuItem, UpdatedAt)
    OUTPUT inserted.SaleFormatId, inserted.PriceListId, NULL, inserted.Addin, 0, inserted.UpdatedAt INTO @priceChanges
    SELECT p.Id, s.Id, s.Amount, 0, SYSUTCDATETIME()
    FROM @priced s CROSS JOIN dbo.PriceList p WHERE p.DeletionDate IS NULL
      AND NOT EXISTS (SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.PriceListId = p.Id AND fp.SaleFormatId = s.Id);

    UPDATE g SET MinAddins=CASE WHEN cup.FormatLabel=N'Botella' THEN 1 ELSE @required END, MaxAddins=cup.MaxAddins
    FROM dbo.AddinRole g JOIN #targets cup ON cup.Id=g.SaleFormatId
    WHERE UPPER(g.Name)=N'REFRESCOS';
    UPDATE f SET AskForAddins = 1 FROM dbo.SaleFormat f JOIN #targets cup ON cup.Id=f.Id;
    COMMIT TRANSACTION;
    SELECT (SELECT Id, CupId FROM #created FOR JSON PATH) AS Groups,
           (SELECT c.FormatId, c.TariffId, f.Name AS Format, p.Name AS Tariff, c.Previous, c.CurrentPrice, c.HadRow,
                   CONVERT(nvarchar(33), c.UpdatedAt, 126) AS UpdatedAt
            FROM @priceChanges c JOIN dbo.SaleFormat f ON f.Id=c.FormatId JOIN dbo.PriceList p ON p.Id=c.TariffId
            FOR JSON PATH, INCLUDE_NULL_VALUES) AS PriceChanges
    FOR JSON PATH, WITHOUT_ARRAY_WRAPPER;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
