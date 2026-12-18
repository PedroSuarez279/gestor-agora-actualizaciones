SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @data xml = CONVERT(xml,?), @count int;
IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51120, 'Versión de esquema sin verificar.', 1;
DECLARE @wanted table (ProductId int, Label nvarchar(100), PRIMARY KEY(ProductId,Label));
INSERT @wanted
SELECT n.value('(@id)[1]','int'),n.value('(@label)[1]','nvarchar(100)')
FROM @data.nodes('/formats/item') AS x(n);
DECLARE @move table (ProductId int PRIMARY KEY, CategoryName nvarchar(120));
INSERT @move
SELECT n.value('(@id)[1]','int'),n.value('(@category)[1]','nvarchar(120)')
FROM @data.nodes('/formats/move') AS x(n);
DECLARE @source table (ProductId int PRIMARY KEY, FormatId int);
DECLARE @inserted table (Id int, ProductId int);
BEGIN TRY
    BEGIN TRANSACTION;
    INSERT @source
    SELECT f.ProductId,MAX(f.Id)
    FROM dbo.SaleFormat f WITH (UPDLOCK,HOLDLOCK)
    JOIN dbo.Product p ON p.Id=f.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL
    WHERE f.DeletionDate IS NULL AND f.SaleableAsMain=1 AND EXISTS (SELECT 1 FROM @wanted w WHERE w.ProductId=f.ProductId)
    GROUP BY f.ProductId HAVING COUNT(*)=1;
    IF EXISTS (SELECT 1 FROM @wanted w WHERE NOT EXISTS(SELECT 1 FROM @source s WHERE s.ProductId=w.ProductId))
        THROW 51121, 'Uno de los productos ya no tiene un formato vendible único. Actualiza los datos.', 1;
    DELETE w FROM @wanted w JOIN @move m ON m.ProductId=w.ProductId
    JOIN @source s ON s.ProductId=w.ProductId
    JOIN dbo.SaleFormat f ON f.Id=s.FormatId
    JOIN dbo.Product p ON p.Id=w.ProductId
    WHERE w.Label=N'Copa' AND f.Name=p.Name + N' · Copa';
    IF EXISTS (
        SELECT 1 FROM @wanted w JOIN dbo.Product p ON p.Id=w.ProductId JOIN dbo.SaleFormat f
        ON f.Name=p.Name + N' · ' + w.Label AND f.DeletionDate IS NULL
    )
        THROW 51122, 'Ya existe un formato con uno de los nombres propuestos.', 1;

    INSERT dbo.SaleFormat (Name, ProductId, SaleableAsMain, SaleableAsAddin, Ratio, IsBase, AskForAddins,
        DocumentText, PreparationText, Priority, StyleText, StyleBackColor, StyleImageId)
    OUTPUT inserted.Id,inserted.ProductId INTO @inserted
    SELECT p.Name + N' · ' + w.Label,w.ProductId,1,0,1,0,1,
        p.Name + N' · ' + w.Label,p.Name + N' · ' + w.Label,
        ROW_NUMBER() OVER(PARTITION BY w.ProductId ORDER BY w.Label),w.Label,original.StyleBackColor,original.StyleImageId
    FROM @wanted w JOIN dbo.Product p ON p.Id=w.ProductId
    JOIN @source src ON src.ProductId=w.ProductId JOIN dbo.SaleFormat original ON original.Id=src.FormatId;

    INSERT dbo.SaleFormatPrice (PriceListId, Main, MenuItem, UpdatedAt, SaleFormatId)
    SELECT pl.Id, CASE WHEN m.ProductId IS NULL OR dest.StyleText=N'Copa' THEN fp.Main END, COALESCE(fp.MenuItem,0),SYSUTCDATETIME(), i.Id
    FROM @inserted i JOIN @source src ON src.ProductId=i.ProductId
    JOIN dbo.SaleFormat dest ON dest.Id=i.Id LEFT JOIN @move m ON m.ProductId=i.ProductId
    CROSS JOIN dbo.PriceList pl
    LEFT JOIN dbo.SaleFormatPrice fp ON fp.SaleFormatId=src.FormatId AND fp.PriceListId=pl.Id
    WHERE pl.DeletionDate IS NULL;

    UPDATE f SET SaleableAsMain=0 FROM dbo.SaleFormat f JOIN @source s ON s.FormatId=f.Id
    LEFT JOIN @move m ON m.ProductId=s.ProductId
    WHERE m.ProductId IS NULL OR f.Name NOT LIKE N'% · Copa';
    IF @data.exist('/formats[@organize="1"]')=1 OR EXISTS (SELECT 1 FROM @move)
    BEGIN
        DECLARE @combined int, @image uniqueidentifier='00000000-0000-0000-0000-000000000000';
        SELECT @combined=MIN(Id) FROM dbo.Category WITH (UPDLOCK,HOLDLOCK)
        WHERE Name=N'COMBINADOS' AND DeletionDate IS NULL HAVING COUNT(*)=1;
        IF @combined IS NULL
            THROW 51123, 'Debe existir una categoría activa única llamada COMBINADOS.', 1;
        DECLARE @categories table (Name nvarchar(120) PRIMARY KEY);
        INSERT @categories VALUES (N'WHISKYS'),(N'RONES'),(N'GINEBRAS'),(N'TEQUILAS'),(N'VODKAS'),(N'MEZCALES'),(N'LICORES Y BRANDIS');
        INSERT @categories SELECT DISTINCT m.CategoryName FROM @move m WHERE NOT EXISTS (SELECT 1 FROM @categories c WHERE c.Name=m.CategoryName);

        IF EXISTS (
            SELECT 1 FROM dbo.Category c JOIN @categories k ON k.Name=c.Name
            LEFT JOIN dbo.Category parent ON parent.Id=c.ParentCategoryId
            WHERE c.DeletionDate IS NULL AND c.ParentCategoryId IS NOT NULL AND c.ParentCategoryId<>@combined
              AND ISNULL(parent.Name,N'')<>N'BEBIDAS'
        )
            THROW 51124, 'Una subcategoría de destilados pertenece a un grupo distinto de BEBIDAS.', 1;

        UPDATE c SET ParentCategoryId=@combined
        FROM dbo.Category c JOIN @categories k ON k.Name=c.Name
        WHERE c.DeletionDate IS NULL AND ISNULL(c.ParentCategoryId,0)<>@combined
          AND NOT EXISTS(SELECT 1 FROM dbo.Category target WHERE target.Id=@combined AND target.ParentCategoryId=c.Id);
        IF EXISTS (SELECT 1 FROM dbo.Category c JOIN @categories k ON k.Name=c.Name
                   WHERE c.DeletionDate IS NULL AND ISNULL(c.ParentCategoryId,0)<>@combined)
            THROW 51125, 'No se puede mover una categoría debajo de una de sus propias subcategorías.', 1;

        INSERT dbo.Category(Name,StyleText,StyleBackColor,StyleImageId,ParentCategoryId,
            ShowInPos,ShowInMenuConfiguration,ValidForAllPosGroups,ValidForAllSaleCenters)
        SELECT m.Name,m.Name,N'0xFFFFFFFF',@image,@combined,1,1,1,1
        FROM @categories m WHERE NOT EXISTS (SELECT 1 FROM dbo.Category c WHERE c.Name=m.Name AND c.DeletionDate IS NULL);
        INSERT dbo.ProductCategory(ProductId,CategoryId)
        SELECT m.ProductId,c.Id FROM @move m JOIN dbo.Category c ON c.Name=m.CategoryName AND c.ParentCategoryId=@combined AND c.DeletionDate IS NULL
        WHERE NOT EXISTS(SELECT 1 FROM dbo.ProductCategory pc WHERE pc.ProductId=m.ProductId AND pc.CategoryId=c.Id);
        DELETE pc FROM dbo.ProductCategory pc JOIN @move m ON m.ProductId=pc.ProductId WHERE pc.CategoryId=@combined;
    END;
    IF @data.exist('/formats[@organize="1"]')=1 SELECT @count=COUNT(*) FROM @move;
    ELSE SELECT @count=COUNT(*) FROM @source;
    COMMIT TRANSACTION;
    SELECT @count;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
