SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @request xml=CONVERT(xml,?);
DECLARE @products table (Id int PRIMARY KEY);
DECLARE @wanted table (Label nvarchar(10) PRIMARY KEY, Priority int NOT NULL);
DECLARE @formats table (Id int PRIMARY KEY, ProductId int, Label nvarchar(10), IsBase bit, Sellable bit);
DECLARE @created table (Id int PRIMARY KEY, ProductId int, Label nvarchar(10));
DECLARE @copySource table (ProductId int PRIMARY KEY, FormatId int NOT NULL);
INSERT @products SELECT n.value('(@id)[1]','int') FROM @request.nodes('/spirits/product') x(n);
INSERT @wanted
SELECT n.value('(@label)[1]','nvarchar(10)'),n.value('(@priority)[1]','int')
FROM @request.nodes('/spirits/format') x(n);

IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51120, 'Versión de esquema sin verificar.', 1;
IF NOT EXISTS (SELECT 1 FROM @products) OR NOT EXISTS (SELECT 1 FROM @wanted)
    OR EXISTS (SELECT 1 FROM @wanted WHERE Label NOT IN (N'Chupito',N'Copa',N'Botella'))
    THROW 51126, 'Selecciona los combinados y sus formatos.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF EXISTS (SELECT 1 FROM @products t WHERE NOT EXISTS (
        SELECT 1 FROM dbo.Product p WITH (UPDLOCK,HOLDLOCK)
        JOIN dbo.ProductCategory pc ON pc.ProductId=p.Id
        JOIN dbo.Category c ON c.Id=pc.CategoryId AND c.DeletionDate IS NULL
        LEFT JOIN dbo.Category parent ON parent.Id=c.ParentCategoryId AND parent.DeletionDate IS NULL
        WHERE p.Id=t.Id AND p.DeletionDate IS NULL AND p.Type=N'P'
          AND (c.Name=N'COMBINADOS' OR parent.Name=N'COMBINADOS')
    ))
        THROW 51127, 'Algún producto ya no pertenece a COMBINADOS. Vuelve a cargar la lista.', 1;

    INSERT @formats
    SELECT f.Id,f.ProductId,labels.Label,f.IsBase,f.SaleableAsMain
    FROM @products t JOIN dbo.SaleFormat f WITH (UPDLOCK,HOLDLOCK) ON f.ProductId=t.Id AND f.DeletionDate IS NULL
    JOIN dbo.Product p ON p.Id=f.ProductId
    OUTER APPLY (
        SELECT TOP (1) k.Label
        FROM (VALUES(N'Chupito'),(N'Copa'),(N'Botella')) k(Label)
        WHERE f.StyleText=k.Label OR f.Name=k.Label OR f.Name=p.Name+N' · '+k.Label
        ORDER BY CASE WHEN f.Name=p.Name+N' · '+k.Label THEN 0 ELSE 1 END,k.Label
    ) labels;

    IF EXISTS (SELECT 1 FROM @products t WHERE NOT EXISTS (SELECT 1 FROM @formats f WHERE f.ProductId=t.Id))
        THROW 51128, 'Algún combinado no tiene un formato de referencia.', 1;
    IF EXISTS (SELECT 1 FROM @formats WHERE Label IS NOT NULL GROUP BY ProductId,Label HAVING COUNT(*)>1)
        THROW 51129, 'Algún combinado tiene formatos duplicados. Revísalos en Ágora.', 1;

    INSERT @copySource
    SELECT t.Id,source.Id FROM @products t
    CROSS APPLY (
        SELECT TOP (1) f.Id FROM @formats f WHERE f.ProductId=t.Id
        ORDER BY CASE WHEN f.Label=N'Copa' THEN 0 WHEN f.IsBase=1 THEN 1 ELSE 2 END,f.Sellable DESC,f.Id
    ) source;

    INSERT dbo.SaleFormat (Name,ProductId,SaleableAsMain,SaleableAsAddin,Ratio,IsBase,AskForAddins,
        DocumentText,PreparationText,Priority,StyleText,StyleBackColor,StyleImageId)
    OUTPUT inserted.Id,inserted.ProductId,inserted.StyleText INTO @created
    SELECT p.Name+N' · '+w.Label,p.Id,1,0,1,0,0,p.Name+N' · '+w.Label,p.Name+N' · '+w.Label,
        w.Priority,w.Label,original.StyleBackColor,original.StyleImageId
    FROM @copySource s JOIN dbo.Product p ON p.Id=s.ProductId
    JOIN dbo.SaleFormat original ON original.Id=s.FormatId CROSS JOIN @wanted w
    WHERE NOT EXISTS (SELECT 1 FROM @formats f WHERE f.ProductId=p.Id AND f.Label=w.Label);

    INSERT dbo.SaleFormatPrice (PriceListId,Main,MenuItem,UpdatedAt,SaleFormatId)
    SELECT pl.Id,CASE WHEN n.Label=N'Copa' AND (original.IsBase=1 OR original.Label=N'Copa') THEN fp.Main END,
        COALESCE(fp.MenuItem,0),SYSUTCDATETIME(),n.Id
    FROM @created n JOIN @copySource s ON s.ProductId=n.ProductId
    JOIN @formats original ON original.Id=s.FormatId
    CROSS JOIN dbo.PriceList pl
    LEFT JOIN dbo.SaleFormatPrice fp ON fp.SaleFormatId=s.FormatId AND fp.PriceListId=pl.Id
    WHERE pl.DeletionDate IS NULL;

    UPDATE f SET SaleableAsMain=CASE WHEN w.Label IS NULL THEN 0 ELSE 1 END,
        StyleText=COALESCE(w.Label,f.StyleText),Priority=COALESCE(w.Priority,f.Priority)
    FROM dbo.SaleFormat f JOIN @formats old ON old.Id=f.Id
    LEFT JOIN @wanted w ON w.Label=old.Label
    WHERE old.IsBase=1 OR old.Label IS NOT NULL;

    COMMIT TRANSACTION;
    SELECT COUNT(*) FROM @products;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
