SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @product nvarchar(120) = ?, @family nvarchar(120) = ?,
        @category nvarchar(120) = ?, @parent nvarchar(120) = ?,
        @color nvarchar(10) = ?, @formats xml = CONVERT(xml, ?);
DECLARE @productId int, @familyId int, @parentId int, @categoryId int,
        @vatId int, @image uniqueidentifier = '00000000-0000-0000-0000-000000000000';
DECLARE @prepType nvarchar(100) = @formats.value('(/formats/@prepType)[1]', 'nvarchar(100)'),
        @prepOrder nvarchar(100) = @formats.value('(/formats/@prepOrder)[1]', 'nvarchar(100)'),
        @prepTypeId int, @prepOrderId int;
DECLARE @isMenu bit = @formats.exist('/formats[@menu="1"]');
DECLARE @menuGroups table (Position int PRIMARY KEY, Name nvarchar(120), CategoryId int, MaxItems int);
INSERT @menuGroups
SELECT n.value('(@index)[1]','int'), n.value('(@name)[1]','nvarchar(120)'),
       n.value('(@category)[1]','int'), n.value('(@max)[1]','int')
FROM @formats.nodes('/formats/group') AS x(n);
DECLARE @orders table (Name nvarchar(100) PRIMARY KEY, Priority int NOT NULL);
INSERT @orders VALUES (N'BEBIDAS', 0), (N'PRIMEROS', 1), (N'SEGUNDOS', 2), (N'TERCEROS', 3), (N'POSTRES', 4);
IF @prepType IS NULL OR @prepType = N'' OR NOT EXISTS (SELECT 1 FROM @orders WHERE Name = @prepOrder)
    THROW 51014, 'Revisa el tipo y el orden de preparación del producto.', 1;

DECLARE @schemaVersion nvarchar(80);
SELECT TOP (1) @schemaVersion = version FROM dbo.DBVersion
WHERE version IS NOT NULL
ORDER BY TRY_CONVERT(int,PARSENAME(version,3)) DESC,
         TRY_CONVERT(int,PARSENAME(version,2)) DESC,
         TRY_CONVERT(int,PARSENAME(version,1)) DESC;
IF ISNULL(@schemaVersion,N'') NOT IN (N'873.0.0', N'910.0.0')
    THROW 51000, 'La versión de esquema de Ágora no coincide con la verificada.', 1;
IF NOT EXISTS (SELECT 1 FROM dbo.UnitOfMeasurement WHERE Id = 1)
    THROW 51013, 'No se encontró la unidad de existencias esperada en esta instalación.', 1;
IF @color = N'' SET @color = N'0xFFFFFFFF';

DECLARE @sales table (
    position int PRIMARY KEY, [name] nvarchar(120) NOT NULL, label nvarchar(100) NOT NULL,
    price decimal(18,3) NULL, sellable bit NOT NULL, isBase bit NOT NULL, ratio decimal(18,3) NOT NULL
);
INSERT @sales
SELECT f.value('(@position)[1]', 'int'), f.value('(@name)[1]', 'nvarchar(120)'), f.value('(@label)[1]', 'nvarchar(100)'),
       CASE WHEN f.exist('@price') = 1 THEN f.value('(@price)[1]', 'decimal(18,3)') END,
       f.value('(@sellable)[1]', 'bit'), f.value('(@isBase)[1]', 'bit'), f.value('(@ratio)[1]', 'decimal(18,3)')
FROM @formats.nodes('/formats/format') AS sales(f);

BEGIN TRY
    BEGIN TRANSACTION;
    IF @isMenu=1 AND (NOT EXISTS(SELECT 1 FROM @menuGroups) OR EXISTS (
        SELECT 1 FROM @menuGroups g WHERE g.MaxItems<1 OR NOT EXISTS (
            SELECT 1 FROM dbo.Category c WHERE c.Id=g.CategoryId AND c.DeletionDate IS NULL)))
        THROW 51017, 'Revisa las categorías y cantidades de los grupos del menú.', 1;
    SELECT @productId = Id FROM dbo.Product WITH (UPDLOCK, HOLDLOCK) WHERE Name = @product AND DeletionDate IS NULL;

    IF @productId IS NOT NULL AND @formats.exist('/formats[@appendDrinkFormats="1"]')=1
    BEGIN
        IF (SELECT COUNT(*) FROM dbo.Product WHERE Name=@product AND DeletionDate IS NULL AND Type=N'P')<>1
            THROW 51018,'El producto base de los sabores no es único.',1;
        DECLARE @addedDrinkFormats table(Id int, Name nvarchar(120));
        DECLARE @drinkPriority int=ISNULL((SELECT MAX(Priority) FROM dbo.SaleFormat WITH(UPDLOCK,HOLDLOCK)
                                           WHERE ProductId=@productId AND DeletionDate IS NULL),0);
        INSERT dbo.SaleFormat(Name,ProductId,SaleableAsMain,SaleableAsAddin,Ratio,IsBase,
            AskForAddins,DocumentText,PreparationText,Priority,StyleText,StyleBackColor,StyleImageId)
        OUTPUT inserted.Id,inserted.Name INTO @addedDrinkFormats
        SELECT s.name,@productId,1,0,s.ratio,0,0,s.name,s.name,@drinkPriority+s.position,s.label,@color,@image
        FROM @sales s WHERE s.isBase=0 AND s.sellable=1 AND NOT EXISTS (
            SELECT 1 FROM dbo.SaleFormat f WITH(UPDLOCK,HOLDLOCK)
            WHERE f.DeletionDate IS NULL AND (f.Name=s.name OR
                (f.ProductId=@productId AND f.IsBase=0 AND f.SaleableAsMain=1 AND f.StyleText=s.label))
        );
        INSERT dbo.SaleFormatPrice(PriceListId,Main,MenuItem,UpdatedAt,SaleFormatId)
        SELECT p.Id,s.price,0,SYSUTCDATETIME(),a.Id
        FROM @addedDrinkFormats a JOIN @sales s ON s.name=a.Name
        CROSS JOIN dbo.PriceList p WHERE p.DeletionDate IS NULL;
        DECLARE @drinkResult int=CASE WHEN EXISTS(SELECT 1 FROM @addedDrinkFormats) THEN -@productId ELSE 0 END;
        COMMIT TRANSACTION;
        SELECT @drinkResult;
        RETURN;
    END;
    IF EXISTS (SELECT 1 FROM dbo.Product WHERE Id = @productId AND
               (Type <> N'P' OR (PreparationTypeId IS NOT NULL AND PreparationOrderId IS NOT NULL)))
        THROW 51001, 'Ya existe un producto con ese nombre. No se modificó.', 1;
    IF @productId IS NULL AND EXISTS (
        SELECT 1 FROM dbo.SaleFormat f WITH (UPDLOCK, HOLDLOCK)
        JOIN @sales s ON s.name = f.Name WHERE f.DeletionDate IS NULL
    )
        THROW 51002, 'Ya existe un formato con uno de los nombres de este producto.', 1;

    INSERT dbo.PreparationOrder (Name, Priority, CanBeRequested, OnRequestedStartPreparation, OnPendingPreparationStartCooking)
    SELECT o.Name, o.Priority, 0, 0, 0 FROM @orders o
    WHERE NOT EXISTS (SELECT 1 FROM dbo.PreparationOrder p WITH (UPDLOCK, HOLDLOCK)
                      WHERE p.DeletionDate IS NULL AND UPPER(p.Name) = o.Name);
    UPDATE p SET Priority = o.Priority FROM dbo.PreparationOrder p
    JOIN @orders o ON UPPER(p.Name) = o.Name
    WHERE p.DeletionDate IS NULL AND p.Priority <> o.Priority;
    SELECT @prepOrderId = MIN(Id) FROM dbo.PreparationOrder WHERE DeletionDate IS NULL AND UPPER(Name) = @prepOrder;

    INSERT dbo.PreparationType (Name)
    SELECT n.Name FROM (SELECT N'BEBIDAS' AS Name UNION SELECT @prepType) n
    WHERE NOT EXISTS (SELECT 1 FROM dbo.PreparationType t WITH (UPDLOCK, HOLDLOCK)
                      WHERE t.DeletionDate IS NULL AND UPPER(t.Name) = n.Name);
    SELECT @prepTypeId = MIN(Id) FROM dbo.PreparationType WHERE DeletionDate IS NULL AND UPPER(Name) = @prepType;
    IF @productId IS NOT NULL
    BEGIN
        UPDATE dbo.Product
        SET PreparationTypeId = COALESCE(PreparationTypeId, @prepTypeId),
            PreparationOrderId = COALESCE(PreparationOrderId, @prepOrderId)
        WHERE Id = @productId;
        COMMIT TRANSACTION;
        SELECT -@productId;
        RETURN;
    END

    SELECT @vatId = MIN(Id) FROM dbo.Vat WHERE Enabled = 1 AND VatRate = 0.10 AND VatType = 0
    HAVING COUNT(*) = 1;
    IF @vatId IS NULL
        THROW 51003, 'No se encontró un IVA habilitado y único del 10%.', 1;
    IF EXISTS (SELECT 1 FROM @sales WHERE price IS NOT NULL)
        AND NOT EXISTS (SELECT 1 FROM dbo.PriceList WHERE DeletionDate IS NULL)
        THROW 51006, 'No hay tarifas activas para guardar los precios del producto.', 1;

    IF @family <> N''
    BEGIN
        SELECT @familyId = Id FROM dbo.Family WITH (UPDLOCK, HOLDLOCK) WHERE Name = @family AND DeletionDate IS NULL;
        IF @familyId IS NULL
        BEGIN
            INSERT dbo.Family (Name, ShowInPos, ShowInMenuConfiguration, InvoicePrintOrder,
                StyleText, StyleBackColor, StyleImageId, ValidForAllPosGroups)
            VALUES (@family, 0, 1, 0, LEFT(@family, 100), @color, @image, 1);
            SET @familyId = CONVERT(int, SCOPE_IDENTITY());
        END
    END

    IF @parent <> N''
    BEGIN
        SELECT @parentId = Id FROM dbo.Category WITH (UPDLOCK, HOLDLOCK) WHERE Name = @parent AND DeletionDate IS NULL;
        IF @parentId IS NULL
        BEGIN
            INSERT dbo.Category (Name, StyleText, StyleBackColor, StyleImageId,
                ShowInPos, ShowInMenuConfiguration, ValidForAllPosGroups, ValidForAllSaleCenters)
            VALUES (@parent, LEFT(@parent, 100), @color, @image, 1, 1, 1, 1);
            SET @parentId = CONVERT(int, SCOPE_IDENTITY());
        END
    END

    IF @category <> N''
    BEGIN
        IF @category = @parent THROW 51004, 'La categoría y su categoría padre deben tener nombres distintos.', 1;
        IF EXISTS (SELECT 1 FROM dbo.Category WITH (UPDLOCK, HOLDLOCK) WHERE Name = @category AND
            DeletionDate IS NULL AND ISNULL(ParentCategoryId, 0) <> ISNULL(@parentId, 0))
            THROW 51005, 'Ya existe esa categoría bajo otro padre. Revisa la jerarquía.', 1;
        SELECT @categoryId = Id FROM dbo.Category WITH (UPDLOCK, HOLDLOCK) WHERE Name = @category AND DeletionDate IS NULL;
        IF @categoryId IS NULL
        BEGIN
            INSERT dbo.Category (Name, StyleText, StyleBackColor, StyleImageId, ParentCategoryId,
                ShowInPos, ShowInMenuConfiguration, ValidForAllPosGroups, ValidForAllSaleCenters)
            VALUES (@category, LEFT(@category, 100), @color, @image, @parentId, 1, 1, 1, 1);
            SET @categoryId = CONVERT(int, SCOPE_IDENTITY());
        END
    END

    INSERT dbo.Product (Type, Name, PriceLookUpCode, IsSoldByWeight, AskForPreparationNotes,
        OnQuantityChanged, StockControlMode, UseAsDirectSale, HasRestrictedAvailability,
        ResetAvailabilityQuantity, IsEnabledForInternalOrders, CanBePurchased, AvgCostPrice,
        Origin, PrintMode, CostPriceMode, FamilyId, VatId, IsSoldBySizeAndColor,
        BarcodeSummary, CategorySummary, ShelfInfoReferenceUnits, StockUnitId, HasLotControl,
        HasLotControlOnSale, AutomaticLotNeverExpire, GenerateAutomaticLot, AdjustIngredientsOnSale,
        AllowCustomNoteInDigitalMenu, LabelLines, PreparationTypeId, PreparationOrderId)
    VALUES (CASE WHEN @isMenu=1 THEN N'M' ELSE N'P' END, @product, N'', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, @familyId,
        @vatId, 0, N'', @category, N'', 1, 0, 0, 0, 0, 0, 0, REPLICATE(NCHAR(13) + NCHAR(10), 4),
        @prepTypeId, @prepOrderId);
    SET @productId = CONVERT(int, SCOPE_IDENTITY());
    INSERT dbo.ProductDataSheet (ProductId, [Text], ImageId) VALUES (@productId, N'', @image);
    IF @isMenu=1
        INSERT dbo.MenuGroup(ProductId,Name,PreparationOrderId,MaxItems,ItemsCategoryId,MenuGroupIndex)
        SELECT @productId,g.Name,NULL,g.MaxItems,g.CategoryId,g.Position FROM @menuGroups g;

    DECLARE @allergens table (Id int PRIMARY KEY);
    INSERT @allergens
    SELECT DISTINCT item.n.value('(@id)[1]', 'int')
    FROM @formats.nodes('/formats/allergen') AS item(n);
    IF EXISTS (SELECT 1 FROM @allergens selected WHERE NOT EXISTS
        (SELECT 1 FROM dbo.Allergen a WHERE a.Id = selected.Id))
        THROW 51015, 'El catálogo de alérgenos ha cambiado. Revisa el producto y vuelve a importar.', 1;
    INSERT dbo.ProductAllergen (ProductId, AllergenId)
    SELECT @productId, Id FROM @allergens;

    IF @categoryId IS NOT NULL
        INSERT dbo.ProductCategory (ProductId, CategoryId) VALUES (@productId, @categoryId);

    DECLARE @inserted table (Id int NOT NULL, Name nvarchar(120) NOT NULL);
    INSERT dbo.SaleFormat (Name, ProductId, SaleableAsMain, SaleableAsAddin, Ratio, IsBase,
        AskForAddins, DocumentText, PreparationText, Priority, StyleText, StyleBackColor, StyleImageId)
    OUTPUT inserted.Id, inserted.Name INTO @inserted (Id, Name)
    SELECT name, @productId, sellable, 0, ratio, isBase, isBase, name, name, position, label, @color, @image
    FROM @sales;

    INSERT dbo.SaleFormatPrice (PriceListId, Main, MenuItem, UpdatedAt, SaleFormatId)
    SELECT p.Id, sales.price, 0, SYSUTCDATETIME(), formats.Id
    FROM @inserted formats JOIN @sales sales ON formats.Name = sales.name
    CROSS JOIN dbo.PriceList p
    WHERE p.DeletionDate IS NULL;

    IF @isMenu=1 AND @formats.exist('/formats/supplement')=1
    BEGIN
        DECLARE @supplementFormat int=@formats.value('(/formats/supplement/@format)[1]','int'),
                @supplementAmount decimal(12,3)=@formats.value('(/formats/supplement/@price)[1]','decimal(12,3)');
        IF @supplementAmount<0 OR NOT EXISTS (
            SELECT 1 FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
            JOIN dbo.ProductCategory pc ON pc.ProductId=p.Id JOIN @menuGroups g ON g.CategoryId=pc.CategoryId
            WHERE f.Id=@supplementFormat AND f.DeletionDate IS NULL AND f.SaleableAsMain=1)
            THROW 51018,'El formato con suplemento debe pertenecer a uno de los grupos del menú.',1;

        UPDATE fp SET MenuItem=@supplementAmount,UpdatedAt=SYSUTCDATETIME()
        FROM dbo.SaleFormatPrice fp JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
        WHERE fp.SaleFormatId=@supplementFormat;
        INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,MenuItem,UpdatedAt)
        SELECT pl.Id,@supplementFormat,@supplementAmount,SYSUTCDATETIME() FROM dbo.PriceList pl
        WHERE pl.DeletionDate IS NULL AND NOT EXISTS (
            SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.SaleFormatId=@supplementFormat AND fp.PriceListId=pl.Id);
    END;
    COMMIT TRANSACTION;
    SELECT @productId;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
