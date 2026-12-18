SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @doc xml=CONVERT(xml,?);
DECLARE @id int=@doc.value('(/menu/@id)[1]','int'),
        @operation nvarchar(10)=@doc.value('(/menu/@action)[1]','nvarchar(10)'),
        @name nvarchar(120)=@doc.value('(/menu/@name)[1]','nvarchar(120)'),
        @format int,@vat int=TRY_CONVERT(int,NULLIF(@doc.value('(/menu/@vat)[1]','nvarchar(12)'),N'')),
        @family int=TRY_CONVERT(int,NULLIF(@doc.value('(/menu/@family)[1]','nvarchar(12)'),N'')),
        @visible bit=@doc.value('(/menu/@sell)[1]','bit'),@direct bit=@doc.value('(/menu/@direct)[1]','bit'),
        @availability decimal(18,3)=TRY_CONVERT(decimal(18,3),NULLIF(@doc.value('(/menu/@stock)[1]','nvarchar(24)'),N'')),
        @plu nvarchar(50)=COALESCE(@doc.value('(/menu/@plu)[1]','nvarchar(50)'),N''),
        @style nvarchar(100)=@doc.value('(/menu/@style)[1]','nvarchar(100)'),
        @color nvarchar(10)=@doc.value('(/menu/@color)[1]','nvarchar(10)'),
        @document nvarchar(120)=@doc.value('(/menu/@document)[1]','nvarchar(120)'),
        @prep nvarchar(120)=@doc.value('(/menu/@prep)[1]','nvarchar(120)'),
        @tag nvarchar(3)=@doc.value('(/menu/@tag)[1]','nvarchar(3)'),
        @note bit=@doc.value('(/menu/@note)[1]','bit'),
        @description nvarchar(max)=COALESCE(@doc.value('(/menu/description/text())[1]','nvarchar(max)'),N''),
        @empty uniqueidentifier='00000000-0000-0000-0000-000000000000',@image uniqueidentifier;
IF NOT EXISTS(SELECT 1 FROM dbo.DBVersion WHERE version IN(N'873.0.0',N'910.0.0'))
    THROW 51294,'Versión de esquema sin verificar para editar menús.',1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF @id<>0 AND NOT EXISTS(SELECT 1 FROM dbo.Product WITH(UPDLOCK,HOLDLOCK) WHERE Id=@id AND Type=N'M' AND DeletionDate IS NULL)
        THROW 51295,'El menú ya no está disponible.',1;
    IF @operation=N'delete'
    BEGIN
        UPDATE dbo.Product SET DeletionDate=SYSUTCDATETIME() WHERE Id=@id AND Type=N'M';
        IF @@ROWCOUNT<>1 THROW 51295,'El menú ya no está disponible.',1;
        COMMIT TRANSACTION;
        SELECT @id;
        RETURN;
    END;
    IF @operation<>N'save' OR NULLIF(LTRIM(RTRIM(@name)),N'') IS NULL OR @visible IS NULL OR @direct IS NULL
        THROW 51296,'Completa los datos del menú.',1;
    IF EXISTS(SELECT 1 FROM dbo.Product WITH(UPDLOCK,HOLDLOCK) WHERE Name=@name AND Id<>@id AND DeletionDate IS NULL)
        THROW 51297,'Ya hay un producto o menú activo con ese nombre.',1;
    IF @vat IS NULL OR NOT EXISTS(SELECT 1 FROM dbo.Vat WHERE Id=@vat AND Enabled=1)
       OR (@family IS NOT NULL AND NOT EXISTS(SELECT 1 FROM dbo.Family WHERE Id=@family AND DeletionDate IS NULL))
        THROW 51298,'El impuesto o la familia seleccionados ya no están disponibles.',1;

    DECLARE @groups table(Position int PRIMARY KEY,Name nvarchar(120),CategoryId int,Qty int,PrepId int);
    INSERT @groups
    SELECT n.value('(@position)[1]','int'),n.value('(@name)[1]','nvarchar(120)'),n.value('(@category)[1]','int'),
        n.value('(@qty)[1]','int'),n.value('(@prep)[1]','int')
    FROM @doc.nodes('/menu/group') x(n);
    DECLARE @fromDocument bit=@doc.exist('/menu/group/dish'),@menuCategory int;
    IF @fromDocument=1
    BEGIN
        IF @id<>0 THROW 51306,'La importación de un documento crea un menú nuevo.',1;
        DECLARE @dishes table(Position int,Name nvarchar(120),ProductId int NULL);
        INSERT @dishes
        SELECT n.value('(../@position)[1]','int'),n.value('(@name)[1]','nvarchar(120)'),n.value('(@id)[1]','int')
        FROM @doc.nodes('/menu/group/dish') x(n);
        IF EXISTS(SELECT 1 FROM @groups g WHERE NOT EXISTS(SELECT 1 FROM @dishes d WHERE d.Position=g.Position))
            THROW 51307,'Cada grupo importado necesita al menos un plato.',1;
        IF EXISTS(SELECT 1 FROM @dishes d WHERE d.Name IS NULL OR NULLIF(LTRIM(RTRIM(d.Name)),N'') IS NULL OR
          (d.ProductId IS NOT NULL AND NOT EXISTS(
            SELECT 1 FROM dbo.Product p WITH(UPDLOCK,HOLDLOCK)
            JOIN dbo.SaleFormat f ON f.ProductId=p.Id AND f.SaleableAsMain=1 AND f.DeletionDate IS NULL
            WHERE p.Id=d.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL)))
            THROW 51308,'Algún plato vinculado ya no está disponible para la venta.',1;

        -- Exact matches added since the preview are reused under the same lock as creation.
        IF EXISTS(SELECT 1 FROM @dishes d WHERE d.ProductId IS NULL AND
            (SELECT COUNT(*) FROM dbo.Product p WITH(UPDLOCK,HOLDLOCK) WHERE p.Name COLLATE Modern_Spanish_CI_AI=d.Name COLLATE Modern_Spanish_CI_AI AND p.DeletionDate IS NULL)>1)
            THROW 51309,'Hay nombres duplicados. Vuelve a comparar el menú.',1;
        UPDATE d SET ProductId=p.Id
        FROM @dishes d JOIN dbo.Product p WITH(UPDLOCK,HOLDLOCK)
          ON p.Name COLLATE Modern_Spanish_CI_AI=d.Name COLLATE Modern_Spanish_CI_AI AND p.Type=N'P' AND p.DeletionDate IS NULL
        WHERE d.ProductId IS NULL AND EXISTS(SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1);
        IF EXISTS(SELECT 1 FROM @dishes d JOIN dbo.Product p ON p.Name COLLATE Modern_Spanish_CI_AI=d.Name COLLATE Modern_Spanish_CI_AI AND p.DeletionDate IS NULL
            WHERE d.ProductId IS NULL)
            THROW 51310,'Hay un artículo con el mismo nombre que no es un plato vendible. Revísalo antes de importar.',1;

        DECLARE @sections table(Position int PRIMARY KEY,ScopeName nvarchar(120) UNIQUE,SourceName nvarchar(120),SourceId int);
        INSERT @sections
        SELECT g.Position,LEFT(@name,120-LEN(g.Name)-3)+N' · '+g.Name,g.Name,NULL
        FROM @groups g WHERE g.Name IS NOT NULL AND LEN(g.Name) BETWEEN 1 AND 70;
        IF (SELECT COUNT(*) FROM @sections)<>(SELECT COUNT(*) FROM @groups)
            THROW 51311,'El encabezado de cada sección admite hasta 70 caracteres.',1;
        IF EXISTS(SELECT 1 FROM @sections s JOIN dbo.Category c WITH(UPDLOCK,HOLDLOCK) ON c.Name=s.ScopeName AND c.DeletionDate IS NULL)
            THROW 51312,'Ya existen categorías de elección con el nombre de este menú. Cambia el nombre.',1;
        INSERT dbo.Category(Name,StyleText,StyleBackColor,StyleImageId,ShowInPos,ShowInMenuConfiguration,ValidForAllPosGroups,ValidForAllSaleCenters)
        SELECT ScopeName,LEFT(ScopeName,100),N'0xFFBACDE2',@empty,0,1,1,1 FROM @sections;
        UPDATE g SET CategoryId=c.Id
        FROM @groups g JOIN @sections s ON s.Position=g.Position JOIN dbo.Category c ON c.Name=s.ScopeName AND c.DeletionDate IS NULL;

        INSERT dbo.Category(Name,StyleText,StyleBackColor,StyleImageId,ShowInPos,ShowInMenuConfiguration,ValidForAllPosGroups,ValidForAllSaleCenters)
        SELECT DISTINCT s.SourceName,s.SourceName,N'0xFFBACDE2',@empty,0,1,1,1 FROM @sections s
        WHERE EXISTS(SELECT 1 FROM @dishes d WHERE d.Position=s.Position AND d.ProductId IS NULL)
          AND NOT EXISTS(SELECT 1 FROM dbo.Category c WITH(UPDLOCK,HOLDLOCK) WHERE c.Name=s.SourceName AND c.DeletionDate IS NULL);
        UPDATE s SET SourceId=c.Id FROM @sections s
        CROSS APPLY(SELECT MIN(Id) AS Id FROM dbo.Category WHERE Name=s.SourceName AND DeletionDate IS NULL HAVING COUNT(*)=1)c;
        IF EXISTS(SELECT 1 FROM @dishes d JOIN @sections s ON s.Position=d.Position WHERE d.ProductId IS NULL AND s.SourceId IS NULL)
            THROW 51313,'Una categoría del documento coincide con varias categorías de Ágora.',1;

        DECLARE @fresh table(Id int PRIMARY KEY,Name nvarchar(120));
        DECLARE @dishUnit int=(SELECT MIN(Id) FROM dbo.UnitOfMeasurement);
        IF @dishUnit IS NULL THROW 51305,'No hay una unidad de medida para crear los platos.',1;
        ;WITH sourceDish AS(
            SELECT Name,MIN(Position) AS Position FROM @dishes WHERE ProductId IS NULL GROUP BY Name
        )
        INSERT dbo.Product(Type,Name,PriceLookUpCode,IsSoldByWeight,AskForPreparationNotes,
            OnQuantityChanged,StockControlMode,UseAsDirectSale,HasRestrictedAvailability,ResetAvailabilityQuantity,
            IsEnabledForInternalOrders,CanBePurchased,AvgCostPrice,Origin,PrintMode,CostPriceMode,FamilyId,VatId,
            IsSoldBySizeAndColor,BarcodeSummary,CategorySummary,ShelfInfoReferenceUnits,StockUnitId,
            HasLotControl,HasLotControlOnSale,AutomaticLotNeverExpire,GenerateAutomaticLot,AdjustIngredientsOnSale,
            AllowCustomNoteInDigitalMenu,LabelLines,PreparationTypeId,PreparationOrderId)
        OUTPUT inserted.Id,inserted.Name INTO @fresh
        SELECT N'P',d.Name,N'',0,0,0,0,0,0,0,0,0,0,0,1,0,@family,@vat,0,N'',s.SourceName,N'',@dishUnit,0,0,0,0,0,0,
            REPLICATE(NCHAR(13)+NCHAR(10),4),prep.Id,g.PrepId
        FROM sourceDish d JOIN @sections s ON s.Position=d.Position JOIN @groups g ON g.Position=d.Position
        OUTER APPLY(SELECT MIN(pt.Id) AS Id FROM dbo.PreparationType pt WHERE pt.DeletionDate IS NULL
            AND pt.Name=CASE WHEN s.SourceName LIKE N'BEBIDA%' THEN N'BEBIDAS' WHEN s.SourceName LIKE N'POSTRE%' THEN N'POSTRES' ELSE N'COCINA' END)prep;
        INSERT dbo.ProductDataSheet(ProductId,[Text],ImageId) SELECT Id,N'',@empty FROM @fresh;
        DECLARE @dishFormats table(Id int PRIMARY KEY);
        INSERT dbo.SaleFormat(Name,ProductId,SaleableAsMain,SaleableAsAddin,Ratio,IsBase,AskForAddins,
            DocumentText,PreparationText,Priority,StyleText,StyleBackColor,StyleImageId)
        OUTPUT inserted.Id INTO @dishFormats
        SELECT Name,Id,1,0,1,1,0,Name,Name,0,LEFT(Name,100),N'0xFFBACDE2',@empty FROM @fresh;
        INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Main,MenuItem,UpdatedAt)
        SELECT p.Id,f.Id,NULL,0,SYSUTCDATETIME() FROM dbo.PriceList p CROSS JOIN @dishFormats f WHERE p.DeletionDate IS NULL;
        INSERT dbo.ProductCategory(ProductId,CategoryId)
        SELECT DISTINCT f.Id,s.SourceId FROM @dishes d JOIN @fresh f ON f.Name=d.Name JOIN @sections s ON s.Position=d.Position
        WHERE d.ProductId IS NULL;
        UPDATE d SET ProductId=f.Id FROM @dishes d JOIN @fresh f ON f.Name=d.Name WHERE d.ProductId IS NULL;
        INSERT dbo.ProductCategory(ProductId,CategoryId)
        SELECT DISTINCT d.ProductId,g.CategoryId FROM @dishes d JOIN @groups g ON g.Position=d.Position;
    END;
    IF (@visible=1 AND NOT EXISTS(SELECT 1 FROM @groups)) OR EXISTS(
        SELECT 1 FROM @groups g WHERE g.Qty<1 OR NULLIF(g.Name,N'') IS NULL OR
          NOT EXISTS(SELECT 1 FROM dbo.Category c WHERE c.Id=g.CategoryId AND c.DeletionDate IS NULL) OR
          (g.PrepId IS NOT NULL AND NOT EXISTS(SELECT 1 FROM dbo.PreparationOrder r WHERE r.Id=g.PrepId AND r.DeletionDate IS NULL))
          OR (@visible=1 AND NOT EXISTS(
             SELECT 1 FROM dbo.ProductCategory pc JOIN dbo.Product p ON p.Id=pc.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL
             JOIN dbo.SaleFormat f ON f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1
             WHERE pc.CategoryId=g.CategoryId
          )))
        THROW 51299,'Revisa el número de platos, la categoría, el orden y las opciones vendibles de cada grupo.',1;

    DECLARE @categories table(Id int PRIMARY KEY);
    IF @fromDocument=1
    BEGIN
        IF (SELECT COUNT(*) FROM dbo.Category WITH(UPDLOCK,HOLDLOCK)
            WHERE Name COLLATE Modern_Spanish_CI_AI=N'MENÚS' AND ParentCategoryId IS NULL AND DeletionDate IS NULL)>1
            THROW 51314,'Hay varias categorías principales llamadas MENÚS.',1;
        SELECT @menuCategory=Id FROM dbo.Category WITH(UPDLOCK,HOLDLOCK)
        WHERE Name COLLATE Modern_Spanish_CI_AI=N'MENÚS' AND ParentCategoryId IS NULL AND DeletionDate IS NULL;
        IF @menuCategory IS NULL
        BEGIN
            INSERT dbo.Category(Name,StyleText,StyleBackColor,StyleImageId,ShowInPos,ShowInMenuConfiguration,ValidForAllPosGroups,ValidForAllSaleCenters)
            VALUES(N'MENÚS',N'MENÚS',N'0xFFBACDE2',@empty,1,1,1,1);
            SET @menuCategory=CONVERT(int,SCOPE_IDENTITY());
        END
        ELSE UPDATE dbo.Category SET ShowInPos=1 WHERE Id=@menuCategory AND ShowInPos=0;
        INSERT @categories VALUES(@menuCategory);
        SET @direct=0;
    END
    ELSE INSERT @categories SELECT n.value('(@id)[1]','int') FROM @doc.nodes('/menu/category') x(n);
    IF EXISTS(SELECT 1 FROM @categories a WHERE NOT EXISTS(SELECT 1 FROM dbo.Category c WHERE c.Id=a.Id AND c.DeletionDate IS NULL))
        THROW 51300,'Una categoría del menú ya no está disponible.',1;
    DECLARE @rates table(Id int PRIMARY KEY,Amount decimal(12,3),VatId int);
    INSERT @rates SELECT n.value('(@id)[1]','int'),n.value('(@amount)[1]','decimal(12,3)'),n.value('(@vat)[1]','int')
    FROM @doc.nodes('/menu/price') x(n);
    IF EXISTS(SELECT 1 FROM @rates r WHERE r.Amount<0
        OR NOT EXISTS(SELECT 1 FROM dbo.PriceList l WHERE l.Id=r.Id AND l.DeletionDate IS NULL)
        OR (r.VatId IS NOT NULL AND NOT EXISTS(SELECT 1 FROM dbo.Vat v WHERE v.Id=r.VatId AND v.Enabled=1)))
        THROW 51301,'Hay una tarifa o impuesto de tarifa inválido.',1;
    DECLARE @barcodes table(Position int PRIMARY KEY,Value nvarchar(50) UNIQUE);
    INSERT @barcodes SELECT n.value('(@position)[1]','int'),n.value('(@value)[1]','nvarchar(50)')
    FROM @doc.nodes('/menu/barcode') x(n);
    IF EXISTS(SELECT 1 FROM @barcodes b JOIN dbo.ProductBarcode pb ON pb.Value=b.Value
        JOIN dbo.Product p ON p.Id=pb.ProductId AND p.DeletionDate IS NULL WHERE p.Id<>@id)
        THROW 51302,'Un código de barras ya pertenece a otro artículo activo.',1;
    DECLARE @summary nvarchar(max)=(SELECT STRING_AGG(CONVERT(nvarchar(max),c.Name),N', ') FROM @categories a JOIN dbo.Category c ON c.Id=a.Id),
        @barcodeSummary nvarchar(max)=(SELECT STRING_AGG(CONVERT(nvarchar(max),Value),N', ') WITHIN GROUP(ORDER BY Position) FROM @barcodes);

    SET @image=COALESCE(TRY_CONVERT(uniqueidentifier,@doc.value('(/menu/@image)[1]','nvarchar(36)')),@empty);
    IF @doc.exist('/menu/image/text()')=1
    BEGIN
        DECLARE @imageBytes varbinary(max);
        SELECT @imageBytes=n.value('xs:base64Binary((text())[1])','varbinary(max)') FROM @doc.nodes('/menu/image') x(n);
        IF @imageBytes IS NULL OR DATALENGTH(@imageBytes) NOT BETWEEN 1 AND 1048576
            THROW 51303,'La imagen no es válida.',1;
        SET @image=NEWID();
        INSERT dbo.[Image](Id,Content) VALUES(@image,@imageBytes);
    END
    ELSE IF @image<>@empty AND NOT EXISTS(SELECT 1 FROM dbo.[Image] WHERE Id=@image)
        THROW 51303,'La imagen original ya no está disponible.',1;

    IF @id=0
    BEGIN
        DECLARE @stockUnit int=(SELECT MIN(Id) FROM dbo.UnitOfMeasurement);
        IF @stockUnit IS NULL THROW 51305,'No hay una unidad de medida para crear el menú.',1;
        INSERT dbo.Product(Type,Name,PriceLookUpCode,IsSoldByWeight,AskForPreparationNotes,
            OnQuantityChanged,StockControlMode,UseAsDirectSale,HasRestrictedAvailability,ResetAvailabilityQuantity,
            IsEnabledForInternalOrders,CanBePurchased,AvgCostPrice,Origin,PrintMode,CostPriceMode,FamilyId,VatId,
            IsSoldBySizeAndColor,BarcodeSummary,CategorySummary,ShelfInfoReferenceUnits,StockUnitId,
            HasLotControl,HasLotControlOnSale,AutomaticLotNeverExpire,GenerateAutomaticLot,AdjustIngredientsOnSale,
            AllowCustomNoteInDigitalMenu,LabelLines,MenuTag)
        VALUES(N'M',@name,@plu,0,0,0,0,@direct,IIF(@availability IS NULL,0,1),0,0,0,0,0,1,0,@family,@vat,0,
            COALESCE(@barcodeSummary,N''),COALESCE(@summary,N''),N'',@stockUnit,0,0,0,0,0,@note,REPLICATE(NCHAR(13)+NCHAR(10),4),NULLIF(@tag,N''));
        SET @id=CONVERT(int,SCOPE_IDENTITY());
        INSERT dbo.SaleFormat(Name,ProductId,SaleableAsMain,SaleableAsAddin,Ratio,IsBase,AskForAddins,
            DocumentText,PreparationText,Priority,StyleText,StyleBackColor,StyleImageId)
        VALUES(@name,@id,@visible,0,1,1,0,@document,@prep,0,@style,@color,@image);
        SET @format=CONVERT(int,SCOPE_IDENTITY());
    END
    ELSE
    BEGIN
        SELECT @format=MIN(Id) FROM dbo.SaleFormat WITH(UPDLOCK,HOLDLOCK)
        WHERE ProductId=@id AND IsBase=1 AND DeletionDate IS NULL HAVING COUNT(*)=1;
        IF @format IS NULL THROW 51304,'El menú no tiene un formato base único.',1;
        UPDATE dbo.Product SET Name=@name,PriceLookUpCode=@plu,UseAsDirectSale=@direct,HasRestrictedAvailability=IIF(@availability IS NULL,0,1),
            FamilyId=@family,VatId=@vat,BarcodeSummary=COALESCE(@barcodeSummary,N''),CategorySummary=COALESCE(@summary,N''),
            AllowCustomNoteInDigitalMenu=@note,MenuTag=NULLIF(@tag,N'') WHERE Id=@id;
        UPDATE dbo.SaleFormat SET Name=@name,SaleableAsMain=@visible,DocumentText=@document,PreparationText=@prep,StyleText=@style,
            StyleBackColor=@color,StyleImageId=@image WHERE Id=@format;
    END;
    DELETE dbo.MenuGroup WHERE ProductId=@id;
    INSERT dbo.MenuGroup(ProductId,Name,PreparationOrderId,MaxItems,ItemsCategoryId,MenuGroupIndex)
    SELECT @id,Name,PrepId,Qty,CategoryId,Position FROM @groups;
    DELETE dbo.ProductCategory WHERE ProductId=@id;
    INSERT dbo.ProductCategory(ProductId,CategoryId) SELECT @id,Id FROM @categories;
    DELETE dbo.ProductBarcode WHERE ProductId=@id;
    INSERT dbo.ProductBarcode(ProductId,Value,BarcodeIndex) SELECT @id,Value,Position FROM @barcodes;
    IF @availability IS NOT NULL AND @availability>=0
    BEGIN
        UPDATE dbo.ProductAvailability SET Quantity=@availability WHERE ProductId=@id;
        IF @@ROWCOUNT=0 INSERT dbo.ProductAvailability(ProductId,Quantity) VALUES(@id,@availability);
    END
    ELSE DELETE dbo.ProductAvailability WHERE ProductId=@id;
    IF EXISTS(SELECT 1 FROM dbo.ProductDataSheet WHERE ProductId=@id AND DeletionDate IS NULL)
        UPDATE dbo.ProductDataSheet SET [Text]=@description WHERE ProductId=@id AND DeletionDate IS NULL;
    ELSE
        INSERT dbo.ProductDataSheet(ProductId,[Text],ImageId) VALUES(@id,@description,@empty);
    UPDATE fp SET Main=r.Amount,SpecificVatId=r.VatId,UpdatedAt=SYSUTCDATETIME()
    FROM dbo.SaleFormatPrice fp JOIN @rates r ON r.Id=fp.PriceListId WHERE fp.SaleFormatId=@format;
    INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Main,SpecificVatId,MenuItem,UpdatedAt)
    SELECT r.Id,@format,r.Amount,r.VatId,0,SYSUTCDATETIME() FROM @rates r
    WHERE NOT EXISTS(SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.SaleFormatId=@format AND fp.PriceListId=r.Id);
    COMMIT TRANSACTION;
    SELECT @id;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
