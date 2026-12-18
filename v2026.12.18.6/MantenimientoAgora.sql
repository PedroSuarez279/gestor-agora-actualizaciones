SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @data xml = CONVERT(xml, ?), @count int;
IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51110, 'El esquema de Ágora no coincide con el verificado.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF @data.exist('/buttonPhoto')=1
    BEGIN
        DECLARE @photoProduct int=@data.value('(/buttonPhoto/@id)[1]','int'),
            @replacePhoto bit=@data.value('(/buttonPhoto/@replace)[1]','bit'),
            @buttonImage uniqueidentifier=NEWID();
        DECLARE @buttonBytes varbinary(max);
        SELECT @buttonBytes=n.value('xs:base64Binary((text())[1])','varbinary(max)')
        FROM @data.nodes('/buttonPhoto') AS x(n);
        IF @buttonBytes IS NULL OR DATALENGTH(@buttonBytes) NOT BETWEEN 1 AND 1048576
            THROW 51281,'Imagen de producto inválida.',1;
        DECLARE @buttonFormats table(Id int PRIMARY KEY);
        INSERT @buttonFormats
        SELECT f.Id FROM dbo.SaleFormat f WITH(UPDLOCK,HOLDLOCK)
        JOIN dbo.Product p ON p.Id=f.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL
        WHERE p.Id=@photoProduct AND f.DeletionDate IS NULL AND (f.IsBase=1 OR f.SaleableAsMain=1)
          AND (@replacePhoto=1 OR f.StyleImageId IS NULL OR f.StyleImageId='00000000-0000-0000-0000-000000000000');
        SELECT @count=COUNT(*) FROM @buttonFormats;
        IF @count>0
        BEGIN
            INSERT dbo.[Image](Id,Content) VALUES(@buttonImage,@buttonBytes);
            UPDATE f SET StyleImageId=@buttonImage FROM dbo.SaleFormat f JOIN @buttonFormats target ON target.Id=f.Id;
        END;
    END
    ELSE IF @data.exist('/photos')=1
    BEGIN
        DECLARE @photos table (ProductId int PRIMARY KEY, ImageId uniqueidentifier, Content varbinary(max));
        INSERT @photos
        SELECT n.value('(@id)[1]','int'),NEWID(),n.value('xs:base64Binary((text())[1])','varbinary(max)')
        FROM @data.nodes('/photos/item') AS x(n);
        IF EXISTS (SELECT 1 FROM @photos x WHERE DATALENGTH(x.Content) NOT BETWEEN 1 AND 1048576
            OR NOT EXISTS(SELECT 1 FROM dbo.Product p WHERE p.Id=x.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL))
            THROW 51111, 'Algún producto o imagen ya no es válido.', 1;

        INSERT dbo.[Image](Id,Content) SELECT ImageId,Content FROM @photos;
        UPDATE ds SET ImageId=x.ImageId
        FROM dbo.ProductDataSheet ds JOIN @photos x ON ds.ProductId=x.ProductId
        WHERE ds.DeletionDate IS NULL;
        INSERT dbo.ProductDataSheet(ProductId,[Text],ImageId)
        SELECT x.ProductId,N'',x.ImageId FROM @photos x
        WHERE NOT EXISTS(SELECT 1 FROM dbo.ProductDataSheet ds WHERE ds.ProductId=x.ProductId);
        IF EXISTS (SELECT 1 FROM @photos x WHERE NOT EXISTS
            (SELECT 1 FROM dbo.ProductDataSheet ds WHERE ds.ProductId=x.ProductId AND ds.DeletionDate IS NULL AND ds.ImageId=x.ImageId))
            THROW 51112, 'Alguna ficha de producto no admite la foto en su estado actual.', 1;
        UPDATE f SET StyleImageId=x.ImageId
        FROM dbo.SaleFormat f JOIN @photos x ON x.ProductId=f.ProductId
        WHERE f.DeletionDate IS NULL AND (f.IsBase=1 OR f.SaleableAsMain=1);
        SELECT @count=COUNT(*) FROM @photos;
    END
    ELSE IF @data.exist('/retire')=1
    BEGIN
        DECLARE @retire table (Id int PRIMARY KEY);
        INSERT @retire SELECT n.value('(@id)[1]','int') FROM @data.nodes('/retire/item') AS x(n);
        UPDATE f SET SaleableAsMain=0
        FROM dbo.SaleFormat f JOIN @retire x ON x.Id=f.ProductId
        JOIN dbo.Product p ON p.Id=f.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL
        WHERE f.DeletionDate IS NULL AND f.SaleableAsMain=1;
        SET @count=@@ROWCOUNT;
    END
    ELSE IF @data.exist('/prices')=1
    BEGIN
        DECLARE @prices table (FormatId int, TariffId int, Previous decimal(12,3), NewPrice decimal(12,3), UpdatedAt datetime2, PRIMARY KEY(FormatId,TariffId));
        INSERT @prices
        SELECT n.value('(@format)[1]','int'), n.value('(@tariff)[1]','int'),
            n.value('(@before)[1]','decimal(12,3)'),n.value('(@after)[1]','decimal(12,3)'),
            n.value('(@updated)[1]','datetime2')
        FROM @data.nodes('/prices/item') AS x(n);
        UPDATE fp SET Main=x.NewPrice,UpdatedAt=SYSUTCDATETIME()
        FROM dbo.SaleFormatPrice fp JOIN @prices x ON x.FormatId=fp.SaleFormatId AND x.TariffId=fp.PriceListId
        JOIN dbo.SaleFormat f ON f.Id=fp.SaleFormatId AND f.DeletionDate IS NULL AND f.SaleableAsMain=1
        JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
        JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
        WHERE fp.Main=x.Previous AND fp.UpdatedAt=x.UpdatedAt AND x.NewPrice>=0;
        SET @count=@@ROWCOUNT;
        IF @count<>(SELECT COUNT(*) FROM @prices)
            THROW 51113, 'Algún precio cambió. Genera otra vista previa antes de guardar.', 1;
    END
    ELSE IF @data.exist('/missingPrice')=1
    BEGIN
        DECLARE @formatId int=@data.value('(/missingPrice/@format)[1]','int'),
                @tariffId int=@data.value('(/missingPrice/@tariff)[1]','int'),
                @amount decimal(12,3)=@data.value('(/missingPrice/@amount)[1]','decimal(12,3)');
        IF @amount IS NULL OR @amount<0 OR NOT EXISTS(
            SELECT 1 FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
            WHERE f.Id=@formatId AND f.DeletionDate IS NULL AND f.SaleableAsMain=1)
            OR NOT EXISTS(SELECT 1 FROM dbo.PriceList WHERE Id=@tariffId AND DeletionDate IS NULL)
            THROW 51115,'El formato, la tarifa o el precio ya no son válidos.',1;
        IF EXISTS(SELECT 1 FROM dbo.SaleFormatPrice WITH(UPDLOCK,HOLDLOCK)
            WHERE SaleFormatId=@formatId AND PriceListId=@tariffId AND Main IS NOT NULL)
            THROW 51116,'El formato ya tiene precio. Vuelve a comprobar la instalación.',1;

        UPDATE dbo.SaleFormatPrice SET Main=@amount,UpdatedAt=SYSUTCDATETIME()
        WHERE SaleFormatId=@formatId AND PriceListId=@tariffId;
        IF @@ROWCOUNT=0
            INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Main,MenuItem,UpdatedAt)
            VALUES(@tariffId,@formatId,@amount,0,SYSUTCDATETIME());
        SET @count=1;
    END

    ELSE IF @data.exist('/photoPrices')=1
    BEGIN
        DECLARE @undoPrice bit=CASE WHEN @data.exist('/photoPrices[@undo="1"]')=1 THEN 1 ELSE 0 END;
        DECLARE @photoPrices table(FormatId int, TariffId int, Amount decimal(12,3),
            Previous decimal(12,3), Stamp datetime2(7), PRIMARY KEY(FormatId,TariffId));
        INSERT @photoPrices
        SELECT n.value('(@format)[1]','int'),n.value('(@tariff)[1]','int'),n.value('(@amount)[1]','decimal(12,3)'),
            n.value('(@before)[1]','decimal(12,3)'),
            CONVERT(datetime2(7),n.value('(@stamp)[1]','varchar(33)'),121)
        FROM @data.nodes('/photoPrices/item') x(n);

        IF EXISTS(SELECT 1 FROM @photoPrices x WHERE NOT EXISTS(SELECT 1 FROM dbo.PriceList WHERE Id=x.TariffId AND DeletionDate IS NULL))
            THROW 51115,'La tarifa ya no está disponible.',1;
        IF NOT EXISTS(SELECT 1 FROM @photoPrices) OR EXISTS (
            SELECT 1 FROM @photoPrices x
            LEFT JOIN dbo.SaleFormat f ON f.Id=x.FormatId AND f.DeletionDate IS NULL AND f.SaleableAsMain=1
            LEFT JOIN dbo.Product p ON p.Id=f.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL
            LEFT JOIN dbo.SaleFormatPrice fp WITH(UPDLOCK,HOLDLOCK) ON fp.SaleFormatId=x.FormatId AND fp.PriceListId=x.TariffId
            WHERE x.Amount<0 OR (@undoPrice=0 AND x.Amount IS NULL) OR (@undoPrice=1 AND x.Stamp IS NULL) OR p.Id IS NULL OR (fp.SaleFormatId IS NULL AND x.Stamp IS NOT NULL)
                OR (fp.SaleFormatId IS NOT NULL AND (x.Stamp IS NULL OR fp.UpdatedAt<>x.Stamp))
                OR (fp.Main IS NULL AND x.Previous IS NOT NULL) OR (fp.Main IS NOT NULL AND x.Previous IS NULL)
                OR fp.Main<>x.Previous)
            THROW 51113,'Algún formato o precio cambió desde la revisión. Vuelve a cargar la foto.',1;

        UPDATE fp SET Main=x.Amount,UpdatedAt=SYSUTCDATETIME()
        FROM dbo.SaleFormatPrice fp JOIN @photoPrices x ON x.FormatId=fp.SaleFormatId AND x.TariffId=fp.PriceListId;
        SET @count=@@ROWCOUNT;
        INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Main,MenuItem,UpdatedAt)
        SELECT x.TariffId,x.FormatId,x.Amount,0,SYSUTCDATETIME()
        FROM @photoPrices x WHERE x.Stamp IS NULL;
        SET @count+=@@ROWCOUNT;
    END
    ELSE THROW 51114, 'Operación de mantenimiento desconocida.', 1;

    COMMIT TRANSACTION;
    SELECT @count;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
