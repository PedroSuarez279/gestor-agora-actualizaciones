SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @data xml=CONVERT(xml,?), @id int, @count int=0;
IF NOT EXISTS(SELECT 1 FROM dbo.DBVersion WHERE version=N'873.0.0' OR (version=N'910.0.0' AND (@data.exist('/addonPrices')=1 OR @data.exist('/undoAddonPrices')=1)))
    THROW 51150,'Estas operaciones se verificaron con el esquema 873.0.0.',1;
BEGIN TRY
BEGIN TRANSACTION;
IF @data.exist('/schedule')=1
BEGIN
    SET @id=@data.value('(/schedule/@id)[1]','int');
    IF NOT EXISTS(SELECT 1 FROM dbo.Category WITH (UPDLOCK,HOLDLOCK) WHERE Id=@id AND DeletionDate IS NULL)
        THROW 51151,'La categoría ya no está disponible.',1;
    DECLARE @from datetime2=@data.value('(/schedule/@from)[1]','datetime2'),
            @to datetime2=@data.value('(/schedule/@to)[1]','datetime2'),
            @start datetime2=@data.value('(/schedule/@start)[1]','datetime2'),
            @end datetime2=@data.value('(/schedule/@end)[1]','datetime2'),
            @days varchar(7)=@data.value('(/schedule/@days)[1]','varchar(7)');
    IF @from>@to OR @start>=@end OR LEN(@days)<>7 OR @days NOT LIKE '%1%' OR @days LIKE '%[^01]%'
        THROW 51152,'Revisa las fechas, los días y las horas de la franja.',1;
    IF NOT EXISTS (SELECT 1 FROM dbo.CategorySchedules WHERE CategoryId=@id AND FromDate=@from AND ToDate=@to
       AND StartTime=@start AND EndTime=@end AND Monday=SUBSTRING(@days,1,1) AND Tuesday=SUBSTRING(@days,2,1)
       AND Wednesday=SUBSTRING(@days,3,1) AND Thursday=SUBSTRING(@days,4,1) AND Friday=SUBSTRING(@days,5,1)
       AND Saturday=SUBSTRING(@days,6,1) AND Sunday=SUBSTRING(@days,7,1))
    BEGIN
        INSERT dbo.CategorySchedules(CategoryId,FromDate,ToDate,StartTime,EndTime,Monday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday,ScheduleIndex)
        SELECT @id,@from,@to,@start,@end,SUBSTRING(@days,1,1),SUBSTRING(@days,2,1),SUBSTRING(@days,3,1),
            SUBSTRING(@days,4,1),SUBSTRING(@days,5,1),SUBSTRING(@days,6,1),SUBSTRING(@days,7,1),
            ISNULL(MAX(ScheduleIndex),-1)+1 FROM dbo.CategorySchedules WHERE CategoryId=@id;
        SET @count=1;
    END
END
ELSE IF @data.exist('/options')=1
BEGIN
    DECLARE @format int, @breakfast bit, @position int=1,
            @selectedCategory int=@data.value('(/options/@category)[1]','int'),
            @addon int=@data.value('(/options/@addon)[1]','int'),
            @keepPrice bit=CASE WHEN @data.exist('/options[@keepPrice="1"]')=1 THEN 1 ELSE 0 END,
            @amount decimal(12,3)=@data.value('(/options/@price)[1]','decimal(12,3)'),
            @addGroup nvarchar(100)=N'Extras del plato',
            @image uniqueidentifier='00000000-0000-0000-0000-000000000000',
            @groupId int, @role int;
    DECLARE @targets table (Position int IDENTITY PRIMARY KEY, ProductId int, FormatId int, Breakfast bit);
    IF @data.exist('/options/target')=1
        INSERT @targets(ProductId,FormatId,Breakfast)
        SELECT t.value('(@id)[1]','int') AS ProductId,t.value('(@format)[1]','int') AS FormatId,
            t.value('(@breakfast)[1]','bit')
        FROM @data.nodes('/options/target') AS x(t)
        ORDER BY ProductId,FormatId;
    ELSE
        INSERT @targets(ProductId,FormatId,Breakfast)
        VALUES(@data.value('(/options/@id)[1]','int'),@data.value('(/options/@format)[1]','int'),
            CONVERT(bit,@data.exist('/options[@breakfast="1"]')));
    IF @selectedCategory IS NOT NULL AND NOT EXISTS (
        SELECT 1 FROM dbo.Category WHERE Id=@selectedCategory AND DeletionDate IS NULL AND ShowInPos=1)
        THROW 51151,'La categoría ya no está disponible.',1;

    DECLARE @notes table (Text nvarchar(100) PRIMARY KEY);
    INSERT @notes SELECT DISTINCT n.value('(@text)[1]','nvarchar(100)') FROM @data.nodes('/options/note') AS x(n);

    DECLARE @targetCount int=(SELECT COUNT(*) FROM @targets);
    WHILE @position <= @targetCount
    BEGIN
        SELECT @id=ProductId,@format=FormatId,@breakfast=Breakfast FROM @targets WHERE Position=@position;
        SET @groupId=NULL;
        SET @addGroup=N'Extras del plato';
        IF @selectedCategory IS NOT NULL AND (
            NOT EXISTS(SELECT 1 FROM dbo.ProductCategory WHERE CategoryId=@selectedCategory AND ProductId=@id)
            OR NOT EXISTS(SELECT 1 FROM dbo.SaleFormat WHERE Id=@format AND ProductId=@id AND DeletionDate IS NULL AND SaleableAsMain=1))
            THROW 51165,'Han cambiado los productos o formatos de la categoría. Vuelve a abrir Servicio.',1;

        IF NOT EXISTS(SELECT 1 FROM dbo.Product WITH (UPDLOCK,HOLDLOCK) WHERE Id=@id AND DeletionDate IS NULL AND Type=N'P')
            THROW 51153,'El plato ya no está disponible.',1;

        IF EXISTS(SELECT 1 FROM @notes)
           AND NOT EXISTS(SELECT 1 FROM @targets WHERE ProductId=@id AND Position<@position)
        BEGIN
            DECLARE @category nvarchar(120)=CONCAT(N'NOTAS DE PREPARACIÓN · ',@id);
            SELECT @groupId=Id FROM dbo.Category WITH (UPDLOCK,HOLDLOCK) WHERE Name=@category AND DeletionDate IS NULL;
            IF @groupId IS NOT NULL AND EXISTS (
                 SELECT 1 FROM dbo.Category WHERE Id=@groupId AND (ShowInPos=1 OR ShowInMenuConfiguration=1)
                 UNION ALL SELECT 1 FROM dbo.ProductCategory WHERE CategoryId=@groupId AND ProductId<>@id)
                THROW 51154,'La categoría de notas no es exclusiva de este producto.',1;
            IF @groupId IS NULL
            BEGIN
                INSERT dbo.Category(Name,StyleText,StyleBackColor,StyleImageId,ShowInPos,ShowInMenuConfiguration,ValidForAllPosGroups,ValidForAllSaleCenters)
                VALUES(@category,@category,N'0xFFBACDE2',@image,0,0,1,1);
                SET @groupId=CONVERT(int,SCOPE_IDENTITY());
            END;
            IF NOT EXISTS(SELECT 1 FROM dbo.ProductCategory WHERE ProductId=@id AND CategoryId=@groupId)
                INSERT dbo.ProductCategory(ProductId,CategoryId) VALUES(@id,@groupId);
            INSERT dbo.PredefinedNote(Text,ValidForAllGroups,Priority,ShowInPos,ShowInDigitalMenu,StyleText,StyleBackColor,StyleImageId)
            SELECT Text,0,0,1,0,Text,N'0xFFBACDE2',@image FROM @notes w
            WHERE NOT EXISTS(SELECT 1 FROM dbo.PredefinedNote n WHERE n.Text=w.Text AND n.DeletionDate IS NULL);
            IF EXISTS (SELECT 1 FROM @notes w JOIN dbo.PredefinedNote n ON n.Text=w.Text AND n.DeletionDate IS NULL WHERE n.ShowInPos=0)
                THROW 51155,'Una nota con el mismo nombre está deshabilitada en TPV.',1;
            INSERT dbo.PredefinedNotesGroups(PredefinedNoteId,ProductGroupType,ProductGroupId)
            SELECT n.Id,N'Category',@groupId FROM @notes w JOIN dbo.PredefinedNote n ON n.Text=w.Text AND n.DeletionDate IS NULL
            WHERE n.ValidForAllGroups=0 AND NOT EXISTS(SELECT 1 FROM dbo.PredefinedNotesGroups pg
                WHERE pg.PredefinedNoteId=n.Id AND pg.ProductGroupType=N'Category' AND pg.ProductGroupId=@groupId);
            UPDATE dbo.Product SET AskForPreparationNotes=1 WHERE Id=@id;
            SELECT @count=@count+COUNT(*) FROM @notes;
        END;

        IF @position=1 AND @data.exist('/options/@createExtra')=1
        BEGIN
            DECLARE @defaultExtraPrice decimal(12,3)=CASE WHEN @breakfast=1 THEN 0.20 ELSE 0 END;
            DECLARE @extraProduct int, @extraName nvarchar(100)=@data.value('(/options/@createExtra)[1]','nvarchar(100)');
            DECLARE @documentExtra bit=CONVERT(bit,@data.exist('/options[@documentExtra="1"]'));
            DECLARE @extraLabel nvarchar(100)=@extraName;
            IF @data.exist('/options[@customExtra="1"]')=1
            BEGIN
                IF @amount IS NULL OR @amount<0 OR NULLIF(LTRIM(RTRIM(@extraName)),N'') IS NULL
                    THROW 51163,'Indica el nombre y el precio del nuevo extra.',1;
                IF @documentExtra=0 AND EXISTS(SELECT 1 FROM dbo.Product WITH (UPDLOCK,HOLDLOCK) WHERE Name=@extraName AND DeletionDate IS NULL)
                    THROW 51164,'Ya existe un producto con ese nombre. Elige su formato como añadido existente.',1;
                IF @documentExtra=1
                BEGIN
                    IF LEN(@extraLabel)>80 THROW 51163,'El nombre de un añadido de carta admite hasta 80 caracteres.',1;
                    SET @extraName=CONCAT(N'EXTRA CARTA · ',@extraLabel);
                END;
                SET @defaultExtraPrice=@amount;
            END
            ELSE IF @extraName NOT IN (N'EXTRA DE QUESO',N'EXTRA DE TOMATE',N'EXTRA DE ACEITE',N'EXTRA DE MANTEQUILLA',N'EXTRA DE MERMELADA',N'EXTRA DE JAMÓN')
                THROW 51162,'Extra automático no reconocido.',1;
            SELECT @extraProduct=MIN(Id) FROM dbo.Product WITH (UPDLOCK,HOLDLOCK)
            WHERE Name=@extraName AND Type=N'P' AND DeletionDate IS NULL HAVING COUNT(*)=1;
            IF @extraProduct IS NULL AND EXISTS(SELECT 1 FROM dbo.Product WHERE Name=@extraName AND DeletionDate IS NULL)
                THROW 51160,'Hay un nombre de extra en uso que necesita revisión.',1;
            IF @extraProduct IS NULL
            BEGIN
                INSERT dbo.Product (Type,Name,PriceLookUpCode,IsSoldByWeight,AskForPreparationNotes,
                    OnQuantityChanged,StockControlMode,UseAsDirectSale,HasRestrictedAvailability,
                    ResetAvailabilityQuantity,IsEnabledForInternalOrders,CanBePurchased,AvgCostPrice,
                    Origin,PrintMode,CostPriceMode,FamilyId,VatId,IsSoldBySizeAndColor,
                    BarcodeSummary,CategorySummary,ShelfInfoReferenceUnits,StockUnitId,HasLotControl,
                    HasLotControlOnSale,AutomaticLotNeverExpire,GenerateAutomaticLot,AdjustIngredientsOnSale,
                    AllowCustomNoteInDigitalMenu,LabelLines,PreparationTypeId,PreparationOrderId)
                SELECT N'P',@extraName,N'',0,0,0,0,0,0,0,0,0,0,0,1,0,NULL,VatId,0,
                    N'',N'',N'',StockUnitId,0,0,0,0,0,0,REPLICATE(NCHAR(13)+NCHAR(10),4),PreparationTypeId,PreparationOrderId
                FROM dbo.Product WHERE Id=@id;
                SET @extraProduct=CONVERT(int,SCOPE_IDENTITY());
                INSERT dbo.ProductDataSheet(ProductId,[Text],ImageId) VALUES(@extraProduct,N'',@image);
                INSERT dbo.SaleFormat(Name,ProductId,SaleableAsMain,SaleableAsAddin,Ratio,IsBase,AskForAddins,
                    DocumentText,PreparationText,Priority,StyleText,StyleBackColor,StyleImageId)
                VALUES(@extraName,@extraProduct,0,1,1,1,0,@extraLabel,@extraLabel,0,@extraLabel,N'0xFFFFFFFF',@image);
            END;
            SELECT @addon=MIN(Id) FROM dbo.SaleFormat WHERE ProductId=@extraProduct AND IsBase=1
              AND DeletionDate IS NULL HAVING COUNT(*)=1;
            IF @addon IS NULL OR @extraProduct=@id
                THROW 51161,'El extra seleccionado necesita un formato base único.',1;
            IF @documentExtra=1 AND
                (EXISTS(SELECT 1 FROM dbo.SaleFormat WHERE Id=@addon AND SaleableAsMain=1)
                 OR EXISTS(SELECT 1 FROM dbo.SaleFormatPrice fp JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId
                           WHERE pl.DeletionDate IS NULL AND fp.SaleFormatId=@addon AND fp.Addin<>@defaultExtraPrice))
                THROW 51164,'El añadido de carta ya existe con otro precio o se vende por separado. Revísalo en Ágora.',1;

            UPDATE dbo.SaleFormat SET SaleableAsAddin=1 WHERE Id=@addon;
            UPDATE fp SET Addin=@defaultExtraPrice,UpdatedAt=SYSUTCDATETIME()
            FROM dbo.SaleFormatPrice fp JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
            WHERE fp.SaleFormatId=@addon AND fp.Addin IS NULL;
            INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Addin,MenuItem,UpdatedAt)
            SELECT Id,@addon,@defaultExtraPrice,0,SYSUTCDATETIME() FROM dbo.PriceList pl WHERE DeletionDate IS NULL
            AND NOT EXISTS(SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.PriceListId=pl.Id AND fp.SaleFormatId=@addon);
        END;

        IF @addon>0
        BEGIN
            IF NOT EXISTS(SELECT 1 FROM dbo.SaleFormat WHERE Id=@format AND ProductId=@id AND DeletionDate IS NULL AND SaleableAsMain=1)
               OR NOT EXISTS(SELECT 1 FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
                             WHERE f.Id=@addon AND f.ProductId<>@id AND f.DeletionDate IS NULL)
               OR (@keepPrice=0 AND (@amount IS NULL OR @amount<0))
                THROW 51156,'Revisa el formato del plato y el añadido elegido.',1;
            IF NOT EXISTS(SELECT 1 FROM dbo.PriceList WHERE DeletionDate IS NULL)
                THROW 51157,'No hay tarifas activas para guardar el precio del añadido.',1;
            IF @keepPrice=1 AND (NOT EXISTS(SELECT 1 FROM dbo.SaleFormat WHERE Id=@addon AND SaleableAsAddin=1)
                OR EXISTS (SELECT 1 FROM dbo.PriceList pl WHERE pl.DeletionDate IS NULL AND NOT EXISTS (
                     SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.PriceListId=pl.Id AND fp.SaleFormatId=@addon AND fp.Addin>=0)))
                THROW 51159,'El extra debe estar habilitado y tener precio de añadido en todas las tarifas activas.',1;
            DECLARE @maxExtras int=1;
            IF @breakfast=1
            BEGIN
                SET @addGroup=N'Extras del desayuno';
                SET @maxExtras=6;
            END;
            SELECT @role=MIN(Id) FROM dbo.AddinRole WHERE Name=@addGroup AND SaleFormatId=@format;
            IF @role IS NULL
            BEGIN
                INSERT dbo.AddinRole(Name,MaxAddins,MinAddins,AdditionMode,UsePreparationType,StyleText,StyleBackColor,StyleImageId,SaleFormatId,AddinRoleIndex)
                SELECT @addGroup,@maxExtras,0,0,0,@addGroup,N'0xFFBACDE2',@image,@format,COALESCE(MAX(AddinRoleIndex),-1)+1
                FROM dbo.AddinRole WHERE SaleFormatId=@format;
                SET @role=CONVERT(int,SCOPE_IDENTITY());
            END;
            IF NOT EXISTS(SELECT 1 FROM dbo.AddinRoleAddin WHERE AddinRoleId=@role AND AddinId=@addon)
                INSERT dbo.AddinRoleAddin(AddinRoleId,AddinId,AddinIndex)
                SELECT @role,@addon,COALESCE(MAX(AddinIndex),-1)+1 FROM dbo.AddinRoleAddin WHERE AddinRoleId=@role;
            UPDATE dbo.SaleFormat SET SaleableAsAddin=1 WHERE Id=@addon;
            UPDATE dbo.SaleFormat SET AskForAddins=1 WHERE Id=@format;
            IF @keepPrice=0 AND @position=1 BEGIN
            UPDATE fp SET Addin=@amount,UpdatedAt=SYSUTCDATETIME()
            FROM dbo.SaleFormatPrice fp JOIN dbo.PriceList p ON p.Id=fp.PriceListId AND p.DeletionDate IS NULL
            WHERE fp.SaleFormatId=@addon;
            INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Addin,MenuItem,UpdatedAt)
            SELECT Id,@addon,@amount,0,SYSUTCDATETIME() FROM dbo.PriceList p WHERE DeletionDate IS NULL
            AND NOT EXISTS (SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.PriceListId=p.Id AND fp.SaleFormatId=@addon);
            END;
            SET @count+=1;
        END;
        SET @position+=1;
    END;
END
ELSE IF @data.exist('/removeOptions')=1
BEGIN
    DECLARE @removeCategory int=@data.value('(/removeOptions/@category)[1]','int'),
            @removeKind nvarchar(8)=@data.value('(/removeOptions/@kind)[1]','nvarchar(8)'),
            @removeOption int=@data.value('(/removeOptions/@option)[1]','int');
    DECLARE @removeTargets table (FormatId int PRIMARY KEY, ProductId int NOT NULL);
    INSERT @removeTargets(FormatId,ProductId)
    SELECT t.value('(@format)[1]','int'),t.value('(@id)[1]','int')
    FROM @data.nodes('/removeOptions/target') AS x(t);

    IF ISNULL(@removeOption,0)<=0 OR ISNULL(@removeKind,N'') NOT IN (N'addon',N'note')
        THROW 51166,'Elige un añadido o una nota para quitar.',1;
    IF NOT EXISTS(SELECT 1 FROM @removeTargets)
       OR NOT EXISTS(SELECT 1 FROM dbo.Category WHERE Id=@removeCategory AND DeletionDate IS NULL AND ShowInPos=1)
       OR EXISTS(
           SELECT 1 FROM @removeTargets t WHERE NOT EXISTS (
               SELECT 1 FROM dbo.ProductCategory pc JOIN dbo.Product p ON p.Id=pc.ProductId
               JOIN dbo.SaleFormat f ON f.ProductId=p.Id
               WHERE pc.CategoryId=@removeCategory AND pc.ProductId=t.ProductId
                 AND p.DeletionDate IS NULL AND p.Type=N'P' AND f.Id=t.FormatId
                 AND f.DeletionDate IS NULL AND f.SaleableAsMain=1))
        THROW 51165,'Han cambiado los productos o formatos de la categoría. Vuelve a abrir Servicio.',1;

    IF @removeKind=N'addon'
    BEGIN
        DECLARE @affectedRoles table (Id int NOT NULL);
        DELETE a OUTPUT deleted.AddinRoleId INTO @affectedRoles
        FROM dbo.AddinRoleAddin a JOIN dbo.AddinRole r ON r.Id=a.AddinRoleId
        JOIN @removeTargets t ON t.FormatId=r.SaleFormatId
        WHERE a.AddinId=@removeOption;
        SET @count=@@ROWCOUNT;

        IF EXISTS (
            SELECT 1 FROM @affectedRoles affected JOIN dbo.AddinRole r ON r.Id=affected.Id
            CROSS APPLY (SELECT COUNT(*) AS Remaining FROM dbo.AddinRoleAddin a WHERE a.AddinRoleId=r.Id) totals
            WHERE totals.Remaining>0 AND totals.Remaining<r.MinAddins)
            THROW 51167,'El grupo quedaría con menos opciones que su mínimo obligatorio. Ajusta ese mínimo en Ágora.',1;

        DECLARE @affectedFormats table (Id int);
        DELETE r OUTPUT deleted.SaleFormatId INTO @affectedFormats
        FROM dbo.AddinRole r
        WHERE EXISTS(SELECT 1 FROM @affectedRoles affected WHERE affected.Id=r.Id)
          AND NOT EXISTS(SELECT 1 FROM dbo.AddinRoleAddin a WHERE a.AddinRoleId=r.Id);

        UPDATE f SET AskForAddins=0
        FROM dbo.SaleFormat f
        WHERE EXISTS(SELECT 1 FROM @affectedFormats affected WHERE affected.Id=f.Id)
          AND NOT EXISTS(SELECT 1 FROM dbo.AddinRole r WHERE r.SaleFormatId=f.Id);
    END
    ELSE
    BEGIN
        DELETE g FROM dbo.PredefinedNotesGroups g
        JOIN dbo.PredefinedNote n ON n.Id=g.PredefinedNoteId AND n.ValidForAllGroups=0
        JOIN dbo.Category c ON c.Id=g.ProductGroupId AND c.DeletionDate IS NULL
            AND c.ShowInPos=0 AND c.ShowInMenuConfiguration=0
        JOIN dbo.ProductCategory pc ON pc.CategoryId=c.Id
        WHERE g.ProductGroupType=N'Category' AND n.Id=@removeOption
          AND c.Name=CONCAT(N'NOTAS DE PREPARACIÓN · ',pc.ProductId)
          AND EXISTS(SELECT 1 FROM @removeTargets t WHERE t.ProductId=pc.ProductId)
          AND NOT EXISTS(SELECT 1 FROM dbo.ProductCategory other WHERE other.CategoryId=c.Id AND other.ProductId<>pc.ProductId);
        SET @count=@@ROWCOUNT;
    END;
END


ELSE IF @data.exist('/addonPrices')=1 OR @data.exist('/undoAddonPrices')=1
BEGIN
    DECLARE @priceChanges table (
        FormatId int, TariffId int, Previous decimal(12,3), CurrentPrice decimal(12,3), UpdatedAt datetime2(7),
        PRIMARY KEY(FormatId,TariffId)
    );
    IF @data.exist('/undoAddonPrices')=1
    BEGIN
        DECLARE @restorePrices table (
            FormatId int, TariffId int, Previous decimal(12,3), CurrentPrice decimal(12,3) NOT NULL,
            UpdatedAt datetime2(7) NOT NULL, PRIMARY KEY(FormatId,TariffId)
        );
        INSERT @restorePrices
        SELECT t.value('(@format)[1]','int'), t.value('(@tariff)[1]','int'),
               t.value('(@previous)[1]','decimal(12,3)'),t.value('(@current)[1]','decimal(12,3)'),
               CONVERT(datetime2(7),SUBSTRING(t.value('(@stamp)[1]','varchar(34)'),2,33),121)
        FROM @data.nodes('/undoAddonPrices/target') AS x(t);

        UPDATE fp SET Addin=r.Previous, UpdatedAt=SYSUTCDATETIME()
        FROM dbo.SaleFormatPrice fp WITH (UPDLOCK,HOLDLOCK)
        JOIN @restorePrices r ON r.FormatId=fp.SaleFormatId AND r.TariffId=fp.PriceListId
        WHERE fp.Addin=r.CurrentPrice AND fp.UpdatedAt=r.UpdatedAt;
        SET @count=@@ROWCOUNT;
        IF @count=0 OR @count<>(SELECT COUNT(*) FROM @restorePrices)
            THROW 51170,'Algún precio cambió desde esta publicación. No se ha deshecho el lote.',1;
    END
    ELSE
    BEGIN
        DECLARE @addonFormats table (Id int PRIMARY KEY, Price decimal(12,3) NOT NULL);
        INSERT @addonFormats
        SELECT t.value('(@id)[1]','int'),t.value('(@price)[1]','decimal(12,3)')
        FROM @data.nodes('/addonPrices/target') AS x(t);

        IF NOT EXISTS(SELECT 1 FROM @addonFormats) OR EXISTS(SELECT 1 FROM @addonFormats WHERE Price<0)
            THROW 51168,'Selecciona los añadidos e indica un precio válido.',1;
        IF EXISTS (
            SELECT 1 FROM @addonFormats a WHERE NOT EXISTS (
                SELECT 1 FROM dbo.SaleFormat f WITH (UPDLOCK,HOLDLOCK)
                JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
                WHERE f.Id=a.Id AND f.DeletionDate IS NULL AND f.SaleableAsAddin=1))
            THROW 51169,'Algún añadido ya no está activo. Vuelve a abrir los precios de añadidos.',1;
        IF NOT EXISTS(SELECT 1 FROM dbo.PriceList WHERE DeletionDate IS NULL)
            THROW 51157,'No hay tarifas activas para guardar el precio del añadido.',1;

        UPDATE fp SET Addin=a.Price, UpdatedAt=SYSUTCDATETIME()
        OUTPUT inserted.SaleFormatId,inserted.PriceListId,deleted.Addin,inserted.Addin,inserted.UpdatedAt INTO @priceChanges
        FROM dbo.SaleFormatPrice fp JOIN dbo.PriceList p ON p.Id=fp.PriceListId AND p.DeletionDate IS NULL
        JOIN @addonFormats a ON a.Id=fp.SaleFormatId
        WHERE fp.Addin IS NULL OR fp.Addin<>a.Price;

        INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Addin,MenuItem,UpdatedAt)
        OUTPUT inserted.SaleFormatId,inserted.PriceListId,NULL,inserted.Addin,inserted.UpdatedAt INTO @priceChanges
        SELECT p.Id,a.Id,a.Price,0,SYSUTCDATETIME()
        FROM dbo.PriceList p CROSS JOIN @addonFormats a WHERE p.DeletionDate IS NULL
          AND NOT EXISTS(SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.PriceListId=p.Id AND fp.SaleFormatId=a.Id);
    END;
END
ELSE THROW 51158,'Operación de servicio desconocida.',1;
COMMIT TRANSACTION;
IF @data.exist('/addonPrices')=1
    SELECT FormatId,TariffId,Previous,CurrentPrice,CONCAT('v',CONVERT(varchar(33),UpdatedAt,121)) AS Stamp
    FROM @priceChanges ORDER BY FormatId,TariffId FOR JSON PATH, INCLUDE_NULL_VALUES;
ELSE
    SELECT @count;
END TRY
BEGIN CATCH
IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
THROW;
END CATCH;
