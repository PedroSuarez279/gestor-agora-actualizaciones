SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @centerId int = ?, @referenceId int = ?, @name nvarchar(120) = ?, @locations xml = CONVERT(xml, ?);
DECLARE @nextIndex int, @added int, @created bit = 0, @planId int = 0;
DECLARE @planName nvarchar(120) = @locations.value('(/tables/@plan)[1]', 'nvarchar(120)');
DECLARE @tariff int = @locations.value('(/tables/@tariff)[1]', 'int'),
        @warehouse int = @locations.value('(/tables/@warehouse)[1]', 'int'),
        @priority int = @locations.value('(/tables/@priority)[1]', 'int'),
        @styleText nvarchar(100) = @locations.value('(/tables/@styleText)[1]', 'nvarchar(100)'),
        @styleColor nvarchar(10) = @locations.value('(/tables/@styleColor)[1]', 'nvarchar(10)');
DECLARE @removed int = 0;
DECLARE @remove table (Name nvarchar(120) NOT NULL PRIMARY KEY);
INSERT @remove (Name)
SELECT n.value('(@name)[1]', 'nvarchar(120)') FROM @locations.nodes('/tables/remove') AS items(n);
DECLARE @requested table (Position int PRIMARY KEY, Name nvarchar(120) NOT NULL UNIQUE);
DECLARE @offerLabels table (Label nvarchar(243) NOT NULL);
DECLARE @categories table (Id int PRIMARY KEY, Label nvarchar(243) NOT NULL, IsGlobal bit NOT NULL);
DECLARE @expand table (Id int PRIMARY KEY);
INSERT @requested (Position, Name)
SELECT n.value('(@position)[1]', 'int'), n.value('(@name)[1]', 'nvarchar(120)')
FROM @locations.nodes('/tables/table') AS items(n);
INSERT @offerLabels (Label)
SELECT n.value('(@label)[1]', 'nvarchar(243)') FROM @locations.nodes('/tables/offer/category') AS items(n);

DECLARE @schemaVersion nvarchar(80);
SELECT TOP (1) @schemaVersion=version FROM dbo.DBVersion
WHERE version IS NOT NULL
ORDER BY TRY_CONVERT(int,PARSENAME(version,3)) DESC,
         TRY_CONVERT(int,PARSENAME(version,2)) DESC,
         TRY_CONVERT(int,PARSENAME(version,1)) DESC;
IF ISNULL(@schemaVersion,N'') NOT IN (N'873.0.0',N'910.0.0')
    THROW 51040, 'La versión de esquema de Ágora no coincide con la verificada.', 1;
IF @name = N'' OR EXISTS (SELECT 1 FROM @requested WHERE Name = N'')
    THROW 51041, 'El centro y las mesas deben tener nombre.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF @centerId = 0
    BEGIN
        IF EXISTS (SELECT 1 FROM dbo.SaleCenter WITH (UPDLOCK, HOLDLOCK) WHERE Name = @name AND DeletionDate IS NULL)
            THROW 51042, 'Ya existe un centro con ese nombre. Léelo desde Ágora antes de publicar.', 1;
        IF NOT EXISTS (SELECT 1 FROM dbo.PriceList WHERE Id = @tariff AND DeletionDate IS NULL)
            OR NOT EXISTS (SELECT 1 FROM dbo.Warehouse WHERE Id = @warehouse AND DeletionDate IS NULL)
            THROW 51045, 'Selecciona una tarifa y un almacén activos.', 1;

        INSERT dbo.SaleCenter (Name, TicketPrinterType, BasicInvoicePrinterType, StandardInvoicePrinterType,
            DeliveryNotePrinterType, AskForTableCompanions, AskForFriendlyName, Priority,
            StartTakeOutOrderOnOpenTicket, MinTableCompanionAmount, LocationButtonAmountMode,
            StyleText, StyleBackColor, EnableInactivityConfiguration, MinutesInactivityConfiguration,
            DefaultPriceListId, CurrentPriceListId, WarehouseId, ValidForAllPosGroups, StyleImageId)
        SELECT @name, ref.TicketPrinterType, ref.BasicInvoicePrinterType, ref.StandardInvoicePrinterType,
            ref.DeliveryNotePrinterType, ref.AskForTableCompanions, ref.AskForFriendlyName,
            @priority,
            ref.StartTakeOutOrderOnOpenTicket, ref.MinTableCompanionAmount, ref.LocationButtonAmountMode,
            @styleText, @styleColor, ref.EnableInactivityConfiguration, ref.MinutesInactivityConfiguration,
            @tariff, @tariff, @warehouse, ref.ValidForAllPosGroups, ref.StyleImageId
        FROM dbo.SaleCenter ref
        WHERE ref.Id = @referenceId AND ref.DeletionDate IS NULL;
        IF @@ROWCOUNT <> 1
            THROW 51043, 'El centro de referencia ya no está disponible.', 1;
        SET @centerId = CONVERT(int, SCOPE_IDENTITY());
        SET @created = 1;

        INSERT dbo.SaleCenterPosGroups (SaleCenterId, PosGroupId)
        SELECT @centerId, mapping.PosGroupId FROM dbo.SaleCenterPosGroups mapping WHERE mapping.SaleCenterId = @referenceId;
    END
    ELSE IF NOT EXISTS (SELECT 1 FROM dbo.SaleCenter WITH (UPDLOCK, HOLDLOCK) WHERE Id = @centerId AND DeletionDate IS NULL)
        THROW 51044, 'El centro de venta ya no está activo en Ágora.', 1;

    IF @created=1 AND @locations.exist('/tables/@copyRoutesFrom')=1
    BEGIN
        DECLARE @routeSource int=@locations.value('(/tables/@copyRoutesFrom)[1]','int');
        IF NOT EXISTS (SELECT 1 FROM dbo.SaleCenter WHERE Id=@routeSource AND DeletionDate IS NULL)
            THROW 51046, 'El centro de origen de las rutas ya no está activo.', 1;
        INSERT dbo.KitchenPrinterSaleCenter(KitchenPrinterId,SaleCenterId)
        SELECT DISTINCT mapping.KitchenPrinterId,@centerId
        FROM dbo.KitchenPrinterSaleCenter mapping
        JOIN dbo.KitchenPrinter k ON k.Id=mapping.KitchenPrinterId
        JOIN dbo.Pos p ON p.Id=k.PosId AND p.DeletionDate IS NULL
        WHERE mapping.SaleCenterId=@routeSource AND k.ValidForAllSaleCenters=0;
    END;

    SELECT @nextIndex = ISNULL(MAX(SaleLocationIndex), -1) FROM dbo.SaleLocation WITH (UPDLOCK, HOLDLOCK)
    WHERE SaleCenterId = @centerId;
    INSERT dbo.SaleLocation (SaleCenterId, Name, SaleLocationIndex)
    SELECT @centerId, wanted.Name, @nextIndex + ROW_NUMBER() OVER (ORDER BY wanted.Position)
    FROM @requested wanted
    WHERE NOT EXISTS (SELECT 1 FROM dbo.SaleLocation existing WHERE existing.SaleCenterId = @centerId AND existing.Name = wanted.Name);
    SET @added = @@ROWCOUNT;

    INSERT @categories (Id, Label, IsGlobal)
    SELECT c.Id,
           CASE WHEN parent.Id IS NULL THEN c.Name ELSE parent.Name + N' ' + NCHAR(8250) + N' ' + c.Name END,
           c.ValidForAllSaleCenters
    FROM dbo.Category c WITH (UPDLOCK, HOLDLOCK)
    LEFT JOIN dbo.Category parent ON parent.Id = c.ParentCategoryId AND parent.DeletionDate IS NULL
    WHERE c.DeletionDate IS NULL AND c.ShowInPos = 1;

    IF EXISTS (
        SELECT 1 FROM @offerLabels desired
        WHERE (SELECT COUNT(*) FROM @categories c WHERE c.Label = desired.Label) <> 1
    ) THROW 51046, 'Alguna categoría seleccionada no existe, no está visible en el TPV o es ambigua.', 1;

    INSERT @expand (Id)
    SELECT c.Id FROM @categories c WHERE c.IsGlobal = 1
      AND NOT EXISTS (SELECT 1 FROM @offerLabels desired WHERE desired.Label = c.Label);

    -- An excluded global category must remain available in every other active center.
    INSERT dbo.CategorySaleCenters (CategoryId, SaleCenterId)
    SELECT c.Id, center.Id FROM @expand c CROSS JOIN dbo.SaleCenter center
    WHERE center.DeletionDate IS NULL AND center.Id <> @centerId
      AND NOT EXISTS (SELECT 1 FROM dbo.CategorySaleCenters existing
                      WHERE existing.CategoryId = c.Id AND existing.SaleCenterId = center.Id);
    UPDATE c SET ValidForAllSaleCenters = 0 FROM dbo.Category c JOIN @expand x ON x.Id = c.Id;

    DELETE mapping FROM dbo.CategorySaleCenters mapping
    JOIN @categories c ON c.Id = mapping.CategoryId
    WHERE mapping.SaleCenterId = @centerId
      AND NOT EXISTS (SELECT 1 FROM @offerLabels desired WHERE desired.Label = c.Label);

    INSERT dbo.CategorySaleCenters (CategoryId, SaleCenterId)
    SELECT c.Id, @centerId FROM @categories c
    WHERE c.IsGlobal = 0 AND EXISTS (SELECT 1 FROM @offerLabels desired WHERE desired.Label = c.Label)
      AND NOT EXISTS (SELECT 1 FROM dbo.CategorySaleCenters existing
                      WHERE existing.CategoryId = c.Id AND existing.SaleCenterId = @centerId);

    IF @planName IS NOT NULL
    BEGIN
        DECLARE @map xml, @mapText nvarchar(max), @previousMap nvarchar(max), @matches int;
        IF NOT EXISTS (SELECT 1 FROM @requested)
            THROW 51047, 'El plano necesita al menos una mesa.', 1;

        SET @map = (
            SELECT
                (SELECT 1348 AS [@width], 750 AS [@height], 'fit' AS [@resizeMode]
                 FOR XML PATH('size'), TYPE),
                'SmallTile01' AS [background],
                (SELECT
                    item.n.value('(@x)[1]', 'int') AS [@x],
                    item.n.value('(@y)[1]', 'int') AS [@y],
                    @centerId AS [@saleCenterId],
                    loc.Name AS [@saleLocationName],
                    item.n.value('(@image)[1]', 'varchar(20)') AS [@image],
                    0 AS [@rotation],
                    item.n.value('(@dx)[1]', 'int') AS [@deltaX],
                    item.n.value('(@dy)[1]', 'int') AS [@deltaY]
                 FROM @locations.nodes('/tables/table') AS item(n)
                 JOIN dbo.SaleLocation loc ON loc.SaleCenterId = @centerId
                    AND loc.Name = item.n.value('(@name)[1]', 'nvarchar(120)')
                 ORDER BY item.n.value('(@position)[1]', 'int')
                 FOR XML PATH('table'), ROOT('tables'), TYPE),
                (SELECT '' FOR XML PATH('furnitures'), TYPE)
            FOR XML PATH('map'), TYPE
        );
        SET @mapText = CONVERT(nvarchar(max), @map);
        SELECT @matches = COUNT(*), @planId = ISNULL(MAX(Id), 0)
        FROM dbo.Map WITH (UPDLOCK, HOLDLOCK) WHERE Name = @planName;
        IF @matches > 1
            THROW 51048, 'Hay varios planos con ese nombre. Elige otro nombre.', 1;
        IF @matches = 1
        BEGIN
            SELECT @previousMap = XmlSerialization FROM dbo.Map WHERE Id = @planId;
            IF @previousMap IS NULL OR CONVERT(varbinary(max), @previousMap) <> CONVERT(varbinary(max), @mapText)
            BEGIN
                DECLARE @oldXml xml = TRY_CONVERT(xml, @previousMap);
                IF @oldXml IS NULL
                   OR @oldXml.exist('/map/size[@width=1348 and @height=750 and @resizeMode="fit"]') = 0
                   OR @oldXml.exist('/map/background[text()="SmallTile01"]') = 0
                   OR @oldXml.exist('/map/customBackground') = 1
                   OR @oldXml.exist('/map/furnitures/furniture') = 1
                   OR @oldXml.exist('/map/tables/table') = 0
                   OR EXISTS (
                       SELECT 1 FROM @oldXml.nodes('/map/tables/table') AS old(item)
                       WHERE ISNULL(TRY_CONVERT(int, old.item.value('(@saleCenterId)[1]', 'nvarchar(30)')), -1) <> @centerId
                   )
                    THROW 51049, 'Ya existe un plano incompatible con ese nombre. Elige otro nombre.', 1;
                UPDATE dbo.Map SET XmlSerialization = @mapText WHERE Id = @planId;
            END;
        END
        ELSE
        BEGIN
            INSERT dbo.Map (Name, XmlSerialization, Priority, ValidForAllPosGroups)
            SELECT @planName, @mapText, 0, ValidForAllPosGroups FROM dbo.SaleCenter WHERE Id = @centerId;
            SET @planId = CONVERT(int, SCOPE_IDENTITY());
            INSERT dbo.MapPosGroups (MapId, PosGroupId)
            SELECT @planId, PosGroupId FROM dbo.SaleCenterPosGroups WHERE SaleCenterId = @centerId;
        END
    END

    IF EXISTS (SELECT 1 FROM @remove)
    BEGIN
        IF @planId = 0 OR EXISTS (SELECT 1 FROM @remove r JOIN @requested w ON w.Name = r.Name)
            THROW 51050, 'La lista de mesas que se van a sustituir es inválida.', 1;
        IF EXISTS (
            SELECT 1 FROM dbo.SaleLocation loc
            WHERE loc.SaleCenterId = @centerId
              AND NOT EXISTS (SELECT 1 FROM @requested w WHERE w.Name = loc.Name)
              AND NOT EXISTS (SELECT 1 FROM @remove r WHERE r.Name = loc.Name)
        )
            THROW 51051, 'Las ubicaciones del centro han cambiado. Vuelve a publicar para revisar la lista.', 1;
        IF EXISTS (SELECT 1 FROM dbo.Ticket t JOIN @remove r ON r.Name = t.SaleLocationName
                   WHERE t.SaleCenterId = @centerId AND t.FrozenDate IS NULL)
            THROW 51052, 'Hay una cuenta abierta en una de las mesas que se van a quitar.', 1;
        IF EXISTS (SELECT 1 FROM dbo.Appointment a JOIN @remove r ON r.Name = a.SaleLocationName
                   WHERE a.SaleCenterId = @centerId AND a.Date >= CONVERT(date, GETDATE())
                     AND a.CloserPosId IS NULL AND a.CloserUserId IS NULL)
            THROW 51053, 'Hay una reserva pendiente en una de las mesas que se van a quitar.', 1;
        IF EXISTS (SELECT 1 FROM dbo.Pos p JOIN @remove r ON r.Name = p.DefaultSaleLocationName
                   WHERE p.DefaultSaleCenterId = @centerId AND p.DeletionDate IS NULL)
           OR EXISTS (SELECT 1 FROM dbo.SmartMenuOrderSettings s JOIN @remove r ON r.Name = s.NewOrderSaleLocationName
                   WHERE s.NewOrderSaleCenterId = @centerId AND s.DeletionDate IS NULL)
           OR EXISTS (SELECT 1 FROM dbo.InternalSupplier s JOIN @remove r ON r.Name = s.SaleLocationName
                   WHERE s.SaleCenterId = @centerId AND s.DeletionDate IS NULL)
            THROW 51054, 'Una de las mesas está asignada en una configuración activa de Ágora.', 1;
        IF EXISTS (
            SELECT 1 FROM dbo.Map m
            CROSS APPLY (SELECT TRY_CONVERT(xml, m.XmlSerialization) AS Layout) x
            CROSS APPLY x.Layout.nodes('/map/tables/table') AS elements(n)
            JOIN @remove r ON r.Name = elements.n.value('(@saleLocationName)[1]', 'nvarchar(120)')
            WHERE m.Id <> @planId
              AND TRY_CONVERT(int, elements.n.value('(@saleCenterId)[1]', 'nvarchar(30)')) = @centerId
        )
            THROW 51055, 'Otro plano de Ágora utiliza alguna de las mesas que se van a quitar.', 1;
        DELETE loc FROM dbo.SaleLocation loc JOIN @remove r ON r.Name = loc.Name
        WHERE loc.SaleCenterId = @centerId;
        SET @removed = @@ROWCOUNT;
    END

    -- NHibernate materializes Locations as a zero-based list. Gaps become null entries.
    DECLARE @orderedLocations table (OldIndex int PRIMARY KEY, NewIndex int NOT NULL);
    INSERT @orderedLocations (OldIndex, NewIndex)
    SELECT SaleLocationIndex, ROW_NUMBER() OVER (ORDER BY SaleLocationIndex) - 1
    FROM dbo.SaleLocation WHERE SaleCenterId = @centerId;

    IF EXISTS (SELECT 1 FROM @orderedLocations WHERE OldIndex <> NewIndex)
    BEGIN
        DECLARE @offset bigint;
        SELECT @offset = 1 + CONVERT(bigint, MAX(OldIndex)) + MAX(NewIndex) FROM @orderedLocations;
        -- Park rows above both ranges before assigning the final indexes.
        UPDATE dbo.SaleLocation SET SaleLocationIndex = SaleLocationIndex + @offset
        WHERE SaleCenterId = @centerId;
        UPDATE loc SET SaleLocationIndex = ordering.NewIndex
        FROM dbo.SaleLocation loc
        JOIN @orderedLocations ordering ON loc.SaleLocationIndex = ordering.OldIndex + @offset
        WHERE loc.SaleCenterId = @centerId;
    END

    COMMIT TRANSACTION;
    SELECT @centerId AS CenterId, @added AS Added, @created AS Created, @planId AS PlanId, @removed AS Removed;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
