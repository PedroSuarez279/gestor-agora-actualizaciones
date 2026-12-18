SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @request xml=CONVERT(xml,?), @group nvarchar(100)=N'Licor del carajillo',
        @image uniqueidentifier='00000000-0000-0000-0000-000000000000', @count int;
DECLARE @targets table (Id int PRIMARY KEY, ProductId int NOT NULL);
DECLARE @wanted table (Label nvarchar(30), Name nvarchar(100) PRIMARY KEY, Position int);
DECLARE @choices table (Name nvarchar(100) PRIMARY KEY, ProductId int);
DECLARE @created table (Id int, Name nvarchar(100));
DECLARE @groups table (Id int PRIMARY KEY);
INSERT @wanted VALUES (N'BAILEYS',N'BAILEYS (CARAJILLO)',0),(N'COÑAC',N'COÑAC (CARAJILLO)',1),(N'WHISKY',N'WHISKY (CARAJILLO)',2);
IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version = N'873.0.0')
    THROW 51130, 'Versión de esquema sin verificar.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    INSERT @targets
    SELECT f.Id,p.Id FROM dbo.SaleFormat f WITH (UPDLOCK,HOLDLOCK)
    JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL AND p.Type=N'P'
    WHERE f.DeletionDate IS NULL AND f.SaleableAsMain=1
      AND (UPPER(LTRIM(RTRIM(f.StyleText)))=N'CARAJILLO' OR UPPER(f.Name) LIKE N'% · CARAJILLO'
           OR (f.IsBase=1 AND UPPER(LTRIM(RTRIM(p.Name)))=N'CARAJILLO'))
      AND (@request.exist('/carajillo/product')=0 OR EXISTS (
          SELECT 1 FROM @request.nodes('/carajillo/product') AS x(n) WHERE n.value('(@id)[1]','int')=p.Id));
    IF NOT EXISTS (SELECT 1 FROM @targets)
    BEGIN
        COMMIT TRANSACTION;
        SELECT 0;
        RETURN;
    END

    INSERT @choices
    SELECT w.Name,p.Id FROM @wanted w JOIN dbo.Product p WITH (UPDLOCK,HOLDLOCK)
      ON p.Name=w.Name AND p.DeletionDate IS NULL;
    IF EXISTS (
        SELECT 1 FROM @choices c WHERE NOT EXISTS (
            SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=c.ProductId AND f.Name=c.Name
              AND f.DeletionDate IS NULL AND f.IsBase=1 AND f.SaleableAsMain=0 AND f.SaleableAsAddin=1))
        THROW 51131, 'Un nombre reservado del carajillo ya está en uso.', 1;

    INSERT dbo.Product (Type, Name, PriceLookUpCode, IsSoldByWeight, AskForPreparationNotes,
        OnQuantityChanged, StockControlMode, UseAsDirectSale, HasRestrictedAvailability,
        ResetAvailabilityQuantity, IsEnabledForInternalOrders, CanBePurchased, AvgCostPrice,
        Origin, PrintMode, CostPriceMode, FamilyId, VatId, IsSoldBySizeAndColor,
        BarcodeSummary, CategorySummary, ShelfInfoReferenceUnits, StockUnitId, HasLotControl,
        HasLotControlOnSale, AutomaticLotNeverExpire, GenerateAutomaticLot, AdjustIngredientsOnSale,
        AllowCustomNoteInDigitalMenu, LabelLines, PreparationTypeId, PreparationOrderId)
    OUTPUT inserted.Id,inserted.Name INTO @created
    SELECT N'P',w.Name,N'',0,0,0,0,0,0,0,0,0,0,0,1,0,NULL,ref.VatId,0,
        N'',N'',N'',ref.StockUnitId,0,0,0,0,0,0,REPLICATE(NCHAR(13)+NCHAR(10),4),
        ref.PreparationTypeId,ref.PreparationOrderId
    FROM @wanted w CROSS JOIN (
        SELECT TOP (1) p.VatId,p.StockUnitId,p.PreparationTypeId,p.PreparationOrderId
        FROM @targets t JOIN dbo.Product p ON p.Id=t.ProductId ORDER BY t.Id
    ) ref WHERE NOT EXISTS(SELECT 1 FROM @choices c WHERE c.Name=w.Name);

    INSERT dbo.ProductDataSheet(ProductId,[Text],ImageId) SELECT Id,N'',@image FROM @created;
    INSERT dbo.SaleFormat (Name,ProductId,SaleableAsMain,SaleableAsAddin,Ratio,IsBase,AskForAddins,
        DocumentText,PreparationText,Priority,StyleText,StyleBackColor,StyleImageId)
    SELECT w.Name,c.Id,0,1,1,1,0,w.Label,w.Label,0,w.Label,N'0xFFFFFFFF',@image
    FROM @created c JOIN @wanted w ON w.Name=c.Name;
    INSERT @choices SELECT Name,Id FROM @created;

    INSERT dbo.SaleFormatPrice (PriceListId,SaleFormatId,Addin,MenuItem,UpdatedAt)
    SELECT pl.Id,f.Id,0,0,SYSUTCDATETIME() FROM @choices c
    JOIN dbo.SaleFormat f ON f.ProductId=c.ProductId AND f.Name=c.Name AND f.IsBase=1 AND f.DeletionDate IS NULL
    CROSS JOIN dbo.PriceList pl WHERE pl.DeletionDate IS NULL
      AND NOT EXISTS (SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.PriceListId=pl.Id AND fp.SaleFormatId=f.Id);

    INSERT dbo.AddinRole (Name,MaxAddins,MinAddins,AdditionMode,UsePreparationType,StyleText,StyleBackColor,StyleImageId,SaleFormatId,AddinRoleIndex)
    SELECT @group,1,1,0,0,@group,N'0xFFBACDE2',@image,t.Id,
           (SELECT ISNULL(MAX(r.AddinRoleIndex),-1)+1 FROM dbo.AddinRole r WHERE r.SaleFormatId=t.Id)
    FROM @targets t WHERE NOT EXISTS(SELECT 1 FROM dbo.AddinRole r WHERE r.SaleFormatId=t.Id AND r.Name=@group);

    INSERT @groups
    SELECT r.Id FROM dbo.AddinRole r JOIN @targets t ON t.Id=r.SaleFormatId WHERE r.Name=@group;

    UPDATE r SET MinAddins=1,MaxAddins=1
    FROM dbo.AddinRole r JOIN @groups g ON g.Id=r.Id;

    INSERT dbo.AddinRoleAddin (AddinRoleId,AddinId,AddinIndex)
    SELECT g.Id,f.Id,
           (SELECT ISNULL(MAX(a.AddinIndex),-1)+1 FROM dbo.AddinRoleAddin a WHERE a.AddinRoleId=g.Id)
           + ROW_NUMBER() OVER(PARTITION BY g.Id ORDER BY w.Position)-1
    FROM @groups g CROSS JOIN @wanted w
    JOIN @choices c ON c.Name=w.Name
    JOIN dbo.SaleFormat f ON f.ProductId=c.ProductId AND f.Name=c.Name AND f.IsBase=1 AND f.DeletionDate IS NULL
    WHERE NOT EXISTS (SELECT 1 FROM dbo.AddinRoleAddin a WHERE a.AddinRoleId=g.Id AND a.AddinId=f.Id);

    UPDATE f SET AskForAddins=1 FROM dbo.SaleFormat f JOIN @targets t ON t.Id=f.Id
    WHERE EXISTS (SELECT 1 FROM dbo.AddinRole r WHERE r.SaleFormatId=f.Id AND r.Name=@group);
    SELECT @count=COUNT(*) FROM @groups;
    COMMIT TRANSACTION;
    SELECT @count;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
