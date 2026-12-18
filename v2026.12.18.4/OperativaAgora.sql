SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @doc xml=CONVERT(xml,?), @changed int=0;
IF NOT EXISTS(SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51200,'Versión de esquema incompatible con Operativa.',1;
BEGIN TRY
BEGIN TRANSACTION;

IF @doc.exist('/price')=1
BEGIN
    DECLARE @f int=@doc.value('(/price/@format)[1]','int'), @t int=@doc.value('(/price/@tariff)[1]','int'),
            @amount decimal(12,3)=@doc.value('(/price/@amount)[1]','decimal(12,3)'),
            @previous decimal(12,3)=@doc.value('(/price/@previous)[1]','decimal(12,3)'), @current decimal(12,3);
    IF @amount IS NULL OR @amount<0 OR NOT EXISTS(
        SELECT 1 FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
        WHERE f.Id=@f AND f.DeletionDate IS NULL AND f.SaleableAsMain=1)
        OR NOT EXISTS(SELECT 1 FROM dbo.PriceList WHERE Id=@t AND DeletionDate IS NULL)
        THROW 51201,'El formato o la tarifa ya no están disponibles.',1;
    SELECT @current=Main FROM dbo.SaleFormatPrice WITH(UPDLOCK,HOLDLOCK) WHERE SaleFormatId=@f AND PriceListId=@t;
    IF @current IS NULL OR @current<>@amount
    BEGIN
        IF (@current IS NULL AND @previous IS NOT NULL) OR (@current IS NOT NULL AND @previous IS NULL) OR @current<>@previous
            THROW 51202,'El precio cambió desde que se programó la tarea.',1;
        UPDATE dbo.SaleFormatPrice SET Main=@amount,UpdatedAt=SYSUTCDATETIME() WHERE SaleFormatId=@f AND PriceListId=@t;
        IF @@ROWCOUNT=0
            INSERT dbo.SaleFormatPrice(SaleFormatId,PriceListId,Main,MenuItem,UpdatedAt) VALUES(@f,@t,@amount,0,SYSUTCDATETIME());
        SET @changed=1;
    END;
END
ELSE IF @doc.exist('/centerOffer')=1
BEGIN
    DECLARE @category int=@doc.value('(/centerOffer/@category)[1]','int'),
            @exclusiveProduct int=@doc.value('(/centerOffer/@product)[1]','int'),
            @previousAll bit=@doc.value('(/centerOffer/@previousAll)[1]','bit'),
            @nextAll bit=@doc.value('(/centerOffer/@nextAll)[1]','bit'),
            @actualAll bit;
    DECLARE @allowed table(Id int PRIMARY KEY);
    INSERT @allowed SELECT x.n.value('(@id)[1]','int') FROM @doc.nodes('/centerOffer/allow') x(n);
    DECLARE @before table(Id int PRIMARY KEY);
    INSERT @before SELECT x.n.value('(@id)[1]','int') FROM @doc.nodes('/centerOffer/before') x(n);
    SELECT @actualAll=c.ValidForAllSaleCenters FROM dbo.Category c WITH(UPDLOCK,HOLDLOCK) WHERE c.Id=@category AND c.DeletionDate IS NULL AND c.ShowInPos=1;
    IF @actualAll IS NULL OR EXISTS(SELECT 1 FROM @allowed a WHERE NOT EXISTS(SELECT 1 FROM dbo.SaleCenter c WHERE c.Id=a.Id AND c.DeletionDate IS NULL))
        THROW 51203,'La categoría o algún centro ya no están disponibles.',1;
    IF @exclusiveProduct IS NOT NULL AND (
        NOT EXISTS(SELECT 1 FROM dbo.ProductCategory WHERE ProductId=@exclusiveProduct AND CategoryId=@category)
        OR EXISTS(SELECT 1 FROM dbo.ProductCategory WHERE CategoryId=@category AND ProductId<>@exclusiveProduct)
        OR EXISTS(SELECT 1 FROM dbo.Category WHERE ParentCategoryId=@category AND DeletionDate IS NULL)
        OR EXISTS(SELECT 1 FROM dbo.ProductCategory pc JOIN dbo.Category c ON c.Id=pc.CategoryId
               WHERE pc.ProductId=@exclusiveProduct AND c.Id<>@category AND c.ShowInPos=1 AND c.DeletionDate IS NULL))
        THROW 51204,'El plato necesita una categoría exclusiva y única en el TPV para cambiar su disponibilidad por centro.',1;

    IF @actualAll<>@nextAll OR EXISTS(SELECT SaleCenterId FROM dbo.CategorySaleCenters WHERE CategoryId=@category EXCEPT SELECT Id FROM @allowed)
        OR EXISTS(SELECT Id FROM @allowed EXCEPT SELECT SaleCenterId FROM dbo.CategorySaleCenters WHERE CategoryId=@category)
    BEGIN
        IF @actualAll<>@previousAll OR EXISTS(SELECT SaleCenterId FROM dbo.CategorySaleCenters WHERE CategoryId=@category EXCEPT SELECT Id FROM @before)
            OR EXISTS(SELECT Id FROM @before EXCEPT SELECT SaleCenterId FROM dbo.CategorySaleCenters WHERE CategoryId=@category)
            THROW 51205,'La disponibilidad de la categoría cambió desde que se programó la tarea.',1;
        UPDATE dbo.Category SET ValidForAllSaleCenters=@nextAll WHERE Id=@category;
        DELETE dbo.CategorySaleCenters WHERE CategoryId=@category;
        INSERT dbo.CategorySaleCenters(CategoryId,SaleCenterId) SELECT @category,Id FROM @allowed;
        SET @changed=1;
    END;
END
ELSE IF @doc.exist('/stock')=1
BEGIN
    DECLARE @p int=@doc.value('(/stock/@id)[1]','int'),
            @oldFlag bit=@doc.value('(/stock/@oldFlag)[1]','bit'),
            @newFlag bit=@doc.value('(/stock/@newFlag)[1]','bit'),
            @oldQty decimal(18,6)=@doc.value('(/stock/@oldQty)[1]','decimal(18,6)'),
            @newQty decimal(18,6)=@doc.value('(/stock/@newQty)[1]','decimal(18,6)'),
            @oldReset bit=@doc.value('(/stock/@oldReset)[1]','bit'),
            @newReset bit=@doc.value('(/stock/@newReset)[1]','bit'),
            @flag bit,@reset bit,@qty decimal(18,6);
    SELECT @flag=HasRestrictedAvailability,@reset=ResetAvailabilityQuantity FROM dbo.Product WITH(UPDLOCK,HOLDLOCK) WHERE Id=@p AND Type=N'P' AND DeletionDate IS NULL;
    IF @flag IS NULL THROW 51206,'El producto ya no está disponible.',1;
    SELECT @qty=Quantity FROM dbo.ProductAvailability WITH(UPDLOCK,HOLDLOCK) WHERE ProductId=@p;
    IF @flag<>@newFlag OR @reset<>@newReset OR ISNULL(@qty,-999999999)<>ISNULL(@newQty,-999999999)
    BEGIN
        IF @flag<>@oldFlag OR @reset<>@oldReset OR ISNULL(@qty,-999999999)<>ISNULL(@oldQty,-999999999)
            THROW 51207,'La disponibilidad del producto cambió desde que se programó la tarea.',1;
        UPDATE dbo.Product SET HasRestrictedAvailability=@newFlag,ResetAvailabilityQuantity=@newReset WHERE Id=@p;
        IF @newQty IS NULL DELETE dbo.ProductAvailability WHERE ProductId=@p;
        ELSE
        BEGIN
            UPDATE dbo.ProductAvailability SET Quantity=@newQty WHERE ProductId=@p;
            IF @@ROWCOUNT=0 INSERT dbo.ProductAvailability(ProductId,Quantity) VALUES(@p,@newQty);
        END;
        SET @changed=1;
    END;
END

ELSE IF @doc.exist('/location')=1
BEGIN
    DECLARE @centerId int=@doc.value('(/location/@center)[1]','int'),
            @locationName nvarchar(120)=@doc.value('(/location/@name)[1]','nvarchar(120)');
    IF NULLIF(@locationName,N'') IS NULL OR NOT EXISTS(SELECT 1 FROM dbo.SaleCenter WITH(UPDLOCK,HOLDLOCK) WHERE Id=@centerId AND DeletionDate IS NULL)
        THROW 51209,'El centro o el nombre de la mesa ya no están disponibles.',1;
    IF NOT EXISTS(SELECT 1 FROM dbo.SaleLocation WITH(UPDLOCK,HOLDLOCK) WHERE SaleCenterId=@centerId AND Name=@locationName)
    BEGIN
        INSERT dbo.SaleLocation(SaleCenterId,Name,SaleLocationIndex)
        SELECT @centerId,@locationName,ISNULL(MAX(SaleLocationIndex),-1)+1 FROM dbo.SaleLocation WHERE SaleCenterId=@centerId;
        SET @changed=1;
    END;
END
ELSE THROW 51208,'Operación desconocida.',1;

COMMIT TRANSACTION;
SELECT @changed;
END TRY
BEGIN CATCH
IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
THROW;
END CATCH;
