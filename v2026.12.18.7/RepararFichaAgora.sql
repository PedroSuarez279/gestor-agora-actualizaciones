SET NOCOUNT ON;
SET XACT_ABORT ON;
DECLARE @target int = ?, @reference int = ?, @batch int = ?, @unit int;
DECLARE @emptyLabels nvarchar(8) = REPLICATE(NCHAR(13) + NCHAR(10), 4);
DECLARE @emptyImage uniqueidentifier = '00000000-0000-0000-0000-000000000000';

IF @target = @reference OR NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0', N'910.0.0'))
    THROW 51010, 'Revisa los productos seleccionados y la versión de Ágora.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    SELECT @unit = p.StockUnitId FROM dbo.Product p
    JOIN dbo.UnitOfMeasurement u ON u.Id = p.StockUnitId
    WHERE p.Id = @reference AND p.DeletionDate IS NULL AND p.Type = N'P'
      AND p.IsSoldByWeight = 0 AND p.StockControlMode = 0
      AND EXISTS (SELECT 1 FROM dbo.ProductDataSheet d WHERE d.ProductId = p.Id AND d.DeletionDate IS NULL);

    IF @unit IS NULL OR NOT EXISTS (
        SELECT 1 FROM dbo.Product WITH (UPDLOCK, HOLDLOCK)
        WHERE Id = @target AND DeletionDate IS NULL AND Type = N'P' AND IsSoldByWeight = 0 AND StockControlMode = 0
    )
        THROW 51011, 'La reparación requiere dos productos normales, sin venta por peso ni control de stock.', 1;
    IF (SELECT COUNT(*) FROM dbo.SaleFormat WHERE ProductId = @target AND DeletionDate IS NULL AND IsBase = 1) <> 1
        THROW 51012, 'El producto debe tener exactamente un formato base activo.', 1;

    IF @batch = 1 AND (EXISTS (SELECT 1 FROM dbo.Product WHERE Id = @target AND StockUnitId IS NOT NULL)
        OR EXISTS (SELECT 1 FROM dbo.ProductDataSheet WITH (UPDLOCK, HOLDLOCK)
                   WHERE ProductId = @target AND DeletionDate IS NULL))
    BEGIN
        COMMIT TRANSACTION;
        SELECT 0;
        RETURN;
    END

    UPDATE dbo.Product SET
        StockUnitId = COALESCE(StockUnitId, @unit),
        HasLotControl = COALESCE(HasLotControl, 0),
        HasLotControlOnSale = COALESCE(HasLotControlOnSale, 0),
        AutomaticLotNeverExpire = COALESCE(AutomaticLotNeverExpire, 0),
        GenerateAutomaticLot = COALESCE(GenerateAutomaticLot, 0),
        AdjustIngredientsOnSale = COALESCE(AdjustIngredientsOnSale, 0),
        AllowCustomNoteInDigitalMenu = COALESCE(AllowCustomNoteInDigitalMenu, 0),
        LabelLines = COALESCE(LabelLines, @emptyLabels)
    WHERE Id = @target;

    IF NOT EXISTS (SELECT 1 FROM dbo.ProductDataSheet WITH (UPDLOCK, HOLDLOCK)
                   WHERE ProductId = @target AND DeletionDate IS NULL)
        INSERT dbo.ProductDataSheet (ProductId, [Text], ImageId) VALUES (@target, N'', @emptyImage);

    UPDATE dbo.SaleFormat
    SET StyleBackColor = N'0xFF' + UPPER(SUBSTRING(StyleBackColor, 2, 6))
    WHERE ProductId = @target AND DeletionDate IS NULL AND LEN(StyleBackColor) = 7
      AND StyleBackColor LIKE N'#[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]';

    UPDATE fp SET MenuItem = 0, UpdatedAt = SYSUTCDATETIME()
    FROM dbo.SaleFormatPrice fp JOIN dbo.SaleFormat f ON f.Id = fp.SaleFormatId
    WHERE f.ProductId = @target AND f.DeletionDate IS NULL AND fp.MenuItem IS NULL;

    INSERT dbo.SaleFormatPrice (PriceListId, SaleFormatId, MenuItem, UpdatedAt)
    SELECT p.Id, f.Id, 0, SYSUTCDATETIME()
    FROM dbo.SaleFormat f CROSS JOIN dbo.PriceList p
    WHERE f.ProductId = @target AND f.DeletionDate IS NULL AND p.DeletionDate IS NULL
      AND NOT EXISTS (SELECT 1 FROM dbo.SaleFormatPrice fp WITH (UPDLOCK, HOLDLOCK)
                      WHERE fp.PriceListId = p.Id AND fp.SaleFormatId = f.Id);

    COMMIT TRANSACTION;
    SELECT @target;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
