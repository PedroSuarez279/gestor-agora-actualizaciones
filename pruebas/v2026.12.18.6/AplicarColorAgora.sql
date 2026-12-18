SET NOCOUNT ON;
SET XACT_ABORT ON;

DECLARE @category nvarchar(120) = ?, @parent nvarchar(120) = ?, @color nvarchar(10) = ?;
DECLARE @categoryId int, @updatedFormats int;

IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0', N'910.0.0'))
    THROW 51000, 'La versión de esquema de Ágora no coincide con la verificada.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    SELECT @categoryId = c.Id
    FROM dbo.Category c WITH (UPDLOCK, HOLDLOCK)
    LEFT JOIN dbo.Category parent ON parent.Id = c.ParentCategoryId AND parent.DeletionDate IS NULL
    WHERE c.DeletionDate IS NULL AND c.Name = @category
      AND ((@parent = N'' AND c.ParentCategoryId IS NULL) OR parent.Name = @parent);

    IF @categoryId IS NULL
        THROW 51007, 'No se encontró esa categoría con el mismo padre en Ágora.', 1;

    UPDATE dbo.Category SET StyleBackColor = @color WHERE Id = @categoryId;
    UPDATE f SET StyleBackColor = @color
    FROM dbo.SaleFormat f
    JOIN dbo.Product p ON p.Id = f.ProductId AND p.DeletionDate IS NULL
    JOIN dbo.ProductCategory pc ON pc.ProductId = p.Id
    WHERE pc.CategoryId = @categoryId AND f.DeletionDate IS NULL;
    SET @updatedFormats = @@ROWCOUNT;

    COMMIT TRANSACTION;
    SELECT @updatedFormats;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
