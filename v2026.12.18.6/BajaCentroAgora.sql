SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @request xml = CONVERT(xml, ?);
DECLARE @id int = @request.value('(/retireCenter/@id)[1]', 'int'),
        @name nvarchar(120) = @request.value('(/retireCenter/@name)[1]', 'nvarchar(120)');
DECLARE @schemaVersion nvarchar(80);
SELECT TOP (1) @schemaVersion = version FROM dbo.DBVersion
WHERE version IS NOT NULL
ORDER BY TRY_CONVERT(int,PARSENAME(version,3)) DESC,
         TRY_CONVERT(int,PARSENAME(version,2)) DESC,
         TRY_CONVERT(int,PARSENAME(version,1)) DESC;
IF ISNULL(@schemaVersion,N'') NOT IN (N'873.0.0',N'910.0.0')
    THROW 51040, N'La versión de esquema de Ágora no coincide con la verificada.', 1;

BEGIN TRY
    BEGIN TRANSACTION;
    IF NOT EXISTS (SELECT 1 FROM dbo.SaleCenter WITH (UPDLOCK, HOLDLOCK)
                   WHERE Id = @id AND Name = @name AND DeletionDate IS NULL)
        THROW 51041, N'El centro ha cambiado en Ágora. Vuelve a leer los centros.', 1;

    IF EXISTS (SELECT 1 FROM dbo.Ticket WHERE SaleCenterId = @id AND FrozenDate IS NULL)
        THROW 51042, N'Cierra las cuentas abiertas del centro antes de darlo de baja.', 1;
    IF EXISTS (SELECT 1 FROM dbo.Appointment WHERE SaleCenterId = @id
               AND Date >= CONVERT(date, GETDATE()) AND CloserPosId IS NULL AND CloserUserId IS NULL)
        THROW 51043, N'El centro tiene reservas pendientes. Resuélvelas antes de darlo de baja.', 1;
    IF EXISTS (SELECT 1 FROM dbo.Pos WHERE DefaultSaleCenterId = @id AND DeletionDate IS NULL)
        THROW 51044, N'Este centro está asignado por defecto a un punto de venta. Cambia primero esa asignación en Ágora.', 1;
    IF EXISTS (SELECT 1 FROM dbo.SmartMenuOrderSettings WHERE NewOrderSaleCenterId = @id AND DeletionDate IS NULL)
        THROW 51045, N'El centro recibe pedidos de carta digital. Cambia primero esa asignación en Ágora.', 1;
    IF EXISTS (SELECT 1 FROM dbo.InternalSupplier WHERE SaleCenterId = @id AND DeletionDate IS NULL)
        THROW 51046, N'El centro está asignado a un proveedor interno. Cambia primero esa asignación en Ágora.', 1;

    UPDATE dbo.SaleCenter SET DeletionDate = SYSUTCDATETIME() WHERE Id = @id;
    IF EXISTS (SELECT 1 FROM dbo.SaleCenter WHERE Id = @id AND DeletionDate IS NULL)
        THROW 51047, N'Ágora sigue mostrando el centro como activo.', 1;

    COMMIT TRANSACTION;
    SELECT 1;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
