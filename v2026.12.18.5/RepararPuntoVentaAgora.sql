SET NOCOUNT ON;
SET XACT_ABORT ON;
DECLARE @id int = ?, @fixed int = 0;
IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0', N'910.0.0'))
    THROW 51100, 'La gestión de TPV requiere un esquema de Ágora 873.0.0 o 910.0.0.', 1;
BEGIN TRY
    BEGIN TRANSACTION;
    IF NOT EXISTS (SELECT 1 FROM dbo.Pos WITH (UPDLOCK,HOLDLOCK)
                   WHERE Id=@id AND Type=N'0' AND DeletionDate IS NULL)
        THROW 51101, 'El punto de venta ya no está disponible.', 1;

    -- Restore serial components only when every field is missing.
    UPDATE dbo.Pos SET ScalePortName=N'COM1', ScalePortBaudRate=9600, ScalePortDataBits=8,
        ScalePortParity=0, ScalePortStopBits=1, ScalePortHandshake=0
    WHERE Id=@id AND ISNULL(ScaleEnabled,0)=0 AND ScalePortName IS NULL AND ScalePortBaudRate IS NULL
      AND ScalePortDataBits IS NULL AND ScalePortParity IS NULL AND ScalePortStopBits IS NULL AND ScalePortHandshake IS NULL;
    SET @fixed = @@ROWCOUNT;

    UPDATE dbo.Pos SET DisplayPortName=N'COM1', DisplayPortBaudRate=9600, DisplayPortDataBits=8,
        DisplayPortParity=0, DisplayPortStopBits=1, DisplayPortHandshake=0
    WHERE Id=@id AND ISNULL(DisplayType,0)=0 AND DisplayPortName IS NULL AND DisplayPortBaudRate IS NULL
      AND DisplayPortDataBits IS NULL AND DisplayPortParity IS NULL AND DisplayPortStopBits IS NULL AND DisplayPortHandshake IS NULL;
    SET @fixed = @fixed + @@ROWCOUNT;

    COMMIT TRANSACTION;
    SELECT @fixed;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
