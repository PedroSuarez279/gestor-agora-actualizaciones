SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @request xml = CONVERT(xml, ?);
DECLARE @name nvarchar(120) = @request.value('(/pos/@name)[1]', 'nvarchar(120)'),
        @reference int = @request.value('(/pos/@reference)[1]', 'int'),
        @ticket nvarchar(80) = @request.value('(/pos/@ticket)[1]', 'nvarchar(80)'),
        @terminalType nvarchar(8) = ISNULL(@request.value('(/pos/@type)[1]','nvarchar(8)'),N'0'),
        @newPos int,
        @count int,
        @kitchenAction nvarchar(8)=@request.value('(/pos/@kitchenAction)[1]','nvarchar(8)'),
        @kitchenMatch nvarchar(120)=@request.value('(/pos/@kitchenMatch)[1]','nvarchar(120)'),
        @updated int,
        @setTicket bit = ISNULL(@request.value('(/pos/@setTicket)[1]', 'bit'),0),
        @setRoutes bit = ISNULL(@request.value('(/pos/@setRoutes)[1]', 'bit'),0);
DECLARE @targets table (Id int PRIMARY KEY);
INSERT @targets SELECT n.value('(@id)[1]','int') FROM @request.nodes('/pos/target') AS x(n);
SET @count = @@ROWCOUNT;
DECLARE @printers table (
    Name nvarchar(120) COLLATE DATABASE_DEFAULT PRIMARY KEY,
    SystemPrinter nvarchar(120) NOT NULL, TemplateId int NULL, AllCenters bit NOT NULL,
    Orders bit NOT NULL, Cancellations bit NOT NULL, Reason bit NOT NULL, Movements bit NOT NULL,
    Requests bit NOT NULL, SalesOrder bit NOT NULL, Courses bit NOT NULL
);
DECLARE @inserted table (Id int NOT NULL, PosId int NOT NULL, Name nvarchar(120) COLLATE DATABASE_DEFAULT, PRIMARY KEY(PosId,Name));
DECLARE @routes table (Name nvarchar(120) COLLATE DATABASE_DEFAULT, TypeId int, Additional bit, PRIMARY KEY(Name,TypeId,Additional));
DECLARE @centers table (Name nvarchar(120) COLLATE DATABASE_DEFAULT, CenterId int, PRIMARY KEY(Name,CenterId));
INSERT @printers
SELECT p.value('(@name)[1]','nvarchar(120)'),p.value('(@system)[1]','nvarchar(120)'),
       NULLIF(p.value('(@template)[1]','int'),0),p.value('(@all)[1]','bit'),
       p.value('(@orders)[1]','bit'),p.value('(@cancellations)[1]','bit'),p.value('(@reason)[1]','bit'),
       p.value('(@movements)[1]','bit'),p.value('(@requests)[1]','bit'),p.value('(@salesorder)[1]','bit'),
       p.value('(@courses)[1]','bit')
FROM @request.nodes('/pos/printer') AS items(p);
INSERT @routes
SELECT p.value('(@name)[1]','nvarchar(120)'), t.value('(@id)[1]','int'),0
FROM @request.nodes('/pos/printer') AS items(p) CROSS APPLY p.nodes('primary') AS types(t)
UNION ALL
SELECT p.value('(@name)[1]','nvarchar(120)'), t.value('(@id)[1]','int'),1
FROM @request.nodes('/pos/printer') AS items(p) CROSS APPLY p.nodes('additional') AS types(t);
INSERT @centers
SELECT p.value('(@name)[1]','nvarchar(120)'), c.value('(@id)[1]','int')
FROM @request.nodes('/pos/printer') AS items(p) CROSS APPLY p.nodes('centers') AS centers(c);

IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0', N'910.0.0'))
    THROW 51090, 'La gestión de TPV requiere un esquema de Ágora 873.0.0 o 910.0.0.', 1;
IF (@count=0 AND (NULLIF(@name,N'') IS NULL OR @terminalType NOT IN (N'0',N'1',N'2')
       OR (@terminalType=N'0' AND NULLIF(@ticket,N'') IS NULL)))
   OR (@kitchenAction IS NULL AND @count>0 AND ((@setTicket=0 AND @setRoutes=0) OR (@setTicket=1 AND NULLIF(@ticket,N'') IS NULL)
       OR (@setRoutes=1 AND NOT EXISTS (SELECT 1 FROM @printers))))
    THROW 51091, 'Revisa la impresora de tickets y las opciones de la operación.', 1;
IF @kitchenAction IS NOT NULL AND (
    @count=0 OR @setTicket=1 OR @setRoutes=1 OR @kitchenAction NOT IN (N'add',N'edit',N'remove')
    OR (@kitchenAction<>N'add' AND NULLIF(@kitchenMatch,N'') IS NULL)
    OR (SELECT COUNT(*) FROM @printers)<>CASE WHEN @kitchenAction=N'remove' THEN 0 ELSE 1 END)
    THROW 51098,'Revisa la acción y la impresora de cocina seleccionadas.',1;
BEGIN TRY
    BEGIN TRANSACTION;
    IF @count=0 AND EXISTS (SELECT 1 FROM dbo.Pos WITH (UPDLOCK,HOLDLOCK) WHERE Name=@name AND DeletionDate IS NULL)
        THROW 51092, 'Ya existe un punto de venta activo con ese nombre.', 1;
    IF EXISTS (SELECT 1 FROM @routes r WHERE NOT EXISTS (
        SELECT 1 FROM dbo.PreparationType t WHERE t.Id=r.TypeId AND t.DeletionDate IS NULL
    ))
        THROW 51093, 'Un tipo de preparación ya no está disponible.', 1;
    IF EXISTS (SELECT 1 FROM @printers p WHERE p.Name=N'' OR p.SystemPrinter=N''
        OR NOT EXISTS (SELECT 1 FROM @routes r WHERE r.Name=p.Name AND r.Additional=0)
        OR (p.AllCenters=0 AND NOT EXISTS (SELECT 1 FROM @centers c WHERE c.Name=p.Name))
        OR (p.TemplateId IS NOT NULL AND NOT EXISTS (
            SELECT 1 FROM dbo.KitchenPrintTemplate t WHERE t.Id=p.TemplateId AND t.DeletionDate IS NULL)))
        THROW 51095, 'Revisa la impresora de cocina, la plantilla, los tipos y los centros.', 1;
    IF EXISTS (SELECT 1 FROM @centers c WHERE NOT EXISTS (
        SELECT 1 FROM dbo.SaleCenter s WHERE s.Id=c.CenterId AND s.DeletionDate IS NULL
    ))
        THROW 51096, 'Un centro de venta ya no está disponible.', 1;

    IF @count > 0
    BEGIN
        IF EXISTS (SELECT 1 FROM @targets t WHERE NOT EXISTS (
            SELECT 1 FROM dbo.Pos p WITH (UPDLOCK,HOLDLOCK) WHERE p.Id=t.Id AND p.DeletionDate IS NULL
              AND (p.Type=N'0' OR (@kitchenAction IS NOT NULL AND p.Type IN (N'1',N'2')))))
            THROW 51097, 'Algún TPV seleccionado ha dejado de estar disponible.', 1;

        IF @kitchenAction=N'add' AND EXISTS (
            SELECT 1 FROM dbo.KitchenPrinter k JOIN @targets t ON t.Id=k.PosId JOIN @printers p ON p.Name=k.Name)
            THROW 51099,'Algún destino ya tiene una impresora de cocina con ese nombre. Usa Editar o desmarca ese destino.',1;

        IF @kitchenAction IN (N'edit',N'remove')
        BEGIN
            IF EXISTS (SELECT 1 FROM dbo.KitchenPrinter k JOIN @targets t ON t.Id=k.PosId
                       WHERE k.Name=@kitchenMatch GROUP BY k.PosId HAVING COUNT(*)>1)
                THROW 51102,'Un destino tiene varias impresoras de cocina con ese nombre. Revisa ese destino en Ágora.',1;

            INSERT @inserted(Id,PosId,Name)
            SELECT k.Id,k.PosId,CASE WHEN @kitchenAction=N'edit' THEN (SELECT Name FROM @printers) ELSE k.Name END
            FROM dbo.KitchenPrinter k JOIN @targets t ON t.Id=k.PosId WHERE k.Name=@kitchenMatch;
            SET @updated=@@ROWCOUNT;

            IF @kitchenAction=N'edit' AND EXISTS (
                SELECT 1 FROM dbo.KitchenPrinter k JOIN @inserted i ON i.PosId=k.PosId AND i.Name=k.Name WHERE k.Id<>i.Id)
                THROW 51103,'Ya existe otra impresora de cocina con el nuevo nombre en un destino.',1;

            DELETE r FROM dbo.KitchenPrinterPreparationType r JOIN @inserted i ON i.Id=r.KitchenPrinterId;
            DELETE r FROM dbo.AdditionalKitchenPrinterPreparationType r JOIN @inserted i ON i.Id=r.KitchenPrinterId;
            DELETE r FROM dbo.KitchenPrinterSaleCenter r JOIN @inserted i ON i.Id=r.KitchenPrinterId;

            IF @kitchenAction=N'remove'
                DELETE k FROM dbo.KitchenPrinter k JOIN @inserted i ON i.Id=k.Id;
            ELSE
                UPDATE k SET Name=p.Name,SystemPrinter=p.SystemPrinter,PrintOrders=p.Orders,
                    PrintCancellations=p.Cancellations,PrintCancellationReason=p.Reason,PrintMovements=p.Movements,
                    PrintRequests=p.Requests,PrintSalesOrderInfo=p.SalesOrder,PrintRequestedCourses=p.Courses,
                    ValidForAllSaleCenters=p.AllCenters,KitchenPrintTemplateId=p.TemplateId
                FROM dbo.KitchenPrinter k JOIN @inserted i ON i.Id=k.Id CROSS JOIN @printers p;
        END;

        IF @setTicket=1
            UPDATE p SET TicketPrinterName=@ticket, BasicInvoicePrinterName=@ticket
            FROM dbo.Pos p JOIN @targets t ON p.Id=t.Id;

        IF @setRoutes=1
        BEGIN
            DELETE r FROM dbo.KitchenPrinterPreparationType r JOIN dbo.KitchenPrinter k ON k.Id=r.KitchenPrinterId JOIN @targets t ON t.Id=k.PosId;
            DELETE r FROM dbo.AdditionalKitchenPrinterPreparationType r JOIN dbo.KitchenPrinter k ON k.Id=r.KitchenPrinterId JOIN @targets t ON t.Id=k.PosId;
            DELETE r FROM dbo.KitchenPrinterSaleCenter r JOIN dbo.KitchenPrinter k ON k.Id=r.KitchenPrinterId JOIN @targets t ON t.Id=k.PosId;
            DELETE k FROM dbo.KitchenPrinter k JOIN @targets t ON t.Id=k.PosId;
        END
    END
    ELSE
    BEGIN
        -- Use the reference TPV for operating preferences and start with empty cash/session state.
        INSERT dbo.Pos (
            [Type], [DeletionDate], [Name], [BusinessDay], [OpenDate],
            [LastPartialBalanceDate], [LastPartialAmount], [InitialAmount], [CurrentAmount], [DefaultInitialAmount],
            [NextInitialAmount], [TipsPendingToExtract], [OpenerUserId], [WarehouseId], [AllowCashTransactions],
            [AfterCloseTicketAction], [AfterPrintTicketAction], [AfterPrepareTicketAction], [AfterOpenCashdrawerAction], [SoldProductTranslationPolicy],
            [SearchMode], [MakeBalanceOnCloseDay], [PrintTotalBalanceOnCloseDay], [UseFingerprintReader], [AllowPrintTicketGift],
            [TicketWhenPrint], [TicketDefaultWhenPrint], [TicketPrinterName], [TicketNumberOfCopies], [TicketPrintTemplateId],
            [BasicInvoiceWhenPrint], [BasicInvoiceDefaultWhenPrint], [BasicInvoicePrinterName], [BasicInvoiceNumberOfCopies], [BasicInvoicePrintTemplateId],
            [StandardInvoiceWhenPrint], [StandardInvoiceDefaultWhenPrint], [StandardInvoicePrinterName], [StandardInvoiceNumberOfCopies], [StandardInvoicePrintTemplateId],
            [DeliveryNoteWhenPrint], [DeliveryNoteDefaultWhenPrint], [DeliveryNoteSettingsPrinterName], [NoteSettingsNumberOfCopies], [DeliveryNotePrintTemplateId],
            [UseAutomaticPreparation], [ShowTicketPreviewBeforePrint], [WarnOnTicketCreatedByOtherUser], [WarnOnTicketInUseByOtherUser], [CashdrawerPrinter],
            [CouponPrinter], [ShowLastSaleInLoginView], [ShowLastSaleInSelectLocationView], [IncludeProductSales], [IncludeUserSales],
            [IncludeFamilySales], [IncludeTableCompanionsSummary], [IncludeDiscrepancyAmount], [IncludeInvitationsByUser], [IncludeSaleCenterSales],
            [IncludeCancellationsByUser], [IncludeProductReturns], [IncludeUserPayments], [IncludeVerificationCode], [IncludePaymentTips],
            [IncludePendingOperations], [IncludeDeliveryPersonsStatus], [UseDeliveryNoteData], [ActionDisplayProfileId], [UseCashControl],
            [UseCashControlBlindOpening], [CashControlSettingsFileId], [UseCardProcessor], [CardProcessorSettingsFileId], [ScaleEnabled],
            [ScalePortName], [ScalePortBaudRate], [ScalePortDataBits], [ScalePortParity], [ScalePortStopBits],
            [ScalePortHandshake], [GroupId], [DefaultSaleCenterId], [DefaultSaleCenterName], [DefaultSaleLocationName],
            [OnSelectLocationAction], [DisplayType], [ScreenImageId], [ScreenShowLineNotes], [DisplayPortName],
            [DisplayPortBaudRate], [DisplayPortDataBits], [DisplayPortParity], [DisplayPortStopBits], [DisplayPortHandshake],
            [DisplayScreenSaverEnabled], [DisplayScreenSaverTimeToShowInSeconds], [DisplayScreenSaverImageId], [DisplayScreenSaverType], [DisplayScreenSaverUrl],
            [EnableAutoCloseSession], [SecondsToAutoCloseSession], [MasterId]
        )
        SELECT
            @terminalType, NULL, @name, NULL, NULL,
            NULL, 0, 0, 0, CASE WHEN @terminalType=N'0' THEN ref.[DefaultInitialAmount] ELSE 0 END,
            0, 0, NULL, ref.[WarehouseId], CASE WHEN @terminalType=N'0' THEN ref.[AllowCashTransactions] ELSE 0 END,
            ref.[AfterCloseTicketAction], ref.[AfterPrintTicketAction], ref.[AfterPrepareTicketAction], ref.[AfterOpenCashdrawerAction], ref.[SoldProductTranslationPolicy],
            ref.[SearchMode], CASE WHEN @terminalType=N'0' THEN ref.[MakeBalanceOnCloseDay] ELSE 0 END,
            CASE WHEN @terminalType=N'0' THEN ref.[PrintTotalBalanceOnCloseDay] ELSE 0 END, ref.[UseFingerprintReader], ref.[AllowPrintTicketGift],
            ref.[TicketWhenPrint], ref.[TicketDefaultWhenPrint], NULLIF(@ticket,N''), ref.[TicketNumberOfCopies], ref.[TicketPrintTemplateId],
            ref.[BasicInvoiceWhenPrint], ref.[BasicInvoiceDefaultWhenPrint], NULLIF(@ticket,N''), ref.[BasicInvoiceNumberOfCopies], ref.[BasicInvoicePrintTemplateId],
            ref.[StandardInvoiceWhenPrint], ref.[StandardInvoiceDefaultWhenPrint], ref.[StandardInvoicePrinterName], ref.[StandardInvoiceNumberOfCopies], ref.[StandardInvoicePrintTemplateId],
            ref.[DeliveryNoteWhenPrint], ref.[DeliveryNoteDefaultWhenPrint], ref.[DeliveryNoteSettingsPrinterName], ref.[NoteSettingsNumberOfCopies], ref.[DeliveryNotePrintTemplateId],
            ref.[UseAutomaticPreparation], ref.[ShowTicketPreviewBeforePrint], ref.[WarnOnTicketCreatedByOtherUser], ref.[WarnOnTicketInUseByOtherUser], NULL,
            NULL, ref.[ShowLastSaleInLoginView], ref.[ShowLastSaleInSelectLocationView], ref.[IncludeProductSales], ref.[IncludeUserSales],
            ref.[IncludeFamilySales], ref.[IncludeTableCompanionsSummary], ref.[IncludeDiscrepancyAmount], ref.[IncludeInvitationsByUser], ref.[IncludeSaleCenterSales],
            ref.[IncludeCancellationsByUser], ref.[IncludeProductReturns], ref.[IncludeUserPayments], ref.[IncludeVerificationCode], ref.[IncludePaymentTips],
            ref.[IncludePendingOperations], ref.[IncludeDeliveryPersonsStatus], ref.[UseDeliveryNoteData], ref.[ActionDisplayProfileId], 0,
            0, NULL, 0, NULL, 0,
            N'COM1', 9600, 8, 0, 1,
            0, ref.[GroupId], NULL, NULL, NULL,
            ref.[OnSelectLocationAction], 0, ref.[ScreenImageId], ref.[ScreenShowLineNotes], N'COM1',
            9600, 8, 0, 1, 0,
            ref.[DisplayScreenSaverEnabled], ref.[DisplayScreenSaverTimeToShowInSeconds], ref.[DisplayScreenSaverImageId], ref.[DisplayScreenSaverType], ref.[DisplayScreenSaverUrl],
            ref.[EnableAutoCloseSession], ref.[SecondsToAutoCloseSession], NULL
        FROM dbo.Pos ref
        JOIN dbo.PosGroup g ON g.Id=ref.GroupId AND g.DeletionDate IS NULL
        WHERE ref.Id=@reference AND ref.Type=N'0' AND ref.DeletionDate IS NULL;
        IF @@ROWCOUNT<>1
            THROW 51094, 'El TPV de referencia o su grupo ya no está disponible.', 1;
        SET @newPos=CONVERT(int,SCOPE_IDENTITY());
        INSERT @targets VALUES (@newPos);
    END

    IF @count=0 OR @setRoutes=1 OR @kitchenAction=N'add'
    BEGIN
        INSERT dbo.KitchenPrinter (Name,SystemPrinter,PrintOrders,PrintCancellations,PrintCancellationReason,
            PrintMovements,PrintRequests,PrintSalesOrderInfo,PrintRequestedCourses,ValidForAllSaleCenters,KitchenPrintTemplateId,PosId)
        OUTPUT inserted.Id,inserted.PosId,inserted.Name INTO @inserted
        SELECT Name,SystemPrinter,Orders,Cancellations,Reason,Movements,Requests,SalesOrder,Courses,AllCenters,TemplateId,target.Id
        FROM @printers CROSS JOIN @targets target;
        IF @kitchenAction=N'add' SET @updated=@@ROWCOUNT;
    END;

    IF @count=0 OR @setRoutes=1 OR @kitchenAction IN (N'add',N'edit')
    BEGIN
        INSERT dbo.KitchenPrinterPreparationType (KitchenPrinterId,PreparationTypeId)
        SELECT p.Id,r.TypeId FROM @routes r JOIN @inserted p ON p.Name=r.Name WHERE r.Additional=0;
        INSERT dbo.AdditionalKitchenPrinterPreparationType (KitchenPrinterId,PreparationTypeId)
        SELECT p.Id,r.TypeId FROM @routes r JOIN @inserted p ON p.Name=r.Name WHERE r.Additional=1;
        INSERT dbo.KitchenPrinterSaleCenter (KitchenPrinterId,SaleCenterId)
        SELECT i.Id,c.CenterId FROM @centers c
        JOIN @inserted i ON i.Name=c.Name JOIN @printers p ON p.Name=c.Name WHERE p.AllCenters=0;
    END

    COMMIT TRANSACTION;
    SELECT CASE WHEN @kitchenAction IS NOT NULL THEN @updated WHEN @count>0 THEN @count ELSE @newPos END;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
