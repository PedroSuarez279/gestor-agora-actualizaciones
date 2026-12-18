SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @request xml=CONVERT(xml,?), @count int;
IF NOT EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version=N'873.0.0')
    THROW 51140, 'La configuración de notas se verificó con el esquema 873.0.0.', 1;

DECLARE @coffee table (Id int PRIMARY KEY, FamilyId int NULL);
DECLARE @groups table (Kind nvarchar(20), Id int, PRIMARY KEY(Kind,Id));
DECLARE @wanted table (Text nvarchar(100) PRIMARY KEY, Priority int);
INSERT @wanted VALUES
 (N'LECHE ENTERA',10),(N'LECHE SEMIDESNATADA',20),(N'LECHE DESNATADA',30),
 (N'SIN LACTOSA',40),(N'BEBIDA DE SOJA',50),(N'BEBIDA DE AVENA',60),
 (N'CON HIELO',70),(N'SIN HIELO',80),(N'LECHE FRÍA',90),(N'LECHE CALIENTE',100);

BEGIN TRY
    BEGIN TRANSACTION;

    INSERT @coffee
    SELECT p.Id,p.FamilyId FROM dbo.Product p WITH (UPDLOCK,HOLDLOCK)
    WHERE p.Type=N'P' AND p.DeletionDate IS NULL
      AND (p.Name COLLATE Latin1_General_CI_AI IN (N'CAFE',N'CAFES',N'INFUSION',N'INFUSIONES',N'DESCAFEINADO',N'CARAJILLO')
           OR p.Name COLLATE Latin1_General_CI_AI LIKE N'CAFE %'
           OR p.Name COLLATE Latin1_General_CI_AI LIKE N'INFUSION %'
           OR p.Name COLLATE Latin1_General_CI_AI LIKE N'DESCAFEINADO %'
           OR p.Name COLLATE Latin1_General_CI_AI LIKE N'CARAJILLO %')
      AND (@request.exist('/coffee/product')=0 OR EXISTS (
          SELECT 1 FROM @request.nodes('/coffee/product') AS x(n) WHERE n.value('(@id)[1]','int')=p.Id))
      AND EXISTS (SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1);

    IF NOT EXISTS(SELECT 1 FROM @coffee)
    BEGIN
        COMMIT TRANSACTION;
        SELECT 0;
        RETURN;
    END;

    INSERT @groups
    SELECT DISTINCT N'Family',f.Id FROM @coffee p
    JOIN dbo.Family f ON f.Id=p.FamilyId AND f.DeletionDate IS NULL
    WHERE f.Name COLLATE Latin1_General_CI_AI IN (N'CAFES E INFUSIONES',N'CAFES ESPECIALES',N'CAFES',N'CAFE',N'INFUSION',N'INFUSIONES')
    UNION
    SELECT DISTINCT N'Category',c.Id FROM @coffee p
    JOIN dbo.ProductCategory pc ON pc.ProductId=p.Id
    JOIN dbo.Category c ON c.Id=pc.CategoryId AND c.DeletionDate IS NULL
    WHERE c.Name COLLATE Latin1_General_CI_AI IN
        (N'CAFES E INFUSIONES',N'CAFES ESPECIALES',N'CAFES',N'CAFE',N'INFUSION',N'INFUSIONES',N'CAFE NORMAL',N'DESCAFEINADOS');

    IF NOT EXISTS(SELECT 1 FROM @groups)
        THROW 51141, 'El café o la infusión debe pertenecer a una familia o categoría CAFÉS E INFUSIONES para limitar las notas.', 1;

    INSERT dbo.PredefinedNote (Text,ValidForAllGroups,Priority,ShowInPos,ShowInDigitalMenu,StyleText,StyleBackColor,StyleImageId)
    SELECT w.Text,0,w.Priority,1,0,w.Text,N'0xFFBACDE2','00000000-0000-0000-0000-000000000000'
    FROM @wanted w
    WHERE NOT EXISTS(SELECT 1 FROM dbo.PredefinedNote n WITH (UPDLOCK,HOLDLOCK) WHERE n.Text=w.Text AND n.DeletionDate IS NULL);

    INSERT dbo.PredefinedNotesGroups (PredefinedNoteId,ProductGroupType,ProductGroupId)
    SELECT n.Id,g.Kind,g.Id FROM @wanted w
    JOIN dbo.PredefinedNote n ON n.Text=w.Text AND n.DeletionDate IS NULL AND n.ValidForAllGroups=0 AND n.ShowInPos=1
    CROSS JOIN @groups g
    WHERE NOT EXISTS (SELECT 1 FROM dbo.PredefinedNotesGroups x
          WHERE x.PredefinedNoteId=n.Id AND x.ProductGroupType=g.Kind AND x.ProductGroupId=g.Id);

    UPDATE p SET AskForPreparationNotes=1
    FROM dbo.Product p JOIN @coffee c ON c.Id=p.Id
    WHERE EXISTS (SELECT 1 FROM @groups g WHERE g.Kind=N'Family' AND g.Id=c.FamilyId)
       OR EXISTS (SELECT 1 FROM @groups g JOIN dbo.ProductCategory pc ON pc.CategoryId=g.Id
                  WHERE g.Kind=N'Category' AND pc.ProductId=p.Id);
    SET @count=@@ROWCOUNT;
    COMMIT TRANSACTION;
    SELECT @count;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
