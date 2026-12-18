SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @request xml=CONVERT(xml,?), @root int, @count int, @rootIndex int;
DECLARE @section nvarchar(20)=ISNULL(@request.value('(/beverages/@section)[1]','nvarchar(20)'),N'BEBIDAS');
DECLARE @moves table(ProductId int PRIMARY KEY, CategoryName nvarchar(120) COLLATE DATABASE_DEFAULT);
DECLARE @children table(Name nvarchar(120) COLLATE DATABASE_DEFAULT PRIMARY KEY, Id int);
DECLARE @created table(Id int PRIMARY KEY);
DECLARE @reviewedRoots table(Id int PRIMARY KEY);
INSERT @reviewedRoots SELECT n.value('(@id)[1]','int') FROM @request.nodes('/beverages/root') AS x(n);
INSERT @moves
SELECT n.value('(@id)[1]','int'),n.value('(@category)[1]','nvarchar(120)')
FROM @request.nodes('/beverages/product') AS x(n);

IF NOT EXISTS(SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51430,'Versión de esquema sin verificar para organizar bebidas.',1;
IF @section NOT IN (N'BEBIDAS',N'CAFÉS') OR NOT EXISTS(SELECT 1 FROM @moves)
    OR EXISTS(SELECT 1 FROM @moves WHERE
        (@section=N'BEBIDAS' AND CategoryName NOT IN
         (N'CERVEZAS',N'REFRESCOS',N'AGUAS',N'ZUMOS Y BATIDOS',N'VINOS',N'CAFÉS E INFUSIONES',N'LICORES Y DESTILADOS'))
        OR (@section=N'CAFÉS' AND CategoryName NOT IN (N'CAFÉ NORMAL',N'DESCAFEINADOS')))
    THROW 51431,'Revisa las bebidas y sus categorías de destino.',1;

BEGIN TRY
    BEGIN TRANSACTION;
    SELECT @root=MIN(Id) FROM dbo.Category WITH (UPDLOCK,HOLDLOCK)
    WHERE Name COLLATE Latin1_General_CI_AI=@section AND ParentCategoryId IS NULL
          AND ShowInPos=1 AND DeletionDate IS NULL HAVING COUNT(*)=1;
    IF @root IS NULL THROW 51432,'La categoría principal debe ser visible y única.',1;
    IF EXISTS(SELECT 1 FROM dbo.MenuGroup mg JOIN dbo.Product p ON p.Id=mg.ProductId
              WHERE mg.ItemsCategoryId=@root AND p.DeletionDate IS NULL)
        THROW 51433,'Un menú activo usa la categoría principal como grupo de elección. Revisa ese menú antes de mover productos.',1;

    IF EXISTS(SELECT 1 FROM @moves m WHERE NOT EXISTS(
        SELECT 1 FROM dbo.Product p JOIN dbo.ProductCategory pc ON pc.ProductId=p.Id
        WHERE p.Id=m.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL AND pc.CategoryId=@root
          AND EXISTS(SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1)))
        THROW 51434,'Algún producto ha cambiado desde la revisión. Vuelve a cargar las propuestas.',1;

    IF EXISTS(SELECT 1 FROM dbo.Category c WITH (UPDLOCK,HOLDLOCK)
        JOIN (SELECT DISTINCT CategoryName FROM @moves) m ON m.CategoryName=c.Name
        WHERE c.DeletionDate IS NULL AND (c.ShowInPos=0 OR
            (c.ParentCategoryId IS NOT NULL AND c.ParentCategoryId<>@root)))
        THROW 51435,'Una categoría de destino está oculta o pertenece a otra sección. Revisa su configuración en Ágora.',1;

    IF EXISTS(SELECT 1 FROM dbo.Category c JOIN (SELECT DISTINCT CategoryName FROM @moves) m ON m.CategoryName=c.Name
        WHERE c.DeletionDate IS NULL AND c.ParentCategoryId IS NULL
          AND NOT EXISTS(SELECT 1 FROM @reviewedRoots r WHERE r.Id=c.Id))
        THROW 51436,'Hay una categoría principal con ese nombre. Vuelve a revisar la reorganización y confirma su traslado.',1;

    UPDATE c SET ParentCategoryId=@root FROM dbo.Category c
    JOIN @reviewedRoots r ON r.Id=c.Id
    JOIN (SELECT DISTINCT CategoryName FROM @moves) m ON m.CategoryName=c.Name
    WHERE c.DeletionDate IS NULL AND c.ParentCategoryId IS NULL;

    DELETE i FROM dbo.IndexItem i JOIN dbo.IndexedGroup g ON g.Id=i.IndexedGroupId
    JOIN dbo.Category c ON c.Id=i.EntityId AND c.ParentCategoryId=@root
    JOIN @reviewedRoots r ON r.Id=c.Id
    JOIN (SELECT DISTINCT CategoryName FROM @moves) m ON m.CategoryName=c.Name
    WHERE g.KeyName LIKE N'ProductGroups[_]%' AND i.EntityTypeName=N'Category';

    INSERT dbo.Category(Name,StyleText,StyleBackColor,StyleImageId,ParentCategoryId,
        ShowInPos,ShowInMenuConfiguration,ValidForAllPosGroups,ValidForAllSaleCenters)
    OUTPUT inserted.Id INTO @created
    SELECT m.CategoryName,LEFT(m.CategoryName,100),c.StyleBackColor,'00000000-0000-0000-0000-000000000000',
           c.Id,1,1,c.ValidForAllPosGroups,c.ValidForAllSaleCenters
    FROM (SELECT DISTINCT CategoryName FROM @moves) m
    CROSS JOIN dbo.Category c WHERE c.Id=@root
      AND NOT EXISTS(SELECT 1 FROM dbo.Category d WITH (UPDLOCK,HOLDLOCK)
          WHERE d.Name=m.CategoryName AND d.DeletionDate IS NULL);

    INSERT dbo.CategoryPosGroups(CategoryId,PosGroupId)
    SELECT n.Id,g.PosGroupId FROM @created n CROSS JOIN dbo.CategoryPosGroups g WHERE g.CategoryId=@root;
    INSERT dbo.CategorySaleCenters(CategoryId,SaleCenterId)
    SELECT n.Id,s.SaleCenterId FROM @created n CROSS JOIN dbo.CategorySaleCenters s WHERE s.CategoryId=@root;

    INSERT @children
    SELECT c.Name,c.Id FROM dbo.Category c JOIN (SELECT DISTINCT CategoryName FROM @moves) m ON m.CategoryName=c.Name
    WHERE c.ParentCategoryId=@root AND c.DeletionDate IS NULL;

    IF @section=N'CAFÉS'
        INSERT dbo.PredefinedNotesGroups(PredefinedNoteId,ProductGroupType,ProductGroupId)
        SELECT DISTINCT g.PredefinedNoteId,N'Category',c.Id
        FROM dbo.PredefinedNotesGroups g CROSS JOIN @children c
        WHERE g.ProductGroupType=N'Category' AND g.ProductGroupId=@root
          AND NOT EXISTS(SELECT 1 FROM dbo.PredefinedNotesGroups n
              WHERE n.PredefinedNoteId=g.PredefinedNoteId AND n.ProductGroupType=N'Category' AND n.ProductGroupId=c.Id);

    INSERT dbo.ProductCategory(ProductId,CategoryId)
    SELECT m.ProductId,c.Id FROM @moves m JOIN @children c ON c.Name=m.CategoryName
    WHERE NOT EXISTS(SELECT 1 FROM dbo.ProductCategory pc WHERE pc.ProductId=m.ProductId AND pc.CategoryId=c.Id);
    DELETE pc FROM dbo.ProductCategory pc JOIN @moves m ON m.ProductId=pc.ProductId WHERE pc.CategoryId=@root;
    SET @count=@@ROWCOUNT;

    DELETE i FROM dbo.IndexItem i JOIN dbo.IndexedGroup g ON g.Id=i.IndexedGroupId
    JOIN @moves m ON m.ProductId=i.EntityId
    WHERE g.KeyName=CONCAT(N'Category_',@root) AND i.EntityTypeName=N'Product';

    DECLARE @key nvarchar(120)=CONCAT(N'Category_',@root);
    SELECT @rootIndex=Id FROM dbo.IndexedGroup WITH (UPDLOCK,HOLDLOCK) WHERE KeyName=@key;
    IF @rootIndex IS NULL
    BEGIN
        INSERT dbo.IndexedGroup(KeyName) VALUES (@key);
        SET @rootIndex=CONVERT(int,SCOPE_IDENTITY());
    END;
    DECLARE @firstPosition int=(SELECT ISNULL(MAX(IndexedItemIndex),-1)+1 FROM dbo.IndexItem WHERE IndexedGroupId=@rootIndex);
    INSERT dbo.IndexItem(IndexedGroupId,EntityTypeName,EntityId,IndexedItemIndex)
    SELECT @rootIndex,N'Category',c.Id,
           @firstPosition+ROW_NUMBER() OVER(ORDER BY c.Name COLLATE Modern_Spanish_CI_AI,c.Id)-1
    FROM @children c
    WHERE NOT EXISTS(SELECT 1 FROM dbo.IndexItem i WHERE i.IndexedGroupId=@rootIndex
          AND i.EntityTypeName=N'Category' AND i.EntityId=c.Id);

    UPDATE p SET CategorySummary=COALESCE(x.Summary,N'')
    FROM dbo.Product p JOIN @moves m ON m.ProductId=p.Id
    CROSS APPLY (SELECT STRING_AGG(CONVERT(nvarchar(max),c.Name),N', ') WITHIN GROUP(ORDER BY c.Name) AS Summary
        FROM dbo.ProductCategory pc JOIN dbo.Category c ON c.Id=pc.CategoryId AND c.DeletionDate IS NULL
        WHERE pc.ProductId=p.Id) x;
    COMMIT TRANSACTION;
    SELECT @count;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
