SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;

DECLARE @doc xml=CONVERT(xml,?);
DECLARE @mode nvarchar(15)=@doc.value('(/catalogOrder/@mode)[1]','nvarchar(15)'),
        @scope int=@doc.value('(/catalogOrder/@id)[1]','int'),
        @apply bit=@doc.value('(/catalogOrder/@apply)[1]','bit');
IF NOT EXISTS(SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51290,'Versión de esquema sin verificar para ordenar el TPV.',1;
IF @mode NOT IN(N'root',N'category',N'family') OR @scope<0 OR (@mode=N'root' AND @scope=0)
    THROW 51291,'Selecciona un grupo de TPV, categoría o familia válidos.',1;

DECLARE @items table(KeyName nvarchar(120),EntityType nvarchar(120),EntityId int,Name nvarchar(120),
    PRIMARY KEY(KeyName,EntityType,EntityId));

BEGIN TRY
    BEGIN TRANSACTION;
    IF @mode=N'root'
    BEGIN
        IF NOT EXISTS(SELECT 1 FROM dbo.PosGroup WHERE Id=@scope AND DeletionDate IS NULL)
            THROW 51292,'El grupo de TPV ya no está disponible.',1;
        DECLARE @key nvarchar(120)=CONCAT(N'ProductGroups_',@scope);
        INSERT @items
        SELECT @key,N'Category',c.Id,c.Name FROM dbo.Category c
        WHERE c.DeletionDate IS NULL AND c.ParentCategoryId IS NULL AND c.ShowInPos=1
            AND (c.ValidForAllPosGroups=1 OR EXISTS(SELECT 1 FROM dbo.CategoryPosGroups x WHERE x.CategoryId=c.Id AND x.PosGroupId=@scope))
        UNION ALL
        SELECT @key,N'Family',f.Id,f.Name FROM dbo.Family f
        WHERE f.DeletionDate IS NULL AND f.ParentFamilyId IS NULL AND f.ShowInPos=1
            AND (f.ValidForAllPosGroups=1 OR EXISTS(SELECT 1 FROM dbo.FamilyPosGroups x WHERE x.FamilyId=f.Id AND x.PosGroupId=@scope))
        UNION ALL
        SELECT @key,N'ProductForDirectSale',p.Id,p.Name
        FROM dbo.IndexedGroup g JOIN dbo.IndexItem i ON i.IndexedGroupId=g.Id AND i.EntityTypeName=N'ProductForDirectSale'
        JOIN dbo.Product p ON p.Id=i.EntityId AND p.DeletionDate IS NULL
        WHERE g.KeyName=@key;
    END
    ELSE IF @mode=N'category'
    BEGIN
        INSERT @items
        SELECT CONCAT(N'Category_',parent.Id),N'Category',child.Id,child.Name
        FROM dbo.Category parent JOIN dbo.Category child ON child.ParentCategoryId=parent.Id AND child.DeletionDate IS NULL
        WHERE parent.DeletionDate IS NULL AND (@scope=0 OR parent.Id=@scope)
        UNION ALL
        SELECT CONCAT(N'Category_',c.Id),N'Product',p.Id,p.Name
        FROM dbo.Category c JOIN dbo.ProductCategory pc ON pc.CategoryId=c.Id
        JOIN dbo.Product p ON p.Id=pc.ProductId AND p.DeletionDate IS NULL
        WHERE c.DeletionDate IS NULL AND (@scope=0 OR c.Id=@scope)
          AND EXISTS(SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1);
    END
    ELSE
    BEGIN
        INSERT @items
        SELECT CONCAT(N'Family_',parent.Id),N'Family',child.Id,child.Name
        FROM dbo.Family parent JOIN dbo.Family child ON child.ParentFamilyId=parent.Id AND child.DeletionDate IS NULL
        WHERE parent.DeletionDate IS NULL AND (@scope=0 OR parent.Id=@scope)
        UNION ALL
        SELECT CONCAT(N'Family_',f.Id),N'Product',p.Id,p.Name
        FROM dbo.Family f JOIN dbo.Product p ON p.FamilyId=f.Id AND p.DeletionDate IS NULL
        WHERE f.DeletionDate IS NULL AND (@scope=0 OR f.Id=@scope)
          AND EXISTS(SELECT 1 FROM dbo.SaleFormat sf WHERE sf.ProductId=p.Id AND sf.DeletionDate IS NULL AND sf.SaleableAsMain=1);
    END;

    DECLARE @ordered table(KeyName nvarchar(120),EntityType nvarchar(120),EntityId int,Position int,
        PRIMARY KEY(KeyName,EntityType,EntityId));
    INSERT @ordered
    SELECT KeyName,EntityType,EntityId,
        ROW_NUMBER() OVER(PARTITION BY KeyName ORDER BY Name COLLATE Modern_Spanish_CI_AI,EntityType,EntityId)-1
    FROM @items;

    IF @apply=1
    BEGIN
        INSERT dbo.IndexedGroup(KeyName)
        SELECT DISTINCT x.KeyName FROM @ordered x
        WHERE NOT EXISTS(SELECT 1 FROM dbo.IndexedGroup g WITH(UPDLOCK,HOLDLOCK) WHERE g.KeyName=x.KeyName);
        UPDATE i SET IndexedItemIndex=o.Position
        FROM dbo.IndexItem i JOIN dbo.IndexedGroup g ON g.Id=i.IndexedGroupId
        JOIN @ordered o ON o.KeyName=g.KeyName AND o.EntityType=i.EntityTypeName AND o.EntityId=i.EntityId;
        INSERT dbo.IndexItem(IndexedGroupId,EntityTypeName,EntityId,IndexedItemIndex)
        SELECT g.Id,o.EntityType,o.EntityId,o.Position
        FROM @ordered o JOIN dbo.IndexedGroup g ON g.KeyName=o.KeyName
        WHERE NOT EXISTS(SELECT 1 FROM dbo.IndexItem i WITH(UPDLOCK,HOLDLOCK)
            WHERE i.IndexedGroupId=g.Id AND i.EntityTypeName=o.EntityType AND i.EntityId=o.EntityId);
        IF EXISTS(
            SELECT 1 FROM @ordered o WHERE NOT EXISTS(
                SELECT 1 FROM dbo.IndexedGroup g JOIN dbo.IndexItem i ON i.IndexedGroupId=g.Id
                WHERE g.KeyName=o.KeyName AND i.EntityTypeName=o.EntityType AND i.EntityId=o.EntityId AND i.IndexedItemIndex=o.Position
            )
        ) THROW 51293,'El orden guardado no coincide con el orden calculado.',1;
    END;
    COMMIT TRANSACTION;
    SELECT COUNT(*) FROM @ordered;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
