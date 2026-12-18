SET NOCOUNT ON;
SET XACT_ABORT ON;
SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;
DECLARE @doc xml=CONVERT(xml,?), @changed int=0, @image uniqueidentifier='00000000-0000-0000-0000-000000000000';
IF NOT EXISTS(SELECT 1 FROM dbo.DBVersion WHERE version IN (N'873.0.0',N'910.0.0'))
    THROW 51200,'Versión de esquema incompatible con Operativa.',1;
BEGIN TRY
BEGIN TRANSACTION;
INSERT dbo.PreparationType(Name)
SELECT x.Name FROM (SELECT DISTINCT n.value('(@name)[1]','nvarchar(120)') AS Name FROM @doc.nodes('/template/type') q(n)) x
WHERE NOT EXISTS(SELECT 1 FROM dbo.PreparationType p WITH(UPDLOCK,HOLDLOCK) WHERE p.Name=x.Name AND p.DeletionDate IS NULL);
SET @changed+=@@ROWCOUNT;

DECLARE @notes table(Name nvarchar(100) PRIMARY KEY, GlobalNote bit, Priority int);
INSERT @notes
SELECT n.value('(@name)[1]','nvarchar(100)'),n.value('(@global)[1]','bit'),n.value('(@priority)[1]','int')
FROM @doc.nodes('/template/note') q(n);
INSERT dbo.PredefinedNote(Text,ValidForAllGroups,Priority,ShowInPos,ShowInDigitalMenu,StyleText,StyleBackColor,StyleImageId)
SELECT n.Name,n.GlobalNote,n.Priority,1,0,n.Name,N'0xFFBACDE2',@image
FROM @notes n
WHERE NOT EXISTS(SELECT 1 FROM dbo.PredefinedNote a WHERE a.Text=n.Name AND a.DeletionDate IS NULL)
AND (n.GlobalNote=1 OR EXISTS(
    SELECT 1 FROM @doc.nodes('/template/note/scope') q(g)
    WHERE g.value('(../@name)[1]','nvarchar(100)')=n.Name));
SET @changed+=@@ROWCOUNT;

DECLARE @noteScopes table(NoteName nvarchar(100),Kind nvarchar(12),ScopeName nvarchar(120),ParentName nvarchar(120));
INSERT @noteScopes
SELECT g.value('(../@name)[1]','nvarchar(100)'),g.value('(@kind)[1]','nvarchar(12)'),
   g.value('(@name)[1]','nvarchar(120)'),g.value('(@parent)[1]','nvarchar(120)')
FROM @doc.nodes('/template/note/scope') q(g);
;WITH matched AS (
    SELECT n.Id AS NoteId,s.Kind,g.Id AS GroupId FROM @noteScopes s
    CROSS APPLY (
        SELECT MIN(c.Id) AS Id FROM dbo.Category c LEFT JOIN dbo.Category p ON p.Id=c.ParentCategoryId
        WHERE s.Kind=N'Category' AND c.DeletionDate IS NULL AND c.ShowInPos=1
          AND c.Name=s.ScopeName AND ISNULL(p.Name,N'')=ISNULL(s.ParentName,N'') HAVING COUNT(*)=1
        UNION ALL
        SELECT MIN(f.Id) FROM dbo.Family f
        WHERE s.Kind=N'Family' AND f.DeletionDate IS NULL AND f.Name=s.ScopeName HAVING COUNT(*)=1
    ) g
    JOIN dbo.PredefinedNote n ON n.Text=s.NoteName AND n.DeletionDate IS NULL AND n.ValidForAllGroups=0 AND n.ShowInPos=1
)
INSERT dbo.PredefinedNotesGroups(PredefinedNoteId,ProductGroupType,ProductGroupId)
SELECT DISTINCT m.NoteId,m.Kind,m.GroupId FROM matched m WHERE NOT EXISTS(
 SELECT 1 FROM dbo.PredefinedNotesGroups g WHERE g.PredefinedNoteId=m.NoteId AND g.ProductGroupType=m.Kind AND g.ProductGroupId=m.GroupId);
SET @changed+=@@ROWCOUNT;

DECLARE @groups table(Seq int PRIMARY KEY, ParentFormat int, Name nvarchar(100), MinItems int, MaxItems int, Prep int, Mode int);
INSERT @groups
SELECT n.value('(@seq)[1]','int'), sf.Id,n.value('(@name)[1]','nvarchar(100)'),
       n.value('(@min)[1]','int'), n.value('(@max)[1]','int'),n.value('(@prep)[1]','int'),n.value('(@mode)[1]','int')
FROM @doc.nodes('/template/group') q(n)
CROSS APPLY (
    SELECT MIN(f.Id) AS Id FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
    WHERE p.Name=n.value('(@product)[1]','nvarchar(120)') AND (f.IsBase=1 AND n.value('(@base)[1]','bit')=1 OR f.Name=n.value('(@format)[1]','nvarchar(120)'))
      AND f.DeletionDate IS NULL AND f.SaleableAsMain=1 HAVING COUNT(*)=1
) sf;

IF @doc.exist('/template[@requireAllOptions="1"]')=1
BEGIN
    DECLARE @addonFormats table (Id int PRIMARY KEY);
    INSERT @addonFormats
    SELECT DISTINCT resolved.Id
    FROM @doc.nodes('/template/group/item') q(n)
    CROSS APPLY (
        SELECT MIN(sf.Id) AS Id FROM dbo.SaleFormat sf
        JOIN dbo.Product p ON p.Id=sf.ProductId AND p.DeletionDate IS NULL AND p.Type=N'P'
        WHERE p.Name=n.value('(@product)[1]','nvarchar(120)') AND sf.DeletionDate IS NULL
          AND ((sf.IsBase=1 AND n.value('(@base)[1]','bit')=1) OR sf.Name=n.value('(@format)[1]','nvarchar(120)'))
        HAVING COUNT(*)=1
    ) resolved;

    DECLARE @addonPrices table (FormatId int, TariffId int, Amount decimal(12,3), ReplacePrice bit, PRIMARY KEY(FormatId,TariffId));
    INSERT @addonPrices
    SELECT sf.Id,pl.Id,MIN(a.value('(@amount)[1]','decimal(12,3)')),
        MAX(COALESCE(a.value('(../../@replacePrices)[1]','int'),0))
    FROM @doc.nodes('/template/group/item/price') q(a)
    JOIN dbo.Product p ON p.Name=a.value('(../@product)[1]','nvarchar(120)') AND p.DeletionDate IS NULL
    JOIN dbo.SaleFormat sf ON sf.ProductId=p.Id AND
        ((sf.IsBase=1 AND a.value('(../@base)[1]','bit')=1) OR sf.Name=a.value('(../@format)[1]','nvarchar(120)'))
    JOIN @addonFormats chosen ON chosen.Id=sf.Id
    JOIN dbo.PriceList pl ON pl.Name=a.value('(@tariff)[1]','nvarchar(120)') AND pl.DeletionDate IS NULL
    GROUP BY sf.Id,pl.Id
    HAVING MIN(a.value('(@amount)[1]','decimal(12,3)'))=MAX(a.value('(@amount)[1]','decimal(12,3)'))
      AND MIN(a.value('(@amount)[1]','decimal(12,3)'))>=0;

    UPDATE fp SET Addin=a.Amount,UpdatedAt=SYSUTCDATETIME()
    FROM dbo.SaleFormatPrice fp JOIN @addonPrices a ON a.FormatId=fp.SaleFormatId AND a.TariffId=fp.PriceListId
    WHERE fp.Addin IS NULL OR (a.ReplacePrice=1 AND fp.Addin<>a.Amount);
    INSERT dbo.SaleFormatPrice(PriceListId,SaleFormatId,Addin,MenuItem,UpdatedAt)
    SELECT a.TariffId,a.FormatId,a.Amount,0,SYSUTCDATETIME() FROM @addonPrices a
    WHERE NOT EXISTS (SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.SaleFormatId=a.FormatId AND fp.PriceListId=a.TariffId);

    IF EXISTS (
        SELECT 1 FROM @addonFormats a CROSS JOIN dbo.PriceList pl
        WHERE pl.DeletionDate IS NULL AND NOT EXISTS (
            SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.SaleFormatId=a.Id AND fp.PriceListId=pl.Id AND fp.Addin>=0
        )
    ) THROW 51202,'Falta el precio de algún añadido en una tarifa activa de esta sede.',1;

    UPDATE f SET SaleableAsAddin=1 FROM dbo.SaleFormat f JOIN @addonFormats a ON a.Id=f.Id;
END;

DECLARE @items table(Seq int, AddinId int, Position int, PRIMARY KEY(Seq,AddinId));
INSERT @items
SELECT grp.Seq, af.Id,MIN(a.value('(@index)[1]','int'))
FROM @doc.nodes('/template/group/item') q(a)
JOIN @groups grp ON grp.Seq=a.value('(../@seq)[1]','int')
CROSS APPLY (
    SELECT MIN(f.Id) AS Id FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
    WHERE p.Name=a.value('(@product)[1]','nvarchar(120)') AND (f.IsBase=1 AND a.value('(@base)[1]','bit')=1 OR f.Name=a.value('(@format)[1]','nvarchar(120)'))
      AND f.DeletionDate IS NULL AND f.SaleableAsAddin=1 AND f.Id<>grp.ParentFormat HAVING COUNT(*)=1
) af GROUP BY grp.Seq,af.Id;

IF @doc.exist('/template[@requireAllOptions="1"]')=1 AND (
    (SELECT COUNT(*) FROM @groups) <> @doc.value('count(/template/group)','int')
    OR (SELECT COUNT(*) FROM @items) <> @doc.value('count(/template/group/item)','int')
)
    THROW 51201,'Algún formato u opción de añadido falta, no es vendible como añadido o es ambiguo en esta sede.',1;

DECLARE @new table(RoleId int, ParentFormat int, Name nvarchar(100));
;WITH newGroups AS (
    SELECT g.*,ROW_NUMBER() OVER(PARTITION BY g.ParentFormat ORDER BY g.Seq) AS Position
    FROM @groups g WHERE EXISTS(SELECT 1 FROM @items a WHERE a.Seq=g.Seq)
        AND g.MinItems<=(SELECT COUNT(*) FROM @items a WHERE a.Seq=g.Seq)
        AND NOT EXISTS(SELECT 1 FROM dbo.AddinRole r WHERE r.SaleFormatId=g.ParentFormat AND r.Name=g.Name)
        AND g.Seq=(SELECT MIN(g2.Seq) FROM @groups g2 WHERE g2.ParentFormat=g.ParentFormat AND g2.Name=g.Name)
)
INSERT dbo.AddinRole(Name,MinAddins,MaxAddins,AdditionMode,UsePreparationType,StyleText,StyleBackColor,StyleImageId,SaleFormatId,AddinRoleIndex)
OUTPUT inserted.Id,inserted.SaleFormatId,inserted.Name INTO @new
SELECT g.Name,g.MinItems,g.MaxItems,g.Mode,g.Prep,g.Name,N'0xFFBACDE2',@image,g.ParentFormat,
   g.Position+ISNULL((SELECT MAX(r.AddinRoleIndex) FROM dbo.AddinRole r WHERE r.SaleFormatId=g.ParentFormat),-1)
FROM newGroups g;
SET @changed+=@@ROWCOUNT;
INSERT dbo.AddinRoleAddin(AddinRoleId,AddinId,AddinIndex)
SELECT n.RoleId,a.AddinId,ROW_NUMBER() OVER(PARTITION BY n.RoleId ORDER BY a.Position,a.AddinId)-1
FROM @new n JOIN @groups g ON g.ParentFormat=n.ParentFormat AND g.Name=n.Name
JOIN @items a ON a.Seq=g.Seq
WHERE g.Seq=(SELECT MIN(g2.Seq) FROM @groups g2 WHERE g2.ParentFormat=g.ParentFormat AND g2.Name=g.Name);
UPDATE dbo.SaleFormat SET AskForAddins=1 WHERE Id IN(SELECT ParentFormat FROM @new);

COMMIT TRANSACTION;
SELECT @changed;
END TRY
BEGIN CATCH
IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
THROW;
END CATCH;
