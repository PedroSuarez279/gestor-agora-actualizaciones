SET NOCOUNT ON;

DECLARE @category nvarchar(120) = ?, @parent nvarchar(120) = ?;
DECLARE @categoryId int, @savedColor nvarchar(10), @total int;

SELECT @categoryId = c.Id, @savedColor = c.StyleBackColor
FROM dbo.Category c
LEFT JOIN dbo.Category parent ON parent.Id = c.ParentCategoryId AND parent.DeletionDate IS NULL
WHERE c.DeletionDate IS NULL AND c.Name = @category
  AND ((@parent = N'' AND c.ParentCategoryId IS NULL) OR parent.Name = @parent);

IF @categoryId IS NULL
    THROW 51007, 'No se encontró esa categoría con el mismo padre en Ágora.', 1;

SELECT CONCAT(DB_NAME(), N' / ', @category, N' — color de la categoría: ',
              COALESCE(NULLIF(@savedColor, N''), N'(sin color)'), NCHAR(13), NCHAR(10),
              COALESCE(STUFF((
                  SELECT NCHAR(13) + NCHAR(10) + CONVERT(nvarchar(20), COUNT(*)) +
                         CASE WHEN f.IsBase = 1 THEN N' botones base: ' ELSE N' formatos adicionales: ' END +
                         COALESCE(NULLIF(f.StyleBackColor, N''), N'(sin color)')
                  FROM dbo.SaleFormat f
                  JOIN dbo.Product p ON p.Id = f.ProductId AND p.DeletionDate IS NULL
                  JOIN dbo.ProductCategory pc ON pc.ProductId = p.Id AND pc.CategoryId = @categoryId
                  WHERE f.DeletionDate IS NULL
                  GROUP BY f.IsBase, f.StyleBackColor
                  ORDER BY f.IsBase DESC, f.StyleBackColor
                  FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 2, N''), N'Sin formatos asociados.'));
