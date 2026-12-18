function New-AgoraWorkbookRows($Products, $Prices, $Colors, [string]$Center, [decimal]$Tax) {
    $names = @{}
    $pricesByProduct = @{}
    if (!$Products.Count) { throw 'Selecciona al menos un producto.' }
    foreach ($priceRow in $Prices) {
        if (!$pricesByProduct.ContainsKey($priceRow.Tag)) {
            $pricesByProduct[$priceRow.Tag] = New-Object 'System.Collections.Generic.List[object]'
        }
        $pricesByProduct[$priceRow.Tag].Add($priceRow)
    }
    ,@('Familia', 'Categorías', 'Producto', 'Formato', 'Ratio', '% Impuesto', 'Control Stock',
        'Unidad de Medida', 'Vendible Principal', 'Vendible Añadido', 'Venta Peso', 'Color',
        'Texto Botón', 'Texto Documento', 'Texto Comanda', "PP $Center")
    foreach ($product in $Products) {
        $name = ([string]$product.Cells[0].Value).Trim()
        if (!$name -or $names.ContainsKey($name)) { throw "Hay un producto vacío o repetido: $name." }
        $names[$name] = $true
        $group = Get-CatalogGroup $product
        $family = ([string]$product.Cells[2].Value).Trim()
        $color = if ($Colors.ContainsKey($group.Key)) {
            $swatch = $Colors[$group.Key]
            '#{0:X2}{1:X2}{2:X2}' -f $swatch.R, $swatch.G, $swatch.B
        } else { '' }
        $variants = @($pricesByProduct[$product] | Where-Object { $_ })
        if (!$variants.Count) { throw "$name necesita al menos un formato de venta." }
        $isBeverage = Test-BeverageCategory @($group.Category, $family, $group.Parent)
        $formats = @{}
        $entries = @(foreach ($variant in $variants) {
            $label = [string]$variant.Cells[1].Value
            if ($variants.Count -eq 1 -and !$isBeverage -and $label -notmatch '^\d+ unidades$' -and
                $label -notin @('Media', 'Media ración', 'Entera', 'Chupito', 'Copa', 'Botella')) { $label = 'Plato único' }
            $price = ([string]$variant.Cells[2].Value).Trim().Replace(',', '.')
            $number = $null
            if ($price) {
                $parsedPrice = 0D
                if ($price -notmatch '^\d+(?:\.\d{1,2})?$' -or
                    ![decimal]::TryParse($price, [Globalization.NumberStyles]::AllowDecimalPoint, [Globalization.CultureInfo]::InvariantCulture, [ref]$parsedPrice)) {
                    throw "$name tiene un precio inválido para $label. Corrígelo o déjalo en blanco."
                }
                $number = $parsedPrice
            }
            if (!$label -or $label -eq 'Por definir' -or $formats.ContainsKey($label) -or ($variants.Count -gt 1 -and $label -eq 'Plato único')) {
                throw "Revisa los formatos de $name. Cada formato debe estar definido y aparecer una sola vez."
            }
            $formats[$label] = $true
            @{ Label = $label; Price = $number }
        })
        $category = if ($group.Category -ne 'Sin categoría') { $group.Category } else { '' }
        $isBase = $variants.Count -eq 1 -and $entries[0].Label -in @('Plato único', 'Unidad')
        $basePrice = if ($isBase) { $entries[0].Price }
        $baseSellable = if ($isBase) { 'Sí' } else { 'No' }
        ,@($family, $category, $name, '', $null, $Tax, 'No', 'Unidad', $baseSellable, 'No', 'No', $color,
            $name, $name, $name, $basePrice)
        if (!$isBase) {
            foreach ($entry in $entries) {
                $fullName = "$name · $($entry.Label)"
                $byWeight = if ($entry.Label -eq 'Por peso') { 'Sí' } else { 'No' }
                ,@('', '', $name, $fullName, 1D, $null, 'No', '', 'Sí', 'No', $byWeight, $color,
                    $entry.Label, $fullName, $fullName, $entry.Price)
            }
        }
    }
}

function Save-AgoraWorkbook($Path, $Rows) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    Add-Type -AssemblyName System.IO.Compression
    $sheetNamespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $packageNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $documentNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $parts = [ordered]@{
        '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
        '_rels/.rels' = "<Relationships xmlns='$packageNamespace'><Relationship Id='rId1' Type='$documentNamespace/officeDocument' Target='xl/workbook.xml'/></Relationships>"
        'xl/workbook.xml' = "<workbook xmlns='$sheetNamespace' xmlns:r='$documentNamespace'><sheets><sheet name='Productos' sheetId='1' r:id='rId1'/></sheets></workbook>"
        'xl/_rels/workbook.xml.rels' = "<Relationships xmlns='$packageNamespace'><Relationship Id='rId1' Type='$documentNamespace/worksheet' Target='worksheets/sheet1.xml'/></Relationships>"
    }
    $buffer = New-Object IO.MemoryStream
    try {
        $package = [IO.Compression.ZipArchive]::new($buffer, 'Create', $true)
        try {
            foreach ($part in $parts.GetEnumerator()) {
                $writer = [IO.StreamWriter]::new($package.CreateEntry($part.Key).Open())
                try { $writer.Write($part.Value) } finally { $writer.Dispose() }
            }
            $stream = $package.CreateEntry('xl/worksheets/sheet1.xml').Open()
            $xml = [Xml.XmlWriter]::Create($stream)
            try {
                $xml.WriteStartElement('worksheet', $sheetNamespace)
                $xml.WriteStartElement('sheetData', $sheetNamespace)
                for ($index = 0; $index -lt $Rows.Count; $index++) {
                    $row = $Rows[$index]
                    $rowNumber = $index + 1
                    $xml.WriteStartElement('row', $sheetNamespace)
                    $xml.WriteAttributeString('r', [string]$rowNumber)
                    for ($column = 0; $column -lt $row.Count; $column++) {
                        $value = $row[$column]
                        if ($null -eq $value -or ($value -is [string] -and !$value)) { continue }
                        $xml.WriteStartElement('c', $sheetNamespace)
                        $xml.WriteAttributeString('r', "$([char](65 + $column))$rowNumber")
                        if ($value -is [decimal]) {
                            $xml.WriteElementString('v', $sheetNamespace, $value.ToString([Globalization.CultureInfo]::InvariantCulture))
                        } else {
                            $xml.WriteAttributeString('t', 'inlineStr')
                            $xml.WriteStartElement('is', $sheetNamespace)
                            $xml.WriteElementString('t', $sheetNamespace, [string]$value)
                            $xml.WriteEndElement()
                        }
                        $xml.WriteEndElement()
                    }
                    $xml.WriteEndElement()
                }
                $xml.WriteEndElement()
                $xml.WriteEndElement()
            } finally {
                $xml.Dispose()
                $stream.Dispose()
            }
        } finally { $package.Dispose() }
        [IO.File]::WriteAllBytes($Path, $buffer.ToArray())
    } finally { $buffer.Dispose() }
}
