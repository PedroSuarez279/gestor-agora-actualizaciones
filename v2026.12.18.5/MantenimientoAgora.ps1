function Get-AgoraMaintenanceProducts($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
SELECT p.Id,p.Name,f.Name AS Family,CAST(CASE WHEN EXISTS (
    SELECT 1 FROM dbo.ProductDataSheet ds WHERE ds.ProductId=p.Id AND ds.DeletionDate IS NULL
    AND ds.ImageId<>'00000000-0000-0000-0000-000000000000'
) OR EXISTS (
    SELECT 1 FROM dbo.SaleFormat sf WHERE sf.ProductId=p.Id AND sf.DeletionDate IS NULL
    AND (sf.IsBase=1 OR sf.SaleableAsMain=1) AND sf.StyleImageId<>'00000000-0000-0000-0000-000000000000'
) THEN 1 ELSE 0 END AS bit) AS HasImage
FROM dbo.Product p LEFT JOIN dbo.Family f ON f.Id=p.FamilyId
WHERE p.DeletionDate IS NULL AND p.Type=N'P' ORDER BY p.Name,p.Id FOR JSON PATH;
'@
}

function Read-AgoraMaintenancePrices($ConnectionString) {
    Read-AgoraJson $ConnectionString "SELECT p.Name AS Product,fam.Name AS Family,pl.Id AS TariffId,pl.Name AS Tariff,f.Id AS FormatId,f.Name AS FormatName,f.StyleText AS Label,f.IsBase,fp.Main AS Price,CONVERT(varchar(33),fp.UpdatedAt,126) AS Updated FROM dbo.SaleFormatPrice fp JOIN dbo.SaleFormat f ON f.Id=fp.SaleFormatId AND f.DeletionDate IS NULL AND f.SaleableAsMain=1 JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL AND p.Type=N'P' JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL LEFT JOIN dbo.Family fam ON fam.Id=p.FamilyId WHERE fp.Main IS NOT NULL ORDER BY p.Name,f.Name,pl.Name FOR JSON PATH;"
}

function Get-MaintenanceSaleFormat($Price) {
    $name = ([string]$Price.FormatName).Trim()
    $label = ([string]$Price.Label).Trim()
    $product = ([string]$Price.Product).Trim()
    if ($Price.IsBase) { return 'Plato único' }
    if ($label -and $label -ne $product -and $label -ne $name) { return $label }
    ($name -replace ('^' + [regex]::Escape($product) + '\s*[·–—-]\s*'), '').Trim()
}

function Get-MaintenancePriceChanges($Prices, [string]$Family, [string]$Format, [string]$Tariff, [decimal]$Amount, [bool]$Percent) {
    foreach ($price in $Prices) {
        $saleFormat = Get-MaintenanceSaleFormat $price
        if (($Family -and $price.Family -ne $Family) -or ($Format -and $saleFormat -ne $Format) -or
            ($Tariff -and $price.Tariff -ne $Tariff)) { continue }
        $old = [decimal]$price.Price
        $result = if ($Percent) { $old * (1D + $Amount / 100D) } else { $old + $Amount }
        $nextPrice = [Math]::Round($result,2,[MidpointRounding]::AwayFromZero)
        if ($nextPrice -lt 0 -or $nextPrice -gt 999999999.99D) { throw "El nuevo precio de «$($price.Product)» está fuera de rango." }
        if ($nextPrice -eq $old) { continue }
        [pscustomobject]@{ Product=$price.Product; Format=$saleFormat; Tariff=$price.Tariff; FormatId=$price.FormatId
            TariffId=$price.TariffId; Before=$old; After=$nextPrice; Updated=$price.Updated }
    }
}

function Get-CatalogPhotoBytes($Path) {
    $source = [Drawing.Image]::FromFile($Path)
    try {
        $scale = [Math]::Min(1,960 / [double][Math]::Max($source.Width,$source.Height))
        $bitmap = [Drawing.Bitmap]::new([Math]::Max(1,[int]($source.Width*$scale)),[Math]::Max(1,[int]($source.Height*$scale)))
        $stream = New-Object IO.MemoryStream
        try {
            $graphics = [Drawing.Graphics]::FromImage($bitmap)
            try {
                $graphics.Clear([Drawing.Color]::White)
                $graphics.InterpolationMode = 'HighQualityBicubic'
                $graphics.DrawImage($source,0,0,$bitmap.Width,$bitmap.Height)
            } finally { $graphics.Dispose() }
            $bitmap.Save($stream,[Drawing.Imaging.ImageFormat]::Jpeg)
            [Convert]::ToBase64String($stream.ToArray())
        } finally { $stream.Dispose(); $bitmap.Dispose() }
    } finally { $source.Dispose() }
}

function Get-MaintenanceInstallationIssues($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
WITH issues AS (
 SELECT N'Precio pendiente' AS Area,p.Name AS Item, f.Name + N' · ' + pl.Name AS Detail, f.Id AS FormatId, pl.Id AS TariffId
 FROM dbo.Product p JOIN dbo.SaleFormat f ON f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1
 CROSS JOIN dbo.PriceList pl LEFT JOIN dbo.SaleFormatPrice fp ON fp.SaleFormatId=f.Id AND fp.PriceListId=pl.Id
 WHERE p.DeletionDate IS NULL AND p.Type=N'P' AND pl.DeletionDate IS NULL AND fp.Main IS NULL
 UNION ALL
 SELECT N'Preparación sin impresora',t.Name,pos.Name,NULL,NULL
 FROM dbo.PreparationType t CROSS JOIN dbo.Pos pos
 WHERE t.DeletionDate IS NULL AND pos.Type IN (N'0',N'1',N'2') AND pos.DeletionDate IS NULL
 AND EXISTS (SELECT 1 FROM dbo.Product p JOIN dbo.SaleFormat f ON f.ProductId=p.Id AND f.DeletionDate IS NULL
            AND f.SaleableAsMain=1 WHERE p.PreparationTypeId=t.Id AND p.DeletionDate IS NULL)
 AND NOT EXISTS (SELECT 1 FROM dbo.KitchenPrinter k JOIN dbo.KitchenPrinterPreparationType kt ON kt.KitchenPrinterId=k.Id
                 WHERE k.PosId=pos.Id AND k.PrintOrders=1 AND NULLIF(k.SystemPrinter,N'') IS NOT NULL AND kt.PreparationTypeId=t.Id)
 UNION ALL
 SELECT N'Usuario sin perfil activo',u.Name,N'Revisar perfil',NULL,NULL
 FROM dbo.[User] u LEFT JOIN dbo.UserProfile r ON r.Id=u.ProfileId AND r.DeletionDate IS NULL
 WHERE u.DeletionDate IS NULL AND r.Id IS NULL
)
SELECT Area,Item,Detail,FormatId,TariffId FROM issues ORDER BY Area,Item,Detail FOR JSON PATH;
'@
}

function Save-AgoraMaintenanceChanges($Destination, $ConnectionString, [string]$Kind, $Rows) {
    if (!$Rows.Count) { return }
    $xml = New-Object Xml.XmlDocument
    $root = $xml.AppendChild($xml.CreateElement($Kind))
    $culture = [Globalization.CultureInfo]::InvariantCulture
    foreach ($item in $Rows) {
        $entry = $root.AppendChild($xml.CreateElement('item'))
        if ($Kind -eq 'prices') {
            $entry.SetAttribute('format',[string]$item.FormatId)
            $entry.SetAttribute('tariff',[string]$item.TariffId)
            $entry.SetAttribute('updated',[string]$item.Updated)
            $entry.SetAttribute('before',$item.Before.ToString($culture))
            $entry.SetAttribute('after',$item.After.ToString($culture))
        } else {
            $entry.SetAttribute('id',[string]$item.Id)
            if ($Kind -eq 'photos') { $entry.InnerText = Get-CatalogPhotoBytes $item.Path }
        }
    }
    $title = @{photos='Fotos de productos';prices='Actualizar precios en bloque';retire='Retirar productos de la venta'}[$Kind]
    $summary = switch ($Kind) {
        photos { @($Rows | Select-Object Id,Name,@{n='Archivo';e={[IO.Path]::GetFileName($_.Path)}}); break }
        retire { @($Rows | Select-Object Id,Name); break }
        prices { $Rows; break }
    }
    $audit = Start-AgoraHistory $Destination $title "$($Rows.Count) seleccionados" @{Cambios=@($summary)}
    $changed = Invoke-AgoraXmlSql $ConnectionString 'MantenimientoAgora.sql' $xml.OuterXml
    Complete-AgoraHistory $audit @{Actualizados=$changed}
    $changed
}

function New-MaintenanceGrid($Tab, [string[]]$Columns, [switch]$Choose) {
    $grid = New-CatalogGrid
    $grid.Anchor = 'Top, Left'
    $grid.ReadOnly = !$Choose
    if ($Choose) {
        $check = New-Object Windows.Forms.DataGridViewCheckBoxColumn
        $check.HeaderText = 'Aplicar'
        $check.FillWeight = 35
        [void]$grid.Columns.Add($check)
        $grid.Add_CurrentCellDirtyStateChanged({
            param($source,$eventArgs)
            if ($source.IsCurrentCellDirty -and $source.CurrentCell -is [Windows.Forms.DataGridViewCheckBoxCell]) {
                [void]$source.CommitEdit([Windows.Forms.DataGridViewDataErrorContexts]::Commit)
            }
        })
    }
    foreach ($column in $Columns) {
        $index = $grid.Columns.Add($column,$column)
        $grid.Columns[$index].ReadOnly = $true
    }
    $Tab.Controls.Add($grid)
    $resize = {
        param($sender,$eventArgs)
        $grid.SetBounds(15,72,[Math]::Max(0,$sender.ClientSize.Width-30),[Math]::Max(0,$sender.ClientSize.Height-120))
    }.GetNewClosure()
    $Tab.Add_ClientSizeChanged($resize)
    & $resize $Tab $null
    $grid
}

function New-MaintenanceStatus($Tab, [string]$Text) {
    $label = [Windows.Forms.Label]::new()
    Set-CatalogStatusStyle $label
    $label.Text = $Text
    $Tab.Controls.Add($label)
    $resize = {
        param($sender,$eventArgs)
        $label.SetBounds(15,[Math]::Max(72,$sender.ClientSize.Height-41),[Math]::Max(0,$sender.ClientSize.Width-30),30)
    }.GetNewClosure()
    $Tab.Add_ClientSizeChanged($resize)
    & $resize $Tab $null
    $label
}

function Show-AgoraMaintenance($Owner, $ConnectionString, [string]$Destination) {
    $page = New-CatalogDialog $Owner 'Mantenimiento' 'Revisa los cambios antes de aplicarlos en Ágora'
    Set-WorkspaceHeader $page.Controls[0]
    $tabs = New-Object Windows.Forms.TabControl
    $tabs.SetBounds(24,101,974,514)
    $tabs.Anchor = 'Top, Bottom, Left, Right'
    $photoTab = [Windows.Forms.TabPage]::new('Fotos')
    $retireTab = [Windows.Forms.TabPage]::new('Retirados')
    $priceTab = [Windows.Forms.TabPage]::new('Precios')
    $reviewTab = [Windows.Forms.TabPage]::new('Revisar instalación')
    $tabs.TabPages.AddRange(@($reviewTab,$priceTab,$photoTab,$retireTab))
    Set-CatalogTabStyle $tabs
    $page.Controls.Add($tabs)

    $photoGrid = New-MaintenanceGrid $photoTab @('Producto','Archivo propuesto','Estado') -Choose
    $photoFolder = New-CatalogAction 'Seleccionar carpeta' 15 14 170
    $choosePhoto = New-CatalogAction 'Elegir foto' 195 14 120
    $savePhotos = New-CatalogAction 'Aplicar seleccionadas' 325 14 178 -Primary
    $photoTab.Controls.AddRange(@($photoFolder,$choosePhoto,$savePhotos))
    $photoStatus = New-MaintenanceStatus $photoTab 'Cargando catálogo…'
    $loadPhotos = {
        param([string]$Folder)
        try {
            $files = @{}
            $images = if ($Folder) { Get-ChildItem -LiteralPath $Folder -File -ErrorAction Stop }
            foreach ($file in $images) {
                if ($file.Extension -notin '.jpg','.jpeg','.png','.bmp','.tif','.tiff') { continue }
                $key = Get-CatalogNameKey $file.BaseName
                if (!$key) { continue }
                $files[$key] = @($files[$key] | Where-Object { $_ }) + $file
            }
            $products = @(Get-AgoraMaintenanceProducts $ConnectionString)
            $nameCounts = @{}
            foreach ($product in $products) {
                $key = Get-CatalogNameKey $product.Name
                if ($key) { $nameCounts[$key]++ }
            }
            $photoGrid.Rows.Clear()
            foreach ($product in $products) {
                $key = Get-CatalogNameKey $product.Name
                $options = @($files[$key] | Where-Object { $_ })
                $unique = $options.Count -eq 1 -and $nameCounts[$key] -eq 1
                $path = if ($unique) { $options[0].FullName } else { '' }
                $state = if ($product.HasImage) { 'Ya tiene foto' } elseif ($unique) { 'Coincidencia por nombre' }
                    elseif ($options.Count) { 'Coincidencia dudosa' } elseif ($Folder) { 'Sin coincidencia' } else { 'Sin foto' }
                $i = $photoGrid.Rows.Add(@(($unique -and !$product.HasImage),$product.Name,[IO.Path]::GetFileName($path),$state))
                $photoGrid.Rows[$i].Tag = @{Id=$product.Id;Name=$product.Name;Path=$path}
            }
            $matched = @($photoGrid.Rows | Where-Object { $_.Tag.Path }).Count
            $photoStatus.Text = if ($Folder) { "$matched coincidencias en $($products.Count) productos. Revisa las fotos propuestas." }
                else { "$($products.Count) productos. Selecciona una fila y elige una foto, o busca coincidencias en una carpeta." }
        } catch { $photoStatus.Text = $_.Exception.GetBaseException().Message }
    }
    $photoFolder.Add_Click({
        $picker = New-Object Windows.Forms.FolderBrowserDialog
        try { if ($picker.ShowDialog($Owner) -eq 'OK') { & $loadPhotos $picker.SelectedPath } }
        finally { $picker.Dispose() }
    })
    $choosePhoto.Add_Click({
        $row = $photoGrid.CurrentRow
        if (!$row) { $photoStatus.Text = 'Selecciona un producto para asignarle una foto.'; return }
        $picker = New-Object Windows.Forms.OpenFileDialog
        $picker.Filter = 'Imágenes|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff'
        try {
            if ($picker.ShowDialog($Owner) -ne 'OK') { return }
            $row.Tag.Path = $picker.FileName
            $row.Cells[2].Value = [IO.Path]::GetFileName($picker.FileName)
            $row.Cells[3].Value = 'Elegida manualmente'
            $row.Cells[0].Value = $true
        } finally { $picker.Dispose() }
    })
    $savePhotos.Add_Click({
        if (!$photoGrid.EndEdit()) { return }
        $selected = @($photoGrid.Rows | Where-Object { $_.Cells[0].Value } | ForEach-Object Tag)
        if (!$selected.Count) { $photoStatus.Text = 'Marca las fotos que quieras aplicar.'; return }
        if (@($selected | Where-Object { !$_.Path }).Count) {
            [void][Windows.Forms.MessageBox]::Show($Owner,'Elige una imagen para cada fila seleccionada.','Fotos','OK','Warning')
            return
        }
        if ([Windows.Forms.MessageBox]::Show($Owner,"¿Guardar o sustituir las fotos de $($selected.Count) productos en $Destination?",'Fotos','YesNo','Question','Button2') -ne 'Yes') { return }
        try {
            $changed = Save-AgoraMaintenanceChanges $Destination $ConnectionString 'photos' $selected
            foreach ($row in $photoGrid.Rows) {
                if ($row.Cells[0].Value) { $row.Cells[3].Value = 'Guardada'; $row.Cells[0].Value = $false }
            }
            [void][Windows.Forms.MessageBox]::Show($Owner,"$changed fotos guardadas.",'Fotos')
        } catch { [void][Windows.Forms.MessageBox]::Show($Owner,$_.Exception.GetBaseException().Message,'Fotos','OK','Warning') }
    })

    $retireGrid = New-MaintenanceGrid $retireTab @('Producto','Familia','Estado') -Choose
    $readMenu = New-CatalogAction 'Seleccionar carta completa' 15 14 201
    $retireItems = New-CatalogAction 'Ocultar seleccionados' 226 14 183 -Primary
    $retireTab.Controls.AddRange(@($readMenu,$retireItems))
    $retireStatus = New-MaintenanceStatus $retireTab 'Selecciona la carta completa para compararla con los productos a la venta en Ágora.'
    $compareRetired = {
        param([string[]]$Paths)
        $retireGrid.Rows.Clear()
        try {
            $names = @{}
            foreach ($path in $Paths) {
                $readRows = @(Read-CatalogFile $path)
                if (@($readRows | Where-Object DesdeFactura).Count) { throw 'Usa una carta completa para detectar productos retirados. La factura solo contiene productos comprados.' }
                if (!$readRows.Count) { throw "No se detectaron productos en $([IO.Path]::GetFileName($path))." }
                foreach ($item in $readRows) {
                    $key = Get-CatalogNameKey $item.Producto
                    if ($key) { $names[$key] = $true }
                }
            }
            if (!$names.Count) { throw 'No se encontraron nombres válidos en la carta.' }
            $catalog = @(Read-AgoraCatalog $ConnectionString)
            $retireGrid.Rows.Clear()
            foreach ($item in $catalog) {
                if ($names.ContainsKey((Get-CatalogNameKey $item.Name)) -or !@($item.formats | Where-Object sellable).Count) { continue }
                $i = $retireGrid.Rows.Add(@($false,$item.Name,[string]$item.family,'No aparece en el archivo'))
                $retireGrid.Rows[$i].Tag = $item
            }
            $retireStatus.Text = if ($retireGrid.Rows.Count) { "$($retireGrid.Rows.Count) productos a la venta no aparecen en la carta. Marca los que quieras ocultar." }
                else { 'Todos los productos a la venta aparecen en la carta.' }
        } catch { $retireStatus.Text = $_.Exception.GetBaseException().Message }
    }
    $readMenu.Add_Click({
        $picker = New-Object Windows.Forms.OpenFileDialog
        $picker.Multiselect = $true
        $picker.Filter = 'Carta|*.pdf;*.docx;*.xlsx;*.csv;*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff'
        try { if ($picker.ShowDialog($Owner) -eq 'OK') { & $compareRetired $picker.FileNames } }
        finally { $picker.Dispose() }
    })
    $retireItems.Add_Click({
        if (!$retireGrid.EndEdit()) { return }
        $selected = @($retireGrid.Rows | Where-Object { $_.Cells[0].Value } | ForEach-Object Tag)
        if (!$selected.Count) { $retireStatus.Text = 'Marca los productos que quieras ocultar de la venta.'; return }
        $names = @($selected | ForEach-Object Name) -join ', '
        if ([Windows.Forms.MessageBox]::Show($Owner,"¿Quitar de la venta como principales en $Destination?`r`n`r`n$names",
            'Retirar productos','YesNo','Warning','Button2') -ne 'Yes') { return }
        try {
            $changed = Save-AgoraMaintenanceChanges $Destination $ConnectionString 'retire' $selected
            foreach ($row in @($retireGrid.Rows | Where-Object { $_.Cells[0].Value })) { $retireGrid.Rows.Remove($row) }
            [void][Windows.Forms.MessageBox]::Show($Owner,"$changed formatos de venta deshabilitados.",'Retirados')
        } catch { [void][Windows.Forms.MessageBox]::Show($Owner,$_.Exception.GetBaseException().Message,'Retirados','OK','Warning') }
    })

    $priceGrid = New-MaintenanceGrid $priceTab @('Producto','Formato','Tarifa','Antes (€)','Después (€)') -Choose
    $priceFilters = @{}
    $x = 15
    foreach ($filter in 'Familia','Formato','Tarifa','Ajuste','Valor') {
        $label = [Windows.Forms.Label]::new()
        $label.Text = $filter
        $label.SetBounds($x,9,135,20)
        $input = if ($filter -eq 'Valor') { [Windows.Forms.TextBox]::new() } else { [Windows.Forms.ComboBox]::new() }
        if ($input -is [Windows.Forms.ComboBox]) { $input.DropDownStyle = 'DropDownList' }
        $input.AccessibleName = $filter
        $width = if ($filter -in 'Valor','Ajuste') { 82 } else { 142 }
        $input.SetBounds($x,32,$width,27)
        $priceTab.Controls.AddRange(@($label,$input))
        $priceFilters[$filter] = $input
        $x += $width + 9
    }
    $previewPrice = New-CatalogAction 'Vista previa' 655 25 119
    $savePrices = New-CatalogAction 'Guardar precios' 783 25 163 -Primary
    $priceTab.Controls.AddRange(@($previewPrice,$savePrices))
    $priceStatus = New-MaintenanceStatus $priceTab 'Cargando precios…'
    $priceFilters.Ajuste.Items.AddRange(@('%','€'))
    $priceFilters.Ajuste.SelectedIndex = 0
    $priceState = @{Loaded=$false;Rows=@()}
    $showCurrentPrices = {
        $savePrices.Enabled = $false
        $priceGrid.Rows.Clear()
        foreach ($price in $priceState.Rows) {
            $format = Get-MaintenanceSaleFormat $price
            if (($priceFilters.Familia.SelectedIndex -gt 0 -and $price.Family -ne $priceFilters.Familia.SelectedItem) -or
                ($priceFilters.Formato.SelectedIndex -gt 0 -and $format -ne $priceFilters.Formato.SelectedItem) -or
                ($priceFilters.Tarifa.SelectedIndex -gt 0 -and $price.Tariff -ne $priceFilters.Tarifa.SelectedItem)) { continue }
            $i = $priceGrid.Rows.Add(@($false,$price.Product,$format,$price.Tariff,([decimal]$price.Price).ToString('0.00#'),''))
            $priceGrid.Rows[$i].Cells[0].ReadOnly = $true
        }
        $priceStatus.Text = "$($priceGrid.Rows.Count) precios vigentes. Introduce un ajuste y pulsa Vista previa."
    }
    $savePrices.Enabled = $false
    $photoState = @{Loaded=$false}
    $tabs.Add_SelectedIndexChanged({
        if ($tabs.SelectedTab -eq $photoTab -and !$photoState.Loaded) {
            & $loadPhotos
            $photoState.Loaded = $photoGrid.Rows.Count -gt 0
        }
        if ($tabs.SelectedTab -ne $priceTab -or $priceState.Loaded) { return }
        try {
            $prices = @(Read-AgoraMaintenancePrices $ConnectionString)
            $choices = @{Familia=@($prices.Family);Formato=@($prices | ForEach-Object { Get-MaintenanceSaleFormat $_ });Tarifa=@($prices.Tariff)}
            foreach ($key in $choices.Keys) {
                $box = $priceFilters[$key]
                $box.Items.Clear()
                [void]$box.Items.Add('Todas')
                foreach ($value in @($choices[$key] | Where-Object { $_ } | Sort-Object -Unique)) { [void]$box.Items.Add([string]$value) }
                $box.SelectedIndex = 0
            }
            $priceState.Rows = $prices
            $priceState.Loaded = $true
            & $showCurrentPrices
        } catch { $priceStatus.Text = $_.Exception.GetBaseException().Message }
    })
    foreach ($control in $priceFilters.Values) {
        $control.Add_TextChanged({ if ($priceState.Loaded) { & $showCurrentPrices } })
    }
    $previewPrice.Add_Click({
        try {
            & $showCurrentPrices
            $amountText = $priceFilters.Valor.Text.Trim().Replace(',','.')
            if ($amountText -notmatch '^[+-]?\d+(?:\.\d{1,2})?$') { throw 'Introduce un ajuste como 5, -5 o 0,50.' }
            $amount = [decimal]::Parse($amountText,[Globalization.CultureInfo]::InvariantCulture)
            $parameters = @(foreach ($key in 'Familia','Formato','Tarifa') {
                $box = $priceFilters[$key]
                if ($box.SelectedIndex -gt 0) { [string]$box.SelectedItem } else { '' }
            })
            $changes = @(Get-MaintenancePriceChanges @(Read-AgoraMaintenancePrices $ConnectionString) $parameters[0] $parameters[1] $parameters[2] $amount ($priceFilters.Ajuste.SelectedIndex -eq 0))
            $priceGrid.Rows.Clear()
            foreach ($change in $changes) {
                $i = $priceGrid.Rows.Add(@($true,$change.Product,$change.Format,$change.Tariff,$change.Before.ToString('0.00#'),$change.After.ToString('0.00')))
                $priceGrid.Rows[$i].Tag = $change
            }
            $savePrices.Enabled = $changes.Count -gt 0
            $priceStatus.Text = if ($changes.Count) { "$($changes.Count) cambios propuestos. Revisa los nuevos precios antes de guardar." }
                else { 'El ajuste no produce cambios con estos filtros.' }
        } catch { $priceStatus.Text = $_.Exception.GetBaseException().Message }
    })
    $savePrices.Add_Click({
        if (!$priceGrid.EndEdit()) { return }
        $selected = @($priceGrid.Rows | Where-Object { $_.Cells[0].Value } | ForEach-Object Tag)
        if (!$selected.Count) { return }
        if ([Windows.Forms.MessageBox]::Show($Owner,"¿Guardar $($selected.Count) cambios de precio en $Destination?",'Precios','YesNo','Question','Button2') -ne 'Yes') { return }
        try {
            $changed = Save-AgoraMaintenanceChanges $Destination $ConnectionString 'prices' $selected
            $priceState.Rows = @(Read-AgoraMaintenancePrices $ConnectionString)
            & $showCurrentPrices
            $priceStatus.Text = "$changed precios actualizados en Ágora."
        } catch { [void][Windows.Forms.MessageBox]::Show($Owner,$_.Exception.GetBaseException().Message,'Precios','OK','Warning') }
    })

    $reviewGrid = New-MaintenanceGrid $reviewTab @('Comprobación','Elemento','Detalle')
    $refreshReview = New-CatalogAction 'Ejecutar revisión' 15 14 186 -Primary
    $reviewStatus = New-MaintenanceStatus $reviewTab 'Comprobando impresión, usuarios y precios pendientes…'
    $fixIssue = New-CatalogAction 'Abrir corrección…' 211 14 170
    $fixIssue.Enabled = $false
    $reviewTab.Controls.AddRange(@($refreshReview,$fixIssue))
    $runReview = {
        try {
            $issues = @(Get-MaintenanceInstallationIssues $ConnectionString)
            $reviewGrid.Rows.Clear()
            foreach ($issue in $issues) { $reviewGrid.Rows[$reviewGrid.Rows.Add(@($issue.Area,$issue.Item,$issue.Detail))].Tag=$issue }
            $fixIssue.Enabled=[bool]$reviewGrid.CurrentRow.Tag
            $reviewStatus.Text = if ($issues.Count) { "$($issues.Count) incidencias detectadas" } else { 'Sin incidencias en estas comprobaciones' }
        } catch { $reviewStatus.Text = $_.Exception.GetBaseException().Message }
    }
    $refreshReview.Add_Click({ & $runReview })
    $reviewGrid.Add_CurrentCellChanged({$fixIssue.Enabled=[bool]$reviewGrid.CurrentRow.Tag})
    $fixIssue.Add_Click({
        $issue=$reviewGrid.CurrentRow.Tag
        if(!$issue){return}
        try {
            switch ($issue.Area) {
                'Preparación sin impresora' { Show-AgoraKitchenMap $Owner $ConnectionString $Destination $issue.Item $issue.Detail }
                'Usuario sin perfil activo' {
                    $profileChoices=@{}
                    foreach($profile in @(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.UserProfile WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')){
                        $profileChoices["$($profile.Name) · ID $($profile.Id)"]=$profile
                    }
                    Show-AgoraUserManagement $Owner $ConnectionString $Destination $profileChoices $issue.Item
                }
                'Precio pendiente' {
                    $amountText=[Microsoft.VisualBasic.Interaction]::InputBox("Precio para $($issue.Item) · $($issue.Detail) en $Destination.",'Completar precio')
                    if(!$amountText.Trim()){return}
                    $amount=Convert-ServicePrice $amountText
                    if([Windows.Forms.MessageBox]::Show($Owner,"¿Guardar $amount € para $($issue.Item) · $($issue.Detail) en $Destination?",
                        'Confirmar precio','YesNo','Question','Button2') -ne 'Yes'){return}
                    $request=New-ServiceXml 'missingPrice' @{format=$issue.FormatId;tariff=$issue.TariffId;amount=$amount}
                    $audit=Start-AgoraHistory $Destination 'Completar precio pendiente' $issue.Item @{Formato=$issue.FormatId;Tarifa=$issue.TariffId;Precio=$amount}
                    $saved=Invoke-AgoraXmlSql $ConnectionString 'MantenimientoAgora.sql' $request.OuterXml
                    Complete-AgoraHistory $audit @{Actualizados=$saved}
                }
            }
            $refreshReview.PerformClick()
        } catch { $reviewStatus.Text=$_.Exception.GetBaseException().Message }
    })
    $reviewGrid.Add_CellDoubleClick({param($sender,$eventArgs) if($eventArgs.RowIndex -ge 0){$fixIssue.PerformClick()} })
    Add-Type -AssemblyName Microsoft.VisualBasic
    & $runReview
    Show-WorkspacePage $page 'Mantenimiento'
}
