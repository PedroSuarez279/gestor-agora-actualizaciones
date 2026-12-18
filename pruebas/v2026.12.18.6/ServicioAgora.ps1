
function New-ServiceField($Container, [string]$Caption, [int]$Y, $Choices) {
    $label = [Windows.Forms.Label]::new()
    $label.Text = $Caption
    $label.SetBounds(18,$Y,218,25)
    if ($null -eq $Choices) {
        $control = [Windows.Forms.TextBox]::new()
    } else {
        $control = [Windows.Forms.ComboBox]::new()
        $control.DropDownStyle = 'DropDownList'
        foreach ($choice in $Choices) { [void]$control.Items.Add([string]$choice) }
        $control.AutoCompleteSource = 'ListItems'
        $control.AutoCompleteMode = 'SuggestAppend'
    }
    $control.AccessibleName = $Caption
    $control.SetBounds(241,$Y,615,27)
    $Container.Controls.AddRange(@($label,$control))
    $control
}

function New-ServiceXml([string]$RootName, $Attributes) {
    $document = New-Object Xml.XmlDocument
    $root = $document.AppendChild($document.CreateElement($RootName))
    foreach ($key in $Attributes.Keys) { $root.SetAttribute($key,[string]$Attributes[$key]) }
    $document
}

function Convert-ServicePrice([string]$Value) {
    $value = $Value.Trim().Replace(',','.')
    if ($value -notmatch '^\d{1,9}(?:\.\d{1,2})?$') { throw 'Escribe un importe desde 0,00 con hasta dos decimales.' }
    $value
}

function Get-ServiceScheduleXml([int]$CategoryId, [string]$From, [string]$To, [string]$Start, [string]$End, [string]$Days) {
    if ($CategoryId -le 0 -or $Days -notmatch '^[01]{7}$' -or $Days -notmatch '1') { throw 'Selecciona una categoría y al menos un día.' }
    $culture = [Globalization.CultureInfo]::InvariantCulture
    $startDate = [datetime]::ParseExact($From.Trim(),'dd/MM/yyyy',$culture)
    $endDate = [datetime]::ParseExact($To.Trim(),'dd/MM/yyyy',$culture)
    $startTime = [datetime]::ParseExact($Start.Trim(),'HH:mm',$culture)
    $endTime = [datetime]::ParseExact($End.Trim(),'HH:mm',$culture)
    if ($startDate -gt $endDate -or $startTime.TimeOfDay -ge $endTime.TimeOfDay) {
        throw 'La fecha y hora de fin deben ser posteriores a las de inicio. Para cruzar medianoche, guarda dos franjas.'
    }
    New-ServiceXml 'schedule' @{
        id=$CategoryId; from=$startDate.ToString('yyyy-MM-dd'); to=$endDate.ToString('yyyy-MM-dd')
        start=('1900-01-01T'+$startTime.ToString('HH:mm:ss')); end=('1900-01-01T'+$endTime.ToString('HH:mm:ss')); days=$Days
    }
}

function Show-AgoraService($Owner, $ConnectionString, [string]$Destination) {
    $page = New-CatalogDialog $Owner 'Servicio y cartas' 'Horarios de categorías, menús con elección y personalización de platos'
    Set-WorkspaceHeader $page.Controls[0]
    $serviceCategories = @(Read-AgoraJson $ConnectionString "SELECT c.Id,c.Name,p.Name AS Parent FROM dbo.Category c LEFT JOIN dbo.Category p ON p.Id=c.ParentCategoryId WHERE c.DeletionDate IS NULL AND c.ShowInPos=1 ORDER BY c.Name FOR JSON PATH;")
    $categoriesText = @(foreach ($group in $serviceCategories) { if ($group.Parent) { "$($group.Parent) › $($group.Name)" } else { $group.Name } })
    $formatQuery = "SELECT f.Id,f.ProductId,f.Name,p.Name AS Product,fam.Name AS Family,f.SaleableAsMain FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL AND p.Type=N'P' LEFT JOIN dbo.Family fam ON fam.Id=p.FamilyId WHERE f.DeletionDate IS NULL AND (f.SaleableAsMain=1 OR f.SaleableAsAddin=1) ORDER BY p.Name,f.Name,f.Id FOR JSON PATH;"
    $formats = @(Read-AgoraJson $ConnectionString $formatQuery)
    $categoryProducts = @(Read-AgoraJson $ConnectionString 'SELECT CategoryId,ProductId FROM dbo.ProductCategory FOR JSON PATH;')
    $main = @($formats | Where-Object SaleableAsMain)

    $tabs = [Windows.Forms.TabControl]::new()
    $tabs.SetBounds(24,106,974,445)
    $tabs.Anchor = 'Top, Bottom, Left, Right'
    $hours = [Windows.Forms.TabPage]::new('Cartas por horario')
    $menus = [Windows.Forms.TabPage]::new('Menús con elección')
    $extras = [Windows.Forms.TabPage]::new('Personalización por plato')
    $opsTab = [Windows.Forms.TabPage]::new('Operativa')
    $tabs.TabPages.AddRange(@($menus,$extras,$hours,$opsTab))
    Set-CatalogTabStyle $tabs
    $statusLine = [Windows.Forms.Label]::new()
    $statusLine.SetBounds(24,565,974,46)
    $statusLine.Anchor = 'Bottom, Left, Right'
    Set-CatalogStatusStyle $statusLine
    $page.Controls.AddRange(@($tabs,$statusLine))

    $scheduleCategory = New-ServiceField $hours 'Categoría visible en el TPV' 18 $categoriesText
    $from = New-ServiceField $hours 'Desde (dd/mm/aaaa)' 52 $null
    $to = New-ServiceField $hours 'Hasta (dd/mm/aaaa)' 86 $null
    $start = New-ServiceField $hours 'Hora de inicio (hh:mm)' 120 $null
    $end = New-ServiceField $hours 'Hora de fin (hh:mm)' 154 $null
    $from.Text = [datetime]::Today.ToString('dd/MM/yyyy')
    $to.Text = [datetime]::Today.AddYears(1).ToString('dd/MM/yyyy')
    $start.Text = '08:00'
    $end.Text = '12:00'
    $days = [Windows.Forms.CheckedListBox]::new()
    $days.AccessibleName = 'Días de publicación'
    $days.SetBounds(241,190,300,131)
    $days.CheckOnClick = $true
    foreach ($day in 'Lunes','Martes','Miércoles','Jueves','Viernes','Sábado','Domingo') { [void]$days.Items.Add($day,$true) }
    $saveHours = New-CatalogAction 'Publicar horario' 241 340 170 -Primary
    $hours.Controls.AddRange(@($days,$saveHours))
    $saveHours.Add_Click({
        try {
            if ($scheduleCategory.SelectedIndex -lt 0) { throw 'Elige una categoría.' }
            $group = $serviceCategories[$scheduleCategory.SelectedIndex]
            $mask = (@(for ($i=0;$i -lt 7;$i++) { [int]$days.GetItemChecked($i) }) -join '')
            $request = Get-ServiceScheduleXml $group.Id $from.Text $to.Text $start.Text $end.Text $mask
            $message = "¿Añadir una franja para «$($group.Name)» de $($start.Text) a $($end.Text) en $Destination?"
            if ([Windows.Forms.MessageBox]::Show($Owner,$message,'Publicar horario','YesNo','Question','Button2') -ne 'Yes') { return }
            $count = Invoke-AgoraXmlSql $ConnectionString 'ServicioAgora.sql' $request.OuterXml
            $statusLine.Text = if ($count) { 'Franja guardada en Ágora. Comprueba la categoría en el TPV.' } else { 'Esa franja ya está guardada.' }
        } catch { $statusLine.Text = $_.Exception.GetBaseException().Message }
    })

    $menuName = New-ServiceField $menus 'Nombre del menú u oferta' 18 $null
    $menuPrice = New-ServiceField $menus 'Precio del menú (€)' 52 $null
    $menuPlacement = New-ServiceField $menus 'Categoría del botón del menú' 86 $categoriesText
    $groups = @(foreach ($y in 120,154,188) { New-ServiceField $menus "Categoría de la elección $([int](($y-120)/34)+1)" $y $categoriesText })
    $optionFormat = New-ServiceField $menus 'Formato con suplemento' 222 @($main.Name)
    $optionPrice = New-ServiceField $menus 'Suplemento del formato (€)' 256 $null
    $menuHint = [Windows.Forms.Label]::new()
    $menuHint.Text = 'Una elección por grupo. El suplemento del formato se aplica en todas las tarifas activas.'
    $menuHint.SetBounds(18,296,876,30)
    Set-CatalogStatusStyle $menuHint
    $saveMenu = New-CatalogAction 'Crear menú en Ágora' 441 340 188
    $manageMenus = New-CatalogAction 'Ver e importar menús…' 241 340 188 -Primary
    $manageMenus.Add_Click({
        try { Show-AgoraMenus $page $ConnectionString $Destination }
        catch { $menuHint.Text=$_.Exception.GetBaseException().Message }
    })
    $menus.Controls.AddRange(@($menuHint,$saveMenu,$manageMenus))
    $saveMenu.Add_Click({
        $connection = $null
        try {
            $name = $menuName.Text.Trim().ToUpperInvariant()
            if (!$name -or $name.Length -gt 100 -or $menuPlacement.SelectedIndex -lt 0) { throw 'Indica el nombre y la categoría del botón.' }
            $price = Convert-ServicePrice $menuPrice.Text
            $selectedGroups = @($groups | Where-Object { $_.SelectedIndex -ge 0 })
            if (!$selectedGroups.Count) { throw 'Selecciona la categoría de al menos un grupo de elección.' }
            $placement = $serviceCategories[$menuPlacement.SelectedIndex]
            $request = New-ServiceXml 'formats' @{ menu=1; prepType='COCINA'; prepOrder='PRIMEROS' }
            $root = $request.DocumentElement
            $entry = $root.AppendChild($request.CreateElement('format'))
            foreach ($item in @{position=0;name=$name;label=$name;price=$price;sellable=1;isBase=1;ratio=1}.GetEnumerator()) { $entry.SetAttribute($item.Key,[string]$item.Value) }
            $index=0
            foreach ($selectedGroup in $selectedGroups) {
                $category = $serviceCategories[$selectedGroup.SelectedIndex]
                $entry = $root.AppendChild($request.CreateElement('group'))
                foreach ($item in @{index=$index;name=$category.Name;category=$category.Id;max=1}.GetEnumerator()) { $entry.SetAttribute($item.Key,[string]$item.Value) }
                $index++
            }
            if ($optionFormat.SelectedIndex -ge 0) {
                $entry = $root.AppendChild($request.CreateElement('supplement'))
                $entry.SetAttribute('format',[string]$main[$optionFormat.SelectedIndex].Id)
                $entry.SetAttribute('price',(Convert-ServicePrice $optionPrice.Text))
            }
            $message = "¿Crear «$name» a $price € con $index grupos en $Destination?"
            if ([Windows.Forms.MessageBox]::Show($Owner,$message,'Crear menú','YesNo','Question','Button2') -ne 'Yes') { return }
            $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
            $connection.Open()
            $sql = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ImportacionDirecta.sql'))
            $result = Invoke-AgoraDirectImport $connection @($name,'',$placement.Name,[string]$placement.Parent,'',$request.OuterXml) $sql
            $statusLine.Text = if ($result) { "Menú creado en Ágora · ID $result." } else { 'Ya existe un producto con ese nombre.' }
        } catch { $statusLine.Text = $_.Exception.GetBaseException().Message }
        finally { if ($connection) { $connection.Dispose() } }
    })

    $dishCategory = New-ServiceField $extras 'Categoría del plato' 18 $categoriesText
    $dish = New-ServiceField $extras 'Productos de la categoría' 52 @()
    $dish.Enabled = $false
    $selection = @{ Products=@(); Addons=$formats }
    $dishCategory.Add_SelectedIndexChanged({
        $dish.Items.Clear()
        $selection.Products = @()
        if ($dishCategory.SelectedIndex -ge 0) {
            $categoryId = $serviceCategories[$dishCategory.SelectedIndex].Id
            $productIds = [Collections.Generic.HashSet[int]]::new()
            foreach ($link in $categoryProducts) {
                if ($link.CategoryId -eq $categoryId) { [void]$productIds.Add($link.ProductId) }
            }
            $selection.Products = @($main | Where-Object { $productIds.Contains($_.ProductId) } | Group-Object ProductId)
        }
        $dish.Enabled = $selection.Products.Count -gt 0
        if ($dish.Enabled) {
            [void]$dish.Items.Add('Todos los productos de la categoría')
            foreach ($product in $selection.Products) {
                [void]$dish.Items.Add($product.Group[0].Product)
            }
        }
    })
    $notes = New-ServiceField $extras 'Notas separadas por punto y coma' 86 $null
    $addon = New-ServiceField $extras 'Producto y formato del añadido' 120 @()
    $refreshAddons = {
        $addon.Items.Clear()
        [void]$addon.Items.Add('Ninguno')
        foreach ($item in $selection.Addons) {
            [void]$addon.Items.Add("$($item.Product) · $($item.Name)")
        }
        $addon.SelectedIndex = 0
    }
    & $refreshAddons
    $newAddon = New-ServiceField $extras 'Nombre del extra nuevo' 154 $null
    $newAddon.MaxLength = 100
    $addonPrice = New-ServiceField $extras 'Precio del añadido (€)' 188 $null
    $addonPrice.Text = '0,20'
    $optionsHint = [Windows.Forms.Label]::new()
    $optionsHint.Text = 'Elige un añadido existente o escribe el nombre de uno nuevo. El precio se aplica en todas las tarifas activas.'
    $optionsHint.SetBounds(18,237,888,34)
    Set-CatalogStatusStyle $optionsHint
    $saveOptions = New-CatalogAction 'Guardar personalización' 241 282 199 -Primary
    $extras.Controls.AddRange(@($optionsHint,$saveOptions))
    $saveOptions.Add_Click({
        try {
            if ($dishCategory.SelectedIndex -lt 0) { throw 'Elige la categoría del plato.' }
            if (!$dish.Enabled) { throw 'La categoría no tiene productos con formatos de venta.' }
            if ($dish.SelectedIndex -lt 0) { throw 'Elige todos los productos o uno concreto.' }
            $category = $serviceCategories[$dishCategory.SelectedIndex]
            $products = @(if ($dish.SelectedIndex -eq 0) { $selection.Products } else { $selection.Products[$dish.SelectedIndex - 1] })
            $targetFormats = @($products | ForEach-Object { $_.Group })
            $labels = @($notes.Text -split ';' | ForEach-Object { $_.Trim().ToUpperInvariant() } | Where-Object { $_ } | Select-Object -Unique)
            $selectedAddon = if ($addon.SelectedIndex -gt 0) { $selection.Addons[$addon.SelectedIndex - 1] }
            $newName = $newAddon.Text.Trim().ToUpperInvariant()
            if ($selectedAddon -and $newName) { throw 'Elige un añadido existente o crea uno nuevo.' }
            if ((!$labels.Count -and !$selectedAddon -and !$newName) -or @($labels | Where-Object Length -gt 100).Count) { throw 'Escribe notas de hasta 100 caracteres o elige un añadido.' }
            if ($selectedAddon -and $selectedAddon.ProductId -in $targetFormats.ProductId) { throw 'El añadido debe ser de otro producto.' }
            $price = if ($selectedAddon -or $newName) { Convert-ServicePrice $addonPrice.Text } else { '0' }
            $fields = @{category=$category.Id;addon=[int]$selectedAddon.Id;price=$price}
            if ($newName) {
                $fields.createExtra=$newName
                $fields.customExtra=1
                $fields.keepPrice=1
            }
            $request = New-ServiceXml 'options' $fields
            foreach ($label in $labels) {
                $entry = $request.DocumentElement.AppendChild($request.CreateElement('note'))
                $entry.SetAttribute('text',$label)
            }
            foreach ($target in $targetFormats) {
                $entry = $request.DocumentElement.AppendChild($request.CreateElement('target'))
                $entry.SetAttribute('id',[string]$target.ProductId)
                $entry.SetAttribute('format',[string]$target.Id)
                $breakfast = (Get-DefaultDishOptions $target.Product '' $category.Name).Breakfast -or
                    (Get-DefaultDishOptions $target.Product '' $target.Family).Breakfast
                $entry.SetAttribute('breakfast',[string][int]$breakfast)
            }
            $scope = if ($dish.SelectedIndex -eq 0) { "$($products.Count) productos" } else { "«$($targetFormats[0].Product)»" }
            $message = "¿Guardar la personalización de $scope en «$($category.Name)» ($($targetFormats.Count) formatos) en $Destination?"
            if ($newName) { $message += "`r`nSe creará «$newName» como extra a $price €." }
            if ($selectedAddon) { $message += "`r`nEl precio de «$($selectedAddon.Name)» como añadido será $price € en todas las tarifas activas." }
            if ([Windows.Forms.MessageBox]::Show($Owner,$message,'Guardar personalización','YesNo','Question','Button2') -ne 'Yes') { return }
            $count = Invoke-AgoraXmlSql $ConnectionString 'ServicioAgora.sql' $request.OuterXml
            $statusLine.Text = "Personalización guardada para $scope en Ágora."
            if ($newName) {
                $newAddon.Clear()
                try {
                    $selection.Addons = @(Read-AgoraJson $ConnectionString $formatQuery)
                    & $refreshAddons
                } catch {
                    $statusLine.Text += ' Vuelve a abrir Servicio para actualizar la lista de añadidos.'
                }
            }
        } catch { $statusLine.Text = $_.Exception.GetBaseException().Message }
    })
    $removeOptions = New-CatalogAction 'Quitar añadidos o notas…' 452 282 210
    $extras.Controls.Add($removeOptions)
    $removeOptions.Add_Click({
        try {
            if ($dishCategory.SelectedIndex -lt 0 -or $dish.SelectedIndex -lt 0) {
                throw 'Elige una categoría y todos sus productos o un producto concreto.'
            }
            $category = $serviceCategories[$dishCategory.SelectedIndex]
            $products = @(if ($dish.SelectedIndex -eq 0) { $selection.Products } else { $selection.Products[$dish.SelectedIndex - 1] })
            $targetFormats = @($products | ForEach-Object { $_.Group })
            $productIds = ($targetFormats.ProductId | ForEach-Object { [int]$_ } | Sort-Object -Unique) -join ','
            $formatIds = ($targetFormats.Id | ForEach-Object { [int]$_ }) -join ','
            $choices = @(Read-AgoraJson $ConnectionString @"
SELECT Kind,Id,Label FROM (
    SELECT DISTINCT N'addon' AS Kind, f.Id, CONCAT(N'Añadido · ',p.Name,N' · ',f.Name) AS Label
    FROM dbo.AddinRole r JOIN dbo.AddinRoleAddin a ON a.AddinRoleId=r.Id
    JOIN dbo.SaleFormat f ON f.Id=a.AddinId JOIN dbo.Product p ON p.Id=f.ProductId
    WHERE r.SaleFormatId IN ($formatIds)
    UNION ALL
    SELECT DISTINCT N'note', n.Id, CONCAT(N'Nota · ',n.Text)
    FROM dbo.PredefinedNote n JOIN dbo.PredefinedNotesGroups g
        ON g.PredefinedNoteId=n.Id AND g.ProductGroupType=N'Category'
    JOIN dbo.Category c ON c.Id=g.ProductGroupId AND c.DeletionDate IS NULL
        AND c.ShowInPos=0 AND c.ShowInMenuConfiguration=0
    JOIN dbo.ProductCategory pc ON pc.CategoryId=c.Id
    WHERE pc.ProductId IN ($productIds) AND c.Name=CONCAT(N'NOTAS DE PREPARACIÓN · ',pc.ProductId)
        AND n.DeletionDate IS NULL AND n.ValidForAllGroups=0
        AND NOT EXISTS (SELECT 1 FROM dbo.ProductCategory other WHERE other.CategoryId=c.Id AND other.ProductId<>pc.ProductId)
) choices ORDER BY Kind,Label,Id FOR JSON PATH;
"@)
            if (!$choices.Count) { throw 'La selección no tiene añadidos ni notas propias para quitar.' }
            $scope = if ($dish.SelectedIndex -eq 0) { "$($products.Count) productos de «$($category.Name)»" } else { "«$($targetFormats[0].Product)»" }
            $dialog = [Windows.Forms.Form]::new()
            try {
                $dialog.Text = 'Quitar añadidos o notas'
                $dialog.ClientSize = [Drawing.Size]::new(900,168)
                $dialog.StartPosition = 'CenterParent'
                $dialog.FormBorderStyle = 'FixedDialog'
                $dialog.MaximizeBox = $false
                $dialog.MinimizeBox = $false
                $itemPicker = New-ServiceField $dialog 'Añadido o nota' 20 @($choices.Label)
                $hint = [Windows.Forms.Label]::new()
                $hint.Text = "Se quitará de $scope. Las notas compartidas se gestionan desde Ágora."
                $hint.SetBounds(18,62,864,34)
                $apply = New-CatalogAction 'Quitar de la selección' 241 106 200
                $apply.Enabled = $false
                $apply.DialogResult = 'OK'
                $cancel = New-CatalogAction 'Cancelar' 452 106 120
                $cancel.DialogResult = 'Cancel'
                $dialog.CancelButton = $cancel
                $itemPicker.Add_SelectedIndexChanged({ $apply.Enabled = $itemPicker.SelectedIndex -ge 0 })
                $dialog.Controls.AddRange(@($hint,$apply,$cancel))
                if ($dialog.ShowDialog($Owner) -ne 'OK') { return }
                $chosen = $choices[$itemPicker.SelectedIndex]
            } finally { $dialog.Dispose() }
            $request = New-ServiceXml 'removeOptions' @{category=$category.Id;kind=$chosen.Kind;option=$chosen.Id}
            foreach ($target in $targetFormats) {
                $entry = $request.DocumentElement.AppendChild($request.CreateElement('target'))
                $entry.SetAttribute('id',[string]$target.ProductId)
                $entry.SetAttribute('format',[string]$target.Id)
            }
            $count = Invoke-AgoraXmlSql $ConnectionString 'ServicioAgora.sql' $request.OuterXml
            $statusLine.Text = if ($count) { "Se quitaron $count asociaciones de $scope." } else { 'El añadido o la nota ya no estaba asociado a la selección.' }
        } catch { $statusLine.Text = $_.Exception.GetBaseException().Message }
    })


    $bulkAddonPrices = New-CatalogAction 'Precios de añadidos…' 674 282 185
    $extras.Controls.Add($bulkAddonPrices)
    $bulkAddonPrices.Add_Click({
        try {
            $result = Set-AgoraAddonPrices $Owner $ConnectionString $Destination
            if ($result) { $statusLine.Text = $result }
        } catch { $statusLine.Text = $_.Exception.GetBaseException().Message }
    })
    $addonHistory = New-CatalogAction 'Historial de precios…' 674 325 185
    $extras.Controls.Add($addonHistory)
    $addonHistory.Add_Click({ Show-AgoraHistory $Owner $Destination { $ConnectionString } })
    $simulateOrder = New-CatalogAction 'Simular pedido…' 452 325 210
    $extras.Controls.Add($simulateOrder)
    $simulateOrder.Add_Click({
        try { Show-AgoraOrderSimulation $Owner $ConnectionString $Destination }
        catch { $statusLine.Text=$_.Exception.GetBaseException().Message }
    })
    $opsTitles = @('Guardar plantilla…','Aplicar plantilla…','Peticiones y programación…','Exportar informe PDF…')
    $opsDetails = @(
        'Guarda los tipos de preparación, las notas y los grupos de añadidos de este local.'
        'Elige qué partes de una plantilla quieres reutilizar en esta instalación.'
        'Revisa mensajes del cliente y prepara precios, disponibilidad temporal y cambios de carta.'
        'Genera un informe de centros, planos, usuarios, rutas de impresión y revisiones pendientes.'
    )
    $opsFunctions = @('Save-AgoraOpsTemplate','Import-AgoraOpsTemplate','Show-AgoraOpsDesk','Export-AgoraDeliveryReport')
    for ($i=0;$i -lt $opsTitles.Count;$i++) {
        $top=20+60*$i
        $action=New-CatalogAction $opsTitles[$i] 18 $top 234
        $action.Tag=$opsFunctions[$i]
        $detail=[Windows.Forms.Label]::new()
        $detail.SetBounds(269,($top+7),650,29)
        $detail.Text=$opsDetails[$i]
        $action.Add_Click({
            param($sender,$eventArgs)
            try {
                $page.UseWaitCursor=$false
                $result=& $sender.Tag $Owner $ConnectionString $Destination
                if($result){$statusLine.Text=$result}
            }catch{$statusLine.Text=$_.Exception.GetBaseException().Message}
        })
        $opsTab.Controls.AddRange(@($action,$detail))
    }
    Set-AgoraOpsConnection $ConnectionString $Destination
    Show-WorkspacePage $page 'Servicio'
}



function Set-AgoraAddonPrices($Owner, $ConnectionString, [string]$Destination) {
    $tariffs = @(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PriceList WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    $addons = @(Read-AgoraJson $ConnectionString @'
SELECT f.Id,p.Name AS Product,f.Name AS FormatName,
    JSON_QUERY((SELECT fp.PriceListId,fp.Addin FROM dbo.SaleFormatPrice fp
        JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
        WHERE fp.SaleFormatId=f.Id FOR JSON PATH)) AS Prices,
    JSON_QUERY((SELECT DISTINCT p2.Name AS Product, f2.Name AS FormatName
        FROM dbo.AddinRoleAddin a JOIN dbo.AddinRole r ON r.Id=a.AddinRoleId
        JOIN dbo.SaleFormat f2 ON f2.Id=r.SaleFormatId AND f2.DeletionDate IS NULL
        JOIN dbo.Product p2 ON p2.Id=f2.ProductId AND p2.DeletionDate IS NULL
        WHERE a.AddinId=f.Id ORDER BY p2.Name,f2.Name FOR JSON PATH)) AS UsedBy
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId
WHERE f.SaleableAsAddin=1 AND f.DeletionDate IS NULL AND p.DeletionDate IS NULL
ORDER BY p.Name,f.Name,f.Id FOR JSON PATH;
'@)
    if (!$addons.Count) { return 'Ágora no tiene formatos activos habilitados como añadidos.' }
    if (!$tariffs.Count) { return 'Ágora no tiene tarifas activas.' }

    $dialog = New-CatalogDialog $Owner 'Precios de añadidos' 'Consulta los importes actuales y prepara los cambios antes de publicarlos'
    Set-WorkspaceHeader $dialog.Controls[0]
    $pending = @{}
    try {
        $search = New-ServiceField $dialog 'Buscar añadido' 106 $null
        $search.Width = 330
        $onlyPending = [Windows.Forms.CheckBox]::new()
        $onlyPending.Text = 'Solo cambios pendientes'
        $onlyPending.SetBounds(596,105,230,28)
        $grid = New-CatalogGrid
        $grid.SetBounds(24,145,974,258)
        $grid.Anchor = 'Top, Left, Right'
        $grid.MultiSelect = $true
        [void]$grid.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
        $grid.Columns[0].HeaderText = 'Marcar'
        $grid.Columns[0].AutoSizeMode = 'None'
        $grid.Columns[0].Width = 58
        foreach ($label in @('Producto','Formato') + @($tariffs.Name) + @('Pendiente')) {
            $column = $grid.Columns[$grid.Columns.Add('',[string]$label)]
            $column.ReadOnly = $true
        }
        $grid.Columns[1].FillWeight = 175
        $grid.Add_CurrentCellDirtyStateChanged({ if ($grid.IsCurrentCellDirty) { [void]$grid.CommitEdit('Commit') } })
        $usage = [Windows.Forms.TextBox]::new()
        $usage.AccessibleName = 'Platos y formatos que usan el añadido'
        $usage.SetBounds(24,420,974,68)
        $usage.Multiline = $true
        $usage.ReadOnly = $true
        $usage.ScrollBars = 'Vertical'
        $usage.Anchor = 'Top, Left, Right'
        $updateUsage = {
            $item = $grid.CurrentRow.Tag
            $usage.Text = if (!$item) { '' } elseif (!$item.UsedBy.Count) { "«$($item.Product)» no figura en ningún grupo de añadidos activo." }
                else { "«$($item.Product)» se usa en:" + [Environment]::NewLine +
                    (@($item.UsedBy | ForEach-Object { "$($_.Product) · $($_.FormatName)" }) -join [Environment]::NewLine) }
        }
        $grid.Add_CurrentCellChanged({ & $updateUsage })
        $all = New-CatalogAction 'Marcar visibles' 24 502 135
        $none = New-CatalogAction 'Desmarcar visibles' 169 502 151
        $price = [Windows.Forms.TextBox]::new()
        $price.AccessibleName = 'Nuevo precio en euros'
        $price.SetBounds(334,508,90,26)
        $price.Text = '0,00'
        $queue = New-CatalogAction 'Preparar precio (€)' 435 502 162
        $clear = New-CatalogAction 'Descartar marcados' 607 502 160
        $save = New-CatalogAction 'Publicar cambios' 818 570 180 -Primary
        $hint = [Windows.Forms.Label]::new()
        $hint.SetBounds(24,576,775,44)
        $checkedIds = [Collections.Generic.HashSet[int]]::new()
        $viewState = @{ Redrawing=$false }
        $render = {
            $viewState.Redrawing = $true
            try {
                $grid.Rows.Clear()
                $filterText = Get-CatalogNameKey $search.Text
                foreach ($item in $addons) {
                    $id = [int]$item.Id
                    if ($onlyPending.Checked -and !$pending.ContainsKey($id)) { continue }
                    if ($filterText -and !(Get-CatalogNameKey "$($item.Product) $($item.FormatName)").Contains($filterText)) { continue }
                    $cells = @($checkedIds.Contains($id),$item.Product,$item.FormatName)
                    foreach ($tariff in $tariffs) {
                        $value = ($item.Prices | Where-Object PriceListId -eq $tariff.Id | Select-Object -First 1).Addin
                        $cells += if ($null -eq $value) { 'Sin precio' } else { '{0:N2} €' -f $value }
                    }
                    $cells += if ($pending.ContainsKey($id)) { "$($pending[$id]) €" } else { '' }
                    $grid.Rows[$grid.Rows.Add([object[]]$cells)].Tag = $item
                }
            } finally { $viewState.Redrawing=$false }
            if ($grid.CurrentRow) { $grid.ClearSelection(); $grid.CurrentRow.Selected = $true }
            & $updateUsage
            $hint.Text = "$($pending.Count) formatos pendientes. Los precios preparados se aplicarán en todas las tarifas activas."
            $save.Enabled = $pending.Count -gt 0
        }
        $grid.Add_CellValueChanged({
            param($sender,$eventArgs)
            if ($viewState.Redrawing -or $eventArgs.RowIndex -lt 0 -or $eventArgs.ColumnIndex -ne 0) { return }
            $row = $grid.Rows[$eventArgs.RowIndex]
            if ($row.Cells[0].Value) { [void]$checkedIds.Add([int]$row.Tag.Id) }
            else { [void]$checkedIds.Remove([int]$row.Tag.Id) }
        })
        $search.Add_TextChanged({ & $render })
        $onlyPending.Add_CheckedChanged({ & $render })
        $all.Add_Click({ foreach ($row in $grid.Rows) { $row.Cells[0].Value = $true } })
        $none.Add_Click({ foreach ($row in $grid.Rows) { $row.Cells[0].Value = $false } })
        $queue.Add_Click({
            try {
                if (!$checkedIds.Count) { throw 'Marca los añadidos que quieres cambiar.' }
                $amount = Convert-ServicePrice $price.Text
                foreach ($id in $checkedIds) { $pending[$id] = $amount }
                $checkedIds.Clear()
                & $render
            } catch { $hint.Text = $_.Exception.GetBaseException().Message }
        })
        $clear.Add_Click({
            foreach ($id in $checkedIds) { $pending.Remove($id) }
            $checkedIds.Clear()
            & $render
        })
        $save.Add_Click({
            if (!$pending.Count) { return }
            $summary = @($pending.Values | Group-Object | ForEach-Object { "$($_.Count) formatos a $($_.Name) €" }) -join [Environment]::NewLine
            if ([Windows.Forms.MessageBox]::Show($dialog,"¿Publicar en $Destination?"+[Environment]::NewLine+$summary,
                'Precios de añadidos','YesNo','Question','Button2') -eq 'Yes') { $dialog.DialogResult='OK' }
        })
        $dialog.Controls.AddRange(@($search,$onlyPending,$grid,$usage,$all,$none,$price,$queue,$clear,$save,$hint))
        & $render
        if ($dialog.ShowDialog($Owner) -ne 'OK') { return }
    } finally { $dialog.Dispose() }

    $request = New-ServiceXml 'addonPrices' @{}
    $planned = @(foreach ($id in $pending.Keys) {
        $target = $request.DocumentElement.AppendChild($request.CreateElement('target'))
        $target.SetAttribute('id',[string]$id)
        $target.SetAttribute('price',$pending[$id])
        $item = $addons | Where-Object Id -eq $id
        @{ Product=$item.Product; Format=$item.FormatName; Price=$pending[$id] }
    })
    $audit = Start-AgoraHistory $Destination 'Precios de añadidos en bloque' "$($pending.Count) formatos" $planned
    $changes = @(Invoke-AgoraXmlSql $ConnectionString 'ServicioAgora.sql' $request.OuterXml -Json | Where-Object { $_ })
    Complete-AgoraHistory $audit @{ AddonPriceBatch=$changes }
    if ($changes.Count) { "Se actualizaron $($changes.Count) precios de añadido. Puedes deshacer el lote desde el historial." }
    else { 'Los formatos seleccionados ya tenían esos precios.' }
}

function Get-DefaultDishOptions([string]$Name, [string]$Ingredients, [string]$Category) {
    $breakfast = ($Name -match '^(?:tostad[ao]s?|molletitos?|molletes?)(?:\s|$)' -or
        ($Category -match '^desayunos?$' -and !$Name.StartsWith('EXTRA DE ') -and
         $Name -match '^(?:aceite|tomate|mantequilla|mermelada|zurrapa|jam[oó]n|aguacate|pat[eé]|queso)(?:\s|$)'))
    $burger = $Name -match '\b(?:hamburguesas?|burgers?)\b'
    $notes = @(
        if ($burger -or $Ingredients -match '\bcebolla\b') { 'SIN CEBOLLA' }
        if ($burger -or $Ingredients -match '\bsalsas?\b') { 'SIN SALSA'; 'SALSA APARTE' }
        if ($Name -match '\b(?:solomillo|entrecot|chulet[oó]n|filete de vaca|filete de ternera)\b' -or
            ($burger -and $Name -match '\b(?:vaca|ternera|buey)\b')) {
            'POCO HECHA'; 'AL PUNTO'; 'MUY HECHA'
        }
    )
    if ($breakfast) { $notes += @('PAN DE BARRA','MOLLETE','PAN INTEGRAL','CHAPATA','PAN DE MOLDE') }
    $addons = @(if ($breakfast) { 'EXTRA DE TOMATE'; 'EXTRA DE ACEITE'; 'EXTRA DE MANTEQUILLA'; 'EXTRA DE MERMELADA'; 'EXTRA DE JAMÓN'; 'EXTRA DE QUESO' }
        elseif ($burger) { 'EXTRA DE QUESO' })
    @{ Notes=$notes; Addons=$addons; Breakfast=$breakfast }
}

function Publish-ImportedDishOptions($ConnectionString, $Imported, $ProductRows) {
    $rowsByName = @{}
    foreach ($row in $ProductRows) {
        $name = ([string]$row.Cells[0].Value).Trim()
        if ($name) { $rowsByName[$name] = $row }
    }
    $targets = @(foreach ($record in $Imported) {
        $row = $rowsByName[$record.Name]
        $option = Get-DefaultDishOptions $record.Name ([string]$row.Tag.Ingredientes) ([string]$row.Cells[1].Value)
        $documentAddons=@($row.Tag.Addons | Where-Object {$_})
        if ($option.Notes.Count -or $option.Addons.Count -or $documentAddons.Count) {
            @{Record=$record;Option=$option;DocumentAddons=$documentAddons}
        }
    })
    if (!$targets.Count) { return }

    $formats = @(Read-AgoraJson $ConnectionString @"
SELECT f.Id,f.ProductId,f.Name,f.StyleText,f.SaleableAsMain,
 CAST(CASE WHEN f.SaleableAsAddin=1 AND EXISTS(SELECT 1 FROM dbo.PriceList WHERE DeletionDate IS NULL)
           AND NOT EXISTS(SELECT 1 FROM dbo.PriceList pl WHERE pl.DeletionDate IS NULL AND NOT EXISTS(
               SELECT 1 FROM dbo.SaleFormatPrice fp WHERE fp.PriceListId=pl.Id AND fp.SaleFormatId=f.Id AND fp.Addin>=0))
      THEN 1 ELSE 0 END AS bit) AS PricedAddon
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL AND p.Type=N'P'
WHERE f.DeletionDate IS NULL FOR JSON PATH;
"@)
    foreach ($target in $targets) {
        $record = $target.Record
        $option = $target.Option
        try {
            $documentAddons=$target.DocumentAddons
            $dishFormats = @(if ($option.Addons.Count -or $documentAddons.Count) { $formats | Where-Object { $_.ProductId -eq $record.ProductId -and $_.SaleableAsMain } })
            if ($documentAddons.Count -and !$dishFormats.Count) { throw 'El producto necesita un formato vendible para aplicar sus suplementos.' }
            $notes = $option.Notes
            $count = 0
            if (!$dishFormats.Count) { $dishFormats = @(0) }
            foreach ($format in $dishFormats) {
                $variants = if ($documentAddons.Count) { $documentAddons }
                    elseif ($format -and $option.Addons.Count) { $option.Addons } else { ,'' }
                foreach ($extra in $variants) {
                    $matching = @(if ($extra -and !$documentAddons.Count) {
                        $formats | Where-Object { $_.PricedAddon -and ($_.Name -eq $extra -or $_.StyleText -eq $extra) -and $_.ProductId -ne $record.ProductId }
                    })
                    $fields = @{id=$record.ProductId;format=[int]$format.Id;addon=0;price=0;keepPrice=1;breakfast=[int]$option.Breakfast}
                    if ($documentAddons.Count) {
                        $fields.createExtra=$extra.Name
                        $fields.price=Convert-ServicePrice $extra.Price
                        $fields.customExtra=1
                        $fields.documentExtra=1
                    }
                    elseif ($extra -and $matching.Count -eq 1) { $fields.addon=$matching[0].Id }
                    elseif ($extra) { $fields.createExtra=$extra }
                    $request = New-ServiceXml 'options' $fields
                    foreach ($label in $notes) {
                        $entry = $request.DocumentElement.AppendChild($request.CreateElement('note'))
                        $entry.SetAttribute('text',$label)
                    }
                    $count += Invoke-AgoraXmlSql $ConnectionString 'ServicioAgora.sql' $request.OuterXml
                    $notes = @()
                }
            }
            if ($count) {
                $message = "$count opciones guardadas."

                [pscustomobject]@{Status='Personalización';Name=$record.Name;Detail=$message}
            }
        } catch {
            [pscustomobject]@{Status='Personalización pendiente';Name=$record.Name;Detail=$_.Exception.GetBaseException().Message}
        }
    }
}

function Show-AgoraOrderSimulation($Owner,$ConnectionString,$Destination) {
    $products=@(Read-AgoraJson $ConnectionString @'
SELECT p.Id,p.Name,p.PreparationTypeId,t.Name AS Preparation
FROM dbo.Product p LEFT JOIN dbo.PreparationType t ON t.Id=p.PreparationTypeId AND t.DeletionDate IS NULL
WHERE p.DeletionDate IS NULL AND p.Type=N'P' AND EXISTS(
 SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1)
ORDER BY p.Name,p.Id FOR JSON PATH;
'@)
    $centersForSimulation=@(Read-AgoraJson $ConnectionString 'SELECT c.Id,c.Name,p.Id AS TariffId,p.Name AS Tariff FROM dbo.SaleCenter c JOIN dbo.PriceList p ON p.Id=c.CurrentPriceListId AND p.DeletionDate IS NULL WHERE c.DeletionDate IS NULL ORDER BY c.Name,c.Id FOR JSON PATH;')
    $terminalsForSimulation=@(Read-AgoraJson $ConnectionString "SELECT Id,Name,Type FROM dbo.Pos WHERE DeletionDate IS NULL AND Type IN (N'0',N'1',N'2') ORDER BY Name,Id FOR JSON PATH;")
    if (!$products.Count -or !$centersForSimulation.Count -or !$terminalsForSimulation.Count) {
        throw 'La simulación necesita un producto vendible, un centro con tarifa activa y un punto de venta activo.'
    }
    $simRoutes=@(Read-AgoraKitchenRoutes $ConnectionString)
    $simDialog=New-CatalogDialog $Owner 'Simular pedido' "$Destination · vista previa de una unidad"
    Set-WorkspaceHeader $simDialog.Controls[0]
    $simCenter=New-ServiceField $simDialog 'Centro y tarifa' 105 @($centersForSimulation | ForEach-Object {"$($_.Name) · $($_.Tariff)"})
    $simTerminal=New-ServiceField $simDialog 'Punto de venta' 139 @($terminalsForSimulation | ForEach-Object {"$($_.Name) · $(@('TPV','Comandera móvil','Comandera tablet')[[int]$_.Type]) · ID $($_.Id)"})
    $simProduct=New-ServiceField $simDialog 'Producto' 173 @($products | ForEach-Object {"$($_.Name) · ID $($_.Id)"})
    $simFormat=New-ServiceField $simDialog 'Formato de venta' 207 @()
    $simOptions=[Windows.Forms.CheckedListBox]::new()
    $simOptions.AccessibleName='Añadidos del formato'
    $simOptions.CheckOnClick=$true
    $simOptions.SetBounds(24,251,485,274)
    $simResult=[Windows.Forms.TextBox]::new()
    $simResult.SetBounds(526,251,472,274)
    $simResult.Multiline=$true
    $simResult.ScrollBars='Vertical'
    $simResult.ReadOnly=$true
    $simulate=New-CatalogAction 'Calcular pedido' 24 554 182 -Primary
    $simDialog.Controls.AddRange(@($simOptions,$simResult,$simulate))
    $simState=@{Formats=@();Groups=@();Options=@()}
    $loadOptions={
        $simOptions.Items.Clear()
        $simState.Groups=@()
        $simState.Options=@()
        if ($simFormat.SelectedIndex -lt 0 -or $simCenter.SelectedIndex -lt 0) { return }
        $formatId=[int]$simState.Formats[$simFormat.SelectedIndex].Id
        $tariffId=[int]$centersForSimulation[$simCenter.SelectedIndex].TariffId
        $simState.Groups=@(Read-AgoraJson $ConnectionString @"
SELECT r.Id,r.Name,r.MinAddins,r.MaxAddins,r.UsePreparationType,
 JSON_QUERY((SELECT f.Id,f.Name,p.Name AS Product,p.PreparationTypeId,t.Name AS Preparation,fp.Addin AS Price
 FROM dbo.AddinRoleAddin a JOIN dbo.SaleFormat f ON f.Id=a.AddinId AND f.DeletionDate IS NULL AND f.SaleableAsAddin=1
 JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
 LEFT JOIN dbo.PreparationType t ON t.Id=p.PreparationTypeId AND t.DeletionDate IS NULL
 LEFT JOIN dbo.SaleFormatPrice fp ON fp.SaleFormatId=f.Id AND fp.PriceListId=$tariffId
 WHERE a.AddinRoleId=r.Id ORDER BY a.AddinIndex FOR JSON PATH)) AS Options
FROM dbo.AddinRole r WHERE r.SaleFormatId=$formatId ORDER BY r.AddinRoleIndex FOR JSON PATH;
"@)
        $simState.Options=@(foreach($group in $simState.Groups){foreach($item in $group.Options){[pscustomobject]@{Group=$group;Item=$item}}})
        foreach($option in $simState.Options){
            $amount=if($null -eq $option.Item.Price){'sin precio'}else{"$($option.Item.Price) €"}
            [void]$simOptions.Items.Add("$($option.Group.Name) · $($option.Item.Product) / $($option.Item.Name) · $amount")
        }
    }
    $simProduct.Add_SelectedIndexChanged({
        try {
            $simFormat.Items.Clear()
            $simState.Formats=@()
            & $loadOptions
            if($simProduct.SelectedIndex -lt 0){return}
            $productId=[int]$products[$simProduct.SelectedIndex].Id
            $simState.Formats=@(Read-AgoraJson $ConnectionString "SELECT Id,Name FROM dbo.SaleFormat WHERE ProductId=$productId AND SaleableAsMain=1 AND DeletionDate IS NULL ORDER BY Priority,Id FOR JSON PATH;")
            foreach($format in $simState.Formats){[void]$simFormat.Items.Add([string]$format.Name)}
            if($simFormat.Items.Count){$simFormat.SelectedIndex=0}
        }catch{$simResult.Text=$_.Exception.GetBaseException().Message}
    })
    $simFormat.Add_SelectedIndexChanged({try{& $loadOptions;$simResult.Clear()}catch{$simResult.Text=$_.Exception.GetBaseException().Message}})
    $simCenter.Add_SelectedIndexChanged({try{& $loadOptions;$simResult.Clear()}catch{$simResult.Text=$_.Exception.GetBaseException().Message}})
    $simTerminal.Add_SelectedIndexChanged({$simResult.Clear()})
    $simOptions.Add_ItemCheck({$simResult.Clear()})
    $simulate.Add_Click({
        try{
            if($simProduct.SelectedIndex -lt 0 -or $simFormat.SelectedIndex -lt 0){throw 'Elige un producto y un formato de venta.'}
            $product=$products[$simProduct.SelectedIndex]
            $format=$simState.Formats[$simFormat.SelectedIndex]
            $saleCenter=$centersForSimulation[$simCenter.SelectedIndex]
            $terminal=$terminalsForSimulation[$simTerminal.SelectedIndex]
            $selection=@(foreach($i in $simOptions.CheckedIndices){$simState.Options[$i]})
            foreach($group in $simState.Groups){
                $chosen=@($selection | Where-Object {$_.Group.Id -eq $group.Id}).Count
                if($chosen -lt $group.MinAddins -or $chosen -gt $group.MaxAddins){throw "«$($group.Name)» admite entre $($group.MinAddins) y $($group.MaxAddins) añadidos."}
            }
            $base=(Read-AgoraJson $ConnectionString "SELECT Main AS Price FROM dbo.SaleFormatPrice WHERE SaleFormatId=$([int]$format.Id) AND PriceListId=$([int]$saleCenter.TariffId) FOR JSON PATH;").Price
            if($null -eq $base){throw "El formato no tiene precio de venta en «$($saleCenter.Tariff)»."}
            $lines=[Collections.Generic.List[string]]::new()
            $lines.Add(("{0} · {1}: {2:N2} €" -f $product.Name,$format.Name,[decimal]$base))
            $total=[decimal]$base
            $prepItems=@($product)
            foreach($option in $selection){
                if($null -eq $option.Item.Price){throw "«$($option.Item.Product)» no tiene precio de añadido en esta tarifa."}
                $total+=[decimal]$option.Item.Price
                $lines.Add(("+ {0}: {1:N2} €" -f $option.Item.Product,[decimal]$option.Item.Price))
                if($option.Group.UsePreparationType -eq 1){$prepItems+=$option.Item}
            }
            $lines.Add(("Total según tarifa: {0:N2} €" -f $total))
            $lines.Add('')
            $lines.Add("Impresión configurada · $($terminal.Name) / $($saleCenter.Name)")
            foreach($item in $prepItems){
                $matching=@($simRoutes | Where-Object {$_.PosId -eq $terminal.Id -and $_.TypeId -eq $item.PreparationTypeId -and
                    $_.PrintOrders -and $_.Printer -and ($_.AllCenters -or $saleCenter.Id -in $_.Centers.Id)})
                $primary=@($matching | Where-Object IsPrimary | ForEach-Object Printer | Sort-Object -Unique)
                $additional=@($matching | Where-Object {!$_.IsPrimary} | ForEach-Object Printer | Sort-Object -Unique)
                $prepName=if($item.Preparation){$item.Preparation}else{'Sin tipo de preparación'}
                $queueNames=if($primary.Count){$primary -join ', '}else{'Sin impresora principal'}
                $lines.Add("$prepName · $queueNames")
                if($additional.Count){$lines.Add("Rutas adicionales configuradas · $($additional -join ', ')")}
            }
            $simResult.Text=$lines -join [Environment]::NewLine
        }catch{$simResult.Text=$_.Exception.GetBaseException().Message}
    })
    $simCenter.SelectedIndex=$simTerminal.SelectedIndex=0
    $simResult.Text='Elige el producto, el formato y los añadidos que quieras probar.'
    try{[void]$simDialog.ShowDialog($Owner)}finally{$simDialog.Dispose()}
}
