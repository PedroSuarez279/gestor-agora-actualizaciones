function New-AgoraPosRequest([string]$Name, [int]$ReferenceId, [string]$Ticket, $Routes, [int[]]$TargetIds, [switch]$SetTicket, [switch]$SetRoutes, [ValidateSet('','add','edit','remove')][string]$KitchenAction, [string]$KitchenMatch, [ValidateSet(0,1,2)][int]$TerminalType=0) {
    $Name = $Name.Trim()
    $Ticket = $Ticket.Trim()
    if (!$TargetIds.Count -and (!$Name -or $Name.Length -gt 120 -or $ReferenceId -le 0)) { throw 'Indica el nombre y el TPV de referencia.' }
    if (!$TargetIds.Count -and $TerminalType -eq 0 -and !$Ticket) { throw 'Indica la impresora de tickets del TPV.' }
    if ($Ticket.Length -gt 80) { throw 'El nombre de la impresora de tickets admite hasta 80 caracteres.' }
    $doc = New-Object Xml.XmlDocument
    $root = $doc.AppendChild($doc.CreateElement('pos'))
    $root.SetAttribute('name',$Name)
    $root.SetAttribute('reference',[string]$ReferenceId)
    $root.SetAttribute('ticket',$Ticket)
    if (!$TargetIds.Count) { $root.SetAttribute('type',[string]$TerminalType) }
    if ($KitchenAction) {
        $Routes = @($Routes | Where-Object { $null -ne $_ })
        if (!$TargetIds.Count -or ($KitchenAction -ne 'remove' -and $Routes.Count -ne 1) -or
            ($KitchenAction -ne 'add' -and [string]::IsNullOrWhiteSpace($KitchenMatch))) {
            throw 'Selecciona los puntos de venta y la impresora que quieres cambiar.'
        }
        $root.SetAttribute('kitchenAction',$KitchenAction)
        $root.SetAttribute('kitchenMatch',$KitchenMatch)
    }
    if ($TargetIds.Count) {
        if (!$KitchenAction -and ((!$SetTicket -and !$SetRoutes) -or ($SetTicket -and !$Ticket) -or ($SetRoutes -and !$Routes.Count))) {
            throw 'Selecciona qué configuración quieres aplicar y completa los datos.'
        }
        $root.SetAttribute('setTicket',[string][int][bool]$SetTicket)
        $root.SetAttribute('setRoutes',[string][int][bool]$SetRoutes)
        foreach ($id in @($TargetIds | Sort-Object -Unique)) {
            if ($id -le 0) { throw 'Revisa los puntos de venta seleccionados.' }
            $target = $root.AppendChild($doc.CreateElement('target'))
            $target.SetAttribute('id',[string]$id)
        }
        if (!$SetRoutes -and !$KitchenAction) { $Routes = @() }
    }
    $seen = @{}
    foreach ($route in $Routes) {
        if (!$route.Name -or !$route.Printer -or $route.Name.Length -gt 120 -or $route.Printer.Length -gt 120 -or
            $seen.ContainsKey($route.Name) -or !$route.Primary.Count -or (!$route.AllCenters -and !$route.Centers.Count)) {
            throw 'Revisa el nombre único, la impresora, los tipos principales y los centros de cada impresora de cocina.'
        }
        $seen[$route.Name] = $true
        $node = $root.AppendChild($doc.CreateElement('printer'))
        foreach ($attribute in @{
            name=$route.Name; system=$route.Printer; template=[int]$route.TemplateId; all=[int][bool]$route.AllCenters
        }.GetEnumerator()) { $node.SetAttribute($attribute.Key,[string]$attribute.Value) }
        foreach ($option in Get-AgoraKitchenPrintOptions) {
            $node.SetAttribute($option.Field,[string][int]($option.Field -in $route.Options))
        }
        foreach ($kind in 'Primary','Additional','Centers') {
            foreach ($id in @($route[$kind] | Where-Object { $_ } | Sort-Object -Unique)) {
                $child = $node.AppendChild($doc.CreateElement($kind.ToLowerInvariant()))
                $child.SetAttribute('id',[string][int]$id)
            }
        }
    }
    $doc
}

function Write-AgoraPos($ConnectionString, [xml]$Request) {
    $ErrorActionPreference = 'Stop'
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 30
            $command.CommandText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CrearPuntoVentaAgora.sql'))
            $command.Parameters.Add('pos','NText',$Request.OuterXml.Length).Value = $Request.OuterXml
            $id = [int]$command.ExecuteScalar()
            if ($id -le 0 -and !$Request.DocumentElement.HasAttribute('kitchenAction')) { throw 'Ágora no confirmó el alta del punto de venta.' }
            $id
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Repair-AgoraPosEditor($ConnectionString, [int]$PosId) {
    $ErrorActionPreference = 'Stop'
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 20
            $command.CommandText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'RepararPuntoVentaAgora.sql'))
            $command.Parameters.Add('pos','Int').Value = $PosId
            [int]$command.ExecuteScalar()
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Show-AgoraPos($Owner, $ConnectionString, [string]$Destination) {
    $posPage = New-CatalogDialog $Owner 'Puntos de venta' 'Configura la impresora del ticket y el destino de las comandas'
    Set-WorkspaceHeader $posPage.Controls[0]
    $posName = New-Object Windows.Forms.TextBox
    $posName.MaxLength = 120
    $terminalKinds=@('TPV','Comandera','Tablet')
    $posType = [Windows.Forms.ComboBox]::new()
    $posType.DropDownStyle = 'DropDownList'
    $posType.Items.AddRange($terminalKinds)
    $posType.SelectedIndex=0
    $referenceBox = New-Object Windows.Forms.ComboBox
    $referenceBox.DropDownStyle = 'DropDownList'
    $ticketBox = New-Object Windows.Forms.ComboBox
    $ticketBox.DropDownStyle = 'DropDown'
    $ticketBox.MaxLength = 80
    $fieldLabels = @('Nombre del punto de venta','Tipo de terminal','TPV de referencia','Impresora de tickets')
    $fieldsForPos = @($posName,$posType,$referenceBox,$ticketBox)
    for ($i=0; $i -lt $fieldsForPos.Count; $i++) {
        $label = New-Object Windows.Forms.Label
        $label.Text = $fieldLabels[$i]
        $label.SetBounds(24, (107+35*$i), 195, 28)
        $input = $fieldsForPos[$i]
        $input.AccessibleName = $label.Text
        $input.SetBounds(222, (103+35*$i), 400, 28)
        $posPage.Controls.AddRange(@($label,$input))
    }
    $routeLabel = New-Object Windows.Forms.Label
    $routeLabel.Text = 'Impresoras de cocina'
    $routeLabel.SetBounds(24,231,650,25)
    $routeGrid = New-CatalogGrid
    $routeGrid.SetBounds(24,290,974,230)
    foreach ($column in 'Nombre','Impresora física','Preparación','Adicionales','Centros','Plantilla') {
        [void]$routeGrid.Columns.Add($column,$column)
    }
    $routeGrid.ReadOnly = $true
    $addKitchen = New-CatalogAction 'Añadir impresora' 642 248 145 -Primary
    $editKitchen = New-CatalogAction 'Editar' 797 248 93
    $removeKitchen = New-CatalogAction 'Quitar' 900 248 98
    $posPage.Controls.AddRange(@($addKitchen,$editKitchen,$removeKitchen))
    $routeHint = New-Object Windows.Forms.Label
    $routeHint.Text = 'Usa el nombre de la cola de impresión tal como aparece en el equipo del TPV.'
    $routeHint.SetBounds(24,537,974,28)
    Set-CatalogStatusStyle $routeHint
    $routeHint.Anchor = 'Bottom, Left, Right'
    $posStatus = New-Object Windows.Forms.Label
    $posStatus.SetBounds(24,583,746,38)
    Set-CatalogStatusStyle $posStatus
    $posStatus.Anchor = 'Bottom, Left, Right'
    $publishPos = New-CatalogAction 'Crear TPV en Ágora' 790 571 208 -Primary
    $publishPos.Anchor = 'Bottom, Right'
    $posPage.Controls.AddRange(@($routeLabel,$routeGrid,$routeHint,$posStatus,$publishPos))

    $references = @(Read-AgoraJson $ConnectionString 'SELECT p.Id,p.Name,p.TicketPrinterName,g.Name AS GroupName FROM dbo.Pos p JOIN dbo.PosGroup g ON g.Id=p.GroupId AND g.DeletionDate IS NULL WHERE p.Type=N''0'' AND p.DeletionDate IS NULL ORDER BY p.Name,p.Id FOR JSON PATH;')
    foreach ($terminal in $references) { [void]$referenceBox.Items.Add("$($terminal.Name) · $($terminal.GroupName) · Id $($terminal.Id)") }
    $printers = try { @([Drawing.Printing.PrinterSettings]::InstalledPrinters) } catch { @() }
    foreach ($printerName in @($printers + @($references.TicketPrinterName) | Where-Object { $_ } | Sort-Object -Unique)) {
        [void]$ticketBox.Items.Add([string]$printerName)
    }
    $types = @(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PreparationType WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    $printerSaleCenters = @(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.SaleCenter WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    $templates = @([pscustomobject]@{Id=0;Name='Por defecto'}) + @(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.KitchenPrintTemplate WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    $kitchenPrinters = @($printers + @(Read-AgoraJson $ConnectionString 'SELECT DISTINCT SystemPrinter AS Name FROM dbo.KitchenPrinter ORDER BY Name FOR JSON PATH;').Name | Where-Object { $_ } | Sort-Object -Unique)
    $setKitchenRow = {
        param($row, $route)
        $row.Tag = $route
        $row.Cells[0].Value = $route.Name
        $row.Cells[1].Value = $route.Printer
        $row.Cells[2].Value = @($types | Where-Object Id -in $route.Primary | ForEach-Object Name) -join ', '
        $row.Cells[3].Value = @($types | Where-Object Id -in $route.Additional | ForEach-Object Name) -join ', '
        $row.Cells[4].Value = if ($route.AllCenters) { 'Todos' } else { @($printerSaleCenters | Where-Object Id -in $route.Centers | ForEach-Object Name) -join ', ' }
        $row.Cells[5].Value = ($templates | Where-Object Id -eq $route.TemplateId | Select-Object -First 1).Name
    }
    $addKitchen.Add_Click({
        $newRoute = Edit-AgoraKitchenPrinter $Owner $null $types $printerSaleCenters $templates $kitchenPrinters
        if ($newRoute) { & $setKitchenRow $routeGrid.Rows[$routeGrid.Rows.Add()] $newRoute }
    })
    $editKitchen.Add_Click({
        $row = $routeGrid.CurrentRow
        if (!$row) { return }
        $editedRoute = Edit-AgoraKitchenPrinter $Owner $row.Tag $types $printerSaleCenters $templates $kitchenPrinters
        if ($editedRoute) { & $setKitchenRow $row $editedRoute }
    })
    $removeKitchen.Add_Click({ if ($routeGrid.CurrentRow) { $routeGrid.Rows.Remove($routeGrid.CurrentRow) } })
    $referenceBox.Add_SelectedIndexChanged({
        if ($posType.SelectedIndex -eq 0 -and !$ticketBox.Text -and $referenceBox.SelectedIndex -ge 0) {
            $ticketBox.Text = [string]$references[$referenceBox.SelectedIndex].TicketPrinterName
        }
    })
    $repairPos = New-CatalogAction 'Reparar ficha del TPV elegido…' 642 139 235
    $repairPos.Enabled = $references.Count -gt 0
    $repairPos.Add_Click({
        if ($referenceBox.SelectedIndex -lt 0) {
            $posStatus.Text = 'Selecciona el TPV que quieres reparar en el desplegable.'
            return
        }
        $terminal = $references[$referenceBox.SelectedIndex]
        $prompt = "¿Restaurar los parámetros de puerto que falten en «$($terminal.Name)» (ID $($terminal.Id))?"
        if ([Windows.Forms.MessageBox]::Show($Owner,$prompt,'Reparar ficha de TPV','YesNo','Question','Button2') -ne 'Yes') { return }
        try {
            $posPage.UseWaitCursor = $true
            $audit = Start-AgoraHistory $Destination 'Reparar ficha de TPV' $terminal.Name @{ Id=$terminal.Id }
            $fixed = Repair-AgoraPosEditor $ConnectionString $terminal.Id
            Complete-AgoraHistory $audit @{ ComponentesRestaurados=$fixed }
            $posStatus.Text = if ($fixed) {
                "Ficha de «$($terminal.Name)» reparada. Recarga Ágora y vuelve a editarla."
            } else { 'Este TPV ya tiene configuración de puertos. Si el editor sigue fallando, hace falta el detalle del error de Ágora.' }
        } catch { $posStatus.Text = $_.Exception.GetBaseException().Message }
        finally { $posPage.UseWaitCursor = $false }
    })
    $posPage.Controls.Add($repairPos)
    if ($references.Count -eq 1) { $referenceBox.SelectedIndex = 0 }
    $publishPos.Enabled = $references.Count -gt 0
    if (!$references.Count) { $posStatus.Text = 'Crea un TPV de referencia en Ágora para cargar su configuración de venta.' }
    $publishPos.Add_Click({
        if (!$routeGrid.EndEdit() -or $referenceBox.SelectedIndex -lt 0) {
            $posStatus.Text = 'Selecciona un punto de venta de referencia.'
            return
        }
        $reference = $references[$referenceBox.SelectedIndex]
        try {
            $routes = @($routeGrid.Rows | ForEach-Object Tag)
            $type=$posType.SelectedIndex
            $kind=$terminalKinds[$type]
            $request = New-AgoraPosRequest $posName.Text $reference.Id $ticketBox.Text $routes -TerminalType $type
            $terminalName = $request.DocumentElement.GetAttribute('name')
            $ticketPrinter = $request.DocumentElement.GetAttribute('ticket')
            $routeSummary = @($routes | ForEach-Object { "$($_.Name) → $($_.Printer)" }) -join "`r`n"
            if (!$routeSummary) { $routeSummary = 'Sin rutas de comandas.' }
            $printerDescription=if ($ticketPrinter) { $ticketPrinter } else { 'Sin impresora de tickets asignada' }
            $confirmText = "¿Crear «$terminalName» en $Destination?`r`nTipo: $kind`r`nImpresora de tickets: $printerDescription`r`n`r`n$routeSummary"
            if ([Windows.Forms.MessageBox]::Show($Owner,$confirmText,'Crear punto de venta','YesNo','Question','Button2') -ne 'Yes') { return }
            $posPage.UseWaitCursor = $true
            $audit = Start-AgoraHistory $Destination 'Crear punto de venta' $terminalName @{
                Tipo=$kind; Referencia=$reference.Name; ImpresoraTicket=$ticketPrinter; Rutas=$routes
            }
            $posId = Write-AgoraPos $ConnectionString $request
            Complete-AgoraHistory $audit @{Id=$posId}
            $posStatus.Text = "«$terminalName» dado de alta como $kind en Ágora (ID $posId)."
            $posName.Clear()
        } catch {
            $posStatus.Text = $_.Exception.GetBaseException().Message
        } finally { $posPage.UseWaitCursor = $false }
    })
    $bulkPos = New-CatalogAction 'Editar varios TPV…' 642 103 235
    $bulkPos.Enabled = $references.Count -gt 0
    $bulkPos.Add_Click({
        try {
            $available = @(Read-AgoraJson $ConnectionString 'SELECT p.Id,p.Name,p.TicketPrinterName,p.BasicInvoicePrinterName,g.Name AS GroupName FROM dbo.Pos p JOIN dbo.PosGroup g ON g.Id=p.GroupId WHERE p.Type=N''0'' AND p.DeletionDate IS NULL ORDER BY p.Name,p.Id FOR JSON PATH;')
            $routes = @($routeGrid.Rows | ForEach-Object Tag)
            $edit = Select-AgoraPosBatch $Owner $available $ticketBox.Text ([bool]$routes.Count)
            if (!$edit) { return }
            $request = New-AgoraPosRequest '' 0 $edit.Ticket $routes $edit.Ids -SetTicket:$edit.SetTicket -SetRoutes:$edit.SetRoutes
            $terminals = @($available | Where-Object Id -in $edit.Ids)
            $names = @($terminals | ForEach-Object { "$($_.Name) (ID $($_.Id))" }) -join ', '
            $changes = @(if ($edit.SetTicket) { "Impresora de tickets y facturas simplificadas: $($edit.Ticket)" }
                if ($edit.SetRoutes) { "Sustituir todas las rutas de comandas por las $($routes.Count) impresoras de cocina de la tabla." }) -join "`r`n"
            if ([Windows.Forms.MessageBox]::Show($Owner,"¿Aplicar los cambios en $Destination?`r`n`r`n$names`r`n`r`n$changes",
                'Editar puntos de venta','YesNo','Warning','Button2') -ne 'Yes') { return }
            $posPage.UseWaitCursor = $true
            $audit = Start-AgoraHistory $Destination 'Editar puntos de venta' $names @{
                TPVs=$terminals; ImpresoraTicket=$edit.Ticket; ReemplazarComandas=$edit.SetRoutes
                Rutas=if ($edit.SetRoutes) { $routes }
            }
            $count = Write-AgoraPos $ConnectionString $request
            Complete-AgoraHistory $audit @{TPVsActualizados=$count}
            $posStatus.Text = "$count puntos de venta actualizados en Ágora."
        } catch { $posStatus.Text = $_.Exception.GetBaseException().Message }
        finally { $posPage.UseWaitCursor = $false }
    })
    $bulkKitchen = New-CatalogAction 'Impresoras de cocina en bloque…' 24 248 258
    $routeLabel.Text = 'Impresoras de cocina para el nuevo TPV'
    $routeLabel.SetBounds(301,255,330,25)
    $posType.Add_SelectedIndexChanged({
        $type=$posType.SelectedIndex
        $kind=$terminalKinds[$type]
        $publishPos.Text="Crear $kind en Ágora"
        $routeLabel.Text="Impresoras de cocina · $kind"
        $routeHint.Text=if ($type -eq 0) { 'Usa el nombre de la cola de impresión tal como aparece en el equipo del TPV.' }
            else { 'La impresora de tickets es opcional. Puedes añadir rutas de cocina antes de crear el terminal.' }
        if ($referenceBox.SelectedIndex -ge 0) {
            $referencePrinter=[string]$references[$referenceBox.SelectedIndex].TicketPrinterName
            if ($type -ne 0 -and $ticketBox.Text -eq $referencePrinter) { $ticketBox.Text='' }
            if ($type -eq 0 -and !$ticketBox.Text) { $ticketBox.Text=$referencePrinter }
        }
    })
    $bulkKitchen.Add_Click({
        try {
            $posStatus.Text = Invoke-AgoraKitchenBatch $Owner $ConnectionString $Destination $types $printerSaleCenters $templates $kitchenPrinters
        } catch { $posStatus.Text = $_.Exception.GetBaseException().Message }
    })
    $kitchenMap = New-CatalogAction 'Mapa de impresión…' 642 175 235
    $kitchenMap.Height = 32
    $kitchenMap.Add_Click({
        try { Show-AgoraKitchenMap $Owner $ConnectionString $Destination }
        catch { $posStatus.Text=$_.Exception.GetBaseException().Message }
    })
    $posPage.Controls.AddRange(@($bulkPos,$bulkKitchen,$kitchenMap))
    Show-WorkspacePage $posPage 'Puntos de venta'
}

function Get-AgoraKitchenPrintOptions {
    @(
        @{Field='orders'; Label='Comandas'}
        @{Field='cancellations'; Label='Anulaciones'}
        @{Field='reason'; Label='Motivo de anulación'}
        @{Field='movements'; Label='Movimientos'}
        @{Field='requests'; Label='Solicitudes de preparación'}
        @{Field='salesorder'; Label='Datos del pedido'}
        @{Field='courses'; Label='Órdenes de preparación solicitados'}
    )
}

function Edit-AgoraKitchenPrinter($Owner, $Route, $Types, $printerSaleCenters, $Templates, $Printers) {
    $editor = New-Object Windows.Forms.Form
    $editor.Text = 'Impresora de cocina'
    $editor.Font = $Owner.Font
    $editor.BackColor = $canvas
    $editor.StartPosition = 'CenterParent'
    $editor.FormBorderStyle = 'FixedDialog'
    $editor.MaximizeBox = $editor.MinimizeBox = $false
    $editor.ClientSize = [Drawing.Size]::new(675,490)
    $nameBox = New-Object Windows.Forms.TextBox
    $nameBox.MaxLength = 120
    $nameBox.Text = [string]$Route.Name
    $physicalBox = New-Object Windows.Forms.ComboBox
    $physicalBox.MaxLength = 120
    foreach ($printer in $Printers) { [void]$physicalBox.Items.Add([string]$printer) }
    $physicalBox.Text = [string]$Route.Printer
    $templateBox = New-Object Windows.Forms.ComboBox
    $templateBox.DropDownStyle = 'DropDownList'
    foreach ($template in $Templates) { [void]$templateBox.Items.Add([string]$template.Name) }
    $templateBox.SelectedIndex = [Math]::Max(0,[Array]::IndexOf([int[]]$Templates.Id,[int]$Route.TemplateId))
    $inputs = @($nameBox,$physicalBox,$templateBox)
    $captions = @('Nombre','Impresora física','Plantilla de cocina')
    for ($i=0;$i -lt $inputs.Count;$i++) {
        $label = New-Object Windows.Forms.Label
        $label.Text = $captions[$i]
        $label.SetBounds(20,(20+36*$i),172,24)
        $inputs[$i].AccessibleName = $label.Text
        $inputs[$i].SetBounds(192,(17+36*$i),462,28)
        $editor.Controls.AddRange(@($label,$inputs[$i]))
    }
    $tabs = New-Object Windows.Forms.TabControl
    $tabs.SetBounds(20,134,634,274)
    $listBoxes = @{}
    $lists = @(
        @{Key='Primary'; Label='Preparación'; Rows=$Types; Values=$Route.Primary}
        @{Key='Additional'; Label='Tipos adicionales'; Rows=$Types; Values=$Route.Additional}
        @{Key='Centers'; Label='Centros de venta'; Rows=$printerSaleCenters; Values=$Route.Centers}
        @{Key='Options'; Label='Opciones de impresión'; Rows=@(Get-AgoraKitchenPrintOptions); Values=$Route.Options}
    )
    foreach ($list in $lists) {
        $tab = New-Object Windows.Forms.TabPage($list.Label)
        $picker = New-Object Windows.Forms.CheckedListBox
        $picker.AccessibleName = $list.Label
        $picker.CheckOnClick = $true
        $picker.Dock = 'Fill'
        foreach ($item in $list.Rows) {
            if ($list.Key -eq 'Options') {
                $checked = if ($Route) { $item.Field -in $list.Values } else { $item.Field -in 'orders','cancellations' }
                [void]$picker.Items.Add($item.Label,$checked)
            } else { [void]$picker.Items.Add([string]$item.Name,($item.Id -in $list.Values)) }
        }
        $tab.Controls.Add($picker)
        if ($list.Key -eq 'Centers') {
            $all = New-Object Windows.Forms.CheckBox
            $all.Text = 'Todos los centros de venta'
            $all.Dock = 'Top'
            $all.Height = 34
            $all.Checked = !$Route -or $Route.AllCenters
            $picker.Enabled = !$all.Checked
            $all.Add_CheckedChanged({ $listBoxes.Centers.Enabled = !$all.Checked })
            $tab.Controls.Add($all)
        }
        $listBoxes[$list.Key] = $picker
        [void]$tabs.TabPages.Add($tab)
    }
    $notice = New-Object Windows.Forms.Label
    $notice.SetBounds(20,413,630,22)
    $save = New-CatalogAction 'Aceptar' 536 440 118 -Primary
    $cancel = New-CatalogAction 'Cancelar' 408 440 118
    $cancel.DialogResult = 'Cancel'
    $save.Add_Click({
        if (!$nameBox.Text.Trim() -or !$physicalBox.Text.Trim() -or !$listBoxes.Primary.CheckedIndices.Count -or
            (!$all.Checked -and !$listBoxes.Centers.CheckedIndices.Count)) {
            $notice.Text = 'Indica el nombre, la impresora, los tipos principales y los centros.'
            return
        }
        $editor.DialogResult = 'OK'
    })
    $editor.AcceptButton = $save
    $editor.CancelButton = $cancel
    $editor.Controls.AddRange(@($tabs,$notice,$save,$cancel))
    try {
        if ($editor.ShowDialog($Owner) -eq 'OK') {
            $options = @(Get-AgoraKitchenPrintOptions)
            @{
                Name=$nameBox.Text.Trim(); Printer=$physicalBox.Text.Trim(); TemplateId=$Templates[$templateBox.SelectedIndex].Id
                Primary=@(foreach ($i in $listBoxes.Primary.CheckedIndices) { $Types[$i].Id })
                Additional=@(foreach ($i in $listBoxes.Additional.CheckedIndices) { $Types[$i].Id })
                Centers=@(if (!$all.Checked) { foreach ($i in $listBoxes.Centers.CheckedIndices) { $printerSaleCenters[$i].Id } })
                AllCenters=$all.Checked
                Options=@(foreach ($i in $listBoxes.Options.CheckedIndices) { $options[$i].Field })
            }
        }
    } finally { $editor.Dispose() }
}

function Select-AgoraPosBatch($Owner, $Terminals, [string]$Printer, [bool]$HasRoutes) {
    if (!$Terminals.Count) { throw 'Ágora no tiene puntos de venta activos.' }
    $dialog = New-Object Windows.Forms.Form
    $dialog.Text = 'Editar varios puntos de venta'
    $dialog.Font = $Owner.Font
    $dialog.BackColor = $canvas
    $dialog.StartPosition = 'CenterParent'
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.MaximizeBox = $dialog.MinimizeBox = $false
    $dialog.ClientSize = [Drawing.Size]::new(560,420)
    $targets = New-Object Windows.Forms.CheckedListBox
    $targets.AccessibleName = 'Puntos de venta'
    $targets.CheckOnClick = $true
    $targets.SetBounds(20,20,520,162)
    foreach ($terminal in $Terminals) {
        [void]$targets.Items.Add("$($terminal.Name) · $($terminal.GroupName) · Id $($terminal.Id)")
    }
    $selectAll = New-CatalogAction 'Seleccionar todos' 20 185 151
    $selectAll.Add_Click({ for ($i=0; $i -lt $targets.Items.Count; $i++) { $targets.SetItemChecked($i,$true) } })
    $setTicket = New-Object Windows.Forms.CheckBox
    $setTicket.Text = 'Cambiar la impresora de tickets y facturas simplificadas'
    $setTicket.SetBounds(20,231,520,25)
    $ticket = New-Object Windows.Forms.TextBox
    $ticket.AccessibleName = 'Nueva impresora de tickets'
    $ticket.SetBounds(40,259,500,26)
    $ticket.Text = $Printer
    $ticket.MaxLength = 80
    $ticket.Enabled = $false
    $setTicket.Add_CheckedChanged({$ticket.Enabled=$setTicket.Checked})
    $setRoutes = New-Object Windows.Forms.CheckBox
    $setRoutes.Text = 'Sustituir las rutas de comandas por las de la pantalla anterior'
    $setRoutes.SetBounds(20,296,520,25)
    $setRoutes.Enabled = $HasRoutes
    $feedback = New-Object Windows.Forms.Label
    $feedback.SetBounds(20,328,520,28)
    if (!$HasRoutes) { $feedback.Text = 'Añade una impresora de cocina para poder sustituir las rutas.' }
    $accept = New-CatalogAction 'Revisar cambios' 380 367 160 -Primary
    $cancel = New-CatalogAction 'Cancelar' 250 367 120
    $cancel.DialogResult = 'Cancel'
    $dialog.CancelButton = $cancel
    $accept.Add_Click({
        if (!$targets.CheckedIndices.Count -or (!$setTicket.Checked -and !$setRoutes.Checked) -or
            ($setTicket.Checked -and !$ticket.Text.Trim())) {
            $feedback.Text = 'Marca los TPV y completa al menos un cambio.'
            return
        }
        $dialog.DialogResult = 'OK'
    })
    $dialog.Controls.AddRange(@($targets,$selectAll,$setTicket,$ticket,$setRoutes,$feedback,$accept,$cancel))
    try {
        if ($dialog.ShowDialog($Owner) -eq 'OK') {
            @{
                Ids=@(foreach ($i in $targets.CheckedIndices) { $Terminals[$i].Id })
                SetTicket=$setTicket.Checked; SetRoutes=$setRoutes.Checked
                Ticket=if ($setTicket.Checked) { $ticket.Text.Trim() } else { '' }
            }
        }
    } finally { $dialog.Dispose() }
}

function Invoke-AgoraKitchenBatch($Owner, $ConnectionString, [string]$Destination, $Types, $printerSaleCenters, $Templates, $Printers, [int]$PresetId=0) {
    $terminals = @(Read-AgoraJson $ConnectionString @'
SELECT p.Id,p.Name,p.Type,g.Name AS GroupName
FROM dbo.Pos p LEFT JOIN dbo.PosGroup g ON g.Id=p.GroupId
WHERE p.DeletionDate IS NULL AND p.Type IN (N'0',N'1',N'2')
ORDER BY p.Type,p.Name,p.Id FOR JSON PATH;
'@)
    if (!$terminals.Count) { throw 'Ágora no tiene TPV ni comanderas activos.' }
    $dialog = [Windows.Forms.Form]::new()
    try {
        $dialog.Text = 'Impresoras de cocina en bloque'
        $dialog.Font = $Owner.Font
        $dialog.StartPosition = 'CenterParent'
        $dialog.FormBorderStyle = 'FixedDialog'
        $dialog.MaximizeBox = $dialog.MinimizeBox = $false
        $dialog.ClientSize = [Drawing.Size]::new(665,410)
        $filter = [Windows.Forms.ComboBox]::new()
        $filter.DropDownStyle = 'DropDownList'
        $filter.AccessibleName = 'Tipo de punto de venta'
        $filter.SetBounds(20,20,300,28)
        $filter.Items.AddRange(@('TPV y comanderas','Solo TPV','Solo comanderas'))
        $targetList = [Windows.Forms.CheckedListBox]::new()
        $targetList.AccessibleName = 'Puntos de venta de destino'
        $targetList.CheckOnClick = $true
        $targetList.SetBounds(20,60,625,240)
        $state = @{Visible=@(); Ids=@(); Action=''}
        $filter.Add_SelectedIndexChanged({
            $targetList.Items.Clear()
            $state.Visible = @($terminals | Where-Object {
                $filter.SelectedIndex -eq 0 -or ($filter.SelectedIndex -eq 1 -and $_.Type -eq 0) -or
                ($filter.SelectedIndex -eq 2 -and $_.Type -in 1,2)
            })
            foreach ($terminal in $state.Visible) {
                $label = @('TPV','Comandera móvil','Comandera tablet')[[int]$terminal.Type]
                [void]$targetList.Items.Add("$($terminal.Name) · $label · $($terminal.GroupName) · ID $($terminal.Id)")
            }
        })
        $filter.SelectedIndex=0
        for($i=0;$i -lt $state.Visible.Count;$i++){if($state.Visible[$i].Id -eq $PresetId){$targetList.SetItemChecked($i,$true)}}
        $selectAll = New-CatalogAction 'Marcar todos los visibles' 340 15 220
        $selectAll.Add_Click({ for ($i=0;$i -lt $targetList.Items.Count;$i++) { $targetList.SetItemChecked($i,$true) } })
        $feedback = [Windows.Forms.Label]::new()
        $feedback.SetBounds(20,314,625,28)
        $feedback.Text = 'Marca los destinos y elige qué quieres hacer.'
        $dialog.Controls.AddRange(@($filter,$targetList,$selectAll,$feedback))
        foreach ($action in @(
            @{Label='Añadir impresora';Value='add';X=20},
            @{Label='Editar impresora';Value='edit';X=177},
            @{Label='Quitar impresora';Value='remove';X=334}
        )) {
            $button=New-CatalogAction $action.Label $action.X 354 148
            $button.Tag=$action.Value
            $button.Add_Click({
                param($sender,$eventArgs)
                if (!$targetList.CheckedIndices.Count) { $feedback.Text='Marca al menos un punto de venta.'; return }
                $state.Ids=@(foreach ($i in $targetList.CheckedIndices) { [int]$state.Visible[$i].Id })
                $state.Action=$sender.Tag
                $dialog.DialogResult='OK'
            })
            $dialog.Controls.Add($button)
        }
        $cancel=New-CatalogAction 'Cancelar' 525 354 120
        $cancel.DialogResult='Cancel'
        $dialog.CancelButton=$cancel
        $dialog.Controls.Add($cancel)
        if ($dialog.ShowDialog($Owner) -ne 'OK') { return }
    } finally { $dialog.Dispose() }

    $route=$null
    $match=''
    if ($state.Action -ne 'add') {
        $ids=$state.Ids -join ','
        $existing = @(Read-AgoraJson $ConnectionString @"
SELECT k.*, p.Name AS TerminalName,
    JSON_QUERY((SELECT PreparationTypeId AS Id FROM dbo.KitchenPrinterPreparationType WHERE KitchenPrinterId=k.Id ORDER BY PreparationTypeId FOR JSON PATH)) AS PrimaryTypes,
    JSON_QUERY((SELECT PreparationTypeId AS Id FROM dbo.AdditionalKitchenPrinterPreparationType WHERE KitchenPrinterId=k.Id ORDER BY PreparationTypeId FOR JSON PATH)) AS AdditionalTypes,
    JSON_QUERY((SELECT SaleCenterId AS Id FROM dbo.KitchenPrinterSaleCenter WHERE KitchenPrinterId=k.Id ORDER BY SaleCenterId FOR JSON PATH)) AS Centers
FROM dbo.KitchenPrinter k JOIN dbo.Pos p ON p.Id=k.PosId AND p.DeletionDate IS NULL
WHERE k.PosId IN ($ids)
ORDER BY k.Name,p.Name,k.Id FOR JSON PATH;
"@)
        if (!$existing.Count) { return 'Los destinos marcados no tienen impresoras de cocina.' }
        $picker=[Windows.Forms.Form]::new()
        try {
            $picker.Text='Elegir impresora de cocina'
            $picker.Font=$Owner.Font
            $picker.StartPosition='CenterParent'
            $picker.FormBorderStyle='FixedDialog'
            $picker.ClientSize=[Drawing.Size]::new(690,356)
            $picker.MaximizeBox=$picker.MinimizeBox=$false
            $list=[Windows.Forms.ListBox]::new()
            $list.AccessibleName='Impresora de cocina existente'
            $list.SetBounds(20,50,650,229)
            foreach ($item in $existing) { [void]$list.Items.Add("$($item.Name) · $($item.SystemPrinter) · $($item.TerminalName) (ID $($item.PosId))") }
            $hint=[Windows.Forms.Label]::new()
            $hint.Text='El cambio se aplicará a la impresora del mismo nombre en los destinos marcados.'
            $hint.SetBounds(20,17,650,30)
            $ok=New-CatalogAction 'Continuar' 385 300 140 -Primary
            $ok.DialogResult='OK'
            $ok.Enabled=$false
            $list.Add_SelectedIndexChanged({$ok.Enabled=$list.SelectedIndex -ge 0})
            $cancel=New-CatalogAction 'Cancelar' 550 300 120
            $cancel.DialogResult='Cancel'
            $picker.CancelButton=$cancel
            $picker.Controls.AddRange(@($list,$hint,$ok,$cancel))
            if ($picker.ShowDialog($Owner) -ne 'OK') { return }
            $sample=$existing[$list.SelectedIndex]
        } finally { $picker.Dispose() }
        $match=$sample.Name
        if ($state.Action -eq 'edit') {
            $fields=@{
                orders='PrintOrders'; cancellations='PrintCancellations'; reason='PrintCancellationReason'
                movements='PrintMovements'; requests='PrintRequests'; salesorder='PrintSalesOrderInfo'; courses='PrintRequestedCourses'
            }
            $route=@{
                Name=$sample.Name; Printer=$sample.SystemPrinter; TemplateId=[int]$sample.KitchenPrintTemplateId
                AllCenters=[bool]$sample.ValidForAllSaleCenters
                Primary=@($sample.PrimaryTypes.Id | Where-Object {$_})
                Additional=@($sample.AdditionalTypes.Id | Where-Object {$_})
                Centers=@($sample.Centers.Id | Where-Object {$_})
                Options=@(foreach ($field in $fields.Keys) { if ($sample.($fields[$field])) { $field } })
            }
        }
    }
    if ($state.Action -ne 'remove') {
        $route=Edit-AgoraKitchenPrinter $Owner $route $Types $printerSaleCenters $Templates $Printers
        if (!$route) { return }
    }
    $request=New-AgoraPosRequest '' 0 '' @($route | Where-Object {$_}) $state.Ids -KitchenAction $state.Action -KitchenMatch $match
    $title=@{add='Añadir impresora';edit='Editar impresora';remove='Quitar impresora'}[$state.Action]
    $name=if ($match) { $match } else { $route.Name }
    $names=@($terminals | Where-Object Id -in $state.Ids | ForEach-Object {"$($_.Name) (ID $($_.Id))"}) -join ', '
    $details=if ($state.Action -eq 'edit') { 'Se aplicará la configuración elegida a las impresoras con ese nombre.' }
        elseif ($state.Action -eq 'remove') { 'Se quitará la impresora con ese nombre de los destinos donde exista.' }
        else { 'Se añadirá a cada destino marcado.' }
    $message=@("$title «$name» en $Destination.",$names,$details) -join [Environment]::NewLine
    if ([Windows.Forms.MessageBox]::Show($Owner,$message,$title,'YesNo','Question','Button2') -ne 'Yes') { return }
    $audit=Start-AgoraHistory $Destination $title $name @{PuntosDeVenta=$state.Ids; Configuracion=$route}
    $count=Write-AgoraPos $ConnectionString $request
    Complete-AgoraHistory $audit @{PuntosActualizados=$count}
    "$count de $($state.Ids.Count) puntos de venta actualizados."
}

function Read-AgoraKitchenRoutes($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
SELECT pos.Id AS PosId,pos.Name AS Terminal,pos.Type AS TerminalType,t.Id AS TypeId,t.Name AS Preparation,
       k.Name AS Route,k.SystemPrinter AS Printer,k.ValidForAllSaleCenters AS AllCenters,
       k.PrintOrders,
       CAST(CASE WHEN EXISTS(SELECT 1 FROM dbo.KitchenPrinterPreparationType x
            WHERE x.KitchenPrinterId=k.Id AND x.PreparationTypeId=t.Id) THEN 1 ELSE 0 END AS bit) AS IsPrimary,
       JSON_QUERY((SELECT c.Id,c.Name FROM dbo.KitchenPrinterSaleCenter x
           JOIN dbo.SaleCenter c ON c.Id=x.SaleCenterId AND c.DeletionDate IS NULL
           WHERE x.KitchenPrinterId=k.Id ORDER BY c.Name FOR JSON PATH)) AS Centers
FROM dbo.KitchenPrinter k
JOIN dbo.Pos pos ON pos.Id=k.PosId AND pos.DeletionDate IS NULL AND pos.Type IN (N'0',N'1',N'2')
JOIN dbo.PreparationType t ON t.DeletionDate IS NULL AND (
    EXISTS(SELECT 1 FROM dbo.KitchenPrinterPreparationType x WHERE x.KitchenPrinterId=k.Id AND x.PreparationTypeId=t.Id)
    OR EXISTS(SELECT 1 FROM dbo.AdditionalKitchenPrinterPreparationType x WHERE x.KitchenPrinterId=k.Id AND x.PreparationTypeId=t.Id))
ORDER BY pos.Name,t.Name,k.Name FOR JSON PATH;
'@
}

function Get-AgoraLocalPrinterIssue([string]$Printer) {
    if ($Printer -notin [Drawing.Printing.PrinterSettings]::InstalledPrinters) {
        return "La cola «$Printer» no está instalada en este equipo."
    }
    try { $driverQueues = @(Get-CimInstance Win32_Printer -ErrorAction Stop) }
    catch { return }
    $queue = $driverQueues | Where-Object Name -eq $Printer | Select-Object -First 1
    if ($queue.WorkOffline -or $queue.PrinterStatus -eq 7) {
        return "Windows indica que «$Printer» está sin conexión."
    }
}

function Send-AgoraKitchenTest($Owner,[string]$Printer,[string]$Terminal,[string]$Preparation) {
    $printerIssue = Get-AgoraLocalPrinterIssue $Printer
    if ($printerIssue) { throw $printerIssue }
    if ([Windows.Forms.MessageBox]::Show($Owner,"¿Enviar una comanda de prueba a «$Printer»?",
        'Imprimir comanda de prueba','YesNo','Question','Button2') -ne 'Yes') { return }
    $document=[Drawing.Printing.PrintDocument]::new()
    $font=[Drawing.Font]::new('Segoe UI',10)
    try {
        $document.DocumentName='Comanda de prueba de Ágora'
        $document.PrinterSettings.PrinterName=$Printer
        $document.PrintController=[Drawing.Printing.StandardPrintController]::new()
        $testText=@('COMANDA DE PRUEBA','',"$Terminal · $Preparation",'Sin pedido asociado',(Get-Date -Format 'dd/MM/yyyy HH:mm')) -join [Environment]::NewLine
        $document.Add_PrintPage({
            param($sender,$eventArgs)
            $eventArgs.Graphics.DrawString($testText,$font,[Drawing.Brushes]::Black,[Drawing.RectangleF]::new(8,8,175,500))
            $eventArgs.HasMorePages=$false
        })
        $document.Print()
        'Comanda de prueba enviada a la cola de Windows.'
    } finally { $font.Dispose(); $document.Dispose() }
}

function Show-AgoraKitchenMap($Owner,$ConnectionString,$Destination,[string]$PreparationFilter='',[string]$TerminalFilter='') {
    $routes=@(Read-AgoraKitchenRoutes $ConnectionString)
    $terminals=@(Read-AgoraJson $ConnectionString "SELECT Id,Name,Type FROM dbo.Pos WHERE DeletionDate IS NULL AND Type IN (N'0',N'1',N'2') ORDER BY Name,Id FOR JSON PATH;")
    $preparations=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PreparationType WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    $dialog=New-CatalogDialog $Owner 'Mapa de impresión' $Destination
    Set-WorkspaceHeader $dialog.Controls[0]
    $terminalChoices=@('Todos los puntos de venta')+@($terminals | ForEach-Object {"$($_.Name) · ID $($_.Id)"})
    $terminalBox=New-ServiceField $dialog 'Punto de venta' 104 $terminalChoices
    $prepBox=New-ServiceField $dialog 'Tipo de preparación' 137 (@('Todos los tipos')+@($preparations.Name))
    $terminalType=New-ServiceField $dialog 'Clase de terminal' 170 @('Todos','TPV','Comanderas')
    $grid=New-CatalogGrid
    $grid.SetBounds(24,207,680,347)
    $grid.ReadOnly=$true
    foreach($column in 'Punto de venta','Preparación','Ruta','Impresora física','Centros','Comandas'){[void]$grid.Columns.Add($column,$column)}
    $test=New-CatalogAction 'Probar cola de Windows…' 24 569 222 -Primary
    $test.Anchor='Bottom, Left'
    $message=[Windows.Forms.Label]::new()
    $message.SetBounds(469,568,529,48)
    $message.Anchor='Bottom, Left, Right'
    Set-CatalogStatusStyle $message
    $configure = New-CatalogAction 'Editar rutas en lote…' 258 569 198
    $configure.Anchor='Bottom, Left'
    $routeCard=[Windows.Forms.Panel]::new()
    $routeCard.SetBounds(722,207,276,347)
    $routeCard.Anchor='Top, Bottom, Right'
    $routeCard.BackColor=$white
    Set-CatalogRoundedControl $routeCard 10
    $routeTitle=[Windows.Forms.Label]::new()
    $routeTitle.Text='Ruta seleccionada'
    $routeTitle.Font=[Drawing.Font]::new('Segoe UI Semibold',13)
    $routeTitle.SetBounds(16,18,244,32)
    $routeDetails=[Windows.Forms.TextBox]::new()
    $routeDetails.SetBounds(16,61,244,264)
    $routeDetails.Anchor='Top,Bottom,Left,Right'
    $routeDetails.Multiline=$true
    $routeDetails.ReadOnly=$true
    $routeDetails.ScrollBars='Vertical'
    $routeDetails.BorderStyle='None'
    $routeDetails.BackColor=$white
    $routeDetails.AccessibleName=$routeTitle.Text
    $routeCard.Controls.AddRange(@($routeTitle,$routeDetails))
    $localPrinterIssues = @{}
    $dialog.Controls.AddRange(@($grid,$routeCard,$test,$configure,$message))
    $showRoute={
        $row=$grid.CurrentRow
        $printer = [string]$row.Tag.Printer
        if ($printer -and !$localPrinterIssues.ContainsKey($printer)) {
            $localPrinterIssues[$printer] = Get-AgoraLocalPrinterIssue $printer
        }
        $printerIssue = if ($printer) { $localPrinterIssues[$printer] }
        $test.Enabled = [bool]$printer
        $message.Text = if ($printerIssue) { $printerIssue }
            else { 'Esta prueba utiliza la cola del equipo. La comanda real se envía desde la PDA.' }
        $routeDetails.Text=if (!$row) {'No hay rutas que coincidan con la selección.'}
            else {
                @("Punto de venta`n$($row.Cells[0].Value)","Preparación`n$($row.Cells[1].Value)",
                    "Ruta`n$($row.Cells[2].Value)","Cola de impresión`n$($row.Cells[3].Value)",
                    "Centros`n$($row.Cells[4].Value)") -join "`r`n`r`n"
            }
    }
    $render={
        $grid.Rows.Clear()
        $matchingTerminals=@(if($terminalBox.SelectedIndex -gt 0){$terminals[$terminalBox.SelectedIndex-1]}else{$terminals})
        if ($terminalType.SelectedIndex -eq 1) { $matchingTerminals=@($matchingTerminals | Where-Object Type -eq '0') }
        if ($terminalType.SelectedIndex -eq 2) { $matchingTerminals=@($matchingTerminals | Where-Object Type -in '1','2') }
        $matchingTypes=@(if($prepBox.SelectedIndex -gt 0){$preparations[$prepBox.SelectedIndex-1]}else{$preparations})
        foreach($terminal in $matchingTerminals){
            $label=@('TPV','Comandera móvil','Comandera tablet')[[int]$terminal.Type]
            foreach($preparation in $matchingTypes){
                $matches=@($routes | Where-Object {$_.PosId -eq $terminal.Id -and $_.TypeId -eq $preparation.Id})
                if(!$matches.Count){
                    [void]$grid.Rows.Add(@("$($terminal.Name) · $label",$preparation.Name,'Sin ruta','','',''))
                    continue
                }
                foreach($route in $matches){
                    $scope=if($route.AllCenters){'Todos'}else{$route.Centers.Name -join ', '}
                    $mode=if($route.IsPrimary){'Principal'}else{'Adicional'}
                    $active=if($route.PrintOrders){$mode}else{"$mode · desactivada"}
                    $grid.Rows[$grid.Rows.Add(@("$($terminal.Name) · $label",$preparation.Name,$route.Route,$route.Printer,$scope,$active))].Tag=$route
                }
            }
        }
        & $showRoute
    }
    $terminalBox.Add_SelectedIndexChanged({ & $render })
    $prepBox.Add_SelectedIndexChanged({ & $render })
    $terminalType.Add_SelectedIndexChanged({ & $render })
    $grid.Add_CurrentCellChanged($showRoute)
    $test.Add_Click({
        $route=$grid.CurrentRow.Tag
        if(!$route.Printer){return}
        try{$result=Send-AgoraKitchenTest $dialog $route.Printer $route.Terminal $route.Preparation;if($result){$message.Text=$result}}
        catch{$message.Text=$_.Exception.GetBaseException().Message}
    })
    $configure.Add_Click({
        try {
            $availableCenters=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.SaleCenter WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
            $availableTemplates=@([pscustomobject]@{Id=0;Name='Por defecto'})+@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.KitchenPrintTemplate WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
            $installed=try{@([Drawing.Printing.PrinterSettings]::InstalledPrinters)}catch{@()}
            $availablePrinters=@(@($installed)+@($routes.Printer) | Where-Object {$_} | Sort-Object -Unique)
            $preset=if($terminalBox.SelectedIndex -gt 0){$terminals[$terminalBox.SelectedIndex-1].Id}else{$grid.CurrentRow.Tag.PosId}
            $configured=Invoke-AgoraKitchenBatch $dialog $ConnectionString $Destination $preparations $availableCenters $availableTemplates $availablePrinters ([int]$preset)
            if($configured){$routes=@(Read-AgoraKitchenRoutes $ConnectionString); & $render; $message.Text=$configured}
        } catch {$message.Text=$_.Exception.GetBaseException().Message}
    })
    $terminalIndexes=@(for($i=0;$i -lt $terminals.Count;$i++){if($terminals[$i].Name -eq $TerminalFilter){$i+1}})
    $terminalType.SelectedIndex=0
    $terminalBox.SelectedIndex=if($terminalIndexes.Count -eq 1){$terminalIndexes[0]}else{0}
    $prepBox.SelectedIndex=[Math]::Max(0,$prepBox.Items.IndexOf($PreparationFilter))
    try{[void]$dialog.ShowDialog($Owner)}finally{$dialog.Dispose()}
}
