Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName WindowsBase
. (Join-Path $PSScriptRoot 'Catalogo.ps1')
. (Join-Path $PSScriptRoot 'ImportacionAgora.ps1')
. (Join-Path $PSScriptRoot 'EspacioCatalogo.ps1')
. (Join-Path $PSScriptRoot 'UsuariosAgora.ps1')
. (Join-Path $PSScriptRoot 'PuntosVentaAgora.ps1')
. (Join-Path $PSScriptRoot 'MantenimientoAgora.ps1')
. (Join-Path $PSScriptRoot 'ServicioAgora.ps1')
. (Join-Path $PSScriptRoot 'OperativaAgora.ps1')
. (Join-Path $PSScriptRoot 'FlujosCatalogo.ps1')
. (Join-Path $PSScriptRoot 'CartaAgora.ps1')
. (Join-Path $PSScriptRoot 'ClienteCarta.ps1')
. (Join-Path $PSScriptRoot 'FotosInternetAgora.ps1')
. (Join-Path $PSScriptRoot 'MenusAgora.ps1')
. (Join-Path $PSScriptRoot 'ImportarMenuAgora.ps1')
. (Join-Path $PSScriptRoot 'AsistenteAgora.ps1')

$navy = [Drawing.ColorTranslator]::FromHtml('#22332C')
$accent = [Drawing.ColorTranslator]::FromHtml('#245B45')
$canvas = [Drawing.ColorTranslator]::FromHtml('#F6F2E9')
$line = [Drawing.ColorTranslator]::FromHtml('#E1DACE')
$muted = [Drawing.ColorTranslator]::FromHtml('#59665C')
$white = [Drawing.Color]::White
$railBackground = [Drawing.ColorTranslator]::FromHtml('#172A24')
$railSelection = [Drawing.ColorTranslator]::FromHtml('#30463D')
$railHighlight = [Drawing.ColorTranslator]::FromHtml('#F5C68B')
$navGroups = @(
    @{Name='CARTA'; Sections=@('Asistente','Catálogo','Servicio')}
    @{Name='INSTALACIÓN'; Sections=@('Conexión','Centros y planos','Puntos de venta','Usuarios')}
    @{Name='REVISIÓN'; Sections=@('Mantenimiento')}
)

function Set-CatalogRoundedControl($Control, [int]$Radius = 7) {
    if ($Control.Region) { return }
    $resize = {
        param($sender, $eventArgs)
        if ($sender.Width -lt 2 -or $sender.Height -lt 2) { return }
        $diameter = [Math]::Min(2 * $Radius, [Math]::Min($sender.Width, $sender.Height))
        $right = $sender.Width - $diameter
        $bottom = $sender.Height - $diameter
        $path = [Drawing.Drawing2D.GraphicsPath]::new()
        try {
            $path.AddArc(0, 0, $diameter, $diameter, 180, 90)
            $path.AddArc($right, 0, $diameter, $diameter, 270, 90)
            $path.AddArc($right, $bottom, $diameter, $diameter, 0, 90)
            $path.AddArc(0, $bottom, $diameter, $diameter, 90, 90)
            $path.CloseFigure()
            $old = $sender.Region
            $sender.Region = [Drawing.Region]::new($path)
            if ($old) { $old.Dispose() }
        } finally { $path.Dispose() }
    }.GetNewClosure()
    & $resize $Control $null
    $Control.Add_SizeChanged($resize)
}

function Add-WindowHeader($Window, $Title, $Subtitle) {
    $header = New-Object Windows.Forms.Panel
    $header.Dock = 'Top'
    $header.Height = 88
    $header.BackColor = $white
    $header.ForeColor = $navy
    $heading = New-Object Windows.Forms.Label
    $heading.Font = New-Object Drawing.Font('Segoe UI Semibold', 22)
    $heading.Name = 'WorkspaceHeading'
    $heading.Text = $Title
    $heading.AutoSize = $true
    $heading.Location = [Drawing.Point]::new(24, 12)
    $heading.ForeColor = $navy
    $heading.UseMnemonic = $false
    $detail = New-Object Windows.Forms.Label
    $detail.Name = 'WorkspaceSubtitle'
    $detail.Text = $Subtitle
    $detail.ForeColor = $muted
    $detail.SetBounds(26, 54, ($Window.ClientSize.Width - 52), 23)
    $detail.Anchor = 'Top, Left, Right'
    $detail.AutoEllipsis = $true
    $header.Controls.AddRange(@($heading, $detail))
    $rule = New-Object Windows.Forms.Panel
    $rule.Name = 'WorkspaceDivider'
    $rule.Dock = 'Bottom'
    $rule.Height = 2
    $rule.BackColor = $line
    $header.Controls.Add($rule)
    $Window.Controls.Add($header)
}

function Add-CatalogNavigation($Window, $Header, [string]$Section, [string]$Database) {
    $railWidth = 194
    $clientSize = $Window.ClientSize
    $minSize = $Window.MinimumSize
    $controls = @($Window.Controls)
    $Window.SuspendLayout()
    $content = New-Object Windows.Forms.Panel
    $content.SetBounds($railWidth, 0, $clientSize.Width, $clientSize.Height)
    $content.Anchor = 'Top, Bottom, Left, Right'
    $content.SuspendLayout()
    foreach ($control in $controls) {
        $bounds = $control.Bounds
        $content.Controls.Add($control)
        if ($control.Dock -eq 'None') { $control.Bounds = $bounds }
    }
    $Window.ClientSize = [Drawing.Size]::new(($clientSize.Width + $railWidth), $clientSize.Height)
    if ($minSize.Width) { $Window.MinimumSize = [Drawing.Size]::new(($minSize.Width + $railWidth), $minSize.Height) }
    $Window.Controls.Add($content)
    $content.SetBounds($railWidth, 0, $clientSize.Width, $clientSize.Height)

    $sidebar = New-Object Windows.Forms.Panel
    $sidebar.SetBounds(0, 0, $railWidth, $clientSize.Height)
    $sidebar.Anchor = 'Top, Bottom, Left'
    $sidebar.BackColor = $railBackground
    $brandMark = [Windows.Forms.Label]::new()
    $brandMark.Text = 'Á'
    $brandMark.Font = [Drawing.Font]::new('Segoe UI Semibold',15)
    $brandMark.BackColor = $railHighlight
    $brandMark.ForeColor = $railBackground
    $brandMark.TextAlign = 'MiddleCenter'
    $brandMark.SetBounds(14,15,37,37)
    $brand = [Windows.Forms.Label]::new()
    $brand.Text = "Gestor de catálogo"
    $brand.Font = [Drawing.Font]::new('Segoe UI Semibold',9)
    $brand.SetBounds(60,15,128,36)
    $brand.TextAlign = 'MiddleLeft'
    $brand.ForeColor = $white
    $divider = [Windows.Forms.Panel]::new()
    $divider.SetBounds(14,61,166,1)
    $divider.BackColor = $railSelection
    $sidebar.Controls.AddRange(@($brandMark,$brand,$divider))
    Set-CatalogRoundedControl $brandMark 10
    $icons = @{
        'Catálogo'=0xE8FD; 'Centros y planos'=0xE80F; 'Puntos de venta'=0xE770
        'Usuarios'=0xE716; 'Servicio'=0xE71D; 'Mantenimiento'=0xE90F; 'Conexión'=0xE839; 'Asistente'=0xE9D9
    }
    $iconFont = [Drawing.Font]::new('Segoe MDL2 Assets',11)
    $links = @{}
    $top = 66
    foreach ($group in $navGroups) {
        $caption = [Windows.Forms.Label]::new()
        $caption.Text = $group.Name
        $caption.ForeColor = $railHighlight
        $caption.TextAlign = 'MiddleLeft'
        $caption.SetBounds(17,$top,163,19)
        $sidebar.Controls.Add($caption)
        $top += 19
        foreach ($name in $group.Sections) {
            $item = New-Object Windows.Forms.Button
            $item.Text = $name
            $item.TextAlign = 'MiddleLeft'
            $item.Padding = [Windows.Forms.Padding]::new(31, 0, 1, 0)
            $item.AccessibleName = $name
            $item.UseVisualStyleBackColor = $false
            $item.Cursor = [Windows.Forms.Cursors]::Hand
            $item.AutoEllipsis = $true
            $item.SetBounds(12, $top, 170, 31)
            $item.FlatStyle = 'Flat'
            $item.FlatAppearance.BorderSize = 0
            $item.FlatAppearance.MouseOverBackColor = $railSelection
            $item.BackColor = if ($name -eq $Section) { $railSelection } else { $railBackground }
            $item.Tag = @{ Icon=[string][char]$icons[$name]; Font=$iconFont; Selected=($name -eq $Section) }
            $item.Add_Paint({
                param($sender,$eventArgs)
                $color = if ($sender.Enabled) { $railHighlight } else { [Drawing.Color]::FromArgb(128,156,148) }
                [Windows.Forms.TextRenderer]::DrawText($eventArgs.Graphics,$sender.Tag.Icon,$sender.Tag.Font,
                    [Drawing.Rectangle]::new(6,0,24,$sender.Height),$color,'HorizontalCenter,VerticalCenter,NoPadding')
                if ($sender.Tag.Selected) {
                    $brush = [Drawing.SolidBrush]::new($railHighlight)
                    try { $eventArgs.Graphics.FillRectangle($brush,0,7,3,$sender.Height-14) } finally { $brush.Dispose() }
                }
            })
            $item.ForeColor = [Drawing.Color]::FromArgb(239, 248, 249)
            $sidebar.Controls.Add($item)
            Set-CatalogRoundedControl $item
            $links[$name] = $item
            $top += 32
        }
    }
    $destination = New-Object Windows.Forms.Label
    $destination.Text = if ($Database) { "Ágora · $Database" } else { 'Ágora' }
    $destination.SetBounds(12, ($clientSize.Height - 52), 170, 40)
    $destination.BackColor = $railSelection
    $destination.Padding = [Windows.Forms.Padding]::new(10,0,8,0)
    $destination.TextAlign = 'MiddleLeft'
    $destination.Anchor = 'Bottom, Left'
    $destination.ForeColor = [Drawing.Color]::FromArgb(203, 226, 227)
    $destination.AutoEllipsis = $true
    $sidebar.Controls.Add($destination)
    Set-CatalogRoundedControl $destination
    $sidebar.Tag = $iconFont
    $sidebar.Add_Disposed({ param($sender,$eventArgs) $sender.Tag.Dispose() })
    $Window.Controls.Add($sidebar)

    Set-WorkspaceHeader $Header
    $content.ResumeLayout($true)
    $Window.ResumeLayout($true)
    $links.Destination = $destination
    $links.Content = $content
    $links
}

function Close-WorkspaceMenus($Container) {
    foreach ($control in $Container.Controls) {
        $menu=$control.ContextMenuStrip
        if ($menu -and $menu.Visible) { $menu.Close() }
        if ($control.HasChildren -and $control -isnot [Windows.Forms.DataGridView]) { Close-WorkspaceMenus $control }
    }
}

function Set-WorkspaceSection([string]$Name) {
    if (!$workspace.Pages.ContainsKey($Name)) { return }
    if ($workspace.Active -ne $Name -and $workspace.Pages.ContainsKey($workspace.Active)) {
        Close-WorkspaceMenus $workspace.Pages[$workspace.Active]
    }
    if ($workspace.Active -ne $Name -and $workspace.Active -eq 'Centros y planos' -and $workspace.SaveOffers) {
        & $workspace.SaveOffers
    }
    $workspace.Active = $Name
    foreach ($sectionName in $workspace.Pages.Keys) {
        $workspace.Pages[$sectionName].Visible = $sectionName -eq $Name
    }
    $activePage = $workspace.Pages[$Name]
    $activePage.BringToFront()
    $workspace.Viewport.AutoScrollMinSize = $workspace.PageSizes[$Name]
    Resize-WorkspacePage
    foreach ($sectionName in $navGroups.Sections) {
        $sectionButton = $workspace.Navigation[$sectionName]
        $sectionButton.Tag.Selected = $Name -eq $sectionName
        $sectionButton.BackColor = if ($sectionButton.Tag.Selected) { $railSelection } else { $railBackground }
        $sectionButton.Invalidate()
    }
    $form.AcceptButton = if ($Name -eq 'Conexión') { $import } else { $null }
}

function Resize-WorkspacePage {
    if (!$workspace.Active -or !$workspace.Pages.ContainsKey($workspace.Active)) { return }
    $activePage = $workspace.Pages[$workspace.Active]
    $pageSize = $workspace.PageSizes[$workspace.Active]
    $available = $workspace.Viewport.ClientSize
    $activePage.Size = [Drawing.Size]::new([Math]::Max($available.Width, $pageSize.Width),
        [Math]::Max($available.Height, $pageSize.Height))
}

function Show-WorkspacePage($Page, [string]$Name) {
    Set-CatalogSurfaceStyle $Page
    $pageSize = $Page.ClientSize
    $Page.TopLevel = $false
    $Page.FormBorderStyle = 'None'
    $Page.MinimumSize = [Drawing.Size]::Empty
    $Page.Size = $pageSize
    $Page.Location = [Drawing.Point]::Empty
    $workspace.Viewport.Controls.Add($Page)
    $workspace.Pages[$Name] = $Page
    $workspace.PageSizes[$Name] = $pageSize
    $frame = [Windows.Threading.DispatcherFrame]::new()
    $workspace.Frames[$Name] = $frame
    # The frame keeps the existing PowerShell event scope alive as the host switches sections.
    try {
        Set-WorkspaceSection $Name
        if ($frame.Continue) { [Windows.Threading.Dispatcher]::PushFrame($frame) }
    } finally {
        $workspace.Frames.Remove($Name)
        $workspace.Pages.Remove($Name)
        $workspace.PageSizes.Remove($Name)
        $Page.Dispose()
        if (!$form.IsDisposed -and $workspace.Active -eq $Name) {
            $fallback = if ($workspace.Pages.ContainsKey('Catálogo')) { 'Catálogo' } else { 'Conexión' }
            Set-WorkspaceSection $fallback
        }
    }
}

function Set-WorkspaceHeader($Header) {
    $Header.BackColor = $white
    $Header.ForeColor = $navy
    $heading=$Header.Controls['WorkspaceHeading']
    $subtitle=$Header.Controls['WorkspaceSubtitle']
    $divider=$Header.Controls['WorkspaceDivider']
    if ($heading) { $heading.BackColor=$white; $heading.ForeColor=$navy }
    if ($subtitle) { $subtitle.ForeColor=$muted }
    if ($divider) { $divider.BackColor=$line }
}

function Set-ButtonStyle($Control, [switch]$Primary) {
    $Control.FlatStyle = 'Flat'
    $Control.FlatAppearance.BorderSize = [int](!$Primary)
    $Control.FlatAppearance.BorderColor = $line
    $Control.FlatAppearance.MouseOverBackColor = if ($Primary) { [Drawing.ColorTranslator]::FromHtml('#0D503C') } else { $canvas }
    $Control.FlatAppearance.MouseDownBackColor = if ($Primary) { $railBackground } else { [Drawing.ColorTranslator]::FromHtml('#DDF3E4') }
    $Control.Cursor = [Windows.Forms.Cursors]::Hand
    $Control.UseVisualStyleBackColor = $false
    $Control.AutoEllipsis = $true
    $Control.BackColor = if ($Primary) { $accent } else { $white }
    $Control.ForeColor = if ($Primary) { $white } else { $navy }
    Set-CatalogRoundedControl $Control
}

function Set-CatalogStatusStyle($Label) {
    $Label.BackColor=[Drawing.ColorTranslator]::FromHtml('#F0E7D7')
    $Label.ForeColor=$navy
    $Label.TextAlign='MiddleLeft'
    $Label.Padding=[Windows.Forms.Padding]::new(10,0,8,0)
}

function Set-CatalogSurfaceStyle($Surface) {
    foreach ($control in $Surface.Controls) {
        if ($control -is [Windows.Forms.ComboBox]) {
            $control.FlatStyle='Flat'
            $control.BackColor=$white
            $control.ForeColor=$navy
        } elseif ($control -is [Windows.Forms.TextBoxBase] -and !$control.ReadOnly) {
            $control.BorderStyle='FixedSingle'
            $control.BackColor=$white
            $control.ForeColor=$navy
        } elseif ($control -is [Windows.Forms.CheckedListBox]) {
            $control.BackColor=$white
            $control.ForeColor=$navy
            $control.BorderStyle='FixedSingle'
        }
        if ($control.ContextMenuStrip) {
            $control.ContextMenuStrip.BackColor=$white
            $control.ContextMenuStrip.ForeColor=$navy
            $control.ContextMenuStrip.ShowImageMargin=$false
            $control.ContextMenuStrip.Padding=[Windows.Forms.Padding]::new(4)
            foreach ($menuItem in $control.ContextMenuStrip.Items) {
                if ($menuItem -is [Windows.Forms.ToolStripMenuItem]) {
                    $menuItem.Padding=[Windows.Forms.Padding]::new(6,4,8,4)
                }
            }
        }
        if ($control.HasChildren -and $control -isnot [Windows.Forms.DataGridView]) { Set-CatalogSurfaceStyle $control }
    }
}

function Set-CatalogTabStyle($Tabs) {
    $Tabs.Padding = [Drawing.Point]::new(15,7)
    if ($Tabs.DrawMode -ne 'OwnerDrawFixed') {
        $Tabs.DrawMode='OwnerDrawFixed'
        $Tabs.Add_DrawItem({
            param($sender,$eventArgs)
            if ($eventArgs.Index -lt 0 -or $eventArgs.Index -ge $sender.TabCount) { return }
            $selected=$eventArgs.Index -eq $sender.SelectedIndex
            $background=if ($selected) { $accent } else { $canvas }
            $foreground=if ($selected) { $white } else { $navy }
            $bounds=$sender.GetTabRect($eventArgs.Index)
            $brush=[Drawing.SolidBrush]::new($background)
            try { $eventArgs.Graphics.FillRectangle($brush,$bounds) } finally { $brush.Dispose() }
            if ($selected) {
                $marker=[Drawing.SolidBrush]::new($railHighlight)
                try { $eventArgs.Graphics.FillRectangle($marker,$bounds.Left+2,$bounds.Bottom-3,$bounds.Width-4,3) } finally { $marker.Dispose() }
            }
            [Windows.Forms.TextRenderer]::DrawText($eventArgs.Graphics,$sender.TabPages[$eventArgs.Index].Text,$sender.Font,
                $bounds,$foreground,'HorizontalCenter,VerticalCenter,EndEllipsis,NoPrefix')
            if (($eventArgs.State -band [Windows.Forms.DrawItemState]::Focus) -ne 0) { $eventArgs.DrawFocusRectangle() }
        })
    }
    foreach ($page in $Tabs.TabPages) {
        $page.UseVisualStyleBackColor = $false
        $page.BackColor = $white
        $page.ForeColor = $navy
    }
}

function New-CatalogGrid {
    $table = New-Object Windows.Forms.DataGridView
    $table.SetBounds(24, 162, 974, 375)
    $table.Anchor = 'Top, Bottom, Left, Right'
    $table.BackgroundColor = $white
    $table.BorderStyle = 'None'
    $table.CellBorderStyle = 'SingleHorizontal'
    $table.ColumnHeadersBorderStyle = 'None'
    $table.GridColor = $line
    $table.RowHeadersVisible = $false
    $table.AllowUserToAddRows = $false
    $table.AllowUserToDeleteRows = $false
    $table.AllowUserToResizeRows = $false
    $table.MultiSelect = $false
    $table.AutoSizeColumnsMode = 'Fill'
    $table.SelectionMode = 'FullRowSelect'
    $table.RowTemplate.Height = 36
    $table.ColumnHeadersHeight = 39
    $table.EnableHeadersVisualStyles = $false
    $table.ColumnHeadersDefaultCellStyle.BackColor = $canvas
    $table.ColumnHeadersDefaultCellStyle.ForeColor = $navy
    $columnFont=[Drawing.Font]::new('Segoe UI Semibold',9.5)
    $table.ColumnHeadersDefaultCellStyle.Font=$columnFont
    $table.Add_Disposed({param($sender,$eventArgs) $columnFont.Dispose()}.GetNewClosure())
    $table.ColumnHeadersHeightSizeMode='DisableResizing'
    $table.ColumnHeadersDefaultCellStyle.SelectionBackColor = $table.ColumnHeadersDefaultCellStyle.BackColor
    $table.ColumnHeadersDefaultCellStyle.SelectionForeColor = $navy
    $table.ColumnHeadersDefaultCellStyle.Padding = [Windows.Forms.Padding]::new(8, 0, 8, 0)
    $table.DefaultCellStyle.Padding = [Windows.Forms.Padding]::new(8, 0, 8, 0)
    $table.DefaultCellStyle.ForeColor = $navy
    $table.DefaultCellStyle.SelectionBackColor = [Drawing.ColorTranslator]::FromHtml('#DDF3E4')
    $table.DefaultCellStyle.SelectionForeColor = $navy
    $table.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.ColorTranslator]::FromHtml('#FAF8F2')
    $table
}

function Get-CatalogGroup($ProductRow) {
    $category = ([string]$ProductRow.Cells[1].Value).Trim()
    $parent = ([string]$ProductRow.Cells[3].Value).Trim()
    if (!$category) { $category = 'Sin categoría' }
    @{
        Key = "$($parent.Length):$parent$category"
        Category = $category
        Parent = $parent
        Label = if ($parent) { "$parent › $category" } else { $category }
    }
}

function ConvertTo-AgoraButtonColor([Drawing.Color]$Color) {
    '0xFF{0:X2}{1:X2}{2:X2}' -f $Color.R, $Color.G, $Color.B
}

$preparationOrders = @('BEBIDAS', 'PRIMEROS', 'SEGUNDOS', 'TERCEROS', 'POSTRES')

function Get-CatalogPreparation($ProductRow) {
    $group = Get-CatalogGroup $ProductRow
    $name = ([string]$ProductRow.Cells[0].Value).Trim().ToUpperInvariant()
    $labels = @($group.Category, [string]$ProductRow.Cells[2].Value, $group.Parent)
    $context = ($labels -join ' ') + ' ' + $name
    $order = 'SEGUNDOS'
    $type = 'COCINA'
    if ((Test-BeverageCategory $labels) -or (Test-BeverageCategory @($name))) {
        $order = $type = 'BEBIDAS'
    } elseif ($context -match '\b(postres?|tartas?|flan|helados?|brownie|tiramis[uú])\b') {
        $order = $type = 'POSTRES'
    } else {
        if ($context -match '\bterceros?\b') { $order = 'TERCEROS' }
        elseif ($context -match '\b(primeros?|entrantes?|tapas|ensaladas?|gazpacho|salmorejo)\b|para empezar') { $order = 'PRIMEROS' }
        if ($context -match '\b(brasas?|parrilla|robata|brasead[oa]s?)\b') { $type = 'BRASA' }
        elseif ($context -match '\b(fritanga|frituras?|frit[oa]s?|croquetas?|rebozad[oa]s?)\b') { $type = 'FRITURA' }
        elseif ($context -match '\b(ensaladas?|carpaccio|tartar|tataki|chacinas?|embutidos?)\b') { $type = 'COCINA FRÍA' }
    }
    if ($ProductRow.Cells.Count -gt 6) {
        $editedType = ([string]$ProductRow.Cells[5].Value).Trim()
        $editedOrder = ([string]$ProductRow.Cells[6].Value).Trim()
        if ($editedType) { $type = $editedType.ToUpperInvariant() }
        if ($editedOrder) { $order = $editedOrder.ToUpperInvariant() }
    }
    if ($order -notin $preparationOrders) { throw "El orden de «$name» debe ser BEBIDAS, PRIMEROS, SEGUNDOS, TERCEROS o POSTRES." }
    if ($type.Length -gt 100) { throw "El tipo de preparación de «$name» supera los 100 caracteres." }
    @{ Type = $type; Order = $order }
}

function Resolve-CatalogAllergens([string]$Note, $AllergenIndex) {
    if (!(Test-CatalogAllergenNote $Note) -or !$AllergenIndex -or
        $Note -match '\b(?:trazas?|puede|posible|sin|no|consultar|excepto)\b') { return }
    $declared = $Note.Trim().Trim('(', ')') -replace '^(?:al[eé]rgenos?|contiene)\s*:\s*', ''
    $declared = $declared -replace '^contiene\s+', ''
    $ids = New-Object 'System.Collections.Generic.List[int]'
    foreach ($name in ($declared -split '\s*[,;·+/]\s*')) {
        $name = $name.Trim().TrimEnd('.')
        if (!$name) { return }
        $key = Get-CatalogNameKey $name
        if (!$AllergenIndex.ContainsKey($key)) {
            $alias = @{ huevo='huevos'; leche='lacteos'; lacteo='lacteos'; lecheyderivados='lacteos'; crustaceo='crustaceos';
                cacahuete='cacahuetes'; molusco='moluscos'; sulfito='sulfitos'; altramuz='altramuces' }[$key]
            if ($alias) { $key = $alias }
        }
        if ($AllergenIndex.ContainsKey($key) -and $AllergenIndex[$key].Count -eq 1) {
            $ids.Add([int]$AllergenIndex[$key][0].Id)
            continue
        }
        # Preserve names like "leche y derivados" if Ágora uses that exact label.
        $parts = @($name -split '\s+y\s+')
        if ($parts.Count -lt 2) { return }
        foreach ($part in $parts) {
            $key = Get-CatalogNameKey $part
            if (!$AllergenIndex.ContainsKey($key) -or $AllergenIndex[$key].Count -ne 1) { return }
            $ids.Add([int]$AllergenIndex[$key][0].Id)
        }
    }
    $ids | Sort-Object -Unique
}

function New-AgoraDirectImportValues($ProductRow, $Prices, $Colors, [int[]]$AllergenIds) {
    $rows = @(New-AgoraWorkbookRows @($ProductRow) $Prices $Colors '' 10D)
    $base = $rows[1]
    $group = Get-CatalogGroup $ProductRow
    $formats = @(for ($index = 1; $index -lt $rows.Count; $index++) {
        $row = $rows[$index]
        $isBase = $index -eq 1
        @{
            position = $index - 1
            name = if ($isBase) { $base[2] } else { $row[3] }
            label = if ($isBase) { $base[2].Substring(0, [Math]::Min(100, $base[2].Length)) } else { $row[12] }
            price = $row[15]
            sellable = $row[8] -eq 'Sí'
            isBase = $isBase
            ratio = if ($row[12] -in @('Media', 'Media ración') -and !$isBase) { 0.5D } else { 1D }
        }
    })
    foreach ($text in @($base[2], $base[0], $base[1], $group.Parent) + @($formats | ForEach-Object { $_.name })) {
        if (([string]$text).Length -gt 120) { throw 'El nombre del producto, grupo o formato supera los 120 caracteres admitidos por Ágora.' }
    }
    $xml = New-Object System.Xml.XmlDocument
    $root = $xml.AppendChild($xml.CreateElement('formats'))
    $preparation = Get-CatalogPreparation $ProductRow
    $root.SetAttribute('prepType', $preparation.Type)
    $root.SetAttribute('prepOrder', $preparation.Order)
    if ($ProductRow.Tag.GroupedDrink) { $root.SetAttribute('appendDrinkFormats','1') }
    foreach ($format in $formats) {
        $element = $root.AppendChild($xml.CreateElement('format'))
        foreach ($attribute in $format.Keys) {
            $value = $format[$attribute]
            if ($value -is [bool]) { $value = [int]$value }
            if ($null -ne $value) { $element.SetAttribute($attribute, [Convert]::ToString($value, [Globalization.CultureInfo]::InvariantCulture)) }
        }
    }
    foreach ($allergenId in $AllergenIds) {
        $allergen = $root.AppendChild($xml.CreateElement('allergen'))
        $allergen.SetAttribute('id', [string]$allergenId)
    }
    if ($xml.OuterXml.Length -gt 4000) { throw 'Hay demasiados formatos de venta para la importación de prueba.' }
    $color = if ($Colors.ContainsKey($group.Key)) { ConvertTo-AgoraButtonColor $Colors[$group.Key] } else { '' }
    [string[]]@($base[2], $base[0], $base[1], $group.Parent, $color, $xml.OuterXml)
}

function Invoke-AgoraDirectImport($Connection, [string[]]$Values, [string]$Sql) {
    $ErrorActionPreference = 'Stop'
    $command = $Connection.CreateCommand()
    try {
        $command.CommandTimeout = 30
        $command.CommandText = $Sql
        $sizes = @(120, 120, 120, 120, 10, 4000)
        for ($index = 0; $index -lt $sizes.Count; $index++) {
            $parameter = $command.Parameters.Add("p$index", [System.Data.Odbc.OdbcType]::NVarChar, $sizes[$index])
            $parameter.Value = $Values[$index]
        }
        $id = $command.ExecuteScalar()
        if (!$id) { throw 'SQL Server no devolvió el identificador del producto. Comprueba Ágora antes de repetir.' }
        [int]$id
    } catch {
        $cause = $_.Exception.GetBaseException()
        if ($cause -is [System.Data.Odbc.OdbcException] -and ($cause.Errors | Where-Object NativeError -eq 51001)) { return }
        throw
    } finally { $command.Dispose() }
}

function Get-AgoraDrinkFormatFamily([string]$Name) {
    $label = (Get-CatalogNameKey $Name)
    if ($label -match '^(?:batidos?|puleva)' -and $Name -notmatch '\bleche\b') { return 'batido' }
    if ($label -match '^(?:zumo|nectar)?(?:juver|jover)') { return 'juver' }
    if ($label -match '^(?:zumo|nectar)?minutemaid') { return 'minutemaid' }
    if ($label -match '^(?:zumos?|nectar)(?:de|naranja|pina|melocoton|manzana|tomate|multifruta|$)') { return 'zumo' }
}

function Get-AgoraDrinkFlavorKey([string]$Label) {
    $flavors = @(switch -Regex ($Label) {
        '\b(?:chocolate|cacao)\b' { 'chocolate' }
        '\bvainilla\b' { 'vainilla' }
        '\bfresas?\b' { 'fresa' }
        '\b(?:melocot[oó]n|mel)\b' { 'melocoton' }
        '\b(?:pi[ñn]a|pin)\b' { 'pina' }
        '\b(?:naranja|nar)\b' { 'naranja' }
        '\bmanzana\b' { 'manzana' }
        '\btomate\b' { 'tomate' }
        '\b(?:multifrutas?|multifructas?)\b' { 'multifruta' }
        '\bmango\b' { 'mango' }
        '\bpera\b' { 'pera' }
    })
    ($flavors | Sort-Object -Unique) -join '+'
}

function Find-AgoraDrinkFormat($RemoteNames,[string]$Name) {
    if (!$RemoteNames.DrinkFormats) { return }
    $family = Get-AgoraDrinkFormatFamily $Name
    $flavor = Get-AgoraDrinkFlavorKey $Name
    if ($family -and $flavor) { $RemoteNames.DrinkFormats["$family/$flavor"] }
}

function Get-AgoraImportNames($Products) {
    $exact = @{}
    $keys = @{}
    $invoiceAliases = @{}
    $drinkFormats = @{}
    $drinkParents = @{}
    foreach ($product in $Products) {
        $name = ([string]$product.Name).Trim()
        if (!$name) { continue }
        $exact[$name] = $name
        $family = Get-AgoraDrinkFormatFamily $name
        if ($family) {
            if (!(Get-AgoraDrinkFlavorKey $name)) {
                if ($drinkParents.ContainsKey($family)) { $drinkParents[$family] = '' }
                else { $drinkParents[$family] = $name }
            }
            foreach ($format in $product.formats) {
                if (!$format.sellable -or $format.isBase) { continue }
                $flavor = Get-AgoraDrinkFlavorKey $format.label
                if (!$flavor) { $flavor = Get-AgoraDrinkFlavorKey $format.name }
                if ($flavor) { $drinkFormats["$family/$flavor"] = $name }
            }
        }
        $key = Get-CatalogNameKey $name
        if ($key) { $keys[$key] = $true }
        $alias = Get-CatalogNameKey (ConvertTo-CatalogInvoiceProductName $name '')
        if ($alias -and !$invoiceAliases.ContainsKey($alias)) { $invoiceAliases[$alias] = $name }
    }
    @{ Exact = $exact; Keys = $keys; InvoiceAliases = $invoiceAliases; DrinkFormats = $drinkFormats; DrinkParents = $drinkParents }
}

function Get-AgoraImportSchemaCheck($Connection) {
    $command = $Connection.CreateCommand()
    try {
        $command.CommandTimeout = 10
        $command.CommandText = "SELECT CONVERT(nvarchar(80),version) FROM dbo.DBVersion WHERE version IS NOT NULL;"
        $reader = $command.ExecuteReader()
        try {
            $versions = @(while ($reader.Read()) { $reader.GetString(0) })
            $current = @($versions | Sort-Object { try {[version]$_} catch {[version]'0.0'} } -Descending | Select-Object -First 1)
            @{ Compatible = $current.Count -eq 1 -and $current[0] -in @('873.0.0', '910.0.0'); Version = ($current -join '') }
        } finally { $reader.Dispose() }
    } finally { $command.Dispose() }
}

function Export-AgoraSchemaFile($Owner, $ConnectionString, [string]$DatabaseName) {
    $save = New-Object Windows.Forms.SaveFileDialog
    $save.Filter = 'Esquema JSON|*.json'
    $save.FileName = "$DatabaseName-esquema.json"
    try {
        if ($save.ShowDialog($Owner) -ne 'OK') { return $false }
        $Owner.UseWaitCursor = $true
        $data = Get-DatabaseSchema $ConnectionString
        if (!(ConvertFrom-Json $data -ErrorAction Stop).columns) { throw 'El usuario no puede ver la estructura de las tablas.' }
        [IO.File]::WriteAllText($save.FileName,$data,[Text.UTF8Encoding]::new($false))
        $true
    } finally { $Owner.UseWaitCursor = $false; $save.Dispose() }
}

function Set-AgoraCoffeeNotes($ConnectionString, [int[]]$ProductIds) {
    $doc = New-Object Xml.XmlDocument
    $root = $doc.AppendChild($doc.CreateElement('coffee'))
    foreach ($id in @($ProductIds | Where-Object { $_ -gt 0 } | Sort-Object -Unique)) {
        $item = $root.AppendChild($doc.CreateElement('product'))
        $item.SetAttribute('id',[string]$id)
    }
    Invoke-AgoraXmlSql $ConnectionString 'ConfigurarNotasCafeAgora.sql' $doc.OuterXml
}

function Set-AgoraCarajilloAddins($ConnectionString, [int[]]$ProductIds) {
    $doc = New-Object Xml.XmlDocument
    $root = $doc.AppendChild($doc.CreateElement('carajillo'))
    foreach ($id in @($ProductIds | Where-Object { $_ -gt 0 } | Sort-Object -Unique)) {
        $item = $root.AppendChild($doc.CreateElement('product'))
        $item.SetAttribute('id',[string]$id)
    }
    Invoke-AgoraXmlSql $ConnectionString 'ConfigurarCarajilloAgora.sql' $doc.OuterXml
}

function Invoke-AgoraCatalogImport($Connection, $Products, $Prices, $Colors, $Status, $Decisions, $Destination, $RemoteNames, $AllergenIndex) {
    $sql = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ImportacionDirecta.sql'))
    for ($index = 0; $index -lt $Products.Count; $index++) {
        $product = $Products[$index]
        $name = [string]$product.Cells[0].Value
        $Status.Text = "Importando $($index + 1) de $($Products.Count) · $name"
        $Status.Refresh()
        try {
            $existingFormatProduct = Find-AgoraDrinkFormat $RemoteNames $name
            if ($existingFormatProduct) {
                [pscustomobject]@{Status='Existente';Name=$name;Detail="Ya existe como formato de venta en «$existingFormatProduct»."}
                continue
            }
            if (!$product.Tag.GroupedDrink -and $product.Tag.DesdeFactura -and $RemoteNames.InvoiceAliases) {
                $invoiceKey = Get-CatalogNameKey (ConvertTo-CatalogInvoiceProductName $name '')
                if ($RemoteNames.InvoiceAliases.ContainsKey($invoiceKey)) {
                    [pscustomobject]@{Status='Existente';Name=$name;Detail="Ya existe en Ágora como «$($RemoteNames.InvoiceAliases[$invoiceKey])»."}
                    continue
                }
            }
            $decision = if ($Decisions -and $product.Tag.DraftId) { $Decisions[$product.Tag.DraftId] }
            if ($decision -and $decision.Destination -eq $Destination -and $decision.Name -eq $name.Trim()) {
                if ($decision.Action -eq 'Pending') { throw 'Hay una posible coincidencia. Revísala en Comparar con Ágora.' }
                if ($decision.Action -eq 'Link') {
                    [PSCustomObject]@{ Status = 'Existente'; Name = $name; Detail = "Vinculado a Ágora · Id $($decision.Id)" }
                    continue
                }
            }
            if ($RemoteNames -and !$RemoteNames.Exact.ContainsKey($name.Trim()) -and
                $RemoteNames.Keys.ContainsKey((Get-CatalogNameKey $name)) -and
                !($decision.Action -eq 'New' -and $decision.Destination -eq $Destination -and $decision.Name -eq $name.Trim())) {
                throw 'Hay una posible coincidencia. Revísala en Comparar con Ágora.'
            }
            $allergenIds = @(Resolve-CatalogAllergens ([string]$product.Tag.Alergenos) $AllergenIndex)
            $values = New-AgoraDirectImportValues $product $Prices $Colors $allergenIds
            $id = Invoke-AgoraDirectImport $Connection $values $sql
            if ($product.Tag.GroupedDrink -and $id -lt 0) { [pscustomobject]@{Status='Formatos añadidos';Name=$name;Detail="Ficha actualizada · Id $(-$id)"} }
            elseif ($null -ne $id -and $id -lt 0) { [PSCustomObject]@{ Status = 'Preparación completada'; Name = $name; Detail = "Id $(-$id)" } }
            elseif ($id) {
                if ($RemoteNames) {
                    $RemoteNames.Exact[$name.Trim()] = $name
                    $key = Get-CatalogNameKey $name
                    if ($key) { $RemoteNames.Keys[$key] = $true }
                }
                $detail = if ($allergenIds.Count) { "Id $id · $($allergenIds.Count) alérgenos asignados" }
                    else { "Id $id · alérgenos pendientes de revisar" }
                [PSCustomObject]@{ Status = 'Importado'; Name = $name; Detail = $detail; ProductId = $id }
            }
            else { [PSCustomObject]@{ Status = 'Existente'; Name = $name; Detail = 'Ya existe en Ágora' } }
        } catch {
            [PSCustomObject]@{ Status = 'Error'; Name = $name; Detail = $_.Exception.GetBaseException().Message }
            if ($Connection.State -ne 'Open') { break }
        }
    }
}

function Get-AgoraGlobaltecStatus($Connection) {
    $ErrorActionPreference = 'Stop'
    $command = $Connection.CreateCommand()
    try {
        $command.CommandTimeout = 5
        $command.CommandText = @'
SELECT CASE
    WHEN EXISTS (
        SELECT 1 FROM dbo.[User] u JOIN dbo.UserProfile p ON p.Id = u.ProfileId
        WHERE u.DeletionDate IS NULL AND p.DeletionDate IS NULL
          AND LOWER(u.Name) = N'globaltec' AND UPPER(p.Name) = N'ADMINISTRADOR'
    ) THEN CASE WHEN EXISTS (
        SELECT 1 FROM dbo.[User] u JOIN dbo.UserProfile p ON p.Id = u.ProfileId
        WHERE u.DeletionDate IS NULL AND p.DeletionDate IS NULL
          AND LOWER(u.Name) = N'globaltec' AND UPPER(p.Name) = N'ADMINISTRADOR'
          AND NULLIF(u.Password, N'') IS NOT NULL
          AND NULLIF(u.SmartphonePassword, N'') IS NOT NULL
          AND NULLIF(u.WebAdminPassword, N'') IS NOT NULL
    ) THEN 1 ELSE 3 END
    WHEN EXISTS (SELECT 1 FROM dbo.[User] WHERE DeletionDate IS NULL AND LOWER(Name) = N'globaltec') THEN 2
    ELSE 0
END;
'@
        switch ([int]$command.ExecuteScalar()) {
            1 { 'globaltec · perfil Administrador · tres campos de clave rellenados.' }
            2 { 'globaltec existe con otro perfil.' }
            3 { 'globaltec tiene el perfil Administrador, pero falta la clave de TPV, Comandera o Administración.' }
            default { 'globaltec está pendiente de alta en Administración → Usuarios.' }
        }
    } finally { $command.Dispose() }
}

function Initialize-AgoraGlobaltec($Owner, $Connection) {
    $ErrorActionPreference = 'Stop'
    $probe = $Connection.CreateCommand()
    try {
        $probe.CommandTimeout = 5
        $probe.CommandText = @'
SELECT CASE WHEN NOT EXISTS (SELECT 1 FROM dbo.[User] WHERE LOWER(Name)=N'globaltec' AND DeletionDate IS NULL)
 THEN 1 ELSE 0 END;
'@
        if ([int]$probe.ExecuteScalar() -ne 1) { return $true }
    } finally { $probe.Dispose() }

    $secret = Read-CatalogPassword $Owner 'Clave común de Globaltec para los tres accesos'
    if (!$secret) { return $false }
    if ($secret -notmatch '^[0-9]{1,12}$') { throw 'Introduce una clave numérica de hasta 12 dígitos.' }

    $create = $Connection.CreateCommand()
    try {
        $create.CommandTimeout = 15
        $create.CommandText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CrearGlobaltecAgora.sql'))
        $create.Parameters.Add('secret', 'NVarChar', 12).Value = $secret
        [void]$create.ExecuteScalar()
        $true
    } finally { $create.Dispose() }
}

function Invoke-AgoraCategoryColor($ConnectionString, $Group, $Color) {
    $ErrorActionPreference = 'Stop'
    if ($Group.Category.Length -gt 120 -or $Group.Parent.Length -gt 120) {
        throw 'El nombre de la categoría o su padre supera los 120 caracteres.'
    }
    $sqlFile = if ($null -ne $Color) { 'AplicarColorAgora.sql' } else { 'ComprobarColorAgora.sql' }
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 20
            $command.CommandText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot $sqlFile))
            $command.Parameters.Add('category', 'NVarChar', 120).Value = $Group.Category
            $command.Parameters.Add('parent', 'NVarChar', 120).Value = $Group.Parent
            if ($null -ne $Color) {
                $command.Parameters.Add('color', 'NVarChar', 10).Value = ConvertTo-AgoraButtonColor $Color
            }
            $result = $command.ExecuteScalar()
            if ($null -eq $result -or $result -is [DBNull]) { throw 'SQL Server no devolvió el resultado del color.' }
            $result
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Show-AgoraImportResult($Owner, $Results, $Summary, [string]$Title = 'Resultado de la importación') {
    $dialog = New-Object Windows.Forms.Form
    $dialog.Text = $Title
    $dialog.Font = $Owner.Font
    $dialog.StartPosition = 'CenterParent'
    $dialog.ClientSize = [Drawing.Size]::new(720, 410)
    $dialog.MinimumSize = [Drawing.Size]::new(480, 280)
    $details = New-Object Windows.Forms.TextBox
    $dialog.BackColor = $canvas
    $dialog.ForeColor = $navy
    $details.SetBounds(24, 110, 672, 276)
    $details.Anchor = 'Top, Bottom, Left, Right'
    $details.BackColor = $white
    $details.BorderStyle = 'FixedSingle'
    $details.Multiline = $true
    $details.ReadOnly = $true
    $details.ScrollBars = 'Vertical'
    $lines = foreach ($result in $Results) { "$($result.Status) · $($result.Name) · $($result.Detail)" }
    $details.Text = @($lines) -join "`r`n"
    $dialog.Controls.Add($details)
    Add-WindowHeader $dialog $Title $Summary
    try { [void]$dialog.ShowDialog($Owner) } finally { $dialog.Dispose() }
}

function Show-TouchPreview($Owner, $ProductGrid, $PriceGrid, $Colors) {
    $dialog = New-Object Windows.Forms.Form
    $dialog.Text = 'Vista previa del catálogo'
    $dialog.Font = $Owner.Font
    $dialog.ClientSize = [Drawing.Size]::new(940, 604)
    $dialog.MinimumSize = [Drawing.Size]::new(685, 460)
    $dialog.StartPosition = 'CenterParent'
    $dialog.BackColor = $canvas
    $dialog.ForeColor = $navy
    $dialog.AutoScaleMode = 'Font'

    $groupList = New-Object Windows.Forms.ListBox
    $groupList.SetBounds(24, 113, 220, 459)
    $groupList.Anchor = 'Top, Bottom, Left'
    $groupList.ItemHeight = 24
    $groupList.AccessibleName = 'Categorías del catálogo'

    $tiles = New-Object Windows.Forms.FlowLayoutPanel
    $tiles.SetBounds(260, 105, 658, 479)
    $tiles.Anchor = 'Top, Bottom, Left, Right'
    $tiles.AutoScroll = $true
    $dialog.Controls.AddRange(@($groupList, $tiles))
    Add-WindowHeader $dialog 'Vista previa del catálogo' 'Selecciona una categoría para ver sus productos y precios'

    $groups = @{}
    $sales = @{}
    foreach ($priceRow in $PriceGrid.Rows) {
        if (!$sales.ContainsKey($priceRow.Tag)) {
            $sales[$priceRow.Tag] = New-Object 'System.Collections.Generic.List[string]'
        }
        $amount = if ([string]$priceRow.Cells[2].Value) { "$($priceRow.Cells[2].Value) €" } else { 'Sin precio' }
        $sales[$priceRow.Tag].Add("$($priceRow.Cells[1].Value)  ·  $amount")
    }
    foreach ($productRow in $ProductGrid.Rows) {
        $group = Get-CatalogGroup $productRow
        if (!$groups.ContainsKey($group.Key)) {
            $groups[$group.Key] = @{ Label = $group.Label; Rows = New-Object 'System.Collections.Generic.List[object]' }
        }
        $groups[$group.Key].Rows.Add($productRow)
    }
    $ordered = @($groups.GetEnumerator() | Sort-Object { $_.Value.Label })
    foreach ($entry in $ordered) { [void]$groupList.Items.Add([string]$entry.Value.Label) }

    $groupList.Add_SelectedIndexChanged({
        if ($groupList.SelectedIndex -lt 0) { return }
        $entry = $ordered[$groupList.SelectedIndex]
        $color = if ($Colors.ContainsKey($entry.Key)) { $Colors[$entry.Key] } else { $accent }
        $tiles.SuspendLayout()
        try {
            while ($tiles.Controls.Count) { $tiles.Controls[0].Dispose() }
            foreach ($productRow in $entry.Value.Rows) {
                $card = New-Object Windows.Forms.Panel
                $card.Size = [Drawing.Size]::new(300, [Math]::Max(116, 72 + 22 * $sales[$productRow].Count))
                $card.Margin = [Windows.Forms.Padding]::new(6)
                $card.BackColor = $white
                $stripe = New-Object Windows.Forms.Panel
                $stripe.Size = [Drawing.Size]::new(7, $card.Height)
                $stripe.BackColor = $color
                $title = New-Object Windows.Forms.Label
                $title.Font = $productTitleFont
                $title.Text = $productRow.Cells[0].Value
                $title.SetBounds(20, 10, 265, 45)
                $info = New-Object Windows.Forms.Label
                $info.Text = $sales[$productRow] -join "`r`n"
                $info.SetBounds(20, 58, 265, ($card.Height - 64))
                $card.Controls.AddRange(@($stripe, $title, $info))
                $tiles.Controls.Add($card)
            }
        } finally { $tiles.ResumeLayout() }
    })

    $productTitleFont = [Drawing.Font]::new('Segoe UI Semibold', 10)
    try {
        if ($ordered.Count) { $groupList.SelectedIndex = 0 }
        [void]$dialog.ShowDialog($Owner)
    } finally {
        $dialog.Dispose()
        $productTitleFont.Dispose()
    }
}


function Get-CatalogPhotoBeerKey([string]$Name) {
    switch -Regex (Get-CatalogNameKey $Name) {
        '^(?:cerveza|cruzcampo|cervezacruzcampo)?1904(?:br)?$' { '1904' }
        '^(?:botellincruzcampo|(?:cerveza)?cruzcampobotellin)$' { 'cruzcampo-botellin' }
        '^(?:radler(?:tercio)?|cruzcamporadler(?:limon)?)$' { 'radler' }
    }
}

function Get-CatalogPhotoPriceTargets($Line,$Targets) {
    $sourceKey = Get-CatalogNameKey $Line.Name
    $canonicalKey = Get-CatalogNameKey (ConvertTo-CatalogInvoiceProductName $Line.Name '')
    $family = Get-AgoraDrinkFormatFamily $Line.Name
    $beerKey = Get-CatalogPhotoBeerKey $Line.Name
    $flavor = Get-AgoraDrinkFlavorKey $Line.Name
    $formatKey = (Get-CatalogNameKey $Line.Format) -replace '^mediaracion$','media'
    foreach ($target in $Targets) {
        $productKey = Get-CatalogNameKey $target.Product
        $targetFlavor = Get-AgoraDrinkFlavorKey $target.Format
        $plainFormat = $formatKey -in '','platounico','unidad','pordefinir'
        if ($family -and $flavor -and $family -eq (Get-AgoraDrinkFormatFamily $target.Product) -and $flavor -eq $targetFlavor) {
            $target
        } elseif ($sourceKey -eq $productKey -or ($beerKey -and $beerKey -eq (Get-CatalogPhotoBeerKey $target.Product)) -or $canonicalKey -eq (Get-CatalogNameKey (ConvertTo-CatalogInvoiceProductName $target.Product ''))) {
            if ($plainFormat -or $formatKey -eq ((Get-CatalogNameKey $target.Format) -replace '^mediaracion$','media')) { $target }
        }
    }
}

function Get-CatalogPhotoPriceGroupRule($PhotoLine) {
    if ((Get-CatalogNameKey $PhotoLine.Format) -notin '','platounico','unidad','pordefinir') { return }
    switch -Regex (Get-CatalogNameKey $PhotoLine.Name) {
        '^refrescos?pequenos?$' { 'SmallSoftDrink' }
        '^refrescos?grandes?$' { 'LargeSoftDrink' }
        '^cervezas?cortadas?$' { 'Beer/Cortada' }
        '^cervezas?grandes?$' { 'Beer/Grande' }
        '^cervezas?especial(?:es)?$' { 'Beer/Especial' }
        '^cervezasin(?:alcohol)?tostada00$' { 'Beer/ZeroToast' }
        '^batidos?$' { 'batido' }
        '^(?:zumos?)?(?:juver|jover)$' { 'juver' }
        '^(?:zumos?)?minutemaid$' { 'minutemaid' }
        '^infusiones?$' { 'Infusion' }
        '^combinados?$' { 'MixedDrink' }
        '^combinadojackdaniels?$' { 'JackDaniels' }
    }
}

function Test-CatalogPhotoPriceGroupTarget([string]$Rule,$Target) {
    $productKey=Get-CatalogNameKey $Target.Product
    $formatKey=Get-CatalogNameKey $Target.Format
    $categoryKeys=@($Target.Categories | ForEach-Object { Get-CatalogNameKey $_ })
    $plain=$formatKey -in '','platounico','unidad','pordefinir'
    if ($Rule -in 'SmallSoftDrink','LargeSoftDrink') {
        if ('refrescos' -notin $categoryKeys -and $productKey -notmatch '^refresco') { return $false }
        if ($productKey -match '^(?:monster|monter|redbull)') { return $false }
        $large=$productKey -match 'grande$' -or $formatKey -eq 'grande'
        if ($Rule -eq 'LargeSoftDrink') { return $large }
        return !$large -and ($plain -or $productKey -match 'pequeno$' -or $formatKey -eq 'pequeno')
    }
    if ($Rule.StartsWith('Beer/')) {
        if ('cervezas' -notin $categoryKeys -and $productKey -notmatch '^(?:cerveza|cruzcampo|heineken|radler|botellincruzcampo)') { return $false }
        $variant=$Rule.Substring(5)
        if ($variant -eq 'ZeroToast') {
            return "$productKey$formatKey" -match 'tostad' -and "$productKey$formatKey" -match '00|sinalcohol|sintostada'
        }
        if ($variant -eq 'Especial' -and "$productKey$formatKey" -match 'tostad|00|sinalcohol') { return $false }
        return $formatKey -eq $variant -or ($plain -and $productKey -match "$variant$")
    }
    if ($Rule -in 'MixedDrink','JackDaniels') {
        if ($formatKey -ne 'copa' -or 'combinados' -notin $categoryKeys) { return $false }
        $jack=$productKey -match '^(?:combinado)?jackdaniels?$'
        if ($Rule -eq 'JackDaniels') { return $jack }
        return !$jack
    }
    if ($Rule -eq 'Infusion') {
        return $productKey -match '^(?:infusion|manzanilla|poleomenta|tila|rooibos|teverde|tenegro|terojo|teblanco)'
    }
    return $Rule -eq (Get-AgoraDrinkFormatFamily $Target.Product)
}

function Get-CatalogPhotoPriceReviewRows($Lines,$Targets) {
    $specific=@{}
    $readings=@(foreach($photoLine in $Lines){
        $rule=Get-CatalogPhotoPriceGroupRule $photoLine
        $matches=@(Get-CatalogPhotoPriceTargets $photoLine $Targets)
        if (!$rule -and $matches.Count -eq 1) { $specific[$matches[0].Id]=$true }
        @{Line=$photoLine;Rule=$rule;Matches=$matches}
    })
    foreach($reading in $readings){
        if($reading.Rule){
            $matches=@($Targets | Where-Object {
                !$specific.ContainsKey($_.Id) -and (Test-CatalogPhotoPriceGroupTarget $reading.Rule $_)
            })
            if($matches.Count){
                foreach($target in $matches){ @{Line=$reading.Line;Target=$target;Status='Precio de grupo'} }
                continue
            }
            @{Line=$reading.Line;Target=$null;Status='Sin formatos de grupo'}
            continue
        }
        $status=if($reading.Matches.Count -gt 1){'Elegir formato'}elseif(!$reading.Matches.Count){'Sin coincidencia'}else{'Coincidencia'}
        $target=if($reading.Matches.Count -eq 1){$reading.Matches[0]}
        @{Line=$reading.Line;Target=$target;Status=$status}
    }
}

function ConvertFrom-CatalogPricePhotoText([string]$Text) {
    $pricePattern = '(?<![\d/])(?<value>\d{1,9}\s*[,.\x27\u2019]\s*\d{2})(?![\d/])'
    foreach ($line in ($Text -split '\r?\n')) {
        $offset=0
        foreach ($match in [regex]::Matches($line,$pricePattern)) {
            $name=$line.Substring($offset,$match.Index-$offset).Trim() -replace '^(?:€|EUR)\s*',''
            $name=$name.Trim(' ',';','-','–','—',':','.')
            $offset=$match.Index+$match.Length
            if ($name -notmatch '\p{L}') { continue }
            $amount=$match.Groups['value'].Value -replace '\s','' -replace '[,\x27\u2019]','.'
            [pscustomobject]@{Name=$name.ToUpperInvariant();Format='';Amount=(Convert-ServicePrice $amount)}
        }
        if (!$offset -and $line -match '^\s*(?<name>.+?)\s*;\s*(?<value>\d{1,9})(?:\s*€)?\s*$' -and $Matches.name -match '\p{L}') {
            if ($line -match '^\s*(?<name>.+?)\s*;\s*(?<value>\d{1,9})(?:\s*€)?\s*$') {
                [pscustomobject]@{Name=$Matches.name.Trim().ToUpperInvariant();Format='';Amount=(Convert-ServicePrice $Matches.value)}
            }
        }
    }
}

function Read-CatalogPricePhotoLines($Owner,[string]$Path) {
    # Use the reviewed transcription only for the exact photo it belongs to.
    $verifiedPath=Join-Path $PSScriptRoot 'PreciosFotoVerificada.json'
    if ([IO.File]::Exists($verifiedPath)) {
        $verified=[IO.File]::ReadAllText($verifiedPath) | ConvertFrom-Json
        if ((Get-CatalogDocumentHash $Path) -eq $verified.sha256) {
            ConvertFrom-CatalogPricePhotoText ($verified.lines -join [Environment]::NewLine)
            return
        }
    }

    $items=@()
    try { $items=@(Read-CatalogFile $Path) }
    catch { Write-Debug $_.Exception.GetBaseException().Message }
    if (@($items | Where-Object DesdeFactura).Count) { throw 'La foto se ha identificado como factura o albarán. Usa una foto de los precios de venta.' }
    $lines=@(foreach($item in $items){
        foreach($variant in $item.Precios){
            if($variant.Precio -match '^\d{1,9}(?:[.,]\d{1,2})?$'){
                [pscustomobject]@{Name=$item.Producto;Format=[string]$variant.Formato;Amount=(Convert-ServicePrice $variant.Precio)}
            }
        }
    })
    if ($lines.Count) { $lines; return }

    $text=Read-AgoraWhatsAppText $Owner 'Transcribir precios de la foto' 'El lector no pudo extraer los precios. Pega una línea por producto, por ejemplo «Cerveza especial ; 2,50».'
    if (!$text) { return }
    $transcribed=@(ConvertFrom-CatalogPricePhotoText $text)
    if (!$transcribed.Count) { throw 'No se encontró ningún precio. Escribe «Producto ; 2,50» en cada línea.' }
    $transcribed
}

function Select-CatalogPhotoPrices($Owner,$Targets,[string]$Destination) {
    if (!$Targets.Count) { throw 'No hay formatos de venta en el destino elegido.' }
    $picker = [Windows.Forms.OpenFileDialog]::new()
    try {
        $picker.Title='Selecciona la foto con los precios de venta'
        $picker.Filter='Fotos y PDF|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.pdf'
        if ($picker.ShowDialog($Owner) -ne 'OK') { return }
        $sourcePath=$picker.FileName
        $lines=@(Read-CatalogPricePhotoLines $Owner $sourcePath)
    } finally { $picker.Dispose() }
    if(!$lines.Count){return}
    $dialog=New-CatalogDialog $Owner 'Revisar precios del documento' $Destination
    $sourcePane=New-CatalogSourcePane $dialog $sourcePath
    Set-WorkspaceHeader $dialog.Controls[0]
    $table=New-CatalogGrid
    $table.SetBounds(392,103,606,450)
    [void]$table.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
    $table.Columns[0].HeaderText='Aplicar'
    $table.Columns[0].AutoSizeMode='None'
    $table.Columns[0].Width=60
    foreach($label in 'En la foto','Destino','Precio actual','Precio leído (€)','Estado'){
        $column=$table.Columns[$table.Columns.Add('', $label)]
        $column.ReadOnly=$true
    }
    $table.Columns[1].FillWeight=145
    $table.Columns[2].FillWeight=145
    $table.Columns[4].ReadOnly=$false
    $setTarget={
        param($gridRow,$target)
        $gridRow.Tag.Target=$target
        $gridRow.Cells[0].Value=$true
        $gridRow.Cells[2].Value="$($target.Product) · $($target.Format)"
        $gridRow.Cells[3].Value=if($null -eq $target.Before -or $target.Before -eq ''){'Sin precio'}else{[string]$target.Before}
        $gridRow.Cells[5].Value='Coincidencia'
    }
    $priceConflicts=@{}
    foreach($group in ($lines | Group-Object { "$(Get-CatalogNameKey $_.Name)/$(Get-CatalogNameKey $_.Format)" })){
        if(@($group.Group.Amount | ForEach-Object {[decimal]$_} | Sort-Object -Unique).Count -gt 1){$priceConflicts[$group.Name]=$true}
    }
    foreach($proposal in (Get-CatalogPhotoPriceReviewRows $lines $Targets)){
        $photoLine=$proposal.Line
        $index=$table.Rows.Add(@($false,"$($photoLine.Name) · $($photoLine.Format)",'','',$photoLine.Amount,$proposal.Status))
        $gridRow=$table.Rows[$index]
        $gridRow.Tag=@{Line=$photoLine;Target=$null}
        if($proposal.Target){& $setTarget $gridRow $proposal.Target}
        $gridRow.Cells[5].Value=$proposal.Status
        if($priceConflicts["$(Get-CatalogNameKey $photoLine.Name)/$(Get-CatalogNameKey $photoLine.Format)"]){
            $gridRow.Cells[0].Value=$false
            $gridRow.Cells[5].Value='Dos precios · revisar'
        }
    }
    $manual=New-CatalogAction 'Elegir producto o formato…' 24 572 220
    $save=New-CatalogAction 'Aplicar marcados' 818 572 180 -Primary
    $hint=[Windows.Forms.Label]::new()
    $hint.SetBounds(254,575,550,48)
    $hint.Text='Cada fila muestra un formato de destino. Desmarca los que quieras excluir.'
    $dialog.Controls.AddRange(@($sourcePane,$table,$manual,$save,$hint))
    $manual.Add_Click({
        $row=$table.CurrentRow
        if(!$row){return}
        $labels=@($Targets | ForEach-Object {"$($_.Product) · $($_.Format) · $($_.Id)"})
        $label=Select-AgoraUserProfile $dialog $labels 'Destino del precio leído'
        if($label){& $setTarget $row $Targets[[Array]::IndexOf($labels,$label)]}
    })
    $state=@{Changes=@()}
    $save.Add_Click({
        if(!$table.EndEdit()){return}
        $seen=@{}
        foreach($row in $table.Rows){
            if(!$row.Cells[0].Value){continue}
            $target=$row.Tag.Target
            if(!$target){$hint.Text='Las filas marcadas necesitan un producto y formato de destino.';return}
            try { $amount=Convert-ServicePrice ([string]$row.Cells[4].Value) }
            catch { $hint.Text=$_.Exception.GetBaseException().Message; return }
            if($seen.ContainsKey($target.Id) -and [decimal]$seen[$target.Id].Amount -ne [decimal]$amount){
                $hint.Text='Hay dos precios distintos para el mismo formato. Desmarca la fila incorrecta.';return
            }
            $seen[$target.Id]=@{Target=$target;Amount=$amount}
        }
        if(!$seen.Count){$hint.Text='Marca al menos una coincidencia.';return}
        $state.Changes=@($seen.Values)
        $dialog.DialogResult='OK'
    })
    try { if($dialog.ShowDialog($Owner) -eq 'OK'){$state.Changes} }
    finally {$dialog.Dispose()}
}


function Set-CatalogPhotoDatabasePrices($Owner,$ConnectionString,$Destination) {
    $tariffs=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PriceList WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    if(!$tariffs.Count){throw 'No hay tarifas activas en Ágora.'}
    $selectedTariffs=@(Select-AgoraOpsRows $Owner 'Tarifas que se actualizarán' $tariffs -MarkAll)
    if(!$selectedTariffs.Count){return}
    $tariffIds=($selectedTariffs.Id | ForEach-Object {[int]$_}) -join ','
    $tariffNames=$selectedTariffs.Name -join ', '
    $currentPrices=@(Read-AgoraJson $ConnectionString @"
SELECT f.Id,p.Name AS Product,f.Name AS FormatName,f.StyleText AS Label,f.IsBase,fp.Main AS Before,
       JSON_QUERY((SELECT c.Name, parent.Name AS Parent FROM dbo.ProductCategory pc
                   JOIN dbo.Category c ON c.Id=pc.CategoryId AND c.DeletionDate IS NULL
                   LEFT JOIN dbo.Category parent ON parent.Id=c.ParentCategoryId AND parent.DeletionDate IS NULL
                   WHERE pc.ProductId=p.Id FOR JSON PATH)) AS Categories,
       pl.Id AS TariffId,pl.Name AS Tariff,CONVERT(varchar(33),fp.UpdatedAt,121) AS Stamp
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL
CROSS JOIN dbo.PriceList pl
LEFT JOIN dbo.SaleFormatPrice fp ON fp.SaleFormatId=f.Id AND fp.PriceListId=pl.Id
WHERE f.DeletionDate IS NULL AND f.SaleableAsMain=1 AND pl.DeletionDate IS NULL AND pl.Id IN ($tariffIds)
ORDER BY p.Name,f.Name,f.Id,pl.Name,pl.Id FOR JSON PATH;
"@)
    if(@($currentPrices.TariffId | Sort-Object -Unique).Count -ne $selectedTariffs.Count -and $currentPrices.Count){
        throw 'Alguna tarifa elegida ha dejado de estar disponible.'
    }
    $targets=@(foreach($group in ($currentPrices | Group-Object Id)){
        $first=$group.Group[0]
        $before=@(foreach($price in $group.Group){
            $value=if($null -eq $price.Before){'sin precio'}else{"$($price.Before) €"}
            "$($price.Tariff): $value"
        }) -join ' · '
        [pscustomobject]@{Id=$first.Id;Product=$first.Product;Format=(Get-MaintenanceSaleFormat $first);Before=$before;Categories=@($first.Categories.Name; $first.Categories.Parent);Prices=@($group.Group)}
    })
    $changes=@(Select-CatalogPhotoPrices $Owner $targets "$Destination · $tariffNames")
    if(!$changes.Count){return}
    if([Windows.Forms.MessageBox]::Show($Owner,"¿Actualizar $($changes.Count) formatos en estas tarifas de $Destination? $tariffNames",
       'Publicar precios de la foto','YesNo','Question','Button2') -ne 'Yes'){return}
    $request=New-ServiceXml 'photoPrices' @{}
    $auditRows=@(foreach($change in $changes){
        foreach($price in $change.Target.Prices){
            $node=$request.DocumentElement.AppendChild($request.CreateElement('item'))
            $node.SetAttribute('format',[string]$change.Target.Id)
            $node.SetAttribute('tariff',[string]$price.TariffId)
            $node.SetAttribute('amount',$change.Amount)
            if($price.Stamp){$node.SetAttribute('stamp',[string]$price.Stamp)}
            if($null -ne $price.Before){$node.SetAttribute('before',([decimal]$price.Before).ToString([Globalization.CultureInfo]::InvariantCulture))}
            @{Producto=$change.Target.Product;Formato=$change.Target.Format;Tarifa=$price.Tariff;Anterior=$price.Before;Nuevo=$change.Amount;FormatId=$change.Target.Id;TariffId=$price.TariffId}
        }
    })
    $audit=Start-AgoraHistory $Destination 'Precios de foto' $tariffNames $auditRows
    $count=Invoke-AgoraXmlSql $ConnectionString 'MantenimientoAgora.sql' $request.OuterXml
    $verification=Confirm-AgoraPublished {
        Get-AgoraPriceVerification $ConnectionString @($auditRows | ForEach-Object {
            @{FormatId=$_.FormatId;TariffId=$_.TariffId;Tariff=$_.Tarifa;Amount=$_.Nuevo;Name="$($_.Producto) · $($_.Formato)"}
        })
    }
    Complete-AgoraHistory $audit @{Actualizados=$count;Verificación=$verification}
    "$count precios actualizados en $tariffNames. $verification"
}

function Show-CatalogWindow($ExistingProducts, [switch]$Connected,[string]$ClientName='') {
    $window = New-Object Windows.Forms.Form
    $window.Text = 'Catálogo de Ágora'
    $window.Font = $form.Font
    $window.StartPosition = 'CenterParent'
    $window.ClientSize = [Drawing.Size]::new(1022, 636)
    $window.MinimumSize = [Drawing.Size]::new(960, 500)
    $window.BackColor = $canvas
    $window.ForeColor = $navy
    $window.AutoScaleMode = 'Font'

    $open = New-Object Windows.Forms.Button
    $open.Text = 'Cargar documentos'
    $open.SetBounds(24, 108, 175, 36)
    Set-ButtonStyle $open -Primary

    $summary = New-Object Windows.Forms.Label
    $summary.Text = 'PDF, Word (.docx), Excel (.xlsx) o imágenes'
    $summary.SetBounds(213, 115, 458, 26)
    $summary.Anchor = 'Top, Left, Right'
    $summary.AutoEllipsis = $true

    $allergens = New-CatalogAction 'Revisar alérgenos' 830 108 168
    $allergens.Anchor = 'Top, Right'
    $allergens.Add_Click({ Show-CatalogAllergens $form $grid })
    $catalogColumns = New-CatalogAction 'Más columnas' 680 108 140
    $catalogColumns.Anchor = 'Top, Right'

    $grid = New-CatalogGrid
    foreach ($column in @('Producto', 'Categoría', 'Familia', 'Categoría padre', 'Archivo', 'Tipo preparación', 'Orden preparación', 'Estado en Ágora', 'Alérgenos')) {
        [void]$grid.Columns.Add($column, $column)
    }
    $grid.Columns[0].FillWeight = 155
    $grid.Columns[4].ReadOnly = $true
    $grid.Columns[7].ReadOnly = $true
    $grid.Columns[7].FillWeight = 145
    $grid.Columns[8].ReadOnly = $true
    $grid.Columns[8].FillWeight = 138
    $technicalColumns = @(3,4,5,6)
    foreach ($index in $technicalColumns) { $grid.Columns[$index].Visible=$false }
    $catalogColumns.Add_Click({
        $showTechnical = !$grid.Columns[3].Visible
        if (!$grid.EndEdit()) { return }
        if (!$showTechnical -and $grid.CurrentCell.ColumnIndex -in $technicalColumns) {
            $grid.CurrentCell=$grid.CurrentRow.Cells[0]
        }
        foreach ($index in $technicalColumns) { $grid.Columns[$index].Visible=$showTechnical }
        $catalogColumns.Text=if ($showTechnical) {'Menos columnas'}else{'Más columnas'}
    })
    $grid.SetBounds(24, 201, 680, 337)
    $findLabel = [Windows.Forms.Label]::new()
    $findLabel.Text = 'Buscar producto'
    $findLabel.SetBounds(24, 159, 126, 28)
    $findLabel.TextAlign = 'MiddleLeft'
    $findProduct = [Windows.Forms.TextBox]::new()
    $findProduct.SetBounds(154, 161, 392, 28)
    $findProduct.AccessibleName = $findLabel.Text
    $findProduct.Anchor = 'Top, Left, Right'
    $findNext = New-CatalogAction 'Buscar siguiente' 558 154 146
    $findNext.Anchor = 'Top, Right'
    $productCard = [Windows.Forms.Panel]::new()
    $productCard.SetBounds(724, 154, 274, 384)
    $productCard.Anchor = 'Top, Bottom, Right'
    $productCard.BackColor = $white
    Set-CatalogRoundedControl $productCard 10
    $productTitle = [Windows.Forms.Label]::new()
    $productTitle.Font = [Drawing.Font]::new('Segoe UI Semibold', 15)
    $productTitle.SetBounds(16, 15, 242, 49)
    $productTitle.AutoEllipsis = $true
    $productTitle.Text = 'Ficha de producto'
    $productDetail = [Windows.Forms.TextBox]::new()
    $productDetail.SetBounds(16, 70, 242, 250)
    $productDetail.Anchor = 'Top, Bottom, Left, Right'
    $productDetail.Multiline = $true
    $productDetail.ReadOnly = $true
    $productDetail.TabStop = $false
    $productDetail.ScrollBars = 'Vertical'
    $productDetail.BorderStyle = 'None'
    $productDetail.BackColor = $white
    $productDetail.ForeColor = $muted
    $productDetail.AccessibleName = 'Información y precios del producto seleccionado'
    $productPrices = New-CatalogAction 'Ver formatos y precios' 16 331 242
    $productPrices.Anchor = 'Bottom, Left, Right'
    $productCard.Controls.AddRange(@($productTitle,$productDetail,$productPrices))
    $grid.Add_CellEndEdit({
        param($sender,$eventArgs)
        if ($eventArgs.ColumnIndex -eq 0 -and $eventArgs.RowIndex -ge 0) {
            $cell = $sender.Rows[$eventArgs.RowIndex].Cells[0]
            $cell.Value = ([string]$cell.Value).Trim().ToUpperInvariant()
        }
    })

    $review = New-Object Windows.Forms.Label
    $review.SetBounds(24, 550, 974, 36)
    Set-CatalogStatusStyle $review
    $review.Anchor = 'Bottom, Left, Right'
    $review.Text = 'Edita las celdas necesarias. En amarillo se muestran las categorías sugeridas.'
    $next = New-Object Windows.Forms.Button
    $next.Text = 'Siguiente  →'
    $next.SetBounds(850, 584, 148, 38)
    $next.Anchor = 'Bottom, Right'
    $next.Enabled = $false
    Set-ButtonStyle $next -Primary

    $back = New-Object Windows.Forms.Button
    $back.Text = '←  Atrás'
    $back.SetBounds(24, 584, 120, 38)
    $back.Anchor = 'Bottom, Left'
    $back.Visible = $false
    Set-ButtonStyle $back

    $addFormat = New-Object Windows.Forms.Button
    $addFormat.Text = 'Añadir formato'
    $addFormat.SetBounds(24, 108, 148, 36)
    $addFormat.Visible = $false
    Set-ButtonStyle $addFormat -Primary

    $removeFormat = New-Object Windows.Forms.Button
    $removeFormat.Text = 'Quitar formato'
    $removeFormat.SetBounds(182, 108, 144, 36)
    $removeFormat.Visible = $false
    Set-ButtonStyle $removeFormat

    $photoPrices = New-CatalogAction 'Precios desde foto…' 336 108 190
    $photoPrices.Visible = $false
    $configureMixers = New-CatalogAction 'Añadidos para Copa y Botella' 792 108 206
    $configureMixers.Anchor = 'Top, Right'
    $configureMixers.Visible = $false
    $configureMixers.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        if (!$server -or !$database -or !$user) {
            $review.Text = 'Completa la conexión a Ágora antes de configurar los añadidos.'
            return
        }
        $password = $fields['Contraseña'].Text
        if (!$password) { $password = Read-CatalogPassword $window }
        if (!$password) { return }
        try {
            $connectionString = New-DatabaseConnectionString $server $database $user $password
            Show-AgoraMixers $window $connectionString "$server / $database"
        } catch {
            [void][Windows.Forms.MessageBox]::Show($window, $_.Exception.GetBaseException().Message, 'Añadidos para Copa y Botella', 'OK', 'Warning')
        }
    })

    $prices = New-CatalogGrid
    $prices.Visible = $false
    [void]$prices.Columns.Add('Producto', 'Producto')
    $prices.Columns[0].FillWeight = 220
    $prices.Columns[0].ReadOnly = $true
    $formatColumn = New-Object Windows.Forms.DataGridViewComboBoxColumn
    $formatColumn.HeaderText = 'Formato de venta'
    $formatColumn.Name = 'Formato'
    $formatColumn.Items.AddRange(@('Por definir', 'Plato único') + @($saleFormatLabels.Keys) + @('Otro'))
    [void]$prices.Columns.Add($formatColumn)
    [void]$prices.Columns.Add('Precio', 'Precio (€)')
    $prices.Columns[2].FillWeight = 65
    $prices.Columns[2].DefaultCellStyle.Alignment = 'MiddleRight'
    [void]$prices.Columns.Add('PrecioTienda', 'Tienda (€) · referencia')
    $prices.Columns[3].ReadOnly = $true
    $prices.Columns[3].Visible = $false
    $prices.Columns[3].DefaultCellStyle.Alignment = 'MiddleRight'

    $categoryPicker = New-Object Windows.Forms.ComboBox
    $categoryPicker.DropDownStyle = 'DropDownList'
    $categoryPicker.AccessibleName = 'Categoría a colorear'
    $categoryPicker.SetBounds(24, 111, 320, 30)
    $categoryPicker.Visible = $false

    $chooseColor = New-Object Windows.Forms.Button
    $chooseColor.Text = 'Elegir color'
    $chooseColor.SetBounds(356, 108, 138, 36)
    $chooseColor.Visible = $false
    Set-ButtonStyle $chooseColor -Primary

    $clearColor = New-Object Windows.Forms.Button
    $clearColor.Text = 'Quitar color'
    $clearColor.SetBounds(504, 108, 128, 36)
    $clearColor.Visible = $false
    Set-ButtonStyle $clearColor

    $publishColor = New-CatalogAction 'Aplicar color en Ágora' 642 108 177
    $colorMore = New-CatalogAction 'Más  ▾' 829 108 100
    $colorMenu = New-Object Windows.Forms.ContextMenuStrip
    $checkColor = $colorMenu.Items.Add('Comprobar color en Ágora')
    $colorMore.ContextMenuStrip = $colorMenu
    $colorMore.Add_Click({ $colorMenu.Show($colorMore, 0, $colorMore.Height) })

    $beverageTools = New-CatalogAction 'Bebidas y notas  ▾' 600 108 182
    $beverageTools.Anchor = 'Top, Right'
    $beverageToolsMenu = New-Object Windows.Forms.ContextMenuStrip
    $beverageTools.ContextMenuStrip = $beverageToolsMenu
    $beverageTools.Add_Click({ $beverageToolsMenu.Show($beverageTools, 0, $beverageTools.Height) })

    $preview = New-CatalogGrid
    $preview.Visible = $false
    $preview.ReadOnly = $true
    foreach ($column in @('Producto', 'Categoría', 'Categoría padre', 'Color')) {
        [void]$preview.Columns.Add($column, $column)
    }
    $preview.Columns[0].FillWeight = 180
    $preview.Columns[3].FillWeight = 65
    $categoryColors = @{}
    $decisions = @{}
    $catalogSource = @{Existing=@(); Names=@{}; HasFile=$false}
    $catalogCenterDrafts = New-Object 'System.Collections.Generic.List[object]'
    $clientPath=if($ClientName){Get-ClientWorkspacePath $fields['Servidor'].Text $fields['Base de datos'].Text $ClientName}
    $label=if($ClientName){$ClientName}elseif($fields['Base de datos'].Text){$fields['Base de datos'].Text}else{'tu local'}
    $draftState = @{ Path = ''; Saved = ''; Groups=@(); Versions=@(); ReviewSource=$false; Client=$ClientName; ClientLabel=$label;
        ClientPath=$clientPath; Documents=@(); Questions=@(); Replies=@(); Approval=$null; LastPublication=$null }
    $localProfilePath=Get-AgoraLocalProfilePath $fields['Servidor'].Text $fields['Base de datos'].Text $label
    $localInvoiceRulePath=Join-Path ([IO.Path]::GetDirectoryName($localProfilePath)) 'reglas-albaranes.json'
    $localProfile=Read-AgoraLocalProfile $localProfilePath $label
    if (!$draftState.ClientPath -and $localProfile.Updated) {
        $draftState.Client=$label
        $draftState.ClientPath=Get-ClientWorkspacePath $fields['Servidor'].Text $fields['Base de datos'].Text $label
    }
    $script:AgoraInternetPhotos=[bool]$localProfile.AutoPhotos
    $touchPreview = New-Object Windows.Forms.Button
    $touchPreview.Text = 'Vista previa TPV'
    $touchPreview.SetBounds(612, 584, 160, 38)
    $touchPreview.Anchor = 'Bottom, Right'
    $touchPreview.Visible = $false
    Set-ButtonStyle $touchPreview
    $touchPreview.Add_Click({ Show-TouchPreview $window $grid $prices $categoryColors })

    $completeDrinks = $beverageToolsMenu.Items.Add('Completar formatos de bebidas…')
    $completeDrinks.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if (!$server -or !$database -or !$user -or !$password) { $review.Text = 'Completa la conexión a Ágora.'; return }
        try {
            $connectionString = New-DatabaseConnectionString $server $database $user $password
            $catalog = @(Read-AgoraCatalog $connectionString -ErrorAction Stop)
            $targets = @(foreach ($item in $catalog) {
                $labels = @(Get-DefaultBeverageFormats $item.Name)
                if (!$labels.Count -or @($item.formats | Where-Object sellable).Count -ne 1) { continue }
                $proposed = @($labels | ForEach-Object { "$($item.Name) · $_" })
                if (@($item.formats | Where-Object { $_.name -in $proposed }).Count) { continue }
                @{ Id=$item.Id; Name=$item.Name; Formats=$labels }
            })
            if (!$targets.Count) { $review.Text = 'No hay bebidas genéricas con un solo formato para completar.'; return }
            $summary = @($targets | ForEach-Object { "$($_.Name) · $($_.Formats.Count) formatos" }) -join "`r`n"
            $message = "¿Completar estos productos en $server / $database?`r`n`r`n$summary`r`n`r`nCada variante heredará el precio actual de su tarifa. El botón del producto abrirá los formatos."
            if ([Windows.Forms.MessageBox]::Show($form,$message,'Completar formatos de bebidas','YesNo','Question','Button2') -ne 'Yes') { return }
            $doc = New-Object Xml.XmlDocument
            $root = $doc.AppendChild($doc.CreateElement('formats'))
            foreach ($target in $targets) {
                foreach ($label in $target.Formats) {
                    $node = $root.AppendChild($doc.CreateElement('item'))
                    $node.SetAttribute('id',[string]$target.Id)
                    $node.SetAttribute('label',$label)
                }
            }
            $audit = Start-AgoraHistory "$server / $database" 'Completar formatos de bebidas' "$($targets.Count) productos" @{ Productos=$targets }
            $count = Invoke-AgoraXmlSql $connectionString 'CompletarFormatosBebidas.sql' $doc.OuterXml
            Complete-AgoraHistory $audit @{ ProductosActualizados=$count }
            $review.Text = "$count bebidas actualizadas. Recarga el catálogo para ver los formatos."
        } catch {
            [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Completar formatos','OK','Warning')
        }
    })
    $spiritFormatOptions = [ordered]@{
        'Solo Copa' = @('Copa')
        'Solo Chupito' = @('Chupito')
        'Solo Botella' = @('Botella')
        'Copa y Botella' = @('Copa','Botella')
        'Chupito y Copa' = @('Chupito','Copa')
        'Chupito y Botella' = @('Chupito','Botella')
        'Chupito, Copa y Botella' = @('Chupito','Copa','Botella')
    }
    $selectSpiritFormats = {
        if ($draftState.UseProfileFormats -and $localProfile.SpiritFormats.Count) {
            foreach ($option in $spiritFormatOptions.Keys) {
                if ($spiritFormatOptions[$option].Count -eq $localProfile.SpiritFormats.Count -and
                    !@($spiritFormatOptions[$option] | Where-Object {$_ -notin $localProfile.SpiritFormats}).Count) {return $option}
            }
        }
        Select-AgoraUserProfile $window @($spiritFormatOptions.Keys) '¿Qué formatos vende este local?'
    }
    $configureSpirits = $beverageToolsMenu.Items.Add('Formatos y refrescos de combinados…')
    $configureSpirits.Add_Click({
        try {
            $server = $serverList.Text.Trim()
            $database = $databaseList.Text.Trim()
            $user = $fields['Usuario'].Text.Trim()
            if (!$server -or !$database -or !$user) { throw 'Completa la conexión a Ágora.' }
            $password = $fields['Contraseña'].Text
            if (!$password) { $password = Read-CatalogPassword $window }
            if (!$password) { return }
            $cs = New-DatabaseConnectionString $server $database $user $password
            $targets = @(Read-AgoraCatalog $cs | Where-Object {
                @($_.categories | Where-Object { $_.name -eq 'COMBINADOS' -or $_.parent -eq 'COMBINADOS' }).Count
            })
            if (!$targets.Count) { throw 'No hay productos en COMBINADOS ni en sus subcategorías.' }
            $selected = @(Select-AgoraOpsRows $window 'Combinados que quieres configurar' $targets -MarkAll)
            if (!$selected.Count) { return }
            $choice = & $selectSpiritFormats
            if (!$choice) { return }
            $labels = $spiritFormatOptions[$choice]
            $hasMixers = 'Copa' -in $labels -or 'Botella' -in $labels
            $mixers = @(if ($hasMixers) {
                (Get-AgoraMixerCandidates $cs).Mixers | Where-Object { $_.ProductId -notin $selected.Id }
            })
            $destination = "$server / $database"
            $message = @("¿Configurar $($selected.Count) combinados en $destination?", $choice,
                'Se conservan los precios existentes. Los nuevos formatos sin precio quedan pendientes.') -join [Environment]::NewLine
            if ('Copa' -in $labels) { $message += [Environment]::NewLine + 'Copa pedirá un refresco.' }
            if ('Botella' -in $labels) { $message += [Environment]::NewLine + 'Botella permitirá elegir de uno a diez refrescos.' }
            if ($mixers.Count) { $message += [Environment]::NewLine + 'Solo Monster suma 1 € por añadido.' }
            elseif ($hasMixers) { $message += [Environment]::NewLine + 'Ágora no tiene refrescos vendibles. Los añadidos quedarán pendientes.' }
            if ([Windows.Forms.MessageBox]::Show($window,$message,'Formatos y refrescos de combinados','YesNo','Question','Button2') -ne 'Yes') { return }
            $request = New-ServiceXml 'spirits' @{}
            foreach ($target in $selected) {
                $node = $request.DocumentElement.AppendChild($request.CreateElement('product'))
                $node.SetAttribute('id',[string]$target.Id)
            }
            $priority = 0
            foreach ($label in $labels) {
                $node = $request.DocumentElement.AppendChild($request.CreateElement('format'))
                $node.SetAttribute('label',$label)
                $node.SetAttribute('priority',[string]$priority)
                $priority++
            }
            $count = Invoke-AgoraXmlSql $cs 'ConfigurarFormatosCombinados.sql' $request.OuterXml
            $formatVerification = Confirm-AgoraPublished {
                $saved = @(Read-AgoraCatalog $cs | Where-Object { $_.Id -in $selected.Id })
                foreach ($target in $selected) {
                    $product = $saved | Where-Object Id -eq $target.Id | Select-Object -First 1
                    $active = @($product.formats | Where-Object sellable | ForEach-Object {
                        Get-MaintenanceSaleFormat ([pscustomobject]@{Product=$product.Name;FormatName=$_.name;Label=$_.label;IsBase=$_.isBase})
                    })
                    if ($active.Count -ne @($labels).Count -or @($labels | Where-Object {$_ -notin $active}).Count) {
                        "$($target.Name) · esperados $($labels -join ', '), leídos $($active -join ', ')"
                    }
                }
            }
            $review.Text = "$count combinados con formatos configurados. $formatVerification."
            if ($hasMixers) { $review.Text += ' Añadidos pendientes.' }
            if (!$mixers.Count) { return }
            $configured = Get-AgoraMixerCandidates $cs
            $cups = @(if ('Copa' -in $labels) { $configured.Cups | Where-Object { $_.ProductId -in $selected.Id } })
            $bottles = @(if ('Botella' -in $labels) { $configured.Bottles | Where-Object { $_.ProductId -in $selected.Id } })
            if ('Botella' -in $labels -and $bottles.Count -ne $selected.Count) { throw 'Se guardaron los formatos, pero faltan botellas para completar los añadidos.' }
            if ('Copa' -in $labels -and $cups.Count -ne $selected.Count) { throw 'Se guardaron los formatos, pero faltan copas para completar los añadidos.' }
            $audit = Start-AgoraHistory $destination 'Añadidos para Copa y Botella' ((@($cups.Product; $bottles.Product) | Sort-Object -Unique) -join ', ') @{ Opciones=@($mixers.Name); Obligatorio=$true }
            $confirmation = Save-AgoraMixerGroups $cs $cups $mixers $true $bottles
            Complete-AgoraHistory $audit $confirmation
            $review.Text = "$count combinados. Formatos · $formatVerification. Refrescos · $($confirmation.Verification)"
        } catch {
            [void][Windows.Forms.MessageBox]::Show($window,$_.Exception.GetBaseException().Message,'Formatos y refrescos de combinados','OK','Warning')
        }
    })
    $organizeSpirits = $beverageToolsMenu.Items.Add('Organizar combinados…')
    $organizeSpirits.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if (!$server -or !$database -or !$user -or !$password) { $review.Text = 'Completa la conexión a Ágora.'; return }
        try {
            $cs = New-DatabaseConnectionString $server $database $user $password
            $targets = @(foreach ($item in @(Read-AgoraCatalog $cs)) {
                if (!@($item.categories | Where-Object name -eq 'COMBINADOS').Count) { continue }
                $one = @($item.formats | Where-Object sellable)
                if (!$one.Count) { continue }
                $kind = Get-SpiritSubcategory $item.Name 'COMBINADOS'
                if ($kind) { @{Id=$item.Id;Name=$item.Name;Category=$kind} }
            })

            $list = @($targets | ForEach-Object { "$($_.Name) → $($_.Category)" }) -join "`r`n"
            $message = "Se crearán las subcategorías de COMBINADOS que falten.`r`n$list`r`n`r`nPuedes elegir los formatos después en «Formatos y refrescos de combinados»."
            if ([Windows.Forms.MessageBox]::Show($form,$message,'Organizar combinados','YesNo','Question','Button2') -ne 'Yes') { return }
            $doc = New-Object Xml.XmlDocument
            $root = $doc.AppendChild($doc.CreateElement('formats'))
            $root.SetAttribute('organize','1')
            foreach ($target in $targets) {
                $move = $root.AppendChild($doc.CreateElement('move'))
                $move.SetAttribute('id',[string]$target.Id)
                $move.SetAttribute('category',$target.Category)
            }
            $count = Invoke-AgoraXmlSql $cs 'CompletarFormatosBebidas.sql' $doc.OuterXml
            $review.Text = "Subcategorías de COMBINADOS preparadas. $count productos movidos. Recarga el TPV."
        } catch { [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Organizar combinados','OK','Warning') }
    })
    $suggestSpirits = $beverageToolsMenu.Items.Add('Añadir combinados habituales…')
    $suggestSpirits.Add_Click({
        try {
            $draft = & $getDraft
            $server = $serverList.Text.Trim()
            $database = $databaseList.Text.Trim()
            $user = $fields['Usuario'].Text.Trim()
            $password = $fields['Contraseña'].Text
            $checkedAgora = [bool]($server -and $database -and $user -and $password)
            $remote = if ($checkedAgora) {
                $window.UseWaitCursor = $true
                try { @(Read-AgoraCatalog (New-DatabaseConnectionString $server $database $user $password)) }
                finally { $window.UseWaitCursor = $false }
            }
            $suggestions = @(Get-MissingSpiritSuggestions (@($draft.Products) + @($catalogSource.Existing)) $remote)
            if (!$suggestions.Count) { $review.Text = 'Todos los tipos de la selección habitual ya tienen productos.'; return }
            $choice = & $selectSpiritFormats
            if (!$choice) { return }
            $labels = $spiritFormatOptions[$choice]
            $list = ($suggestions | Group-Object Category | ForEach-Object { "$($_.Name): $($_.Group.Name -join ', ')" }) -join "`r`n"
            $scope = if ($checkedAgora) { 'Se han comprobado la carta y Ágora.' } else { 'Se ha comprobado la carta. Compara con Ágora antes de publicar.' }
            $message = "¿Añadir estos productos a la carta?`r`n`r`n$list`r`n`r`nFormatos: $($labels -join ', '). $scope Los precios quedan pendientes."
            if ([Windows.Forms.MessageBox]::Show($window,$message,'Añadir combinados habituales','YesNo','Question','Button2') -ne 'Yes') { return }
            foreach ($suggestion in $suggestions) {
                $index = $grid.Rows.Add(@($suggestion.Name,$suggestion.Category,$suggestion.Category,$suggestion.Parent,'Combinados habituales','BEBIDAS','BEBIDAS'))
                $row = $grid.Rows[$index]
                $row.Tag = [pscustomobject]@{ Precios=@(); CategoriaSugerida=$true; SpiritFormats=$labels }
                $row.Cells[7].Value = if ($checkedAgora) { 'Nuevo' } else { 'Por comprobar' }
                $catalogSource.Names[$suggestion.Name] = $true
                Set-CatalogAllergenStatus $row
            }
            $summary.Text = "$($grid.Rows.Count) productos en la carta"
            $next.Enabled = $true
            & $syncPrices
            & $showCatalogStep 2
            $review.Text = "$($suggestions.Count) combinados añadidos a la carta. Revisa los formatos y completa los precios."
        } catch { $review.Text = $_.Exception.GetBaseException().Message }
    })
    [void]$beverageToolsMenu.Items.Add((New-Object Windows.Forms.ToolStripSeparator))
    $prepareBreakfast = $beverageToolsMenu.Items.Add('Panes y extras de desayunos existentes…')
    $prepareBreakfast.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if (!$server -or !$database -or !$user -or !$password) { $review.Text = 'Completa la conexión a Ágora.'; return }
        try {
            $cs = New-DatabaseConnectionString $server $database $user $password
            $targets = @(foreach ($item in @(Read-AgoraCatalog $cs)) {
                $group = $item.categories | Where-Object name -match '^desayunos?$' | Select-Object -First 1
                if (!$group -and $item.family -notmatch '^desayunos?$') { continue }
                if (!@($item.formats | Where-Object sellable).Count) { continue }
                if ((Get-DefaultDishOptions $item.Name '' 'Desayunos').Breakfast) { $item }
            })
            if (!$targets.Count) { $review.Text = 'No hay tostadas ni molletes vendibles en Desayunos.'; return }
            $names = $targets.Name -join ', '
            $message = "¿Activar las notas de pan y los añadidos en los formatos de estos productos en $database?`r`n`r`n$names"
            if ([Windows.Forms.MessageBox]::Show($form,$message,'Panes y extras de desayuno','YesNo','Question','Button2') -ne 'Yes') { return }
            $inputRows = @(foreach ($item in $targets) {
                [pscustomobject]@{Cells=@([pscustomobject]@{Value=$item.Name},[pscustomobject]@{Value='Desayunos'});Tag=@{}}
            })
            $records = @($targets | ForEach-Object { [pscustomobject]@{Name=$_.Name;ProductId=$_.Id} })
            $result = @(Publish-ImportedDishOptions $cs $records $inputRows)
            $count = @($result | Where-Object Status -eq 'Personalización').Count
            $review.Text = "$count desayunos configurados. Recarga el TPV y elige Media o Entera."
            Show-AgoraImportResult $form $result $review.Text 'Panes y extras de desayuno'
        } catch { [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Panes y extras de desayuno','OK','Warning') }
    })
    $prepareCoffee = $beverageToolsMenu.Items.Add('Notas de cafés, descafeinados e infusiones…')
    $prepareCoffee.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if (!$server -or !$database -or !$user -or !$password) { $review.Text = 'Completa la conexión a Ágora.'; return }
        $message = "¿Configurar las notas de leche y hielo para cafés, descafeinados, carajillos e infusiones en $database?"
        if ([Windows.Forms.MessageBox]::Show($form,$message,'Notas de preparación','YesNo','Question','Button2') -ne 'Yes') { return }
        try {
            $cs = New-DatabaseConnectionString $server $database $user $password
            $count = Set-AgoraCoffeeNotes $cs
            $review.Text = if ($count) { "Notas de preparación activadas para $count productos de café e infusiones." } else { 'No hay productos de café vendibles.' }
        } catch { [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Notas de preparación','OK','Warning') }
    })
    $prepareCarajillo = $beverageToolsMenu.Items.Add('Notas y licor del carajillo…')
    $prepareCarajillo.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if (!$server -or !$database -or !$user -or !$password) { $review.Text = 'Completa la conexión a Ágora.'; return }
        $message = "¿Configurar las notas de preparación y la elección de BAILEYS, COÑAC o WHISKY para el carajillo de $database? Se elegirá un licor sin suplemento."
        if ([Windows.Forms.MessageBox]::Show($form,$message,'Añadidos de CARAJILLO','YesNo','Question','Button2') -ne 'Yes') { return }
        try {
            $cs = New-DatabaseConnectionString $server $database $user $password
            $count = Set-AgoraCarajilloAddins $cs
            if ($count) {
                $carajillos=@(Read-AgoraJson $cs "SELECT DISTINCT p.Id FROM dbo.Product p JOIN dbo.SaleFormat f ON f.ProductId=p.Id JOIN dbo.AddinRole r ON r.SaleFormatId=f.Id WHERE p.DeletionDate IS NULL AND f.DeletionDate IS NULL AND r.Name=N'Licor del carajillo' FOR JSON PATH;")
                if ($carajillos.Count) { [void](Set-AgoraCoffeeNotes $cs $carajillos.Id) }
            }
            $review.Text = if ($count) { "$count formatos CARAJILLO con elección de licor. Recarga el TPV." }
                else { 'No hay formatos CARAJILLO vendibles.' }
        } catch { [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Añadidos de CARAJILLO','OK','Warning') }
    })
    $prepareImport = $colorMenu.Items.Add('Preparar Excel…')
    $prepareImport.Add_Click({
        $confirm = [Windows.Forms.MessageBox]::Show($window,
            "¿Preparar un Excel de prueba con el producto seleccionado?`r`n`r`nSí: producto seleccionado. No: catálogo completo.",
            'Preparar importación para Ágora', 'YesNoCancel', 'Question')
        if ($confirm -eq 'Cancel') { return }
        $products = if ($confirm -eq 'Yes') { @($preview.CurrentRow.Tag.Product) } else { @($grid.Rows) }
        try {
            Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction Stop
            $center = [Microsoft.VisualBasic.Interaction]::InputBox('Nombre exacto del centro de venta en Ágora, por ejemplo Barra.', 'Centro de venta').Trim()
            if (!$center) { return }
            $rows = @(New-AgoraWorkbookRows @($products | Where-Object { $_ }) $prices.Rows $categoryColors $center 10D)
            $save = New-Object Windows.Forms.SaveFileDialog
            $save.Filter = 'Libro de Excel|*.xlsx'
            $save.FileName = if ($confirm -eq 'Yes') { 'Agora-prueba.xlsx' } else { 'Agora-catalogo.xlsx' }
            try {
                if ($save.ShowDialog($window) -eq 'OK') {
                    Save-AgoraWorkbook $save.FileName $rows
                    [void][Windows.Forms.MessageBox]::Show($window,
                        'Se guardó el Excel para la prueba de importación. La base de datos aún no se ha modificado.',
                        'Archivo preparado', 'OK', 'Information')
                }
            } finally { $save.Dispose() }
        } catch {
            [void][Windows.Forms.MessageBox]::Show($window, $_.Exception.GetBaseException().Message, 'Preparar importación', 'OK', 'Warning')
        }
    })
    $directImport = New-Object Windows.Forms.Button
    $directImport.Text = 'Importar en Ágora'
    $directImport.SetBounds(782, 584, 216, 38)
    $directImport.Anchor = 'Bottom, Right'
    $directImport.Visible = $false
    Set-ButtonStyle $directImport -Primary
    $directImport.Add_Click({
        try {
            $currentServer=$serverList.Text.Trim()
            $currentBase=$databaseList.Text.Trim()
            $targets=@(& $readInstallations | Where-Object { $_.Server -ne $currentServer -or $_.Database -ne $currentBase })
            $labels=@("Actual · $currentServer / $currentBase")+@(foreach($site in $targets){"$($site.Name) · $($site.Server) / $($site.Database)"})+@("Otro local · IP o nombre de servidor")
            $chosen=Select-AgoraUserProfile $window $labels 'Importar en Ágora · Elige el local'
            if (!$chosen) { return }
            $index=[array]::IndexOf($labels,$chosen)
            if ($index -lt 0) { throw 'Destino desconocido.' }
            if ($index -gt 0) {
                if ($index -eq $labels.Count-1) {
                    $address=[Microsoft.VisualBasic.Interaction]::InputBox('IP o nombre del servidor Ágora en la red local (ej. 192.168.1.25 o EQUIPO\AGORA).','Conectar con otro local').Trim()
                    if (!$address) { return }
                    $baseName=[Microsoft.VisualBasic.Interaction]::InputBox('Base de datos de Ágora','Base de destino','igtpos').Trim()
                    if (!$baseName) { return }
                    $account=[Microsoft.VisualBasic.Interaction]::InputBox('Usuario SQL de la instalación','Usuario','sa').Trim()
                    if (!$account) { return }
                    $site=[pscustomobject]@{Name=$address;Server=$address;Database=$baseName;User=$account}
                    $chosen="$address / $baseName"
                } else { $site=$targets[$index-1] }
                Assert-AgoraPrivateServer $site.Server
                $key=Read-CatalogPassword $window "$($site.Name) · Clave de $($site.User)"
                if (!$key) { return }
                $targetString=New-DatabaseConnectionString $site.Server $site.Database $site.User $key
                $key=$null
                try { $identity=Get-AgoraTargetIdentity $targetString $site.Database }
                catch {
                    if ($_.Exception.GetBaseException().Message -notmatch 'certific|SSL Provider') { throw }
                    if ([Windows.Forms.MessageBox]::Show($window,"El servidor $($site.Server) no presenta un certificado de confianza. Si has comprobado que es el equipo del local, ¿aceptas su certificado para esta sesión?",'Certificado de Ágora','YesNo','Warning','Button2') -ne 'Yes') { return }
                    $builder=[Data.Odbc.OdbcConnectionStringBuilder]::new($targetString)
                    $script:TrustedAgoraLan=@{} 
                    $script:TrustedAgoraLan[[string]$builder['Server']]=$true
                    $builder['TrustServerCertificate']='Yes'
                    $targetString=$builder.ConnectionString
                    $identity=Get-AgoraTargetIdentity $targetString $site.Database
                }
                $publication=& $makeBatchTemplate @{Connection=$targetString;Destination=$chosen}
                if (!$publication) { return }
                $report=Show-AgoraBatchReview $window $targetString $publication.Template "$chosen · $identity" -PassThru -TargetIdentity $identity
                if ($report.Attempted) {
                    $verified=@($report.Results | Where-Object Result -like 'Verificado en Ágora*').Count
                    $review.Text="$chosen · $verified verificados · Copia en destino: $($report.Backup)"
                } else { $review.Text="$chosen · Sin publicar." }
                return
            }
        } catch { $review.Text="Importación detenida · $($_.Exception.GetBaseException().Message)"; return }
        $productRow = $preview.CurrentRow.Tag.Product
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if (!$productRow -or !$server -or !$database -or !$user -or !$password) {
            $review.Text = 'Selecciona un producto. Si falta la contraseña, introdúcela en la ventana de conexión antes de abrir el catálogo.'
            return
        }
        if (@($prices.Rows | Where-Object {$_.Cells[2].Tag.Count}).Count) {
            $publishBatchItem.PerformClick()
            return
        }
        $missingPrices = @($prices.Rows | Where-Object { !([string]$_.Cells[2].Value).Trim() })
        $warning = if ($missingPrices.Count) {
            $examples = @($missingPrices | Select-Object -First 5 | ForEach-Object { [string]$_.Cells[0].Value } | Sort-Object -Unique) -join ', '
            "`r`n`r`nAviso: $($missingPrices.Count) formatos del catálogo tienen precio pendiente. Ejemplos: $examples."
        } else { '' }
        $answer = [Windows.Forms.MessageBox]::Show($window,
            "Destino: $server / $database.`r`n`r`nSí: importar los $($grid.Rows.Count) productos del catálogo.`r`nNo: importar solo «$($productRow.Cells[0].Value)».`r`nCancelar: salir.`r`n`r`nEn los productos existentes se completarán los campos de preparación vacíos.$warning",
            'Importar en Ágora', 'YesNoCancel', 'Question', 'Button3')
        if ($answer -eq 'Cancel') { return }
        $products = if ($answer -eq 'Yes') { @($grid.Rows) } else { @($productRow) }
        $connection = $null
        try {
            $window.UseWaitCursor = $true
            $connectionString = New-DatabaseConnectionString $server $database $user $password
            $connection = New-Object System.Data.Odbc.OdbcConnection($connectionString)
            $connection.ConnectionTimeout = 5
            $connection.Open()
            $schema = Get-AgoraImportSchemaCheck $connection
            if (!$schema.Compatible) {
                $actualVersion = if ($schema.Version) { $schema.Version } else { 'no registrada' }
                $review.Text = "Importación detenida · esquema $actualVersion"
                $window.UseWaitCursor = $false
                $message = "Base: $server / $database.`r`nEsquema detectado: $actualVersion.`r`nEsquemas verificados: 873.0.0 y 910.0.0.`r`n`r`n¿Guardar el esquema para comprobar la compatibilidad?"
                if ([Windows.Forms.MessageBox]::Show($window,$message,'Compatibilidad de Ágora','YesNo','Warning','Button2') -eq 'Yes') {
                    if (Export-AgoraSchemaFile $window $connectionString $database) {
                        $review.Text = 'Esquema exportado. El catálogo sigue disponible para revisión.'
                    }
                }
                return
            }
            $names = @($products | ForEach-Object { ([string]$_.Cells[0].Value).Trim() })
            $remote = @(Read-AgoraCatalog $connectionString -ErrorAction Stop)
            $remoteNames = Get-AgoraImportNames $remote
            $before = @($remote | Where-Object { $_.Name -in $names })
            $allergenIndex = @(Read-AgoraJson $connectionString 'SELECT Id, Name FROM dbo.Allergen ORDER BY Id FOR JSON PATH;') |
                Group-Object -Property { Get-CatalogNameKey ([string]$_.Name) } -AsHashTable
            $draftSnapshot = & $getDraft
            $history = Start-AgoraHistory "$server / $database" 'Importar catálogo' "$($products.Count) productos" @{
                Before = $before
                Requested = @($draftSnapshot.Products | Where-Object { $_.Name -in $names } | Select-Object Name, Category, Family, Parent, PreparationType, PreparationOrder, Prices, Color)
                Scope = 'Precios de productos nuevos en las tarifas activas.'
            }
            $results = @(Invoke-AgoraCatalogImport $connection @($products) $prices.Rows $categoryColors $review $decisions "$server / $database" $remoteNames $allergenIndex)
            Complete-AgoraHistory $history $results
            $imported = @($results | Where-Object Status -eq 'Importado').Count
            $existing = @($results | Where-Object Status -eq 'Existente').Count
            $expanded = @($results | Where-Object Status -eq 'Formatos añadidos').Count
            $prepared = @($results | Where-Object Status -eq 'Preparación completada').Count
            $failed = @($results | Where-Object Status -eq 'Error').Count
            $pending = @($products).Count - $results.Count
            $review.Text = "$imported altas · $prepared con preparación completada · $expanded con formatos añadidos · $existing existentes · $failed con error · $pending pendientes"
            $window.UseWaitCursor = $false
            $account = try {
                if ($failed -or $pending) { 'Alta automática pendiente hasta completar una importación sin errores.' }
                elseif (Initialize-AgoraGlobaltec $window $connection) { Get-AgoraGlobaltecStatus $connection }
                else { 'Alta de Globaltec cancelada. Los productos ya se guardaron.' }
            } catch {
                "Los productos ya se guardaron. No se pudo completar el alta de Globaltec: $($_.Exception.GetBaseException().Message)"
            }
            $newProducts = @($results | Where-Object Status -eq 'Importado')
            if ($script:AgoraInternetPhotos) {
                foreach ($newProduct in $newProducts) {
                    $review.Text="Buscando foto · $($newProduct.Name)"
                    $review.Refresh()
                    $photoResult=Add-AgoraAutomaticInternetPhoto $connectionString "$server / $database" $newProduct.ProductId $newProduct.Name
                    $results += [pscustomobject]@{Status='Imagen de TPV';Name=$newProduct.Name;Detail=$photoResult}
                }
            }
            try {
                $results += @(Publish-ImportedDishOptions $connectionString $newProducts $products)
            } catch {
                $results += [PSCustomObject]@{Status='Personalización pendiente';Name='Platos';Detail=$_.Exception.GetBaseException().Message}
            }
            if ($localProfile.MixerPolicy -ne 'Desactivado' -and @($products | Where-Object { $_.Cells[3].Value -eq 'COMBINADOS' }).Count -and $newProducts.Count) {
                try {
                    $candidates = Get-AgoraMixerCandidates $connectionString
                    $newCups = @($candidates.Cups | Where-Object { $_.ProductId -in $newProducts.ProductId })
                    $newBottles = @($candidates.Bottles | Where-Object { $_.ProductId -in $newProducts.ProductId })
                    $mixers = @($candidates.Mixers | Where-Object { $_.ProductId -notin @($newCups.ProductId; $newBottles.ProductId) })
                    if (($newCups.Count -or $newBottles.Count) -and $mixers.Count -and $localProfile.MixerPolicy -eq 'Preguntar') {
                        $mixers=@(Select-AgoraOpsRows $window 'Refrescos para los nuevos combinados' $mixers -MarkAll)
                    }
                    if (($newCups.Count -or $newBottles.Count) -and $mixers.Count) {
                        $mixerHistory = Start-AgoraHistory "$server / $database" 'Añadidos para Copa y Botella' ((@($newCups.Product; $newBottles.Product) | Sort-Object -Unique) -join ', ') @{ Opciones = @($mixers.Name); Obligatorio = $true }
                        $mixerResult = Save-AgoraMixerGroups $connectionString $newCups $mixers $true $newBottles
                        Complete-AgoraHistory $mixerHistory $mixerResult
                        $results += [PSCustomObject]@{ Status='Añadidos'; Name='COPA'; Detail="$($newCups.Count) copas y $($newBottles.Count) botellas con selección de refrescos. $($mixerResult.Verification)" }
                    } elseif ($newCups.Count -or $newBottles.Count) {
                        $results += [PSCustomObject]@{ Status='Añadidos pendientes'; Name='COPA'; Detail='No hay refrescos vendibles en Ágora.' }
                    }
                } catch {
                    $results += [PSCustomObject]@{ Status='Añadidos pendientes'; Name='COPA'; Detail=$_.Exception.GetBaseException().Message }
                }
            }
            $importedIds = @($results | Where-Object {
                $_.Status -eq 'Importado' -and $_.ProductId
            } | ForEach-Object ProductId)
            if ($importedIds.Count) {
                try {
                    $count = Set-AgoraCarajilloAddins $connectionString $importedIds
                    if ($count) { $results += [PSCustomObject]@{ Status='Añadidos'; Name='CARAJILLO'; Detail='BAILEYS, COÑAC y WHISKY' } }
                } catch {
                    $results += [PSCustomObject]@{ Status='Añadidos pendientes'; Name='CARAJILLO'; Detail=$_.Exception.GetBaseException().Message }
                }
            }
            if ($importedIds.Count) {
                try {
                    $count = Set-AgoraCoffeeNotes $connectionString $importedIds
                    if ($count) { $results += [PSCustomObject]@{ Status='Notas de preparación'; Name='CAFÉS E INFUSIONES'; Detail="$count productos configurados" } }
                } catch {
                    $results += [PSCustomObject]@{ Status='Notas pendientes'; Name='CAFÉS E INFUSIONES'; Detail=$_.Exception.GetBaseException().Message }
                }
            }
            $results += [PSCustomObject]@{ Status = 'Usuario de Ágora'; Name = 'globaltec'; Detail = $account }
            $window.UseWaitCursor = $false
            Show-AgoraImportResult $window $results $review.Text
        } catch {
            [void][Windows.Forms.MessageBox]::Show($window, $_.Exception.GetBaseException().Message, 'Importar en Ágora', 'OK', 'Warning')
        } finally {
            if ($connection) { $connection.Dispose() }
            $window.UseWaitCursor = $false
        }
    })
    $window.Controls.AddRange(@($open, $summary, $catalogColumns, $allergens, $grid, $findLabel, $findProduct, $findNext, $productCard, $review, $next, $back, $addFormat, $removeFormat, $beverageTools, $configureMixers, $photoPrices, $prices,
        $categoryPicker, $chooseColor, $clearColor, $publishColor, $colorMore, $preview, $touchPreview, $directImport))
    Add-WindowHeader $window 'Catálogo de productos' ''
    $header = $window.Controls[$window.Controls.Count - 1]
    $header.Controls[1].Visible = $false
    $stepButtons = @()
    $stepLeft = 24
    foreach ($caption in @('1. Productos', '2. Precios', '3. Colores')) {
        $stepButton = New-CatalogAction $caption $stepLeft 48 116
        $stepButton.Height = 31
        $stepButton.Tag = $stepButtons.Count + 1
        $stepButtons += $stepButton
        $header.Controls.Add($stepButton)
        $stepLeft += 124
    }
    $findCatalogProduct = {
        param([bool]$Next)
        $query = $findProduct.Text.Trim()
        if (!$query -or !$grid.Rows.Count) { return }
        $key = Get-CatalogNameKey $query
        if (!$key) { return }
        $start = if ($Next -and $grid.CurrentRow) { $grid.CurrentRow.Index + 1 } else { 0 }
        for ($offset=0; $offset -lt $grid.Rows.Count; $offset++) {
            $row = $grid.Rows[($start + $offset) % $grid.Rows.Count]
            if ($row.Visible -and (Get-CatalogNameKey ([string]$row.Cells[0].Value)).Contains($key)) {
                if ($grid.EndEdit()) { $grid.CurrentCell = $row.Cells[0] }
                return
            }
        }
        $review.Text = "No se encontró «$query» en el catálogo cargado."
    }
    $findProduct.Add_TextChanged({ & $findCatalogProduct $false })
    $findProduct.Add_KeyDown({
        param($sender,$eventArgs)
        if ($eventArgs.KeyCode -eq 'Enter') { $eventArgs.SuppressKeyPress=$true; & $findCatalogProduct $true }
    })
    $findNext.Add_Click({ & $findCatalogProduct $true })
    $refreshProductCard = {
        $selected = $grid.CurrentRow
        $productPrices.Enabled = $null -ne $selected
        if (!$selected) {
            $productTitle.Text = 'Ficha de producto'
            $productDetail.Text = 'Selecciona un producto para ver sus datos.'
            return
        }
        $productTitle.Text = [string]$selected.Cells[0].Value
        $group = Get-CatalogGroup $selected
        $metadata = @($group.Label, [string]$selected.Cells[7].Value, "Alérgenos · $($selected.Cells[8].Value)")
        $formats = @(foreach ($variant in $prices.Rows) {
            if ($variant.Tag -ne $selected) { continue }
            $value = if ([string]$variant.Cells[2].Value) { "$($variant.Cells[2].Value) €" } else { 'Precio pendiente' }
            "$($variant.Cells[1].Value) · $value"
            foreach ($rate in $variant.Cells[2].Tag) {
                if ($rate.Name) {
                    $rateValue=if ([string]$rate.Price) { "$($rate.Price) €" } else { 'Precio pendiente' }
                    "    $($rate.Name) · $rateValue"
                }
            }
        })
        if ($formats.Count) { $metadata += @('', 'Formatos y precios') + $formats }
        $productDetail.Lines = [string[]]$metadata
        $productDetail.SelectionLength=0
    }
    $grid.Add_CurrentCellChanged($refreshProductCard)
    $grid.Add_CellValueChanged($refreshProductCard)
    $productPrices.Add_Click({
        $selected = $grid.CurrentRow
        if (!$selected) { return }
        $stepButtons[1].PerformClick()
        foreach ($variant in $prices.Rows) {
            if ($variant.Tag -eq $selected -and $variant.Visible) { $prices.CurrentCell=$variant.Cells[1]; break }
        }
    })
    $compare = New-CatalogAction 'Comparar con Ágora' 672 15 165
    $catalogMenuButton = New-CatalogAction 'Acciones  ▾' 848 15 150 -Primary
    foreach ($action in @($compare, $catalogMenuButton)) {
        $action.Anchor = 'Top, Right'
        $header.Controls.Add($action)
        $action.BringToFront()
    }
    Set-WorkspaceHeader $header
    $catalogMenu = New-Object Windows.Forms.ContextMenuStrip
    $searchMenu = $catalogMenu.Items.Add('Buscar')
    $filesMenu = $catalogMenu.Items.Add('Archivos y versiones')
    $organizeMenu = $catalogMenu.Items.Add('Organizar catálogo')
    $editMenu = $catalogMenu.Items.Add('Precios y añadidos')
    $publishMenu = $catalogMenu.Items.Add('Revisar y publicar')
    $exportMenu = $catalogMenu.Items.Add('Exportar')
    $saveDraftItem = $filesMenu.DropDownItems.Add('Guardar borrador…')
    $installationAssistantItem=$filesMenu.DropDownItems.Add('Asistente de instalación…')
    $openDraftItem = $filesMenu.DropDownItems.Add('Abrir borrador…')
    $searchLoadedItem = $searchMenu.DropDownItems.Add('Buscar en el catálogo cargado')
    $searchLoadedItem.Add_Click({
        if ($next.Tag -ne 1) { $stepButtons[0].PerformClick() }
        [void]$findProduct.Focus()
        $findProduct.SelectAll()
    })
    $searchCatalogItem = $searchMenu.DropDownItems.Add('Buscar productos en Ágora…')
    $invoiceRuleItem = $organizeMenu.DropDownItems.Add('Guardar equivalencia de albarán…')
    $organizeBeverages=$organizeMenu.DropDownItems.Add('Crear subcategorías de Bebidas en Ágora…')
    $organizeCoffee=$organizeMenu.DropDownItems.Add('Separar café normal y descafeinados…')
    $organizeCoffee.Add_Click({
        try {
            $info=& $batchConnection
            if (!$info) { return }
            $result=Set-AgoraBeverageCategories $window $info.Connection $info.Destination -Section 'CAFÉS'
            if ($result) { $review.Text=$result }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $organizeBeverages.Add_Click({
        try {
            $info=& $batchConnection
            if (!$info) { return }
            $result=Set-AgoraBeverageCategories $window $info.Connection $info.Destination
            if ($result) { $review.Text=$result }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $orderMenu=$organizeMenu.DropDownItems.Add('Orden alfabético en Ágora')
    foreach($option in @(@('Ordenar familias y categorías','root'),@('Ordenar productos en categoría','category'),@('Ordenar productos en familia','family'))){
        $orderItem=$orderMenu.DropDownItems.Add($option[0])
        $orderItem.Tag=$option[1]
        $orderItem.Add_Click({
            param($sender,$eventArgs)
            try{
                $info=& $batchConnection
                if(!$info){return}
                $result=Set-AgoraCatalogAlphabeticalOrder $window $info.Connection $info.Destination $sender.Tag
                if($result){$review.Text=$result}
            }catch{$review.Text=$_.Exception.GetBaseException().Message}
        })
    }
    $autoInternetPhotos=$searchMenu.DropDownItems.Add('Buscar fotos en Internet al importar')
    $autoInternetPhotos.CheckOnClick=$true
    $autoInternetPhotos.Checked=$script:AgoraInternetPhotos
    $autoInternetPhotos.Add_CheckedChanged({
        $script:AgoraInternetPhotos=$autoInternetPhotos.Checked
        $localProfile.AutoPhotos=$autoInternetPhotos.Checked
        Save-AgoraLocalProfile $localProfilePath $localProfile
        $review.Text=if ($autoInternetPhotos.Checked) {'Se buscarán fotos en Wikimedia Commons para las nuevas altas.'} else {'Búsqueda automática de fotos desactivada.'}
    })
    $manualInternetPhoto=$searchMenu.DropDownItems.Add('Buscar foto del producto seleccionado…')
    $batchInternetPhotos=$searchMenu.DropDownItems.Add('Buscar e importar fotos de varios productos…')
    $batchInternetPhotos.Add_Click({
        try {
            $info=& $batchConnection
            if (!$info) { return }
            $productsWithIds=@(Read-AgoraCatalog $info.Connection | Sort-Object Name,Id)
            if (!$productsWithIds.Count) { throw 'Ágora no tiene productos activos para buscar fotos.' }
            Show-AgoraInternetPhotoBatch $window $info.Connection $info.Destination $productsWithIds
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $manualInternetPhoto.Add_Click({
        try {
            if (!$grid.EndEdit() -or !$grid.CurrentRow) { return }
            $name=[string]$grid.CurrentRow.Cells[0].Value
            $info=& $batchConnection
            if (!$info) { return }
            $found=@(Read-AgoraCatalog $info.Connection | Where-Object Name -eq $name)
            if ($found.Count -ne 1) { throw 'El producto debe estar publicado en Ágora con un nombre único.' }
            $result=Show-AgoraInternetPhotoPicker $window $info.Connection $info.Destination $found[0]
            if ($result) { $review.Text=$result }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $publishBatchItem = $publishMenu.DropDownItems.Add('Revisar y publicar carta…')
    $saveBatchItem = $filesMenu.DropDownItems.Add('Guardar plantilla de carta…')
    $invoiceRuleItem.Add_Click({
        try {
            $selectedRow=$grid.CurrentRow
            $result=Set-AgoraInvoiceRule $window $selectedRow $localInvoiceRulePath
            if ($result) {
                if ($selectedRow.Tag.InvoiceDescription) {
                    foreach($variant in @($prices.Rows | Where-Object Tag -eq $selectedRow)) { $variant.Cells[0].Value=$selectedRow.Cells[0].Value }
                }
                $review.Text=$result
            }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $batchConnection={
        $hostName=$fields['Servidor'].Text.Trim()
        $baseName=$fields['Base de datos'].Text.Trim()
        $accountName=$fields['Usuario'].Text.Trim()
        if (!$hostName -or !$baseName -or !$accountName) { throw 'Completa la conexión a Ágora.' }
        $secret=$fields['Contraseña'].Text
        if (!$secret) { $secret=Read-CatalogPassword $window }
        if ($secret) { @{Connection=(New-DatabaseConnectionString $hostName $baseName $accountName $secret);Destination="$hostName / $baseName"} }
    }
    $stageAddinsItem = $editMenu.DropDownItems.Add('Preparar añadidos del producto seleccionado…')
    $stageAddinsItem.Add_Click({
        try {
            if (!$grid.EndEdit() -or !$prices.EndEdit() -or !$grid.CurrentRow) { return }
            $draft=& $getDraft
            $item=$draft.Products | Where-Object Name -eq $grid.CurrentRow.Cells[0].Value | Select-Object -First 1
            if (!$item) { return }
            $connectionInfo=& $batchConnection
            if (!$connectionInfo) { return }
            $group=New-AgoraBatchAddinGroup $window $connectionInfo.Connection $item
            if (!$group) { return }
            $draftState.Groups=@($draftState.Groups | Where-Object {
                $_.Product -ne $group.Product -or $_.FormatName -ne $group.FormatName -or $_.Name -ne $group.Name
            })+@($group)
            $review.Text="Añadidos preparados para $($group.Product). Publícalos desde «Revisar y publicar carta»."
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $makeBatchTemplate={
        param($TargetConnection)
        if (!$grid.EndEdit() -or !$prices.EndEdit()) { return }
        $draft=& $getDraft
        if (!$draft.Products.Count) { throw 'Carga los productos de la carta antes de continuar.' }
        if (@($draft.Products | Group-Object Name | Where-Object Count -gt 1).Count) { throw 'Corrige los nombres repetidos en la carta.' }
        $connectionInfo=if ($TargetConnection) { $TargetConnection } else { & $batchConnection }
        if (!$connectionInfo) { return }
        $names=@($draft.Products | ForEach-Object Name)
        $groups=@((Get-AgoraTemplateSnapshot $connectionInfo.Connection).Groups | Where-Object { $_.Product -in $names -and $_.Options.Count })
        if ($groups.Count) {
            $groups=@(Select-AgoraOpsRows $window 'Grupos de añadidos de Ágora que quieres incluir' @($groups | ForEach-Object {
                [pscustomobject]@{Name="$($_.Product) · $($_.FormatName) · $($_.Name)";Group=$_}
            }) -MarkAll | ForEach-Object Group)
        }
        $staged=@($draftState.Groups | Where-Object Product -in $names)
        $combined=@($staged+@($groups) | Group-Object Product,FormatName,Name | ForEach-Object { $_.Group[0] })
        $warnings=@()
        if($localProfile.MixerPolicy -ne 'Desactivado'){
            $newSpirits=@($draft.Products | Where-Object {$_.Source -ne 'Ágora' -and ($_.Parent -eq 'COMBINADOS' -or $_.Category -eq 'COMBINADOS')})
            if($newSpirits.Count){
                $mixers=@((Get-AgoraMixerCandidates $connectionInfo.Connection).Mixers)
                if($mixers.Count -and $localProfile.MixerPolicy -eq 'Preguntar'){
                    $mixers=@(Select-AgoraOpsRows $window 'Refrescos de la nueva carta' $mixers -MarkAll)
                }
                $tariffs=@(Read-AgoraJson $connectionInfo.Connection 'SELECT Name FROM dbo.PriceList WHERE DeletionDate IS NULL FOR JSON PATH' | ForEach-Object Name)
                $combined+=@(Get-AgoraProposedMixerGroups $newSpirits $mixers $tariffs $combined)
                if(!$mixers.Count -and @($newSpirits | ForEach-Object {$_.Prices} | Where-Object Format -in 'Copa','Botella').Count){
                    $warnings+=@(@{Name='Combinados';Detail='No hay refrescos seleccionados. Revisa los añadidos de las copas y botellas antes de terminar.'})
                }
            }
        }
        $template=New-AgoraBatchTemplate $draft $ExistingProducts $combined
        $template.Warnings=$warnings
        @{Connection=$connectionInfo.Connection;Destination=$connectionInfo.Destination;Template=$template}
    }
    $searchCatalogItem.Add_Click({
        try {
            $connectionInfo=& $batchConnection
            if ($connectionInfo) { Show-AgoraGlobalSearch $window $connectionInfo.Connection $connectionInfo.Destination }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $publishBatchItem.Add_Click({
        try {
            $publication=& $makeBatchTemplate
            if ($publication) { Show-AgoraBatchReview $window $publication.Connection $publication.Template $publication.Destination }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $saveBatchItem.Add_Click({
        try {
            $publication=& $makeBatchTemplate
            if (!$publication) { return }
            $path=Select-AgoraBatchTemplateFile $window -Save
            if ($path) {
                Save-CatalogDraft $path $publication.Template
                $review.Text='Plantilla de carta guardada.'
            }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $sourceReviewItem=$publishMenu.DropDownItems.Add('Revisar foto o documento…')
    $matrixItem=$editMenu.DropDownItems.Add('Precios por formato y tarifa…')
    $clientPdfItem=$exportMenu.DropDownItems.Add('Exportar carta para el cliente…')
    $questionsItem=$exportMenu.DropDownItems.Add('Exportar hoja de dudas…')
    $versionsItem=$filesMenu.DropDownItems.Add('Versiones de la carta…')
    $deliveryReviewItem=$publishMenu.DropDownItems.Add('Revisar antes de entregar…')
    $sourceReviewItem.Add_Click({
        & $showCatalogStep 1
        $draftState.ReviewSource=$true
        try { $open.PerformClick() } finally { $draftState.ReviewSource=$false }
    })
    $matrixItem.Add_Click({
        try {
            if (!$grid.EndEdit() -or !$prices.EndEdit()) { return }
            & $syncPrices
            $info=& $batchConnection
            if (!$info) { return }
            $tariffs=@(Read-AgoraJson $info.Connection 'SELECT Name FROM dbo.PriceList WHERE DeletionDate IS NULL ORDER BY Name FOR JSON PATH;')
            if(Edit-CatalogTariffMatrix $window $prices @($tariffs.Name) $ExistingProducts){
                $review.Text='Precios por tarifa guardados en el borrador. Publícalos desde «Revisar y publicar carta».'
            }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $clientPdfItem.Add_Click({
        try {
            $result=Export-CatalogClientPdf $window (& $getDraft) -Published $ExistingProducts
            if($result){$review.Text=$result}
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $questionsItem.Add_Click({
        try {
            $result=Export-CatalogClientPdf $window (& $getDraft) -Questions
            if($result){$review.Text=$result}
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $versionsItem.Add_Click({
        try {
            $snapshot=Show-CatalogVersions $window (& $getDraft) $draftState
            if($snapshot){
                $snapshot | Add-Member -NotePropertyName Versions -NotePropertyValue $draftState.Versions -Force
                & $restoreDraft $snapshot
                $review.Text='Versión restaurada. Guarda el borrador para conservar el cambio.'
            } elseif($draftState.Versions.Count){
                $review.Text='Las versiones se conservan al guardar el borrador.'
            }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $deliveryReviewItem.Add_Click({
        try {
            $issue=Show-CatalogDeliveryReview $window (& $getDraft)
            if (!$issue) { return }
            if ($issue.Kind -eq 'Categoría vacía') { & $openCenters $issue.Product; return }
            $productRow=$grid.Rows | Where-Object {$_.Tag.DraftId -eq $issue.Id} | Select-Object -First 1
            if (!$productRow) { return }
            if ($issue.Kind -in 'Precio','Formatos') {
                & $showCatalogStep 2
                $matches=@($prices.Rows | Where-Object {$_.Tag -eq $productRow})
                $target=$matches | Where-Object {$_.Cells[1].Value -eq $issue.Format} | Select-Object -First 1
                if (!$target) { $target=$matches | Select-Object -First 1 }
                if ($target) {
                    $column=if($issue.Kind -eq 'Precio'){2}else{1}
                    $prices.CurrentCell=$target.Cells[$column]
                    if($target.Cells[2].Tag.Count -and $issue.Kind -eq 'Precio'){ $matrixItem.PerformClick() }
                }
            } else {
                & $showCatalogStep 1
                $column=if($issue.Kind -eq 'Categoría'){1}else{0}
                $grid.CurrentCell=$productRow.Cells[$column]
                if($issue.Kind -eq 'Alérgenos'){ Show-CatalogAllergens $window @{Rows=@($productRow)} }
            }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $clientDeskButton=New-CatalogAction 'Carta del cliente…' 475 15 180
    $clientDeskButton.Anchor='Top, Right'
    $header.Controls.Add($clientDeskButton)
    $clientDeskButton.Add_Click({
        try {
            $destination="$($fields['Servidor'].Text.Trim()) / $($fields['Base de datos'].Text.Trim())"
            $draft=& $getDraft
            $choice=Show-CartaClientDesk $window $draft $draftState $destination
            if(!$choice){return}
            switch($choice.Action){
                'Cargar' { $sourceReviewItem.PerformClick() }
                'Revisar' { $deliveryReviewItem.PerformClick() }
                'Aprobar' {
                    $count=@(Get-CatalogDeliveryIssues $draft | Where-Object {$_.Client}).Count
                    $message=if($count){"Quedan $count dudas. Registra la aprobación solo si el cliente ha confirmado esta versión."}else{'Registra la aprobación que ha dado el cliente a esta versión.'}
                    if([Windows.Forms.MessageBox]::Show($window,$message,'Confirmar aprobación del cliente','YesNo','Question','Button2') -ne 'Yes'){return}
                    $name=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre o referencia de la versión aprobada.','Aprobación del cliente','Aprobada').Trim()
                    if(!$name){return}
                    $key=Get-CartaApprovalKey $draft
                    $date=(Get-Date).ToString('o')
                    $snapshot=ConvertTo-Json -InputObject @{Version=1;Products=$draft.Products;Centers=$draft.Centers;Groups=$draft.Groups} -Depth 16 -Compress | ConvertFrom-Json
                    $versionName=if($name -in $draftState.Versions.Name){"$name · $(Get-Date -Format 'dd/MM HH:mm:ss')"}else{$name}
                    $draftState.Versions=@($draftState.Versions)+@(@{Name=$versionName;SavedAt=$date;Snapshot=$snapshot})
                    $template=New-AgoraBatchTemplate $draft $ExistingProducts $draft.Groups
                    $draftState.Approval=@{Key=$key;Version=$versionName;Date=$date;Template=$template}
                    $review.Text="Aprobación registrada · $versionName. Ya puedes comparar y publicar."
                }
                'Publicar' {
                    $key=Get-CartaApprovalKey $draft
                    if(!$draftState.Approval -or $draftState.Approval.Key -ne $key){throw 'La carta ha cambiado. Registra la aprobación de la versión actual.'}
                    $connectionInfo=& $batchConnection
                    if(!$connectionInfo){return}
                    if(!$draftState.Approval.Template){throw 'Vuelve a registrar la aprobación para capturar la carta completa.'}
                    $result=Show-AgoraBatchReview $window $connectionInfo.Connection $draftState.Approval.Template $connectionInfo.Destination -PassThru
                    if($result.Attempted -or !$result.Results.Count){
                        $result.Key=$key
                        $draftState.LastPublication=$result
                        $review.Text='Publicación registrada. Consulta el resultado en «Carta del cliente».'
                    }
                }
                'Verificar' { Show-CartaPublicationRecord $window $draftState.LastPublication $batchConnection }
                'Copiar dudas' {
                    $questions=@(Get-CartaQuestions $draft)
                    if(!$questions.Count){ $review.Text='La carta no tiene dudas pendientes para el cliente.'; return }
                    $version=if($draftState.Approval -and $draftState.Approval.Key -eq (Get-CartaApprovalKey $draft)) {$draftState.Approval.Version} else {'Borrador actual'}
                    $text=@(
                        "Hola. Para terminar la carta de $($draftState.ClientLabel), necesitamos confirmar estas dudas."
                        "Versión · $version"
                        ''
                        foreach($question in $questions){"$($question.Number). $($question.Product) · $($question.Question)"}
                        ''
                        'Responde con el número y tu respuesta en cada línea. Por ejemplo, 1. 6,50 €.'
                    ) -join [Environment]::NewLine
                    [Windows.Forms.Clipboard]::SetText($text)
                    $draftState.Questions=$questions
                    $review.Text="$($questions.Count) dudas copiadas. Puedes pegarlas en WhatsApp."
                }
                'Pegar respuesta' {
                    if(!$draftState.Questions.Count){throw 'Copia primero las dudas para conservar su numeración.'}
                    $answer=Read-AgoraWhatsAppText $window 'Pegar respuesta del cliente' 'Pega las respuestas numeradas, una por línea.'
                    if(!$answer){return}
                    $proposals=@(Get-CartaReplyProposals $answer $draftState.Questions)
                    if(!$proposals.Count){throw 'No se encontraron respuestas que coincidan con las preguntas numeradas.'}
                    $recorded=@(Show-CartaReplyReview $window $proposals $prices)
                    if($recorded.Count){
                        $draftState.Replies=@($draftState.Replies)+$recorded
                        $updated=@($recorded | Where-Object {$_.Applied}).Count
                        $review.Text="$updated precios incorporados al borrador · $($recorded.Count-$updated) respuestas para revisar."
                    }
                }
                'Abrir documento' {
                    if(!$choice.Document -or ![IO.File]::Exists($choice.Document.Path)){throw 'El archivo original ya no está disponible.'}
                    $launch=[Diagnostics.ProcessStartInfo]::new([string]$choice.Document.Path)
                    $launch.UseShellExecute=$true
                    $process=[Diagnostics.Process]::Start($launch)
                    if($process){$process.Dispose()}
                }
                'Guardar' { [void](& $saveDraft); return }
            }
            if($draftState.ClientPath){[void](& $saveDraft)}
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $historyItem = $publishMenu.DropDownItems.Add('Historial de publicaciones…')
    $historyItem.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $getHistoryConnection = {
            param($owner)
            if (!$server -or !$database -or !$user) { throw 'Completa la conexión a Ágora.' }
            $password = $fields['Contraseña'].Text
            if (!$password) { $password = Read-CatalogPassword $owner }
            if ($password) { New-DatabaseConnectionString $server $database $user $password }
        }
        Show-AgoraHistory $window "$server / $database" $getHistoryConnection
    })
    $catalogMenuButton.ContextMenuStrip = $catalogMenu
    $catalogMenuButton.Add_Click({ $catalogMenu.Show($catalogMenuButton, 0, $catalogMenuButton.Height) })
    $catalogHelp = $review.Text
    $priceHelp = 'Revisa los formatos y precios. Las bebidas genéricas tienen variantes editables.'
    $colorHelp = 'Selecciona una categoría y elige un color para todos sus productos.'
    $next.Tag = 1

    $syncPrices = {
        Apply-AgoraLocalDraftRules $localProfile $grid $categoryColors
        foreach ($priceRow in $prices.Rows) {
            $priceRow.Cells[0].Value = [string]$priceRow.Tag.Cells[0].Value
        }
        $pricedProducts = @{}
        foreach ($priceRow in $prices.Rows) { $pricedProducts[$priceRow.Tag] = $true }
        foreach ($productRow in $grid.Rows) {
            if ($pricedProducts.ContainsKey($productRow)) { continue }
            $labels = @($productRow.Cells[1].Value, $productRow.Cells[2].Value, $productRow.Cells[3].Value)
            $isBeverage = Test-BeverageCategory $labels
            if ($productRow.Tag.DesdeFactura) {
                $amounts = @([pscustomobject]@{Formato='Plato único';Precio=''})
            } else {
                $amounts = @(Get-DefaultBeveragePrices ([string]$productRow.Cells[0].Value) $productRow.Tag.Precios)
                if ([string]$productRow.Cells[3].Value -eq 'COMBINADOS') {
                    $amounts = @(Get-SpiritPrices $productRow.Tag.Precios)
                    if ($productRow.Tag.SpiritFormats) { $amounts = @($amounts | Where-Object Formato -in $productRow.Tag.SpiritFormats) }
                    elseif ($localProfile.SpiritFormats.Count -and !@($productRow.Tag.Precios | Where-Object Precio).Count) {
                        $amounts=@($amounts | Where-Object Formato -in $localProfile.SpiritFormats)
                    }
                }
                if (!$amounts.Count) { $amounts = @(Get-ReviewSalePrices $productRow.Tag.Precios -Beverage:$isBeverage -Wine:(Test-WineCategory $labels)) }
            }
            $rule=Get-AgoraLocalRule $localProfile (Get-CatalogGroup $productRow)
            if($rule.Formats.Count -and !@($productRow.Tag.Precios | Where-Object {$_.Formato -and $_.Formato -ne 'Plato único' -or $_.Precio}).Count -and !$productRow.Tag.SpiritFormats){
                $amounts=@(foreach($name in $rule.Formats){[pscustomobject]@{Formato=$name;Precio=''}})
            }
            foreach ($amount in $amounts) {
                # WinForms compares the value against plain strings in the dropdown.
                $format = $amount.Formato.PSObject.BaseObject
                if (!$formatColumn.Items.Contains($format)) { [void]$formatColumn.Items.Add($format) }
                $index = $prices.Rows.Add(@([string]$productRow.Cells[0].Value, $format, [string]$amount.Precio))
                $prices.Rows[$index].Tag = $productRow
            }
        }
        $prices.Columns[3].Visible = @($grid.Rows | Where-Object { $_.Tag.PrecioTienda }).Count -gt 0
        foreach ($priceRow in $prices.Rows) { $priceRow.Cells[3].Value = [string]$priceRow.Tag.Tag.PrecioTienda }
    }

    $applyCategoryColors = {
        foreach ($previewRow in $preview.Rows) {
            $color = $categoryColors[$previewRow.Tag.Key]
            if ($color) {
                $previewRow.DefaultCellStyle.BackColor = $color
                $luminance = 0
                $components = @($color.R, $color.G, $color.B)
                $weights = @(0.2126, 0.7152, 0.0722)
                for ($channel = 0; $channel -lt 3; $channel++) {
                    $value = $components[$channel] / 255.0
                    $linear = if ($value -le 0.04045) { $value / 12.92 } else { [Math]::Pow(($value + 0.055) / 1.055, 2.4) }
                    $luminance += $linear * $weights[$channel]
                }
                $previewRow.DefaultCellStyle.ForeColor = if ($luminance -gt 0.179) { [Drawing.Color]::Black } else { $white }
                $previewRow.DefaultCellStyle.SelectionBackColor = $color
                $previewRow.DefaultCellStyle.SelectionForeColor = $previewRow.DefaultCellStyle.ForeColor
                $previewRow.Cells[3].Value = '#{0:X2}{1:X2}{2:X2}' -f $color.R, $color.G, $color.B
            } else {
                $previewRow.DefaultCellStyle = New-Object Windows.Forms.DataGridViewCellStyle
                $previewRow.Cells[3].Value = 'Sin color'
            }
        }
    }

    $syncCategoryPreview = {
        $previousKey = if ($categoryPicker.SelectedIndex -ge 0) { $categoryPicker.Tag[$categoryPicker.SelectedIndex].Key }
        $groups = @{}
        $preview.Rows.Clear()
        foreach ($productRow in $grid.Rows) {
            $group = Get-CatalogGroup $productRow
            $groups[$group.Key] = $group.Label
            $index = $preview.Rows.Add(@([string]$productRow.Cells[0].Value, $group.Category, $group.Parent, 'Sin color'))
            $preview.Rows[$index].Tag = @{ Key = $group.Key; Product = $productRow }
        }
        $categoryPicker.Items.Clear()
        $categoryPicker.Tag = @($groups.GetEnumerator() | Sort-Object Value)
        $selectedIndex = 0
        foreach ($group in $categoryPicker.Tag) {
            $itemIndex = $categoryPicker.Items.Add([string]$group.Value)
            if ($group.Key -eq $previousKey) { $selectedIndex = $itemIndex }
        }
        if ($categoryPicker.Items.Count) { $categoryPicker.SelectedIndex = $selectedIndex }
        & $applyCategoryColors
    }

    $showCatalogStep = {
        param([int]$Number)
        $next.Tag = $Number
        foreach ($control in @($grid, $open, $summary, $catalogColumns, $allergens, $findLabel, $findProduct, $findNext, $productCard)) { $control.Visible = $Number -eq 1 }
        foreach ($control in @($prices, $addFormat, $removeFormat, $beverageTools, $configureMixers, $photoPrices)) { $control.Visible = $Number -eq 2 }
        foreach ($control in @($preview, $categoryPicker, $chooseColor, $clearColor, $publishColor, $colorMore, $touchPreview, $directImport)) { $control.Visible = $Number -eq 3 }
        $next.Visible = $Number -lt 3
        $back.Visible = $Number -gt 1
        foreach ($stepButton in $stepButtons) { Set-ButtonStyle $stepButton -Primary:($stepButton.Tag -eq $Number) }
        $review.Text = @($catalogHelp, $priceHelp, $colorHelp)[$Number - 1]
        if ($Number -eq 1) { & $refreshProductCard }
    }
    $getDraft = {
        if (!$grid.EndEdit() -or !$prices.EndEdit()) { throw 'Corrige la celda que estás editando antes de continuar.' }
        & $syncPrices
        $draft=Get-CatalogDraftData $grid $prices $categoryColors $decisions $catalogCenterDrafts
        $draft['Groups']=$draftState.Groups
        $draft['Versions']=$draftState.Versions
        $draft['Work']=@{Documents=@($draftState.Documents);Questions=@($draftState.Questions);Replies=@($draftState.Replies);
            Approval=$draftState.Approval;LastPublication=$draftState.LastPublication}
        $draft
    }
    $saveDraft = {
        $draft = & $getDraft
        if($draftState.ClientPath){
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($draftState.ClientPath))
            Save-CatalogDraft $draftState.ClientPath $draft
            $draftState.Saved=ConvertTo-Json -InputObject $draft -Depth 16 -Compress
            $review.Text="Trabajo guardado · $($draftState.Client)"
            return $true
        }
        $picker = New-Object Windows.Forms.SaveFileDialog
        $picker.Filter = 'Borrador de catálogo|*.agora.json'
        $picker.DefaultExt = 'agora.json'
        $picker.FileName = if ($draftState.Path) { [IO.Path]::GetFileName($draftState.Path) } else { 'Catalogo.agora.json' }
        if ($draftState.Path) { $picker.InitialDirectory = [IO.Path]::GetDirectoryName($draftState.Path) }
        try {
            if ($picker.ShowDialog($window) -ne 'OK') { return $false }
            Save-CatalogDraft $picker.FileName $draft
            $draftState.Path = $picker.FileName
            $draftState.Saved = ConvertTo-Json -InputObject $draft -Depth 16 -Compress
            $review.Text = "Borrador guardado · $([IO.Path]::GetFileName($draftState.Path))"
            $true
        } finally { $picker.Dispose() }
    }
    $mayDiscard = {
        $draft = & $getDraft
        if ((!$draft.Products.Count -and !$draft.Centers.Count) -or
            (ConvertTo-Json -InputObject $draft -Depth 16 -Compress) -ceq $draftState.Saved) { return $true }
        $decision = [Windows.Forms.MessageBox]::Show($window,
            '¿Guardar el borrador antes de continuar?', 'Cambios sin guardar', 'YesNoCancel', 'Question', 'Button1')
        if ($decision -eq 'Yes') { return (& $saveDraft) }
        $decision -eq 'No'
    }
    $restoreDraft = {
        param($draft)
        $draftState.Groups=@($draft.Groups | Where-Object { $_ })
        $draftState.Versions=@($draft.Versions | Where-Object { $_ })
        if($draft.Work){
            foreach($key in 'Documents','Questions','Replies'){ $draftState[$key]=@($draft.Work.$key | Where-Object {$_}) }
            $draftState.Approval=$draft.Work.Approval
            $draftState.LastPublication=$draft.Work.LastPublication
        }
        $prices.Rows.Clear()
        $grid.Rows.Clear()
        $categoryColors.Clear()
        $decisions.Clear()
        $catalogSource.Existing = @()
        $catalogSource.Names = @{}
        $catalogSource.HasFile = $false
        $catalogCenterDrafts.Clear()
        foreach ($center in $draft.Centers) { $catalogCenterDrafts.Add($center) }
        foreach ($item in $draft.Products) {
            $i = $grid.Rows.Add(@(([string]$item.Name).Trim().ToUpperInvariant(), [string]$item.Category, [string]$item.Family, [string]$item.Parent, [string]$item.Source,
                [string]$item.PreparationType, [string]$item.PreparationOrder))
            $row = $grid.Rows[$i]
            $row.Tag = [PSCustomObject]@{ DraftId = [string]$item.Index; CategoriaSugerida = [bool]$item.Suggested;
                Precios = @(); GroupedDrink = [bool]$item.GroupedDrink; DesdeFactura = [bool]$item.FromInvoice; PrecioTienda = [string]$item.StorePrice; Alergenos = [string]$item.AllergenNote; Ingredientes = [string]$item.Ingredients; Addons=@($item.Addons | Where-Object {$_});
                AlergenosRevisados = [bool]$item.AllergenReviewed; InvoiceDescription=[string]$item.InvoiceDescription }
            Set-CatalogAllergenStatus $row
            if ($item.Decision) { $decisions[$row.Tag.DraftId] = $item.Decision }
            if ($item.Color -match '^0xFF([0-9a-f]{6})$') {
                $key = (Get-CatalogGroup $row).Key
                $categoryColors[$key] = [Drawing.Color]::FromArgb(255, ([Convert]::ToInt32($Matches[1].Substring(0, 2), 16)),
                    ([Convert]::ToInt32($Matches[1].Substring(2, 2), 16)), ([Convert]::ToInt32($Matches[1].Substring(4, 2), 16)))
            }
            foreach ($variant in $item.Prices) {
                $format = [string]$variant.Format
                if (!$format) { $format = 'Por definir' }
                if (!$formatColumn.Items.Contains($format)) { [void]$formatColumn.Items.Add($format.PSObject.BaseObject) }
                $index = $prices.Rows.Add(@([string]$item.Name, $format.PSObject.BaseObject, [string]$variant.Price))
                $prices.Rows[$index].Tag = $row
                $prices.Rows[$index].Cells[2].Tag=@($variant.Tariffs | Where-Object {$_})
            }
        }
        $summary.Text = "$($grid.Rows.Count) productos del borrador"
        $next.Enabled = $grid.Rows.Count -gt 0
        & $showCatalogStep 1
    }
    $saveDraftItem.Add_Click({
        try { [void](& $saveDraft) } catch {
            [void][Windows.Forms.MessageBox]::Show($window, $_.Exception.GetBaseException().Message, 'Guardar borrador', 'OK', 'Warning')
        }
    })
    $openDraftItem.Add_Click({
        $picker = New-Object Windows.Forms.OpenFileDialog
        $picker.Filter = 'Borrador de catálogo|*.agora.json'
        try {
            if ($picker.ShowDialog($window) -ne 'OK') { return }
            $draft = Read-CatalogDraft $picker.FileName
            if (!(& $mayDiscard)) { return }
            & $restoreDraft $draft
            $draftState.Path = $picker.FileName
            $draftState.Saved = ConvertTo-Json -InputObject (& $getDraft) -Depth 16 -Compress
        } catch {
            [void][Windows.Forms.MessageBox]::Show($window, $_.Exception.GetBaseException().Message, 'Abrir borrador', 'OK', 'Warning')
        } finally { $picker.Dispose() }
    })
    $compare.Add_Click({
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if ((!$grid.Rows.Count -and !$catalogSource.Existing.Count) -or !$server -or !$database -or !$user -or !$password) {
            $review.Text = 'Importa una carta e introduce la contraseña en la ventana de conexión antes de comparar.'
            return
        }
        try {
            & $syncPrices
            $draft = & $getDraft
            $window.UseWaitCursor = $true
            $remote = @(Read-AgoraCatalog (New-DatabaseConnectionString $server $database $user $password))
            $window.UseWaitCursor = $false
            $comparisonProducts = @($draft.Products | Where-Object { $_ -and (!$catalogSource.HasFile -or $catalogSource.Names.ContainsKey($_.Name)) }) + @($catalogSource.Existing)
            Show-AgoraComparison $window $comparisonProducts $remote $decisions "$server / $database" -CompleteSource:$catalogSource.HasFile
        } catch {
            [void][Windows.Forms.MessageBox]::Show($window, $_.Exception.GetBaseException().Message, 'Comparar con Ágora', 'OK', 'Warning')
        } finally { $window.UseWaitCursor = $false }
    })
    $openCenters = {
        param([string]$focusCategory)
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $getPlanConnection = {
            param($owner)
            if (!$server -or !$database -or !$user) {
                throw 'Completa el servidor, la base de datos y el usuario en la ventana de conexión.'
            }
            $password = $fields['Contraseña'].Text
            if (!$password -and $owner) { $password = Read-CatalogPassword $owner }
            if (!$password) { return }
            New-DatabaseConnectionString $server $database $user $password
        }
        $loadFromAgora = {
            param($owner)
            $connectionString = & $getPlanConnection $owner
            if (!$connectionString) { return }
            $remote = @(Read-AgoraCenters $connectionString)
            Merge-AgoraCenters $catalogCenterDrafts $remote "$server / $database"
            if ($remote.Count) { "$($remote.Count) centros leídos de Ágora. Las posiciones del plano se preparan en el borrador." }
            else { 'Ágora no devolvió centros de venta activos.' }
        }
        $publishToAgora = {
            param($owner, $center, [string]$planName)
            $selection = @(Get-CenterPlanTables $center)
            if (@($selection | Where-Object NeedsReview).Count) {
                throw 'Antes de publicar, asigna un número o nombre a las mesas sin identificar.'
            }
            $connectionString = & $getPlanConnection $owner
            if (!$connectionString) { return }
            $destination = "$server / $database"
            if ($center.AgoraSource -and $center.AgoraSource -ne $destination) {
                throw 'Este centro del borrador pertenece a otra base. Abre el catálogo de esa base para publicarlo.'
            }
            $remote = @(Read-AgoraCenters $connectionString)
            $centerId = [int]$center.AgoraId
            $referenceId = 0
            $configuration = $null
            $target = $null
            if ($centerId) {
                $target = $remote | Where-Object Id -eq $centerId | Select-Object -First 1
                if (!$target) { throw 'El centro enlazado ya no está activo en Ágora.' }
            } else {
                $target = $remote | Where-Object Name -eq $center.Name | Select-Object -First 1
                if ($target) { $centerId = [int]$target.Id }
                else {
                    if (!$remote.Count) { throw 'Crea primero un centro en Ágora con su tarifa y almacén para usarlo como referencia.' }
                    $tariffs = @(Read-AgoraJson $connectionString 'SELECT Id, Name FROM dbo.PriceList WHERE DeletionDate IS NULL ORDER BY Name, Id FOR JSON PATH;')
                    $warehouses = @(Read-AgoraJson $connectionString 'SELECT Id, Name FROM dbo.Warehouse WHERE DeletionDate IS NULL ORDER BY Name, Id FOR JSON PATH;')
                    if (!$tariffs.Count -or !$warehouses.Count) { throw 'No hay tarifas o almacenes activos para crear el centro.' }
                    $configuration = Select-AgoraCenterConfiguration $owner $remote $tariffs $warehouses $center.Name $center.Tariff
                    if (!$configuration) { return }
                    $referenceId = $configuration.ReferenceId
                }
            }
            if ($center.IsCenterCopy -and $target -and !$center.AgoraId) { throw 'Ya existe un centro con el nombre de la copia.' }
            if ($center.CopyRoutesFrom) {
                if ($center.CopySourceDestination -ne $destination) { throw 'Las rutas de cocina solo se pueden copiar dentro de la instalación original.' }
            }
            $tablesToPublish = @($selection | Where-Object { !$_.AgoraName -or $_.AgoraName -eq $_.Name })
            $targetName = if ($target) { $target.Name } else { $center.Name }
            $existingNames = @($target.Locations | ForEach-Object Name)
            $newTables = @($tablesToPublish | Where-Object { $_.Name -notin $existingNames })
            $intent = if ($centerId -and $newTables.Count) { "Añadir $($newTables.Count) mesas a «$targetName»." }
                elseif ($centerId) { "Guardar la configuración de «$targetName». Las mesas seleccionadas ya existen en Ágora." }
                else { "Crear «$targetName» con $($newTables.Count) mesas, tarifa «$($configuration.TariffName)» y almacén «$($configuration.WarehouseName)»." }
            $publishTables = $newTables
            $removeLocations = @()
            if ($planName) {
                if ($tablesToPublish.Count -ne $selection.Count) {
                    throw 'Recupera el nombre de Ágora de las mesas vinculadas que se hayan renombrado antes de publicar el plano.'
                }
                $publishTables = $tablesToPublish
                if ($center.PlanFromPhoto -or @($center.Tables | Where-Object OutsidePlan).Count) {
                    $removeLocations = @($existingNames | Where-Object { $_ -notin $publishTables.Name })
                }
                $intent += "`r`nPublicar el plano «$planName» con $($publishTables.Count) mesas colocadas. Si existe un plano compatible del mismo centro con ese nombre, se sustituirá su distribución."
            }
            if ($removeLocations.Count) {
                $intent += "`r`nSe eliminarán del centro estas $($removeLocations.Count) ubicaciones: $($removeLocations -join ', ')."
            }
            if (!$centerId -and $center.CopyRoutesFrom) { $intent += [Environment]::NewLine + 'Se copiarán las asignaciones de impresoras de cocina del centro original.' }
            $offerIntent = if ($center.Offers.Count) { "El centro mostrará las $($center.Offers.Count) categorías marcadas." }
                else { 'AVISO: el centro quedará sin categorías disponibles.' }
            if ([Windows.Forms.MessageBox]::Show($owner, "$intent`r`n$offerIntent`r`nDestino: $destination",
                'Publicar centro y mesas', 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
            $owner.UseWaitCursor = $true
            try {
                $history = Start-AgoraHistory $destination 'Publicar centro' $targetName @{
                    Before = $target
                    After = @{ TablesAdded = @($newTables.Name); TablesRemoved = $removeLocations; Categories = @($center.Offers); Configuration = $configuration; PlanName = $planName }
                }
                $published = Publish-AgoraCenter $connectionString $center $centerId $referenceId $publishTables $configuration $planName $removeLocations
                Complete-AgoraHistory $history $published
                $tariff = if ($target) { $target.Tariff } else { $configuration.TariffName }
                $center | Add-Member -NotePropertyMembers @{ AgoraId = $published.CenterId; AgoraSource = $destination; Tariff = [string]$tariff } -Force
                foreach ($table in $tablesToPublish) {
                    $table | Add-Member -NotePropertyName AgoraName -NotePropertyValue $table.Name -Force
                }
                if ($published.Removed) {
                    $center.Tables = @($center.Tables | Where-Object { $_.Name -notin $removeLocations })
                }
                if ($published.PlanId) {
                    return "Plano «$planName» guardado en Ágora · $($publishTables.Count) mesas colocadas · $($published.Removed) ubicaciones eliminadas · centro «$targetName»."
                }
                "Centro «$targetName» publicado · $($published.Added) mesas nuevas · $($center.Offers.Count) categorías disponibles."
            } finally { $owner.UseWaitCursor = $false }
        }
        $planStatus = 'Pulsa Leer desde Ágora para cargar los centros de venta.'
        if ($server -and $database -and $user -and $fields['Contraseña'].Text) {
            try {
                $window.UseWaitCursor = $true
                $planStatus = & $loadFromAgora
            } catch {
                $planStatus = 'No se pudo leer Ágora. Pulsa Leer desde Ágora para ver el detalle o reintentar.'
            } finally { $window.UseWaitCursor = $false }
        }
        $categories = @($grid.Rows | Where-Object { ([string]$_.Cells[1].Value).Trim() } |
            ForEach-Object { (Get-CatalogGroup $_).Label } | Sort-Object -Unique)
        $compareCatalogPlan = {
            param($planOwner,$draftCenter)
            $planConnection = & $getPlanConnection $planOwner
            if ($planConnection) { Show-AgoraPlanComparison $planOwner $planConnection $draftCenter }
        }
        $retireFromAgora = {
            param($planOwner, $center)
            $destination = "$server / $database"
            if ($center.AgoraSource -ne $destination) {
                throw 'Abre la conexión de Ágora desde la que se cargó este centro.'
            }
            $planConnection = & $getPlanConnection $planOwner
            if (!$planConnection) { return }
            $id = [int]$center.AgoraId
            $remoteCenter = Read-AgoraJson $planConnection "SELECT Id, Name FROM dbo.SaleCenter WHERE Id = $id AND DeletionDate IS NULL FOR JSON PATH, WITHOUT_ARRAY_WRAPPER;"
            if (!$remoteCenter) { return "«$($center.Name)» ya no está activo en Ágora." }
            $message = "¿Dar de baja «$($remoteCenter.Name)» en Ágora? Dejará de estar disponible para nuevas ventas. Se conserva el historial.`n`nDestino $destination"
            if ([Windows.Forms.MessageBox]::Show($planOwner, $message, 'Dar de baja centro de venta', 'YesNo', 'Warning', 'Button2') -ne 'Yes') { return }
            $request = New-ServiceXml 'retireCenter' @{ id = $id; name = $remoteCenter.Name }
            [void](Invoke-AgoraXmlSql $planConnection 'BajaCentroAgora.sql' $request.OuterXml)
            "Se dio de baja «$($remoteCenter.Name)» en Ágora."
        }
        Show-CatalogCenters $form $catalogCenterDrafts $categories $loadFromAgora $planStatus $publishToAgora $compareCatalogPlan $focusCategory $retireFromAgora
    }
    foreach ($stepButton in $stepButtons) {
        $stepButton.Add_Click({
            param($sender, $eventArgs)
            for ($attempt = 0; $attempt -lt 2 -and $next.Tag -ne $sender.Tag; $attempt++) {
                $previousStep = $next.Tag
                if ($sender.Tag -gt $previousStep) { $next.PerformClick() } else { $back.PerformClick() }
                if ($next.Tag -eq $previousStep) { break }
            }
        })
    }
    & $showCatalogStep 1
    $next.Add_Click({
        if ($next.Tag -eq 1 -and $grid.EndEdit()) {
            & $syncPrices
            & $showCatalogStep 2
        } elseif ($next.Tag -eq 2 -and $prices.EndEdit()) {
            & $syncCategoryPreview
            & $showCatalogStep 3
        }
    })
    $back.Add_Click({
        if ($next.Tag -eq 3) { & $showCatalogStep 2 }
        elseif ($prices.EndEdit()) { & $showCatalogStep 1 }
    })
    $chooseColor.Add_Click({
        if ($categoryPicker.SelectedIndex -lt 0) { return }
        $key = $categoryPicker.Tag[$categoryPicker.SelectedIndex].Key
        $palette = New-Object Windows.Forms.ColorDialog
        $palette.FullOpen = $true
        $palette.Color = if ($categoryColors.ContainsKey($key)) { $categoryColors[$key] } else { [Drawing.Color]::Red }
        try {
            if ($palette.ShowDialog($window) -eq 'OK') {
                $categoryColors[$key] = $palette.Color
                & $applyCategoryColors
            }
        } finally { $palette.Dispose() }
    })
    $clearColor.Add_Click({
        if ($categoryPicker.SelectedIndex -lt 0) { return }
        $categoryColors.Remove($categoryPicker.Tag[$categoryPicker.SelectedIndex].Key)
        & $applyCategoryColors
    })
    $handleAgoraColor = {
        param($sender, $eventArgs)
        $write = $sender -eq $publishColor
        if ($categoryPicker.SelectedIndex -lt 0) { return }
        $key = $categoryPicker.Tag[$categoryPicker.SelectedIndex].Key
        if ($write -and !$categoryColors.ContainsKey($key)) {
            $review.Text = 'Elige un color para la categoría antes de aplicarlo en Ágora.'
            return
        }
        $server = $serverList.Text.Trim()
        $database = $databaseList.Text.Trim()
        $user = $fields['Usuario'].Text.Trim()
        $password = $fields['Contraseña'].Text
        if (!$server -or !$database -or !$user -or !$password) {
            $review.Text = 'Completa los datos en la ventana de conexión antes de abrir el catálogo.'
            return
        }
        $sample = $preview.Rows | Where-Object { $_.Tag.Key -eq $key } | Select-Object -First 1
        $group = Get-CatalogGroup $sample.Tag.Product
        if ($write) {
            $answer = [Windows.Forms.MessageBox]::Show($window,
                "¿Aplicar el color de «$($group.Label)» a la categoría y a todos sus productos en $server / $database?",
                'Aplicar color en Ágora', 'YesNo', 'Question', 'Button2')
            if ($answer -ne 'Yes') { return }
        }
        try {
            $window.UseWaitCursor = $true
            $connectionString = New-DatabaseConnectionString $server $database $user $password
            if ($write) {
                $previous = Invoke-AgoraCategoryColor $connectionString $group $null
                $history = Start-AgoraHistory "$server / $database" 'Aplicar color' $group.Label @{
                    Before = $previous; After = ConvertTo-AgoraButtonColor $categoryColors[$key]
                }
                $updated = Invoke-AgoraCategoryColor $connectionString $group $categoryColors[$key]
                Complete-AgoraHistory $history @{ FormatsUpdated = $updated }
                $review.Text = "Color guardado en «$($group.Label)» y $updated formatos de venta."
            }
            $saved = Invoke-AgoraCategoryColor $connectionString $group $null
            [void][Windows.Forms.MessageBox]::Show($window, $saved, 'Colores guardados en Ágora', 'OK', 'Information')
        } catch {
            [void][Windows.Forms.MessageBox]::Show($window, $_.Exception.GetBaseException().Message, 'Color en Ágora', 'OK', 'Warning')
        } finally { $window.UseWaitCursor = $false }
    }
    $publishColor.Add_Click($handleAgoraColor)
    $checkColor.Add_Click($handleAgoraColor)
    $prices.Add_CellValidating({
        param($sender, $eventArgs)
        if ($eventArgs.ColumnIndex -ne 2 -or $eventArgs.RowIndex -lt 0) { return }
        $invalid = ([string]$eventArgs.FormattedValue).Trim() -notmatch '^(?:\d+(?:[,.]\d{1,2})?)?$'
        $eventArgs.Cancel = $invalid
        $review.Text = if ($invalid) { 'Introduce un importe positivo con hasta dos decimales, como 12,50.' } else { $priceHelp }
    })
    $prices.Add_CurrentCellDirtyStateChanged({
        if ($prices.IsCurrentCellDirty -and $prices.CurrentCell.ColumnIndex -eq 1) {
            [void]$prices.CommitEdit('Commit')
        }
    })
    $photoPrices.Add_Click({
        try {
            if(!$prices.EndEdit()){return}
            $mode=Select-AgoraUserProfile $window @('Productos del borrador','Productos publicados en Ágora') '¿Dónde quieres aplicar los precios?'
            if($mode -eq 'Productos del borrador'){
                $targets=@(foreach($entry in $prices.Rows){
                    [pscustomobject]@{Id=$entry.Index+1;Product=[string]$entry.Cells[0].Value;Format=[string]$entry.Cells[1].Value
                        Before=$entry.Cells[2].Value;Categories=@(if($entry.Tag){[string]$entry.Tag.Cells[1].Value; [string]$entry.Tag.Cells[3].Value});Row=$entry}
                })
                $changes=@(Select-CatalogPhotoPrices $window $targets 'Borrador del catálogo')
                foreach($change in $changes){$change.Target.Row.Cells[2].Value=$change.Amount.Replace('.',',')}
                if($changes.Count){$review.Text="$($changes.Count) precios aplicados al borrador."}
            } elseif($mode -eq 'Productos publicados en Ágora'){
                $server=$serverList.Text.Trim()
                $database=$databaseList.Text.Trim()
                $user=$fields['Usuario'].Text.Trim()
                $password=$fields['Contraseña'].Text
                if(!$server -or !$database -or !$user -or !$password){throw 'Completa los datos de conexión a Ágora.'}
                $result=Set-CatalogPhotoDatabasePrices $window (New-DatabaseConnectionString $server $database $user $password) "$server / $database"
                if($result){$review.Text=$result}
            }
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    $addFormat.Add_Click({
        $selected = $prices.CurrentRow
        if (!$selected -or !$prices.EndEdit()) { return }
        $index = $selected.Index + 1
        $prices.Rows.Insert($index, @([string]$selected.Cells[0].Value, 'Por definir', ''))
        $prices.Rows[$index].Tag = $selected.Tag
        $prices.Rows[$index].Cells[3].Value = $selected.Cells[3].Value
        $prices.CurrentCell = $prices.Rows[$index].Cells[1]
    })
    $removeFormat.Add_Click({
        $selected = $prices.CurrentRow
        if (!$selected -or !$prices.EndEdit()) { return }
        $siblings = @($prices.Rows | Where-Object { $_.Tag -eq $selected.Tag })
        if ($siblings.Count -gt 1) { $prices.Rows.Remove($selected) }
        else { $review.Text = 'Cada producto debe conservar una fila. Puedes borrar su importe o cambiar el formato.' }
    })

    $open.Add_Click({
        $picker = New-Object Windows.Forms.OpenFileDialog
        $picker.Multiselect = $true
        $picker.Title = 'Selecciona los archivos del catálogo'
        $picker.Filter = 'Archivos compatibles|*.pdf;*.docx;*.xlsx;*.csv;*.jpg;*.jpeg;*.png;*.bmp;*.tiff;*.tif|PDF|*.pdf|Word|*.docx|Excel y CSV|*.xlsx;*.csv|Imágenes|*.jpg;*.jpeg;*.png;*.bmp;*.tiff;*.tif'
        try {
            if ($picker.ShowDialog($window) -ne 'OK') { return }
            $window.UseWaitCursor = $true
            $issues = New-Object 'System.Collections.Generic.List[string]'
            $queuedNames = @{}
            foreach ($current in $grid.Rows) { $queuedNames[([string]$current.Cells[0].Value).Trim()] = $true }
            $remoteNames = $null
            $server = $serverList.Text.Trim()
            $database = $databaseList.Text.Trim()
            $user = $fields['Usuario'].Text.Trim()
            $password = $fields['Contraseña'].Text
            if ($server -and $database -and $user -and $password) {
                $summary.Text = 'Comprobando productos de Ágora…'
                $summary.Refresh()
                try {
                    $remote = @(Read-AgoraCatalog (New-DatabaseConnectionString $server $database $user $password) -ErrorAction Stop)
                    $remoteNames = Get-AgoraImportNames $remote
                } catch {
                    $summary.Text = 'No se pudo comprobar el catálogo. Revisa la conexión y vuelve a seleccionar el archivo.'
                    return
                }
            }
            $hasProducts = $false
            $fileNames = @{}
            $hasInvoice = $false
            $existingInFile = @{}
            $invoiceRules=@{}
            foreach ($rule in @(Read-AgoraInvoiceRules $localInvoiceRulePath)) { $invoiceRules[(Get-CatalogNameKey $rule.Description)]=[string]$rule.Name }
            foreach ($path in $picker.FileNames) {
                $filename = [IO.Path]::GetFileName($path)
                $summary.Text = "Leyendo $filename…"
                $summary.Refresh()
                try {
                    $rows = @(Read-CatalogFile $path)
                    if ($draftState.ReviewSource -and $rows.Count) { $rows=@(Show-CatalogDocumentReview $window $path $rows) }
                    if ($rows.Count) { Add-CartaClientDocument $draftState $path }
                    if (!$rows.Count) { $issues.Add("${filename} — sin productos detectados.") }
                    if (@($rows | Where-Object DesdeFactura).Count) { $hasInvoice = $true }
                    foreach ($row in $rows) {
                        $name = ([string]$row.Producto).Trim().ToUpperInvariant()
                        if (!$name) { continue }
                        $hasProducts = $true
                        $fileNames[$name] = $true
                        $existingName = if ($remoteNames) { $remoteNames.Exact[$name] }
                        if (!$existingName) { $existingName = Find-AgoraDrinkFormat $remoteNames $name }
                        if (!$existingName -and $remoteNames -and $row.DesdeFactura) {
                            $existingName = $remoteNames.InvoiceAliases[(Get-CatalogNameKey $name)]
                        }
                        if ($existingName) {
                            $existingInFile[$existingName] = [pscustomobject]@{
                                Index="existente:$existingName"; Name=$existingName; Family=$row.Familia; Category=$row.Categoria; Parent=[string]$row.CategoriaPadre
                                FromInvoice=[bool]$row.DesdeFactura; Prices=@($row.Precios | ForEach-Object { [pscustomobject]@{Format=$_.Formato;Price=[string]$_.Precio} })
                            }
                            continue
                        }
                        $drinkFamily = Get-AgoraDrinkFormatFamily $name
                        $drinkFlavor = Get-AgoraDrinkFlavorKey $name
                        $parentDrink = @{batido='BATIDOS';juver='ZUMO JUVER';minutemaid='ZUMO MINUTE MAID';zumo='ZUMOS'}[$(if($drinkFamily){$drinkFamily}else{''})]
                        if ($parentDrink -and $drinkFlavor) {
                            if ($remoteNames -and !$remoteNames.Exact.ContainsKey($parentDrink) -and $remoteNames.DrinkParents[$drinkFamily]) {
                                $parentDrink = $remoteNames.DrinkParents[$drinkFamily]
                            }
                            $parentRow = $grid.Rows | Where-Object { $_.Cells[0].Value -eq $parentDrink } | Select-Object -First 1
                            if (!$parentRow) {
                                $index = $grid.Rows.Add(@($parentDrink,'ZUMOS Y BATIDOS','ZUMOS Y BATIDOS','BEBIDAS',$filename))
                                $parentRow = $grid.Rows[$index]
                                $parentRow.Tag = [pscustomobject]@{DesdeFactura=[bool]$row.DesdeFactura;GroupedDrink=$true;Precios=@()}
                                Set-CatalogAllergenStatus $parentRow
                                $parentRow.Cells[5].Value = $parentRow.Cells[6].Value = 'BEBIDAS'
                                $queuedNames[$parentDrink] = $true
                            }
                            $parentRow.Tag | Add-Member -NotePropertyName GroupedDrink -NotePropertyValue $true -Force
                            $parentRow.Cells[7].Value = if ($remoteNames -and $remoteNames.Exact.ContainsKey($parentDrink)) { 'Añadir formatos' } else { 'Nuevo' }
                            $fileNames[$parentDrink] = $true
                            $flavorLabel = (($drinkFlavor -split '\+') -join ' Y ').ToUpperInvariant().Replace('MELOCOTON','MELOCOTÓN').Replace('PINA','PIÑA')
                            $variants = @($prices.Rows | Where-Object Tag -eq $parentRow)
                            if ($flavorLabel -notin @($variants | ForEach-Object {$_.Cells[1].Value})) {
                                foreach ($variant in @($variants | Where-Object { $_.Cells[1].Value -eq 'Plato único' -and !([string]$_.Cells[2].Value).Trim() })) { $prices.Rows.Remove($variant) }
                                if (!$formatColumn.Items.Contains($flavorLabel)) { [void]$formatColumn.Items.Add($flavorLabel) }
                                $amount = if (!$row.DesdeFactura) { [string]($row.Precios | Select-Object -First 1).Precio } else { '' }
                                $variantIndex = $prices.Rows.Add(@([string]$parentDrink,[string]$flavorLabel,[string]$amount))
                                $prices.Rows[$variantIndex].Tag = $parentRow
                            }
                            continue
                        }
                        if ($queuedNames.ContainsKey($name)) { continue }
                        $possible = $remoteNames -and $remoteNames.Keys.ContainsKey((Get-CatalogNameKey $name))
                        $statusText = if (!$remoteNames) { 'Por comprobar' } elseif ($possible) { 'Posible duplicado' } else { 'Nuevo' }
                        $index = $grid.Rows.Add(@($name, $row.Categoria, $row.Familia, [string]$row.CategoriaPadre, $filename))
                        $grid.Rows[$index].Tag = $row
                        Set-CatalogAllergenStatus $grid.Rows[$index]
                        $grid.Rows[$index].Cells[7].Value = $statusText
                        $queuedNames[$name] = $true
                        if ($possible) {
                            $grid.Rows[$index].Cells[7].Style.BackColor = [Drawing.Color]::FromArgb(255, 241, 192)
                        }
                        $preparation = Get-CatalogPreparation $grid.Rows[$index]
                        $grid.Rows[$index].Cells[5].Value = $preparation.Type
                        $grid.Rows[$index].Cells[6].Value = $preparation.Order
                        if ($row.CategoriaSugerida) {
                            $cell = $grid.Rows[$index].Cells[1]
                            $cell.Style.BackColor = [Drawing.Color]::FromArgb(255, 241, 192)
                            $cell.ToolTipText = 'Categoría sugerida. Revísala antes de usarla.'
                            $grid.Rows[$index].Cells[2].Style.BackColor = $cell.Style.BackColor
                        }
                    }
                } catch {
                    $issues.Add("${filename} — $($_.Exception.GetBaseException().Message)")
                }
            }
            $catalogSource.Existing = @($existingInFile.Values)
            $catalogSource.Names = $fileNames
            $catalogSource.HasFile = $hasProducts -and !$hasInvoice -and $issues.Count -eq 0
            if ($hasProducts -and $remoteNames) {
                $importedRows = @($grid.Rows | Where-Object {
                    $existingProductName = ([string]$_.Cells[0].Value).Trim()
                    !$_.Tag.GroupedDrink -and ($remoteNames.Exact.ContainsKey($existingProductName) -or [bool](Find-AgoraDrinkFormat $remoteNames $existingProductName))
                })
                foreach ($variant in @($prices.Rows | Where-Object { $_.Tag -in $importedRows })) {
                    $prices.Rows.Remove($variant)
                }
                foreach ($importedRow in $importedRows) {
                    if ($importedRow.Tag.DraftId) { $decisions.Remove($importedRow.Tag.DraftId) }
                    $grid.Rows.Remove($importedRow)
                }
            }
            $summary.Text = if ($grid.Rows.Count) { "$($grid.Rows.Count) productos pendientes de importar" }
                elseif ($hasProducts -and $remoteNames) { 'No hay productos nuevos en los archivos seleccionados.' }
                else { 'No se detectaron productos.' }
            $review.Text = if (@($grid.Rows | Where-Object { $_.Cells[7].Value -eq 'Posible duplicado' }).Count) {
                'Usa Comparar con Ágora para resolver los posibles duplicados.'
            } elseif ($hasInvoice) { 'Se leyeron productos de facturas o albaranes. Revisa las categorías y asigna los precios de venta.' }
            else { $catalogHelp }
            $next.Enabled = $grid.Rows.Count -gt 0
            if ($catalogSource.HasFile -and $remoteNames) { $window.UseWaitCursor = $false; $compare.PerformClick() }
            if ($issues.Count) {
                [void][Windows.Forms.MessageBox]::Show($window, ($issues -join "`r`n"), 'Resultado de la lectura', 'OK', 'Information')
            }
        } finally {
            $window.UseWaitCursor = $false
            $picker.Dispose()
        }
    })
    $installationAssistantItem.Add_Click({
        try {
            $draft=& $getDraft
            $diagnosis='Conecta con Ágora para comprobar la instalación.'
            $info=$null
            if ($fields['Servidor'].Text -and $fields['Base de datos'].Text -and $fields['Usuario'].Text -and $fields['Contraseña'].Text) {
                try {
                    $info=& $batchConnection
                    $findings=@(Get-MaintenanceInstallationIssues $info.Connection)
                    $diagnosis="$($findings.Count) incidencias de instalación"
                    $printerWarnings=@(Read-AgoraKitchenRoutes $info.Connection | ForEach-Object Printer | Where-Object {$_} | Sort-Object -Unique | ForEach-Object {Get-AgoraLocalPrinterIssue $_})
                    if($printerWarnings.Count){$diagnosis+=" · $($printerWarnings.Count) colas con incidencias en este equipo"}
                } catch { $diagnosis='No se pudo consultar la instalación.' }
            }
            $result=Show-AgoraInstallationAssistant $window $localProfile $draft $diagnosis
            if (!$result) {return}
            Save-AgoraLocalProfile $localProfilePath $localProfile
            if(!$draftState.ClientPath){
                $draftState.Client=$label
                $draftState.ClientPath=Get-ClientWorkspacePath $fields['Servidor'].Text $fields['Base de datos'].Text $label
            }
            $autoInternetPhotos.Checked=$localProfile.AutoPhotos
            & $syncPrices
            switch ($result.Action) {
                'Prepare' { & $syncCategoryPreview; $review.Text='Perfil guardado y reglas aplicadas a la carta.' }
                'Load' { & $showCatalogStep 1; $open.PerformClick(); & $syncPrices }
                'Spirits' {
                    $draftState.UseProfileFormats=$true
                    try { $suggestSpirits.PerformClick() } finally { $draftState.UseProfileFormats=$false }
                }
                'Bulk' {
                    $groups=@($grid.Rows | ForEach-Object {Get-CatalogGroup $_} | Group-Object Key | ForEach-Object {$_.Group[0]} | Sort-Object Label)
                    if(!$groups.Count){throw 'Carga una carta para configurar sus categorías.'}
                    $choice=Select-AgoraUserProfile $window @($groups.Label) 'Categoría que quieres configurar'
                    if(!$choice){return}
                    $group=$groups | Where-Object Label -eq $choice | Select-Object -First 1
                    $types=@('BEBIDAS','COCINA','COCINA FRÍA','BRASA','FRITURA','POSTRES')
                    if($info){$types+=@(Read-AgoraJson $info.Connection 'SELECT Name FROM dbo.PreparationType WHERE DeletionDate IS NULL FOR JSON PATH' | ForEach-Object Name)}
                    $rule=Edit-AgoraLocalCategoryRule $window $localProfile $group $types $preparationOrders
                    if(!$rule){return}
                    $localProfile.CategoryRules=@($localProfile.CategoryRules | Where-Object {$_.Category -ne $group.Category -or [string]$_.Parent -ne [string]$group.Parent})+@($rule)
                    Save-AgoraLocalProfile $localProfilePath $localProfile
                    if($rule.Color){$categoryColors[$group.Key]=[Drawing.ColorTranslator]::FromHtml($rule.Color)}
                    foreach($row in $grid.Rows){
                        if((Get-CatalogGroup $row).Key -ne $group.Key){continue}
                        if($rule.Preparation){$row.Cells[5].Value=$rule.Preparation}
                        if($rule.Order){$row.Cells[6].Value=$rule.Order}
                    }
                    $changed=Apply-AgoraCategoryFormats $grid $prices $formatColumn $group $rule.Formats
                    $review.Text="Regla de $choice guardada. $changed productos con formatos revisados; se conservan los formatos con precio."
                }
                'Prices' {& $showCatalogStep 2; $matrixItem.PerformClick()}
                'Options' {
                    $choice=Select-AgoraUserProfile $window @('Buscar fotos','Preparar añadidos','Configurar combinados','Notas de preparación') 'Personalización de productos'
                    switch($choice){
                        'Buscar fotos' {$batchInternetPhotos.PerformClick()}
                        'Preparar añadidos' {$stageAddinsItem.PerformClick()}
                        'Configurar combinados' {$configureSpirits.PerformClick()}
                        'Notas de preparación' {$workspace.Navigation['Servicio'].PerformClick()}
                    }
                }
                'Centers' {
                    if(!$info){$info=& $batchConnection}
                    if(!$info){return}
                    $remote=@(Read-AgoraCenters $info.Connection)
                    Merge-AgoraCenters $catalogCenterDrafts $remote $info.Destination
                    $suggestions=@(Get-AgoraVenueCenterSuggestions $localProfile.Kind $catalogCenterDrafts)
                    if($suggestions.Count){
                        $selected=@(Select-AgoraOpsRows $window 'Centros habituales que quieres preparar' $suggestions)
                        $categories=@($grid.Rows | ForEach-Object {(Get-CatalogGroup $_).Label} | Where-Object {$_ -ne 'Sin categoría'} | Sort-Object -Unique)
                        foreach($center in $selected){
                            $inputText=[Microsoft.VisualBasic.Interaction]::InputBox("¿Cuántas mesas tiene $($center.Name)? (0 si no utiliza mesas)",'Preparar centro','0')
                            if(!$inputText){continue}
                            $tableCount=0
                            if(![int]::TryParse($inputText,[ref]$tableCount)){throw 'Número de mesas no válido.'}
                            $catalogCenterDrafts.Add((New-AgoraVenueCenterDraft $center.Name $tableCount $categories))
                        }
                    }
                    & $openCenters
                }
                'Terminals' {
                    $choice=Select-AgoraUserProfile $window @('Puntos de venta','Usuarios') 'Configurar el local'
                    if($choice){$workspace.Navigation[$choice].PerformClick()}
                }
                'Routes' {
                    if(!$info){$info=& $batchConnection}
                    if($info){$message=Invoke-AgoraInstallationRoutes $window $info.Connection $info.Destination;if($message){$review.Text=$message}}
                }
                'Templates' {
                    if(!$info){$info=& $batchConnection}
                    if(!$info){return}
                    $choice=Select-AgoraUserProfile $window @('Guardar plantilla del local','Aplicar plantilla del local','Guardar plantilla de carta','Copia de seguridad','Copia completa SQL','Restaurar configuración','Restaurar copia en base nueva','Actualizaciones del gestor') 'Plantillas y configuración'
                    switch($choice){
                        'Guardar plantilla del local' {$review.Text=Save-AgoraOpsTemplate $window $info.Connection}
                        'Aplicar plantilla del local' {$review.Text=Import-AgoraOpsTemplate $window $info.Connection $info.Destination}
                        'Guardar plantilla de carta' {$saveBatchItem.PerformClick()}
                        'Copia de seguridad' {$review.Text=Save-AgoraInstallationBackup $window $info.Connection $info.Destination}
                        'Copia completa SQL' {$review.Text=Save-AgoraFullBackup $window $info.Connection $info.Destination}
                        'Restaurar configuración' {Restore-AgoraInstallationBackup $window $info.Connection $info.Destination}
                        'Restaurar copia en base nueva' {$review.Text=Show-AgoraDatabaseCopyRestore $window $info.Connection}
                        'Actualizaciones del gestor' {Set-AgoraUpdateSource $window}
                    }
                }
                'Simulate' {
                    $choice=Select-AgoraUserProfile $window @('Simular pedido del borrador','Vista previa de la carta','Simular pedido en Ágora','Revisar antes de entregar') 'Comprobar el funcionamiento'
                    switch($choice){
                        'Simular pedido del borrador' {
                            $draft=& $getDraft
                            $groups=@($draft.Groups)
                            $tariffs=@($draft.Products | ForEach-Object {$_.Prices} | ForEach-Object {$_.Tariffs} | ForEach-Object Name | Where-Object {$_} | Sort-Object -Unique)
                            if($info){
                                $tariffs=@(Read-AgoraJson $info.Connection 'SELECT Name FROM dbo.PriceList WHERE DeletionDate IS NULL FOR JSON PATH' | ForEach-Object Name)
                                $groups+=@((Get-AgoraTemplateSnapshot $info.Connection).Groups)
                                if($localProfile.MixerPolicy -eq 'Automático'){$groups+=@(Get-AgoraProposedMixerGroups $draft.Products (Get-AgoraMixerCandidates $info.Connection).Mixers $tariffs $groups)}
                            }
                            $groups=@($groups | Group-Object Product,FormatName,Name | ForEach-Object {$_.Group[0]})
                            Show-AgoraDraftOrderSimulation $window $draft $groups $tariffs
                        }
                        'Vista previa de la carta' {Show-TouchPreview $window $grid $prices $categoryColors}
                        'Simular pedido en Ágora' {if(!$info){$info=& $batchConnection};if($info){Show-AgoraOrderSimulation $window $info.Connection $info.Destination}}
                        'Revisar antes de entregar' {$deliveryReviewItem.PerformClick()}
                    }
                }
                'Publish' {$publishBatchItem.PerformClick()}
                'Diagnostics' {$workspace.Navigation['Mantenimiento'].PerformClick()}
            }
            if($draftState.ClientPath){[void](& $saveDraft)}
        } catch { $review.Text=$_.Exception.GetBaseException().Message }
    })
    if ($draftState.ClientPath -and [IO.File]::Exists($draftState.ClientPath)) {
        & $restoreDraft (Read-CatalogDraft $draftState.ClientPath)
        $draftState.Saved=ConvertTo-Json -InputObject (& $getDraft) -Depth 16 -Compress
        $review.Text="Trabajo recuperado · $ClientName"
    } elseif ($ExistingProducts.Count) {
        & $restoreDraft (Convert-AgoraCatalogToDraft $ExistingProducts)
        $draftState.Saved = ConvertTo-Json -InputObject (& $getDraft) -Depth 16 -Compress
        foreach ($row in $grid.Rows) { $row.Cells[7].Value = 'Ya en Ágora' }
        $summary.Text = "$($grid.Rows.Count) productos cargados desde Ágora"
        $review.Text = 'Se muestra la primera categoría y tarifa de cada producto. En Comparar con Ágora puedes revisar las diferencias.'
    } elseif ($Connected -and !$workspace.RequestAssistant) {
        $window.Add_Shown({
            do {
                $open.PerformClick()
                if (!$grid.Rows.Count -and !$next.Enabled) {
                    if ([Windows.Forms.MessageBox]::Show($window, 'La base está vacía. ¿Quieres seleccionar un documento para empezar?',
                        'Primera importación', 'YesNo', 'Question', 'Button1') -ne 'Yes') {
                        $workspace.Frames['Catálogo'].Continue = $false
                        return
                    }
                }
            } until ($grid.Rows.Count)
        })
    }
    $workspace.OpenCenters = $openCenters
    $workspace.OpenAssistant = { $installationAssistantItem.PerformClick() }
    if ($workspace.RequestAssistant) {
        $workspace.RequestAssistant=$false
        $window.Add_Shown({$installationAssistantItem.PerformClick()})
    }
    $workspace.CanClose = $mayDiscard
    $connectionCard.Enabled = $false
    $changeConnection.Visible = $true
    $workspace.Navigation['Centros y planos'].Enabled = $true
    try { Show-WorkspacePage $window 'Catálogo' } finally {
        $workspace.OpenCenters = $null
        $workspace.OpenAssistant = $null
        $workspace.CanClose = $null
        if (!$connectionCard.IsDisposed -and !$workspace.Frames.Count) {
            $connectionCard.Enabled = $true
            $changeConnection.Visible = $false
        }
        if (!$form.IsDisposed) { $workspace.Navigation['Centros y planos'].Enabled = $false }
    }
}

$agoraServer = 'localhost\AGORA'
$agoraDatabase = 'igtpos'

function New-DatabaseConnectionString($Server, $Database, $User, $Password) {
    $Server=$Server.Trim()
    if ($Server -match '^\d{1,3}(?:\.\d{1,3}){3}$') { $Server="$Server\AGORA" }
    $builder = New-Object System.Data.Odbc.OdbcConnectionStringBuilder
    $builder.Driver = 'ODBC Driver 18 for SQL Server'
    $isLocalAgora = $Server -eq $agoraServer
    # Shared memory keeps this connection on the local Windows host.
    $builder['Server'] = if ($isLocalAgora) { 'lpc:localhost\AGORA' } else { $Server }
    $builder['Database'] = $Database
    $builder['UID'] = $User
    $builder['PWD'] = $Password
    $builder['Encrypt'] = 'Yes'
    $builder['TrustServerCertificate'] = 'No'
    if ($isLocalAgora) { $builder['TrustServerCertificate']='Yes' }
    elseif ($script:TrustedAgoraLan -and $script:TrustedAgoraLan.ContainsKey($Server)) {
        Assert-AgoraPrivateServer $Server
        $builder['TrustServerCertificate']='Yes'
    }
    $builder.ConnectionString
}

function Get-DatabaseSchema($ConnectionString) {
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 15
            $command.CommandText = @'
SELECT
    DB_NAME() AS databaseName,
    (SELECT s.name AS schemaName, t.name AS tableName, c.name AS columnName,
            ty.name AS dataType, c.max_length, c.precision, c.scale,
            c.is_nullable, c.is_identity, c.is_computed,
            c.default_object_id AS defaultObjectId
     FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id
     JOIN sys.columns c ON c.object_id = t.object_id
     JOIN sys.types ty ON ty.user_type_id = c.user_type_id
     WHERE t.is_ms_shipped = 0 ORDER BY s.name, t.name, c.column_id FOR JSON PATH) AS columns,
    (SELECT fk.name, OBJECT_SCHEMA_NAME(f.parent_object_id) AS sourceSchema,
            OBJECT_NAME(f.parent_object_id) AS sourceTable,
            COL_NAME(f.parent_object_id, f.parent_column_id) AS sourceColumn,
            OBJECT_SCHEMA_NAME(f.referenced_object_id) AS targetSchema,
            OBJECT_NAME(f.referenced_object_id) AS targetTable,
            COL_NAME(f.referenced_object_id, f.referenced_column_id) AS targetColumn
     FROM sys.foreign_key_columns f JOIN sys.foreign_keys fk ON fk.object_id = f.constraint_object_id
     ORDER BY fk.name, f.constraint_column_id FOR JSON PATH) AS relationships,
    (SELECT OBJECT_SCHEMA_NAME(i.object_id) AS schemaName, OBJECT_NAME(i.object_id) AS tableName,
            i.name AS indexName, COL_NAME(i.object_id, ic.column_id) AS columnName,
            i.is_primary_key, i.is_unique, ic.key_ordinal
     FROM sys.indexes i JOIN sys.tables t ON t.object_id = i.object_id
     JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id
     WHERE i.is_unique = 1 AND ic.key_ordinal > 0 AND t.is_ms_shipped = 0
     ORDER BY i.object_id, i.index_id, ic.key_ordinal FOR JSON PATH) AS uniqueKeys,
    (SELECT OBJECT_SCHEMA_NAME(p.object_id) AS schemaName, p.name AS procedureName,
            a.name AS parameterName, ty.name AS dataType, a.is_output
     FROM sys.procedures p LEFT JOIN sys.parameters a ON a.object_id = p.object_id
     LEFT JOIN sys.types ty ON ty.user_type_id = a.user_type_id
     WHERE p.is_ms_shipped = 0 ORDER BY p.name, a.parameter_id FOR JSON PATH) AS procedures,
    (SELECT TOP (1) version FROM dbo.DBVersion ORDER BY version DESC) AS agoraSchemaVersion,
    (SELECT DISTINCT Type, OnQuantityChanged, StockControlMode, Origin, PrintMode, CostPriceMode
     FROM dbo.Product WHERE DeletionDate IS NULL AND IsSoldByWeight = 0 AND IsSoldBySizeAndColor = 0
     ORDER BY Type, OnQuantityChanged, StockControlMode, Origin, PrintMode, CostPriceMode FOR JSON PATH) AS productProfiles,
    (SELECT DISTINCT f.IsBase, f.SaleableAsMain, f.SaleableAsAddin, f.Ratio
     FROM dbo.SaleFormat f WHERE f.DeletionDate IS NULL
     ORDER BY f.IsBase, f.SaleableAsMain, f.SaleableAsAddin, f.Ratio FOR JSON PATH) AS formatProfiles,
    (SELECT Id, VatRate, VatType FROM dbo.Vat WHERE Enabled = 1 ORDER BY Id FOR JSON PATH) AS enabledVat,
    (SELECT Id, DefaultPriceListId, CurrentPriceListId FROM dbo.SaleCenter
     WHERE DeletionDate IS NULL ORDER BY Id FOR JSON PATH) AS saleCenterPriceLists,
    (SELECT OBJECT_NAME(parent_id) AS tableName, name, is_disabled, is_instead_of_trigger
     FROM sys.triggers WHERE parent_id IN (OBJECT_ID(N'dbo.Product'), OBJECT_ID(N'dbo.Category'),
         OBJECT_ID(N'dbo.Family'), OBJECT_ID(N'dbo.ProductCategory'), OBJECT_ID(N'dbo.SaleFormat'),
         OBJECT_ID(N'dbo.SaleFormatPrice')) ORDER BY parent_id, name FOR JSON PATH) AS catalogTriggers
FOR JSON PATH, WITHOUT_ARRAY_WRAPPER;
'@
            $reader = $command.ExecuteReader()
            try {
                $json = New-Object System.Text.StringBuilder
                while ($reader.Read()) { [void]$json.Append($reader.GetString(0)) }
                $json.ToString()
            } finally { $reader.Dispose() }
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Get-SqlServerNames {
    $localInstances = Get-Item 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL' -ErrorAction SilentlyContinue
    foreach ($instance in $localInstances.Property) {
        if ($instance -eq 'MSSQLSERVER') { 'localhost' }
        else { "localhost\$instance" }
    }
    $servers = [System.Data.Sql.SqlDataSourceEnumerator]::Instance.GetDataSources()
    foreach ($server in $servers.Rows) {
        if ($server.InstanceName -is [DBNull] -or !$server.InstanceName -or $server.InstanceName -eq 'MSSQLSERVER') {
            $server.ServerName
        } else {
            '{0}\{1}' -f $server.ServerName, $server.InstanceName
        }
    }
}

function Get-SqlDatabaseNames($Server, $User, $Password) {
    $catalog = if ($Server -eq $agoraServer) { $agoraDatabase } else { 'master' }
    $connectionString = New-DatabaseConnectionString $Server $catalog $User $Password
    $connection = New-Object System.Data.Odbc.OdbcConnection($connectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 5
            $command.CommandText = 'SELECT name FROM sys.databases WHERE state = 0 AND HAS_DBACCESS(name) = 1 ORDER BY name'
            $reader = $command.ExecuteReader()
            try {
                while ($reader.Read()) { $reader.GetString(0) }
            } finally {
                $reader.Dispose()
            }
        } finally {
            $command.Dispose()
        }
    } finally {
        $connection.Dispose()
    }
}

[System.Windows.Forms.Application]::EnableVisualStyles()
$form = New-Object System.Windows.Forms.Form
$form.Text = "Gestor de catálogo"
$versionPath = Join-Path $PSScriptRoot 'VersionGestor.json'
if ([IO.File]::Exists($versionPath)) {
    try {
        $installedVersion = [version]([IO.File]::ReadAllText($versionPath) | ConvertFrom-Json -ErrorAction Stop).Version
        if ($installedVersion) { $form.Text += "  ·  v$installedVersion" }
    } catch { Write-Verbose "No se pudo leer la versión instalada." }
}
$form.Font = New-Object System.Drawing.Font('Segoe UI', 10)
$form.ClientSize = New-Object System.Drawing.Size(1022, 486)
$form.BackColor = $canvas
$form.ForeColor = $navy
$form.AutoScaleMode = 'Font'
$form.FormBorderStyle = 'Sizable'
$form.MaximizeBox = $true
$form.StartPosition = 'CenterScreen'
Add-WindowHeader $form 'Conexión a Ágora' 'Configura el acceso a tu instalación'
$connectionHeader = $form.Controls[0]

$connectionCard = New-Object Windows.Forms.Panel
$connectionCard.SetBounds(24, 109, 644, 263)
$connectionCard.BackColor = $white
Set-CatalogRoundedControl $connectionCard 10
$form.Controls.Add($connectionCard)
$connectionTitle = New-Object Windows.Forms.Label
$connectionTitle.Text = 'Datos de conexión'
$connectionTitle.Font = New-Object Drawing.Font('Segoe UI Semibold', 13)
$connectionTitle.SetBounds(22, 16, 590, 27)
$connectionCard.Controls.Add($connectionTitle)

$fields = @{}
$row = 0
foreach ($name in @('Servidor', 'Usuario', 'Contraseña', 'Base de datos')) {
    $top = 52 + 37 * $row
    $label = New-Object System.Windows.Forms.Label
    $label.Text = if ($name -eq 'Servidor') { 'Servidor / IP' } else { $name }
    $label.SetBounds(22, ($top + 3), 128, 24)
    if ($name -in @('Servidor', 'Base de datos')) {
        $inputBox = New-Object System.Windows.Forms.ComboBox
        $inputBox.DropDownStyle = 'DropDown'
    } else {
        $inputBox = New-Object System.Windows.Forms.TextBox
        $inputBox.UseSystemPasswordChar = ($name -eq 'Contraseña')
    }
    $inputBox.AccessibleName = $name
    $inputBox.SetBounds(150, $top, 315, 26)
    $connectionCard.Controls.Add($label)
    $connectionCard.Controls.Add($inputBox)
    $fields[$name] = $inputBox
    $row++
}

$findServers = New-Object System.Windows.Forms.Button
$findServers.Text = 'Buscar servidores'
$findServers.SetBounds(479, 51, 143, 28)
Set-ButtonStyle $findServers
$connectionCard.Controls.Add($findServers)

$loadDatabases = New-Object System.Windows.Forms.Button
$loadDatabases.Text = 'Cargar bases'
$loadDatabases.SetBounds(479, 162, 143, 28)
Set-ButtonStyle $loadDatabases
$connectionCard.Controls.Add($loadDatabases)

$button = New-Object System.Windows.Forms.Button
$button.Text = 'Probar conexión'
$button.SetBounds(270, 207, 158, 38)
Set-ButtonStyle $button
$connectionCard.Controls.Add($button)

$import = New-Object System.Windows.Forms.Button
$import.Text = 'Abrir catálogo'
$import.SetBounds(440, 207, 182, 38)
Set-ButtonStyle $import -Primary
$openCatalog = {
    $server = $fields['Servidor'].Text.Trim()
    $database = $fields['Base de datos'].Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    if (!$server -or !$database -or !$user) {
        $status.Text = 'Completa el servidor, la base de datos y el usuario.'
        return
    }
    if (!$fields['Contraseña'].Text) { $fields['Contraseña'].Text = [string](Read-CatalogPassword $form) }
    if (!$fields['Contraseña'].Text) { return }
    try {
        $form.UseWaitCursor = $true
        $status.Text = 'Leyendo el catálogo de Ágora…'
        $status.Refresh()
        $connectionString = New-DatabaseConnectionString $server $database $user $fields['Contraseña'].Text
        $existing = @(Read-AgoraCatalog $connectionString)
        Set-AgoraOpsConnection $connectionString "$server / $database"
        $status.Text = if ($existing.Count) { "$($existing.Count) productos activos en Ágora." } else { 'La base no tiene productos activos.' }
        $form.UseWaitCursor = $false
        Show-CatalogWindow $existing -Connected -ClientName ([string]$clientToOpen)
    } catch {
        $status.Text = 'No se pudo abrir el catálogo. Comprueba la conexión con Ágora.'
        [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.GetBaseException().Message, 'Abrir catálogo', 'OK', 'Warning')
    } finally { $form.UseWaitCursor = $false }
}
$import.Add_Click($openCatalog)
$connectionCard.Controls.Add($import)
$form.AcceptButton = $import

$toolsButton = New-CatalogAction 'Herramientas  ▾' 22 207 158
$toolsButton.AccessibleName = 'Herramientas de mantenimiento'
$toolsMenu = New-Object Windows.Forms.ContextMenuStrip
$toolsMenu.Font = $form.Font
$versionReport=$toolsMenu.Items.Add('Exportar versión instalada…')
$versionReport.Add_Click({
    $save=[Windows.Forms.SaveFileDialog]::new()
    try {
        $save.FileName="$env:COMPUTERNAME.gestor.json"
        $save.Filter='Informe de instalación|*.gestor.json'
        if($save.ShowDialog($form) -eq 'OK'){
            [IO.File]::WriteAllText($save.FileName,(@{Equipo=$env:COMPUTERNAME;Version=[string]$installedVersion;Fecha=[datetime]::UtcNow.ToString('o')}|ConvertTo-Json))
        }
    }catch{[void][Windows.Forms.MessageBox]::Show($_.Exception.Message)}finally{$save.Dispose()}
})
$exportSchema = $toolsMenu.Items.Add('Exportar esquema…')
$diagnoseProduct = $toolsMenu.Items.Add('Diagnosticar edición…')
[void]$toolsMenu.Items.Add((New-Object Windows.Forms.ToolStripSeparator))
$repairProduct = $toolsMenu.Items.Add('Reparar ficha…')
$repairBatch = $toolsMenu.Items.Add('Reparación masiva…')
[void]$toolsMenu.Items.Add((New-Object Windows.Forms.ToolStripSeparator))
$checkGlobaltec = $toolsMenu.Items.Add('Comprobar cuenta Globaltec…')
$createGlobaltec = $toolsMenu.Items.Add('Crear Globaltec…')
$toolsButton.ContextMenuStrip = $toolsMenu
$toolsButton.Add_Click({ $toolsMenu.Show($toolsButton, 0, $toolsButton.Height) })
$connectionCard.Controls.Add($toolsButton)

$status = New-Object System.Windows.Forms.Label
$status.SetBounds(36, 389, 616, 38)
Set-CatalogStatusStyle $status
$status.ForeColor = $muted
$status.Text = 'Introduce tus datos de conexión para abrir el catálogo.'
$form.Controls.Add($status)

$installationPath = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'GestorCatalogoAgora\instalaciones.json'
$readInstallations = {
    if ([IO.File]::Exists($installationPath)) {
        @([IO.File]::ReadAllText($installationPath) | ConvertFrom-Json -ErrorAction Stop) | Where-Object { $_.Name -and $_.Server -and $_.Database -and $_.User }
    }
}
$savedSitesCard = [Windows.Forms.Panel]::new()
$savedSitesCard.SetBounds(686,109,312,263)
$savedSitesCard.Anchor='Top, Left, Right'
$savedSitesCard.BackColor=$white
Set-CatalogRoundedControl $savedSitesCard 10
$savedSitesTitle=[Windows.Forms.Label]::new()
$savedSitesTitle.Text='Instalaciones guardadas'
$savedSitesTitle.Font=[Drawing.Font]::new('Segoe UI Semibold',13)
$savedSitesTitle.SetBounds(16,16,280,29)
$savedSites=[Windows.Forms.ListBox]::new()
$savedSites.SetBounds(16,55,280,136)
$savedSites.Anchor='Top, Left, Right'
$savedSites.BorderStyle='None'
$savedSites.BackColor=$canvas
$savedSites.AccessibleName=$savedSitesTitle.Text
$useSite=New-CatalogAction 'Cargar instalación' 16 207 190
$useSite.Enabled=$false
$savedSitesCard.Controls.AddRange(@($savedSitesTitle,$savedSites,$useSite))
$form.Controls.Add($savedSitesCard)
$refreshSavedSites={
    $sites=@(& $readInstallations)
    $savedSites.Items.Clear()
    $savedSites.Tag=$sites
    foreach($site in $sites){[void]$savedSites.Items.Add("$($site.Name) · $($site.Database)")}
    if (!$sites.Count) { [void]$savedSites.Items.Add('Todavía no hay instalaciones guardadas.') }
}
$loadSavedSite={
    param($site)
    if (!$site) { return }
    if ($workspace.Frames.Count) { throw 'Pulsa «Cambiar conexión» antes de cargar otra instalación.' }
    $fields['Contraseña'].Clear()
    $fields['Usuario'].Text=$site.User
    $fields['Servidor'].Text=$site.Server
    $fields['Base de datos'].Text=$site.Database
    $status.Text="«$($site.Name)» · $($site.Server) / $($site.Database). Introduce la contraseña."
}
$savedSites.Add_SelectedIndexChanged({
    $useSite.Enabled=$savedSites.SelectedIndex -ge 0 -and $savedSites.SelectedIndex -lt $savedSites.Tag.Count
})
$useSite.Add_Click({
    if (!$useSite.Enabled) { return }
    try { & $loadSavedSite $savedSites.Tag[$savedSites.SelectedIndex] }
    catch { $status.Text=$_.Exception.GetBaseException().Message }
})
$savedSites.Add_DoubleClick({ $useSite.PerformClick() })
try { & $refreshSavedSites } catch { $status.Text=$_.Exception.GetBaseException().Message }
$installationButton = New-CatalogAction 'Instalaciones guardadas  ▾' 24 433 236
$installationMenu = [Windows.Forms.ContextMenuStrip]::new()
$chooseInstallation = $installationMenu.Items.Add('Elegir instalación…')
$saveInstallation = $installationMenu.Items.Add('Guardar datos actuales…')
$clientWorkspaceItem=$installationMenu.Items.Add('Abrir trabajo de un cliente…')
$clientWorkspaceItem.Add_Click({
    try {
        if($workspace.Frames.Count){throw 'Pulsa «Cambiar conexión» antes de abrir otro cliente.'}
        $sites=@(& $readInstallations)
        if(!$sites.Count){throw 'Guarda primero la instalación del cliente en este menú.'}
        $labels=@($sites | ForEach-Object {"$($_.Name) · $($_.Server) / $($_.Database)"})
        $label=Select-AgoraUserProfile $form $labels 'Abrir trabajo de un cliente'
        if(!$label){return}
        $site=$sites[[Array]::IndexOf($labels,$label)]
        $same=$fields['Servidor'].Text -eq $site.Server -and $fields['Base de datos'].Text -eq $site.Database -and $fields['Usuario'].Text -eq $site.User
        if(!$same){$fields['Contraseña'].Clear()}
        $fields['Servidor'].Text=$site.Server
        $fields['Base de datos'].Text=$site.Database
        $fields['Usuario'].Text=$site.User
        $clientToOpen=[string]$site.Name
        & $openCatalog
    } catch { [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Inicio por cliente','OK','Warning') }
})
$publishSites = $installationMenu.Items.Add('Publicar plantilla de carta en varias sedes…')
$publishSites.Add_Click({
    try { Show-AgoraBatchSites $form @(& $readInstallations) }
    catch { [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Publicar en varias sedes','OK','Warning') }
})
$form.KeyPreview=$true
$form.Add_KeyDown({
    param($sender,$eventArgs)
    if ($eventArgs.KeyCode -ne 'F3') { return }
    $eventArgs.SuppressKeyPress=$true
    try {
        $hostName=$fields['Servidor'].Text.Trim()
        $baseName=$fields['Base de datos'].Text.Trim()
        $accountName=$fields['Usuario'].Text.Trim()
        if (!$hostName -or !$baseName -or !$accountName) { throw 'Completa la conexión a Ágora.' }
        $secret=$fields['Contraseña'].Text
        if (!$secret) { $secret=Read-CatalogPassword $form }
        if ($secret) { Show-AgoraGlobalSearch $form (New-DatabaseConnectionString $hostName $baseName $accountName $secret) "$hostName / $baseName" }
    } catch { [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.GetBaseException().Message,'Buscar productos','OK','Warning') }
})
$installationButton.ContextMenuStrip=$installationMenu
$installationButton.Add_Click({$installationMenu.Show($installationButton,0,$installationButton.Height)})
$chooseInstallation.Add_Click({
    try {
        if ($workspace.Frames.Count) { throw 'Pulsa «Cambiar conexión» para cerrar las secciones abiertas antes de cargar otra instalación.' }
        $installations=@(& $readInstallations)
        if (!$installations.Count) { throw 'Todavía no hay instalaciones guardadas.' }
        $installationLabels=@($installations | ForEach-Object { "$($_.Name) · $($_.Server) / $($_.Database)" })
        $selectedInstallation=Select-AgoraUserProfile $form $installationLabels 'Elegir instalación'
        if (!$selectedInstallation) { return }
        $installation=$installations[[Array]::IndexOf($installationLabels,$selectedInstallation)]
        & $loadSavedSite $installation
    } catch { $status.Text=$_.Exception.GetBaseException().Message }
})
$saveInstallation.Add_Click({
    try {
        $connectionServer=$fields['Servidor'].Text.Trim()
        $connectionDatabase=$fields['Base de datos'].Text.Trim()
        $connectionUser=$fields['Usuario'].Text.Trim()
        if (!$connectionServer -or !$connectionDatabase -or !$connectionUser) { throw 'Completa servidor, base de datos y usuario.' }
        $installationName=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre del cliente o del local.','Guardar instalación').Trim()
        if (!$installationName) { return }
        $installations=@(& $readInstallations)
        if ($installationName -in $installations.Name -and
            [Windows.Forms.MessageBox]::Show($form,"¿Actualizar los datos guardados de «$installationName»?",'Guardar instalación','YesNo','Question','Button2') -ne 'Yes') { return }
        $installations=@($installations | Where-Object Name -ne $installationName)+@([pscustomobject]@{
            Name=$installationName;Server=$connectionServer;Database=$connectionDatabase;User=$connectionUser
        })
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($installationPath))
        Save-CatalogDraft $installationPath @($installations | Sort-Object Name)
        & $refreshSavedSites
        $status.Text="Instalación «$installationName» guardada."
    } catch { $status.Text=$_.Exception.GetBaseException().Message }
})
$form.Controls.Add($installationButton)
Add-Type -AssemblyName Microsoft.VisualBasic

$navigation = Add-CatalogNavigation $form $connectionHeader 'Conexión' $fields['Base de datos'].Text
$viewport = New-Object Windows.Forms.Panel
$viewport.Bounds = $navigation.Content.Bounds
$viewport.Anchor = 'Top, Bottom, Left, Right'
$viewport.AutoScroll = $true
$form.Controls.Add($viewport)
$navigation.Content.Anchor = 'Top, Left'
$navigation.Content.Location = [Drawing.Point]::Empty
$viewport.Controls.Add($navigation.Content)
Set-CatalogSurfaceStyle $navigation.Content
$workspace = @{
    Navigation = $navigation
    Viewport = $viewport
    Pages = @{ 'Conexión' = $navigation.Content }
    PageSizes = @{ 'Conexión' = $navigation.Content.Size }
    Frames = @{}
    Active = 'Conexión'
    CanClose = $null
    OpenCenters = $null
    OpenAssistant = $null
    RequestAssistant = $false
    SaveOffers = $null
}
$screen = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$form.ClientSize = [Drawing.Size]::new([Math]::Min(1216, $screen.Width - 40), [Math]::Min(770, $screen.Height - 75))
$form.MinimumSize = [Drawing.Size]::new(625, 440)
$viewport.Add_Resize({ Resize-WorkspacePage })
$navigation['Catálogo'].Add_Click({
    if ($workspace.Pages.ContainsKey('Catálogo')) { Set-WorkspaceSection 'Catálogo' }
    else { & $openCatalog }
})
$navigation['Asistente'].Add_Click({
    if($workspace.OpenAssistant){
        Set-WorkspaceSection 'Catálogo'
        & $workspace.OpenAssistant
    } else {
        $workspace.RequestAssistant=$true
        try { & $openCatalog } finally {$workspace.RequestAssistant=$false}
    }
})
$navigation['Centros y planos'].Enabled = $false
$navigation['Centros y planos'].Add_Click({
    if ($workspace.Pages.ContainsKey('Centros y planos')) { Set-WorkspaceSection 'Centros y planos' }
    elseif ($workspace.OpenCenters) { & $workspace.OpenCenters }
})
function Open-WorkspaceSetup([string]$PageName, [scriptblock]$ShowPage) {
    if ($workspace.Pages.ContainsKey($PageName)) { Set-WorkspaceSection $PageName; return }
    $server = $fields['Servidor'].Text.Trim()
    $database = $fields['Base de datos'].Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    if (!$server -or !$database -or !$user) {
        Set-WorkspaceSection 'Conexión'
        $status.Text = 'Completa el servidor, la base de datos y el usuario.'
        return
    }
    if (!$fields['Contraseña'].Text) { $fields['Contraseña'].Text = [string](Read-CatalogPassword $form) }
    if (!$fields['Contraseña'].Text) { return }
    try {
        $connectionString = New-DatabaseConnectionString $server $database $user $fields['Contraseña'].Text
        $connectionCard.Enabled = $false
        $changeConnection.Visible = $true
        & $ShowPage $form $connectionString "$server / $database"
    } catch {
        [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.GetBaseException().Message,
            $PageName, 'OK', 'Warning')
    } finally {
        if (!$form.IsDisposed -and !$workspace.Frames.Count) {
            $connectionCard.Enabled = $true
            $changeConnection.Visible = $false
        }
    }
}
$navigation['Usuarios'].Add_Click({
    Open-WorkspaceSetup 'Usuarios' { param($owner,$connectionString,$destination) Show-AgoraUsers $owner $connectionString $destination }
})
$navigation['Puntos de venta'].Add_Click({
    Open-WorkspaceSetup 'Puntos de venta' { param($owner,$connectionString,$destination) Show-AgoraPos $owner $connectionString $destination }
})
$navigation['Mantenimiento'].Add_Click({
    Open-WorkspaceSetup 'Mantenimiento' { param($owner,$connectionString,$destination) Show-AgoraMaintenance $owner $connectionString $destination }
})
$navigation['Servicio'].Add_Click({
    Open-WorkspaceSetup 'Servicio' { param($owner,$connectionString,$destination) Show-AgoraService $owner $connectionString $destination }
})
$navigation['Conexión'].Add_Click({ Set-WorkspaceSection 'Conexión' })
$changeConnection = New-CatalogAction 'Cambiar conexión…' 488 433 180
$changeConnection.Visible = $false
$navigation.Content.Controls.Add($changeConnection)
$changeConnection.Add_Click({
    if ($workspace.CanClose -and !(& $workspace.CanClose)) { return }
    $script:agoraOpsConnection = $null
    foreach ($activeFrame in $workspace.Frames.Values) { $activeFrame.Continue = $false }
})
$opsTimer = [Windows.Forms.Timer]::new()
$opsTimer.Interval = 15000
$opsTimer.Add_Tick({
    if ($script:agoraOpsConnection) {
        try {
            Invoke-AgoraOpsDue $script:agoraOpsConnection.Connection $script:agoraOpsConnection.Destination
        } catch { Write-Debug $_.Exception.GetBaseException().Message }
    }
})
$form.Add_Shown({$opsTimer.Start()})
$form.Add_Disposed({$opsTimer.Dispose()})
$form.Add_FormClosing({
    param($sender, $eventArgs)
    if ($eventArgs.CloseReason -eq 'UserClosing' -and $workspace.CanClose) {
        try {
            if ($workspace.SaveOffers) { & $workspace.SaveOffers }
            $eventArgs.Cancel = !(& $workspace.CanClose)
        } catch {
            $eventArgs.Cancel = $true
            [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.GetBaseException().Message, 'Borrador', 'OK', 'Warning')
        }
    }
    if (!$eventArgs.Cancel) {
        foreach ($activeFrame in $workspace.Frames.Values) { $activeFrame.Continue = $false }
    }
})
Set-WorkspaceSection 'Conexión'
$updateConnectionDestination = {
    $currentServer = $fields['Servidor'].Text.Trim()
    $currentDatabase = $fields['Base de datos'].Text.Trim()
    $navigation.Destination.Text = if ($currentDatabase) {
        "$currentDatabase" + [Environment]::NewLine + "$currentServer"
    } else { 'Ágora' }
    $connectionHeader.Controls[1].Text = if ($currentServer -and $currentDatabase) { "$currentServer / $currentDatabase" }
        else { 'Configura el acceso a tu instalación' }
}
$fields['Base de datos'].Add_TextChanged($updateConnectionDestination)
$fields['Servidor'].Add_TextChanged($updateConnectionDestination)

function Set-ComboItems($Combo, $Items) {
    $previousText = $Combo.Text
    $Combo.Items.Clear()
    foreach ($item in $Items) { [void]$Combo.Items.Add($item) }
    $Combo.Text = $previousText
}

$serverList = $fields['Servidor']
$databaseList = $fields['Base de datos']
$serverList.Text = $agoraServer
$databaseList.Text = $agoraDatabase
$fields['Usuario'].Text = 'sa'
$status.Text = 'Introduce la contraseña de SQL Server y pulsa Abrir catálogo.'
$createGlobaltec.Add_Click({
    $server = $serverList.Text.Trim()
    $database = $databaseList.Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    $password = $fields['Contraseña'].Text
    if (!$server -or !$database -or !$user) { $status.Text = 'Completa los datos de conexión a Ágora.'; return }
    if (!$password) { $password = Read-CatalogPassword $form }
    if (!$password) { return }
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection((New-DatabaseConnectionString $server $database $user $password))
        $connection.ConnectionTimeout = 5
        $connection.Open()
        if (Initialize-AgoraGlobaltec $form $connection) { $status.Text = Get-AgoraGlobaltecStatus $connection }
    } catch { $status.Text = $_.Exception.GetBaseException().Message }
    finally { if ($connection) { $connection.Dispose() } }
})
$checkGlobaltec.Add_Click({
    $server = $serverList.Text.Trim()
    $database = $databaseList.Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    $password = $fields['Contraseña'].Text
    if (!$server -or !$database -or !$user) {
        $status.Text = 'Completa los datos de conexión a Ágora.'
        return
    }
    if (!$password) { $password = Read-CatalogPassword $form }
    if (!$password) { return }
    $check = Read-CatalogPassword $form 'Clave de Globaltec que pusiste en Ágora'
    if (!$check) { return }
    $connection = $null
    try {
        $connection = New-Object System.Data.Odbc.OdbcConnection((New-DatabaseConnectionString $server $database $user $password))
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 5
            $command.CommandText = @'
DECLARE @candidate nvarchar(128) = ?;
SELECT TOP (1)
  CAST(CASE WHEN CONVERT(varbinary(256), u.Password) = CONVERT(varbinary(256), @candidate) THEN 1 ELSE 0 END AS bit),
  CAST(CASE WHEN CONVERT(varbinary(256), u.SmartphonePassword) = CONVERT(varbinary(256), @candidate) THEN 1 ELSE 0 END AS bit),
  CAST(CASE WHEN CONVERT(varbinary(256), u.WebAdminPassword) = CONVERT(varbinary(256), @candidate) THEN 1 ELSE 0 END AS bit),
  COALESCE(p.Name, N'')
FROM dbo.[User] u LEFT JOIN dbo.UserProfile p ON p.Id=u.ProfileId AND p.DeletionDate IS NULL
WHERE u.DeletionDate IS NULL AND LOWER(u.Name)=N'globaltec' ORDER BY u.Id;
'@
            $command.Parameters.Add('candidate', 'NVarChar', 128).Value = $check
            $reader = $command.ExecuteReader()
            try {
                if (!$reader.Read()) { throw 'Globaltec todavía no está guardado en esta base de Ágora.' }
                $report = for ($i = 0; $i -lt 3; $i++) {
                    $name = @('TPV', 'Comandera', 'Administración')[$i]
                    "$name · " + $(if ($reader.GetBoolean($i)) { 'coincidencia directa' } else { 'sin coincidencia directa' })
                }
                $message = (@("Perfil: $($reader.GetString(3))", '') + $report) -join "`r`n"
            } finally { $reader.Dispose() }
        } finally { $command.Dispose() }
        [void][Windows.Forms.MessageBox]::Show($form, $message, 'Comprobación de Globaltec', 'OK', 'Information')
    } catch { $status.Text = $_.Exception.GetBaseException().Message }
    finally { if ($connection) { $connection.Dispose() } }
})
$handleProductSheet = {
    param($sender, $eventArgs)
    $repair = $sender -eq $repairProduct
    $batch = $sender -eq $repairBatch
    $server = $serverList.Text.Trim()
    $database = $databaseList.Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    $password = $fields['Contraseña'].Text
    if (!$server -or !$database -or !$user) {
        $status.Text = 'Completa el servidor, la base de datos y el usuario.'
        return
    }
    if (!$password) { $password = Read-CatalogPassword $form }
    if (!$password) { return }
    try {
        $connectionString = New-DatabaseConnectionString $server $database $user $password
        $form.UseWaitCursor = $true
        if ($batch) {
            $profiles = @(Read-AgoraRepairCandidates $connectionString)
            $candidates = @($profiles | Where-Object { !$_.HasUnit -and !$_.HasSheet })
            $references = @($profiles | Where-Object { $_.HasUnit -and $_.HasSheet })
            $form.UseWaitCursor = $false
            if (!$candidates.Count) { $status.Text = 'No se encontraron fichas con el mismo problema.'; return }
            if (!$references.Count) { throw 'No se encontró un producto completo que pueda servir de referencia.' }
            $referenceId = Select-AgoraBatchRepair $form $candidates $references
            if (!$referenceId) { return }
            $answer = [Windows.Forms.MessageBox]::Show($form,
                "¿Completar las $($candidates.Count) fichas revisadas en $database? El producto de referencia solo se consultará.",
                'Reparación masiva', 'YesNo', 'Question', 'Button2')
            if ($answer -ne 'Yes') { return }
            $form.UseWaitCursor = $true
            $results = @(Repair-AgoraProductBatch $connectionString $candidates $referenceId $status)
            $done = @($results | Where-Object Status -eq 'Reparado').Count
            $skipped = @($results | Where-Object Status -eq 'Omitido').Count
            $failed = @($results | Where-Object Status -eq 'Error').Count
            $status.Text = "$done reparadas · $skipped omitidas · $failed con error"
            $form.UseWaitCursor = $false
            Show-AgoraImportResult $form $results $status.Text 'Resultado de la reparación'
            return
        }
        $products = @(Read-AgoraJson $connectionString 'SELECT Id, Name FROM dbo.Product WHERE DeletionDate IS NULL AND Type = N''P'' ORDER BY Name, Id FOR JSON PATH;')
        $form.UseWaitCursor = $false
        if ($products.Count -lt 2) { throw 'La base seleccionada contiene menos de dos productos activos.' }
        $selected = Select-AgoraDiagnosticProducts $form $products -Repair:$repair
        if (!$selected) { return }
        $importedId = $selected.ImportedId
        $nativeId = $selected.NativeId
        if ($repair) {
            $answer = [Windows.Forms.MessageBox]::Show($form,
                "¿Completar la ficha de «$($selected.ImportedName)» (ID $importedId) en $database? La ficha de referencia solo se consultará.",
                'Reparar ficha de producto', 'YesNo', 'Question', 'Button2')
            if ($answer -ne 'Yes') { return }
            $form.UseWaitCursor = $true
            Repair-AgoraProduct $connectionString $importedId $nativeId
            $status.Text = 'Ficha completada. Vuelve a abrir el producto desde Editar en Ágora.'
            return
        }
        $save = New-Object Windows.Forms.SaveFileDialog
        $save.Filter = 'Diagnóstico JSON|*.json'
        $save.FileName = 'agora-diagnostico-productos.json'
        try {
            if ($save.ShowDialog($form) -ne 'OK') { return }
            $form.UseWaitCursor = $true
            $details = @(Read-AgoraProductDiagnostics $connectionString $importedId $nativeId)
            if ($details.Count -ne 2) { throw 'Uno de los productos seleccionados ya no está activo. Vuelve a cargar la lista.' }
            $diagnostic = @{ Database = $database; ImportedId = $importedId; NativeId = $nativeId; Products = $details }
            [IO.File]::WriteAllText($save.FileName, (ConvertTo-Json -InputObject $diagnostic -Depth 12), [Text.UTF8Encoding]::new($false))
            $status.Text = 'Diagnóstico guardado. La consulta fue de solo lectura.'
        } finally { $save.Dispose() }
    } catch {
        $status.Text = $_.Exception.GetBaseException().Message
    } finally { $form.UseWaitCursor = $false }
}
$diagnoseProduct.Add_Click($handleProductSheet)
$repairProduct.Add_Click($handleProductSheet)
$repairBatch.Add_Click($handleProductSheet)
$exportSchema.Add_Click({
    $server = $serverList.Text.Trim()
    $database = $databaseList.Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    $password = $fields['Contraseña'].Text
    if (!$server -or !$database -or !$user -or !$password) {
        $status.Text = 'Completa los cuatro campos para exportar el esquema.'
        return
    }
    try {
        if (Export-AgoraSchemaFile $form (New-DatabaseConnectionString $server $database $user $password) $database) {
            $status.Text = 'Diagnóstico exportado. Incluye estructura y configuración técnica del catálogo.'
        }
    } catch {
        $status.Text = $_.Exception.GetBaseException().Message
    }
})
$serverList.Add_TextChanged({
    $databaseList.Items.Clear()
    $databaseList.Text = if ($serverList.Text.Trim() -eq $agoraServer) { $agoraDatabase } else { '' }
})
$fields['Usuario'].Add_TextChanged({ Set-ComboItems $databaseList @() })
$fields['Contraseña'].Add_TextChanged({ Set-ComboItems $databaseList @() })

$searchServers = {
    $form.UseWaitCursor = $true
    $status.Text = 'Buscando instancias de SQL Server…'
    $status.Refresh()
    try {
        $names = @(Get-SqlServerNames | Where-Object { $_ } | Sort-Object -Unique)
        Set-ComboItems $serverList $names
        $status.Text = if ($names.Count) { 'Selecciona un servidor o escribe su nombre.' }
        else { 'No se detectaron servidores. Puedes escribir el nombre o la dirección.' }
    } catch {
        $status.Text = 'No se pudo completar la búsqueda. Escribe el nombre o la dirección del servidor.'
    } finally {
        $form.UseWaitCursor = $false
    }
}

$listDatabases = {
    $server = $serverList.Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    $password = $fields['Contraseña'].Text
    if (!$server -or !$user -or !$password) {
        $status.Text = 'Indica el servidor, el usuario y la contraseña para cargar las bases de datos.'
        return
    }
    $form.UseWaitCursor = $true
    $status.Text = 'Cargando bases de datos…'
    $status.Refresh()
    try {
        $names = @(Get-SqlDatabaseNames $server $user $password)
        Set-ComboItems $databaseList $names
        $status.Text = if ($names.Count) { 'Selecciona una base de datos o escribe su nombre.' }
        else { 'No hay bases de datos visibles con este usuario. Puedes escribir el nombre.' }
    } catch {
        $status.Text = 'No se pudo cargar la lista. Revisa la conexión o escribe el nombre de la base de datos.'
    } finally {
        $form.UseWaitCursor = $false
    }
}

$findServers.Add_Click({
    & $searchServers
    if ($serverList.Items.Count) { $serverList.DroppedDown = $true }
})
$serverList.Add_DropDown({ if (!$serverList.Items.Count) { & $searchServers } })
$loadDatabases.Add_Click({
    & $listDatabases
    if ($databaseList.Items.Count) { $databaseList.DroppedDown = $true }
})
$databaseList.Add_DropDown({ if (!$databaseList.Items.Count) { & $listDatabases } })

$button.Add_Click({
    $server = $fields['Servidor'].Text.Trim()
    $database = $fields['Base de datos'].Text.Trim()
    $user = $fields['Usuario'].Text.Trim()
    $password = $fields['Contraseña'].Text
    if (!$server -or !$database -or !$user -or !$password) {
        $status.Text = 'Completa los cuatro campos.'
        return
    }

    $connection = New-Object System.Data.Odbc.OdbcConnection
    $form.UseWaitCursor = $true
    $status.Text = 'Conectando…'
    $status.Refresh()
    try {
        $connection.ConnectionString = New-DatabaseConnectionString $server $database $user $password
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $status.Text = 'Conexión correcta.'
        $fields['Contraseña'].Clear()
    } catch {
        $cause = $_.Exception.GetBaseException()
        $state = if ($cause -is [System.Data.Odbc.OdbcException] -and $cause.Errors.Count) {
            $cause.Errors[0].SQLState
        }
        $status.Text = switch ($state) {
            '28000' { 'Acceso rechazado. Revisa el usuario, la contraseña y sus permisos.' }
            'IM002' { 'No se encontró ODBC Driver 18 for SQL Server.' }
            '08001' { 'No se pudo conectar. Revisa el servidor, la red y el certificado TLS.' }
            'HYT00' { 'Se agotó el tiempo de espera. Revisa el servidor y la red.' }
            default { 'No se pudo abrir la base de datos. Revisa los datos y los permisos.' }
        }
    } finally {
        $connection.Dispose()
        $form.UseWaitCursor = $false
    }
})

$form.Add_Shown({ $fields['Contraseña'].Select() })
try {
    [void]$form.ShowDialog()
} finally {
    $form.Dispose()
    $toolsMenu.Dispose()
}
