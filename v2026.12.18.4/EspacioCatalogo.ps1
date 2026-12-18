function New-CatalogDialog($Owner, $Title, $Subtitle) {
    $dialog = New-Object Windows.Forms.Form
    $dialog.Text = $Title
    $dialog.Font = $Owner.Font
    $dialog.StartPosition = 'CenterParent'
    $dialog.ClientSize = [Drawing.Size]::new(1022, 636)
    $dialog.MinimumSize = [Drawing.Size]::new(820, 490)
    $dialog.BackColor = $canvas
    $dialog.ForeColor = $navy
    $dialog.AutoScaleMode = 'Font'
    Add-WindowHeader $dialog $Title $Subtitle
    $dialog.Add_Shown({ param($sender,$eventArgs) Set-CatalogSurfaceStyle $sender })
    $dialog
}

function New-CatalogAction($Text, $X, $Y, $Width, [switch]$Primary) {
    $control = New-Object Windows.Forms.Button
    $control.Text = $Text
    $control.SetBounds($X, $Y, $Width, 36)
    Set-ButtonStyle $control -Primary:$Primary
    $control
}

function Get-AgoraHistoryFolder {
    Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'GestorCatalogoAgora\Historial'
}

function Start-AgoraHistory($Destination, $Action, $Target, $Changes) {
    $folder = Get-AgoraHistoryFolder
    [void][IO.Directory]::CreateDirectory($folder)
    $path = Join-Path $folder ([Guid]::NewGuid().ToString('N') + '.json')
    $record = [ordered]@{
        Date = [DateTimeOffset]::Now.ToString('o'); Destination = $Destination
        Action = $Action; Target = $Target; State = 'Pendiente de confirmar'
        Changes = $Changes; Result = $null
    }
    Save-CatalogDraft $path $record
    @{ Path = $path; Record = $record }
}

function Complete-AgoraHistory($Entry, $Result) {
    $Entry.Record.State = 'Publicado'
    $Entry.Record.Result = $Result
    Save-CatalogDraft $Entry.Path $Entry.Record
}

function Restore-AgoraAddonPrice($ConnectionString, $Price) {
    $ErrorActionPreference = 'Stop'
    if ($null -eq $Price.CurrentPrice -or [decimal]$Price.CurrentPrice -notin @(0, 1) -or !$Price.UpdatedAt) {
        throw 'Este cambio no se puede recuperar desde el historial.'
    }
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandText = @'
SET NOCOUNT ON;
UPDATE fp SET Addin = CONVERT(decimal(18,3), ?), UpdatedAt = SYSUTCDATETIME()
FROM dbo.SaleFormatPrice fp
JOIN dbo.SaleFormat f ON f.Id = fp.SaleFormatId AND f.DeletionDate IS NULL
JOIN dbo.PriceList list ON list.Id = fp.PriceListId AND list.DeletionDate IS NULL
WHERE fp.SaleFormatId = ? AND fp.PriceListId = ? AND fp.Addin = CONVERT(decimal(18,3), ?)
  AND fp.UpdatedAt = CONVERT(datetime2, ?, 126)
  AND EXISTS (SELECT 1 FROM dbo.DBVersion WHERE version = '910.0.0');
SELECT @@ROWCOUNT;
'@
            $culture = [Globalization.CultureInfo]::InvariantCulture
            $previous = if ($null -eq $Price.Previous) { [DBNull]::Value } else { ([decimal]$Price.Previous).ToString($culture) }
            $command.Parameters.Add('previous', 'NVarChar', 24).Value = $previous
            $command.Parameters.Add('format', 'Int').Value = [int]$Price.FormatId
            $command.Parameters.Add('tariff', 'Int').Value = [int]$Price.TariffId
            $command.Parameters.Add('current', 'NVarChar', 24).Value = ([decimal]$Price.CurrentPrice).ToString($culture)
            $command.Parameters.Add('updatedAt', 'NVarChar', 33).Value = [string]$Price.UpdatedAt
            if ([int]$command.ExecuteScalar() -ne 1) { throw 'El precio ya cambió o la tarifa dejó de estar activa.' }
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Show-AgoraHistory($Owner, $Destination, [scriptblock]$GetConnection, [switch]$Users) {
    $dialog = New-CatalogDialog $Owner 'Historial de publicaciones' 'Consulta el destino, los valores anteriores y el resultado de cada publicación'
    $list = New-CatalogGrid
    $list.ReadOnly = $true
    $list.SetBounds(24, 104, 974, 230)
    $list.Anchor = 'Top, Left, Right'
    foreach ($label in @('Fecha', 'Operación', 'Destino', 'Estado')) { [void]$list.Columns.Add($label, $label) }
    $details = New-Object Windows.Forms.TextBox
    $details.SetBounds(24, 348, 974, 210)
    $details.Anchor = 'Top, Bottom, Left, Right'
    $details.Multiline = $true
    $details.ReadOnly = $true
    $details.ScrollBars = 'Vertical'
    $prices = New-Object Windows.Forms.ComboBox
    $prices.SetBounds(24, 581, 496, 28)
    $prices.Anchor = 'Bottom, Left'
    $prices.DropDownStyle = 'DropDownList'
    $prices.AccessibleName = 'Precio de añadido que se puede recuperar'
    $restore = New-CatalogAction 'Recuperar precio' 533 575 160
    $restore.Anchor = 'Bottom, Left'
    $restore.Enabled = $false
    $undoBatch = New-CatalogAction 'Deshacer lote de precios' 715 575 226
    $undoBatch.Anchor = 'Bottom, Left'
    $undoBatch.Enabled = $false
    $dialog.Controls.AddRange(@($list, $details, $prices, $restore, $undoBatch))
    if ($Users) {
        $dialog.Text = 'Historial de usuarios'
        $dialog.Controls[0].Controls[0].Text = 'Historial de usuarios'
        $prices.Visible = $restore.Visible = $undoBatch.Visible = $false
    }
    $folder = Get-AgoraHistoryFolder
    if ([IO.Directory]::Exists($folder)) {
        foreach ($file in (Get-ChildItem -LiteralPath $folder -Filter '*.json' -File | Sort-Object LastWriteTime -Descending)) {
            try {
                $item = [IO.File]::ReadAllText($file.FullName) | ConvertFrom-Json -ErrorAction Stop
                if ($Users -and ($item.Destination -ne $Destination -or $item.Action -notlike 'Usuarios · *')) { continue }
                $loggedDate = if ($item.Date -is [datetime] -or $item.Date -is [DateTimeOffset]) { [DateTimeOffset]$item.Date }
                    else { [DateTimeOffset]::Parse($item.Date) }
                $date = $loggedDate.ToLocalTime().ToString('dd/MM/yyyy HH:mm')
                $index = $list.Rows.Add(@($date, [string]$item.Action, [string]$item.Destination, [string]$item.State))
                $list.Rows[$index].Tag = $item
            } catch { continue }
        }
    }
    $refresh = {
        $undoBatch.Enabled = $false
        $prices.Items.Clear()
        $prices.Tag = @()
        $entry = $list.CurrentRow.Tag
        if (!$entry) { $details.Text = 'Aún no hay publicaciones registradas.'; $restore.Enabled = $false; return }
        $details.Text = "$($entry.Target)`r`n`r`n" + (ConvertTo-Json -InputObject $entry.Changes -Depth 12) + "`r`n`r`n" +
            (ConvertTo-Json -InputObject $entry.Result -Depth 12)
        if ($entry.Destination -eq $Destination -and $entry.State -eq 'Publicado' -and $entry.Action -in 'Añadidos para Copa','Añadidos para Copa y Botella') {
            $prices.Tag = @($entry.Result.PriceChanges | Where-Object { $_ })
            foreach ($price in $prices.Tag) {
                $old = if ($null -eq $price.Previous) { 'sin precio' } else { "$($price.Previous) €" }
                [void]$prices.Items.Add("$($price.Format) · $($price.Tariff) · $($price.CurrentPrice) € → $old")
            }
        }
        $undoBatch.Enabled = $null -ne $GetConnection -and $entry.Destination -eq $Destination -and
            $entry.State -eq 'Publicado' -and $entry.Action -eq 'Precios de añadidos en bloque' -and
            @($entry.Result.AddonPriceBatch | Where-Object { $_ }).Count -gt 0
        if ($prices.Items.Count) { $prices.SelectedIndex = 0 }
        $restore.Enabled = $prices.Items.Count -gt 0
    }
    $list.Add_CurrentCellChanged({ & $refresh })
    $restore.Add_Click({
        if ($prices.SelectedIndex -lt 0) { return }
        $price = $prices.Tag[$prices.SelectedIndex]
        $old = if ($null -eq $price.Previous) { 'sin precio' } else { "$($price.Previous) €" }
        if ([Windows.Forms.MessageBox]::Show($dialog,
            "¿Recuperar el precio anterior de «$($price.Format)» en «$($price.Tariff)» ($old)?",
            'Recuperar precio', 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
        try {
            $connectionString = & $GetConnection $dialog
            if (!$connectionString) { return }
            $log = Start-AgoraHistory $Destination 'Recuperar precio de añadido' "$($price.Format) · $($price.Tariff)" @{ Before = $price.CurrentPrice; After = $price.Previous }
            Restore-AgoraAddonPrice $connectionString $price
            Complete-AgoraHistory $log 'Precio de añadido recuperado.'
            [void][Windows.Forms.MessageBox]::Show($dialog, 'Precio de añadido recuperado.', 'Historial', 'OK', 'Information')
        } catch {
            [void][Windows.Forms.MessageBox]::Show($dialog, $_.Exception.GetBaseException().Message, 'Historial', 'OK', 'Warning')
        }
    })

    $undoBatch.Add_Click({
        $entry = $list.CurrentRow.Tag
        $changes = @($entry.Result.AddonPriceBatch | Where-Object { $_ })
        if (!$undoBatch.Enabled -or !$changes.Count) { return }
        if ([Windows.Forms.MessageBox]::Show($dialog,"¿Recuperar $($changes.Count) precios de añadido en $Destination?",
            'Deshacer lote de precios','YesNo','Question','Button2') -ne 'Yes') { return }
        try {
            $connectionString = & $GetConnection $dialog
            if (!$connectionString) { return }
            $request = New-ServiceXml 'undoAddonPrices' @{}
            $culture = [Globalization.CultureInfo]::InvariantCulture
            foreach ($change in $changes) {
                $node = $request.DocumentElement.AppendChild($request.CreateElement('target'))
                $node.SetAttribute('format',[string]$change.FormatId)
                $node.SetAttribute('tariff',[string]$change.TariffId)
                $node.SetAttribute('stamp',[string]$change.Stamp)
                $node.SetAttribute('current',([decimal]$change.CurrentPrice).ToString($culture))
                if ($null -ne $change.Previous) { $node.SetAttribute('previous',([decimal]$change.Previous).ToString($culture)) }
            }
            $log = Start-AgoraHistory $Destination 'Deshacer lote de precios de añadidos' $entry.Target @{ Publicacion=$entry.Date; Precios=$changes }
            $restored = Invoke-AgoraXmlSql $connectionString 'ServicioAgora.sql' $request.OuterXml
            Complete-AgoraHistory $log @{ Restored=$restored }
            $undoBatch.Enabled = $false
            [void][Windows.Forms.MessageBox]::Show($dialog,"Se recuperaron $restored precios de añadido.",'Historial','OK','Information')
        } catch {
            [void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.GetBaseException().Message,'Historial','OK','Warning')
        }
    })
    if ($list.Rows.Count) { $list.CurrentCell = $list.Rows[0].Cells[0] }
    & $refresh
    try { [void]$dialog.ShowDialog($Owner) } finally { $dialog.Dispose() }
}

function Read-CatalogPassword($Owner, [string]$LabelText = 'Contraseña de SQL Server') {
    $prompt = New-Object Windows.Forms.Form
    $prompt.Text = 'Conectar con Ágora'
    $prompt.Font = $Owner.Font
    $prompt.BackColor = $canvas
    $prompt.ForeColor = $Owner.ForeColor
    $prompt.ClientSize = [Drawing.Size]::new(360, 146)
    $prompt.StartPosition = 'CenterParent'
    $prompt.FormBorderStyle = 'FixedDialog'
    $prompt.MaximizeBox = $false
    $prompt.MinimizeBox = $false
    $label = New-Object Windows.Forms.Label
    $label.Text = $LabelText
    $label.SetBounds(20, 17, 320, 24)
    $secret = New-Object Windows.Forms.TextBox
    $secret.UseSystemPasswordChar = $true
    $secret.SetBounds(20, 45, 320, 28)
    $accept = New-CatalogAction 'Conectar' 222 91 118 -Primary
    $accept.DialogResult = 'OK'
    $cancel = New-CatalogAction 'Cancelar' 94 91 118
    $cancel.DialogResult = 'Cancel'
    $prompt.Controls.AddRange(@($label, $secret, $accept, $cancel))
    $prompt.AcceptButton = $accept
    $prompt.CancelButton = $cancel
    $prompt.ActiveControl = $secret
    try { if ($prompt.ShowDialog($Owner) -eq 'OK') { $secret.Text } }
    finally { $secret.Clear(); $prompt.Dispose() }
}

function Read-AgoraJson($ConnectionString, [string]$Sql) {
    $ErrorActionPreference = 'Stop'
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 30
            $command.CommandText = $Sql
            $reader = $command.ExecuteReader()
            try {
                $json = New-Object Text.StringBuilder
                while ($reader.Read()) { [void]$json.Append($reader.GetString(0)) }
                if ($json.Length) {
                    $records = ConvertFrom-Json $json.ToString() -ErrorAction Stop
                    foreach ($record in $records) { $record }
                }
            } finally { $reader.Dispose() }
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Read-AgoraCatalog($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
SET NOCOUNT ON;
SELECT p.Id, p.Name, family.Name AS family, pt.Name AS preparationType, po.Name AS preparationOrder,
 (SELECT cat.Name AS name, parent.Name AS parent, cat.StyleBackColor AS color
  FROM dbo.ProductCategory pc JOIN dbo.Category cat ON cat.Id=pc.CategoryId AND cat.DeletionDate IS NULL
  LEFT JOIN dbo.Category parent ON parent.Id=cat.ParentCategoryId
  WHERE pc.ProductId=p.Id ORDER BY cat.Id FOR JSON PATH) AS categories,
 (SELECT f.Name AS name, f.StyleText AS label, f.StyleBackColor AS color, f.IsBase AS isBase,
         f.SaleableAsMain AS sellable,
    (SELECT list.Name AS tariff, fp.Main AS price FROM dbo.SaleFormatPrice fp
     JOIN dbo.PriceList list ON list.Id=fp.PriceListId AND list.DeletionDate IS NULL
     WHERE fp.SaleFormatId=f.Id ORDER BY list.Id FOR JSON PATH, INCLUDE_NULL_VALUES) AS prices
  FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL
  ORDER BY f.IsBase DESC, f.Priority, f.Id FOR JSON PATH) AS formats
FROM dbo.Product p LEFT JOIN dbo.Family family ON family.Id=p.FamilyId
LEFT JOIN dbo.PreparationType pt ON pt.Id=p.PreparationTypeId
LEFT JOIN dbo.PreparationOrder po ON po.Id=p.PreparationOrderId
WHERE p.DeletionDate IS NULL AND p.Type=N'P'
ORDER BY p.Name FOR JSON PATH;
'@
}

function Test-AgoraMixedDrink($Format) {
    $spirits = '\b(?:cubatas?|combinados?|destilados?|rones?|ron|whisk(?:y|ey|ies|eys)|ginebras?|gin|vodkas?|tequilas?|mezcales?|mezcal|licor(?:es)?|brand(?:y|ies)|co[nñ]ac|bourbon|aguardientes?|orujo|cacha[çc]a)\b'
    foreach ($category in $Format.Categories) {
        if ($category.Name -match $spirits -or $category.Parent -match $spirits) { return $true }
    }
    ($Format.Product -match $spirits) -or [bool](Get-SpiritSubcategory $Format.Product '')
}

function Get-AgoraMixerCandidates($ConnectionString) {
    $ErrorActionPreference = 'Stop'
    $formats = @(Read-AgoraJson $ConnectionString @'
SELECT f.Id, f.Name, f.StyleText AS Label, f.IsBase, f.SaleableAsMain, p.Id AS ProductId, p.Name AS Product,
       (SELECT c.Name, parent.Name AS Parent FROM dbo.ProductCategory pc JOIN dbo.Category c ON c.Id=pc.CategoryId
        LEFT JOIN dbo.Category parent ON parent.Id=c.ParentCategoryId AND parent.DeletionDate IS NULL
        WHERE pc.ProductId=p.Id AND c.DeletionDate IS NULL FOR JSON PATH) AS Categories,
       (SELECT r.Id, r.Name, (SELECT COUNT(*) FROM dbo.AddinRoleAddin a
         JOIN dbo.SaleFormat af ON af.Id=a.AddinId AND af.DeletionDate IS NULL
         JOIN dbo.Product ap ON ap.Id=af.ProductId AND ap.DeletionDate IS NULL
         WHERE a.AddinRoleId=r.Id) AS OptionCount
        FROM dbo.AddinRole r WHERE r.SaleFormatId=f.Id ORDER BY r.Id FOR JSON PATH) AS Groups
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId
WHERE f.DeletionDate IS NULL AND p.DeletionDate IS NULL AND p.Type=N'P'
ORDER BY p.Name, f.Priority, f.Id FOR JSON PATH;
'@)
    $sellable = @($formats | Where-Object SaleableAsMain)
    $cups = @($sellable | Where-Object {
        (Test-AgoraMixedDrink $_) -and (([string]$_.Label).Trim() -eq 'Copa' -or $_.Name -match ' · Copa$')
    })
    $mixers = @($sellable | Where-Object {
        @($_.Categories | Where-Object Name -match '^refrescos?$').Count -or
        (($_.Product + ' ' + $_.Label) -replace '[\s.-]', '') -match 'cocacola|pepsi|fanta|sprite|7up|aquarius|nestea|tonica|gingerale|monster|monter|redbul'
    })
    $bottles = @($sellable | Where-Object {
        (Test-AgoraMixedDrink $_) -and (([string]$_.Label).Trim() -eq 'Botella' -or $_.Name -match ' · Botella$')
    })
    @{ Cups=$cups; Bottles=$bottles; Mixers=$mixers }
}

function Confirm-AgoraPublished($Check) {
    $ErrorActionPreference='Stop'
    try {
        $differences=@(& $Check)
        if ($differences.Count) { return "Publicado · diferencias: $($differences -join ' | ')" }
        'Verificado en Ágora'
    } catch { "Publicado · lectura pendiente: $($_.Exception.GetBaseException().Message)" }
}

function Get-AgoraPriceVerification($ConnectionString,$Expected) {
    $ids=@($Expected | ForEach-Object {[int]$_.FormatId} | Sort-Object -Unique)
    if (!$ids.Count) { return }
    $actual=@(Read-AgoraJson $ConnectionString @"
SELECT fp.SaleFormatId AS FormatId,fp.PriceListId AS TariffId,fp.Main AS Price
FROM dbo.SaleFormatPrice fp JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
JOIN dbo.SaleFormat f ON f.Id=fp.SaleFormatId AND f.DeletionDate IS NULL AND f.SaleableAsMain=1
WHERE fp.SaleFormatId IN ($($ids -join ',')) FOR JSON PATH;
"@)
    foreach($check in $Expected){
        $found=@($actual | Where-Object {$_.FormatId -eq $check.FormatId -and $_.TariffId -eq $check.TariffId})
        if ($found.Count -ne 1 -or $null -eq $found[0].Price -or [decimal]$found[0].Price -ne [decimal]$check.Amount) {
            $value=if($found.Count -eq 1 -and $null -ne $found[0].Price){"$($found[0].Price) €"}else{'sin precio único'}
            "$($check.Name) · $($check.Tariff) · esperado $($check.Amount) €, leído $value"
        }
    }
}

function Get-AgoraMixerVerification($ConnectionString,$CupFormats,$BottleFormats,$Chosen,[bool]$Required) {
    $requested=@($CupFormats)+@($BottleFormats)
    $ids=@($requested | ForEach-Object {[int]$_.Id})
    $data=@(Read-AgoraJson $ConnectionString @"
SELECT f.Id,f.AskForAddins,f.SaleableAsMain,
 (SELECT r.MinAddins,r.MaxAddins,
    (SELECT a.AddinId AS Id, ap.Name AS Product, af.SaleableAsAddin,
       CASE WHEN CONCAT(ap.Name,N' ',af.Name,N' ',af.StyleText) COLLATE Latin1_General_CI_AI LIKE N'%monster%'
          OR CONCAT(ap.Name,N' ',af.Name,N' ',af.StyleText) COLLATE Latin1_General_CI_AI LIKE N'%monter%' THEN 1 ELSE 0 END AS Expected,
       (SELECT pl.Name AS Tariff,fp.Addin AS Amount FROM dbo.PriceList pl LEFT JOIN dbo.SaleFormatPrice fp
        ON fp.PriceListId=pl.Id AND fp.SaleFormatId=af.Id WHERE pl.DeletionDate IS NULL FOR JSON PATH) AS Prices
     FROM dbo.AddinRoleAddin a
     JOIN dbo.SaleFormat af ON af.Id=a.AddinId AND af.DeletionDate IS NULL
     JOIN dbo.Product ap ON ap.Id=af.ProductId AND ap.DeletionDate IS NULL
     WHERE a.AddinRoleId=r.Id FOR JSON PATH) AS Options
  FROM dbo.AddinRole r WHERE r.SaleFormatId=f.Id AND UPPER(r.Name)=N'REFRESCOS' FOR JSON PATH) AS Groups
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
WHERE f.Id IN ($($ids -join ',')) AND f.DeletionDate IS NULL FOR JSON PATH;
"@)
    foreach($target in $requested){
        $format=$data | Where-Object Id -eq $target.Id | Select-Object -First 1
        $bottle=$target.Id -in $BottleFormats.Id
        $min=if($bottle){1}else{[int]$Required}
        $max=if($bottle){10}else{1}
        $label="$($target.Product) · $(if($bottle){'Botella'}else{'Copa'})"
        if(!$format.SaleableAsMain -or !$format.AskForAddins -or @($format.Groups | Where-Object {$_}).Count -ne 1){
            "$label · no solicita un grupo único de refrescos"
            continue
        }
        $group=$format.Groups | Select-Object -First 1
        if($group.MinAddins -ne $min -or $group.MaxAddins -ne $max){
            "$label · esperado $min a $max, leído $($group.MinAddins) a $($group.MaxAddins)"
        }
        foreach($option in $Chosen){if($option.Id -notin $group.Options.Id){"$label · falta $($option.Product)"}}
        foreach($option in $group.Options){
            if(!$option.SaleableAsAddin -or !$option.Prices.Count){"$label · $($option.Product) sin suplemento verificable";continue}
            foreach($price in $option.Prices){
                if($null -eq $price.Amount -or [decimal]$price.Amount -ne [decimal]$option.Expected){
                    "$label · $($option.Product) · $($price.Tariff) · esperado $($option.Expected) €"
                }
            }
        }
    }
}

function Save-AgoraMixerGroups($ConnectionString, $CupFormats, $Chosen, [bool]$Required, $BottleFormats=@()) {
    $ErrorActionPreference = 'Stop'
    $xml = '<options>' + (@(foreach ($entry in $cupFormats) { '<cup id="{0}"/>' -f [int]$entry.Id }) -join '') +
        (@(foreach ($entry in $BottleFormats) { '<bottle id="{0}"/>' -f [int]$entry.Id }) -join '') +
        (@(for ($i=0; $i -lt $chosen.Count; $i++) {
        '<option id="{0}" position="{1}"/>' -f [int]$chosen[$i].Id, $i
    }) -join '') + '</options>'
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 30
            $command.CommandText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'GuardarAnadidosAgora.sql'))
            $command.Parameters.Add('template', 'Int').Value = 0
            $command.Parameters.Add('required', 'Int').Value = [int]$Required
            $command.Parameters.Add('options', 'NText', $xml.Length).Value = $xml
            $reader = $command.ExecuteReader()
            try {
                $json = New-Object Text.StringBuilder
                while ($reader.Read()) { [void]$json.Append($reader.GetString(0)) }
                if (!$json.Length) { throw 'Ágora no confirmó la creación de los grupos.' }
                $confirmation = ConvertFrom-Json $json.ToString() -ErrorAction Stop
            } finally { $reader.Dispose() }
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
    $verification=Confirm-AgoraPublished { Get-AgoraMixerVerification $ConnectionString $CupFormats $BottleFormats $Chosen $Required }
    $confirmation | Add-Member -NotePropertyName Verification -NotePropertyValue $verification -Force
    $confirmation
}

function Show-AgoraMixers($Owner, $ConnectionString, [string]$Destination) {
    $ErrorActionPreference = 'Stop'
    $candidates = Get-AgoraMixerCandidates $ConnectionString
    $formats = @($candidates.Cups) + @($candidates.Bottles)
    $mixers = $candidates.Mixers
    if (!$formats.Count) { throw 'No se encontraron copas ni botellas de combinados o destilados.' }
    if (!$mixers.Count) { throw 'No se encontraron refrescos vendibles en Ágora.' }

    $dialog = New-CatalogDialog $Owner 'Añadidos para Copa y Botella' 'Copa admite un refresco y Botella pide entre uno y diez'
    $cupLabel = New-Object Windows.Forms.Label
    $cupLabel.Text = 'Copas y botellas de destilados y licores'
    $cupLabel.SetBounds(24, 104, 430, 24)
    $cup = New-Object Windows.Forms.CheckedListBox
    $cup.CheckOnClick = $true
    $cup.BorderStyle = 'FixedSingle'
    $cup.ForeColor = $navy
    $cup.Anchor = 'Top, Bottom, Left'
    $cup.SetBounds(24, 133, 440, 382)
    foreach ($entry in $formats) {
        $group = $entry.Groups | Where-Object Name -eq 'Refrescos' | Select-Object -First 1
        $formatLabel = if ($entry.Id -in $candidates.Bottles.Id) { "Botella" } else { "Copa" }
        $productLabel = "$($entry.Product) · $formatLabel"
        $label = if (!$group) { $productLabel }
            elseif (!$group.OptionCount) { "$productLabel · grupo vacío" } else { "$productLabel · ya configurado" }
        [void]$cup.Items.Add([string]$label, $true)
    }
    $mixersLabel = New-Object Windows.Forms.Label
    $mixersLabel.Text = 'Refrescos vendibles en Ágora'
    $mixersLabel.SetBounds(488,104,430,24)
    $options = New-Object Windows.Forms.CheckedListBox
    $options.SetBounds(488, 133, 492, 382)
    $options.Anchor = 'Top, Bottom, Left, Right'
    $options.CheckOnClick = $true
    $options.BorderStyle = 'FixedSingle'
    $options.ForeColor = $navy
    $options.AccessibleName = 'Refrescos de la carta'
    foreach ($entry in $mixers) {
        $label = if ($entry.IsBase) { $entry.Product } else { "$($entry.Product) · $($entry.Label)" }
        [void]$options.Items.Add([string]$label, $true)
    }
    $required = New-Object Windows.Forms.CheckBox
    $required.Text = 'Exigir un refresco también en Copa'
    $required.Checked = $true
    $required.SetBounds(24, 530, 478, 28)
    $required.Anchor = 'Bottom, Left'
    $hint = New-Object Windows.Forms.Label
    $hint.Text = 'Suplementos: Monster +1 €. Los demás refrescos, 0 €.'
    $hint.SetBounds(24, 572, 710, 38)
    $hint.Anchor = 'Bottom, Left'
    $save = New-CatalogAction 'Guardar en Ágora' 808 568 172 -Primary
    $save.Anchor = 'Bottom, Right'
    $dialog.Controls.AddRange(@($cupLabel, $cup, $mixersLabel, $options, $required, $hint, $save))
    $save.Add_Click({
        if (!$cup.CheckedIndices.Count) {
            $hint.Text = 'Selecciona al menos una copa o botella.'
            return
        }
        $selectedFormats = @($cup.CheckedIndices | ForEach-Object { $formats[$_] })
        $cupFormats = @($selectedFormats | Where-Object Id -in $candidates.Cups.Id)
        $bottleFormats = @($selectedFormats | Where-Object Id -in $candidates.Bottles.Id)
        $chosen = @($options.CheckedIndices | ForEach-Object { $mixers[$_] })
        $existing = @($selectedFormats | Where-Object { @($_.Groups | Where-Object Name -eq 'Refrescos').Count })
        $newCount = $selectedFormats.Count - $existing.Count
        if (!$chosen.Count) { $hint.Text = 'Marca al menos un refresco.'; return }
        if (@($chosen | Where-Object { $_.ProductId -in $selectedFormats.ProductId }).Count) {
            $hint.Text = 'Quita los destilados seleccionados de la lista de refrescos.'
            return
        }
        if ([Windows.Forms.MessageBox]::Show($dialog,
            "¿Publicar los precios de añadido para $($selectedFormats.Count) formatos? Copa admite 1 y Botella hasta 10. Refrescos: 0 €. Monster: 1 €. Se aplicará a las tarifas activas.",
            'Guardar añadidos', 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
        try {
            $history = Start-AgoraHistory $Destination 'Añadidos para Copa y Botella' ($selectedFormats.Product -join ', ') @{
                ExistingGroups = @($existing.Product)
                NewGroups = $newCount; NewOptions = @($chosen.Product); Required = [bool]$required.Checked
            }
            $confirmation = Save-AgoraMixerGroups $ConnectionString $cupFormats $chosen $required.Checked $bottleFormats
            Complete-AgoraHistory $history $confirmation
            [void][Windows.Forms.MessageBox]::Show($dialog, "Precios de añadido aplicados para $($selectedFormats.Count) formatos. $($confirmation.Verification)", 'Añadidos guardados', 'OK', 'Information')
            $dialog.Close()
        } catch {
            [void][Windows.Forms.MessageBox]::Show($dialog, $_.Exception.GetBaseException().Message, 'Guardar añadidos', 'OK', 'Warning')
        }
    })
    try { [void]$dialog.ShowDialog($Owner) } finally { $dialog.Dispose() }
}

function Convert-AgoraCatalogToDraft($Products) {
    $rows = @(foreach ($product in $Products) {
        $category = $product.categories | Select-Object -First 1
        $rgb = Get-ComparableColor $category.color
        $variants = @(foreach ($format in $product.formats) {
            if (!$format.sellable) { continue }
            $label = if ($format.isBase) { 'Plato único' }
                elseif ($format.label -and $format.label -ne $product.Name) { [string]$format.label }
                else { [string]$format.name }
            $label = $label -replace ('^' + [regex]::Escape($product.Name) + '\s*[·–-]\s*'), ''
            $firstPrice = $format.prices | Select-Object -First 1
            $displayPrice = if ($null -ne $firstPrice.price) {
                ([decimal]$firstPrice.price).ToString('0.##', [Globalization.CultureInfo]::InvariantCulture).Replace('.', ',')
            } else { '' }
            @{ Format = $label; Price = $displayPrice }
        })
        @{
            Index = [Guid]::NewGuid().ToString('N')
            Name = $product.Name
            Family = [string]$product.family
            Category = [string]$category.name
            Parent = [string]$category.parent
            PreparationType = [string]$product.preparationType
            PreparationOrder = [string]$product.preparationOrder
            Source = 'Ágora'
            Color = if ($rgb -match '^[0-9A-F]{6}$') { "0xFF$rgb" } else { '' }
            Prices = $variants
        }
    })
    @{ Version = 1; Products = $rows; Centers = @() }
}

function Select-AgoraDiagnosticProducts($Owner, $Products, [switch]$Repair) {
    $dialog = New-Object Windows.Forms.Form
    $dialog.Text = if ($Repair) { 'Reparar ficha de producto' } else { 'Diagnosticar edición de productos' }
    $dialog.Font = $Owner.Font
    $dialog.BackColor = $canvas
    $dialog.ClientSize = [Drawing.Size]::new(590, 265)
    $dialog.StartPosition = 'CenterParent'
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false
    $selectors = @()
    $captions = @('Producto importado que falla', 'Producto guardado en Ágora que sí se puede editar')
    for ($index = 0; $index -lt 2; $index++) {
        $top = 20 + 76 * $index
        $label = New-Object Windows.Forms.Label
        $label.Text = $captions[$index]
        $label.SetBounds(22, $top, 546, 24)
        $box = New-Object Windows.Forms.ComboBox
        $box.DropDownStyle = 'DropDownList'
        $box.AutoCompleteSource = 'ListItems'
        $box.AutoCompleteMode = 'SuggestAppend'
        $box.AccessibleName = $label.Text
        $box.SetBounds(22, ($top + 28), 546, 27)
        foreach ($product in $Products) { [void]$box.Items.Add("$($product.Id) · $($product.Name)") }
        $dialog.Controls.AddRange(@($label, $box))
        $selectors += $box
    }
    $actionText = if ($Repair) { 'Revisar reparación' } else { 'Preparar diagnóstico' }
    $save = New-CatalogAction $actionText 392 201 176 -Primary
    $save.DialogResult = 'OK'
    $save.Enabled = $false
    $cancel = New-CatalogAction 'Cancelar' 268 201 112
    $cancel.DialogResult = 'Cancel'
    $dialog.Controls.AddRange(@($save, $cancel))
    $dialog.AcceptButton = $save
    $dialog.CancelButton = $cancel
    foreach ($box in $selectors) {
        $box.Add_SelectedIndexChanged({
            $save.Enabled = $selectors[0].SelectedIndex -ge 0 -and $selectors[1].SelectedIndex -ge 0 -and
                $selectors[0].SelectedIndex -ne $selectors[1].SelectedIndex
        })
    }
    try {
        if ($dialog.ShowDialog($Owner) -eq 'OK') {
            [PSCustomObject]@{
                ImportedId = [int]$Products[$selectors[0].SelectedIndex].Id
                NativeId = [int]$Products[$selectors[1].SelectedIndex].Id
                ImportedName = [string]$Products[$selectors[0].SelectedIndex].Name
            }
        }
    } finally { $dialog.Dispose() }
}

function Select-AgoraBatchRepair($Owner, $Candidates, $References) {
    $dialog = New-CatalogDialog $Owner 'Reparación masiva' 'Revisa las fichas incompletas y elige un producto de referencia de Ágora'
    $list = New-CatalogGrid
    $list.SetBounds(24, 104, 974, 404)
    $list.Anchor = 'Top, Bottom, Left, Right'
    $list.ReadOnly = $true
    [void]$list.Columns.Add('Id', 'ID')
    [void]$list.Columns.Add('Producto', 'Producto a reparar')
    $list.Columns[0].FillWeight = 25
    $list.Columns[1].FillWeight = 175
    foreach ($product in $Candidates) { [void]$list.Rows.Add(@([string]$product.Id, [string]$product.Name)) }
    $label = New-Object Windows.Forms.Label
    $label.Text = 'Producto de referencia que sí abre en Ágora'
    $label.SetBounds(24, 522, 540, 23)
    $label.Anchor = 'Bottom, Left'
    $reference = New-Object Windows.Forms.ComboBox
    $reference.DropDownStyle = 'DropDownList'
    $reference.SetBounds(24, 548, 450, 27)
    $reference.Anchor = 'Bottom, Left'
    $reference.AccessibleName = $label.Text
    foreach ($product in $References) { [void]$reference.Items.Add("$($product.Id) · $($product.Name)") }
    $accept = New-CatalogAction "Reparar $($Candidates.Count) fichas" 808 575 190 -Primary
    $accept.Anchor = 'Bottom, Right'
    $accept.Enabled = $false
    $accept.DialogResult = 'OK'
    $reference.Add_SelectedIndexChanged({ $accept.Enabled = $reference.SelectedIndex -ge 0 })
    $dialog.Controls.AddRange(@($list, $label, $reference, $accept))
    $dialog.AcceptButton = $accept
    try {
        if ($dialog.ShowDialog($Owner) -eq 'OK' -and $reference.SelectedIndex -ge 0) {
            [int]$References[$reference.SelectedIndex].Id
        }
    } finally { $dialog.Dispose() }
}

function Read-AgoraRepairCandidates($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
SELECT p.Id, p.Name,
       CASE WHEN p.StockUnitId IS NULL THEN 0 ELSE 1 END AS HasUnit,
       CASE WHEN EXISTS (SELECT 1 FROM dbo.ProductDataSheet d WHERE d.ProductId = p.Id
                        AND d.DeletionDate IS NULL) THEN 1 ELSE 0 END AS HasSheet
FROM dbo.Product p
WHERE p.DeletionDate IS NULL AND p.Type = N'P' AND p.IsSoldByWeight = 0 AND p.StockControlMode = 0
  AND (SELECT COUNT(*) FROM dbo.SaleFormat f WHERE f.ProductId = p.Id AND f.DeletionDate IS NULL AND f.IsBase = 1) = 1
ORDER BY p.Name, p.Id FOR JSON PATH;
'@
}

function Repair-AgoraProduct($ConnectionString, [int]$ImportedId, [int]$NativeId, [switch]$Batch) {
    $ErrorActionPreference = 'Stop'
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 30
            $command.CommandText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'RepararFichaAgora.sql'))
            $command.Parameters.Add('target', 'Int').Value = $ImportedId
            $command.Parameters.Add('reference', 'Int').Value = $NativeId
            $command.Parameters.Add('batch', 'Int').Value = [int]$Batch.IsPresent
            $result = $command.ExecuteScalar()
            if ($Batch -and $result -eq 0) { return $false }
            if ($result -ne $ImportedId) { throw 'SQL Server no confirmó la reparación.' }
            if ($Batch) { $true }
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Repair-AgoraProductBatch($ConnectionString, $Candidates, [int]$ReferenceId, $Status) {
    for ($i = 0; $i -lt $Candidates.Count; $i++) {
        $product = $Candidates[$i]
        $Status.Text = "Reparando $($i + 1) de $($Candidates.Count) · $($product.Name)"
        $Status.Refresh()
        try {
            $changed = Repair-AgoraProduct $ConnectionString $product.Id $ReferenceId -Batch
            if ($changed) { [PSCustomObject]@{ Status = 'Reparado'; Name = $product.Name; Detail = "ID $($product.Id)" } }
            else { [PSCustomObject]@{ Status = 'Omitido'; Name = $product.Name; Detail = 'La ficha cambió desde la revisión.' } }
        } catch {
            [PSCustomObject]@{ Status = 'Error'; Name = $product.Name; Detail = $_.Exception.GetBaseException().Message }
        }
    }
}

function Read-AgoraProductDiagnostics($ConnectionString, [int]$ImportedId, [int]$NativeId) {
    Read-AgoraJson $ConnectionString @"
SET NOCOUNT ON;
SELECT p.Id, p.Name, p.Type, p.FamilyId, p.VatId, p.PrintMode, p.Origin,
       p.PriceLookUpCode, p.IsSoldByWeight, p.StockControlMode, p.OnQuantityChanged,
       p.StockUnitId, p.ShelfInfoReferenceUnits, p.HasLotControl, p.HasLotControlOnSale,
       p.AutomaticLotNeverExpire, p.GenerateAutomaticLot, p.AdjustIngredientsOnSale, p.AllowCustomNoteInDigitalMenu,
       CASE WHEN p.LabelLines IS NULL THEN NULL ELSE LEN(p.LabelLines) END AS LabelLinesLength,
       (SELECT COUNT(*) FROM dbo.ProductDataSheet ds WHERE ds.ProductId=p.Id AND ds.DeletionDate IS NULL) AS dataSheets,
       (SELECT COUNT(*) FROM dbo.ProductCategory pc WHERE pc.ProductId=p.Id) AS categoryLinks,
       (SELECT f.Id, f.Name, f.IsBase, f.SaleableAsMain, f.SaleableAsAddin, f.AskForAddins, f.Ratio,
               f.StyleBackColor, f.StyleImageId,
               (SELECT pl.Id AS TariffId, pl.Name AS Tariff,
                       CASE WHEN fp.SaleFormatId IS NULL THEN 0 ELSE 1 END AS HasPriceRow,
                       fp.Main, fp.Addin, fp.MenuItem, fp.SpecificVatId
                FROM dbo.PriceList pl LEFT JOIN dbo.SaleFormatPrice fp
                  ON fp.PriceListId=pl.Id AND fp.SaleFormatId=f.Id
                WHERE pl.DeletionDate IS NULL ORDER BY pl.Id FOR JSON PATH, INCLUDE_NULL_VALUES) AS prices
        FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL
        ORDER BY f.IsBase DESC, f.Id FOR JSON PATH) AS formats
FROM dbo.Product p WHERE p.DeletionDate IS NULL AND p.Id IN ($ImportedId, $NativeId)
ORDER BY CASE WHEN p.Id = $ImportedId THEN 0 ELSE 1 END
FOR JSON PATH, INCLUDE_NULL_VALUES;
"@
}

function Read-AgoraCenters($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
SET NOCOUNT ON;
SELECT sc.Id, sc.Name, pl.Name AS Tariff,
 (SELECT l.Name, l.SaleLocationIndex AS LocationIndex
  FROM dbo.SaleLocation l WHERE l.SaleCenterId = sc.Id
  ORDER BY l.SaleLocationIndex, l.Name FOR JSON PATH) AS Locations,
 (SELECT c.Name, parent.Name AS Parent
  FROM dbo.Category c LEFT JOIN dbo.Category parent ON parent.Id = c.ParentCategoryId
  WHERE c.DeletionDate IS NULL AND c.ShowInPos = 1 AND
    (c.ValidForAllSaleCenters = 1 OR EXISTS
      (SELECT 1 FROM dbo.CategorySaleCenters cs WHERE cs.CategoryId = c.Id AND cs.SaleCenterId = sc.Id))
  ORDER BY c.Name FOR JSON PATH) AS Offers
 ,(SELECT c.Name, parent.Name AS Parent
   FROM dbo.Category c LEFT JOIN dbo.Category parent ON parent.Id = c.ParentCategoryId AND parent.DeletionDate IS NULL
   WHERE c.DeletionDate IS NULL AND c.ShowInPos = 1
   ORDER BY c.Name FOR JSON PATH) AS AvailableCategories
FROM dbo.SaleCenter sc LEFT JOIN dbo.PriceList pl ON pl.Id = sc.CurrentPriceListId AND pl.DeletionDate IS NULL
WHERE sc.DeletionDate IS NULL
ORDER BY sc.Priority, sc.Name, sc.Id FOR JSON PATH;
'@
}

function Merge-AgoraCenters($Centers, $Remote, [string]$Destination) {
    foreach ($item in $Remote) {
        $available = @(foreach ($category in $item.AvailableCategories) {
            if ($category.Parent) { "$($category.Parent) › $($category.Name)" } else { $category.Name }
        })
        $match = $Centers | Where-Object { $_.AgoraSource -eq $Destination -and $_.AgoraId -eq $item.Id } | Select-Object -First 1
        if ($match) {
            $match | Add-Member -NotePropertyMembers @{ Tariff = [string]$item.Tariff; AvailableCategories = $available } -Force
            continue
        }
        $match = $Centers | Where-Object { !$_.AgoraSource -and $_.Name -eq $item.Name } | Select-Object -First 1
        if (!$match) {
            $locations = @($item.Locations | Where-Object { $_ })
            $tables = @(for ($i = 0; $i -lt $locations.Count; $i++) {
                [PSCustomObject]@{ Name = $locations[$i].Name; AgoraName = $locations[$i].Name; Seats = $null
                    X = 12 + ($i % 5) * 125; Y = 12 + [Math]::Floor($i / 5) * 65 }
            })
            $offer = @(foreach ($category in $item.Offers) {
                if ($category.Parent) { "$($category.Parent) › $($category.Name)" } else { $category.Name }
            })
            $match = [PSCustomObject]@{ Name = $item.Name; Offers = $offer; Tables = $tables }
            $Centers.Add($match)
        }
        $match | Add-Member -NotePropertyMembers @{
            AgoraId = $item.Id; AgoraSource = $Destination; Tariff = [string]$item.Tariff; AvailableCategories = $available
        } -Force
    }
}

function Publish-AgoraCenter($ConnectionString, $Center, [int]$CenterId, [int]$ReferenceId, $Tables, $Configuration, [string]$PlanName, [string[]]$RemoveLocations) {
    $ErrorActionPreference = 'Stop'
    $name = ([string]$Center.Name).Trim()
    if (!$name -or $name.Length -gt 120) { throw 'El centro necesita un nombre de hasta 120 caracteres.' }
    $xml = New-Object System.Xml.XmlDocument
    $root = $xml.AppendChild($xml.CreateElement('tables'))
    $offer = $root.AppendChild($xml.CreateElement('offer'))
    foreach ($label in @($Center.Offers | Sort-Object -Unique)) {
        if (!$label -or ([string]$label).Length -gt 243) { throw 'Hay una categoría con un nombre inválido en la selección.' }
        $entry = $offer.AppendChild($xml.CreateElement('category'))
        $entry.SetAttribute('label', [string]$label)
    }
    if ($Configuration) {
        $root.SetAttribute('tariff', [string]$Configuration.TariffId)
        $root.SetAttribute('warehouse', [string]$Configuration.WarehouseId)
        $root.SetAttribute('priority', [string]$Configuration.Priority)
        $root.SetAttribute('styleText', $Configuration.StyleText)
        $root.SetAttribute('styleColor', $Configuration.StyleColor)
    }
    if (!$CenterId -and $Center.CopyRoutesFrom) { $root.SetAttribute('copyRoutesFrom',[string]$Center.CopyRoutesFrom) }
    if ($PlanName) {
        if ($PlanName.Length -gt 120 -or !$Tables.Count) { throw 'El plano necesita un nombre válido y al menos una mesa.' }
        $root.SetAttribute('plan', $PlanName)
        foreach ($location in $RemoveLocations) {
            $entry = $root.AppendChild($xml.CreateElement('remove'))
            $entry.SetAttribute('name', $location)
        }
    }
    $position = 0
    $seen = @{}
    foreach ($table in $Tables) {
        $label = ([string]$table.Name).Trim()
        if (!$label -or $label.Length -gt 120 -or $seen.ContainsKey($label)) {
            throw 'Cada mesa debe tener un nombre único de hasta 120 caracteres.'
        }
        $seen[$label] = $true
        $node = $root.AppendChild($xml.CreateElement('table'))
        $node.SetAttribute('name', $label)
        $node.SetAttribute('position', [string]$position)
        if ($PlanName) {
            $round = $table.Shape -eq 'Round'
            $width = if ($round) { 64 } else { 106 }
            $height = if ($round) { 64 } else { 56 }
            $x = [Math]::Max(0, [Math]::Min(674 - $width, [int]$table.X))
            $y = [Math]::Max(0, [Math]::Min(375 - $height, [int]$table.Y))
            $node.SetAttribute('x', [string](2 * $x))
            $node.SetAttribute('y', [string](2 * $y))
            $node.SetAttribute('image', $(if ($round) { '_Table10' } else { '_Table00' }))
            $node.SetAttribute('dx', [string](2 * $width - 61))
            $node.SetAttribute('dy', [string](2 * $height - 61))
        }
        $position++
    }
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 30
            $command.CommandText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'PublicarCentroAgora.sql'))
            $command.Parameters.Add('center', 'Int').Value = $CenterId
            $command.Parameters.Add('reference', 'Int').Value = $ReferenceId
            $command.Parameters.Add('name', 'NVarChar', 120).Value = $name
            $sqlXml = $xml.OuterXml
            $command.Parameters.Add('locations', 'NText', $sqlXml.Length).Value = $sqlXml
            $reader = $command.ExecuteReader()
            try {
                if (!$reader.Read()) { throw 'Ágora no confirmó la publicación del centro.' }
                [PSCustomObject]@{ CenterId = $reader.GetInt32(0); Added = $reader.GetInt32(1); Created = $reader.GetBoolean(2); PlanId = $reader.GetInt32(3); Removed = $reader.GetInt32(4) }
            } finally { $reader.Dispose() }
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Select-AgoraCenterConfiguration($Owner, $Centers, $Tariffs, $Warehouses, [string]$Name,[string]$PreferredTariff) {
    $picker = New-Object Windows.Forms.Form
    $picker.Text = "Nuevo centro · $Name"
    $picker.Font = $Owner.Font
    $picker.ClientSize = [Drawing.Size]::new(555, 321)
    $picker.StartPosition = 'CenterParent'
    $picker.FormBorderStyle = 'FixedDialog'
    $picker.MaximizeBox = $false
    $picker.MinimizeBox = $false
    $picker.BackColor = $canvas
    $picker.ForeColor = $Owner.ForeColor
    $labels = @('Tarifa', 'Almacén', 'Centro de referencia', 'Texto del botón', 'Prioridad', 'Color del botón')
    $tariff = New-Object Windows.Forms.ComboBox
    $warehouse = New-Object Windows.Forms.ComboBox
    $reference = New-Object Windows.Forms.ComboBox
    $styleText = New-Object Windows.Forms.TextBox
    $priority = New-Object Windows.Forms.NumericUpDown
    $color = New-CatalogAction 'Elegir color' 0 0 115
    $controls = @($tariff, $warehouse, $reference, $styleText, $priority, $color)
    for ($i = 0; $i -lt $controls.Count; $i++) {
        $label = New-Object Windows.Forms.Label
        $label.Text = $labels[$i]
        $top = 18 + 40 * $i
        $label.SetBounds(22, ($top + 3), 169, 25)
        $controls[$i].AccessibleName = $label.Text
        $controls[$i].SetBounds(198, $top, 335, 28)
        $picker.Controls.Add($label)
        $picker.Controls.Add($controls[$i])
    }
    foreach ($box in @($tariff, $warehouse, $reference)) { $box.DropDownStyle = 'DropDownList' }
    foreach ($entry in $Tariffs) { [void]$tariff.Items.Add([string]$entry.Name) }
    foreach ($entry in $Warehouses) { [void]$warehouse.Items.Add([string]$entry.Name) }
    foreach ($entry in $Centers) { [void]$reference.Items.Add([string]$entry.Name) }
    $tariff.SelectedIndex = $tariff.Items.IndexOf($Name)
    $warehouse.SelectedIndex = if ($warehouse.Items.Contains('Almacén General')) { $warehouse.Items.IndexOf('Almacén General') } else { 0 }
    $reference.SelectedIndex = 0
    $styleText.MaxLength = 100
    $styleText.Text = $Name.Substring(0, [Math]::Min(100, $Name.Length))
    $priority.Maximum = [int]::MaxValue
    $color.Tag = [Drawing.Color]::FromArgb(235, 237, 239)
    $color.Text = 'Elegir color  ·  #EBEDEF'
    $color.Add_Click({
        $palette = New-Object Windows.Forms.ColorDialog
        $palette.Color = $color.Tag
        try {
            if ($palette.ShowDialog($picker) -eq 'OK') {
                $color.Tag = $palette.Color
                $color.Text = 'Elegir color  ·  #{0:X2}{1:X2}{2:X2}' -f $palette.Color.R, $palette.Color.G, $palette.Color.B
            }
        } finally { $palette.Dispose() }
    })
    if ($PreferredTariff -in $Tariffs.Name) {
        $tariff.SelectedIndex=[Array]::IndexOf(@($Tariffs.Name),$PreferredTariff)
    }
    $continue = New-CatalogAction 'Continuar' 401 263 132 -Primary
    $continue.Enabled = $tariff.SelectedIndex -ge 0
    $tariff.Add_SelectedIndexChanged({ $continue.Enabled = $tariff.SelectedIndex -ge 0 })
    $continue.DialogResult = 'OK'
    $cancel = New-CatalogAction 'Cancelar' 257 263 132
    $cancel.DialogResult = 'Cancel'
    $picker.Controls.AddRange(@($continue, $cancel))
    $picker.AcceptButton = $continue
    $picker.CancelButton = $cancel
    try {
        if ($picker.ShowDialog($Owner) -eq 'OK' -and $tariff.SelectedIndex -ge 0) {
            @{
                ReferenceId = [int]$Centers[$reference.SelectedIndex].Id
                ReferenceName = $Centers[$reference.SelectedIndex].Name
                TariffId = [int]$Tariffs[$tariff.SelectedIndex].Id
                TariffName = $Tariffs[$tariff.SelectedIndex].Name
                WarehouseId = [int]$Warehouses[$warehouse.SelectedIndex].Id
                WarehouseName = $Warehouses[$warehouse.SelectedIndex].Name
                StyleText = $styleText.Text.Trim()
                StyleColor = ConvertTo-AgoraButtonColor $color.Tag
                Priority = [int]$priority.Value
            }
        }
    }
    finally { $picker.Dispose() }
}

function Get-CatalogNameKey([string]$Name) {
    $text = $Name.Normalize([Text.NormalizationForm]::FormD).ToLowerInvariant()
    ($text -replace '\p{Mn}', '' -replace '[^\p{L}\p{N}]', '')
}

function Get-ComparableColor([string]$Value) {
    if ($Value -match '^(?:#|0x[0-9a-f]{2})([0-9a-f]{6})$') { return $Matches[1].ToUpperInvariant() }
    $Value.ToUpperInvariant()
}

function Get-MissingSpiritSuggestions($DraftProducts,$AgoraProducts) {
    $seeds = [ordered]@{
        'WHISKYS' = @('JAMESON','JACK DANIELS','BALLANTINES')
        'RONES' = @('BRUGAL AÑEJO','BARCELÓ AÑEJO','BACARDÍ CARTA BLANCA')
        'GINEBRAS' = @('BEEFEATER','TANQUERAY','SEAGRAMS')
        'VODKAS' = @('ABSOLUT','SMIRNOFF')
        'TEQUILAS' = @('JOSÉ CUERVO','DON JULIO')
        'MEZCALES' = @('MEZCAL 400 CONEJOS','MEZCAL MONTELOBOS')
        'LICORES Y BRANDIS' = @('BAILEYS','LICOR DE HIERBAS','BRANDY')
    }
    $categoryKeys = @{}
    foreach ($category in $seeds.Keys) { $categoryKeys[(Get-CatalogNameKey $category)] = $category }
    $occupied = @{}
    $names = @{}
    foreach ($product in @($DraftProducts) + @($AgoraProducts)) {
        if (!$product.Name) { continue }
        $names[(Get-CatalogNameKey $product.Name)] = $true
        $categories = @($product.Category,$product.Family,$product.family) + @($product.categories | ForEach-Object name)
        $detected = Get-SpiritSubcategory ($product.Name -replace '[\u0027\u2019]','') ''
        if ($detected) { $categories += $detected }
        foreach ($label in $categories) {
            if (!$label) { continue }
            $key = Get-CatalogNameKey $label
            $kind = $categoryKeys[$key]
            if (!$kind -and $key -ne 'combinados') { $kind = Get-SpiritSubcategory '' $label }
            if ($kind) { $occupied[$kind] = $true }
        }
    }
    foreach ($category in $seeds.Keys) {
        if ($occupied.ContainsKey($category)) { continue }
        foreach ($name in $seeds[$category]) {
            if (!$names.ContainsKey((Get-CatalogNameKey $name))) {
                [pscustomobject]@{Name=$name;Category=$category;Parent='COMBINADOS'}
            }
        }
    }
}

function Get-AgoraDifferences($Local, $Remote) {
    if ([string]$Remote.family -ne $Local.Family) { "Familia: $($Remote.family) → $($Local.Family)" }
    $targetCategory = @($Remote.categories | Where-Object { $_.name -eq $Local.Category -and [string]$_.parent -eq $Local.Parent })
    if ($Local.Category -and !$targetCategory.Count) {
        "Categoría: $(@($Remote.categories | ForEach-Object name) -join ', ') → $($Local.Parent.TrimEnd() + $(if ($Local.Parent) { ' › ' }) + $Local.Category)"
    }
    if ($Local.FromInvoice) { return }
    $remoteFormats = @{}
    foreach ($format in $Remote.formats) {
        if (!$format.sellable) { continue }
        $label = if ($format.isBase) { 'Plato único' } else { [string]$format.label }
        if (!$label -or $label -eq $Remote.Name) { $label = [string]$format.name }
        $label = $label -replace ('^' + [regex]::Escape($Remote.Name) + '\s*[·–-]\s*'), ''
        $remoteFormats[$label] = $format
    }
    $localFormats = @{}
    foreach ($variant in $Local.Prices) {
        $label = if ($variant.Format -eq 'Unidad' -and $Local.Prices.Count -eq 1) { 'Plato único' } else { $variant.Format }
        $localFormats[$label] = $true
        if (!$remoteFormats.ContainsKey($label)) { "Formato nuevo: $label"; continue }
        $format = $remoteFormats[$label]
        $rates = if ($variant.Tariffs.Count) { $variant.Tariffs }
            elseif ($format.prices.Count) { foreach ($price in $format.prices) { @{Name=$price.tariff;Price=$variant.Price} } }
            else { @{Name='';Price=$variant.Price} }
        foreach ($rate in $rates) {
            $oldPrice = ($format.prices | Where-Object tariff -eq $rate.Name | Select-Object -First 1).price
            $amount = [string]$rate.Price
            $newPrice = if ($amount -match '^\d+(?:[,.]\d{1,2})?$') {
                [decimal]::Parse($amount.Replace(',', '.'), [Globalization.CultureInfo]::InvariantCulture)
            }
            if (($null -eq $newPrice) -ne ($null -eq $oldPrice) -or ($null -ne $newPrice -and [decimal]$oldPrice -ne $newPrice)) {
                $oldText = if ($null -eq $oldPrice) { 'sin precio' } else { "$oldPrice €" }
                $newText = if ($null -eq $newPrice) { 'sin precio' } else { "$amount €" }
                $tariffLabel = if ($rate.Name) { " · $($rate.Name)" } else { '' }
                "$label${tariffLabel}: $oldText → $newText"
            }
        }
        if ($Local.Color -and (Get-ComparableColor $format.color) -ne (Get-ComparableColor $Local.Color)) {
            "Color del formato $label : $($format.color) → $($Local.Color)"
        }
    }
    foreach ($label in $remoteFormats.Keys) { if (!$localFormats.ContainsKey($label)) { "Formato solo en Ágora: $label" } }
    foreach ($category in $targetCategory) {
        if ($Local.Color -and (Get-ComparableColor $category.color) -ne (Get-ComparableColor $Local.Color)) {
            "Color de la categoría: $($category.color) → $($Local.Color)"
        }
    }
}

function Save-CatalogDraft($Path, $Draft) {
    $json = ConvertTo-Json -InputObject $Draft -Depth 16
    $temp = Join-Path ([IO.Path]::GetDirectoryName($Path)) ([Guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllText($temp, $json, [Text.UTF8Encoding]::new($false))
        if ([IO.File]::Exists($Path)) { [IO.File]::Replace($temp, $Path, [System.Management.Automation.Language.NullString]::Value) }
        else { [IO.File]::Move($temp, $Path) }
    } finally {
        if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    }
}

function Read-CatalogDraft($Path) {
    $draft = [IO.File]::ReadAllText($Path) | ConvertFrom-Json -ErrorAction Stop
    if ($draft.Version -ne 1 -or !$draft.PSObject.Properties['Products'] -or !$draft.PSObject.Properties['Centers']) {
        throw 'El archivo no es un borrador compatible del Gestor de catálogo.'
    }
    $seen = @{}
    foreach ($item in $draft.Products) {
        if ($item.Index -notmatch '^[0-9a-f]{32}$' -or $seen.ContainsKey([string]$item.Index) -or !$item.PSObject.Properties['Prices']) {
            throw 'Un producto del borrador está incompleto o repetido.'
        }
        $seen[[string]$item.Index] = $true
    }
    foreach ($center in $draft.Centers) {
        if (!$center.Name -or !$center.PSObject.Properties['Tables'] -or !$center.PSObject.Properties['Offers']) {
            throw 'Un centro del borrador está incompleto.'
        }
        foreach ($table in $center.Tables) {
            if (!$table.Name -or ($null -ne $table.Seats -and [int]$table.Seats -lt 1) -or [int]$table.X -lt 0 -or [int]$table.Y -lt 0) {
                throw 'Una mesa del borrador tiene datos inválidos.'
            }
        }
    }
    $draft
}

function Get-CatalogDraftData($Grid, $PriceGrid, $Colors, $Decisions, $Centers) {
    $variants = @{}
    foreach ($priceRow in $PriceGrid.Rows) {
        if (!$variants.ContainsKey($priceRow.Tag)) { $variants[$priceRow.Tag] = New-Object 'System.Collections.Generic.List[object]' }
        $variants[$priceRow.Tag].Add(@{ Format = [string]$priceRow.Cells[1].Value; Price = [string]$priceRow.Cells[2].Value; Tariffs=@($priceRow.Cells[2].Tag | Where-Object {$_}) })
    }
    $products = @(foreach ($row in $Grid.Rows) {
        if (!$row.Tag) { $row.Tag = [PSCustomObject]@{ Precios = @() } }
        if (!$row.Tag.PSObject.Properties['DraftId']) {
            $row.Tag | Add-Member -NotePropertyName DraftId -NotePropertyValue ([Guid]::NewGuid().ToString('N'))
        }
        $key = Get-CatalogGroup $row
        $swatch = if ($Colors.ContainsKey($key.Key)) { ConvertTo-AgoraButtonColor $Colors[$key.Key] }
        @{
            Index = $row.Tag.DraftId
            Name = ([string]$row.Cells[0].Value).Trim()
            Category = ([string]$row.Cells[1].Value).Trim()
            Family = ([string]$row.Cells[2].Value).Trim()
            Parent = ([string]$row.Cells[3].Value).Trim()
            Source = [string]$row.Cells[4].Value
            StorePrice = [string]$row.Tag.PrecioTienda
            FromInvoice = [bool]$row.Tag.DesdeFactura
            InvoiceDescription = [string]$row.Tag.InvoiceDescription
            GroupedDrink = [bool]$row.Tag.GroupedDrink
            Ingredients = [string]$row.Tag.Ingredientes
            Addons = @($row.Tag.Addons | Where-Object {$_})
            AllergenNote = [string]$row.Tag.Alergenos
            AllergenReviewed = [bool]$row.Tag.AlergenosRevisados
            PreparationType = if ($row.Cells.Count -gt 6) { [string]$row.Cells[5].Value } else { '' }
            PreparationOrder = if ($row.Cells.Count -gt 6) { [string]$row.Cells[6].Value } else { '' }
            Color = $swatch
            Suggested = [bool]$row.Tag.CategoriaSugerida
            Prices = @($variants[$row] | Where-Object { $_ })
            Decision = $Decisions[$row.Tag.DraftId]
        }
    })
    [ordered]@{ Version = 1; Products = $products; Centers = @($Centers | ForEach-Object { $_ }) }
}

function Show-AgoraComparison($Owner, $DraftProducts, $Remote, $Decisions, $Destination, [switch]$CompleteSource) {
    $dialog = New-CatalogDialog $Owner 'Comparar con Ágora' "$Destination · revisión de solo lectura"
    $list = New-CatalogGrid
    $list.SetBounds(24, 143, 974, 237)
    $list.Anchor = 'Top, Left, Right'
    $list.ReadOnly = $true
    foreach ($column in @('Producto de la carta', 'Estado', 'Producto en Ágora')) { [void]$list.Columns.Add($column, $column) }
    $list.Columns[0].FillWeight = 130
    $list.Columns[1].FillWeight = 75
    $list.Columns[2].FillWeight = 120
    $details = New-Object Windows.Forms.TextBox
    $details.SetBounds(24, 392, 974, 174)
    $details.Anchor = 'Top, Bottom, Left, Right'
    $details.Multiline = $true
    $details.ReadOnly = $true
    $details.BackColor = $white
    $details.ScrollBars = 'Vertical'
    $matchesBox = New-Object Windows.Forms.ComboBox
    $matchesBox.SetBounds(24, 582, 320, 30)
    $matchesBox.Anchor = 'Bottom, Left'
    $matchesBox.DropDownStyle = 'DropDownList'
    $matchesBox.AccessibleName = 'Coincidencia en Ágora'
    $link = New-CatalogAction 'Vincular coincidencia' 356 576 177 -Primary
    $separate = New-CatalogAction 'Mantener como nuevo' 544 576 186
    $link.Anchor = $separate.Anchor = 'Bottom, Left'
    $link.Enabled = $separate.Enabled = $false
    $comparisonTabs = [Windows.Forms.TabControl]::new()
    $comparisonTabs.SetBounds(24,104,974,37)
    foreach ($caption in 'Nuevos','Ya existentes','Cambios de precio','Ya no aparecen') {
        [void]$comparisonTabs.TabPages.Add($caption)
    }
    $dialog.Controls.AddRange(@($comparisonTabs, $list, $details, $matchesBox, $link, $separate))

    $exact = @{}
    $normalized = @{}
    foreach ($remoteItem in $Remote) {
        $exact[$remoteItem.Name] = $remoteItem
        $key = Get-CatalogNameKey $remoteItem.Name
        if (!$normalized.ContainsKey($key)) { $normalized[$key] = New-Object 'System.Collections.Generic.List[object]' }
        $normalized[$key].Add($remoteItem)
    }
    $localCounts = @{}
    foreach ($item in $DraftProducts) {
        $key = Get-CatalogNameKey $item.Name
        $localCounts[$key] = 1 + $localCounts[$key]
    }
    $seenOnCard = [Collections.Generic.HashSet[int]]::new()
    foreach ($item in $DraftProducts) {
        $key = Get-CatalogNameKey $item.Name
        $actual = $exact[$item.Name]
        $options = @($normalized[$key] | Where-Object { $_ })
        if ($actual -and ![string]::Equals($actual.Name, $item.Name, [StringComparison]::OrdinalIgnoreCase)) { $actual = $null }
        $decision = $Decisions[$item.Index]
        if ($decision -and ($decision.Destination -ne $Destination -or $decision.Name -ne $item.Name)) { $decision = $null }
        if (!$actual -and $decision.Action -eq 'Link') {
            $actual = $options | Where-Object Id -eq $decision.Id | Select-Object -First 1
        }
        if (!$actual -and $options.Count -and $decision.Action -ne 'New') {
            $Decisions[$item.Index] = @{ Action = 'Pending'; Destination = $Destination; Id = 0; Name = $item.Name }
        }
        if ($actual) { [void]$seenOnCard.Add([int]$actual.Id) }
        foreach ($option in $options) { [void]$seenOnCard.Add([int]$option.Id) }
        $changes = if ($actual) { @(Get-AgoraDifferences $item $actual) }
        $status = if ($actual) { if ($changes) { 'Con cambios' } else { 'Sin cambios' } }
            elseif ($options.Count -and $decision.Action -ne 'New') { 'Posible duplicado' }
            elseif ($localCounts[$key] -gt 1) { 'Repetido en la carta' }
            else { 'Nuevo' }
        $index = $list.Rows.Add(@($item.Name, $status, [string]$actual.Name))
        $list.Rows[$index].Tag = @{ Local = $item; Candidates = $options; Actual = $actual; Changes = @($changes); Exact = $null -ne $exact[$item.Name] }
        $list.Rows[$index].Cells[1].Style.BackColor = switch ($status) {
            'Posible duplicado' { [Drawing.Color]::FromArgb(255, 241, 209) }
            'Repetido en la carta' { [Drawing.Color]::FromArgb(255, 241, 209) }
            'Nuevo' { [Drawing.Color]::FromArgb(224, 244, 236) }
            'Con cambios' { [Drawing.Color]::FromArgb(227, 238, 251) }
            default { [Drawing.Color]::Empty }
        }
    }
    if ($CompleteSource) {
        foreach ($remoteItem in $Remote) {
            if ($seenOnCard.Contains([int]$remoteItem.Id)) { continue }
            $index = $list.Rows.Add(@('', 'Ya no aparece', $remoteItem.Name))
            $list.Rows[$index].Tag = @{ Missing=$true }
        }
    }
    $refresh = {
        $matchesBox.Items.Clear()
        $link.Enabled = $separate.Enabled = $false
        $details.Clear() 
        $tag = $list.CurrentRow.Tag
        if (!$tag) { return }
        if ($tag.Missing) { $details.Text = 'Está activo en Ágora y no aparece en los archivos de esta carga.'; return }
        foreach ($candidate in $tag.Candidates) { [void]$matchesBox.Items.Add([string]$candidate.Name) }
        if ($matchesBox.Items.Count) {
            $selected = if ($tag.Actual) { $matchesBox.Items.IndexOf([string]$tag.Actual.Name) } else { 0 }
            $matchesBox.SelectedIndex = [Math]::Max(0, $selected)
        }
        $link.Enabled = $tag.Candidates.Count -gt 0 -and !$tag.Exact
        $separate.Enabled = $link.Enabled
        $details.Text = if ($tag.Changes.Count -and $tag.Changes[0]) { $tag.Changes -join "`r`n" }
            elseif ($tag.Actual) { 'Los campos comparados coinciden.' }
            elseif ($tag.Candidates.Count) { 'Elige si la coincidencia representa el mismo producto o si debe mantenerse como nuevo.' }
            else { 'No se encontró una coincidencia en Ágora.' }
    }
    $filterComparison = {
        $list.CurrentCell = $null
        foreach ($row in $list.Rows) {
            $tag = $row.Tag
            $hasPriceChange = @($tag.Changes | Where-Object { $_ -match '€' }).Count -gt 0
            $row.Visible = switch ($comparisonTabs.SelectedIndex) {
                0 { !$tag.Missing -and !$tag.Actual }
                1 { [bool]($tag.Actual -and !$hasPriceChange) }
                2 { $hasPriceChange }
                3 { [bool]$tag.Missing }
            }
        }
        $first = $list.Rows | Where-Object Visible | Select-Object -First 1
        if ($first) { $list.CurrentCell = $first.Cells[0] }
        & $refresh
        if ($comparisonTabs.SelectedIndex -eq 3 -and !$CompleteSource) { $details.Text = 'Carga la carta completa para comparar los productos que ya no aparecen.' }
    }
    $comparisonTabs.SelectedIndex = 0
    $comparisonTabs.Add_SelectedIndexChanged({ & $filterComparison })
    $list.Add_CurrentCellChanged({ & $refresh })
    $link.Add_Click({
        if ($matchesBox.SelectedIndex -lt 0) { return }
        $row = $list.CurrentRow
        $tag = $row.Tag
        $candidate = $tag.Candidates[$matchesBox.SelectedIndex]
        $Decisions[$tag.Local.Index] = @{ Action = 'Link'; Id = $candidate.Id; Name = $tag.Local.Name; Destination = $Destination }
        $tag.Actual = $candidate
        $tag.Changes = @(Get-AgoraDifferences $tag.Local $candidate)
        $row.Cells[1].Value = if ($tag.Changes.Count) { 'Vinculado · con cambios' } else { 'Vinculado' }
        $row.Cells[1].Style.BackColor = [Drawing.Color]::FromArgb(227, 238, 251)
        $row.Cells[2].Value = $candidate.Name
        & $refresh
    })
    $separate.Add_Click({
        $row = $list.CurrentRow
        $tag = $row.Tag
        $Decisions[$tag.Local.Index] = @{ Action = 'New'; Id = 0; Name = $tag.Local.Name; Destination = $Destination }
        $tag.Actual = $null
        $tag.Changes = @()
        $row.Cells[1].Value = 'Nuevo · confirmado'
        $row.Cells[1].Style.BackColor = [Drawing.Color]::FromArgb(224, 244, 236)
        $row.Cells[2].Value = ''
        & $refresh
    })
    & $filterComparison
    try { [void]$dialog.ShowDialog($Owner) } finally { $dialog.Dispose() }
}


function Show-AgoraReadOnlyGrid($Owner, [string]$Title, [string]$Subtitle, [string[]]$Columns, $Rows) {
    $view = New-CatalogDialog $Owner $Title $Subtitle
    Set-WorkspaceHeader $view.Controls[0]
    $report = New-CatalogGrid
    $report.SetBounds(24,106,974,452)
    $report.ReadOnly = $true
    foreach ($column in $Columns) { [void]$report.Columns.Add($column,$column) }
    foreach ($row in $Rows) { [void]$report.Rows.Add([object[]]$row.Cells) }
    $close = New-CatalogAction 'Cerrar' 848 574 150
    $close.Anchor = 'Bottom, Right'
    $close.DialogResult = 'Cancel'
    $view.CancelButton = $close
    $view.Controls.AddRange(@($report,$close))
    try { [void]$view.ShowDialog($Owner) } finally { $view.Dispose() }
}

function Get-AgoraPlanDifferences($DraftTables,$PublishedTables) {
    $previous = @{}
    foreach ($table in $PublishedTables) { $previous[$table.Name] = $table }
    $present = @{}
    foreach ($table in $DraftTables) {
        $present[$table.Name] = $true
        $prior = $previous[$table.Name]
        $size = if ($table.Shape -eq 'Round') { @(64,64) } else { @(106,56) }
        $x = 2 * [Math]::Max(0,[Math]::Min(674-$size[0],[int]$table.X))
        $y = 2 * [Math]::Max(0,[Math]::Min(375-$size[1],[int]$table.Y))
        $status = if (!$prior) { 'Se añade' } elseif ($prior.X -ne $x -or $prior.Y -ne $y) { 'Se mueve' } else { 'Sin cambios' }
        [pscustomobject]@{Cells=@($table.Name,$status,$(if($prior){"$($prior.X), $($prior.Y)"}else{'—'}),"$x, $y")}
    }
    foreach ($table in $PublishedTables) {
        if (!$present.ContainsKey($table.Name)) { [pscustomobject]@{Cells=@($table.Name,'Se quita',"$($table.X), $($table.Y)",'—')} }
    }
}

function Show-AgoraPlanComparison($Owner,$ConnectionString,$DraftCenter) {
    $published = @(Read-AgoraJson $ConnectionString @'
SELECT m.Id,m.Name,t.n.value('(@saleLocationName)[1]','nvarchar(120)') AS TableName,
    t.n.value('(@x)[1]','int') AS X,t.n.value('(@y)[1]','int') AS Y
FROM dbo.Map m CROSS APPLY (SELECT TRY_CONVERT(xml,m.XmlSerialization) AS Layout) q
CROSS APPLY q.Layout.nodes('/map/tables/table') AS t(n)
WHERE t.n.value('(@saleCenterId)[1]','int') = CENTER_ID
ORDER BY m.Name,m.Id FOR JSON PATH;
'@.Replace('CENTER_ID',[string][int]$DraftCenter.AgoraId))
    $maps = @($published | Group-Object Id)
    $selected = $null
    if ($maps.Count -gt 1) {
        $names = @($maps | ForEach-Object { "$($_.Group[0].Name) · ID $($_.Name)" })
        $choice = Select-AgoraUserProfile $Owner $names 'Plano publicado'
        if (!$choice) { return }
        $selected = $maps[[Array]::IndexOf($names,$choice)]
    } elseif ($maps.Count -eq 1) { $selected = $maps[0] }
    $before = @(foreach ($table in $selected.Group) { if ($table) { [pscustomobject]@{Name=$table.TableName;X=$table.X;Y=$table.Y} } })
    $draft = @(Get-CenterPlanTables $DraftCenter)
    $rows = @(Get-AgoraPlanDifferences $draft $before)
    $subtitle = if ($selected) { "$($DraftCenter.Name) · $($selected.Group[0].Name) → borrador" } else { "$($DraftCenter.Name) · sin plano publicado" }
    Show-AgoraReadOnlyGrid $Owner 'Comparar plano' $subtitle @('Mesa','Cambio','Posición publicada','Posición en borrador') $rows
}

function Read-CenterSketch($Path) {
    if (!('LectorPlano' -as [type])) {
        Add-Type -Path (Join-Path $PSScriptRoot 'LectorPlano.cs') -ReferencedAssemblies 'System.Drawing', 'System.Core' -ErrorAction Stop
    }
    $image = [Drawing.Image]::FromFile($Path)
    try {
        if (274 -in $image.PropertyIdList) {
            $orientation = [BitConverter]::ToUInt16($image.GetPropertyItem(274).Value, 0)
            $rotation = @('RotateNoneFlipNone', 'RotateNoneFlipNone', 'RotateNoneFlipX', 'Rotate180FlipNone',
                'Rotate180FlipX', 'Rotate90FlipX', 'Rotate90FlipNone', 'Rotate270FlipX', 'Rotate270FlipNone')
            if ($orientation -lt $rotation.Count) { $image.RotateFlip([Drawing.RotateFlipType]$rotation[$orientation]) }
        }
        $scale = [Math]::Min(1.0, 900 / [double][Math]::Max($image.Width, $image.Height))
        $preview = [Drawing.Bitmap]::new($image, [Drawing.Size]::new(
            [Math]::Max(1, [int]($image.Width * $scale)), [Math]::Max(1, [int]($image.Height * $scale))))
        try { [LectorPlano]::Read($preview) } finally { $preview.Dispose() }
    } finally { $image.Dispose() }
}

function Get-CenterPlanTables($Center) {
    $Center.Tables | Where-Object { $_ -and !$_.OutsidePlan }
}

function Set-CenterSketchTables($Center, $Labels, [int]$Width, [int]$Height, [switch]$Round) {
    $xBounds = $Labels.X | Measure-Object -Minimum -Maximum
    $yBounds = $Labels.Y | Measure-Object -Minimum -Maximum
    $centerX = ($xBounds.Minimum + $xBounds.Maximum) / 2
    $centerY = ($yBounds.Minimum + $yBounds.Maximum) / 2
    $scale = [Math]::Min(($Width - 180) / [Math]::Max(0.08, $xBounds.Maximum - $xBounds.Minimum),
        ($Height - 115) / [Math]::Max(0.08, $yBounds.Maximum - $yBounds.Minimum))
    $tileWidth = if ($Round) { 64 } else { 106 }
    $tileHeight = if ($Round) { 64 } else { 56 }
    $seen = @{}
    $pending = 0
    $Center | Add-Member -NotePropertyName PlanFromPhoto -NotePropertyValue $true -Force
    foreach ($table in $Center.Tables) {
        $table | Add-Member -NotePropertyName OutsidePlan -NotePropertyValue $true -Force
    }
    foreach ($label in $Labels) {
        $x = [int]($Width / 2 + ($label.X - $centerX) * $scale - $tileWidth / 2)
        $y = [int]($Height / 2 + ($label.Y - $centerY) * $scale - $tileHeight / 2)
        $name = [string]$label.Name
        $needsReview = !$name -or $seen.ContainsKey($name)
        if ($needsReview) {
            do { $pending++; $name = "Mesa sin número $pending" } while ($name -in $Center.Tables.Name)
        }
        $seen[$name] = $true
        $table = $Center.Tables | Where-Object {
            $_.Name -eq $name -or ($name -match '^\d+$' -and $_.Name -eq "Mesa $name")
        } | Select-Object -First 1
        if ($table) { $table.X = $x; $table.Y = $y }
        else {
            $table = [PSCustomObject]@{ Name = $name; Seats = $null; X = $x; Y = $y; NeedsReview = $needsReview }
            $Center.Tables = @($Center.Tables) + $table
        }
        $table | Add-Member -NotePropertyName OutsidePlan -NotePropertyValue $false -Force
        if ($Round) { $table | Add-Member -NotePropertyName Shape -NotePropertyValue 'Round' -Force }
    }
    $pending
}

function Select-CenterSketchDestination($Owner, $Centers, [int]$SelectedIndex) {
    $dialog = New-Object Windows.Forms.Form
    $dialog.Text = 'Destino del plano'
    $dialog.Font = $Owner.Font
    $dialog.ClientSize = [Drawing.Size]::new(480, 251)
    $dialog.BackColor = $canvas
    $dialog.StartPosition = 'CenterParent'
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false
    $existing = New-Object Windows.Forms.RadioButton
    $existing.Text = 'Usar un centro existente'
    $existing.SetBounds(22, 17, 420, 23)
    $existing.Enabled = $Centers.Count -gt 0
    $list = New-Object Windows.Forms.ComboBox
    $list.DropDownStyle = 'DropDownList'
    $list.AccessibleName = 'Centro existente'
    $list.SetBounds(44, 45, 414, 28)
    foreach ($center in $Centers) { [void]$list.Items.Add([string]$center.Name) }
    if ($Centers.Count) { $list.SelectedIndex = [Math]::Max(0, $SelectedIndex) }
    $new = New-Object Windows.Forms.RadioButton
    $new.Text = 'Crear un centro nuevo'
    $new.SetBounds(22, 88, 420, 23)
    $name = New-Object Windows.Forms.TextBox
    $name.AccessibleName = 'Nombre del centro nuevo'
    $name.MaxLength = 120
    $name.SetBounds(44, 116, 414, 28)
    $hint = New-Object Windows.Forms.Label
    $hint.SetBounds(22, 153, 438, 43)
    $accept = New-CatalogAction 'Generar plano' 310 201 148 -Primary
    $accept.DialogResult = 'OK'
    $cancel = New-CatalogAction 'Cancelar' 185 201 115
    $cancel.DialogResult = 'Cancel'
    $refresh = {
        $list.Enabled = $existing.Checked
        $name.Enabled = $new.Checked
        $duplicate = $new.Checked -and $name.Text.Trim() -in @($Centers | ForEach-Object Name)
        $accept.Enabled = ($existing.Checked -and $list.SelectedIndex -ge 0) -or ($new.Checked -and $name.Text.Trim() -and !$duplicate)
        $hint.Text = if ($duplicate) { 'Ya existe un centro con ese nombre. Selecciónalo en la lista.' }
            elseif ($existing.Checked) { 'Las mesas con el mismo número se recolocarán en el plano del centro.' }
            else { 'El centro nuevo quedará en el borrador hasta que lo publiques en Ágora.' }
    }
    $existing.Add_CheckedChanged({ & $refresh })
    $new.Add_CheckedChanged({ & $refresh })
    $list.Add_SelectedIndexChanged({ & $refresh })
    $name.Add_TextChanged({ & $refresh })
    $dialog.Controls.AddRange(@($existing, $list, $new, $name, $hint, $accept, $cancel))
    if ($Centers.Count) { $existing.Checked = $true } else { $new.Checked = $true }
    & $refresh
    $dialog.AcceptButton = $accept
    $dialog.CancelButton = $cancel
    try {
        if ($dialog.ShowDialog($Owner) -eq 'OK' -and $accept.Enabled) {
            if ($existing.Checked) { @{ Index = $list.SelectedIndex; Name = '' } }
            else { @{ Index = -1; Name = $name.Text.Trim() } }
        }
    } finally { $dialog.Dispose() }
}

function Show-CatalogCenters($Owner, $planCenterDrafts, $planCategoryLabels, [scriptblock]$LoadFromAgora, [string]$InitialStatus, [scriptblock]$PublishToAgora, [scriptblock]$ComparePlan,[string]$FocusCategory,[scriptblock]$RetireFromAgora) {
    $centerPlanDialog = New-CatalogDialog $Owner 'Centros de venta y planos' 'Oferta y mesas por centro de venta'
    $centerPlanDialog.MinimumSize = $centerPlanDialog.Size
    $header = $centerPlanDialog.Controls[0]
    $centerPlanDialog.FormBorderStyle = 'FixedDialog'
    $centerPlanDialog.MaximizeBox = $false
    $centerPlanCenterBox = New-Object Windows.Forms.ComboBox
    $centerPlanCenterBox.DropDownStyle = 'DropDownList'
    $centerPlanCenterBox.SetBounds(126, 106, 183, 28)
    $centerPlanCenterBox.AccessibleName = 'Centro de venta'
    $addCenter = New-CatalogAction 'Añadir centro' 325 99 112
    $renameCenter = New-CatalogAction 'Renombrar' 446 99 99
    $deleteCenter = New-CatalogAction 'Quitar centro' 554 99 108
    $loadCenters = New-CatalogAction 'Leer desde Ágora' 671 99 130
    $loadCenters.Enabled = $null -ne $LoadFromAgora
    $centerInfo = New-Object Windows.Forms.Label
    $centerInfo.SetBounds(816, 105, 182, 28)
    $centerInfo.TextAlign = 'MiddleRight'
    $centerLabel = [Windows.Forms.Label]::new()
    $centerLabel.Text = 'Centro de venta'
    $centerLabel.SetBounds(24,106,96,28)
    $centerLabel.TextAlign = 'MiddleLeft'
    $centerInfo.AutoEllipsis = $true
    $offersLabel = New-Object Windows.Forms.Label
    $offersLabel.Text = 'Categorías del centro'
    $offersLabel.Font = [Drawing.Font]::new($centerPlanDialog.Font.FontFamily,12,[Drawing.FontStyle]::Bold)
    $offersLabel.SetBounds(24,153,278,26)
    $offerCount = [Windows.Forms.Label]::new()
    $offerCount.SetBounds(24,181,278,21)
    $offerCount.ForeColor = [Drawing.Color]::FromArgb(64,86,80)
    $markOffers = New-CatalogAction 'Marcar todas' 24 210 134
    $clearOffers = New-CatalogAction 'Desmarcar todas' 166 210 136
    $markOffers.Height = $clearOffers.Height = 30
    $planTitle = [Windows.Forms.Label]::new()
    $planTitle.Text = 'Plano de mesas'
    $planTitle.Font = $offersLabel.Font
    $planTitle.SetBounds(322,153,250,26)
    $planCount = [Windows.Forms.Label]::new()
    $planCount.SetBounds(580,153,255,26)
    $comparePlanButton = New-CatalogAction 'Comparar plano…' 845 147 153
    $comparePlanButton.Height = 31
    $comparePlanButton.Add_Click({
        try { & $ComparePlan $centerPlanDialog $centerPlanFloor.Tag.Center }
        catch { $centerPlanHint.Text = $_.Exception.GetBaseException().Message }
    })
    $planCount.TextAlign = 'MiddleRight'
    $planCount.ForeColor = $offerCount.ForeColor
    $centerPlanOffers = New-Object Windows.Forms.CheckedListBox
    $centerPlanOffers.SetBounds(24, 249, 278, 285)
    $centerPlanOffers.IntegralHeight = $false
    $centerPlanOffers.BorderStyle = 'FixedSingle'
    $centerPlanOffers.BackColor = $white
    $centerPlanOffers.ForeColor = $navy
    $centerPlanOffers.CheckOnClick = $true
    $centerPlanOffers.AccessibleName = 'Oferta de categorías'
    $centerPlanFloor = New-Object Windows.Forms.Panel
    $centerPlanFloor.SetBounds(322, 184, 676, 350)
    $centerPlanFloor.BackColor = $canvas
    $centerPlanFloor.BorderStyle = 'FixedSingle'
    $centerPlanFloor.AutoScroll = $true
    $centerPlanFloor.Tag = @{ Center = $null; Selected = $null; Drag = $null; Loading = $false }
    $addTable = New-CatalogAction 'Añadir mesa' 322 550 124
    $editTable = New-CatalogAction 'Editar mesa' 456 550 115
    $deleteTable = New-CatalogAction 'Quitar mesa' 581 550 116
    $centerPlanPublish = New-CatalogAction 'Publicar centro' 708 550 130
    $centerPlanPublishPlan = New-CatalogAction 'Publicar plano' 848 550 150 -Primary
    $importPhoto = New-CatalogAction 'Generar plano desde foto' 24 550 278
    $centerPlanHint = New-Object Windows.Forms.Label
    $centerPlanHint.SetBounds(24, 596, 974, 32)
    Set-CatalogStatusStyle $centerPlanHint
    $centerPlanHint.ForeColor = $offerCount.ForeColor
    $centerPlanHint.Text = if ($InitialStatus) { $InitialStatus } else { 'Arrastra las mesas para colocarlas. Guarda el borrador para conservar el plano.' }
    $centerPlanDialog.Controls.AddRange(@($centerLabel, $centerPlanCenterBox, $addCenter, $renameCenter, $deleteCenter, $loadCenters, $centerInfo, $offersLabel, $offerCount,
        $markOffers, $clearOffers, $centerPlanOffers, $planTitle, $planCount, $comparePlanButton,
        $centerPlanFloor, $addTable, $editTable, $deleteTable, $centerPlanPublish, $centerPlanPublishPlan, $importPhoto, $centerPlanHint))
    Add-Type -AssemblyName Microsoft.VisualBasic
    $centerPlanFloor.Add_Paint({
        param($sender, $eventArgs)
        $pen = [Drawing.Pen]::new([Drawing.Color]::FromArgb(230, 238, 235))
        try {
            for ($x = 0; $x -lt $sender.Width; $x += 25) { $eventArgs.Graphics.DrawLine($pen, $x, 0, $x, $sender.Height) }
            for ($y = 0; $y -lt $sender.Height; $y += 25) { $eventArgs.Graphics.DrawLine($pen, 0, $y, $sender.Width, $y) }
        } finally { $pen.Dispose() }
        if (!$sender.Controls.Count) {
            $message = if ($sender.Tag.Center) { "El plano aún no tiene mesas.`r`nAñade una mesa o genera el plano desde una foto." }
                else { 'Selecciona o añade un centro de venta.' }
            [Windows.Forms.TextRenderer]::DrawText($eventArgs.Graphics,$message,$sender.Font,$sender.ClientRectangle,
                [Drawing.Color]::FromArgb(64,86,80),'HorizontalCenter,VerticalCenter,WordBreak')
        }
    })
    $centerPlanOffers.Add_ItemCheck({
        param($sender,$eventArgs)
        $checked = $sender.CheckedItems.Count
        if ($eventArgs.CurrentValue -eq 'Checked') { $checked-- }
        if ($eventArgs.NewValue -eq 'Checked') { $checked++ }
        $offerCount.Text = "$checked de $($sender.Items.Count) categorías activas"
    })
    $markOffers.Add_Click({
        for ($i=0;$i -lt $centerPlanOffers.Items.Count;$i++) { $centerPlanOffers.SetItemChecked($i,$true) }
    })
    $clearOffers.Add_Click({
        for ($i=0;$i -lt $centerPlanOffers.Items.Count;$i++) { $centerPlanOffers.SetItemChecked($i,$false) }
    })
    $centerPlanStoreOffers = {
        if ($centerPlanFloor.Tag.Center) {
            $centerPlanFloor.Tag.Center.Offers = @($centerPlanOffers.CheckedItems | ForEach-Object { [string]$_ })
        }
    }.GetNewClosure()
    $centerPlanRender = {
        $state = $centerPlanFloor.Tag
        $state.Selected = $null
        $editTable.Enabled = $deleteTable.Enabled = $false
        while ($centerPlanFloor.Controls.Count) { $centerPlanFloor.Controls[0].Dispose() }
        $centerPlanFloor.AutoScrollPosition = [Drawing.Point]::Empty
        $centerPlanOffers.Items.Clear()
        $center = $state.Center
        $centerPlanFloor.Invalidate()
        $centerInfo.Text = if ($center.Tariff) { "Tarifa: $($center.Tariff)" } elseif ($center.AgoraId) { 'Centro de Ágora' } else { '' }
        $centerPlanOffers.Enabled = $addTable.Enabled = $renameCenter.Enabled = $deleteCenter.Enabled = $null -ne $center
        $centerPlanPublish.Enabled = $null -ne $center -and $null -ne $PublishToAgora
        $planTables = @(Get-CenterPlanTables $center)
        $comparePlanButton.Enabled = $null -ne $ComparePlan -and $null -ne $center
        $centerPlanPublishPlan.Enabled = $centerPlanPublish.Enabled -and $planTables.Count -gt 0
        $planCount.Text = if ($center) { "$($planTables.Count) mesas" } else { '' }
        $offerCount.Text = '0 de 0 categorías activas'
        $markOffers.Enabled = $clearOffers.Enabled = $false
        if (!$center) { return }
        $available = @($planCenterDrafts | ForEach-Object { $_.Offers; $_.AvailableCategories })
        foreach ($category in @(@($planCategoryLabels) + $available | Sort-Object -Unique)) {
            if ($category -and ($category -ne 'Sin categoría' -or $category -in $center.AvailableCategories)) {
                [void]$centerPlanOffers.Items.Add([string]$category, ($category -in $center.Offers))
            }
        }
        $offerCount.Text = "$($centerPlanOffers.CheckedItems.Count) de $($centerPlanOffers.Items.Count) categorías activas"
        $markOffers.Enabled = $clearOffers.Enabled = $centerPlanOffers.Items.Count -gt 0
        foreach ($table in $planTables) {
            $caption = if ($null -ne $table.Seats) { "$($table.Name)`r`n$($table.Seats) plazas" } else { [string]$table.Name }
            $tile = New-CatalogAction $caption 0 0 106
            $tile.Height = 56
            $tile.BackColor = [Drawing.ColorTranslator]::FromHtml('#DDF3E4')
            if ($table.Shape -eq 'Round') {
                $tile.Size = [Drawing.Size]::new(64, 64)
                $path = New-Object Drawing.Drawing2D.GraphicsPath
                try {
                    $path.AddEllipse(0, 0, 64, 64)
                    $oldRegion = $tile.Region
                    $tile.Region = [Drawing.Region]::new($path)
                    if ($oldRegion) { $oldRegion.Dispose() }
                } finally { $path.Dispose() }
            }
            $tile.Left = [Math]::Min([int]$table.X, $centerPlanFloor.ClientSize.Width - $tile.Width)
            $tile.Top = [int]$table.Y
            $tile.Tag = $table
            $tile.Add_MouseDown({
                param($sender, $eventArgs)
                if ($eventArgs.Button -ne 'Left') { return }
                $centerPlanFloor.Tag.Selected = $sender.Tag
                $editTable.Enabled = $deleteTable.Enabled = $true
                $planCount.Text = "$($centerPlanFloor.Controls.Count) mesas · Selección: $($sender.Tag.Name)"
                $centerPlanFloor.Tag.Drag = $eventArgs.Location
                foreach ($other in $centerPlanFloor.Controls) {
                    $other.BackColor = [Drawing.ColorTranslator]::FromHtml('#DDF3E4')
                    $other.ForeColor = $navy
                }
                $sender.BackColor = $accent
                $sender.ForeColor = $white
                $sender.BringToFront()
            })
            $tile.Add_MouseMove({
                param($sender, $eventArgs)
                if ($eventArgs.Button -ne 'Left' -or $null -eq $centerPlanFloor.Tag.Drag -or $sender.Tag -ne $centerPlanFloor.Tag.Selected) { return }
                $offset = $centerPlanFloor.Tag.Drag
                $sender.Left = [Math]::Max(0, [Math]::Min($centerPlanFloor.ClientSize.Width - $sender.Width, $sender.Left + $eventArgs.X - $offset.X))
                $scrollY = $centerPlanFloor.AutoScrollPosition.Y
                $sender.Top = [Math]::Max($scrollY, [Math]::Min($centerPlanFloor.ClientSize.Height - $sender.Height, $sender.Top + $eventArgs.Y - $offset.Y))
                $sender.Tag.X = $sender.Left
                $sender.Tag.Y = $sender.Top - $scrollY
            })
            $tile.Add_MouseUp({ $centerPlanFloor.Tag.Drag = $null })
            $tile.Add_Click({
                param($sender,$eventArgs)
                $centerPlanFloor.Tag.Selected = $sender.Tag
                $editTable.Enabled = $deleteTable.Enabled = $true
                $planCount.Text = "$($centerPlanFloor.Controls.Count) mesas · Selección: $($sender.Tag.Name)"
                foreach ($other in $centerPlanFloor.Controls) {
                    $other.BackColor = [Drawing.ColorTranslator]::FromHtml('#DDF3E4')
                    $other.ForeColor = $navy
                }
                $sender.BackColor = $accent
                $sender.ForeColor = $white
            })
            $centerPlanFloor.Controls.Add($tile)
        }
    }
    $centerPlanReload = {
        param([int]$Index)
        $centerPlanFloor.Tag.Loading = $true
        $centerPlanCenterBox.Items.Clear()
        foreach ($center in $planCenterDrafts) { [void]$centerPlanCenterBox.Items.Add([string]$center.Name) }
        $centerPlanCenterBox.SelectedIndex = $Index
        $centerPlanFloor.Tag.Loading = $false
        $centerPlanFloor.Tag.Center = if ($Index -ge 0) { $planCenterDrafts[$Index] }
        & $centerPlanRender
    }
    $centerPlanCenterBox.Add_SelectedIndexChanged({
        if ($centerPlanFloor.Tag.Loading) { return }
        & $centerPlanStoreOffers
        $centerPlanFloor.Tag.Center = if ($centerPlanCenterBox.SelectedIndex -ge 0) { $planCenterDrafts[$centerPlanCenterBox.SelectedIndex] }
        & $centerPlanRender
    })
    $loadCenters.Add_Click({
        & $centerPlanStoreOffers
        $selected = $centerPlanCenterBox.SelectedIndex
        try {
            $centerPlanDialog.UseWaitCursor = $true
            $status = & $LoadFromAgora $centerPlanDialog
            if ($status) {
                & $centerPlanReload $(if ($planCenterDrafts.Count) { [Math]::Max(0, $selected) } else { -1 })
                $centerPlanHint.Text = $status
            }
        } catch {
            [void][Windows.Forms.MessageBox]::Show($centerPlanDialog, $_.Exception.GetBaseException().Message, 'Leer centros de Ágora', 'OK', 'Warning')
        } finally { $centerPlanDialog.UseWaitCursor = $false }
    })
    $centerPlanPublishSelection = {
        param($sender, $eventArgs)
        if (!$centerPlanFloor.Tag.Center) { return }
        & $centerPlanStoreOffers
        try {
            $planName = ''
            if ($sender -eq $centerPlanPublishPlan) {
                $planName = [Microsoft.VisualBasic.Interaction]::InputBox(
                    'Nombre que aparecerá en Planos de Mesa de Ágora.', 'Publicar plano', $centerPlanFloor.Tag.Center.Name).Trim()
                if (!$planName) { return }
            }
            $result = & $PublishToAgora $centerPlanDialog $centerPlanFloor.Tag.Center $planName
            if ($result) {
                $centerPlanHint.Text = $result
                $centerInfo.Text = "Tarifa: $($centerPlanFloor.Tag.Center.Tariff)"
                [void][Windows.Forms.MessageBox]::Show($centerPlanDialog, $result, 'Centro publicado', 'OK', 'Information')
            }
        } catch {
            [void][Windows.Forms.MessageBox]::Show($centerPlanDialog, $_.Exception.GetBaseException().Message, 'Publicar en Ágora', 'OK', 'Warning')
        }
    }
    $centerPlanPublish.Add_Click($centerPlanPublishSelection)
    $centerPlanPublishPlan.Add_Click($centerPlanPublishSelection)
    $importPhoto.Add_Click({
        $picker = New-Object Windows.Forms.OpenFileDialog
        $picker.Title = 'Selecciona la foto del plano'
        $picker.Filter = 'Imágenes|*.jpg;*.jpeg;*.png;*.bmp'
        try {
            if ($picker.ShowDialog($centerPlanDialog) -ne 'OK') { return }
            $centerPlanDialog.UseWaitCursor = $true
            $labels = @(Read-CenterSketch $picker.FileName)
            $round = $labels.Count -gt 0
            if (!$round) { $labels = @(Read-VisualRows $picker.FileName -TableLabels -ErrorAction Stop) }
            if (!$labels.Count) { $centerPlanHint.Text = 'No se detectaron mesas ni etiquetas legibles en la foto.'; return }
            $centerPlanDialog.UseWaitCursor = $false
            $destination = Select-CenterSketchDestination $centerPlanDialog $planCenterDrafts $centerPlanCenterBox.SelectedIndex
            if (!$destination) { return }
            & $centerPlanStoreOffers
            $index = $destination.Index
            if ($index -lt 0) {
                $planCenterDrafts.Add([PSCustomObject]@{ Name = $destination.Name; Offers = @(); Tables = @() })
                $index = $planCenterDrafts.Count - 1
            }
            $center = $planCenterDrafts[$index]
            if ($center.PSObject.Properties['PhotoData']) { $center.PSObject.Properties.Remove('PhotoData') }
            $pending = Set-CenterSketchTables $center $labels ($centerPlanFloor.Width - 2) ($centerPlanFloor.Height - 2) -Round:$round
            & $centerPlanReload $index
            $centerPlanHint.Text = if ($pending) { "Plano generado · $pending mesas por identificar. Corrige sus nombres antes de publicar." }
                else { "Plano generado · $($labels.Count) mesas. Revisa los números y arrastra para ajustar la posición." }
        } catch {
            [void][Windows.Forms.MessageBox]::Show($centerPlanDialog, $_.Exception.GetBaseException().Message, 'Importar foto del plano', 'OK', 'Warning')
        } finally { $centerPlanDialog.UseWaitCursor = $false; $picker.Dispose() }
    })
    $addCenter.Add_Click({
        $name = [Microsoft.VisualBasic.Interaction]::InputBox('Nombre de la zona, por ejemplo Barra, Salón o Terraza.', 'Nuevo centro').Trim()
        if (!$name) { return }
        if ($name -in $planCenterDrafts.Name) { $centerPlanHint.Text = 'Ya existe un centro con ese nombre.'; return }
        & $centerPlanStoreOffers
        $planCenterDrafts.Add([PSCustomObject]@{ Name = $name; Offers = @(); Tables = @() })
        & $centerPlanReload ($planCenterDrafts.Count - 1)
    })
    $copyCenter = New-CatalogAction 'Copiar centro…' 322 147 130
    $copyCenter.Height=31
    $planTitle.SetBounds(466,153,220,26)
    $planCount.SetBounds(688,153,148,26)
    $centerPlanDialog.Controls.Add($copyCenter)
    $copyCenter.Add_Click({
        try {
            $source=$centerPlanFloor.Tag.Center
            if (!$source) { throw 'Selecciona el centro que quieres copiar.' }
            & $centerPlanStoreOffers
            $name=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre del nuevo centro','Copiar centro').Trim()
            if (!$name) { return }
            if ($name -in $planCenterDrafts.Name) { throw 'Ya existe un centro con ese nombre.' }
            $parts=@(
                [pscustomobject]@{Name='Categorías disponibles';Key='Offers'}
                [pscustomobject]@{Name='Mesas del plano';Key='Tables'}
                if ($source.Tariff) { [pscustomobject]@{Name="Tarifa · $($source.Tariff)";Key='Tariff'} }
                if ($source.AgoraId) { [pscustomobject]@{Name='Rutas de impresión de cocina';Key='Routes'} }
            )
            $chosen=@(Select-AgoraOpsRows $centerPlanDialog 'Configuración que quieres copiar' $parts -MarkAll)
            if (!$chosen.Count) { return }
            $planCenterDrafts.Add((Copy-AgoraCenterDraft $source $name $chosen.Key))
            & $centerPlanReload ($planCenterDrafts.Count-1)
            $centerPlanHint.Text="«$name» copiado al borrador. Revisa y publica el centro."
        } catch { $centerPlanHint.Text=$_.Exception.GetBaseException().Message }
    })
    $renameCenter.Add_Click({
        $center = $centerPlanFloor.Tag.Center
        if (!$center) { return }
        $name = [Microsoft.VisualBasic.Interaction]::InputBox('Nombre del centro', 'Renombrar centro', $center.Name).Trim()
        if (!$name -or $name -eq $center.Name) { return }
        if ($name -in $planCenterDrafts.Name) { $centerPlanHint.Text = 'Ya existe un centro con ese nombre.'; return }
        & $centerPlanStoreOffers
        $center.Name = $name
        & $centerPlanReload $centerPlanCenterBox.SelectedIndex
    })
    $deleteCenter.Add_Click({
        $index = $centerPlanCenterBox.SelectedIndex
        if ($index -lt 0) { return }
        $center = $planCenterDrafts[$index]
        if ($center.AgoraId -and $RetireFromAgora) {
            try {
                $status = & $RetireFromAgora $centerPlanDialog $center
                if (!$status) { return }
            } catch {
                $centerPlanHint.Text = $_.Exception.GetBaseException().Message
                return
            }
        } else {
            if ([Windows.Forms.MessageBox]::Show($centerPlanDialog, '¿Quitar el centro y sus mesas del borrador?', 'Quitar centro', 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
            $status = "Se quitó «$($center.Name)» del borrador."
        }
        $planCenterDrafts.RemoveAt($index)
        & $centerPlanReload ([Math]::Min($index, $planCenterDrafts.Count - 1))
        $centerPlanHint.Text = $status
    })
    $centerPlanEdit = {
        param([bool]$New)
        $center = $centerPlanFloor.Tag.Center
        if (!$center) { return }
        $table = $centerPlanFloor.Tag.Selected
        if (!$New -and !$table) { $centerPlanHint.Text = 'Selecciona una mesa en el plano.'; return }
        $default = if ($New) { "Mesa $($center.Tables.Count + 1)" } else { $table.Name }
        $name = [Microsoft.VisualBasic.Interaction]::InputBox('Nombre de la mesa', 'Mesa', $default).Trim()
        if (!$name) { return }
        if (@($center.Tables | Where-Object { $_ -ne $table -and $_.Name -eq $name }).Count) { $centerPlanHint.Text = 'Ese nombre de mesa ya existe en el centro.'; return }
        $defaultSeats = if ($New -or $null -eq $table.Seats) { '4' } else { [string]$table.Seats }
        $seatsText = [Microsoft.VisualBasic.Interaction]::InputBox('Número de plazas', 'Mesa', $defaultSeats)
        $seats = 0
        if (!$seatsText) { return }
        if (![int]::TryParse($seatsText, [ref]$seats) -or $seats -lt 1 -or $seats -gt 99) { $centerPlanHint.Text = 'Introduce entre 1 y 99 plazas.'; return }
        & $centerPlanStoreOffers
        if ($New) {
            $index = @(Get-CenterPlanTables $center).Count
            $center.Tables = @($center.Tables) + [PSCustomObject]@{ Name = $name; Seats = $seats; X = 12 + ($index % 5) * 125; Y = 12 + [Math]::Floor($index / 5) * 65 }
        } else {
            if ($table.NeedsReview -and $table.Name -ne $name) { $table.NeedsReview = $false }
            $table.Name = $name
            $table.Seats = $seats
        }
        & $centerPlanRender
    }
    $addTable.Add_Click({ & $centerPlanEdit $true })
    $editTable.Add_Click({ & $centerPlanEdit $false })
    $deleteTable.Add_Click({
        if (!$centerPlanFloor.Tag.Selected) { $centerPlanHint.Text = 'Selecciona una mesa en el plano.'; return }
        if ([Windows.Forms.MessageBox]::Show($centerPlanDialog, '¿Quitar la mesa del borrador?', 'Quitar mesa', 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
        & $centerPlanStoreOffers
        $centerPlanFloor.Tag.Center.Tables = @($centerPlanFloor.Tag.Center.Tables | Where-Object { $_ -ne $centerPlanFloor.Tag.Selected })
        & $centerPlanRender
    })
    Set-WorkspaceHeader $header
    $startingCenter=if ($planCenterDrafts.Count) { 0 } else { -1 }
    if ($FocusCategory) {
        for ($i=0;$i -lt $planCenterDrafts.Count;$i++) {
            if ($FocusCategory -in $planCenterDrafts[$i].Offers) { $startingCenter=$i;break }
        }
    }
    & $centerPlanReload $startingCenter
    if ($FocusCategory) {
        for ($i=0;$i -lt $centerPlanOffers.Items.Count;$i++) {
            if ([string]$centerPlanOffers.Items[$i] -eq $FocusCategory) { $centerPlanOffers.SelectedIndex=$i;break }
        }
    }
    $workspace.SaveOffers = $centerPlanStoreOffers
    try { Show-WorkspacePage $centerPlanDialog 'Centros y planos' } finally { $workspace.SaveOffers = $null }
}

function Get-CatalogAllergenSuggestions([string]$ProductName, [string]$Ingredients, [string]$Category) {
    $text = ("$ProductName $Ingredients $Category").Normalize([Text.NormalizationForm]::FormD)
    $text = ($text -replace '\p{Mn}', '').ToLowerInvariant()
    if ($text -match '\b(?:sin|vegano|vegana|vegetal|libre de|no contiene)\b') { return }

    $patterns = [ordered]@{
        'Gluten' = 'gluten|trigo|centeno|cebada|espelta|pan|tostadas?|molletitos?|brioche|croquetas?|rebozad[oa]s?'
        'Crustáceos' = 'crustaceos?|gambas?|langostinos?|cigalas?|bogavantes?|cangrejos?'
        'Huevos' = 'huevos?|tortillas?|mayonesas?|mahonesas?'
        'Pescado' = 'pescados?|bacalao|at[uú]n|salmon|anchoas?|boquerones?|merluza|sardinas?'
        'Cacahuetes' = 'cacahuetes?|cacahuates?|mani'
        'Soja' = 'soja|soya|tofu|miso'
        'Lácteos' = 'lacteos?|leche|quesos?|mantequilla|nata|yogur(?:es)?|crema de queso'
        'Frutos de cáscara' = 'frutos de cascara|almendras?|avellanas?|nueces?|pistachos?|anacardos?'
        'Apio' = 'apio'
        'Mostaza' = 'mostaza'
        'Sésamo' = 'sesamo|tahini'
        'Sulfitos' = 'sulfitos?|vinos?|oloroso|amontillado|pedro ximenez'
        'Altramuces' = 'altramu(?:z|ces)'
        'Moluscos' = 'moluscos?|mejillones?|almejas?|ostras?|calamares?|chipirones?|pulpo|sepia'
    }
    foreach ($entry in $patterns.GetEnumerator()) {
        if ($text -match ('\b(?:' + $entry.Value + ')\b')) { $entry.Key }
    }
}
function Test-CatalogAllergenNote([string]$Note) {
    $Note.Trim() -and $Note -notmatch '^\s*\(?(?:al[eé]rgenos?|contiene|trazas|puede contener|sin informaci[oó]n|pendiente|sin indicar|n/?d|n/?a|[-–—]+)\s*[:.]*\)?\s*$'
}

function Set-CatalogAllergenStatus($ProductRow) {
    $cell = $ProductRow.Cells[8]
    $note = ([string]$ProductRow.Tag.Alergenos).Trim()
    $hasNote = Test-CatalogAllergenNote $note
    $suggestions = @(Get-CatalogAllergenSuggestions $ProductRow.Cells[0].Value $ProductRow.Tag.Ingredientes $ProductRow.Cells[1].Value)
    if (!$hasNote) {
        $cell.Value = if ($suggestions.Count) { 'Sugerencias' } else { 'Sin información' }
    }
    elseif ($ProductRow.Tag.AlergenosRevisados) { $cell.Value = 'Revisado' }
    else { $cell.Value = 'Por revisar' }
    $cell.ToolTipText = if ($note) { $note } else { $suggestions -join ', ' }
    $cell.Style.BackColor = if ($hasNote -and $ProductRow.Tag.AlergenosRevisados) {
        [Drawing.Color]::FromArgb(224, 244, 236)
    } else { [Drawing.Color]::FromArgb(255, 241, 209) }
}

function Show-CatalogAllergens($Owner, $Products) {
    $dialog = New-CatalogDialog $Owner 'Alérgenos por producto' 'Revisa las declaraciones de la carta y completa las filas sin información'
    $list = New-CatalogGrid
    $list.SetBounds(24, 107, 974, 444)
    [void]$list.Columns.Add('Product', 'Producto')
    [void]$list.Columns.Add('Note', 'Declaración confirmada o de la carta')
    $checked = New-Object Windows.Forms.DataGridViewCheckBoxColumn
    $checked.HeaderText = 'Revisado'
    [void]$list.Columns.Add($checked)
    [void]$list.Columns.Add('Suggested', 'Sugerencias · comprobar receta')
    $list.Columns[3].ReadOnly = $true
    $list.Columns[3].FillWeight = 130
    $list.Columns[3].DefaultCellStyle.WrapMode = 'True'
    $list.Columns[0].ReadOnly = $true
    $list.Columns[0].FillWeight = 100
    $list.Columns[1].FillWeight = 175
    $list.Columns[2].FillWeight = 43
    $list.Columns[1].DefaultCellStyle.WrapMode = 'True'
    $list.AutoSizeRowsMode = 'AllCells'
    foreach ($product in $Products.Rows) {
        $suggestions = @(Get-CatalogAllergenSuggestions $product.Cells[0].Value $product.Tag.Ingredientes $product.Cells[1].Value)
        $i = $list.Rows.Add(@([string]$product.Cells[0].Value, [string]$product.Tag.Alergenos, [bool]$product.Tag.AlergenosRevisados, ($suggestions -join ', ')))
        $list.Rows[$i].Tag = $product
    }
    $hint = New-Object Windows.Forms.Label
    $hint.Text = 'Comprueba las sugerencias con la receta o ficha del proveedor antes de añadirlas a la declaración.'
    $hint.SetBounds(24, 577, 710, 40)
    $hint.Anchor = 'Bottom, Left, Right'
    $save = New-CatalogAction 'Guardar revisión' 828 571 170 -Primary
    $save.Anchor = 'Bottom, Right'
    $save.Enabled = $list.Rows.Count -gt 0
    $list.Add_CellValueChanged({
        param($sender, $eventArgs)
        if ($eventArgs.ColumnIndex -eq 1 -and $eventArgs.RowIndex -ge 0) {
            $sender.Rows[$eventArgs.RowIndex].Cells[2].Value = $false
        }
    })
    $save.Add_Click({
        if (!$list.EndEdit()) { return }
        foreach ($row in $list.Rows) {
            if ($row.Cells[2].Value -and !(Test-CatalogAllergenNote ([string]$row.Cells[1].Value))) {
                $hint.Text = "Completa la declaración de la fila $($row.Index + 1) antes de marcarla como revisada."
                return
            }
        }
        foreach ($row in $list.Rows) {
            $product = $row.Tag
            $product.Tag | Add-Member -NotePropertyMembers @{
                Alergenos = ([string]$row.Cells[1].Value).Trim()
                AlergenosRevisados = [bool]$row.Cells[2].Value
            } -Force
            Set-CatalogAllergenStatus $product
        }
        $dialog.DialogResult = 'OK'
    })
    $dialog.Controls.AddRange(@($list,$hint,$save))
    try { [void]$dialog.ShowDialog($Owner) } finally { $dialog.Dispose() }
}
