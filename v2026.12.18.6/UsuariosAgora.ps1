
function ConvertFrom-AgoraWhatsAppUsers([string]$Text) {
    $lines = @(foreach ($line in $Text -split '\r?\n') {
        $clean = ($line -replace '[\u200e\u200f\u202a-\u202e\u2066-\u2069]','').Trim()
        $clean = $clean -replace '^\[?\d{1,4}[/. -]\d{1,2}[/. -]\d{2,4},?\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]\.?\s*m\.?)?\]?\s*(?:-\s*)?[^:]+:\s*',''
        if ($clean) { $clean }
    })
    $table = @($lines | Where-Object { $_ -match '[;|\t]' } | ForEach-Object { [pscustomobject]@{ Cells=@($_ -split '[;|\t]') } } | ConvertTo-AgoraUserRows)
    if ($table.Count) {
        foreach ($entry in $table) {
            $entry.Pos = $entry.Mobile = $entry.Admin = ''
            $entry
        }
        return
    }

    foreach ($line in $lines) {
        $marked = $line -match '^(?:[-*•]|\d{1,3}[.)])\s+'
        $line = $line -replace '^(?:[-*•]|\d{1,3}[.)])\s+',''
        $cells = @($line -split '\s*(?:[;|\t]|\s[-–—]\s)\s*',2)
        if (!$marked -and $cells.Count -lt 2) { continue }
        $name = $cells[0].Trim()
        if ($name -match '^(nombre|usuario|empleado)$' -or $name.Length -gt 120 -or
            $name -notmatch '^\p{L}[\p{L}\p{M} .''\u2019\-]*$') { continue }
        $profile = if ($cells.Count -eq 2) { $cells[1].Trim() } else { '' }
        [pscustomobject]@{ Name=$name; Profile=$profile; Pos=''; Mobile=''; Admin='' }
    }
}

function Read-AgoraWhatsAppText($Owner,[string]$Title='Pegar usuarios de WhatsApp',
    [string]$Prompt='Pega la lista que te envió el cliente. Usa una línea por persona, por ejemplo «Ana Ruiz - Camarero».') {
    $dialog = [Windows.Forms.Form]::new()
    try {
        $dialog.Text = $Title
        $dialog.Font = $Owner.Font
        $dialog.StartPosition = 'CenterParent'
        $dialog.ClientSize = [Drawing.Size]::new(640,400)
        $dialog.FormBorderStyle = 'FixedDialog'
        $dialog.MinimizeBox = $dialog.MaximizeBox = $false
        $hint = [Windows.Forms.Label]::new()
        $hint.Text = $Prompt
        $hint.SetBounds(20,18,600,40)
        $inputText = [Windows.Forms.TextBox]::new()
        $inputText.AccessibleName = $Title
        $inputText.Multiline = $true
        $inputText.ScrollBars = 'Vertical'
        $inputText.SetBounds(20,66,600,265)
        $review = New-CatalogAction 'Revisar texto' 450 347 170 -Primary
        $review.DialogResult = 'OK'
        $review.Enabled = $false
        $inputText.Add_TextChanged({ $review.Enabled = -not [string]::IsNullOrWhiteSpace($inputText.Text) })
        $cancel = New-CatalogAction 'Cancelar' 318 347 120
        $cancel.DialogResult = 'Cancel'
        $dialog.CancelButton = $cancel
        $dialog.Controls.AddRange(@($hint,$inputText,$review,$cancel))
        [void]$inputText.Select()
        if ($dialog.ShowDialog($Owner) -eq 'OK') { $inputText.Text }
    } finally { $dialog.Dispose() }
}

function Get-AgoraUserField([string]$Header) {
    switch -Regex (Get-CatalogNameKey $Header) {
        '^(usuario|nombre|nombredeusuario|nombrecompleto|empleado)$' { 'Name'; break }
        '^(perfil|perfildeusuario|rol)$' { 'Profile'; break }
        '^(clave|contrasena|pin)?tpv$|^pin$' { 'Pos'; break }
        '^(clave|contrasena|pin)?comandera$' { 'Mobile'; break }
        '^(clave|contrasena|pin)(de)?(administracion|administrador|web|admin)$' { 'Admin'; break }
        '^(clave|contrasena)(comun)?$' { 'Common'; break }
    }
}

function ConvertTo-AgoraUserRows {
    begin { $columns = $null }
    process {
        $cells = if ($_.PSObject.Properties['Cells']) { @($_.Cells) } else { @($_) }
        if ($cells.Count -eq 1 -and $cells[0] -match '[;|\t]') { $cells = @($cells[0] -split '[;|\t]') }
        $labels = @(foreach ($cell in $cells) { [string](Get-AgoraUserField $cell) })
        if ('Name' -in $labels -and ('Profile' -in $labels -or $cells.Count -eq 1)) {
            $columns = $labels
        } elseif ($columns -and $cells.Count -eq $columns.Count) {
            $values = @{}
            for ($index=0; $index -lt $columns.Count; $index++) {
                if ($columns[$index]) { $values[$columns[$index]] = ([string]$cells[$index]).Trim() }
            }
            if ($values.Name) {
                [pscustomobject]@{
                    Name = $values.Name
                    Profile = [string]$values.Profile
                    Pos = if ($values.ContainsKey('Pos')) { $values.Pos } else { [string]$values.Common }
                    Mobile = if ($values.ContainsKey('Mobile')) { $values.Mobile } else { [string]$values.Common }
                    Admin = if ($values.ContainsKey('Admin')) { $values.Admin } else { [string]$values.Common }
                }
            }
        }
    }
}

function Read-LegacyWordUserRows($Path) {
    try { $word = New-Object -ComObject Word.Application -ErrorAction Stop }
    catch { throw 'Para leer .doc necesitas Microsoft Word. También puedes guardar el documento en .docx.' }
    $document = $null
    try {
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $document = $word.Documents.Open($Path, $false, $true, $false)
        foreach ($table in $document.Tables) {
            foreach ($row in $table.Rows) {
                ,@(foreach ($cell in $row.Cells) { $cell.Range.Text.TrimEnd([char]13, [char]7) })
            }
        }
        if (!$document.Tables.Count) {
            foreach ($line in $document.Content.Text -split '[\r\n]+') { ,@($line) }
        }
    } finally {
        if ($document) { $document.Close(0); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) }
        $word.Quit(0)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    }
}

function Read-AgoraUserFile($Path) {
    $ErrorActionPreference = 'Stop'
    switch ([IO.Path]::GetExtension($Path).ToLowerInvariant()) {
        { $_ -in '.docx', '.xlsx' } {
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $package = [IO.Compression.ZipFile]::OpenRead($Path)
            try {
                if ($_ -eq '.docx') { Read-WordRows $package | ConvertTo-AgoraUserRows }
                else { Read-ExcelRows $package | ConvertTo-AgoraUserRows }
            } finally { $package.Dispose() }
        }
        '.doc' { Read-LegacyWordUserRows $Path | ConvertTo-AgoraUserRows }
        '.csv' {
            Add-Type -AssemblyName Microsoft.VisualBasic
            $reader = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($Path)
            try {
                $first = $reader.PeekChars(512)
                $reader.HasFieldsEnclosedInQuotes = $true
                $reader.SetDelimiters($(if ($first -like '*;*') { ';' } else { ',' }))
                & { while (!$reader.EndOfData) { ,$reader.ReadFields() } } | ConvertTo-AgoraUserRows
            } finally { $reader.Dispose() }
        }
        default { Read-VisualRows $Path -RawCells | ConvertTo-AgoraUserRows }
    }
}

function Write-AgoraUsers($ConnectionString, $Users) {
    $ErrorActionPreference = 'Stop'
    $payload = New-Object System.Xml.XmlDocument
    $root = $payload.AppendChild($payload.CreateElement('users'))
    foreach ($account in $Users) {
        if (!$account.Name -or $account.Name.Length -gt 120 -or !$account.ProfileId -or
            $account.Pos -notmatch '^[0-9]{0,12}$' -or $account.Mobile -notmatch '^[0-9]{0,12}$' -or
            $account.Admin.Length -gt 30 -or !($account.Pos -or $account.Mobile -or $account.Admin)) {
            throw "Revisa el nombre, el perfil y las claves de «$($account.Name)»."
        }
        $item = $root.AppendChild($payload.CreateElement('user'))
        foreach ($field in 'Name','ProfileId','Pos','Mobile','Admin') { $item.SetAttribute($field, [string]$account.$field) }
    }
    $result = Invoke-AgoraXmlSql $ConnectionString 'ImportarUsuariosAgora.sql' $payload.OuterXml -Json
    foreach ($record in $result) { $record }
}

function Invoke-AgoraXmlSql($ConnectionString, [string]$File, [string]$Xml, [switch]$Json) {
    $ErrorActionPreference = 'Stop'
    $sql = [IO.File]::ReadAllText((Join-Path $PSScriptRoot $File))
    $connection = New-Object System.Data.Odbc.OdbcConnection($ConnectionString)
    try {
        $connection.ConnectionTimeout = 5
        $connection.Open()
        $command = $connection.CreateCommand()
        try {
            $command.CommandTimeout = 30
            $command.CommandText = $sql
            $command.Parameters.Add('users','NText',$xml.Length).Value = $xml
            if (!$Json) { return [int]$command.ExecuteScalar() }
            $reader = $command.ExecuteReader()
            try {
                $jsonText = New-Object Text.StringBuilder
                while ($reader.Read()) { [void]$jsonText.Append($reader.GetString(0)) }
                if ($jsonText.Length) { ConvertFrom-Json $jsonText.ToString() }
            } finally { $reader.Dispose() }
        } finally { $command.Dispose() }
    } finally { $connection.Dispose() }
}

function Edit-AgoraUserKeys($Owner, $Account) {
    $editor = New-Object Windows.Forms.Form
    $editor.Text = "Claves de acceso · $($Account.Name)"
    $editor.Font = $Owner.Font
    $editor.BackColor = $canvas
    $editor.StartPosition = 'CenterParent'
    $editor.FormBorderStyle = 'FixedDialog'
    $editor.ClientSize = [Drawing.Size]::new(460, 220)
    $editor.MaximizeBox = $editor.MinimizeBox = $false
    $inputs = @{}
    $top = 22
    foreach ($field in 'Pos','Mobile','Admin') {
        $label = New-Object Windows.Forms.Label
        $label.Text = @{Pos='Clave TPV'; Mobile='Clave Comandera'; Admin='Clave Administración'}[$field]
        $label.SetBounds(20,$top,185,25)
        $input = New-Object Windows.Forms.TextBox
        $input.UseSystemPasswordChar = $true
        $input.AccessibleName = $label.Text
        $input.MaxLength = if ($field -eq 'Admin') { 30 } else { 12 }
        $input.Text = [string]$Account.$field
        $input.SetBounds(212,$top,225,26)
        $inputs[$field] = $input
        $editor.Controls.AddRange(@($label,$input))
        $top += 43
    }
    $save = New-CatalogAction 'Aceptar' 319 160 118 -Primary
    $cancel = New-CatalogAction 'Cancelar' 192 160 118
    $save.DialogResult = 'OK'
    $cancel.DialogResult = 'Cancel'
    $editor.AcceptButton = $save
    $editor.CancelButton = $cancel
    $editor.Controls.AddRange(@($save,$cancel))
    try {
        if ($editor.ShowDialog($Owner) -eq 'OK') {
            foreach ($field in 'Pos','Mobile','Admin') { $Account.$field = $inputs[$field].Text }
        }
    } finally { $editor.Dispose() }
}

function Show-AgoraUsers($Owner, $ConnectionString, [string]$Destination) {
    $profiles = @(Read-AgoraJson $ConnectionString 'SELECT Id, Name FROM dbo.UserProfile WHERE DeletionDate IS NULL ORDER BY Name FOR JSON PATH;')
    if (!$profiles.Count) { throw 'Ágora no tiene perfiles activos para asignar a los usuarios.' }
    $byProfile = @{}
    $profileLabels = @{}
    $byLabel = @{}
    foreach ($profile in $profiles) {
        $label = if (@($profiles | Where-Object Name -eq $profile.Name).Count -gt 1) {
            "$($profile.Name) · Id $($profile.Id)"
        } else { [string]$profile.Name }
        $byProfile[[string]$profile.Id] = $profile
        $profileLabels[[string]$profile.Id] = $label
        $byLabel[$label] = $profile
    }
    $accountPage = New-CatalogDialog $Owner 'Usuarios de Ágora' 'Importa y revisa las cuentas antes de crearlas'
    Set-WorkspaceHeader $accountPage.Controls[0]
    $accountGrid = New-CatalogGrid
    $accountGrid.SetBounds(24, 158, 680, 350)
    $accountGrid.MultiSelect = $true
    [void]$accountGrid.Columns.Add('Name','Nombre')
    $profileColumn = New-Object Windows.Forms.DataGridViewComboBoxColumn
    $profileColumn.HeaderText = 'Perfil'
    foreach ($profile in $profiles) { [void]$profileColumn.Items.Add($profileLabels[[string]$profile.Id]) }
    [void]$accountGrid.Columns.Add($profileColumn)
    [void]$accountGrid.Columns.Add('Keys','Claves configuradas')
    $accountGrid.Columns[2].ReadOnly = $true
    $loadAccounts = New-CatalogAction 'Seleccionar archivo' 24 106 172 -Primary
    $pasteAccounts = New-CatalogAction 'Pegar desde WhatsApp' 203 106 164 -Primary
    $editKeys = New-CatalogAction 'Editar claves' 377 106 108
    $removeAccount = New-CatalogAction 'Quitar fila' 495 106 85
    $assignProfile = New-CatalogAction 'Asignar perfil' 590 106 108
    $manageAccounts = New-CatalogAction 'Usuarios existentes' 708 106 155
    $userHistory = New-CatalogAction 'Historial' 873 106 90
    $assignProfile.Add_Click({
        if (!$accountGrid.EndEdit() -or !$accountGrid.SelectedRows.Count) { return }
        $label = Select-AgoraUserProfile $Owner @($byLabel.Keys | Sort-Object)
        if (!$label) { return }
        foreach ($selectedAccount in $accountGrid.SelectedRows) { $selectedAccount.Cells[1].Value = $label }
        $accountHint.Text = "Perfil «$label» asignado a $($accountGrid.SelectedRows.Count) filas."
    })
    $manageAccounts.Add_Click({
        try { Show-AgoraUserManagement $Owner $ConnectionString $Destination $byLabel }
        catch { $accountHint.Text = 'No se pudieron consultar los usuarios existentes.' }
    })
    $userHistory.Add_Click({ Show-AgoraHistory $Owner $Destination $null -Users })
    $publishAccounts = New-CatalogAction 'Importar usuarios' 818 570 180 -Primary
    $publishAccounts.Anchor = 'Bottom, Right'
    $accountHint = New-Object Windows.Forms.Label
    $accountHint.Text = 'Copia la lista de WhatsApp o carga un archivo. Luego revisa los perfiles y las claves.'
    $accountHint.SetBounds(24,524,974,40)
    Set-CatalogStatusStyle $accountHint
    $accountHint.Anchor = 'Bottom, Left, Right'
    $accountCard=[Windows.Forms.Panel]::new()
    $accountCard.SetBounds(722,158,276,350)
    $accountCard.Anchor='Top, Bottom, Right'
    $accountCard.BackColor=$white
    Set-CatalogRoundedControl $accountCard 10
    $accountTitle=[Windows.Forms.Label]::new()
    $accountTitle.Font=[Drawing.Font]::new('Segoe UI Semibold',14)
    $accountTitle.SetBounds(16,16,244,48)
    $accountTitle.AutoEllipsis=$true
    $accountDetails=[Windows.Forms.Label]::new()
    $accountDetails.SetBounds(16,76,244,174)
    $accountDetails.ForeColor=$muted
    $accountCard.Controls.AddRange(@($accountTitle,$accountDetails))
    $showAccount={
        $row=$accountGrid.CurrentRow
        $accountTitle.Text=if ($row) { [string]$row.Cells[0].Value } else { 'Revisión de usuarios' }
        $accountDetails.Text=if ($row) {
            "Perfil`n$($row.Cells[1].Value)`n`nClaves configuradas`n$($row.Cells[2].Value)"
        } else { 'Carga un archivo o pega la lista del cliente para revisar los perfiles y las claves.' }
    }
    $accountGrid.Add_CurrentCellChanged($showAccount)
    $accountGrid.Add_CellValueChanged($showAccount)
    & $showAccount
    $accountPage.Controls.AddRange(@($loadAccounts,$pasteAccounts,$editKeys,$removeAccount,$assignProfile,$manageAccounts,$userHistory,$publishAccounts,$accountGrid,$accountHint,$accountCard))
    $clientList = @{Rows=@()}
    $compareUsers = New-CatalogAction 'Comparar lista…' 613 570 190
    $compareUsers.Anchor = 'Bottom, Right'
    $compareUsers.Enabled = $false
    $accountPage.Controls.Add($compareUsers)
    $compareUsers.Add_Click({
        try {
            [void]$accountGrid.EndEdit()
            $reviewList = @($clientList.Rows | ForEach-Object {
                $original = $_
                $edited = $accountGrid.Rows | Where-Object { $_.Tag -eq $original } | Select-Object -First 1
                if ($edited) { [pscustomobject]@{Name=[string]$edited.Cells[0].Value; Profile=$byLabel[[string]$edited.Cells[1].Value].Name} }
                else { $original }
            })
            Show-AgoraUserReconciliation $Owner $ConnectionString $Destination $reviewList $byLabel
        } catch { $accountHint.Text=$_.Exception.GetBaseException().Message }
    })
    $showKeys = {
        param($accountRow)
        $labels = @(if ($accountRow.Tag.Pos) { 'TPV' }; if ($accountRow.Tag.Mobile) { 'Comandera' }; if ($accountRow.Tag.Admin) { 'Administración' })
        $accountRow.Cells[2].Value = if ($labels.Count) { $labels -join ', ' } else { 'Pendientes · doble clic para editar' }
    }
    $getExisting = {
        $names = @{}
        foreach ($person in @(Read-AgoraJson $ConnectionString 'SELECT Name FROM dbo.[User] WHERE DeletionDate IS NULL FOR JSON PATH;')) {
            $names[([string]$person.Name).Trim()] = $true
        }
        $names
    }
    $stageAccounts = {
        param($entries)
        $clientList.Rows = @($entries)
        $compareUsers.Enabled = $clientList.Rows.Count -gt 0
        $known = & $getExisting
        foreach ($previous in $accountGrid.Rows) { $known[([string]$previous.Cells[0].Value).Trim()] = $true }
        foreach ($entry in $entries) {
            if ($known.ContainsKey($entry.Name)) { continue }
            $known[$entry.Name] = $true
            $targetProfile = @($profiles | Where-Object Name -eq $entry.Profile)
            $rowIndex = $accountGrid.Rows.Add()
            $accountRow = $accountGrid.Rows[$rowIndex]
            $accountRow.Cells[0].Value = $entry.Name
            if ($targetProfile.Count -eq 1) { $accountRow.Cells[1].Value = $profileLabels[[string]$targetProfile[0].Id] }
            $accountRow.Tag = $entry
            & $showKeys $accountRow
        }
        $accountHint.Text = if ($accountGrid.Rows.Count) { "$($accountGrid.Rows.Count) usuarios pendientes. Revisa el perfil y las claves." }
            else { 'No hay usuarios nuevos en la lista.' }
    }
    $pasteAccounts.Add_Click({
        try {
            $text = Read-AgoraWhatsAppText $Owner
            if (!$text -or !$accountGrid.EndEdit()) { return }
            $entries = @(ConvertFrom-AgoraWhatsAppUsers $text)
            if (!$entries.Count) {
                $accountHint.Text = 'No se detectaron usuarios. Escribe cada uno como «Nombre - Perfil» o usa una lista con viñetas.'
                return
            }
            $accountPage.UseWaitCursor = $true
            & $stageAccounts $entries
        } catch {
            $accountHint.Text = 'No se pudo preparar la lista o consultar los usuarios de Ágora.'
        } finally { $accountPage.UseWaitCursor = $false }
    })
    $loadAccounts.Add_Click({
        $filePicker = New-Object Windows.Forms.OpenFileDialog
        $filePicker.Title = 'Selecciona un documento de usuarios'
        $filePicker.Filter = 'Documentos e imágenes|*.doc;*.docx;*.pdf;*.xlsx;*.csv;*.png;*.jpg;*.jpeg;*.bmp;*.tif;*.tiff'
        try {
            if ($filePicker.ShowDialog($Owner) -ne 'OK') { return }
            $accountGrid.EndEdit() | Out-Null
            $accountPage.UseWaitCursor = $true
            $entries = @(Read-AgoraUserFile $filePicker.FileName)
            if (!$entries.Count) { $accountHint.Text = 'No se detectaron usuarios. Comprueba los encabezados y que cada usuario ocupe una fila.'; return }
            & $stageAccounts $entries
        } catch {
            $accountHint.Text = 'No se pudo leer el archivo o consultar los usuarios de Ágora.'
        } finally { $accountPage.UseWaitCursor = $false; $filePicker.Dispose() }
    })
    $editAccountKeys = {
        param($accountRow)
        if (!$accountRow) { return }
        Edit-AgoraUserKeys $Owner $accountRow.Tag
        & $showKeys $accountRow
        $accountHint.Text = 'Configura al menos una clave por usuario antes de importar.'
    }
    $editKeys.Add_Click({ & $editAccountKeys $accountGrid.CurrentRow })
    $accountGrid.Add_CellDoubleClick({
        param($sender,$eventArgs)
        if ($eventArgs.RowIndex -ge 0 -and $eventArgs.ColumnIndex -eq 2) {
            & $editAccountKeys $accountGrid.Rows[$eventArgs.RowIndex]
        }
    })
    $removeAccount.Add_Click({ if ($accountGrid.CurrentRow) { $accountGrid.Rows.Remove($accountGrid.CurrentRow) } })
    $publishAccounts.Add_Click({
        if (!$accountGrid.EndEdit() -or !$accountGrid.Rows.Count) { return }
        $withoutKeys = @($accountGrid.Rows | Where-Object { !($_.Tag.Pos -or $_.Tag.Mobile -or $_.Tag.Admin) })
        if ($withoutKeys.Count) {
            $names = @($withoutKeys | Select-Object -First 4 | ForEach-Object { [string]$_.Cells[0].Value }) -join ', '
            if ($withoutKeys.Count -gt 4) { $names += " y $($withoutKeys.Count - 4) más" }
            $accountGrid.CurrentCell = $withoutKeys[0].Cells[2]
            $accountHint.Text = "Faltan claves de acceso en $($withoutKeys.Count) cuentas ($names). Haz doble clic en «Claves configuradas» o pulsa «Editar claves»."
            return
        }
        $seen = @{}
        $pendingUsers = @(foreach ($accountRow in $accountGrid.Rows) {
            $person = $accountRow.Tag
            $name = ([string]$accountRow.Cells[0].Value).Trim()
            $profileId = [string]$byLabel[[string]$accountRow.Cells[1].Value].Id
            if (!$name -or $seen.ContainsKey($name) -or $name.Length -gt 120) {
                $accountGrid.CurrentCell = $accountRow.Cells[0]
                $accountHint.Text = "Escribe un nombre único de hasta 120 caracteres en la fila $($accountRow.Index + 1)."
                return
            }
            if (!$byProfile.ContainsKey($profileId)) {
                $accountGrid.CurrentCell = $accountRow.Cells[1]
                $accountHint.Text = "Selecciona un perfil para «$name»."
                return
            }
            if ($person.Pos -notmatch '^[0-9]{0,12}$' -or $person.Mobile -notmatch '^[0-9]{0,12}$' -or $person.Admin.Length -gt 30) {
                $accountGrid.CurrentCell = $accountRow.Cells[2]
                $accountHint.Text = "Revisa las claves de «$name». TPV y Comandera admiten hasta 12 dígitos."
                return
            }
            $seen[$name] = $true
            [pscustomobject]@{ Name=$name; ProfileId=[int]$profileId; Pos=$person.Pos; Mobile=$person.Mobile; Admin=$person.Admin }
        })
        $profileSummary = @($pendingUsers | Group-Object ProfileId | ForEach-Object { "$($_.Count) · $($byProfile[$_.Name].Name)" }) -join "`r`n"
        if ([Windows.Forms.MessageBox]::Show($Owner, "¿Crear $($pendingUsers.Count) usuarios en $Destination?`r`n`r`n$profileSummary",
                'Importar usuarios', 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
        try {
            $accountPage.UseWaitCursor = $true
            $requested = @($pendingUsers | Select-Object Name, ProfileId)
            $audit = Start-AgoraHistory $Destination 'Usuarios · Altas' 'Importación de usuarios' @{ Solicitud = $requested }
            $created = @(Write-AgoraUsers $ConnectionString $pendingUsers | Where-Object { $_ })
            $total = $created.Count
            Complete-AgoraHistory $audit @($created | ForEach-Object {
                @{ Id = $_.Id; Nombre = $_.Name; Perfil = $byProfile[[string]$_.ProfileId].Name }
            })
            $accountGrid.Rows.Clear()
            $accountHint.Text = "$total usuarios creados en Ágora. Las cuentas existentes se conservaron."
        } catch {
            $cause = $_.Exception.GetBaseException()
            $codes = @(if ($cause -is [System.Data.Odbc.OdbcException]) { $cause.Errors | ForEach-Object NativeError })
            $accountHint.Text = if (51080 -in $codes) { 'El esquema de Ágora no es compatible con esta importación.' }
                elseif (51081 -in $codes) { 'Un perfil ya no está activo. Vuelve a abrir Usuarios y selecciona sus perfiles actuales.' }
                elseif ($codes.Count) { "Ágora rechazó el lote (SQL $($codes -join ', ')). Las filas siguen en revisión." }
                else { 'No se pudo completar la importación. Las filas siguen en revisión.' }
        } finally { $accountPage.UseWaitCursor = $false }
    })
    Show-WorkspacePage $accountPage 'Usuarios'
}

function Select-AgoraUserProfile($Owner, [string[]]$Labels, [string]$Title='Asignar perfil') {
    $choice = New-Object Windows.Forms.Form
    $choice.Text = $Title
    $choice.Font = $Owner.Font
    $choice.StartPosition = 'CenterParent'
    $choice.ClientSize = [Drawing.Size]::new(380,122)
    $select = New-Object Windows.Forms.ComboBox
    $select.DropDownStyle = 'DropDownList'
    $select.SetBounds(18,16,344,28)
    $select.Items.AddRange($Labels)
    $accept = New-CatalogAction 'Aceptar' 244 65 118 -Primary
    $accept.Enabled = $false
    $select.Add_SelectedIndexChanged({ $accept.Enabled = $select.SelectedIndex -ge 0 })
    $accept.DialogResult = 'OK'
    $choice.Controls.AddRange(@($select,$accept))
    try { if ($choice.ShowDialog($Owner) -eq 'OK') { [string]$select.SelectedItem } }
    finally { $choice.Dispose() }
}

function Select-AgoraUserAccess($Owner, $Person, $Groups) {
    $access = New-Object Windows.Forms.Form
    $access.Text = "Accesos TPV · $($Person.Name)"
    $access.Font = $Owner.Font
    $access.StartPosition = 'CenterParent'
    $access.ClientSize = [Drawing.Size]::new(480,377)
    $allGroups = New-Object Windows.Forms.CheckBox
    $allGroups.Text = 'Permitir acceso a todos los grupos de TPV'
    $allGroups.SetBounds(20,17,440,26)
    $allGroups.Checked = [bool]$Person.AllGroups
    $groupList = New-Object Windows.Forms.CheckedListBox
    $groupList.CheckOnClick = $true
    $groupList.SetBounds(20,54,440,215)
    foreach ($group in $Groups) {
        [void]$groupList.Items.Add("$($group.Name) · Id $($group.Id)", ($group.Id -in $Person.Groups.Id))
    }
    $groupList.Enabled = !$allGroups.Checked
    $allGroups.Add_CheckedChanged({ $groupList.Enabled = !$allGroups.Checked })
    $label = New-Object Windows.Forms.Label
    $label.Text = 'Si desmarcas todos los grupos, la cuenta quedará sin acceso a TPV.'
    $label.SetBounds(20,275,440,38)
    $accept = New-CatalogAction 'Guardar acceso' 313 323 147 -Primary
    $accept.DialogResult = 'OK'
    $access.Controls.AddRange(@($allGroups,$groupList,$label,$accept))
    try {
        if ($access.ShowDialog($Owner) -eq 'OK') {
            $ids = @(if (!$allGroups.Checked) { foreach ($i in $groupList.CheckedIndices) { [int]$Groups[$i].Id } })
            @{ All=$allGroups.Checked; Ids=$ids }
        }
    } finally { $access.Dispose() }
}

function Update-AgoraUser($ConnectionString, $Person, [string]$Action, $ProfileId, $Access) {
    $payload = New-Object Xml.XmlDocument
    $root = $payload.AppendChild($payload.CreateElement('change'))
    $root.SetAttribute('id', [string]$Person.Id)
    $root.SetAttribute('action', $Action)
    $root.SetAttribute('previousProfile', [string]$Person.ProfileId)
    $root.SetAttribute('profile', [string]$ProfileId)
    $root.SetAttribute('previousAll', [string][int][bool]$Person.AllGroups)
    $root.SetAttribute('all', [string][int][bool]$Access.All)
    foreach ($id in @($Person.Groups | Where-Object { $_ } | ForEach-Object Id)) {
        $node = $root.AppendChild($payload.CreateElement('previous'))
        $node.SetAttribute('id', [string]$id)
    }
    foreach ($id in $Access.Ids) {
        $node = $root.AppendChild($payload.CreateElement('group'))
        $node.SetAttribute('id', [string]$id)
    }
    if ((Invoke-AgoraXmlSql $ConnectionString 'GestionarUsuarioAgora.sql' $payload.OuterXml) -ne 1) {
        throw 'Ágora no confirmó el cambio.'
    }
}


function Show-AgoraUserReconciliation($Owner,$ConnectionString,$Destination,$Source,$ProfileChoices) {
    $actual = @(Read-AgoraJson $ConnectionString 'SELECT u.Id,u.Name,u.ProfileId,p.Name AS ProfileName FROM dbo.[User] u LEFT JOIN dbo.UserProfile p ON p.Id=u.ProfileId AND p.DeletionDate IS NULL WHERE u.DeletionDate IS NULL ORDER BY u.Name,u.Id FOR JSON PATH;')
    $client = @{}
    foreach ($item in $Source) {
        $name = ([string]$item.Name).Trim()
        if ($name -and !$client.ContainsKey($name)) { $client[$name] = $item }
    }
    if (!$client.Count) { throw 'Carga la lista completa de usuarios del cliente para compararla.' }
    $dialog = New-CatalogDialog $Owner 'Comparar usuarios del cliente' "$Destination · revisa altas, perfiles y cuentas ausentes"
    Set-WorkspaceHeader $dialog.Controls[0]
    $table = New-CatalogGrid
    $table.SetBounds(24,107,974,435)
    $table.ReadOnly = $true
    foreach ($column in 'Usuario','Estado','Perfil en Ágora','Perfil solicitado') { [void]$table.Columns.Add($column,$column) }
    $profileAction = New-CatalogAction 'Aplicar perfil solicitado' 24 573 195
    $disableAction = New-CatalogAction 'Desactivar cuenta…' 230 573 175
    $feedback = [Windows.Forms.Label]::new()
    $feedback.SetBounds(419,579,575,44)
    $feedback.Text = 'Las altas se importan desde la pantalla de Usuarios.'
    $dialog.Controls.AddRange(@($table,$profileAction,$disableAction,$feedback))
    $active = @{}
    foreach ($person in $actual) {
        if (!$active.ContainsKey($person.Name)) { $active[$person.Name] = @() }
        $active[$person.Name] += $person
    }
    foreach ($name in @($client.Keys | Sort-Object)) {
        $desired = [string]$client[$name].Profile
        $person = $active[$name]
        $status = if (!$person) {'Nuevo'} elseif ($person.Count -gt 1) {'Cuenta ambigua'}
            elseif (!$desired) {'Perfil sin indicar'} elseif ($desired -eq $person[0].ProfileName) {'Sin cambios'} else {'Cambio de perfil'}
        $profiles = @($ProfileChoices.Values | Where-Object Name -eq $desired)
        $row = $table.Rows[$table.Rows.Add(@($name,$status,[string]($person.ProfileName -join ', '),$desired))]
        if ($status -eq 'Cambio de perfil' -and $profiles.Count -eq 1) { $row.Tag=@{Person=$person[0];Profile=$profiles[0];Action='profile'} }
    }
    foreach ($person in $actual) {
        if ($client.ContainsKey($person.Name)) { continue }
        $row = $table.Rows[$table.Rows.Add(@($person.Name,'No figura en la lista',[string]$person.ProfileName,''))]
        if ($person.Name -ine 'globaltec') { $row.Tag=@{Person=$person;Action='disable'} }
    }
    $refresh = {
        $tag=$table.CurrentRow.Tag
        $profileAction.Enabled=$tag.Action -eq 'profile'
        $disableAction.Enabled=$tag.Action -eq 'disable'
    }
    $table.Add_CurrentCellChanged({ & $refresh })
    $apply = {
        param($sender,$eventArgs)
        $row=$table.CurrentRow
        $tag=$row.Tag
        if (!$tag -or !$sender.Enabled) { return }
        $operation = if ($tag.Action -eq 'disable') { 'Desactivar' } else { 'Cambiar perfil de' }
        $scope = if ($tag.Profile) { " al perfil «$($tag.Profile.Name)»" } else { '' }
        if ([Windows.Forms.MessageBox]::Show($dialog,"¿$operation «$($tag.Person.Name)»$scope en $Destination?",
                'Confirmar cambio de usuario','YesNo','Warning','Button2') -ne 'Yes') { return }
        try {
            $audit=Start-AgoraHistory $Destination "Usuarios · $operation" $tag.Person.Name @{Id=$tag.Person.Id;Anterior=$tag.Person.ProfileName;Perfil=$tag.Profile.Name}
            $targetProfile=if($tag.Profile){$tag.Profile.Id}else{$tag.Person.ProfileId}
            Update-AgoraUser $ConnectionString $tag.Person $tag.Action $targetProfile @{All=$false;Ids=@()}
            Complete-AgoraHistory $audit 'Cambio guardado.'
            $row.Cells[1].Value=if($tag.Action -eq 'profile'){'Perfil actualizado'}else{'Desactivado'}
            $row.Tag=$null
            & $refresh
            $feedback.Text="Cambio aplicado a $($tag.Person.Name)."
        } catch { $feedback.Text=$_.Exception.GetBaseException().Message }
    }
    $profileAction.Add_Click($apply)
    $disableAction.Add_Click($apply)
    & $refresh
    try { [void]$dialog.ShowDialog($Owner) } finally { $dialog.Dispose() }
}

function Show-AgoraUserManagement($Owner, $ConnectionString, $Destination, $ProfileChoices, [string]$FocusName='') {
    $manage = New-CatalogDialog $Owner 'Usuarios existentes' 'Perfiles y acceso a los grupos de puntos de venta'
    $list = New-CatalogGrid
    $list.SetBounds(24,156,974,410)
    $list.ReadOnly = $true
    foreach ($column in 'Nombre','Perfil','Acceso TPV') { [void]$list.Columns.Add($column,$column) }
    $changeProfile = New-CatalogAction 'Cambiar perfil' 24 106 146
    $changeAccess = New-CatalogAction 'Accesos TPV' 180 106 145
    $disable = New-CatalogAction 'Desactivar' 335 106 124
    $reload = New-CatalogAction 'Actualizar' 469 106 116
    $manageStatus = New-Object Windows.Forms.Label
    $manageStatus.SetBounds(24,583,974,36)
    Set-CatalogStatusStyle $manageStatus
    $manageStatus.Anchor = 'Bottom, Left, Right'
    $manage.Controls.AddRange(@($list,$changeProfile,$changeAccess,$disable,$reload,$manageStatus))
    $refreshAccounts = {
        $sql = 'SELECT u.Id,u.Name,u.ProfileId,p.Name AS ProfileName,u.ValidForAllPosGroups AS AllGroups, JSON_QUERY((SELECT pg.Id,pg.Name,CAST(CASE WHEN pg.DeletionDate IS NULL THEN 1 ELSE 0 END AS bit) AS Active FROM dbo.UserPosGroups ug JOIN dbo.PosGroup pg ON pg.Id=ug.PosGroupId WHERE ug.UserId=u.Id ORDER BY pg.Name FOR JSON PATH)) AS Groups FROM dbo.[User] u LEFT JOIN dbo.UserProfile p ON p.Id=u.ProfileId WHERE u.DeletionDate IS NULL ORDER BY u.Name,u.Id FOR JSON PATH;'
        $records = @(Read-AgoraJson $ConnectionString $sql)
        $list.Rows.Clear()
        foreach ($person in $records) {
            $accessLabel = if ($person.AllGroups) { 'Todos los grupos' } else {
                $names = @($person.Groups | Where-Object Active | ForEach-Object Name)
                if ($names.Count) { $names -join ', ' } else { 'Sin grupos' }
            }
            $idx = $list.Rows.Add(@($person.Name,[string]$person.ProfileName,$accessLabel))
            $list.Rows[$idx].Tag = $person
        }
        if ($FocusName) {
            $focusRow = $list.Rows | Where-Object { $_.Tag.Name -eq $FocusName } | Select-Object -First 1
            if ($focusRow) { $list.CurrentCell = $focusRow.Cells[0] }
        }
        $manageStatus.Text = "$($records.Count) cuentas activas."
    }
    $applyChange = {
        param($Person, $Action, $ProfileId, $Access, $Operation, $Before, $After)
        try {
            $audit = Start-AgoraHistory $Destination $Operation $Person.Name @{ Id=$Person.Id; Antes=$Before; Después=$After }
            Update-AgoraUser $ConnectionString $Person $Action $ProfileId $Access
            Complete-AgoraHistory $audit 'Cambio guardado.'
            & $refreshAccounts
            $manageStatus.Text = "Cambio guardado para $($Person.Name)."
        } catch { $manageStatus.Text = $_.Exception.GetBaseException().Message }
    }
    $reload.Add_Click({ try { & $refreshAccounts } catch { $manageStatus.Text = 'No se pudieron actualizar las cuentas.' } })
    $changeProfile.Add_Click({
        $person = $list.CurrentRow.Tag
        if (!$person) { return }
        $label = Select-AgoraUserProfile $manage @($ProfileChoices.Keys | Sort-Object)
        if (!$label -or $ProfileChoices[$label].Id -eq $person.ProfileId) { return }
        & $applyChange $person 'profile' $ProfileChoices[$label].Id @{ All=$false; Ids=@() } 'Usuarios · Perfil' $person.ProfileName $label
    })
    $changeAccess.Add_Click({
        $person = $list.CurrentRow.Tag
        if (!$person) { return }
        try {
            $groups = @(Read-AgoraJson $ConnectionString 'SELECT Id, Name FROM dbo.PosGroup WHERE DeletionDate IS NULL ORDER BY Name FOR JSON PATH;')
            $selection = Select-AgoraUserAccess $manage $person $groups
            if (!$selection) { return }
            $before = @{ Todos=[bool]$person.AllGroups; Grupos=@($person.Groups | Where-Object { $_ } | Select-Object Id, Name) }
            $after = @{ Todos=$selection.All; Grupos=@($groups | Where-Object { $_.Id -in $selection.Ids } | Select-Object Id, Name) }
            & $applyChange $person 'access' $person.ProfileId $selection 'Usuarios · Accesos TPV' $before $after
        } catch { $manageStatus.Text = 'No se pudieron consultar los grupos de TPV.' }
    })
    $disable.Add_Click({
        $person = $list.CurrentRow.Tag
        if (!$person) { return }
        if ([Windows.Forms.MessageBox]::Show($manage,"¿Desactivar a «$($person.Name)» en $Destination?",
            'Desactivar usuario','YesNo','Warning','Button2') -ne 'Yes') { return }
        & $applyChange $person 'disable' $person.ProfileId @{ All=$false; Ids=@() } 'Usuarios · Desactivación' @{ Estado='Activo'; Perfil=$person.ProfileName } @{ Estado='Desactivado' }
    })
    try { & $refreshAccounts; [void]$manage.ShowDialog($Owner) } finally { $manage.Dispose() }
}
