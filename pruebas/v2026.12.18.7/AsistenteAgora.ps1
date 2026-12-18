function Get-AgoraLocalProfilePath([string]$Server,[string]$Database,[string]$Client) {
    $draftPath = Get-ClientWorkspacePath $Server $Database $Client
    Join-Path ([IO.Path]::GetDirectoryName($draftPath)) 'instalacion.json'
}

function New-AgoraLocalProfile([string]$Client) {
    @{
        Version=1; Name=$Client; Kind='Otro'; SpiritFormats=@(); AutoColors=$false; AutoPhotos=$false
        MixerPolicy='Automático'; CategoryRules=@(); Updated=''
    }
}

function Read-AgoraLocalProfile([string]$Path,[string]$Client) {
    $profile=New-AgoraLocalProfile $Client
    if ([IO.File]::Exists($Path)) {
        $saved=[IO.File]::ReadAllText($Path) | ConvertFrom-Json -ErrorAction Stop
        if ($saved.Version -ne 1) { throw 'El perfil del local no es compatible.' }
        foreach ($key in @($profile.Keys)) {
            if ($saved.PSObject.Properties[$key]) { $profile[$key]=$saved.$key }
        }
    }
    $profile.SpiritFormats=@($profile.SpiritFormats | Where-Object {$_ -in 'Chupito','Copa','Botella'} | Select-Object -Unique)
    $profile.CategoryRules=@($profile.CategoryRules | Where-Object {$_})
    $profile
}

function Save-AgoraLocalProfile([string]$Path,$Profile) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
    $Profile.Updated=(Get-Date).ToString('o')
    Save-CatalogDraft $Path $Profile
}

function Get-AgoraLocalAnalysis($Products) {
    $rows=@($Products | Where-Object {$_ -and $_.Name})
    $drinks=@($rows | Where-Object { $_.Parent -eq 'BEBIDAS' -or
        (Test-BeverageCategory @($_.Category,$_.Family,$_.Parent)) -or $_.Parent -eq 'COMBINADOS' })
    $food=@($rows | Where-Object { $_ -notin $drinks })
    $spirits=@($rows | Where-Object { $_.Parent -eq 'COMBINADOS' -or $_.Category -eq 'COMBINADOS' })
    $formats=@($spirits | ForEach-Object {$_.Prices} | ForEach-Object Format | Where-Object {$_ -in 'Copa','Chupito','Botella'} | Sort-Object -Unique)
    $kind=if (!$rows.Count) {'Otro'} elseif ($spirits.Count -gt ($rows.Count/2)) {'Pub / discoteca'}
        elseif ($food.Count -gt $drinks.Count) {'Restaurante'}
        elseif (@($rows | Where-Object {$_.Category -match 'DESAYUNO|CAFÉ|CAFE'}).Count -gt ($rows.Count/3)) {'Cafetería'}
        else {'Bar'}
    [pscustomobject]@{Kind=$kind;Products=$rows.Count;Drinks=$drinks.Count;Food=$food.Count;Spirits=$spirits.Count;SpiritFormats=$formats}
}

function Get-AgoraLocalCategoryColor([string]$Category,[string]$Parent) {
    $name=("$Parent $Category").ToUpperInvariant()
    $hex=switch -Regex ($name) {
        'COMBINADOS|LICOR|WHISKY|GINEBRA|RONES|VODKA|TEQUILA|MEZCAL' { '#CDBAE3'; break }
        'CAF[ÉE]|DESAYUNO|INFUSI' { '#E8C9A6'; break }
        'CERVEZA' { '#F2D591'; break }
        'VINO' { '#E1B7C7'; break }
        'BEBIDA|REFRESCO|AGUA|ZUMO|BATIDO' { '#BBDDE7'; break }
        'POSTRE|TARTA' { '#F2CBDD'; break }
        'MENU|MENÚ' { '#C9E1BC'; break }
        default { '#E7E1CF' }
    }
    [Drawing.ColorTranslator]::FromHtml($hex)
}

function Get-AgoraLocalRule($Profile,$Group) {
    $Profile.CategoryRules | Where-Object { $_.Category -eq $Group.Category -and [string]$_.Parent -eq [string]$Group.Parent } | Select-Object -First 1
}

function Apply-AgoraLocalDraftRules($Profile,$Grid,$Colors) {
    foreach ($row in $Grid.Rows) {
        $group=Get-CatalogGroup $row
        $rule=Get-AgoraLocalRule $Profile $group
        $source=[string]$row.Cells[4].Value
        if (!$Colors.ContainsKey($group.Key)) {
            if ($rule.Color -match '^#[0-9a-f]{6}$') { $Colors[$group.Key]=[Drawing.ColorTranslator]::FromHtml($rule.Color) }
            elseif ($Profile.AutoColors -and $source -ne 'Ágora') { $Colors[$group.Key]=Get-AgoraLocalCategoryColor $group.Category $group.Parent }
        }
        if ($source -eq 'Ágora' -or !$rule -or !$row.Tag -or $row.Tag.DraftId -or $row.Tag.LocalRuleApplied) { continue }
        if ($rule.Preparation -and $row.Cells.Count -gt 6) { $row.Cells[5].Value=[string]$rule.Preparation }
        if ($rule.Order -and $row.Cells.Count -gt 6) { $row.Cells[6].Value=[string]$rule.Order }
        $row.Tag | Add-Member -NotePropertyName LocalRuleApplied -NotePropertyValue $true -Force
    }
}

function Show-AgoraInstallationAssistant($Owner,$Profile,$Draft,$Diagnosis) {
    $analysis=Get-AgoraLocalAnalysis $Draft.Products
    $dialog=New-CatalogDialog $Owner 'Asistente de instalación' "$($Profile.Name) · configuración adaptada al establecimiento"
    $dialog.ClientSize=[Drawing.Size]::new(1022,645)
    $venue=New-ServiceField $dialog 'Tipo de establecimiento' 107 @('Bar','Restaurante','Cafetería','Pub / discoteca','Hotel','Otro')
    $venue.SelectedItem=if ($Profile.Updated) {$Profile.Kind} else {$analysis.Kind}
    $formatLabel=[Windows.Forms.Label]::new()
    $formatLabel.Text='Formatos habituales de combinados'
    $formatLabel.SetBounds(24,153,290,25)
    $formatBoxes=@{}
    $x=330
    foreach ($label in 'Chupito','Copa','Botella') {
        $box=[Windows.Forms.CheckBox]::new()
        $box.Text=$label
        $box.SetBounds($x,151,110,28)
        $box.Checked=$label -in $(if ($Profile.Updated) {$Profile.SpiritFormats} else {$analysis.SpiritFormats})
        $formatBoxes[$label]=$box
        $dialog.Controls.Add($box)
        $x+=115
    }
    $colors=[Windows.Forms.CheckBox]::new()
    $colors.Text='Colorear automáticamente las nuevas categorías'
    $colors.SetBounds(24,192,435,28)
    $colors.Checked=if($Profile.Updated){$Profile.AutoColors}else{$true}
    $photos=[Windows.Forms.CheckBox]::new()
    $photos.Text='Buscar fotos al importar'
    $photos.SetBounds(490,192,410,28)
    $photos.Checked=$Profile.AutoPhotos
    $mixer=New-ServiceField $dialog 'Refrescos para combinados' 229 @('Preguntar','Automático','Desactivado')
    $mixer.SelectedItem=[string]$Profile.MixerPolicy
    $info=[Windows.Forms.Label]::new()
    $info.SetBounds(24,274,974,46)
    Set-CatalogStatusStyle $info
    $info.Text="$($analysis.Products) productos · $($analysis.Drinks) bebidas · $($analysis.Spirits) combinados | $Diagnosis"
    $dialog.Controls.AddRange(@($formatLabel,$colors,$photos,$info))
    $steps=@(
        @('Cargar carta o albarán','Load'),@('Completar combinados habituales','Spirits'),@('Reglas por categoría','Bulk'),
        @('Revisar precios y tarifas','Prices'),@('Fotos y añadidos','Options'),@('Centros y planos','Centers'),
        @('Comanderas y usuarios','Terminals'),@('Preparar rutas de impresión','Routes'),@('Plantillas y configuración','Templates'),
        @('Simular pedido y revisar','Simulate'),@('Publicar y verificar','Publish'),@('Diagnosticar instalación','Diagnostics')
    )
    $result=@{Action='';Profile=$Profile}
    $capture={
        $Profile.Kind=[string]$venue.SelectedItem
        $Profile.SpiritFormats=@(foreach($name in 'Chupito','Copa','Botella'){if($formatBoxes[$name].Checked){$name}})
        $Profile.AutoColors=$colors.Checked
        $Profile.AutoPhotos=$photos.Checked
        $Profile.MixerPolicy=[string]$mixer.SelectedItem
    }
    for($i=0;$i -lt $steps.Count;$i++){
        $item=$steps[$i]
        $button=New-CatalogAction $item[0] (24+($i%3)*328) (330+[int][Math]::Floor($i/3)*48) 314
        $button.Tag=$item[1]
        $button.Add_Click({param($sender,$eventArgs) & $capture; $result.Action=$sender.Tag; $dialog.DialogResult='OK'})
        $dialog.Controls.Add($button)
    }
    $save=New-CatalogAction 'Guardar y preparar carta' 720 583 278 -Primary
    $save.Add_Click({ & $capture; $result.Action='Prepare'; $dialog.DialogResult='OK' })
    $close=New-CatalogAction 'Cerrar' 24 583 120
    $close.DialogResult='Cancel'
    $dialog.Controls.AddRange(@($save,$close))
    $dialog.CancelButton=$close
    try { if ($dialog.ShowDialog($Owner) -eq 'OK') { $result } } finally { $dialog.Dispose() }
}

function Edit-AgoraLocalCategoryRule($Owner,$Profile,$Group,$PreparationTypes,$Orders) {
    $old=Get-AgoraLocalRule $Profile $Group
    $dialog=New-CatalogDialog $Owner 'Regla de categoría' $Group.Label
    $dialog.ClientSize=[Drawing.Size]::new(1022,410)
    $preps=@('Según producto')+@($PreparationTypes | Where-Object {$_} | Sort-Object -Unique)
    $prep=New-ServiceField $dialog 'Tipo de preparación' 105 $preps
    $order=New-ServiceField $dialog 'Orden de preparación' 143 (@('Según producto')+@($Orders))
    $prep.SelectedIndex=[Math]::Max(0,$prep.Items.IndexOf([string]$old.Preparation))
    $order.SelectedIndex=[Math]::Max(0,$order.Items.IndexOf([string]$old.Order))
    $formats=New-ServiceField $dialog 'Formatos (separados por coma)' 181 $null
    $formats.Text=@($old.Formats | Where-Object {$_}) -join ', '
    $color=New-CatalogAction 'Elegir color de categoría' 24 230 265
    $state=@{Color=[string]$old.Color}
    $color.Add_Click({
        $palette=[Windows.Forms.ColorDialog]::new()
        try {
            if($state.Color -match '^#[0-9a-f]{6}$'){$palette.Color=[Drawing.ColorTranslator]::FromHtml($state.Color)}
            if($palette.ShowDialog($dialog) -eq 'OK'){$state.Color='#{0:X2}{1:X2}{2:X2}' -f $palette.Color.R,$palette.Color.G,$palette.Color.B;$color.BackColor=$palette.Color}
        } finally {$palette.Dispose()}
    })
    $save=New-CatalogAction 'Guardar regla' 790 350 208 -Primary
    $save.DialogResult='OK'
    $dialog.Controls.AddRange(@($color,$save))
    try {
        if($dialog.ShowDialog($Owner) -eq 'OK'){
            $chosenFormats=@($formats.Text.Split(',') | ForEach-Object {$_.Trim()} | Where-Object {$_} | Select-Object -Unique)
            if(@($chosenFormats | Where-Object {$_.Length -gt 100 -or $_ -eq 'Por definir'}).Count -or
                ($chosenFormats.Count -gt 1 -and 'Plato único' -in $chosenFormats)){throw 'Revisa los nombres de los formatos de venta.'}
            [pscustomobject]@{Category=$Group.Category;Parent=$Group.Parent;Color=$state.Color;Formats=$chosenFormats
                Preparation=if($prep.SelectedIndex -gt 0){[string]$prep.SelectedItem}else{''}
                Order=if($order.SelectedIndex -gt 0){[string]$order.SelectedItem}else{''}}
        }
    } finally {$dialog.Dispose()}
}

function Apply-AgoraCategoryFormats($Grid,$Prices,$FormatColumn,$Group,$Formats) {
    if(!$Formats.Count){return 0}
    $changed=0
    foreach($row in $Grid.Rows){
        if((Get-CatalogGroup $row).Key -ne $Group.Key){continue}
        $variants=@($Prices.Rows | Where-Object Tag -eq $row)
        if(@($variants | Where-Object {($_.Cells[2].Value -or $_.Cells[2].Tag.Count) -and $_.Cells[1].Value -notin $Formats}).Count){continue}
        $existingFormats=@($variants | ForEach-Object {$_.Cells[1].Value})
        foreach($variant in @($variants | Where-Object {$_.Cells[1].Value -notin $Formats})){ $Prices.Rows.Remove($variant) }
        foreach($format in $Formats){
            if($format -in $existingFormats){continue}
            if(!$FormatColumn.Items.Contains([string]$format)){[void]$FormatColumn.Items.Add([string]$format)}
            $Prices.Rows[$Prices.Rows.Add(@([string]$row.Cells[0].Value,[string]$format,''))].Tag=$row
        }
        $changed++
    }
    $changed
}

function Get-AgoraInstallationRouteProposals($Terminals,$Types,$Routes,[string]$Bar,[string]$Kitchen) {
    foreach($terminal in $Terminals){
        foreach($type in $Types){
            # Existing routes, including disabled or restricted routes, are reviewed manually.
            if (@($Routes | Where-Object {$_.PosId -eq $terminal.Id -and $_.TypeId -eq $type.Id}).Count) {continue}
            $queue=if($type.Name -match 'BEBIDA|BARRA|CAF[EÉ]|INFUSI'){$Bar}else{$Kitchen}
            if(!$queue){continue}
            [pscustomobject]@{Name="$($terminal.Name) · $($type.Name) → $queue";PosId=$terminal.Id;TypeId=$type.Id;Preparation=$type.Name;Printer=$queue}
        }
    }
}

function Get-AgoraVenueCenterSuggestions([string]$Kind,$Existing) {
    $names=switch($Kind){
        'Bar' {'Barra';'Sala';'Terraza'}
        'Restaurante' {'Sala';'Terraza';'Barra'}
        'Cafetería' {'Barra';'Sala';'Terraza'}
        'Pub / discoteca' {'Barra';'Sala';'Reservados'}
        'Hotel' {'Restaurante';'Bar';'Terraza'}
        default { 'Sala' }
    }
    $keys=@($Existing | ForEach-Object {Get-CatalogNameKey $_.Name})
    foreach($name in $names){
        if((Get-CatalogNameKey $name) -notin $keys){[pscustomobject]@{Name=$name}}
    }
}

function New-AgoraVenueCenterDraft([string]$Name,[int]$TableCount,$Offers) {
    if($TableCount -lt 0 -or $TableCount -gt 150){throw 'El número de mesas debe estar entre 0 y 150.'}
    [pscustomobject]@{Name=$Name;Offers=@($Offers);AvailableCategories=@($Offers);Tariff='';
        Tables=@(for($i=0;$i -lt $TableCount;$i++){
            [pscustomobject]@{Name="$($Name.Substring(0,1).ToUpperInvariant())$($i+1)";Seats=$null;X=12+($i%5)*125;Y=12+[Math]::Floor($i/5)*65}
        })}
}

function New-AgoraInstallationRouteRequest($Proposal,$ExistingRoutes) {
    $name="AUTO $($Proposal.Preparation)"
    $suffix=1
    while ($name -in @($ExistingRoutes | Where-Object PosId -eq $Proposal.PosId | ForEach-Object Route)) {
        $suffix++
        $name="AUTO $($Proposal.Preparation) $suffix"
    }
    $route=@{Name=$name;Printer=$Proposal.Printer;Primary=@([int]$Proposal.TypeId);Additional=@();AllCenters=$true;Centers=@()
        TemplateId=0;Options=@('orders','cancellations','reason')}
    New-AgoraPosRequest '' 0 '' @($route) @([int]$Proposal.PosId) -KitchenAction add
}

function Invoke-AgoraInstallationRoutes($Owner,$ConnectionString,$Destination) {
    $printers=@([Drawing.Printing.PrinterSettings]::InstalledPrinters | Where-Object {$_ -notmatch 'PDF|XPS|Fax|OneNote'})
    if(!$printers.Count){throw 'No se detectaron colas de impresión físicas en este equipo.'}
    $choices=@('Omitir')+$printers
    $bar=Select-AgoraUserProfile $Owner $choices 'Cola para bebidas y cafés'
    if(!$bar){return}
    $kitchen=Select-AgoraUserProfile $Owner $choices 'Cola para cocina y otros tipos'
    if(!$kitchen){return}
    $terminals=@(Read-AgoraJson $ConnectionString "SELECT Id,Name FROM dbo.Pos WHERE DeletionDate IS NULL AND Type IN (N'0',N'1',N'2') FOR JSON PATH")
    $types=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PreparationType WHERE DeletionDate IS NULL FOR JSON PATH')
    $routes=@(Read-AgoraKitchenRoutes $ConnectionString)
    $proposals=@(Get-AgoraInstallationRouteProposals $terminals $types $routes $(if($bar -ne 'Omitir'){$bar}) $(if($kitchen -ne 'Omitir'){$kitchen}))
    if(!$proposals.Count){return 'No hay rutas sin configurar para las impresoras seleccionadas.'}
    $selected=@(Select-AgoraOpsRows $Owner 'Rutas nuevas que quieres configurar' $proposals -MarkAll)
    if(!$selected.Count){return}
    if([Windows.Forms.MessageBox]::Show($Owner,"¿Crear $($selected.Count) rutas en $Destination?",'Rutas de impresión','YesNo','Question','Button2') -ne 'Yes'){return}
    $count=0
    foreach($proposal in $selected){
        $routes=@(Read-AgoraKitchenRoutes $ConnectionString)
        if(@($routes | Where-Object {$_.PosId -eq $proposal.PosId -and $_.TypeId -eq $proposal.TypeId}).Count){continue}
        $request=New-AgoraInstallationRouteRequest $proposal $routes
        $audit=Start-AgoraHistory $Destination 'Crear ruta de impresión' $proposal.Name $request.OuterXml
        [void](Write-AgoraPos $ConnectionString $request)
        $saved=@(Read-AgoraKitchenRoutes $ConnectionString | Where-Object {$_.PosId -eq $proposal.PosId -and $_.TypeId -eq $proposal.TypeId -and $_.Printer -eq $proposal.Printer -and $_.PrintOrders})
        if(!$saved.Count){throw "No se verificó la ruta de $($proposal.Name). $count rutas anteriores guardadas."}
        Complete-AgoraHistory $audit @{Verified=$true}
        $count++
    }
    "$count rutas nuevas verificadas. Prueba la impresora física desde una comandera."
}

function Get-AgoraInstallationBackupSnapshot($ConnectionString,[string]$Destination) {
    $catalog=@(Read-AgoraCatalog $ConnectionString)
    $operations=Get-AgoraTemplateSnapshot $ConnectionString
    @{
        Kind='InstalacionAgora';Version=1;Destination=$Destination;Created=(Get-Date).ToString('o')
        Catalog=(New-AgoraBatchTemplate (Convert-AgoraCatalogToDraft $catalog) $catalog $operations.Groups)
        Operations=$operations;Centers=@(Read-AgoraCenters $ConnectionString);Routes=@(Read-AgoraKitchenRoutes $ConnectionString)
    }
}

function Save-AgoraInstallationBackup($Owner,$ConnectionString,$Destination) {
    $picker=[Windows.Forms.SaveFileDialog]::new()
    try {
        $picker.Filter='Configuración de Ágora|*.instalacion-agora.json'
        $picker.FileName="Instalacion-$(Get-Date -Format yyyyMMdd-HHmm).instalacion-agora.json"
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        $snapshot=Get-AgoraInstallationBackupSnapshot $ConnectionString $Destination
        Save-CatalogDraft $picker.FileName $snapshot
        $check=[IO.File]::ReadAllText($picker.FileName) | ConvertFrom-Json
        if($check.Kind -ne 'InstalacionAgora' -or $check.Catalog.Products.Count -ne $snapshot.Catalog.Products.Count){throw 'No se pudo verificar la copia de configuración.'}
        "Copia de configuración guardada · $($check.Catalog.Products.Count) productos."
    } finally {$picker.Dispose()}
}

function Restore-AgoraInstallationBackup($Owner,$ConnectionString,$Destination) {
    $picker=[Windows.Forms.OpenFileDialog]::new()
    try {
        $picker.Filter='Configuración de Ágora|*.instalacion-agora.json'
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        $snapshot=[IO.File]::ReadAllText($picker.FileName) | ConvertFrom-Json -ErrorAction Stop
        if($snapshot.Kind -ne 'InstalacionAgora' -or $snapshot.Version -ne 1 -or $snapshot.Destination -ne $Destination){
            throw 'Selecciona una copia creada para esta misma instalación de Ágora.'
        }
        $choice=Select-AgoraUserProfile $Owner @('Productos, precios y añadidos','Tipos y notas de preparación') 'Qué parte de la copia recuperar'
        if($choice -eq 'Productos, precios y añadidos'){
            Show-AgoraBatchReview $Owner $ConnectionString $snapshot.Catalog $Destination -SkipAutomaticPersonalization
        } elseif($choice -eq 'Tipos y notas de preparación'){
            if([Windows.Forms.MessageBox]::Show($Owner,'¿Recuperar los tipos y notas que falten?','Restaurar configuración','YesNo','Question','Button2') -ne 'Yes'){return}
            $request=New-AgoraOpsTemplateRequest $snapshot.Operations @('Types','Notes')
            [void](Invoke-AgoraXmlSql $ConnectionString 'PlantillasAgora.sql' $request.OuterXml)
        }
    } finally {$picker.Dispose()}
}

function New-AgoraFullDatabaseBackup($ConnectionString) {
    $connection=[Data.Odbc.OdbcConnection]::new($ConnectionString)
    try {
        $connection.Open()
        $cmd=$connection.CreateCommand()
        try {
            $cmd.CommandTimeout=300
            $cmd.CommandText=@'
DECLARE @folder nvarchar(4000)=CONVERT(nvarchar(4000),SERVERPROPERTY('InstanceDefaultBackupPath')),
        @db sysname=DB_NAME(), @file nvarchar(4000);
IF NULLIF(@folder,N'') IS NULL THROW 51500,'SQL Server no comunica su carpeta de copias de seguridad.',1;
SET @file=@folder+CASE WHEN RIGHT(@folder,1) IN (N'\',N'/') THEN N'' ELSE N'\' END
    +N'GestorAgora-'+CONVERT(nvarchar(36),NEWID())+N'.bak';
BACKUP DATABASE @db TO DISK=@file WITH COPY_ONLY,CHECKSUM;
RESTORE VERIFYONLY FROM DISK=@file WITH CHECKSUM;
SELECT @file;
'@
            [string]$cmd.ExecuteScalar()
        } finally {$cmd.Dispose()}
    } finally {$connection.Dispose()}
}

function Save-AgoraFullBackup($Owner,$ConnectionString,$Destination) {
    if([Windows.Forms.MessageBox]::Show($Owner,"¿Crear una copia completa de $Destination en la carpeta de copias de SQL Server?",'Copia completa','YesNo','Question','Button2') -ne 'Yes'){return}
    $path=New-AgoraFullDatabaseBackup $ConnectionString
    if(!$path){throw 'SQL Server no confirmó la ubicación de la copia.'}
    "Copia SQL comprobada: $path"
}

function Restore-AgoraDatabaseCopy($ConnectionString,[string]$BackupPath,[string]$NewDatabase) {
    if ($NewDatabase -notmatch '^[A-Za-z0-9_]{1,100}$' -or !$BackupPath.Trim()) { throw 'Indica un nombre nuevo de base y el archivo de copia en SQL Server.' }
    $connection=[Data.Odbc.OdbcConnection]::new($ConnectionString)
    try {
        $connection.Open()
        $cmd=$connection.CreateCommand()
        try {
            $cmd.CommandTimeout=300
            $cmd.CommandText="SELECT CASE WHEN DB_ID(?) IS NULL THEN 0 ELSE 1 END"
            $cmd.Parameters.Add('database','NVarChar',100).Value=$NewDatabase
            if($cmd.ExecuteScalar() -ne 0){throw 'Ya existe esa base. Elige un nombre distinto.'}
            $cmd.Parameters.Clear()
            $cmd.CommandText="SELECT CONVERT(nvarchar(4000),SERVERPROPERTY('InstanceDefaultDataPath')),CONVERT(nvarchar(4000),SERVERPROPERTY('InstanceDefaultLogPath'))"
            $reader=$cmd.ExecuteReader()
            try{
                if(!$reader.Read() -or $reader.IsDBNull(0) -or $reader.IsDBNull(1)){throw 'SQL Server no comunica las carpetas de datos y registro.'}
                $dataFolder=$reader.GetString(0);$logFolder=$reader.GetString(1)
            }finally{$reader.Dispose()}
            $cmd.CommandText='RESTORE VERIFYONLY FROM DISK=? WITH CHECKSUM'
            $cmd.Parameters.Add('path','NVarChar',4000).Value=$BackupPath
            [void]$cmd.ExecuteNonQuery()
            $cmd.CommandText='RESTORE FILELISTONLY FROM DISK=?'
            $reader=$cmd.ExecuteReader()
            try{
                $files=@(while($reader.Read()){
                    [pscustomobject]@{Name=[string]$reader['LogicalName'];Type=[string]$reader['Type']}
                })
            }finally{$reader.Dispose()}
            if(!$files.Count -or @($files | Where-Object Type -notin 'D','L').Count){throw 'La copia contiene tipos de archivo no compatibles con la recuperación automática.'}
            $cmd.Parameters.Clear()
            $cmd.Parameters.Add('database','NVarChar',100).Value=$NewDatabase
            $cmd.Parameters.Add('path','NVarChar',4000).Value=$BackupPath
            for($i=0;$i -lt $files.Count;$i++){
                $file=$files[$i]
                $dir=if($file.Type -eq 'L'){$logFolder}else{$dataFolder}
                $ext=if($file.Type -eq 'L'){'.ldf'}elseif($i -eq 0){'.mdf'}else{'.ndf'}
                $physical=[IO.Path]::Combine($dir,"$NewDatabase-$([guid]::NewGuid().ToString('N'))$ext")
                $cmd.Parameters.Add("logical$i",'NVarChar',128).Value=$file.Name
                $cmd.Parameters.Add("physical$i",'NVarChar',4000).Value=$physical
            }
            # SQL Server accepts variables in RESTORE; no REPLACE or existing database is permitted.
            $variables=@('DECLARE @db sysname=?, @backup nvarchar(4000)=?;')
            for($i=0;$i -lt $files.Count;$i++){$variables+="DECLARE @logical$i nvarchar(128)=?, @physical$i nvarchar(4000)=?;"}
            $moveSql=@(for($i=0;$i -lt $files.Count;$i++){"MOVE @logical$i TO @physical$i"})
            $cmd.CommandText=($variables -join "`n")+"`nIF DB_ID(@db) IS NOT NULL THROW 51501,'Ya existe la base de recuperación.',1; RESTORE DATABASE @db FROM DISK=@backup WITH CHECKSUM, RECOVERY, "+($moveSql -join ', ')+ ';'
            [void]$cmd.ExecuteNonQuery()
            $cmd.Parameters.Clear()
            $cmd.Parameters.Add('database','NVarChar',100).Value=$NewDatabase
            $cmd.CommandText="SELECT COUNT(*) FROM sys.databases WHERE Name=? AND state=0"
            if($cmd.ExecuteScalar() -ne 1){throw 'SQL Server no confirmó que la copia restaurada esté en línea.'}
            $NewDatabase
        } finally {$cmd.Dispose()}
    } finally {$connection.Dispose()}
}

function Show-AgoraDatabaseCopyRestore($Owner,$ConnectionString) {
    $path=[Microsoft.VisualBasic.Interaction]::InputBox('Ruta del archivo .bak en el servidor SQL.','Restaurar copia completa').Trim()
    if(!$path){return}
    $name=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre de una base nueva para revisar la recuperación.','Restaurar copia completa',"Agora_recuperacion_$(Get-Date -Format yyyyMMdd)").Trim()
    if(!$name){return}
    if([Windows.Forms.MessageBox]::Show($Owner,"¿Restaurar esta copia en la nueva base $name? La instalación actual seguirá activa.",'Recuperación SQL','YesNo','Question','Button2') -ne 'Yes'){return}
    $restored=Restore-AgoraDatabaseCopy $ConnectionString $path $name
    "Base recuperada: $restored. Puedes seleccionarla en Conexión."
}

function Get-AgoraProposedMixerGroups($Products,$Mixers,$Tariffs,$Existing) {
    $options=@($Mixers | Group-Object Id | ForEach-Object {$_.Group[0]} | Sort-Object Product,Name)
    if(!$options.Count){return}
    foreach($product in $Products){
        if($product.Parent -ne 'COMBINADOS' -and $product.Category -ne 'COMBINADOS'){continue}
        foreach($format in @($product.Prices | Where-Object Format -in 'Copa','Botella')){
            $formatName="$($product.Name) · $($format.Format)"
            if(@($Existing | Where-Object {$_.Product -eq $product.Name -and $_.FormatName -eq $formatName -and $_.Name -eq 'Refrescos'}).Count){continue}
            $available=@($options | Where-Object Product -ne $product.Name)
            if(!$available.Count){continue}
            [pscustomobject]@{
                Name='Refrescos';Product=$product.Name;FormatName=$formatName;IsBase=$false
                MinAddins=1;MaxAddins=if($format.Format -eq 'Botella'){10}else{1};AdditionMode=0;UsePreparationType=0
                SetMixerPrices=$true
                Options=@(for($i=0;$i -lt $available.Count;$i++){
                    $option=$available[$i]
                    $amount=if((Get-CatalogNameKey "$($option.Product) $($option.Label)") -match 'monster|monter'){1}else{0}
                    @{Product=$option.Product;FormatName=$option.Name;IsBase=$option.IsBase;Position=$i
                        Prices=@(foreach($tariff in $Tariffs){@{Tariff=$tariff;Amount=$amount}})}
                })
            }
        }
    }
}

function Get-AgoraDraftOrderLine($Product,$Variant,[string]$Tariff,$Groups,$Selected,[int]$Quantity=1) {
    if(!$Variant -or $Quantity -lt 1){throw 'Selecciona un formato de venta y una cantidad válida.'}
    $formatted=if($Variant.Tariffs.Count -and $Tariff){
        ($Variant.Tariffs | Where-Object Name -eq $Tariff | Select-Object -First 1).Price
    }else{$Variant.Price}
    if(!([string]$formatted).Trim()){throw "Falta el precio de $($Product.Name) · $($Variant.Format) para esta tarifa."}
    $unit=[decimal]::Parse((Convert-ServicePrice ([string]$formatted)),[Globalization.CultureInfo]::InvariantCulture)
    foreach($group in $Groups){
        $chosen=@($Selected | Where-Object {$_.Group -eq $group})
        if($chosen.Count -lt [int]$group.MinAddins -or $chosen.Count -gt [int]$group.MaxAddins){
            throw "$($group.Name): selecciona entre $($group.MinAddins) y $($group.MaxAddins) opciones."
        }
        foreach($extra in $chosen){
            $amount=($extra.Option.Prices | Where-Object Tariff -eq $Tariff | Select-Object -First 1).Amount
            if($null -eq $amount -and !$Tariff){$amount=($extra.Option.Prices | Select-Object -First 1).Amount}
            if($null -eq $amount){throw "Falta el precio del añadido $($extra.Option.Product)."}
            $unit += [decimal]$amount
        }
    }
    [pscustomobject]@{Product=$Product.Name;Format=$Variant.Format;Quantity=$Quantity;Unit=$unit;Total=$unit*$Quantity
        Addons=@($Selected | ForEach-Object {$_.Option.Product}) -join ', '}
}

function Show-AgoraDraftOrderSimulation($Owner,$Draft,$Groups,$Tariffs) {
    if(!$Draft.Products.Count){throw 'Carga una carta para simular un pedido.'}
    $dialog=New-CatalogDialog $Owner 'Simular pedido de la carta' 'Comprueba formatos, añadidos y precios antes de publicar'
    $tariffBox=New-ServiceField $dialog 'Tarifa de venta' 104 (@('Precio general')+@($Tariffs | Where-Object {$_} | Sort-Object -Unique))
    $tariffBox.SelectedIndex=0
    $products=[Windows.Forms.ListBox]::new()
    $products.SetBounds(24,152,308,300)
    $products.DisplayMember='Name'
    foreach($product in @($Draft.Products | Sort-Object Name)){[void]$products.Items.Add([pscustomobject]$product)}
    $variants=[Windows.Forms.ComboBox]::new()
    $variants.SetBounds(346,152,310,30)
    $variants.DropDownStyle='DropDownList'
    $variants.DisplayMember='Format'
    $addons=[Windows.Forms.CheckedListBox]::new()
    $addons.SetBounds(346,194,310,258)
    $addons.CheckOnClick=$true
    $addons.DisplayMember='Display'
    $basket=New-CatalogGrid
    $basket.SetBounds(670,152,328,300)
    $basket.ReadOnly=$true
    $basket.Anchor='Top,Left,Right'
    foreach($column in 'Producto / formato','Importe (€)'){[void]$basket.Columns.Add($column,$column)}
    $state=@{Groups=@();Order=@()}
    $status=[Windows.Forms.Label]::new()
    Set-CatalogStatusStyle $status
    $status.SetBounds(24,468,974,44)
    $render={
        $addons.Items.Clear()
        $state.Groups=@()
        $product=$products.SelectedItem
        $variant=$variants.SelectedItem
        if(!$product -or !$variant){return}
        $formatName="$($product.Name) · $($variant.Format)"
        $state.Groups=@($Groups | Where-Object {$_.Product -eq $product.Name -and
            ($_.FormatName -eq $formatName -or ($_.IsBase -and $variant.Format -in 'Plato único','Unidad'))})
        foreach($group in $state.Groups){
            foreach($option in $group.Options){
                [void]$addons.Items.Add([pscustomobject]@{Display="$($group.Name) · $($option.Product)";Group=$group;Option=$option})
            }
        }
        $status.Text=if($state.Groups.Count){($state.Groups | ForEach-Object {"$($_.Name): $($_.MinAddins)–$($_.MaxAddins) opciones"}) -join ' · '}else{'Selecciona un formato y añade al pedido.'}
    }
    $products.Add_SelectedIndexChanged({
        $variants.Items.Clear()
        foreach($variant in @($products.SelectedItem.Prices | Where-Object {$_})){[void]$variants.Items.Add([pscustomobject]$variant)}
        if($variants.Items.Count){$variants.SelectedIndex=0}else{& $render}
    })
    $variants.Add_SelectedIndexChanged({& $render})
    $add=New-CatalogAction 'Añadir al pedido' 346 530 216 -Primary
    $clear=New-CatalogAction 'Vaciar pedido' 570 530 146
    $total=[Windows.Forms.Label]::new()
    $total.Font=[Drawing.Font]::new('Segoe UI Semibold',15)
    $total.SetBounds(730,530,268,40)
    $total.Text='Total 0,00 €'
    $add.Add_Click({
        try {
            $tariff=if($tariffBox.SelectedIndex -gt 0){[string]$tariffBox.SelectedItem}else{''}
            $line=Get-AgoraDraftOrderLine $products.SelectedItem $variants.SelectedItem $tariff $state.Groups @($addons.CheckedItems)
            $state.Order+=@($line)
            [void]$basket.Rows.Add(@("$($line.Product) · $($line.Format)",$line.Total.ToString('0.00')))
            $total.Text="Total $(($state.Order | Measure-Object Total -Sum).Sum.ToString('0.00')) €"
            $status.Text=if($line.Addons){"Añadido: $($line.Addons)"}else{'Producto añadido.'}
        }catch{$status.Text=$_.Exception.GetBaseException().Message}
    })
    $clear.Add_Click({$state.Order=@();$basket.Rows.Clear();$total.Text='Total 0,00 €'})
    $tariffBox.Add_SelectedIndexChanged({$clear.PerformClick()})
    $dialog.Controls.AddRange(@($products,$variants,$addons,$basket,$status,$add,$clear,$total))
    try {if($products.Items.Count){$products.SelectedIndex=0};[void]$dialog.ShowDialog($Owner)}
    finally {$dialog.Dispose()}
}

function Set-AgoraUpdateSource($Owner) {
    $picker=[Windows.Forms.FolderBrowserDialog]::new()
    try {
        $picker.Description='Carpeta de versiones publicadas por GLOBALTEC (con manifiesto ReleaseAgora.json)'
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        $manifest=Join-Path $picker.SelectedPath 'ReleaseAgora.json'
        if(![IO.File]::Exists($manifest)){throw 'La carpeta no contiene ReleaseAgora.json.'}
        $release=[IO.File]::ReadAllText($manifest) | ConvertFrom-Json -ErrorAction Stop
        if(!$release.Version -or !$release.Files.Count){throw 'El manifiesto de actualización no es válido.'}
        if([Windows.Forms.MessageBox]::Show($Owner,"¿Confiar en esta carpeta para instalar versiones del gestor al abrirlo?`r`n$($picker.SelectedPath)",'Actualizaciones','YesNo','Question','Button2') -ne 'Yes'){return}
        $path=Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'GestorCatalogoAgora\actualizaciones.json'
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
        Save-CatalogDraft $path @{Source=$picker.SelectedPath}
    } finally {$picker.Dispose()}
}
