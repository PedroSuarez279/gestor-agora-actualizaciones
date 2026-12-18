function New-CatalogSourcePane($Dialog,[string]$Path) {
    $panel=[Windows.Forms.Panel]::new()
    $panel.SetBounds(18,103,360,450)
    $panel.Anchor='Top, Bottom, Left'
    $panel.BorderStyle='FixedSingle'
    $state=@{Page=0;Pdf=$null;Input=$null;File=$null;Image=$null}
    $external=New-CatalogAction 'Abrir original' 8 6 132
    $external.Height=29
    $external.Add_Click({
        try {
            $launch=[Diagnostics.ProcessStartInfo]::new($Path)
            $launch.UseShellExecute=$true
            $process=[Diagnostics.Process]::Start($launch)
            if ($process) { $process.Dispose() }
        } catch { [void][Windows.Forms.MessageBox]::Show($Dialog,$_.Exception.GetBaseException().Message) }
    }.GetNewClosure())
    $pageLabel=[Windows.Forms.Label]::new()
    $pageLabel.SetBounds(146,11,101,25)
    $previous=New-CatalogAction '‹' 250 6 46
    $following=New-CatalogAction '›' 301 6 46
    $previous.Height=$following.Height=29
    $previous.Visible=$following.Visible=$false
    $viewport=[Windows.Forms.Panel]::new()
    $viewport.SetBounds(6,42,346,401)
    $viewport.Anchor='Top, Bottom, Left, Right'
    $viewport.AutoScroll=$true
    $imageBox=[Windows.Forms.PictureBox]::new()
    $imageBox.SizeMode='Zoom'
    $imageBox.Cursor=[Windows.Forms.Cursors]::Hand
    $imageBox.SetBounds(0,0,333,390)
    $viewport.Controls.Add($imageBox)
    $zoom=@{Large=$false}
    $imageBox.Add_Click({
        $zoom.Large=!$zoom.Large
        $scale=if($zoom.Large){2.2}else{1.0}
        $imageBox.Size=[Drawing.Size]::new([int](333*$scale),[int](390*$scale))
    }.GetNewClosure())
    $panel.Controls.AddRange(@($external,$pageLabel,$previous,$following,$viewport))
    $Dialog.Add_Disposed({
        if ($state.Image) { $state.Image.Dispose() }
        if ($state.Input) { $state.Input.Dispose() }
        if ($state.File) { $state.File.Dispose() }
    }.GetNewClosure())

    $render={
        $page=$state.Pdf.GetPage($state.Page)
        try {
            $stream=[Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
            try {
                $options=[Windows.Data.Pdf.PdfPageRenderOptions]::new()
                $options.DestinationWidth=1100
                Wait-WindowsOperation ($page.RenderToStreamAsync($stream,$options))
                $stream.Seek(0)
                $bytes=[IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream)
                try {
                    $raw=[Drawing.Image]::FromStream($bytes)
                    try { $fresh=[Drawing.Bitmap]::new($raw) } finally { $raw.Dispose() }
                } finally { $bytes.Dispose() }
                if ($state.Image) { $state.Image.Dispose() }
                $state.Image=$fresh
                $imageBox.Image=$fresh
            } finally { $stream.Dispose() }
        } finally { $page.Dispose() }
        $pageLabel.Text="$($state.Page+1) / $($state.Pdf.PageCount)"
        $previous.Enabled=$state.Page -gt 0
        $following.Enabled=$state.Page+1 -lt $state.Pdf.PageCount
    }
    try {
        $extension=[IO.Path]::GetExtension($Path).ToLowerInvariant()
        if ($extension -eq '.pdf') {
            Add-Type -AssemblyName System.Runtime.WindowsRuntime
            $null=[Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
            $null=[Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
            $null=[Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
            $null=[Windows.Foundation.IAsyncAction, Windows.Foundation, ContentType=WindowsRuntime]
            $methods=[System.WindowsRuntimeSystemExtensions].GetMethods()
            $script:windowsAsyncResult=$methods | Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetGenericArguments().Count -eq 1 -and $_.GetParameters().Count -eq 1 } | Select-Object -First 1
            $script:windowsAsyncAction=$methods | Where-Object { $_.Name -eq 'AsTask' -and !$_.IsGenericMethod -and $_.GetParameters().Count -eq 1 } | Select-Object -First 1
            $state.File=[IO.File]::OpenRead($Path)
            $state.Input=[IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($state.File)
            $state.Pdf=Wait-WindowsOperation ([Windows.Data.Pdf.PdfDocument]::LoadFromStreamAsync($state.Input)) ([Windows.Data.Pdf.PdfDocument])
            & $render
            $renderPage=$render.GetNewClosure()
            $previous.Visible=$following.Visible=$true
            $previous.Add_Click({ if ($state.Page -gt 0) { $state.Page--; & $renderPage } }.GetNewClosure())
            $following.Add_Click({ if ($state.Page+1 -lt $state.Pdf.PageCount) { $state.Page++; & $renderPage } }.GetNewClosure())
        } elseif ($extension -in '.jpg','.jpeg','.png','.bmp','.tif','.tiff') {
            $raw=[Drawing.Image]::FromFile($Path)
            try { $state.Image=[Drawing.Bitmap]::new($raw) } finally { $raw.Dispose() }
            $imageBox.Image=$state.Image
            $pageLabel.Text='Clic para ampliar'
        } else {
            $text=[Windows.Forms.TextBox]::new()
            $text.Dock='Fill'
            $text.Multiline=$text.ReadOnly=$true
            $text.ScrollBars='Both'
            if ($extension -in '.docx','.xlsx') {
                Add-Type -AssemblyName System.IO.Compression.FileSystem
                $zip=[IO.Compression.ZipFile]::OpenRead($Path)
                try {
                    $rows=@(if($extension -eq '.docx'){Read-WordRows $zip}else{Read-ExcelRows $zip})
                    $text.Text=($rows | ForEach-Object { if ($_ -is [array]) { $_ -join '   │   ' } else { [string]$_ } }) -join [Environment]::NewLine
                } finally { $zip.Dispose() }
            } elseif ($extension -in '.csv','.txt') { $text.Text=[IO.File]::ReadAllText($Path) }
            $viewport.Controls.Add($text)
            $text.BringToFront()
        }
    } catch { $pageLabel.Text='Usa Abrir original' }
    $panel
}

function Show-CatalogDocumentReview($Owner,[string]$Path,$SourceRows) {
    $dialog=New-CatalogDialog $Owner 'Revisar documento' ([IO.Path]::GetFileName($Path))
    try {
        $sourcePane=New-CatalogSourcePane $dialog $Path
        $table=New-CatalogGrid
        $table.SetBounds(392,103,606,450)
        [void]$table.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
        $table.Columns[0].HeaderText='Usar'
        $table.Columns[0].FillWeight=38
        [void]$table.Columns.Add('Name','Producto')
        [void]$table.Columns.Add('Category','Categoría')
        [void]$table.Columns.Add('Prices','Formatos y precios')
        foreach ($item in $SourceRows) {
            $amounts=@($item.Precios | ForEach-Object { "$($_.Formato) $($_.Precio)".Trim() }) -join ' / '
            $index=$table.Rows.Add(@($true,[string]$item.Producto,[string]$item.Categoria,$amounts))
            $table.Rows[$index].Tag=@{Source=$item;Before=$amounts}
            if ($item.Addons.Count) {
                $table.Rows[$index].Cells[1].ToolTipText=@($item.Addons | ForEach-Object {"$($_.Name) · +$($_.Price) €"}) -join "`r`n"
            }
            if ($item.DesdeFactura) { $table.Rows[$index].Cells[3].ReadOnly=$true }
        }
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(18,574,730,40)
        Set-CatalogStatusStyle $hint
        $hint.Text='Corrige las filas necesarias y marca las que quieras incorporar al borrador.'
        $save=New-CatalogAction 'Usar filas marcadas' 802 572 196 -Primary
        $result=@{Rows=@()}
        $save.Add_Click({
            try {
                if(!$table.EndEdit()){return}
                $result.Rows=@(foreach($row in $table.Rows){
                    if(!$row.Cells[0].Value){continue}
                    $name=([string]$row.Cells[1].Value).Trim().ToUpperInvariant()
                    if (!$name) { throw 'Completa el nombre de las filas marcadas.' }
                    $item=$row.Tag.Source | Select-Object *
                    $item.Producto=$name
                    $category=([string]$row.Cells[2].Value).Trim()
                    if ($category -ne $item.Categoria) { $item.Categoria=$category; $item.Familia=$category }
                    $amounts=([string]$row.Cells[3].Value).Trim()
                    if (!$item.DesdeFactura -and $amounts -ne $row.Tag.Before) {
                        $item.Precios=if($amounts){@(Get-SalePrices $amounts -PriceCell)}else{@()}
                        if ($amounts -and !$item.Precios.Count) { throw "Revisa los importes de $name." }
                    }
                    $item
                })
                $dialog.DialogResult='OK'
            } catch { $hint.Text=$_.Exception.GetBaseException().Message }
        })
        $dialog.Controls.AddRange(@($sourcePane,$table,$hint,$save))
        if ($dialog.ShowDialog($Owner) -eq 'OK') { $result.Rows }
    } finally { $dialog.Dispose() }
}

function Get-CatalogTariffValue($Variant,[string]$Tariff) {
    $override=$Variant.Tariffs | Where-Object Name -eq $Tariff | Select-Object -First 1
    if ($override) { [string]$override.Price } else { [string]$Variant.Price }
}

function Edit-CatalogTariffMatrix($Owner,$PriceGrid,$Tariffs,$Published) {
    $names=@($Tariffs | Where-Object { $_ } | Sort-Object -Unique)
    if (!$names.Count -or !$PriceGrid.Rows.Count) { throw 'Carga productos y tarifas activas antes de abrir la tabla.' }
    $dialog=New-CatalogDialog $Owner 'Precios por formato y tarifa' 'Edita importes en el borrador y publícalos después de revisarlos'
    try {
        $table=New-CatalogGrid
        $table.SetBounds(24,104,974,442)
        [void]$table.Columns.Add('Product','Producto')
        [void]$table.Columns.Add('Format','Formato')
        $table.Columns[0].ReadOnly=$table.Columns[1].ReadOnly=$true
        $table.Columns[0].AutoSizeMode=$table.Columns[1].AutoSizeMode='None'
        $table.Columns[0].Width=205
        $table.Columns[1].Width=120
        $table.Columns[0].Frozen=$table.Columns[1].Frozen=$true
        $table.Columns[0].FillWeight=160
        foreach($tariff in $names){
            $column=$table.Columns[$table.Columns.Add('',$tariff)]
            $column.MinimumWidth=80
        }
        $publishedByName=@{}
        foreach ($product in $Published) { $publishedByName[[string]$product.Name]=$product }
        foreach($entry in $PriceGrid.Rows){
            $variant=@{Price=[string]$entry.Cells[2].Value;Tariffs=$entry.Cells[2].Tag}
            $product=[string]$entry.Cells[0].Value
            $format=[string]$entry.Cells[1].Value
            $key=Get-CatalogNameKey $format
            $record=$publishedByName[$product]
            $source=@(if($entry.Tag -and $record -and $entry.Tag.Cells[4].Value -eq 'Ágora'){
                foreach($saleFormat in $record.formats){
                    if(!$saleFormat.sellable){continue}
                    $label=Get-MaintenanceSaleFormat ([pscustomobject]@{Product=$product;FormatName=$saleFormat.name;Label=$saleFormat.label;IsBase=$saleFormat.isBase})
                    if((Get-CatalogNameKey $label) -eq $key){ $saleFormat }
                }
            })
            if (!$variant.Tariffs.Count -and $source.Count -eq 1) {
                $first=$source[0].prices | Select-Object -First 1
                if (!$variant.Price -or ($null -ne $first.price -and [decimal](Convert-ServicePrice $variant.Price) -eq [decimal]$first.price)) {
                    $variant.Tariffs=@(foreach($price in $source[0].prices){
                        $amount=if ($null -ne $price.price) { ([decimal]$price.price).ToString('0.##',[Globalization.CultureInfo]::GetCultureInfo('es-ES')) }
                        @{Name=$price.tariff;Price=$amount}
                    })
                }
            }
            $cells=@($product,$format)+@(foreach($tariff in $names){Get-CatalogTariffValue $variant $tariff})
            $i=$table.Rows.Add($cells)
            $table.Rows[$i].Tag=$entry
            if($entry -eq $PriceGrid.CurrentRow){$table.CurrentCell=$table.Rows[$i].Cells[2]}
        }
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(24,555,974,24)
        Set-CatalogStatusStyle $hint
        $hint.Text='Las celdas vacías quedan pendientes. Los importes se asignan por nombre de tarifa.'
        $copy=New-CatalogAction 'Copiar tarifa a otra…' 24 585 206
        $save=New-CatalogAction 'Guardar en borrador' 794 585 204 -Primary
        $copy.Add_Click({
            if(!$table.EndEdit() -or $names.Count -lt 2){return}
            $from=Select-AgoraUserProfile $dialog $names 'Tarifa de origen'
            if(!$from){return}
            $to=Select-AgoraUserProfile $dialog @($names | Where-Object {$_ -ne $from}) 'Tarifa de destino'
            if(!$to){return}
            if([Windows.Forms.MessageBox]::Show($dialog,"¿Copiar todos los importes de «$from» a «$to»?",'Copiar tarifa','YesNo','Question','Button2') -ne 'Yes'){return}
            $fromIndex=[Array]::IndexOf($names,$from)+2
            $toIndex=[Array]::IndexOf($names,$to)+2
            foreach($row in $table.Rows){ $row.Cells[$toIndex].Value=$row.Cells[$fromIndex].Value }
        })
        $copy.Enabled=$names.Count -gt 1
        $save.Add_Click({
            if(!$table.EndEdit()){return}
            try {
                $pending=@(foreach($row in $table.Rows){
                    $rates=@(for($i=0;$i -lt $names.Count;$i++){
                        $value=([string]$row.Cells[$i+2].Value).Trim()
                        if($value){$value=(Convert-ServicePrice $value).Replace('.',',')}
                        @{Name=$names[$i];Price=$value}
                    })
                    @{Row=$row.Tag;Rates=$rates}
                })
                foreach($update in $pending){
                    $update.Row.Cells[2].Tag=$update.Rates
                    $update.Row.Cells[2].ToolTipText=($update.Rates | ForEach-Object { "$($_.Name) · $($_.Price)" }) -join [Environment]::NewLine
                }
                $dialog.DialogResult='OK'
            } catch { $hint.Text=$_.Exception.GetBaseException().Message }
        })
        $dialog.MinimumSize=$dialog.Size
        $hint.Anchor='Bottom, Left, Right'
        $copy.Anchor='Bottom, Left'
        $save.Anchor='Bottom, Right'
        $dialog.Controls.AddRange(@($table,$hint,$copy,$save))
        $dialog.ShowDialog($Owner) -eq 'OK'
    } finally { $dialog.Dispose() }
}

function Get-CatalogDeliveryIssues($Draft) {
    $duplicates=@{}
    foreach($group in @($Draft.Products | Group-Object {Get-CatalogNameKey $_.Name} | Where-Object Count -gt 1)){
        $duplicates[$group.Name]=$true
    }
    $represented=@{}
    foreach($product in $Draft.Products) {
        $name=[string]$product.Name
        $key=Get-CatalogNameKey $name
        $section=if($product.Parent){"$($product.Parent) › $($product.Category)"}else{[string]$product.Category}
        if($product.Category -and $product.Category -notin 'Sin categoría','Por clasificar'){ $represented[$section]=$true }
        if (!$product.Category -or $product.Category -in 'Por clasificar','Sin categoría') {
            @{Kind='Categoría';Product=$name;Id=$product.Index;Detail='¿En qué sección debe aparecer?';Client=$true}
        }
        if ($duplicates.ContainsKey($key)) {
            @{Kind='Duplicado';Product=$name;Id=$product.Index;Detail='¿Es el mismo producto o son dos productos distintos?';Client=$true}
        }
        if ($name.Length -gt 27) {
            @{Kind='Nombre en TPV';Product=$name;Id=$product.Index;Detail='El nombre es largo. Comprueba el botón en Vista previa TPV.';Client=$false}
        }
        if (!$product.AllergenReviewed) {
            @{Kind='Alérgenos';Product=$name;Id=$product.Index;Detail='¿Qué alérgenos hay que declarar según la receta y la ficha del proveedor?';Client=$true}
        }
        if ($name -match '^(?:BATIDOS|ZUMOS|REFRESCOS)$' -and @($product.Prices | Where-Object {$_.Format -notin 'Unidad','Plato único','Por definir' -and $_.Format}).Count -eq 0) {
            @{Kind='Formatos';Product=$name;Id=$product.Index;Detail='¿Qué sabores o variedades se venden?';Client=$true}
        }
        if (!$product.Prices.Count) {
            @{Kind='Formatos';Product=$name;Id=$product.Index;Detail='¿En qué formatos se vende y a qué precio?';Client=$true}
        }
        foreach($variant in $product.Prices){
            $format=[string]$variant.Format
            if (!$format -or $format -eq 'Por definir') {
                @{Kind='Formatos';Product=$name;Id=$product.Index;Format=$format;Detail='¿Cuál es el formato de venta?';Client=$true}
            }
            $missing=@(if ($variant.Tariffs.Count) {
                $variant.Tariffs | Where-Object { !([string]$_.Price).Trim() } | ForEach-Object Name
            } elseif (!([string]$variant.Price).Trim()) { 'Precio de venta' })
            if ($missing.Count) {
                @{Kind='Precio';Product=$name;Id=$product.Index;Format=$format;Detail="¿Qué precio tiene el formato «$format»? $($missing -join ', ').";Client=$true}
            }
        }
    }
    $offers=@($Draft.Centers | ForEach-Object { $_.Offers } | Where-Object { $_ } | Sort-Object -Unique)
    foreach($category in $offers) {
        if (!$represented.ContainsKey($category) -and !@($represented.Keys | Where-Object { $_.StartsWith("$category › ") }).Count) {
            @{Kind='Categoría vacía';Product=$category;Detail='Esta categoría del centro no tiene productos en el borrador.';Client=$false}
        }
    }
}

function Show-CatalogDeliveryReview($Owner,$Draft) {
    $issues=@(Get-CatalogDeliveryIssues $Draft)
    $dialog=New-CatalogDialog $Owner 'Revisión antes de entregar' "$($issues.Count) avisos en la carta"
    try {
        $table=New-CatalogGrid
        $table.ReadOnly=$true
        $table.SetBounds(24,104,974,448)
        foreach($heading in 'Aviso','Producto o categoría','Formato','Qué revisar'){[void]$table.Columns.Add('',$heading)}
        $table.Columns[3].FillWeight=170
        foreach($issue in $issues){
            $i=$table.Rows.Add(@($issue.Kind,$issue.Product,$issue.Format,$issue.Detail))
            $table.Rows[$i].Tag=$issue
        }
        $jump=New-CatalogAction 'Ir a corregir' 826 579 172 -Primary
        $jump.Anchor='Bottom, Right'
        $jump.Enabled=[bool]$issues.Count
        $jump.Add_Click({if($table.CurrentRow){$dialog.DialogResult='OK'}})
        $table.Add_CellDoubleClick({if($table.CurrentRow){$dialog.DialogResult='OK'}})
        $dialog.Controls.AddRange(@($table,$jump))
        if($dialog.ShowDialog($Owner) -eq 'OK'){ $table.CurrentRow.Tag }
    } finally { $dialog.Dispose() }
}

function Get-CatalogVersionChanges($Before,$After) {
    $old=@{}
    $current=@{}
    foreach($product in $Before.Products){ $old[[string]$product.Index]=$product }
    foreach($product in $After.Products){ $current[[string]$product.Index]=$product }
    foreach($id in @(@($old.Keys)+@($current.Keys) | Sort-Object -Unique)){
        $previous=$old[$id]
        $item=$current[$id]
        if (!$previous) { @{Type='Añadido';Name=$item.Name;Before='';After=$item.Category}; continue }
        if (!$item) { @{Type='Retirado';Name=$previous.Name;Before=$previous.Category;After=''}; continue }
        foreach($field in 'Name','Category','Parent','Family','PreparationType','PreparationOrder','AllergenNote','AllergenReviewed','Color'){
            if ([string]$previous.$field -cne [string]$item.$field) {
                $label=@{Name='Nombre';Category='Categoría';Parent='Categoría padre';Family='Familia';PreparationType='Tipo de preparación';
                    PreparationOrder='Orden de preparación';AllergenNote='Alérgenos';AllergenReviewed='Revisión de alérgenos';Color='Color'}[$field]
                @{Type=$label;Name=$item.Name;Before=[string]$previous.$field;After=[string]$item.$field}
            }
        }
        $describePrices={
            param($entry)
            @($entry.Prices | ForEach-Object {
                $amount=if($_.Tariffs.Count){($_.Tariffs | Sort-Object Name | ForEach-Object {"$($_.Name) $($_.Price)"}) -join ', '}else{$_.Price}
                "$($_.Format) · $amount"
            }) -join ' | '
        }
        $beforePrices=& $describePrices $previous
        $afterPrices=& $describePrices $item
        if($beforePrices -cne $afterPrices){
            @{Type='Formatos y precios';Name=$item.Name;Before=$beforePrices;After=$afterPrices}
        }
    }
    foreach($part in 'Groups','Centers'){
        $previous=ConvertTo-Json -InputObject @($Before.$part | Where-Object {$_}) -Compress -Depth 14
        $nextValue=ConvertTo-Json -InputObject @($After.$part | Where-Object {$_}) -Compress -Depth 14
        if($previous -cne $nextValue){
            $label=if($part -eq 'Groups'){'Añadidos'}else{'Centros'}
            @{Type=$label;Name=$label;Before="$(@($Before.$part | Where-Object {$_}).Count) registros";After="$(@($After.$part | Where-Object {$_}).Count) registros revisados"}
        }
    }
}

function Show-CatalogVersions($Owner,$Draft,$State) {
    $dialog=New-CatalogDialog $Owner 'Versiones de la carta' 'Compara una versión guardada con el borrador actual'
    try {
        $versions=[Windows.Forms.ComboBox]::new()
        $versions.SetBounds(24,104,550,32)
        $versions.DropDownStyle='DropDownList'
        $versions.Anchor='Top, Left, Right'
        $add=New-CatalogAction 'Guardar versión…' 600 100 180
        $add.Anchor='Top, Right'
        $restore=New-CatalogAction 'Restaurar versión…' 792 100 206
        $restore.Anchor='Top, Right'
        $table=New-CatalogGrid
        $table.ReadOnly=$true
        $table.SetBounds(24,150,974,443)
        foreach($header in 'Cambio','Producto','Versión guardada','Borrador actual'){[void]$table.Columns.Add('',$header)}
        $sync={
            $table.Rows.Clear()
            $restore.Enabled=$versions.SelectedIndex -ge 0
            if(!$restore.Enabled){return}
            $entry=$State.Versions[$versions.SelectedIndex]
            foreach($change in @(Get-CatalogVersionChanges $entry.Snapshot $Draft)){
                [void]$table.Rows.Add(@($change.Type,$change.Name,$change.Before,$change.After))
            }
        }
        $versions.Add_SelectedIndexChanged({& $sync})
        $refresh={
            $versions.Items.Clear()
            foreach($entry in $State.Versions){[void]$versions.Items.Add([string]$entry.Name)}
            if($versions.Items.Count){$versions.SelectedIndex=$versions.Items.Count-1}
            else{& $sync}
        }
        $add.Add_Click({
            $suggestion=if(!$State.Versions.Count){'Primera propuesta'}else{'Correcciones del cliente'}
            $name=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre de la versión, por ejemplo «Aprobada».','Guardar versión',$suggestion).Trim()
            if(!$name){return}
            if($name -in $State.Versions.Name){
                [void][Windows.Forms.MessageBox]::Show($dialog,'Ya existe una versión con ese nombre. Elige otro nombre.')
                return
            }
            $snapshot=ConvertTo-Json -InputObject @{Version=1;Products=$Draft.Products;Centers=$Draft.Centers;Groups=$Draft.Groups} -Depth 16 -Compress | ConvertFrom-Json
            $State.Versions=@($State.Versions)+@([pscustomobject]@{Name=$name;SavedAt=(Get-Date).ToString('o');Snapshot=$snapshot})
            & $refresh
        })
        $restore.Add_Click({
            if($versions.SelectedIndex -lt 0){return}
            $entry=$State.Versions[$versions.SelectedIndex]
            if([Windows.Forms.MessageBox]::Show($dialog,"¿Sustituir el borrador actual por «$($entry.Name)»?",'Restaurar carta','YesNo','Question','Button2') -eq 'Yes'){
                $dialog.DialogResult='OK'
            }
        })
        $dialog.Controls.AddRange(@($versions,$add,$restore,$table))
        $dialog.MinimumSize=$dialog.Size
        & $refresh
        if($dialog.ShowDialog($Owner) -eq 'OK'){
            ConvertTo-Json -InputObject $State.Versions[$versions.SelectedIndex].Snapshot -Depth 16 -Compress | ConvertFrom-Json
        }
    } finally { $dialog.Dispose() }
}

function Get-CatalogClientHtml($Draft,[string]$Title,[string]$Tariff,[string]$LogoPath,[switch]$Questions,$Published=@()) {
    $encode={param($value) [Net.WebUtility]::HtmlEncode([string]$value)}
    $logo=''
    if($LogoPath){
        $kind=switch ([IO.Path]::GetExtension($LogoPath).ToLowerInvariant()){
            '.png' {'png'}; '.jpg' {'jpeg'}; '.jpeg' {'jpeg'}
        }
        if(!$kind){throw 'Selecciona un logo PNG o JPEG.'}
        $file=[IO.FileInfo]::new($LogoPath)
        if($file.Length -gt 8MB){throw 'El logo debe pesar menos de 8 MB.'}
        $data=[Convert]::ToBase64String([IO.File]::ReadAllBytes($LogoPath))
        $logo="<img class='logo' src='data:image/$kind;base64,$data' alt=''>"
    }
    $name=& $encode $Title
    $subtitle=if($Questions){'Preguntas para confirmar la carta'}elseif($Tariff){& $encode $Tariff}else{'Carta'}
    $body=[Text.StringBuilder]::new()
    if($Questions){
        $questionsToConfirm=@(Get-CartaQuestions $Draft)
        foreach($question in $questionsToConfirm){
            $product=& $encode $question.Product
            $detail=& $encode $question.Question
            [void]$body.Append("<div class='question'><h3>$($question.Number). $product</h3><div>$detail</div><div class='response'></div></div>")
        }
        if(!$questionsToConfirm.Count){[void]$body.Append('<p>La carta está lista para confirmar.</p>')}
    } else {
        $reference=@{}
        if($Tariff){
            $template=New-AgoraBatchTemplate $Draft $Published @()
            foreach($item in $template.Products){$reference[[string]$item.Name]=@($item.PriceChanges | Where-Object Tariff -eq $Tariff)}
        }
        $sections=$Draft.Products | Group-Object {
            if($_.Category -and $_.Parent){ "$($_.Parent) / $($_.Category)" }
            elseif($_.Category){ $_.Category }
            else{'Otros'}
        }
        foreach($section in $sections){
            $label=& $encode $section.Name
            [void]$body.Append("<h2>$label</h2>")
            foreach($product in $section.Group){
                $productName=& $encode $product.Name
                [void]$body.Append("<div class='item'><h3>$productName</h3>")
                $variants=@($product.Prices | Where-Object {$_})
                foreach($variant in $variants){
                    $value=[string]$variant.Price
                    if($Tariff){
                        $specific=$variant.Tariffs | Where-Object Name -eq $Tariff | Select-Object -First 1
                        $publishedPrice=$reference[[string]$product.Name] | Where-Object Format -eq $variant.Format | Select-Object -First 1
                        if($specific){$value=[string]$specific.Price}
                        elseif($publishedPrice){$value=[string]$publishedPrice.Price}
                    }
                    $amount=if($value){ ([decimal](Convert-ServicePrice $value)).ToString('0.00',[Globalization.CultureInfo]::GetCultureInfo('es-ES'))+' €' }else{'Por confirmar'}
                    $format=if($variant.Format -notin 'Plato único','Unidad','Por definir'){& $encode $variant.Format}else{''}
                    [void]$body.Append("<div class='price'><span>$format</span><strong>$amount</strong></div>")
                }
                if(!$variants.Count){[void]$body.Append("<div class='price'><span></span><strong>Por confirmar</strong></div>")}
                [void]$body.Append('</div>')
            }
        }
    }
    @"
<!doctype html><html lang="es"><meta charset="utf-8"><title>$name</title>
<style>
@page { size:A4; margin:17mm; }
* { box-sizing:border-box; }
body { margin:0; color:#192d29; font:11pt 'Segoe UI',sans-serif; line-height:1.42; }
header { display:flex; align-items:center; gap:18px; border-bottom:2px solid #126a56; padding:0 0 16px; margin-bottom:22px; }
.logo { width:80px; height:66px; object-fit:contain; }
h1 { margin:0; font:700 29pt Georgia,serif; overflow-wrap:anywhere; }
.subtitle { margin-top:4px; color:#456660; }
h2 { border-bottom:1px solid #aacdc0; padding-bottom:4px; font-size:14pt; margin:19px 0 4px; color:#11604e; break-after:avoid; }
h3 { font-size:11pt; margin:0; overflow-wrap:anywhere; }
.item,.question { break-inside:avoid; border-bottom:1px solid #dfeae5; padding:7px 0; }
.price { display:flex; justify-content:space-between; gap:10px; }
.price span { color:#435d55; }
strong { white-space:nowrap; }
.question { margin:0 0 8px; }
.response { border-bottom:1px dotted #a7b6af; height:22px; margin-bottom:3px; }
</style>
<body><header>$logo<div><h1>$name</h1><div class="subtitle">$subtitle</div></div></header>
<main>$body</main></body></html>
"@
}

function Export-CatalogClientPdf($Owner,$Draft,[switch]$Questions,$Published=@()) {
    if(!$Draft.Products.Count){throw 'Carga una carta antes de exportarla.'}
    $label=if($Questions){'Hoja de dudas'}else{'Carta'}
    $name=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre del cliente o del local.',$label,$label).Trim()
    if(!$name){return}
    $tariff=''
    $logo=''
    if(!$Questions){
        $tariffs=@(@(foreach($product in $Draft.Products){foreach($variant in $product.Prices){$variant.Tariffs.Name}})+
            @(foreach($product in $Published){foreach($variant in $product.formats){$variant.prices.tariff}}) | Where-Object {$_} | Sort-Object -Unique)
        if($tariffs.Count){
            $tariff=Select-AgoraUserProfile $Owner $tariffs 'Tarifa del PDF'
            if(!$tariff){return}
        }
        if([Windows.Forms.MessageBox]::Show($Owner,'¿Quieres incluir un logo en el PDF?',$label,'YesNo','Question','Button2') -eq 'Yes'){
            $pickLogo=[Windows.Forms.OpenFileDialog]::new()
            try {
                $pickLogo.Filter='Logo PNG o JPEG|*.png;*.jpg;*.jpeg'
                if($pickLogo.ShowDialog($Owner) -eq 'OK'){ $logo=$pickLogo.FileName }
            } finally { $pickLogo.Dispose() }
        }
    }
    $picker=[Windows.Forms.SaveFileDialog]::new()
    try {
        $picker.Filter='Documento PDF|*.pdf'
        $picker.FileName="$label.pdf"
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        $html=Get-CatalogClientHtml $Draft $name $tariff $logo -Questions:$Questions -Published $Published
        Write-AgoraReportPdf $html $picker.FileName
        "$label guardada en «$($picker.FileName)»."
    }finally{$picker.Dispose()}
}
