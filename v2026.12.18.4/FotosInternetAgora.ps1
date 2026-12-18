$script:AgoraInternetPhotos=$false

$script:AgoraPhotoSearchCache=@{}
$script:AgoraPhotoProviders=@{
    Wikimedia=@{Name='Wikimedia';RetryAt=[DateTimeOffset]::MinValue;LastRequest=[DateTimeOffset]::MinValue;Delay=1200}
    FoodFacts=@{Name='Open Food Facts';RetryAt=[DateTimeOffset]::MinValue;LastRequest=[DateTimeOffset]::MinValue;Delay=6500}
}

function Invoke-AgoraPhotoRequest([string]$Provider,[scriptblock]$Request) {
    $gate=$script:AgoraPhotoProviders[$Provider]
    $now=[DateTimeOffset]::UtcNow
    if ($gate.RetryAt -gt $now) {
        $minutes=[Math]::Max(1,[Math]::Ceiling(($gate.RetryAt-$now).TotalMinutes))
        throw "$($gate.Name) ha pausado la búsqueda. Puedes volver a intentarlo en $minutes min."
    }
    $wait=$gate.Delay-($now-$gate.LastRequest).TotalMilliseconds
    if ($wait -gt 0) { Start-Sleep -Milliseconds ([int][Math]::Ceiling($wait)) }
    $gate.LastRequest=[DateTimeOffset]::UtcNow
    try { & $Request }
    catch {
        $response=$_.Exception.Response
        if (!$response -or [int]$response.StatusCode -notin 429,503) { throw }
        $seconds=0
        $until=[DateTimeOffset]::MinValue
        $header=if($response.Headers -is [Net.WebHeaderCollection]){
            [string]$response.Headers['Retry-After']
        }else{[string]$response.Headers.RetryAfter}
        $now=[DateTimeOffset]::UtcNow
        $gate.RetryAt=if([int]::TryParse($header,[ref]$seconds) -and $seconds -gt 0){
            $now.AddSeconds($seconds)
        }elseif([DateTimeOffset]::TryParse($header,[ref]$until) -and $until -gt $now){
            $until
        }else{$now.AddMinutes(10)}
        $minutes=[Math]::Max(1,[Math]::Ceiling(($gate.RetryAt-$now).TotalMinutes))
        throw "$($gate.Name) ha pausado la búsqueda. Puedes volver a intentarlo en $minutes min."
    }
}

function Find-AgoraInternetPhotos([string]$Name) {
    if (!$Name.Trim()) { return }
    $key=$Name.Trim()
    $cached=$script:AgoraPhotoSearchCache[$key]
    if ($cached -and $cached.Until -gt [DateTimeOffset]::UtcNow) { $cached.Items; return }
    $query=[uri]::EscapeDataString($key)
    $uri="https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrnamespace=6&gsrlimit=16&gsrsearch=$query&prop=imageinfo&iiprop=url%7Cmime%7Cextmetadata&iiurlwidth=480&iiextmetadatafilter=LicenseShortName%7CLicenseUrl%7CArtist&format=json&formatversion=2"
    $response=Invoke-AgoraPhotoRequest 'Wikimedia' {
        Invoke-RestMethod -Uri $uri -UserAgent 'GestorCatalogoAgora/1.0 (Wikimedia Commons product photos)' -TimeoutSec 8 -ErrorAction Stop
    }
    $items=@(foreach ($page in @($response.query.pages | Where-Object {$_} | Sort-Object index)) {
        $info=$page.imageinfo | Select-Object -First 1
        $license=[string]$info.extmetadata.LicenseShortName.value
        $free=$license -match '^(CC0(?: 1\.0)?|Public domain|PDM(?: 1\.0)?)$'
        $credit=$license -match '^CC BY(?:-SA)? [1-4]\.[05]$'
        if ((!$free -and !$credit) -or $info.mime -notin 'image/jpeg','image/png') { continue }
        $author=[Net.WebUtility]::HtmlDecode(([string]$info.extmetadata.Artist.value -replace '<[^>]*>','')).Trim()
        $licenseUrl=[string]$info.extmetadata.LicenseUrl.value
        $source=[string]$info.descriptionurl
        if ($credit -and (!$author -or !$source -or $licenseUrl -notmatch '^https?://creativecommons\.org/licenses/')) { continue }
        $url=$info.thumburl
        if (!$url) { $url=$info.url }
        $imageUri=$null
        if (![uri]::TryCreate($url,[UriKind]::Absolute,[ref]$imageUri) -or $imageUri.Scheme -ne 'https' -or
            $imageUri.Host -notin 'upload.wikimedia.org','thumb.wikimedia.org') { continue }
        $title=($page.title -replace '^File:' -replace '\.(jpe?g|png)$').Replace('_',' ')
        [pscustomobject]@{Title=$title;Url=$imageUri.AbsoluteUri;Source=$source;License=$license;Author=$author;LicenseUrl=$licenseUrl;RequiresCredit=$credit}
    })
    $script:AgoraPhotoSearchCache[$key]=@{Items=$items;Until=[DateTimeOffset]::UtcNow.AddMinutes(30)}
    $items
}

function Get-AgoraExactInternetPhoto([string]$Name,$Candidates) {
    if ([regex]::Matches($Name,'\p{L}+').Count -lt 2) { return }
    $key=Get-CatalogNameKey $Name
    $matches=@($Candidates | Where-Object { !$_.RequiresCredit -and (Get-CatalogNameKey $_.Title) -eq $key })
    if ($matches.Count -eq 1) { $matches[0] }
}

function Get-AgoraInternetPhotoContent($Candidate) {
    $uri=[uri]$Candidate.Url
    $provider=switch($uri.Host){
        'upload.wikimedia.org' {'Wikimedia'}
        'thumb.wikimedia.org' {'Wikimedia'}
        'images.openfoodfacts.org' {'FoodFacts'}
    }
    if ($uri.Scheme -ne 'https' -or !$provider) { throw 'El servidor de la imagen no es compatible.' }
    $path=Join-Path ([IO.Path]::GetTempPath()) "agora-photo-$([guid]::NewGuid().ToString('N')).img"
    try {
        Invoke-AgoraPhotoRequest $provider {
            Invoke-WebRequest -Uri $uri.AbsoluteUri -UseBasicParsing -MaximumRedirection 0 -OutFile $path -UserAgent 'GestorCatalogoAgora/1.0 (Wikimedia Commons product photos)' -TimeoutSec 10 -ErrorAction Stop
        }
        if ([IO.FileInfo]::new($path).Length -gt 8MB) { throw 'La foto supera el tamaño admitido.' }
        Get-CatalogPhotoBytes $path
    } finally { if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) } }
}

function Save-AgoraInternetPhoto($ConnectionString,$Destination,[int]$ProductId,[string]$Name,$Candidate,[string]$Content,[switch]$Replace) {
    if (!$Content) { $Content=Get-AgoraInternetPhotoContent $Candidate }
    $request=New-ServiceXml 'buttonPhoto' @{id=$ProductId;replace=[int][bool]$Replace}
    $request.DocumentElement.InnerText=$Content
    $history=Start-AgoraHistory $Destination 'Foto de botón del producto' $Name @{Origen=$Candidate.Source;Licencia=$Candidate.License;Autor=$Candidate.Author;EnlaceLicencia=$Candidate.LicenseUrl;Cambio='Redimensionada para TPV';Reemplazar=[bool]$Replace}
    $count=Invoke-AgoraXmlSql $ConnectionString 'MantenimientoAgora.sql' $request.OuterXml
    Complete-AgoraHistory $history @{FormatosActualizados=$count}
    $count
}

function Add-AgoraAutomaticInternetPhoto($ConnectionString,$Destination,[int]$ProductId,[string]$Name) {
    if ([regex]::Matches($Name,'\p{L}+').Count -lt 2) { return 'Foto pendiente de elegir' }
    try {
        $candidate=Get-AgoraExactInternetPhoto $Name @(Find-AgoraInternetPhotos $Name)
        if (!$candidate) { return 'Foto pendiente de elegir' }
        $count=Save-AgoraInternetPhoto $ConnectionString $Destination $ProductId $Name $candidate
        if ($count) { 'Foto de TPV guardada' } else { 'Imagen de TPV conservada' }
    } catch { "Foto pendiente · $($_.Exception.GetBaseException().Message)" }
}

function Get-AgoraInternetPhotoQueries([string]$Name) {
    $plain=$Name.Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}',''
    $translated=$plain -replace '\blimon\b','lemon' -replace '\bnaranja\b','orange' -replace '\bmelocoton\b','peach'
    @($Name,$plain,$translated) | Select-Object -Unique
}

function Find-AgoraFoodFactsPhotos([string]$Name) {
    $nameText=$Name.Trim()
    $key="FoodFacts:$nameText"
    $cached=$script:AgoraPhotoSearchCache[$key]
    if ($cached -and $cached.Until -gt [DateTimeOffset]::UtcNow) { $cached.Items; return }
    $fields='code,product_name,product_name_es,product_name_en,brands,quantity,image_front_small_url,image_front_url'
    if ($nameText -match '^\d{8,14}$') {
        $uri="https://world.openfoodfacts.org/api/v2/product/${nameText}.json?fields=$fields"
    } else {
        $query=[uri]::EscapeDataString($nameText)
        $uri="https://world.openfoodfacts.org/cgi/search.pl?action=process&search_simple=1&json=1&page_size=12&fields=$fields&search_terms=$query"
    }
    $response=Invoke-AgoraPhotoRequest 'FoodFacts' {
        Invoke-RestMethod -Uri $uri -UserAgent 'GestorCatalogoAgora/1.0 (desktop product photo lookup)' -TimeoutSec 10 -ErrorAction Stop
    }
    $products=if($response.product){@($response.product)}else{@($response.products)}
    $items=@(foreach($product in @($products | Where-Object {$_})){
        if ([string]$product.code -notmatch '^\d{8,14}$') { continue }
        $url=$product.image_front_small_url
        if (!$url) { $url=$product.image_front_url }
        $imageUri=$null
        if (![uri]::TryCreate($url,[UriKind]::Absolute,[ref]$imageUri) -or $imageUri.Scheme -ne 'https' -or
            $imageUri.Host -ne 'images.openfoodfacts.org' -or $imageUri.AbsolutePath -notmatch '\.jpe?g$') { continue }
        $productName=@($product.product_name_es,$product.product_name,$product.product_name_en,$product.brands | Where-Object {$_}) | Select-Object -First 1
        $title=@($productName,$product.quantity,$product.code | Where-Object {$_}) -join ' · '
        [pscustomobject]@{
            Title=$title;Url=$imageUri.AbsoluteUri;Source="https://world.openfoodfacts.org/product/$($product.code)"
            License='CC BY-SA 3.0';Author='Colaboradores de Open Food Facts'
            LicenseUrl='https://creativecommons.org/licenses/by-sa/3.0/';RequiresCredit=$true
        }
    })
    $script:AgoraPhotoSearchCache[$key]=@{Items=$items;Until=[DateTimeOffset]::UtcNow.AddMinutes(30)}
    $items
}

function Find-AgoraPhotoAlternatives([string]$Query,[string]$Provider) {
    $errors=@()
    if ($Provider -ne 'Open Food Facts' -and $Query -notmatch '^\d{8,14}$') {
        try {
            foreach($term in @(Get-AgoraInternetPhotoQueries $Query)){
                $candidates=@(Find-AgoraInternetPhotos $term)
                if($candidates.Count){$candidates;return}
            }
        }catch{$errors+=$_.Exception.GetBaseException().Message}
    }
    if ($Provider -ne 'Wikimedia Commons') {
        try {
            $candidates=@(Find-AgoraFoodFactsPhotos $Query)
            if($candidates.Count){$candidates;return}
        }catch{$errors+=$_.Exception.GetBaseException().Message}
    }
    if ($errors.Count) { throw ($errors -join ' · ') }
}

function Show-AgoraInternetPhotoBatch($Owner,$ConnectionString,$Destination,$Products) {
    $selected=@(Select-AgoraOpsRows $Owner 'Marca los productos para buscar fotos' $Products -MarkAll)
    if (!$selected.Count) { return }
    $dialog=New-CatalogDialog $Owner 'Fotos de productos por lotes' $Destination
    try {
        $table=New-CatalogGrid
        $table.SetBounds(24,104,660,421)
        $table.Anchor='Top, Bottom, Left, Right'
        [void]$table.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
        $table.Columns[0].HeaderText='Usar'
        $table.Columns[0].FillWeight=38
        foreach($heading in 'Producto','Foto propuesta','Estado'){
            $table.Columns[$table.Columns.Add('',$heading)].ReadOnly=$true
        }
        $picture=[Windows.Forms.PictureBox]::new()
        $picture.SetBounds(700,104,298,305)
        $picture.Anchor='Top, Right'
        $picture.SizeMode='Zoom'
        $picture.BackColor=[Drawing.Color]::White
        $credit=[Windows.Forms.Label]::new()
        $credit.SetBounds(700,421,298,102)
        $credit.Anchor='Top, Right'
        $details=@{Image=$null;Stream=$null;Credit=''}
        $copy=New-CatalogAction 'Copiar crédito' 700 529 154
        $copy.Anchor='Bottom, Right'
        $copy.Enabled=$false
        $copy.Add_Click({if($details.Credit){[Windows.Forms.Clipboard]::SetText($details.Credit)}})
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(24,534,660,47)
        $hint.Anchor='Bottom, Left, Right'
        $hint.Text='Las coincidencias dudosas requieren una vista previa. Se conservan las imágenes existentes.'
        $search=New-CatalogAction 'Buscar pendientes' 24 587 175
        $pick=New-CatalogAction 'Elegir o ver foto…' 209 587 175
        $save=New-CatalogAction 'Importar marcadas' 802 587 196 -Primary
        $search.Anchor=$pick.Anchor='Bottom, Left'
        $save.Anchor='Bottom, Right'
        $setCandidate={
            param($row,$candidate,[bool]$confirmed)
            $row.Tag.Candidate=$candidate
            $row.Tag.Content=''
            $row.Cells[0].ReadOnly=!$confirmed
            $row.Cells[0].Value=$confirmed
            $row.Cells[2].Value=if($candidate){$candidate.Title}else{''}
            $row.Cells[3].Value=if($confirmed){'Lista para importar'}elseif($candidate){'Revisar foto'}else{'Sin coincidencia'}
        }
        foreach($product in $selected){
            $idx=$table.Rows.Add(@($false,$product.Name,'','Pendiente de búsqueda'))
            $table.Rows[$idx].Cells[0].ReadOnly=$true
            $table.Rows[$idx].Tag=@{Product=$product;Candidate=$null;Candidates=@();Content='';Saved=$false}
        }
        $search.Add_Click({
            $dialog.UseWaitCursor=$true
            try{
                foreach($row in @($table.Rows | Where-Object {!$_.Tag.Saved -and !$_.Tag.Candidate})){
                    $name=$row.Tag.Product.Name
                    $hint.Text="Buscando fotos de $name"
                    $hint.Refresh()
                    try{
                        $row.Tag.Candidates=@(Find-AgoraPhotoAlternatives $name 'Buscar en ambas fuentes')
                        $exact=Get-AgoraExactInternetPhoto $name $row.Tag.Candidates
                        $candidate=if($exact){$exact}elseif($row.Tag.Candidates.Count){$row.Tag.Candidates[0]}
                        & $setCandidate $row $candidate ([bool]$exact)
                    }catch{
                        $row.Cells[3].Value=$_.Exception.GetBaseException().Message
                        $row.Cells[3].ToolTipText=[string]$row.Cells[3].Value
                        if([string]$row.Cells[3].Value -match 'pausado'){break}
                    }
                }
                $hint.Text='Selecciona una fila y pulsa «Elegir o ver foto» para revisar alternativas o buscar por código de barras.'
            }finally{$dialog.UseWaitCursor=$false}
        })
        $pick.Add_Click({
            $row=$table.CurrentRow
            if(!$row -or $row.Tag.Saved){return}
            try{
                $choices=@($row.Tag.Candidates)
                $labels=@(for($i=0;$i -lt $choices.Count;$i++){"$($i+1). $($choices[$i].Title) · $($choices[$i].License)"})
                $manual='Buscar por nombre o código…'
                $choice=Select-AgoraUserProfile $dialog @($labels+@($manual)) "Foto de $($row.Tag.Product.Name)"
                if(!$choice){return}
                if($choice -eq $manual){
                    $query=[Microsoft.VisualBasic.Interaction]::InputBox('Marca, nombre o código de barras.','Buscar foto',$row.Tag.Product.Name).Trim()
                    if(!$query){return}
                    $row.Tag.Candidates=@(Find-AgoraPhotoAlternatives $query 'Buscar en ambas fuentes')
                    if(!$row.Tag.Candidates.Count){throw 'No se encontraron fotos para esa búsqueda.'}
                    $hint.Text='Hay nuevas opciones. Pulsa «Elegir o ver foto» para seleccionar una.'
                    return
                }
                $candidate=$choices[[array]::IndexOf($labels,$choice)]
                $content=Get-AgoraInternetPhotoContent $candidate
                $stream=[IO.MemoryStream]::new([Convert]::FromBase64String($content))
                try{$image=[Drawing.Image]::FromStream($stream)}catch{$stream.Dispose();throw}
                if($details.Image){$details.Image.Dispose();$details.Stream.Dispose()}
                $details.Image=$image
                $details.Stream=$stream
                $picture.Image=$image
                $credit.Text="$($candidate.Title)`r`n$($candidate.Author) · $($candidate.License)"
                $details.Credit="$($candidate.Title) · $($candidate.Author) · $($candidate.License) · $($candidate.LicenseUrl) · $($candidate.Source) · Redimensionada para TPV."
                $copy.Enabled=$true
                $picture.Refresh()
                $credit.Refresh()
                if([Windows.Forms.MessageBox]::Show($dialog,"¿Usar esta foto para $($row.Tag.Product.Name)?",'Confirmar correspondencia','YesNo','Question','Button2') -eq 'Yes'){
                    & $setCandidate $row $candidate $true
                    $row.Tag.Content=$content
                }
            }catch{$hint.Text=$_.Exception.GetBaseException().Message}
        })
        $save.Add_Click({
            if(!$table.EndEdit()){return}
            $marked=@($table.Rows | Where-Object {$_.Cells[0].Value -and !$_.Tag.Saved -and $_.Tag.Candidate})
            if(!$marked.Count){$hint.Text='Marca al menos una foto confirmada.';return}
            $message="¿Importar $($marked.Count) fotos en $Destination?"
            if(@($marked | Where-Object {$_.Tag.Candidate.RequiresCredit}).Count){
                $message+="`r`nEl historial conservará el crédito. Inclúyelo cuando muestres estas imágenes al público."
            }
            if([Windows.Forms.MessageBox]::Show($dialog,$message,'Importar fotos','YesNo','Question','Button2') -ne 'Yes'){return}
            $saved=0
            $kept=0
            $dialog.UseWaitCursor=$true
            try{
                foreach($row in $marked){
                    try{
                        $product=$row.Tag.Product
                        $count=Save-AgoraInternetPhoto $ConnectionString $Destination $product.Id $product.Name $row.Tag.Candidate $row.Tag.Content
                        $row.Tag.Saved=$true
                        $row.Cells[0].Value=$false
                        $row.Cells[0].ReadOnly=$true
                        if($count){$saved++;$row.Cells[3].Value='Importada en Ágora'}
                        else{$kept++;$row.Cells[3].Value='Imagen existente conservada'}
                    }catch{
                        $row.Cells[3].Value=$_.Exception.GetBaseException().Message
                        $row.Cells[3].ToolTipText=[string]$row.Cells[3].Value
                        if([string]$row.Cells[3].Value -match 'pausado'){break}
                    }
                    $table.Refresh()
                }
                $hint.Text="$saved imágenes importadas · $kept conservadas · $($marked.Count-$saved-$kept) pendientes."
            }finally{$dialog.UseWaitCursor=$false}
        })
        $dialog.MinimumSize=$dialog.Size
        $dialog.Controls.AddRange(@($table,$picture,$credit,$copy,$hint,$search,$pick,$save))
        $dialog.Add_Shown({$search.PerformClick()})
        [void]$dialog.ShowDialog($Owner)
    } finally {
        if($details.Image){$details.Image.Dispose();$details.Stream.Dispose()}
        $dialog.Dispose()
    }
}

function Show-AgoraInternetPhotoPicker($Owner,$ConnectionString,$Destination,$Product) {
    $provider=Select-AgoraUserProfile $Owner @('Buscar en ambas fuentes','Open Food Facts','Wikimedia Commons','Elegir archivo local') 'Origen de la foto'
    if (!$provider) { return }
    if ($provider -ne 'Elegir archivo local') {
        $query=[Microsoft.VisualBasic.Interaction]::InputBox('Escribe la marca y el sabor, o un código de barras para Open Food Facts.','Buscar foto en Internet',$Product.Name).Trim()
        if (!$query) { return }
        try { $candidates=@(Find-AgoraPhotoAlternatives $query $provider) }
        catch {
            if ([Windows.Forms.MessageBox]::Show($Owner,"$($_.Exception.GetBaseException().Message)`r`n¿Elegir una foto local?",'Buscar foto','YesNo','Question','Button2') -ne 'Yes'){return}
            $provider='Elegir archivo local'
        }
        if ($provider -ne 'Elegir archivo local' -and !$candidates.Count) {
            if ([Windows.Forms.MessageBox]::Show($Owner,'No se encontraron fotos reutilizables. ¿Elegir una foto local?','Buscar foto','YesNo','Question','Button2') -ne 'Yes'){return}
            $provider='Elegir archivo local'
        }
    }
    if ($provider -eq 'Elegir archivo local') {
        $picker=[Windows.Forms.OpenFileDialog]::new()
        try {
            $picker.Filter='Fotos|*.jpg;*.jpeg;*.png;*.bmp'
            if ($picker.ShowDialog($Owner) -ne 'OK'){return}
            $content=Get-CatalogPhotoBytes $picker.FileName
            $candidate=@{Source=[IO.Path]::GetFileName($picker.FileName);License='Archivo local';RequiresCredit=$false}
        } finally {$picker.Dispose()}
    } else {
        $choices=@(for ($i=0;$i -lt $candidates.Count;$i++) { "$($i+1). $($candidates[$i].Title) · $($candidates[$i].License)" })
        $choice=Select-AgoraUserProfile $Owner $choices 'Elige una foto para revisar'
        if (!$choice) { return }
        $candidate=$candidates[[array]::IndexOf($choices,$choice)]
        $content=Get-AgoraInternetPhotoContent $candidate
    }
    $stream=[IO.MemoryStream]::new([Convert]::FromBase64String($content))
    $dialog=New-CatalogDialog $Owner 'Revisar foto del producto' "$Destination · $($Product.Name) · $($candidate.License)"
    try {
        $image=[Drawing.Image]::FromStream($stream)
        try {
            $picture=[Windows.Forms.PictureBox]::new()
            $picture.SetBounds(24,104,974,436)
            $picture.Anchor='Top, Bottom, Left, Right'
            $picture.SizeMode='Zoom'
            $picture.Image=$image
            $replaceBox=[Windows.Forms.CheckBox]::new()
            $replaceBox.Text='Reemplazar las imágenes existentes'
            $replaceBox.SetBounds(24,560,390,36)
            $replaceBox.Anchor='Bottom, Left'
            $save=New-CatalogAction 'Guardar en Ágora' 807 560 191 -Primary
            $save.Anchor='Bottom, Right'
            $save.DialogResult='OK'
            $dialog.Controls.AddRange(@($picture,$replaceBox,$save))
            if ($candidate.RequiresCredit) {
                $creditText="$($candidate.Title) — $($candidate.Author) · $($candidate.License) · $($candidate.LicenseUrl) · $($candidate.Source) · Redimensionada para TPV."
                $picture.Height-=45
                $creditLabel=[Windows.Forms.Label]::new()
                $creditLabel.SetBounds(24,507,974,44)
                $creditLabel.Text="Crédito de la foto · $($candidate.Author) · $($candidate.License)"
                $creditButton=New-CatalogAction 'Copiar crédito' 450 560 165
                $creditButton.Add_Click({[Windows.Forms.Clipboard]::SetText($creditText)})
                $save.Add_Click({
                    if ([Windows.Forms.MessageBox]::Show($dialog,'Conserva este crédito junto a la imagen cuando la compartas o muestres al público. ¿Guardar la foto?','Crédito de la imagen','YesNo','Question','Button2') -ne 'Yes'){
                        $dialog.DialogResult='None'
                    }
                })
                $dialog.Controls.AddRange(@($creditLabel,$creditButton))
            }
            if ($dialog.ShowDialog($Owner) -eq 'OK') {
                $count=Save-AgoraInternetPhoto $ConnectionString $Destination $Product.Id $Product.Name $candidate $content -Replace:$replaceBox.Checked
                if ($count) { "Foto guardada en $count formatos." } else { 'Ágora ya tiene imagen en los formatos de ese producto.' }
            }
        } finally { $image.Dispose() }
    } finally { $dialog.Dispose(); $stream.Dispose() }
}
