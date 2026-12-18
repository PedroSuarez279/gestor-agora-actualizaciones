function Read-AgoraMenuSource([string]$Path) {
    $ext=[IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($ext -in '.docx','.xlsx') {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip=[IO.Compression.ZipFile]::OpenRead($Path)
        try { if ($ext -eq '.docx') { Read-WordRows $zip } else { Read-ExcelRows $zip } }
        finally { $zip.Dispose() }
    } elseif ($ext -in '.txt','.csv') {
        foreach($row in ([IO.File]::ReadAllLines($Path))){
            [pscustomobject]@{Cells=@($row -split '[;\t]')}
        }
    } else { Read-VisualRows $Path -RawCells -MenuLayout }
}

function ConvertFrom-AgoraMenuPageLayout($Rows,$Decoder,$Engine,[int]$Width,[int]$Height) {
    $anchors=@($(foreach($row in $Rows){
        $words=@($row.Words | Sort-Object {$_.BoundingRect.X})
        for($i=0;$i -lt $words.Count-1;$i++){
            if($words[$i].Text -notmatch '^(?:opci[oó]n|men[uú])$' -or $words[$i+1].Text -notmatch '^\d{1,2}$'){continue}
            $first=$words[$i].BoundingRect
            $last=$words[$i+1].BoundingRect
            if($last.X-$first.Right -gt 3*$first.Height){continue}
            [pscustomobject]@{Name="$($words[$i].Text) $($words[$i+1].Text)";X=($first.X+$last.Right)/2;Bottom=$last.Bottom;Y=$row.Middle}
        }
    }) | Sort-Object X)
    if($anchors.Count -lt 2 -or @($anchors | Group-Object Y).Count -ne 1){return}
    $title=@($Rows | Where-Object {$_.Middle -lt $anchors[0].Bottom} | ForEach-Object {
        ($_.Words | Sort-Object {$_.BoundingRect.X}).Text -join ' '
    } | Where-Object {$_ -match '^men[uú]s\b'} | Select-Object -First 1)
    for($i=0;$i -lt $anchors.Count;$i++){
        $anchor=$anchors[$i]
        $left=if($i){($anchors[$i-1].X+$anchor.X)/2}else{[Math]::Max(0,$anchor.X-($anchors[1].X-$anchor.X)/2)}
        $right=if($i+1 -lt $anchors.Count){($anchor.X+$anchors[$i+1].X)/2}else{[Math]::Min($Width,$anchor.X+($anchor.X-$anchors[$i-1].X)/2)}
        $lines=@(foreach($row in $Rows){
            if($row.Middle -le $anchor.Bottom){continue}
            $words=@($row.Words | Where-Object {
                $x=$_.BoundingRect.X+$_.BoundingRect.Width/2
                $x -ge $left -and $x -lt $right
            } | Sort-Object {$_.BoundingRect.X})
            if($words.Count){
                [pscustomobject]@{Text=$words.Text -join ' ';Y=$row.Middle;Height=$words[0].BoundingRect.Height;Top=$words[0].BoundingRect.Y}
            }
        })
        $name=if($title.Count){"$($title[0]) - $($anchor.Name)"}else{$anchor.Name}
        $result=[Collections.Generic.List[string]]::new()
        $result.Add("MENÚ $($name -replace '^men[uú]s?\s+','')")
        $person=$lines | Where-Object Text -match '^por persona$' | Select-Object -First 1
        $printedPrice=$lines | Where-Object {
            (!$person -or $_.Y -lt $person.Y) -and $_.Text -match '^\d+(?:[.,]\d{1,2})?\s*€$'
        } | Select-Object -First 1
        if(!$printedPrice -and $person -and $person.Top -gt $anchor.Bottom){
            $bounds=[Windows.Graphics.Imaging.BitmapBounds, Windows.Graphics.Imaging, ContentType=WindowsRuntime]::new()
            $bounds.X=[uint32]$left
            $bounds.Width=[uint32]($right-$left-1)
            $prices=@(foreach($padding in 0.3,2.7){
                $bounds.Y=[uint32][Math]::Max(0,$anchor.Bottom-$padding*$person.Height)
                $bounds.Height=[uint32]([Math]::Min($Height,$person.Top+1.6*$person.Height)-$bounds.Y)
                (Read-OcrLines $Decoder $Engine -MenuBounds $bounds) -split '\r?\n' |
                    Where-Object {$_ -match '^\s*\d+(?:[.,]\d{1,2})?\s*[€cC]\s*$'} |
                    ForEach-Object {$_.Trim() -replace '\s*[€cC]$',' €'}
            })
            $prices=@($prices | Select-Object -Unique)
            if($prices.Count -eq 1){$result.Add($prices[0])}
        }
        $previous=$null
        $inSection=$false
        $note=''
        $continued=$false
        foreach($line in $lines){
            $value=$line.Text.Trim()
            if($value -match '^suplemento\b|\btradici[oó]n con personalidad\b|^el caminante$'){break}
            if($value -match '^bebida incluida:\s*(?<note>.+)$'){
                $note=$Matches.note
                $result.Add('BEBIDAS')
                $result.Add('(POR PERSONA)')
                $inSection=$false
                $previous=$null
                continue
            }
            if($note){
                $note+=" $value"
                if($value.EndsWith('.')){
                    if($note -match '\bentre\s+(?<drinks>.+)'){
                        foreach($drink in ($Matches.drinks.TrimEnd('.') -split ',\s*|\s+o\s+')){$result.Add($drink)}
                    }
                    $note=''
                }
                continue
            }
            if($value -match '^(?<section>entrantes?\s+al\s+centro|platos?\s+principal(?:es)?|postres?|primer(?:os| plato))(?:\s*[•·:-]?\s+(?<note>a elegir.*))?$'){
                $result.Add($Matches.section + $(if($Matches.note){" ($($Matches.note))"}))
                $inSection=$true
                $previous=$null
                continue
            }
            if($value -match '^o$'){ $previous=$null; continue }
            if(!$inSection -and $value -notmatch '^\d+(?:[.,]\d{1,2})?\s*€$'){continue}
            if($inSection -and $previous -and (!$continued -or $value -cmatch '^\p{Ll}') -and
                ($line.Y-$previous.Y) -le 1.9*[Math]::Max($line.Height,$previous.Height)){
                $result[$result.Count-1]+=" $value"
                $continued=$true
            }else{
                $result.Add($value)
                $continued=$false
            }
            $previous=$line
        }
        [pscustomobject]@{MenuLines=$result.ToArray()}
    }
}

function Get-AgoraMenuSectionQuantity([string]$Section,[string]$Note) {
    if($Section -match '^bebidas?\b' -and "$Section $Note" -match '\bilimitad[oa]s?\b|\bsin l[ií]mite\b'){
        return '999'
    }
    '1'
}

function ConvertFrom-AgoraMenuSource($Rows,[string]$FallbackName) {
    $sections=[Collections.Generic.List[object]]::new()
    $section=$null
    $name=''
    $amounts=[Collections.Generic.List[string]]::new()
    foreach($row in $Rows){
        $cells=if($row.PSObject.Properties['Cells']){$row.Cells}else{@($row)}
        $text=(($cells -join ' ').Trim().TrimStart('-','•','·','–') -replace '\s+',' ').Trim().Trim('"')
        if(!$text){continue}
        if($text -match '^men[uú](?:\s|$)'){
            if($sections.Count){throw 'El archivo contiene más de un menú. Importa una foto o documento por menú.'}
            $title=$text
            if($text -match '^(?<title>.+?)\s+(?<amount>\d{1,6}(?:[.,]\d{1,2})?)\s*(?:€|eur)(?:\s+por persona)?$'){
                $title=$Matches.title.TrimEnd(' ','-','–',':')
                $amounts.Add((Convert-ServicePrice $Matches.amount))
            }
            if(!$name){$name=$title.ToUpperInvariant()}
            continue
        }
        if($text -match '^(?:precio(?: del men[uú])?\s*[:=]?\s*)?(?<amount>\d{1,6}(?:[.,]\d{1,2})?)\s*(?:€|eur|c)(?:\s+(?:por persona|iva incluido))?$'){
            $amounts.Add((Convert-ServicePrice $Matches.amount))
            continue
        }
        if($text -match '^(?:info(?:rmaci[oó]n)?\b|reservas?\b|iva\b|tel[eé]fono\b|[+]?\d[\d ()-]{6,})' -or
            $text -match '^\(?\s*iva incluido'){continue}
        $headingText=($text -replace '\s*\([^)]*\)\s*$','').TrimEnd(':',' ')
        $inlineNote=''
        if($headingText -match '^(?<heading>bebidas?)\s+(?<note>ilimitad[oa]s?|sin l[ií]mite|por persona)$'){
            $headingText=$Matches.heading
            $inlineNote=$Matches.note
        }
        if($headingText -match '^(?:\p{L}\s+){3,}\p{L}$'){$headingText=$headingText -replace '\s+',''}
        $known=$headingText -match '^(?:entrantes?(?:\s+al\s+centro)?|primer(?:os?|\s+platos?)|segund(?:os?|o\s+platos?)|tercer(?:os?|\s+platos?)|platos?\s+principal(?:es)?|principales|postres?|bebidas?|aperitivos?|guarniciones?|ensaladas?|carnes?|pescados?|arroces?|sopas?|tapas?|para\s+compartir|caf[eé]s?(?:\s+e\s+infusiones)?)$'
        if($known -or ($text.EndsWith(':') -and $headingText -match '^\p{L}' -and $headingText.Length -le 55) -or
            ($row.HeadingLevel -gt 0 -and $headingText.Length -le 55 -and $name)){
            $suffix=if($text -match '\((?<note>[^)]+)\)$'){$Matches.note}else{$inlineNote}
            $section=[pscustomobject]@{Name=$headingText.ToUpperInvariant();Quantity=(Get-AgoraMenuSectionQuantity $headingText $suffix);Note=[string]$suffix;Dishes=[Collections.Generic.List[string]]::new()}
            $sections.Add($section)
            continue
        }
        if(!$section){continue}
        if($text -match '^\(.*\)$|^(?:a\s+(?:elegir|compartir)|elegir|incluye)\b' -or
            ($section.Name -match '^bebidas?\b' -and $text -match '^(?:ilimitad[oa]s?|sin l[ií]mite|por persona)$')){
            $section.Note=$text.Trim('(',')')
            $section.Quantity=Get-AgoraMenuSectionQuantity $section.Name $section.Note
            continue
        }
        if($text -notmatch '\p{L}' -or $text.Length -lt 3){continue}
        $dish=($text -replace '\s*\+?\s*\d+(?:[.,]\d{1,2})?\s*€\s*$','').Trim().ToUpperInvariant()
        if($dish -and $dish -notin $section.Dishes){$section.Dishes.Add($dish)}
    }
    $found=@($sections | Where-Object {$_.Dishes.Count})
    if(!$found.Count){throw 'No se detectaron grupos de platos. Usa encabezados como «Primeros», «Segundos» o «Postres» y un plato por línea.'}
    $distinct=@($amounts | Sort-Object -Unique)
    [pscustomobject]@{
        Name=if($name){$name}else{$FallbackName.ToUpperInvariant()}
        Price=if($distinct.Count -eq 1){$distinct[0].Replace('.',',')}else{''}
        Sections=$found
    }
}

function Get-AgoraMenuDishTokens([string]$Name) {
    $nameKey=$Name.Normalize([Text.NormalizationForm]::FormD).ToLowerInvariant() -replace '\p{Mn}',''
    @([regex]::Matches($nameKey,'[\p{L}\p{N}]+') | ForEach-Object Value | Where-Object {$_ -notin 'de','del','la','el','con','a','al','y','las','los','en','su'} | Sort-Object -Unique)
}

function Get-AgoraMenuDishEditDistance([string]$First,[string]$Second) {
    $previous=[int[]](0..$Second.Length)
    $current=[int[]]::new($Second.Length+1)
    for($i=1;$i -le $First.Length;$i++){
        $current[0]=$i
        for($j=1;$j -le $Second.Length;$j++){
            $cost=[int]($First[$i-1] -cne $Second[$j-1])
            $current[$j]=[Math]::Min([Math]::Min($previous[$j]+1,$current[$j-1]+1),$previous[$j-1]+$cost)
        }
        $swap=$previous
        $previous=$current
        $current=$swap
    }
    $previous[$Second.Length]
}

function Get-AgoraMenuDishMatches([string]$Name,$Products) {
    $key=Get-CatalogNameKey $Name
    $tokens=@(Get-AgoraMenuDishTokens $Name)
    if(!$key){return}
    foreach($product in $Products){
        if($product.Key -eq $key){
            [pscustomobject]@{Product=$product;Score=2}
            continue
        }
        if($tokens.Count -lt 2 -or $product.Tokens.Count -lt 2){continue}
        $common=@($tokens | Where-Object {$_ -in $product.Tokens}).Count
        $union=$tokens.Count+$product.Tokens.Count-$common
        if($common -ge 2 -and ($common -eq $tokens.Count -or $common -eq $product.Tokens.Count -or $common/$union -ge 0.65)){
            [pscustomobject]@{Product=$product;Score=($common/$union)}
        }elseif($common -ge 1 -and $key.Length -ge 10 -and [Math]::Abs($key.Length-$product.Key.Length) -le 2){
            $distance=Get-AgoraMenuDishEditDistance $key $product.Key
            if($distance -le 2){[pscustomobject]@{Product=$product;Score=(1-$distance/[double][Math]::Max($key.Length,$product.Key.Length))}}
        }
    }
}

function Get-AgoraMenuGenericDrinkLinks([string]$Name,$Products) {
    $key=Get-CatalogNameKey $Name
    $category=switch -Regex ($key){
        '^cervezas?$' {'cervezas'}
        '^refrescos?$' {'refrescos'}
        '^aguas?$' {'aguas'}
        '^vino(?:tinto|blanco)(?:delacasa)?$' {'vinos'}
    }
    if(!$category){return}
    foreach($product in $Products){
        if(!$product.Sellable -or $category -notin $product.CategoryKeys){continue}
        if($category -eq 'vinos'){
            $type=if($key -match 'tinto'){'tinto'}else{'blanco'}
            if($type -notin $product.Tokens -or 'casa' -notin $product.Tokens){continue}
        }
        $product
    }
}

function New-AgoraMenuImportRequest($Menu,$Sections,$Dishes) {
    $Menu.Groups=@(foreach($section in $Sections){
        if(!$section.Use){continue}
        $count=0
        if(![int]::TryParse([string]$section.Quantity,[ref]$count) -or $count -lt 1){
            throw "Indica cuántos platos se pueden elegir en «$($section.Name)»."
        }
        $title=([string]$section.Name).Trim().ToUpperInvariant()
        if(!$title -or $title.Length -gt 70){throw 'Cada sección necesita un nombre de hasta 70 caracteres.'}
        @{Name=$title;Qty=$count;PrepId=$section.PrepId;SourceIndex=$section.Index}
    })
    if(!$Menu.Groups.Count){throw 'Marca al menos una sección del menú.'}
    $duplicate=@($Menu.Groups | Group-Object {$_.Name} | Where-Object Count -gt 1 | ForEach-Object Name)
    if($duplicate.Count){throw "Secciones repetidas: $($duplicate -join ', '). Cambia su nombre o desmarca la fila que sobra."}
    $request=New-AgoraMenuRequest $Menu
    $nodes=@($request.SelectNodes('/menu/group'))
    for($i=0;$i -lt $Menu.Groups.Count;$i++){
        $group=$Menu.Groups[$i]
        $entries=@($Dishes | Where-Object {$_.Use -and $_.Section -eq $group.SourceIndex})
        if(!$entries.Count){throw "Marca al menos un plato para «$($group.Name)»."}
        foreach($entry in $entries){
            if($entry.NeedsChoice -and !$entry.Links.Count){throw "Vincula «$($entry.Name)» con un producto de Ágora o desmarca esa fila."}
            if($entry.Name.Length -gt 120){throw "El nombre «$($entry.Name)» supera 120 caracteres."}
            if($entry.Links.Count){
                foreach($link in $entry.Links){[void](Add-AgoraOpsElement $request dish @{name=$entry.Name;id=$link.Id} $nodes[$i])}
            }else{[void](Add-AgoraOpsElement $request dish @{name=$entry.Name} $nodes[$i])}
        }
    }
    $request
}

function Read-AgoraMenuDishCatalog($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
SELECT p.Id,p.Name,CAST(CASE WHEN p.Type=N'P' AND EXISTS(
 SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1)
 THEN 1 ELSE 0 END AS bit) AS Sellable,
 (SELECT c.Name FROM dbo.ProductCategory pc JOIN dbo.Category c ON c.Id=pc.CategoryId AND c.DeletionDate IS NULL
  WHERE pc.ProductId=p.Id FOR JSON PATH) AS Categories
FROM dbo.Product p WHERE p.DeletionDate IS NULL ORDER BY p.Name,p.Id FOR JSON PATH;
'@ | ForEach-Object{
        [pscustomobject]@{Id=$_.Id;Name=$_.Name;Sellable=$_.Sellable;Key=(Get-CatalogNameKey $_.Name)
            Tokens=@(Get-AgoraMenuDishTokens $_.Name);CategoryKeys=@($_.Categories | ForEach-Object {Get-CatalogNameKey $_.Name})}
    }
}

function New-AgoraAutomaticMenuRequest($Source,$Lookup,$Products) {
    if(!([string]$Source.Price).Trim()){throw 'No se pudo identificar un precio único en el documento. El menú queda pendiente.'}
    $tax=$Lookup.Taxes | Where-Object { [decimal]$_.VatRate -eq 0.1 } | Select-Object -First 1
    if(!$tax -or !$Lookup.Tariffs.Count){throw 'Falta el impuesto reducido o una tarifa activa en Ágora. El menú queda pendiente.'}
    $sections=@(for($i=0;$i -lt $Source.Sections.Count;$i++){
        $section=$Source.Sections[$i]
        $orderName=switch -Regex ($section.Name){
            '^(entrante|primer|aperitivo)' {'PRIMEROS';break}
            '^(segundo|principales|platos? principal)' {'SEGUNDOS';break}
            '^postre' {'POSTRES';break}
            '^bebida' {'BEBIDAS';break}
        }
        $order=$Lookup.Orders | Where-Object Name -eq $orderName | Select-Object -First 1
        @{Use=$true;Index=$i;Name=$section.Name;Quantity=$section.Quantity;PrepId=$order.Id}
    })
    $dishes=@(foreach($section in $sections){
        foreach($dish in $Source.Sections[$section.Index].Dishes){
            $ranked=@(Get-AgoraMenuDishMatches $dish $Products | Sort-Object Score -Descending)
            $links=@()
            if($ranked.Count -and $ranked[0].Score -eq 2){
                if(@($ranked | Where-Object Score -eq 2).Count -ne 1 -or !$ranked[0].Product.Sellable){
                    throw "«$dish» coincide con varios artículos o con un artículo no vendible. El menú queda pendiente."
                }
                $links=@($ranked[0].Product)
            }else{
                $links=@(Get-AgoraMenuGenericDrinkLinks $dish $Products)
                if(!$links.Count -and $ranked.Count){
                    if(!$ranked[0].Product.Sellable -or ($ranked.Count -gt 1 -and $ranked[0].Score-$ranked[1].Score -lt 0.08)){
                        throw "No se pudo elegir un producto único para «$dish». El menú queda pendiente."
                    }
                    $links=@($ranked[0].Product)
                }
            }
            @{Use=$true;Section=$section.Index;Name=$dish;Links=$links;NeedsChoice=$false}
        }
    })
    $data=@{Id=0;Name=$Source.Name;VatId=$tax.Id;Sell=$true;Direct=$false;Barcodes=@();Color='0xFFBACDE2';
        Categories=@()
        Description=($Source.Sections | Where-Object Note | ForEach-Object {"$($_.Name) · $($_.Note)"}) -join [Environment]::NewLine
        Prices=@(foreach($rate in $Lookup.Tariffs){@{Id=$rate.Id;Amount=$Source.Price}})}
    New-AgoraMenuImportRequest $data $sections $dishes
}

function Show-AgoraMenuImportReview($Owner,$ConnectionString,$Lookup,[string]$Path,$Source,$Products) {
    $products=if ($null -ne $Products) { $Products } else { @(Read-AgoraMenuDishCatalog $ConnectionString) }
    $sellable=@($products | Where-Object Sellable)
    $dialog=New-CatalogDialog $Owner 'Importar menú de foto o documento' ([IO.Path]::GetFileName($Path))
    try {
        $sourcePane=New-CatalogSourcePane $dialog $Path
        $name=[Windows.Forms.TextBox]::new()
        $name.SetBounds(392,103,450,27)
        $name.AccessibleName='Nombre del menú'
        $name.Text=$Source.Name
        $name.MaxLength=120
        $price=[Windows.Forms.TextBox]::new()
        $price.SetBounds(853,103,145,27)
        $price.AccessibleName='Precio del menú'
        $price.Text=$Source.Price
        $vat=[Windows.Forms.ComboBox]::new()
        $vat.SetBounds(392,139,220,27)
        $vat.DropDownStyle='DropDownList'
        $vat.AccessibleName='Impuesto del menú'
        New-AgoraMenuCombo $vat $Lookup.Taxes 0
        $placement=[Windows.Forms.Label]::new()
        $placement.SetBounds(622,139,376,27)
        $placement.Text='En el TPV: MENÚS'
        $groups=New-CatalogGrid
        $groups.SetBounds(392,176,606,155)
        $groups.Anchor='Top, Left, Right'
        [void]$groups.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
        $groups.Columns[0].HeaderText='Usar'
        $groups.Columns[0].FillWeight=38
        foreach($heading in 'Sección','N.º platos','Indicación del documento'){[void]$groups.Columns.Add('',$heading)}
        $groups.Columns[3].ReadOnly=$true
        $dishes=New-CatalogGrid
        $dishes.SetBounds(392,342,606,205)
        [void]$dishes.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
        $dishes.Columns[0].HeaderText='Usar'
        $dishes.Columns[0].FillWeight=35
        foreach($heading in 'Plato del documento','Sección','Destino en Ágora'){
            $dishes.Columns[$dishes.Columns.Add('',$heading)].ReadOnly=$true
        }
        $dishes.Columns[1].ReadOnly=$false
        $classify={
            param($row)
            $dish=([string]$row.Cells[1].Value).Trim().ToUpperInvariant()
            $candidates=@(Get-AgoraMenuDishMatches $dish $products | Sort-Object Score -Descending)
            $exact=@($candidates | Where-Object Score -eq 2)
            $link=if($exact.Count -eq 1 -and $exact[0].Product.Sellable){$exact[0].Product}
            $options=@(if(!$link -and !$exact.Count){Get-AgoraMenuGenericDrinkLinks $dish $sellable})
            $needsChoice=!$link -and ($candidates.Count -or $dish -match '^(?:cervezas?|refrescos?|aguas?|vino\s+(?:tinto|blanco)(?:\s+de\s+la\s+casa)?)$')
            $row.Cells[3].Value=if($link){"Usar $($link.Name)"}elseif($options.Count){"Usar $($options.Count) bebidas de Ágora"}elseif($candidates.Count){"Revisar · $($candidates[0].Product.Name)"}elseif($needsChoice){'Elegir productos concretos'}else{'Crear plato'}
            $row.Tag.Name=$dish
            $row.Tag.Links=if($link){@($link)}else{$options}
            $row.Cells[3].ToolTipText=$row.Tag.Links.Name -join ', '
            $row.Tag.NeedsChoice=[bool]$needsChoice
            $row.Tag.Matches=$candidates
        }
        $addDishRow={
            param([int]$index,[string]$title,[string]$dish)
            $i=$dishes.Rows.Add(@($true,$dish,$title,''))
            $dishes.Rows[$i].Tag=@{Section=$index;Name=$dish;Links=@();NeedsChoice=$false;Matches=@()}
            & $classify $dishes.Rows[$i]
        }
        $dishes.Add_CellEndEdit({
            param($sender,$eventArgs)
            if($eventArgs.ColumnIndex -eq 1 -and $eventArgs.RowIndex -ge 0){& $classify $sender.Rows[$eventArgs.RowIndex]}
        })
        for($index=0;$index -lt $Source.Sections.Count;$index++){
            $section=$Source.Sections[$index]
            $i=$groups.Rows.Add(@($true,$section.Name,[string]$section.Quantity,$section.Note))
            $groups.Rows[$i].Tag=$index
            foreach($dish in $section.Dishes){& $addDishRow $index $section.Name $dish}
        }
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(24,552,974,37)
        $hint.Anchor='Bottom, Left, Right'
        $hint.Text='Arriba eliges las secciones. Abajo, revisa «Destino en Ágora». Usa «Vincular plato» en las filas pendientes.'
        Set-CatalogStatusStyle $hint
        $linkButton=New-CatalogAction 'Vincular plato…' 24 591 172
        $linkButton.Anchor='Bottom, Left'
        $newSection=New-CatalogAction 'Añadir sección…' 206 591 166
        $newDish=New-CatalogAction 'Añadir plato…' 382 591 166
        $newSection.Anchor=$newDish.Anchor='Bottom, Left'
        $newSection.Add_Click({
            $title=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre de la sección.','Añadir sección').Trim().ToUpperInvariant()
            if(!$title){return}
            $i=$groups.Rows.Add(@($true,$title,'1',''))
            $groups.Rows[$i].Tag=$i
            $groups.CurrentCell=$groups.Rows[$i].Cells[1]
        })
        $newDish.Add_Click({
            $groupRow=$groups.CurrentRow
            if(!$groupRow){return}
            $dish=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre del plato.','Añadir plato').Trim().ToUpperInvariant()
            if($dish){& $addDishRow $groupRow.Tag ([string]$groupRow.Cells[1].Value) $dish}
        })
        $linkButton.Add_Click({
            $row=$dishes.CurrentRow
            if(!$row){return}
            $preferred=@(@($row.Tag.Links)+@($row.Tag.Matches | Where-Object {$_.Product.Sellable} | ForEach-Object Product) | Where-Object {$_} | Sort-Object Id -Unique)
            $ordered=@($preferred)+@($sellable | Where-Object {$_.Id -notin $preferred.Id})
            $chosen=@(Select-AgoraOpsRows $dialog "Platos de Ágora para «$($row.Tag.Name)»" $ordered -MarkAll)
            if($chosen.Count){
                $row.Tag.Links=$chosen
                $row.Cells[0].Value=$true
                $row.Cells[3].Value='Usar '+($chosen.Name -join ', ')
                $row.Cells[3].ToolTipText=$chosen.Name -join ', '
            }
        })
        $save=New-CatalogAction $(if ($null -ne $Products) {'Confirmar esta opción'}else{'Importar menú en Ágora'}) 771 591 227 -Primary
        $save.Anchor='Bottom, Right'
        $result=@{Request=$null}
        $save.Add_Click({
            try{
                if(!$groups.EndEdit() -or !$dishes.EndEdit()){return}
                if(!$vat.SelectedItem){throw 'Selecciona el impuesto de venta.'}
                if(!$price.Text.Trim()){throw 'Confirma el precio del menú antes de importar.'}
                $amount=Convert-ServicePrice $price.Text
                $sections=@(foreach($row in $groups.Rows){
                    $title=[string]$row.Cells[1].Value
                    $orderName=switch -Regex ($title){
                        '^(entrante|primer|aperitivo)' {'PRIMEROS';break}
                        '^(segundo|principales|platos? principal)' {'SEGUNDOS';break}
                        '^postre' {'POSTRES';break}
                        '^bebida' {'BEBIDAS';break}
                    }
                    $order=$Lookup.Orders | Where-Object Name -eq $orderName | Select-Object -First 1
                    @{Use=[bool]$row.Cells[0].Value;Index=$row.Tag;Name=$title;Quantity=[string]$row.Cells[2].Value;PrepId=$order.Id}
                })
                $entries=@(foreach($row in $dishes.Rows){
                    @{Use=[bool]$row.Cells[0].Value;Section=$row.Tag.Section;Name=$row.Tag.Name;Links=$row.Tag.Links;NeedsChoice=$row.Tag.NeedsChoice}
                })
                $description=($Source.Sections | Where-Object Note | ForEach-Object {"$($_.Name) · $($_.Note)"}) -join [Environment]::NewLine
                $data=@{Id=0;Name=$name.Text;VatId=$vat.SelectedItem.Id;Sell=$true;Direct=$false;
                    Categories=@();Barcodes=@();Color='0xFFBACDE2';Description=$description
                    Prices=@(foreach($rate in $Lookup.Tariffs){@{Id=$rate.Id;Amount=$amount}})}
                $result.Request=New-AgoraMenuImportRequest $data $sections $entries
                $dialog.DialogResult='OK'
            }catch{$hint.Text=$_.Exception.GetBaseException().Message}
        })
        $dialog.MinimumSize=$dialog.Size
        $dialog.Controls.AddRange(@($sourcePane,$name,$price,$vat,$placement,$groups,$dishes,$hint,$linkButton,$newSection,$newDish,$save))
        if($dialog.ShowDialog($Owner) -eq 'OK'){$result.Request}
    }finally{$dialog.Dispose()}
}

function Show-AgoraMenuDocumentReview($Owner,$ConnectionString,$Lookup,[string]$Path,$Sources) {
    $products=@(Read-AgoraMenuDishCatalog $ConnectionString)
    $dialog=New-CatalogDialog $Owner 'Revisar menús del documento' ([IO.Path]::GetFileName($Path))
    try {
        $preview=New-CatalogSourcePane $dialog $Path
        $title=[Windows.Forms.Label]::new()
        $title.Text="$($Sources.Count) opciones detectadas"
        $title.SetBounds(394,104,604,28)
        $title.Font=[Drawing.Font]::new('Segoe UI Semibold',14)
        $cards=[Windows.Forms.FlowLayoutPanel]::new()
        $cards.SetBounds(394,140,604,412)
        $cards.Anchor='Top, Bottom, Left, Right'
        $cards.AutoScroll=$true
        $cards.FlowDirection='TopDown'
        $cards.WrapContents=$false
        $cards.BackColor=$white
        $cards.Padding=[Windows.Forms.Padding]::new(10)
        $submit=New-CatalogAction 'Importar opciones revisadas' 730 584 268 -Primary
        $submit.Anchor='Bottom, Right'
        $submit.Enabled=$false
        $submit.DialogResult='OK'
        $hint=[Windows.Forms.Label]::new()
        $hint.Text='Abre cada opción para revisar los platos y su destino en Ágora.'
        $hint.SetBounds(24,574,692,47)
        $hint.Anchor='Bottom, Left, Right'
        Set-CatalogStatusStyle $hint
        foreach ($source in $Sources) {
            $card=New-CatalogAction $source.Name 0 0 554
            $card.Height=72
            $card.Margin=[Windows.Forms.Padding]::new(6)
            $card.TextAlign='MiddleLeft'
            $card.Padding=[Windows.Forms.Padding]::new(12,0,9,0)
            $card.Tag=@{Source=$source;Request=$null}
            $priceLabel=if ($source.Price) { "$($source.Price) €" } else { 'Precio pendiente' }
            $card.Text="$($source.Name)`n$priceLabel · $($source.Sections.Count) secciones"
            $card.Add_Click({
                param($sender,$eventArgs)
                try {
                    if ($sender.Tag.Request) {
                        $remove=[Windows.Forms.MessageBox]::Show($dialog,'¿Quieres volver a revisar esta opción? Se sustituirá la revisión anterior solo si confirmas la nueva.','Revisar opción','YesNo','Question','Button2')
                        if ($remove -ne 'Yes') { return }
                    }
                    $request=Show-AgoraMenuImportReview $dialog $ConnectionString $Lookup $Path $sender.Tag.Source -Products $products
                    if (!$request) { return }
                    $sender.Tag.Request=$request
                    $reviewedName=$request.DocumentElement.GetAttribute('name')
                    $sender.Text="$reviewedName`nRevisada · lista para importar"
                    $count=@($cards.Controls | Where-Object {$_.Tag.Request}).Count
                    $submit.Text="Importar $count de $($Sources.Count) opciones"
                    $submit.Enabled=$true
                } catch { $hint.Text=$_.Exception.GetBaseException().Message }
            })
            $cards.Controls.Add($card)
        }
        $dialog.MinimumSize=$dialog.Size
        $dialog.Controls.AddRange(@($preview,$title,$cards,$hint,$submit))
        if ($dialog.ShowDialog($Owner) -eq 'OK') {
            foreach ($card in $cards.Controls) { if ($card.Tag.Request) { $card.Tag.Request } }
        }
    } finally { $dialog.Dispose() }
}

function Select-AgoraMenuDocument($Owner,$ConnectionString,$Lookup,[switch]$Automatic) {
    $picker=[Windows.Forms.OpenFileDialog]::new()
    try {
        $picker.Title='Selecciona una foto o documento del menú'
        $picker.Filter='Fotos y documentos|*.jpg;*.jpeg;*.png;*.bmp;*.tif;*.tiff;*.pdf;*.docx;*.xlsx;*.csv;*.txt'
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        $path=$picker.FileName
        $rows=@(Read-AgoraMenuSource $path)
        $fallback=[IO.Path]::GetFileNameWithoutExtension($path)
        $layouts=@($rows | Where-Object MenuLines)
        $sources=@(if($layouts.Count){
            foreach($layout in $layouts){ConvertFrom-AgoraMenuSource $layout.MenuLines $fallback}
        }else{ConvertFrom-AgoraMenuSource $rows $fallback})
        if (!$Automatic -and $sources.Count -gt 1) {
            Show-AgoraMenuDocumentReview $Owner $ConnectionString $Lookup $path $sources
            return
        }
        if($Automatic){$products=@(Read-AgoraMenuDishCatalog $ConnectionString)}
        foreach($source in $sources){
            if($Automatic){New-AgoraAutomaticMenuRequest $source $Lookup $products}
            else{Show-AgoraMenuImportReview $Owner $ConnectionString $Lookup $path $source}
        }
    }finally{$picker.Dispose()}
}
