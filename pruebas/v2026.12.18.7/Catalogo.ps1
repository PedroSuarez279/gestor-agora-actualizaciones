function Read-PackageXml($Package, $Path) {
    $entry = $Package.GetEntry($Path)
    if (!$entry) { return }
    $stream = $entry.Open()
    try {
        $xml = New-Object System.Xml.XmlDocument
        $xml.XmlResolver = $null
        $xml.Load($stream)
        return ,$xml
    } finally { $stream.Dispose() }
}

function Get-CatalogDocumentHash([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    try {
        $algorithm = [Security.Cryptography.SHA256]::Create()
        try { [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-','') }
        finally { $algorithm.Dispose() }
    } finally { $stream.Dispose() }
}

function Read-WordRows($Package) {
    $document = Read-PackageXml $Package 'word/document.xml'
    if (!$document) { throw 'El archivo no contiene un documento Word válido.' }
    foreach ($node in $document.SelectNodes("//*[local-name()='body']/*")) {
        if ($node.LocalName -eq 'tbl') {
            foreach ($row in $node.SelectNodes("./*[local-name()='tr']")) {
                $cells = foreach ($cell in $row.SelectNodes("./*[local-name()='tc']")) {
                    $cell.InnerText
                }
                ,@($cells)
            }
        } elseif ($node.LocalName -eq 'p') {
            if (!$node.InnerText.Trim()) { continue }
            $attributes = $node.SelectNodes("./*[local-name()='pPr']/*/@*[local-name()='val']")
            $level = 0
            foreach ($attribute in $attributes) {
                if ($attribute.OwnerElement.LocalName -eq 'outlineLvl' -and $attribute.Value -match '^[0-8]$') {
                    $level = 1 + [int]$attribute.Value
                    break
                }
                if ($attribute.OwnerElement.LocalName -eq 'pStyle' -and $attribute.Value -match '^(?:Heading|T[ií]tulo)([1-9])$') {
                    $level = [int]$Matches[1]
                }
            }
            [PSCustomObject]@{ Cells = @($node.InnerText); HeadingLevel = $level }
        }
    }
}

function Read-ExcelRows($Package) {
    $shared = Read-PackageXml $Package 'xl/sharedStrings.xml'
    $strings = if ($shared) { @($shared.DocumentElement.ChildNodes | ForEach-Object {
        ($_.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]") | ForEach-Object InnerText) -join ''
    }) }
    $workbook = Read-PackageXml $Package 'xl/workbook.xml'
    $links = Read-PackageXml $Package 'xl/_rels/workbook.xml.rels'
    if (!$workbook -or !$links) { throw 'El archivo no contiene un libro Excel válido.' }
    foreach ($sheet in $workbook.SelectNodes("//*[local-name()='sheet']")) {
        $id = $sheet.Attributes | Where-Object { $_.LocalName -eq 'id' } | Select-Object -First 1
        $link = $links.DocumentElement.ChildNodes | Where-Object { $_.Id -eq $id.Value -and $_.Type -like '*/worksheet' -and $_.TargetMode -ne 'External' } | Select-Object -First 1
        if (!$link) { continue }
        $target = [Uri]::new([Uri]'https://package.invalid/xl/workbook.xml', [string]$link.Target)
        if ($target.Host -ne 'package.invalid') { continue }
        $xml = Read-PackageXml $Package $target.AbsolutePath.TrimStart('/')
        ,@()
        foreach ($row in $xml.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
            $cells = New-Object 'System.Collections.Generic.List[string]'
            foreach ($cell in $row.ChildNodes) {
                if ($cell.LocalName -ne 'c') { continue }
                $column = 0
                foreach ($letter in ($cell.r -replace '\d').ToCharArray()) {
                    $column = $column * 26 + [int]$letter - [int][char]'A' + 1
                }
                while ($column -gt ($cells.Count + 1)) { $cells.Add('') }
                $value = $cell.SelectSingleNode("./*[local-name()='v']")
                switch ($cell.t) {
                    's' { $cells.Add($strings[[int]$value.InnerText]) }
                    'inlineStr' { $cells.Add(($cell.SelectSingleNode("./*[local-name()='is']")).InnerText) }
                    default { $cells.Add([string]$value.InnerText) }
                }
            }
            ,$cells.ToArray()
        }
    }
}

function Wait-WindowsOperation($Operation, [type]$ResultType) {
    $task = if ($ResultType) {
        $script:windowsAsyncResult.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    } else {
        $script:windowsAsyncAction.Invoke($null, @($Operation))
    }
    if ($ResultType) { $task.GetAwaiter().GetResult() }
    else { [void]$task.GetAwaiter().GetResult() }
}

$menuNotePattern = '\s*\(\s*(?:ok|todo ok|recomienda\b[^()]*|precio|(?:modificar|revisar|actualizar)\s+precios?)\s*\)\s*$'
$menuPricePattern = '(?:\s*(?:\.{2,}\s*)?\d+(?:[,.]\d{1,2})?(?:\s*/{1,2}\s*\d+(?:[,.]\d{1,2})?)+|\s+(?:\.{2,}\s*)?\d+(?:[,.]\d{1,2})?)\s*(?:€|EUR)?\s*$'
$portionListSuffix = '\s*\(?(?<counts>[1-9]\d{0,2}(?:\s*/\s*[1-9]\d{0,2})+)\s*(?:uds\.?|unidades)\)?\s*$'
$saleFormatLabels = [ordered]@{
    'Tapa' = 'tapas?'
    'Media ración' = 'medias?\s+raci[oó]n(?:es)?|1/2\s*raci[oó]n'
    'Media' = 'medias?'
    'Ración' = 'raci[oó]n(?:es)?'
    'Entera' = 'enteras?'
    'Unidad' = 'unidad(?:es)?|unid\.?'
    'Chupito' = '(?:por\s+)?chupitos?'
    'Copa' = '(?:por\s+)?copas?'
    'Botella' = '(?:por\s+)?botellas?'
    'Por peso' = 'por peso|por kilo|precio\s*/\s*kg|kg'
}
$saleFormatPattern = (($saleFormatLabels.Values -join '|') + '|[1-9]\d{0,2}\s*(?:uds\.?|unidades?)')
$labeledPricePattern = "(?<![\p{L}\d])(?<format>${saleFormatPattern})\s*(?:[:=–-]\s*)?(?<price>\d+(?:[,.]\d{1,2})?)\s*(?:€|EUR)?"

function Get-SaleFormat($Label) {
    if ($Label -match '^(?<quantity>[1-9]\d{0,2})\s*(?:uds\.?|unidad(?:es)?)$') {
        if ($Matches.quantity -eq '1') { return 'Unidad' }
        return "$($Matches.quantity) unidades"
    }
    foreach ($format in $saleFormatLabels.Keys) {
        if ($Label -match ('^(?:' + $saleFormatLabels[$format] + ')$')) { return $format }
    }
}

function Get-MenuPriceText($Text) {
    $Text -replace $menuNotePattern, '' -replace '(?<=\d)\s*[E€]\s*\.?\s*(?=/{1,2}|$)', ' €' -replace '(?<=\d|€)\s*/{1,2}\s*\.?\s*$', ''
}

function Get-SalePrices($Text, $Format, [switch]$PriceCell) {
    $text = Get-MenuPriceText $Text
    if ($PriceCell) { $text=$text -replace '^\s*\+\s*','' }
    if ($text -match $portionListSuffix) {
        $counts=@($Matches.counts -split '\s*/\s*')
        $before=$text -replace $portionListSuffix,''
        if ($before -match '(?<prices>\d+[,.]\d{2}(?:\s*/\s*\d+[,.]\d{2})+)\s*(?:€)?$') {
            $values=@($Matches.prices -split '\s*/\s*')
            if ($counts.Count -eq $values.Count) {
                for ($i=0;$i -lt $counts.Count;$i++) {
                    [pscustomobject]@{Formato=(Get-SaleFormat "$($counts[$i]) unidades");Precio=$values[$i].Replace('.',',')}
                }
                return
            }
        }
    }
    $labeled = [regex]::Matches($text, $labeledPricePattern, 'IgnoreCase')
    if ($labeled.Count) {
        foreach ($entry in $labeled) {
            [PSCustomObject]@{
                Formato = Get-SaleFormat $entry.Groups['format'].Value
                Precio = $entry.Groups['price'].Value.Replace('.', ',')
            }
        }
        return
    }
    $priceText = if ($PriceCell -and $text.Trim() -match '^\d+(?:[,.]\d{1,2})?(?:\s*/{1,2}\s*\d+(?:[,.]\d{1,2})?)*\s*(?:€|EUR)?$') {
        $text
    } else {
        [regex]::Match($text, $menuPricePattern, 'IgnoreCase').Value
    }
    foreach ($entry in [regex]::Matches($priceText, '\d+(?:[,.]\d{1,2})?')) {
        [PSCustomObject]@{ Formato = $Format; Precio = $entry.Value.Replace('.', ',') }
    }
}

function Remove-MenuPrices($Text) {
    $text = (Get-MenuPriceText $Text) -replace $portionListSuffix,''
    $text = $text -replace "(?<=[\p{L})])\s+\d+\s+(?=(?:$($saleFormatLabels['Unidad']))\s+\d)", ' '
    $labeledSuffix = "(?:\s*(?:[/,;|–-]+\s*)?(?:${labeledPricePattern}))+\s*$"
    ($text -replace $labeledSuffix, '' -replace $menuPricePattern, '').Trim()
}

function Test-BeverageCategory($Labels) {
    foreach ($label in $Labels) {
        if ($label -match '^\s*(?:carta\s+de\s+)?(?:bebidas?|vinos?|generosos|espumosos|blancos|tintos|rosados|cavas?|cervezas?|refrescos?|zumos?|c[oó]cteles|caf[eé]s?|infusiones|destilados|licores|vermut(?:s|es)?)(?:\s|$)') { return $true }
    }
    return $false
}

function Get-DefaultBeverageFormats([string]$Name) {
    switch -Regex ($Name.Trim()) {
        '^batidos?$' { 'CHOCOLATE'; 'VAINILLA'; 'FRESA'; break }
        '^caf[eé]s?$' {
            'SOLO'; 'CORTADO'; 'CON LECHE'; 'MANCHADO'; 'AMERICANO'; 'DOBLE'; 'CAPUCHINO'; 'BOMBÓN'; 'CARAJILLO'
            'DESCAFEINADO SOLO'; 'DESCAFEINADO CORTADO'; 'DESCAFEINADO CON LECHE'; 'DESCAFEINADO MANCHADO'; 'DESCAFEINADO DE SOBRE'
            break
        }
        '^infusiones?$' { 'MANZANILLA'; 'TILA'; 'MENTA POLEO'; 'TÉ NEGRO'; 'TÉ VERDE'; 'TÉ ROJO'; 'ROOIBOS'; break }
        '^refrescos?(?:\s+(?:pequeñ[oa]s?|grandes?))?$' {
            'COCA-COLA'; 'COCA-COLA ZERO'; 'COCA-COLA ZERO ZERO'; 'FANTA NARANJA'; 'FANTA LIMÓN'; '7UP'
            'SPRITE'; 'AQUARIUS LIMÓN'; 'AQUARIUS NARANJA'; 'TÉ FRÍO'; 'TÓNICA'; 'GINGER ALE'; break
        }
    }
}

function Get-DefaultBeveragePrices([string]$Name, $Prices) {
    $formats = @(Get-DefaultBeverageFormats $Name)
    if (!$formats.Count) { return }
    $amounts = @($Prices | Where-Object { $_ })
    $common = @($amounts | Where-Object { !$_.Formato -or $_.Formato -in 'Plato único','Unidad','Copa' })
    $default = if ($common.Count -eq 1) { [string]$common[0].Precio }
    $explicitLabels = @($amounts | ForEach-Object Formato | Where-Object { $_ -and $_ -notin @('Plato único','Unidad','Por definir') -and $_ -notin $saleFormatLabels.Keys })
    foreach ($format in @($formats + $explicitLabels | Select-Object -Unique)) {
        $explicit = $amounts | Where-Object { $_.Formato -eq $format } | Select-Object -First 1
        [pscustomobject]@{ Formato=$format; Precio=if ($explicit) { [string]$explicit.Precio } else { [string]$default } }
    }
}

function Test-WineCategory($Labels) {
    foreach ($label in $Labels) {
        if ($label -match '^\s*(?:carta\s+de\s+)?(?:vinos?|generosos|espumosos|blancos|tintos|rosados|cavas?)(?:\s|$)') { return $true }
    }
    return $false
}

function Get-ReviewSalePrices($Prices, [switch]$Beverage, [switch]$Wine) {
    $amounts = @($Prices | Where-Object { $_ })
    $singleFormat = 'Plato único'
    if (!$amounts.Count) {
        [PSCustomObject]@{ Formato = $singleFormat; Precio = '' }
        return
    }
    $formats = if ($Beverage -or $Wine) {
        switch ($amounts.Count) {
            1 { if ($Wine) { 'Copa' } else { 'Plato único' } }
            2 { 'Copa'; 'Botella' }
        }
    } else {
        switch ($amounts.Count) {
            1 { 'Plato único' }
            2 { 'Tapa'; 'Ración' }
            3 { 'Tapa'; 'Media ración'; 'Ración' }
        }
    }
    $formats = @($formats | Where-Object { $_ })
    if ($amounts.Count -in 2, 3) {
        $amounts = @($amounts | Sort-Object { [decimal]::Parse($_.Precio.Replace(',', '.'), [Globalization.CultureInfo]::InvariantCulture) })
    }
    for ($index = 0; $index -lt $amounts.Count; $index++) {
        $amount = $amounts[$index]
        $format = if ($amount.Formato) { $amount.Formato }
            elseif ($index -lt $formats.Count -and $formats[$index] -notin $amounts.Formato) { $formats[$index] }
            else { 'Por definir' }
        [PSCustomObject]@{ Formato = $format; Precio = $amount.Precio }
    }
}

function ConvertFrom-OcrPrice([string]$Raw) {
    $number = $Raw.Trim() -replace '\s*(?:€|EUR|C)\s*$', ''
    if ($number -match '^(\d+)[,.\s]+(\d{2})$' -or $number -match '^(\d+)(\d{2})$') {
        return "$($Matches[1]),$($Matches[2])"
    }
}

function Read-OcrPriceTable($Lines) {
    $headerIndex = -1
    $breakfast = $false
    $retail = $false
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        $header = $Lines[$i].Cells -join ' '
        $breakfast = $header -match '\b(?:variedad|producto|tostadas?|nombre)\b.*\bmedia\b.*\bentera\b'
        $retail = $header -match '\bnombre\b.*\btienda\b.*\b(?:recomendad[oa]|pvp)\b'
        if ($breakfast -or $retail) { $headerIndex = $i; break }
    }
    if ($headerIndex -lt 0) { return }
    $price = '(?:\d{1,6}[,.]\s*\d{2}(?:\s*(?:€|EUR|C))?|\d{1,6}\s+\d{2}\s*(?:€|EUR|C)|\d{3,8}\s*(?:€|EUR|C))'
    $pattern = "^\s*(?<name>.+?)\s+(?<first>$price)\s*\|?\s+(?<second>$price)(?:\s+[j|])?\s*$"
    $result = @(for ($i = $headerIndex + 1; $i -lt $Lines.Count; $i++) {
        $line = $Lines[$i].Cells -join ' '
        if ($line -notmatch $pattern) { continue }
        $name = $Matches['name'].Trim(" ", "'")
        $left = ConvertFrom-OcrPrice $Matches['first']
        $right = ConvertFrom-OcrPrice $Matches['second']
        if (!$left -or !$right -or $name -notmatch '\p{L}') { continue }
        if ($breakfast) { ,@($name, $left, $right) }
        else {
            $name = $name -replace '(?<=\d)\s+K(?:\s+K\.)?(?=\s|$)', ' kg'
            ,@($name, $left, $right)
        }
    })
    if (!$result.Count) { return }
    ,@()
    if ($breakfast) {
        if (@($Lines | Select-Object -First $headerIndex | Where-Object { ($_.Cells -join ' ') -match '\bdesayunos?\b' }).Count) {
            ,@('Categoría: Desayunos')
        }
        ,@('Producto', 'Media', 'Entera')
    } else { ,@('Producto', 'Tienda', 'PVP recomendado') }
    foreach ($row in $result) { ,$row }
}

function Read-DrinkSections($Lines,$VisualRows) {
    $headings=@{
        VODKA='VODKAS';GIN='GINEBRAS';GINEBRAS='GINEBRAS';RON='RONES';WHISKY='WHISKYS'
        'TEQUILA Y MEZCAL'='TEQUILA Y MEZCAL';COGNAC='LICORES Y BRANDIS'
        'VINOS BLANCOS'='VINOS BLANCOS';'VINOS TINTOS'='VINOS TINTOS';ESPUMOSOS='ESPUMOSOS'
        LICORES='LICORES';TAPAS='TAPAS';BEBIDAS='BEBIDAS';CERVEZAS='CERVEZAS';REFRESCOS='REFRESCOS'
    }
    $title='^(?:c[oó]cteles?|cocktails?|cockteles?|cocteler[ií]a)(?:\s+.*)?$'
    $money='^\d{1,4}(?:[.,]\d{1,2})?\s*€?$'
    $priced=@($Lines | Where-Object {$_.Cells.Count -eq 2 -and $_.Cells[1] -match $money})
    if (!$priced.Count) {return}
    $sections=@($Lines | Where-Object {$_.Cells.Count -eq 1 -and $headings.ContainsKey($_.Cells[0])})
    $heading=@($Lines | Where-Object {$_.Cells.Count -eq 1 -and $_.Cells[0] -match $title})
    $drinkNames='\b(?:aperol spritz|mojito|margarita|daiquiri|negroni|sangr[ií]a|piña colada|moscow mule|caipiri[nñ]ha|gin fizz|espresso martini|bloody mary)\b'
    $known=@($priced | Where-Object {$_.Cells[0] -match $drinkNames})
    $recipes=@($Lines | Where-Object {$_.Cells.Count -eq 1 -and $_.Cells[0] -match ',.+,'})
    $infer=(!$heading.Count -and !$sections.Count -and $known.Count -ge 2 -and $recipes.Count -ge 2)
    if (!$infer -and !$heading.Count -and ($sections.Count -lt 2 -or $priced.Count -lt 4 -or $sections[0].Cells[0] -ne $Lines[0].Cells[0])) {return}
    $category=if ($infer) {'CÓCTELES'} else {''}
    $rows=[Collections.Generic.List[object]]::new()
    $sideNames=@()
    $sidePrices=@()
    $side=$false
    $last=$null
    foreach($line in $Lines){
        $cells=$line.Cells
        $name=$cells[0].Trim()
        if ($cells.Count -ge 3 -and $cells[1] -match $money -and ($side -or $name -match '^(malib[uú]|miura|baileys|st germain)$')){
            $side=$true
            $category='LICORES'
            if ($cells[2] -notmatch '^\('){$sideNames+=$cells[2]}
            if ($cells[-1] -match $money){$sidePrices+=$cells[-1]}
        } elseif ($cells.Count -eq 1) {
            if ($name -match $title) {$category='CÓCTELES';$last=$null;continue}
            if ($headings.ContainsKey($name)) {$category=$headings[$name];$last=$null;continue}
            if ($side -and $name -cmatch '^\p{Lu}[\p{Lu} ]+$') {$sideNames+=$name}
            if ($category -eq 'CÓCTELES' -and $last -and !$last[3] -and $name -match ',') {$last[3]=$name}
            continue
        }
        if (!$category -and $cells[1] -match $money) {return}
        if (!$category -or $cells[1] -notmatch $money) {continue}
        $parent= switch -Regex ($category) {
            '^(?:CÓCTELES|CERVEZAS|REFRESCOS)$' {'BEBIDAS'}
            '^(?:VINOS |ESPUMOSOS)' {'VINOS'}
            '^(?:TAPAS|BEBIDAS)$' {''}
            default {'COMBINADOS'}
        }
        $name=$name -replace '^C[IÍ]TRLCO$','CÍTRICO' -replace '^SIN ALCOHO.+NON ALCOHOL$','SIN ALCOHOL' -replace '^Donjuli01942$','Don Julio 1942'
        $last=@($name,$category,($cells[1] -replace '\s*€$',''),'',$parent)
        $rows.Add($last)
    }
    if ($side){
        foreach($r in $VisualRows){
            if($r.Words.Count -eq 1 -and $r.Words[0].Text -match $money){$sidePrices+=$r.Words[0].Text}
        }
        for($i=0;$i -lt $sideNames.Count;$i++){
            $amount=if($sideNames.Count -eq $sidePrices.Count){$sidePrices[$i]}else{''}
            $rows.Add(@(($sideNames[$i] -replace '0/0','%'),'TAPAS',$amount,'',''))
        }
    }
    if($rows.Count){
        ,@('Producto','Categoría','Precio','Ingredientes','Categoría padre')
        foreach($r in $rows){,$r}
    }
}

function Read-OcrSectionMenu($Lines) {
    $heading = '^(entrantes|platos principales|postres|bebidas|precios (?:de )?bebidas?)$'
    $sections = @($Lines | Where-Object { $_.Cells.Count -eq 1 -and $_.Cells[0] -match $heading })
    $priced = @($Lines | Where-Object { $_.Cells.Count -gt 1 -and $_.Cells[-1] -match '^\d{1,3}(?:\s*[,\x27\u2019]\s*\d{2})?(?:\s*[€t«])?$' })
    if (!$sections.Count -or $priced.Count -lt 4) { return }
    $garbledPrices = @($priced | Where-Object { $_.Cells[-1] -match '^\d{3}$' }).Count -gt 0
    $shortPrices = @($priced | ForEach-Object {
        if ($_.Cells[-1] -match '^(\d{1,2})(?:\s*[€t«])?$') { [int]$Matches[1] }
    } | Sort-Object)
    $outlierLimit = if ($garbledPrices -and $shortPrices.Count -ge 4) {
        3 * $shortPrices[[int][Math]::Floor(($shortPrices.Count - 1) / 2)]
    }
    ,@('Producto','Categoría','Precio','Ingredientes')
    $section = ''
    $pending = $null
    foreach ($line in $Lines) {
        $text = $line.Cells -join ' '
        if ($line.Cells.Count -eq 1 -and $text -match $heading) {
            if ($pending) { ,$pending; $pending = $null }
            $section = if ($text -match '^precios') { 'BEBIDAS' } else { $text }
            continue
        }
        if (!$section -or $text -match '^(?:consulte|algunos platos|temporada\b|ra[ií]ces\s*[-·:])') { continue }
        $last = $line.Cells[-1]
        $hasPrice = $line.Cells.Count -gt 1 -and $last -match '^\d{1,3}(?:\s*[,\x27\u2019]\s*\d{2})?(?:\s*[€t«])?$'
        if ($hasPrice -or ($text -cmatch '^\p{Lu}[\p{L}]+\s*' -and $line.Height -ge 14 -and $text -notmatch '[.,]$')) {
            if ($pending) { ,$pending }
            $nameCells = if ($hasPrice) { $line.Cells[0..($line.Cells.Count-2)] } else { $line.Cells }
            $price = if ($hasPrice -and $last -notmatch '^\d{3}$') { ($last -replace '\s*[t«]$','' -replace '[\x27\u2019]',',').Trim() } else { '' }
            if ($outlierLimit -and $price -match '^\d+$' -and [int]$price -gt $outlierLimit) { $price = '' }
            $pending = @(($nameCells -join ' '),$section,$price,'')
        } elseif ($pending) {
            if ($text -cmatch '^(?:con\s+|cremos[oa]s?\s+)' -and $text -notmatch '[.,]$' -and !$pending[3]) {
                $pending[0] += " $text"
            } else {
                $pending[3] = ($pending[3] + ' ' + $text).Trim()
            }
        }
    }
    if ($pending) { ,$pending }
}


function Get-CatalogInvoiceCategory([string]$Name) {
    $spirit = Get-SpiritSubcategory $Name ''
    if (!$spirit) {
        $spirit = switch -Regex ($Name) {
            '\bwhite\s+[\[l]abel\b|\bjack\s+daniel\b' { 'WHISKYS'; break }
            '\blegendario\b' { 'RONES'; break }
            '\b(?:an[ií]s|miura|limonch?elo|centenario)\b' { 'LICORES Y BRANDIS'; break }
        }
    }
    if ($spirit) { return @{ Category=$spirit; Parent='COMBINADOS' } }
    $category = switch -Regex ($Name) {
        '\b(?:cruzcampo|heineken|radler|cerveza|mahou|amstel)\b' { 'CERVEZAS'; break }
        '\b(?:coca\s*cola|fanta|sprite|pepsi|schweppes|nordic\s+mist|fuze|rbliss|ginger\s+ale|seven\s*up|7\s*up|casera|aquarius|monster|monter|red\s*bull|refresco|t[oó]nica)\b' { 'REFRESCOS'; break }
        '\b(?:agua|bezoya|aquadeus|aquabona|perrier|font\s+vella|lanjar[oó]n)\b' { 'AGUAS'; break }
        '\b(?:vino|oloroso|soldepe[nñ]as|tinto|vermut)\b' { 'VINOS'; break }
        '\b(?:batido|zumo|vivesoy|minute\s+maid)\b' { 'ZUMOS Y BATIDOS'; break }
        '\b(?:caf[eé]|descafeinado|c[aá]psula|infusi[oó]n|cola\s*cao)\b' { 'CAFÉS E INFUSIONES'; break }
    }
    if (!$category) { $category = Get-BeverageSubcategory $Name '' }
    if ($category) { return @{ Category=$category; Parent='BEBIDAS' } }
    $category = switch -Regex ($Name) {
        '^leche\b' { 'LÁCTEOS'; break }
        '^(?:picos|pan)\b' { 'PAN'; break }
        '^(?:az[uú]car|edulcorante|sal|harina|ajo|aceite)\b|\b(?:aceite|pat[eé])\b' { 'ALIMENTACIÓN'; break }
        '^(?:vaso[s]?|servilleta[s]?|envase[s]?|bolsa[s]?)\b' { 'SUMINISTROS'; break }
        default { Get-SuggestedCategory $Name }
    }
    @{ Category=$category; Parent='' }
}

function ConvertTo-CatalogInvoiceSoftDrinkName([string]$Name) {
    $label = $Name.Trim().ToUpperInvariant()
    switch -Regex ($label) {
        '^COCA[\s-]*COLA\b' {
            $variant = $label -replace '^COCA[\s-]*COLA\s*',''
            if ($variant -match '^(?:ZER(?:O)?\s+ZER(?:O)?|00|ZERO\s+SIN\s+CAFE[IÍ]NA)\b') { return 'COCACOLA ZERO ZERO' }
            if ($variant -match '^(?:SIN\s+CAFE[IÍ]NA|DECAFEINADA)\b') { return 'COCACOLA SIN CAFEÍNA' }
            if ($variant -match '^(?:ZER(?:O)?|0)\b') { return 'COCACOLA ZERO' }
            if ($variant -match '^LIGHT\b') { return 'COCACOLA LIGHT' }
            if (!$variant -or $variant -match '^(?:VR|VNR|PET|LATA|C/|PACK|\d)') { return 'COCACOLA' }
        }
        '^FANTA\s+NAR(?:ANJA)?\b' { return 'FANTA NARANJA' }
        '^FANTA\s+LIM(?:[ÓO]N)?\b' { return 'FANTA LIMÓN' }
        '^(?:REFRESCO\s+)?(?:7\s*UP|SEVEN(?:\s+UP)?)\b' { return '7UP' }
        '^SPRITE(?:\s+(?:VR|VNR|PET|LATA|PACK|C\d|\d)\S*)*$' { return 'SPRITE' }
        '^TON[IÍ]CA\s+SCHWEPPES\b' {
            if ($label -match '\b(?:ZERO|SIN AZ[ÚU]CAR)\b') { return 'TÓNICA SCHWEPPES ZERO' }
            return 'TÓNICA SCHWEPPES'
        }
        '^(?:LA\s+)?CASERA\s+BLANCA\b' { return 'CASERA BLANCA' }
        '^(?:LA\s+)?CASERA\s+LIM[ÓO]N\b' { return 'CASERA LIMÓN' }
        '^MONSTER\s+ENERGY(?=\s+(?:LATA|PACK|C\d|\d)|$)|^MONTER$' { return 'MONSTER' }
    }

    # Supplier packaging and volume codes follow the commercial name.
    $package = '(?:VNR|VR|PET|LATA)\s*\d*[A-Z]*\d*|C\d+|PACK[- ]?\d+|\d+\s*(?:C\.?C\.?|ML|CL|L)|NO\s+RET\.?|BIL\s+VOLTA'
    do {
        $prior = $label
        $label = ($label -replace "\s+(?:$package)$",'').TrimEnd(' ','.')
    } while ($label -ne $prior)
    $label -replace '^RBLISS\b','ROYAL BLISS' -replace '^FUZE\b(?!\s+TEA\b)','FUZE TEA' -replace '\bNAR$','NARANJA' -replace '\bLIM$','LIMÓN'
}

function ConvertTo-CatalogInvoiceProductName([string]$Name,[string]$Category) {
    $label = ($Name.Trim().ToUpperInvariant() -replace '\s+',' ').TrimEnd('.')
    if (!$Category) { $Category = (Get-CatalogInvoiceCategory $label).Category }
    if ($Category -eq 'REFRESCOS') { return ConvertTo-CatalogInvoiceSoftDrinkName $label }

    if ($Category -eq 'CERVEZAS') {
        $label = $label -replace '^CERVEZA\s+(?=\p{L})',''
        $label = $label -replace '\s+DE\s+BARRIL\b',' BARRIL'
        $label = $label -replace '\bBARRIL\s+\d+\s*(?:L(?:ITROS?)?)?\b','BARRIL'
        $label = $label -replace '\b(?:0[.,][0O]\s*%?|0[.,]O[X%])(?=\s|$)','0,0'
        $label = $label -replace '(?:^|\s)1/3(?=\s|$)',''
        $label = $label -replace '\s+1/5(?=\s|$)',' BOTELLÍN'
        $label = $label -replace '\s+BR(?=\s+(?:CAJA|\d)|$)',''
        $label = $label -replace '\bRADLER\s+LIMON\b','RADLER LIMÓN'
    } elseif ($Category -eq 'ZUMOS Y BATIDOS') {
        $label = $label -replace '\bJOVER\b','JUVER'
        $label = $label -replace '\bMELOCOTON\b','MELOCOTÓN'
        $label = $label -replace '\bMINUTE MAID PIN\b','MINUTE MAID PIÑA'
        $label = $label -replace '\bMINUTE MAID MEL\b','MINUTE MAID MELOCOTÓN'
        $label = $label -replace '\s+\d+\s*(?:C\.?C\.?|ML|CL)$',''
        $label = $label -replace '\s+CRISTAL(?:\s+\d+)?$',''
        $label = $label -replace '^((?:ZUMO|BATIDO)\b.+\p{L})\s+200$','$1'
    }

    $label = $label -replace '\bLIMONCHELO\b','LIMONCELLO' -replace '^CAFE\b','CAFÉ' -replace '^CAPSULA\b','CÁPSULA' -replace '^AZUCAR\b','AZÚCAR'
    $label = $label -replace '^PASCUAL VIVESOY SO$','VIVESOY SOJA' -replace '^AGUA BEZOYA VID\b','AGUA BEZOYA'
    $label = $label -replace '^VASO TERMICO\b','VASO TÉRMICO' -replace '\bCIFT BOX$','GIFT BOX'
    $label = $label -replace '^(JACK DANIELS|WHITE LABEL|JOHNNIE WALKER)\s+WHIS(?:K(?:EY|Y)?)?$','$1'
    $label = $label -replace '^BARCELO RON AÑEJO$','RON BARCELÓ AÑEJO' -replace '^BRUGAL RON\b','RON BRUGAL'
    $label = $label -replace '^RIVES GINEBRA\s+(?:1|I)L?$','GINEBRA RIVES' -replace '^(GINEBRA LARIOS)\s+1$','$1'
    $label = $label -replace '\s+(?:3L|3C)\s+GARRAFA$','' -replace '\s+GARRAFA\s+\d+\s*L$',''
    $packaging = 'BIL\s+VOLTA|NO\s+RET\.?|RET\.?|C/\s*\d+|PACK[- ]?\d+|\(?C\d+\)?|\d+\s*[X×]\s*\d+(?:[.,]\d+)?(?:\s*(?:ML|CL|L))?|\d+\s*(?:UND|UNIDS|UNIDADES)|(?:ESTUCHE\s+|SBRE\s+)?\d+\s*SOBRES?|CAJA\s+\d+\s*KG|\d+\s*BOT\.?|\(\d+\s*(?:UND|UNIDS|UNIDADES)\)'
    do {
        $old = $label
        $label = ($label -replace "\s+(?:$packaging)$",'').TrimEnd(' ','.')
        $label = ($label -replace '\s+(?:VNR|VR)\s*\d+[A-Z]*\d*$','').TrimEnd(' ','.')
        $label = ($label -replace '\s+CAJA$','').TrimEnd(' ','.')
    } while ($old -ne $label)

    if ($Category -eq 'CERVEZAS') {
        $label = $label -replace '\s+BARRIL$',' DE BARRIL'
    }
    if (!$label) { return $Name.Trim().ToUpperInvariant() }
    ($label -replace '\s+',' ').Trim()
}

function Read-CatalogInvoiceRows($VisualRows) {
    $isReceipt = $false
    $left = $null
    $right = $null
    $headingY = -1
    $headerDepth = 0
    $fallbackHeader = $false
    $lastProductY = 0
    foreach ($row in $VisualRows) {
        $wordTexts = @($row.Words | Sort-Object { $_.BoundingRect.X })
        $text = ($wordTexts.Text -join ' ')
        $desc = $wordTexts | Where-Object Text -match '^descri' | Select-Object -First 1
        $article = $wordTexts | Where-Object Text -match '^[aá]rt[ií]culos?\.?$' | Select-Object -First 1
        if (!$desc -and (!$article -or $text -notmatch '\b(?:uds|pvp|total)\b')) { continue }
        $headingY = $row.Middle
        $headerDepth = $row.Height
        $left = if ($desc) { $desc.BoundingRect.X } else { $article.BoundingRect.X }
        $isReceipt = !$desc
        break
    }
    if ($null -eq $left) {
        $fallbackHeader = $true
        $tableHeader = $VisualRows | Where-Object {
            ($_.Words.Text -join ' ') -match '\b(?:caja|uds)\b'
        } | Select-Object -First 1
        if (!$tableHeader) { return }
        $headingY = $tableHeader.Middle
        $headerDepth = $tableHeader.Height
        $starts = @(foreach ($row in $VisualRows) {
            if ($row.Middle -le $headingY -or $row.Middle -gt $headingY + 25*$headerDepth) { continue }
            $ordered = @($row.Words | Sort-Object { $_.BoundingRect.X })
            if ($ordered.Count -lt 2 -or $ordered[0].Text -notmatch '^\d{3,}$') { continue }
            $candidate = $ordered | Select-Object -Skip 1 | Where-Object { $_.Text -match '^\p{L}{2,}' } | Select-Object -First 1
            if ($candidate) { $candidate.BoundingRect.X }
        })
        if (!$starts.Count) { return }
        $left = ($starts | Measure-Object -Minimum).Minimum
    }
    foreach ($row in $VisualRows) {
        if ([Math]::Abs($row.Middle - $headingY) -gt 2.4 * $headerDepth) { continue }
        foreach ($word in $row.Words) {
            $x = $word.BoundingRect.X
            if ($x -gt ($left + 5 * $headerDepth) -and $word.Text -match '^(?:caja|uds|cantidad|pvp|precio|importe)\.?$' -and
                ($null -eq $right -or $x -lt $right)) { $right = $x }
        }
    }
    if ($null -eq $right) { return }
    $seen = @{}
    $detachedCodeY = $null
    foreach ($row in $VisualRows) {
        if ($row.Middle -le ($headingY + 0.6 * $headerDepth)) { continue }
        $ordered = @($row.Words | Sort-Object { $_.BoundingRect.X })
        $line = $ordered.Text -join ' '
        if ($line -match '\b(?:total\s+(?:bultos|eur|productos|bases)|base\s+imp|impuestos\s+incluidos|formas\s+de\s+pago|cuota\s+iva)\b') { break }
        $before = @($ordered | Where-Object { $_.BoundingRect.Right -le ($left - 0.3 * $headerDepth) })
        $items = @($ordered | Where-Object {
            $box = $_.BoundingRect
            ($box.X + $box.Width/2) -ge ($left - 0.5 * $headerDepth) -and
            ($box.X + $box.Width/2) -lt ($right - 0.15 * $headerDepth)
        })
        $hasCode = ($before.Text -join ' ') -match '\b\d{3,}\b'
        $description = ($items.Text -join ' ').Trim(' ', '.', '|', '-')
        if (!$items.Count -or $description -notmatch '\p{L}') {
            if ($hasCode) { $detachedCodeY = $row.Middle }
            continue
        }
        $hasDetachedCode = $null -ne $detachedCodeY -and ($row.Middle - $detachedCodeY) -le 1.4 * $headerDepth
        $detachedCodeY = $null
        if ($isReceipt) {
            $description = $description -replace '^\s*(?:\d+[,.]\s*\d{2}|[iIl1])\s+(?=\p{L})',''
        } elseif (!$hasCode -and !$hasDetachedCode -and
            !@($ordered | Where-Object { $_.BoundingRect.X -gt $right -and $_.Text -match '\d[,.]\s*\d{2,4}' }).Count) {
            continue
        }
        $description = ($description -replace '\s+\d+[,.]\s*\d{2,4}\s*$','').Trim()
        if ($description -notmatch '^\p{L}.*\p{L}' -or [regex]::Matches($description,'\p{L}').Count -lt 3 -or $description -match '^(?:descripci[oó]n|art[ií]culo|punto\s+verde|dto|descuento|promoci[oó]n|subunidades|total|lote|portes|devolvemos|base|cuota|recib[ií]|retornables?|importe|envases?\s+(?:retornables?|vac[ií]os?))\b') { continue }
        $name = $description.ToUpperInvariant()
        $name = $name -replace '^WHITE\s+\[ABEL\b','WHITE LABEL'
        $name = $name -replace '\b0[,\.]O[X%]\b','0,0%'
        $name = $name -replace '\b(REFRESCO\s+SEVEN)$','$1 UP'
        $name = $name -replace '\bL\s+1COR\b','LICOR'
        $name = $name -replace '\bCOCA\s*COLA\b','COCA-COLA'
        $name = $name -replace '\bZER\s+ZER\b','ZERO ZERO' -replace '\bZER\b','ZERO'
        $name = $name -replace '\bFANTA\s+NAR\b','FANTA NARANJA' -replace '\bFANTA\s+LIM\b','FANTA LIMÓN'
        $name = $name -replace "\bJACK\s+DANIEL\s*['\u2019]?\s*S?\s+WHIS(?:K(?:EY|Y)?)?\b",'JACK DANIELS'
        $invoiceDescription=$description
        $category = Get-CatalogInvoiceCategory $name
        $name = ConvertTo-CatalogInvoiceProductName $name $category.Category
        if ($invoiceRules -and $invoiceRules.ContainsKey((Get-CatalogNameKey $invoiceDescription))) {
            $name=$invoiceRules[(Get-CatalogNameKey $invoiceDescription)]
            $category=Get-CatalogInvoiceCategory $name
        }
        $key = $name -replace '[^\p{L}\p{N}]',''
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $lastProductY = [Math]::Max($lastProductY,($items | ForEach-Object {$_.BoundingRect.Bottom} | Measure-Object -Maximum).Maximum)
        [pscustomobject]@{
            Producto=$name;Categoria=$category.Category;Familia=$category.Category;CategoriaPadre=$category.Parent
            CategoriaSugerida=$true;Alergenos='';Ingredientes='';Precios=@();PrecioTienda='';DesdeFactura=$true;InvoiceDescription=$invoiceDescription
        }
    }
    if ($fallbackHeader -and $lastProductY) {
        [pscustomobject]@{
            DesdeFactura=$true; Producto=''
            CropTop=[int][Math]::Max(0,$headingY - 2*$headerDepth)
            CropBottom=[int]($lastProductY + 3*$headerDepth)
        }
    }
}

function Get-CatalogInvoiceSlope($Lines) {
    $slopes = @(foreach ($line in $Lines) {
        $ordered = @($line.Words | Sort-Object { $_.BoundingRect.X })
        if ($ordered.Count -lt 3) { continue }
        for ($i=1;$i -lt $ordered.Count;$i++) {
            $a=$ordered[$i-1].BoundingRect
            $b=$ordered[$i].BoundingRect
            $distance=($b.X+$b.Width/2)-($a.X+$a.Width/2)
            if ($distance -lt 3*[Math]::Max($a.Height,$b.Height)) { continue }
            $slope=(($b.Y+$b.Height/2)-($a.Y+$a.Height/2))/$distance
            if ([Math]::Abs($slope) -lt 0.17) { $slope }
        }
    })
    if (!$slopes.Count) { return 0.0 }
    $sorted = @($slopes | Sort-Object)
    [double]$sorted[[int][Math]::Floor($sorted.Count/2)]
}

function Read-OcrCatalogVariantRows($Rows,$Decoder,$Engine,$Layout,[int]$Height) {
    $startAt=0
    for ($index=0;$index -lt $Rows.Count;$index++) {
        $text=($Rows[$index].Words | Sort-Object {$_.BoundingRect.X}).Text -join ' '
        if ($text -match '^Familia\s+Producto\s+Variante\s*/\s*formato\s+Precio(?:\s*\(\s*€\s*\))?$') {
            $Layout.Header=$true
            $startAt=$index+1
            break
        }
    }
    if (!$Layout.Header) { return }
    if (!$Layout.Starts) {
        for ($index=$startAt;$index -lt $Rows.Count;$index++) {
            $row=$Rows[$index]
            $words=@($row.Words | Sort-Object {$_.BoundingRect.X})
            if (($words.Text -join ' ') -notmatch '\d[,.]\s*\d{2}\s*€$') { continue }
            $starts=@($words[0].BoundingRect.X; for ($i=1;$i -lt $words.Count;$i++) {
                if ($words[$i].BoundingRect.X-$words[$i-1].BoundingRect.Right -gt 3*$row.Height) {
                    $words[$i].BoundingRect.X
                }
            })
            if ($starts.Count -ne 4) { continue }
            $Layout.Starts=@($starts | ForEach-Object {[Math]::Max(0,$_-$row.Height)})
            break
        }
    }
    if (!$Layout.Starts) { return }
    for ($index=$startAt;$index -lt $Rows.Count;$index++) {
        $row=$Rows[$index]
        $words=@($row.Words | Sort-Object {$_.BoundingRect.X})
        if ($words.Count -lt 2) { continue }
        $columns=@(for ($i=0;$i -lt 4;$i++) {
            $right=if ($i -lt 3) { $Layout.Starts[$i+1] } else { [double]::PositiveInfinity }
            (@($words | Where-Object { $_.BoundingRect.X -ge $Layout.Starts[$i] -and $_.BoundingRect.X -lt $right }).Text -join ' ').Trim()
        })
        if ($columns[0] -notmatch '^\p{L}[\p{L}\p{M}\s&/.-]*$') { continue }
        if (!$columns[1] -and $columns[3]) {
            $bounds=[Windows.Graphics.Imaging.BitmapBounds, Windows.Graphics.Imaging, ContentType=WindowsRuntime]::new()
            $bounds.X=[uint32]$Layout.Starts[1]
            $bounds.Width=[uint32]($Layout.Starts[2]-$Layout.Starts[1]-1)
            $bounds.Y=[uint32][Math]::Max(0,$row.Middle-$row.Height*0.8)
            $bounds.Height=[uint32]([Math]::Min($Height,$row.Middle+$row.Height*0.8)-$bounds.Y)
            $retry=(Read-OcrLines $Decoder $Engine -MenuBounds $bounds).Trim()
            if ($retry -match '^[\p{L}\p{N}][^\r\n]*$') { $columns[1]=$retry }
        }
        if ($columns[1] -or $columns[3]) { [pscustomobject]@{ CatalogVariantCells=$columns } }
    }
}

function Read-OcrLines($Decoder, $Engine, [switch]$TableLabels, [switch]$RawCells, [switch]$InvoiceMode, [switch]$MenuLayout, $MenuBounds, $CatalogLayout, $PdfPage) {
    $limit = [Windows.Media.Ocr.OcrEngine]::MaxImageDimension
    $scale = [Math]::Min(1, $limit / [double][Math]::Max($Decoder.OrientedPixelWidth, $Decoder.OrientedPixelHeight))
    $transform = [Windows.Graphics.Imaging.BitmapTransform]::new()
    $transform.ScaledWidth = [uint32][Math]::Max(1, [Math]::Floor($Decoder.OrientedPixelWidth * $scale))
    $transform.ScaledHeight = [uint32][Math]::Max(1, [Math]::Floor($Decoder.OrientedPixelHeight * $scale))
    if ($MenuBounds) {
        $transform.ScaledWidth = $Decoder.OrientedPixelWidth
        $transform.ScaledHeight = $Decoder.OrientedPixelHeight
        $transform.Bounds = $MenuBounds
    }
    $operation = $Decoder.GetSoftwareBitmapAsync(
        [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
        [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied,
        $transform,
        [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation,
        [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage)
    $bitmap = Wait-WindowsOperation $operation ([Windows.Graphics.Imaging.SoftwareBitmap])
    try {
        $result = Wait-WindowsOperation ($Engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        if ($MenuBounds) {
            return ($result.Lines.Text -join "`n")
        }
        if ($TableLabels) {
            foreach ($line in $result.Lines) {
                $wordsInLine = @($line.Words)
                for ($i = 0; $i -lt $wordsInLine.Count; $i++) {
                    $word = $wordsInLine[$i]
                    $text = $word.Text.Trim(' ', '.', ':', '(', ')')
                    $first = $word.BoundingRect
                    $last = $first
                    if ($text -cmatch '^([BSTM])([0-9Il]{1,3})$') {
                        $label = $Matches[1] + ($Matches[2] -replace '[Il]', '1')
                    } elseif ($text -match '^([a-z]{1,3})(\d{1,3})$') {
                        $label = $text.ToUpperInvariant()
                    } elseif ($text -match '^(mesa|[a-z]{1,3})$' -and $i + 1 -lt $wordsInLine.Count -and
                        $wordsInLine[$i + 1].Text -match '^\d{1,3}$') {
                        $number = $wordsInLine[$i + 1]
                        $last = $number.BoundingRect
                        if ($last.X - $first.Right -gt 2 * $first.Height) { continue }
                        $label = if ($text -eq 'mesa') { "Mesa $($number.Text)" } else { $text.ToUpperInvariant() + $number.Text }
                        $i++
                    } else { continue }
                    [PSCustomObject]@{
                        Name = $label
                        X = ($first.X + $last.Right) / (2 * $bitmap.PixelWidth)
                        Y = ($first.Y + $last.Bottom) / (2 * $bitmap.PixelHeight)
                    }
                }
            }
            return
        }
        $fullText = $result.Text
        $invoice = !$RawCells -and ($InvoiceMode -or
            ($fullText -match '\bEAN\b' -and $fullText -match '\b(?:importe|cantidad)\b') -or
            ($fullText -match '\bdescri' -and $fullText -match '\b(?:caja|uds|art[ií]culo)\b' -and
             $fullText -match '\b(?:iva|descuento|albar[aá]n|factura|base\s+imp)') -or
            ($fullText -match '\bcaja\b' -and $fullText -match '\bprecio\b' -and
             $fullText -match '\b(?:descuento|factura|albar[aá]n)\b') -or
            ($fullText -match '\b(?:art[ií]culos?|uds)\b' -and $fullText -match '\bpvp\b' -and
             $fullText -match '\b(?:factura|total|pago)\b')
        )
        $slope = if ($invoice) { Get-CatalogInvoiceSlope $result.Lines } else { 0.0 }
        $words = @($result.Lines | ForEach-Object { $_.Words } | Sort-Object {
            $bounds = $_.BoundingRect
            $bounds.Y + $bounds.Height / 2 - $slope * ($bounds.X + $bounds.Width / 2)
        })
        $visualRows = New-Object 'System.Collections.Generic.List[object]'
        $row = $null
        $rowTolerance = if ($invoice -and [Math]::Abs($slope) -lt 0.05) { 0.76 } else { 0.55 }
        foreach ($word in $words) {
            $box = $word.BoundingRect
            $middle = $box.Y + $box.Height / 2 - $slope * ($box.X + $box.Width / 2)
            if (!$row -or [Math]::Abs($middle - $row.Middle) -gt ($rowTolerance * [Math]::Max($row.Height, $box.Height))) {
                $row = @{
                    Middle = $middle
                    Height = $box.Height
                    Words = New-Object 'System.Collections.Generic.List[object]'
                }
                $visualRows.Add($row)
            }
            $row.Words.Add($word)
        }
        if ($MenuLayout) {
            $menus = @(ConvertFrom-AgoraMenuPageLayout $visualRows $Decoder $Engine $bitmap.PixelWidth $bitmap.PixelHeight)
            if ($menus.Count) { $menus; return }
        }
        if ($CatalogLayout -and !$invoice) {
            $variantRows=@(Read-OcrCatalogVariantRows $visualRows $Decoder $Engine $CatalogLayout $bitmap.PixelHeight)
            if ($CatalogLayout.Starts) { $variantRows; return }
        }
        if ($invoice) {
            $invoiceRows = @(Read-CatalogInvoiceRows $visualRows)
            if ($invoiceRows.Count) {
                foreach ($entry in $invoiceRows) {
                    if ($entry.CropBottom) { $entry | Add-Member -NotePropertyMembers @{ImageWidth=$bitmap.PixelWidth;ImageHeight=$bitmap.PixelHeight} -Force }
                    $entry
                }
            }
            else { [pscustomobject]@{ DesdeFactura=$true; Producto='' } }
            return
        }
        $lines = foreach ($visualRow in $visualRows) {
            $cells = New-Object 'System.Collections.Generic.List[string]'
            $cell = ''
            $previous = $null
            $lineWords = @($visualRow.Words | Sort-Object { $_.BoundingRect.X })
            $heights = @($lineWords | Where-Object { $_.Text -match '\p{L}' } |
                ForEach-Object { $_.BoundingRect.Height } | Sort-Object)
            if (!$heights.Count) {
                if (!$RawCells -or !(($lineWords.Text -join ' ') -match '\d\s*€')) { continue }
                $heights=@($lineWords | ForEach-Object {$_.BoundingRect.Height} | Sort-Object)
            }
            foreach ($word in $lineWords) {
                $box = $word.BoundingRect
                if ($previous -and $cell -match '[\p{L}\p{N}]' -and ($box.X - $previous.Right) -gt (1.6 * $box.Height)) {
                    $cells.Add($cell)
                    $cell = ''
                }
                $cell = if ($cell) { "$cell $($word.Text)" } else { $word.Text }
                $previous = $box
            }
            if ($cell) { $cells.Add($cell) }
            [PSCustomObject]@{
                Cells = $cells.ToArray()
                Height = $heights[[int][Math]::Floor($heights.Count / 2)]
            }
        }
        $lines = @($lines)
        if (!$lines.Count) { return }
        if ($RawCells) { $lines; return }
        # Recover a missing label alongside a price per portion using a second resolution.
        $portion='^(\d+(?:[.,]\d{1,2})?)\s*/\s*([1-9]\d?)\s*(?:uds?\.?|unidades)$'
        $gaps=@($lines | Where-Object {$_.Cells.Count -eq 1 -and $_.Cells[0] -match $portion})
        $recovered=@()
        if ($PdfPage -and $gaps.Count -and @($lines | Where-Object {$_.Cells.Count -ge 3}).Count) {
            $retryStream=[Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
            try {
                $opt=[Windows.Data.Pdf.PdfPageRenderOptions]::new()
                $opt.DestinationWidth=[uint32][Math]::Floor($bitmap.PixelWidth/2)
                $opt.DestinationHeight=[uint32][Math]::Floor($bitmap.PixelHeight/2)
                Wait-WindowsOperation ($PdfPage.RenderToStreamAsync($retryStream,$opt))
                $retryStream.Seek(0)
                $small=Wait-WindowsOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($retryStream)) ([Windows.Graphics.Imaging.BitmapDecoder])
                $retryLines=@(Read-OcrLines $small $Engine -RawCells)
                foreach($gap in $gaps){
                    $found=@($retryLines | Where-Object {$_.Cells.Count -eq 2 -and $_.Cells[1] -eq $gap.Cells[0]})
                    if ($found.Count -eq 1 -and $gap.Cells[0] -match $portion) {
                        $recovered+=@([pscustomobject]@{Name=$found[0].Cells[0];Amount=$Matches[1];Units=$Matches[2]})
                    }
                }
            } finally { $retryStream.Dispose() }
        }
        $drinkRows=@(Read-DrinkSections $lines $visualRows)
        if ($drinkRows.Count -and $drinkRows[-1][1] -eq 'TAPAS'){
            foreach($extra in $recovered){
                $drinkRows+=,@('Producto','Categoría',"$($extra.Units) unidades")
                $drinkRows+=,@($extra.Name,'TAPAS',$extra.Amount)
            }
        }
        if ($drinkRows.Count) { foreach($row in $drinkRows){,$row};return }
        $tableRows = @(Read-OcrPriceTable $lines)
        if ($tableRows.Count) {
            foreach ($tableRow in $tableRows) { ,$tableRow }
            return
        }
        $sectionRows = @(Read-OcrSectionMenu $lines)
        if ($sectionRows.Count) {
            foreach ($sectionRow in $sectionRows) { ,$sectionRow }
            return
        }
        if ($lines.Count -le 6 -and !@($lines | Where-Object {
            ($_.Cells -join ' ') -match '\d[.,'']\d{2}\b|\d\s*€|^(?:bebidas|entrantes|postres|productos|platos|carta)\b'
        }).Count -and @($lines | Where-Object { ($_.Cells -join ' ') -match '[\\—]|^\d|\b\p{L}\s+\p{L}\b' }).Count -ge 2) {
            throw 'La foto no se puede leer con fiabilidad. Usa una imagen más nítida o una transcripción tabulada.'
        }
        $pageHeights = @($lines | ForEach-Object Height | Sort-Object)
        $bodyHeight = $pageHeights[[int][Math]::Floor(($pageHeights.Count - 1) / 4)]
        for ($index = 0; $index -lt $lines.Count; $index++) {
            $line = $lines[$index]
            $next = if ($index + 1 -lt $lines.Count) { $lines[$index + 1] }
            $text = ($line.Cells -join ' ') -replace '^\s*[-–—•·]+\s*', ''
            $text = $text -replace $menuNotePattern, ''
            $heading = $line.Cells.Count -eq 1 -and $text -match '^\p{L}' -and
                $text -notmatch $menuPricePattern -and $text -notmatch $labeledPricePattern -and $text -notmatch '[,.]$' -and
                $line.Height -ge 1.3 * $bodyHeight -and
                (!$next -or $line.Height -ge 1.2 * $next.Height)
            $line | Add-Member -NotePropertyName VisualHeading -NotePropertyValue ([bool]$heading) -PassThru
        }
    } finally { $bitmap.Dispose() }
}

function Read-VisualRows($Path, [switch]$TableLabels, [switch]$RawCells, [switch]$InvoiceMode, [switch]$MenuLayout) {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapTransform, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapPixelFormat, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapAlphaMode, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.ExifOrientationMode, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Graphics.Imaging.ColorManagementMode, Windows.Graphics.Imaging, ContentType=WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType=WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Foundation.IAsyncAction, Windows.Foundation, ContentType=WindowsRuntime]
    $script:windowsAsyncResult = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and
        $_.GetGenericArguments().Count -eq 1 -and $_.GetParameters().Count -eq 1
    } | Select-Object -First 1
    $script:windowsAsyncAction = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and !$_.IsGenericMethod -and $_.GetParameters().Count -eq 1
    } | Select-Object -First 1
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if (!$engine) { throw 'Instala un idioma con reconocimiento de texto en la configuración de Windows.' }
    $file = [IO.File]::OpenRead($Path)
    try {
        $inputStream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($file)
        if ([IO.Path]::GetExtension($Path) -ne '.pdf') {
            $decoder = Wait-WindowsOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($inputStream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            for ($index = 0; $index -lt $decoder.FrameCount; $index++) {
                $frame = Wait-WindowsOperation ($decoder.GetFrameAsync($index)) ([Windows.Graphics.Imaging.BitmapFrame, Windows.Graphics.Imaging, ContentType=WindowsRuntime])
                Read-OcrLines $frame $engine -TableLabels:$TableLabels -RawCells:$RawCells -InvoiceMode:$InvoiceMode -MenuLayout:$MenuLayout
            }
            return
        }
        $pdf = Wait-WindowsOperation ([Windows.Data.Pdf.PdfDocument]::LoadFromStreamAsync($inputStream)) ([Windows.Data.Pdf.PdfDocument])
        $catalogLayout=if (!$RawCells -and !$TableLabels -and !$InvoiceMode -and !$MenuLayout) {@{Header=$false;Starts=$null}}
        for ($index = 0; $index -lt $pdf.PageCount; $index++) {
            $page = $pdf.GetPage($index)
            try {
                $stream = [Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
                try {
                    $options = [Windows.Data.Pdf.PdfPageRenderOptions]::new()
                    $scale = [Math]::Min(3, [Windows.Media.Ocr.OcrEngine]::MaxImageDimension / [Math]::Max($page.Size.Width, $page.Size.Height))
                    $options.DestinationWidth = [uint32][Math]::Floor($page.Size.Width * $scale)
                    $options.DestinationHeight = [uint32][Math]::Floor($page.Size.Height * $scale)
                    Wait-WindowsOperation ($page.RenderToStreamAsync($stream, $options))
                    $stream.Seek(0)
                    $decoder = Wait-WindowsOperation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
                    Read-OcrLines $decoder $engine -TableLabels:$TableLabels -RawCells:$RawCells -InvoiceMode:$InvoiceMode -MenuLayout:$MenuLayout -CatalogLayout $catalogLayout -PdfPage $page
                } finally { $stream.Dispose() }
            } finally { $page.Dispose() }
        }
    } finally {
        if ($inputStream) { $inputStream.Dispose() }
        $file.Dispose()
    }
}

function Get-SuggestedCategory($Text) {
    switch -Regex ($Text) {
        '\b(croquetas?|tapas?|aperitivos?|aceitunas?|chacinas?)\b' { 'Tapas y entrantes'; break }
        '\b(tartas?|flan|helados?|brownie|tiramis[uú]|natillas|postres?|croissants?|gofres?|churros?)\b' { 'Postres y dulces'; break }
        '\b(caf[eé]|infusi[oó]n|refrescos?|cervezas?|vinos?|zumos?|c[oó]ctel|agua mineral)\b' { 'Bebidas'; break }
        '\b(ensaladas?|ensaladillas?)\b' { 'Ensaladas'; break }
        '\b(bocadillos?|molletitos?|molletes?|montaditos?|tostas?|s[aá]ndwich(?:es)?|hamburguesas?)\b' { 'Bocadillos y tostas'; break }
        '\b(arroz|arroces|paellas?|risottos?|pastas?|macarrones|espaguetis|raviolis|lasa[nñ]a)\b' { 'Arroces y pastas'; break }
        '\b(pescados?|mariscos?|bacalao|boquerones?|anchoas?|pulpo|merluza|at[uú]n|salm[oó]n|gambas?|calamares|chipirones|mejillones|lubina|dorada|caz[oó]n|matrimonio)\b' { 'Pescados y mariscos'; break }
        '\b(carnes?|pollo|cerdo|ternera|cordero|solomillo|secreto|churrasco|costillas?|carrilladas?|carrilleras?|presa ib[eé]rica|pring[aá])\b' { 'Carnes'; break }
        '\b(verduras?|hortalizas?|alcachofas?|berenjenas?|calabac[ií]n|pisto|setas|champi[nñ]ones)\b' { 'Verduras y hortalizas'; break }
        '\b(sopas?|cremas?|gazpacho|salmorejo|caldos?)\b' { 'Sopas y cremas'; break }
        default { 'Por clasificar' }
    }
}

$allergenLabelPattern = '(?:al[eé]rgenos?|contiene|trazas)\s*:|puede\s+contener\b|sin\s+al[eé]rgenos\b'

function Get-SpiritSubcategory([string]$Name, [string]$Category) {
    foreach ($label in @($Name,$Category)) {
        switch -Regex ($label.Trim()) {
            '\b(?:whisk(?:y|ey|ies|eys)|jack\s+daniels?|jameson|ballantines?|johnnie\s+walker|chivas|bourbon|j\s*&\s*b)\b' { return 'WHISKYS' }
            '\b(?:rones?|ron|barcel[oó]|brugal|bacard[ií]|havana\s+club|c[aá]cique|malib[uú])\b' { return 'RONES' }
            '\b(?:ginebras?|gin|beefeater|tanqueray|bombay|seagrams?|gordons?)\b' { return 'GINEBRAS' }
            '\b(?:tequilas?|jos[eé]\s+cuervo|patr[oó]n|don\s+julio)\b' { return 'TEQUILAS' }
            '\b(?:vodkas?|absolut|smirnoff|grey\s+goose)\b' { return 'VODKAS' }
            '\bmezcales?\b|\bmezcal\b' { return 'MEZCALES' }
            '\b(?:licor(?:es)?|baileys|co[nñ]ac|brandy|orujo|aguardiente|limoncello|j[aä]germeister)\b' { return 'LICORES Y BRANDIS' }
        }
    }
    if ($Category -match '^(?:combinados|destilados)$') { return 'OTROS DESTILADOS' }
}

function Get-SpiritPrices($Prices) {
    $labels = @('Chupito','Copa','Botella')
    $amounts = @($Prices | Where-Object { $_ })
    $assigned = @{}
    $unlabeled = @($amounts | Where-Object { $_.Formato -notin $labels } | Sort-Object {
        [decimal]::Parse($_.Precio.Replace(',','.'),[Globalization.CultureInfo]::InvariantCulture)
    })
    foreach ($amount in $amounts) {
        if ($amount.Formato -in $labels) { $assigned[$amount.Formato] = $amount.Precio }
    }
    $order = if ($unlabeled.Count -eq 3) { $labels } else { @('Copa','Botella','Chupito') }
    $available = @($order | Where-Object { !$assigned.ContainsKey($_) })
    for ($i=0;$i -lt [Math]::Min($unlabeled.Count,$available.Count);$i++) { $assigned[$available[$i]]=$unlabeled[$i].Precio }
    foreach ($label in $labels) { [pscustomobject]@{Formato=$label;Precio=[string]$assigned[$label]} }
}

function Get-CoffeeSubcategory([string]$Name) {
    if ($Name -match '\bdescafeinad[oa]s?\b') { return 'DESCAFEINADOS' }
    if ($Name -match '^(?:caf[eé](?:\s|$)|ristretto$|leche manchada$)') { return 'CAFÉ NORMAL' }
}

function Get-BeverageSubcategory([string]$Name, [string]$Category) {
    switch -Regex ($Name) {
        '^(?:cervezas?|radler|botell[ií]n|heineken|cruzcampo|mahou|estrella damm|amstel|alhambra|corona)(?:\s|$)' { return 'CERVEZAS' }
        '^(?:refrescos?|coca[ -]?cola|pepsi|fanta|sprite|aquarius|nestea|fuze\s+tea|t[oó]nicas?|schweppes|nordic\s+mist|royal\s+bliss|red\s*bull|monster|monter|gaseosa|(?:la\s+)?casera|7\s*up|seven\s*up)(?:\s|$)' { return 'REFRESCOS' }
        '^(?:aguas?|bezoya|aquadeus|aquabona|perrier|font\s+vella|lanjar[oó]n)(?:\s|$)' { return 'AGUAS' }
        '^(?:caf[eé]s?|descafeinados?|carajillos?|infusiones?|t[eé]|chocolate|cola[ -]?cao)(?:\s|$)' { return 'CAFÉS E INFUSIONES' }
        '^(?:zumos?|batidos?|juver|minute\s+maid)(?:\s|$)' { return 'ZUMOS Y BATIDOS' }
        '^(?:vinos?|tinto de verano|copa de vino|vermut|oloroso|amontillado|pedro xim[eé]nez)(?:\s|$)' { return 'VINOS' }
        '^(?:licores?|chupitos?|ron|whisky|ginebra|vodka|tequila)(?:\s|$)' { return 'LICORES Y DESTILADOS' }
        '^(?:c[oó]ctel(?:es)?|cocktails?|cockteles?|mojito|margarita|daiquiri|negroni|aperol spritz|sangr[ií]a|piña colada|moscow mule|caipiri[nñ]ha)(?:\s|$)' { return 'CÓCTELES' }
        '^(?:combinados?|cubatas?)(?:\s|$)' { return 'COMBINADOS' }
    }
}

function ConvertTo-CatalogRows {
    begin {
        $product = -1
        $category = -1
        $family = -1
        $parent = -1
        $details = -1
        $allergenColumn = -1
        $previousProduct = $null
        $priceColumns = @{}
        $storeColumn = -1
        $currentCategory = ''
        $currentFamily = ''
        $currentParent = ''
        $headings = New-Object 'System.Collections.Generic.List[object]'
    }
    process {
        $row = $_
        $values = if ($row -is [array]) { $row } else { $row.Cells }
        $cells = @($values | ForEach-Object { ([string]$_).Trim() })
        $productHeading = -1
        $categoryHeading = -1
        $familyHeading = -1
        $parentHeading = -1
        $detailsHeading = -1
        $descriptionHeading = -1
        $allergenHeading = -1
        $priceHeadings = @{}
        $storeHeading = -1
        $beveragePriceLabels = @(Get-DefaultBeverageFormats "Batidos"; Get-DefaultBeverageFormats "Café"; Get-DefaultBeverageFormats "Infusiones"; Get-DefaultBeverageFormats "Refrescos")
        for ($column = 0; $column -lt $cells.Count; $column++) {
            switch -Regex ($cells[$column]) {
                '^(productos?|art[ií]culos?|platos?|variedad|nombre( del producto)?)$' { $productHeading = $column }
                '^categor[ií]as?$' { $categoryHeading = $column }
                '^familias?$' { $familyHeading = $column }
                '^categor[ií]a padre$' { $parentHeading = $column }
                '^(ingredientes|composici[oó]n)$' { $detailsHeading = $column }
                '^al[eé]rgenos?$' { $allergenHeading = $column }
                '^descripci[oó]n$' { $descriptionHeading = $column }
                '^tienda$' { $storeHeading = $column }
            }
            $priceLabel = $cells[$column] -replace '^precio\s+(?:de\s+)?', ''
            $format = Get-SaleFormat $priceLabel
            if (!$format -and $priceLabel -in $beveragePriceLabels) { $format = $priceLabel.ToUpperInvariant() }
            if ($format -or $cells[$column] -match '^p(?:recio|vp(?:\s*[-–]?\s*recomendado)?)\s*(?:\(€\)|€)?$') {
                $priceHeadings[$column] = $format
            }
        }
        if ($productHeading -lt 0) { $productHeading = $descriptionHeading }
        elseif ($detailsHeading -lt 0) { $detailsHeading = $descriptionHeading }
        $name = ''
        $categoryValue = ''
        $familyValue = ''
        $parentValue = ''
        $ingredients = ''
        $allergenText = ''
        $salePrices = @()
        $storePrice = ''
        $plain = if ($cells.Count -eq 1) { ($cells[0] -replace '^\s*[-–—•·]+\s*', '').Trim() }
        $menuText = $plain -replace $menuNotePattern, ''
        $note = ($cells -join ' ') -replace '^\s*[-–—•·]+\s*', ''
        $isAllergenNote = $productHeading -lt 0 -and
            ($product -lt 0 -or $cells.Count -eq 1) -and $note -match "^\s*\(?(?:$allergenLabelPattern)"
        if (!$isAllergenNote -and $previousProduct) {
            $previousProduct
            $previousProduct = $null
        }
        if ($isAllergenNote -and $previousProduct) {
            $previousProduct.Alergenos = (@($previousProduct.Alergenos, $note) | Where-Object { $_ }) -join ' · '
        }
        $inlinePattern = "\s*\((?<note>(?:$allergenLabelPattern)[^()]*)\)|\s+(?<tail>(?:$allergenLabelPattern).*)$"
        if (!$isAllergenNote -and $plain -match $inlinePattern) {
            $allergenText = ([string]$Matches.note + [string]$Matches.tail).Trim()
            $menuText = ($menuText -replace $inlinePattern, '').Trim()
        }
        $menuHeading = $plain -match '^(entrantes(?: fr[ií]os| calientes)?|tapas(?: y raciones)?|raciones|para compartir|ensaladas|arroces(?: y pastas)?|pastas|pescados(?: y mariscos)?|mariscos|carnes|verduras|bocadillos|montaditos|tostas|hamburguesas|postres|bebidas|vinos|los nuestros):?$'
        $wineSection = $headings | Where-Object { $_.Name -eq 'Vinos' } | Select-Object -Last 1
        $wineHeading = $wineSection -and
            $plain -match '^(?:vinos?\s+)?(?:generosos|espumosos|blancos|tintos|rosados|dulces|cavas|por copas|por botella):?$'
        $editorial = $plain -match '(?:^\(?\s*(?:rojo|verde|dorado|negro|necro)\s*:|\b(?:borrar|anular)\s+(?:en la\s+)?carta\b|^\(?\s*(?:modificar|revisar|actualizar)\s+precios?\s*\)?$|^la consentida[,.:]?\s*$)'
        if ($isAllergenNote) {
            # Standalone declarations belong only to the immediately preceding product.
        } elseif (!$cells.Count) {
            $product = $category = $family = $parent = $details = -1
            $priceColumns = @{}
            $storeColumn = -1
            $allergenColumn = -1
            $currentCategory = $currentFamily = $currentParent = ''
            $headings.Clear()
        } elseif ($editorial -or ($plain -and !$menuText.Trim())) {
            # Skip annotations before deciding whether a line opens a section.
        } elseif ($plain -match '^(?:carta\s+de\s+)?desayunos?\s*:?$') {
            $currentCategory = 'Desayunos'
            $currentFamily = $currentParent = ''
            $headings.Clear()
        } elseif ($productHeading -ge 0) {
            $product = $productHeading
            $category = $categoryHeading
            $family = $familyHeading
            $parent = $parentHeading
            $details = $detailsHeading
            $priceColumns = $priceHeadings
            $storeColumn = $storeHeading
            $allergenColumn = $allergenHeading
        } elseif ($plain -match '^(?:suplementos|añadidos|extras)\s+para\s+.+$') {
            $currentCategory=$plain.TrimEnd(':')
            $currentParent=$currentFamily=''
        } elseif ($plain -match '^(categor[ií]a(?: padre)?|familia)\s*[:–-]\s*(.+)$') {
            $labelValue = $Matches[2].Trim()
            switch -Regex ($Matches[1]) {
                '^familia$' { $currentFamily = $labelValue }
                ' padre$' { $currentParent = $labelValue }
                default { $currentCategory = $labelValue; $currentFamily = ''; $currentParent = '' }
            }
        } elseif ($plain -and ($row.HeadingLevel -gt 0 -or ($product -lt 0 -and
            ($row.VisualHeading -or $wineHeading -or (!$row.Height -and $menuHeading))))) {
            $level = 1
            if ($row.HeadingLevel -gt 0) {
                $level = $row.HeadingLevel
            } elseif ($wineHeading) {
                $level = $wineSection.Level + 1
            } elseif ($row.VisualHeading) {
                foreach ($ancestor in $headings) {
                    if (!$ancestor.Height -or $row.Height -gt 0.8 * $ancestor.Height) { break }
                    $level = $ancestor.Level + 1
                }
            }
            while ($headings.Count -and $headings[$headings.Count - 1].Level -ge $level) {
                $headings.RemoveAt($headings.Count - 1)
            }
            $currentCategory = $plain.TrimEnd(':')
            $currentFamily = ''
            $currentParent = if ($headings.Count) { $headings[$headings.Count - 1].Name } else { '' }
            $headings.Add(@{ Name = $currentCategory; Level = $level; Height = $row.Height })
        } elseif ($product -ge 0 -and $product -lt $cells.Count) {
            $name = $cells[$product]
            if ($category -ge 0 -and $category -lt $cells.Count) { $categoryValue = $cells[$category] }
            if ($family -ge 0 -and $family -lt $cells.Count) { $familyValue = $cells[$family] }
            if ($parent -ge 0 -and $parent -lt $cells.Count) { $parentValue = $cells[$parent] }
            if ($details -ge 0 -and $details -lt $cells.Count) { $ingredients = $cells[$details] }
            if ($allergenColumn -ge 0 -and $allergenColumn -lt $cells.Count) { $allergenText = $cells[$allergenColumn] }
            if ($storeColumn -ge 0 -and $storeColumn -lt $cells.Count) { $storePrice = $cells[$storeColumn] }
            $salePrices = @(foreach ($column in ($priceColumns.Keys | Sort-Object)) {
                if ($column -lt $cells.Count) { Get-SalePrices $cells[$column] $priceColumns[$column] -PriceCell }
            })
            if (!$salePrices.Count -and !$priceColumns.Count) { $salePrices = @(Get-SalePrices $name) }
        } elseif ($currentCategory -match '^(?:suplementos|añadidos|extras)\s+para\s+' -and
            ($cells -join ' ') -match '^(?<name>.+?)\s+\+\s*(?<amount>\d+(?:[,.]\d{1,2})?)\s*€?$') {
            $name=$Matches.name.Trim()
            $salePrices=@([pscustomobject]@{Formato='';Precio=$Matches.amount.Replace('.',',')})
        } elseif ($cells.Count -eq 1) {
            $salePrices = @(Get-SalePrices $menuText)
            $name = Remove-MenuPrices $menuText
        } elseif ($cells.Count -gt 1) {
            $name = Remove-MenuPrices ($cells[0] -replace '^\s*[-–—•·]+\s*', '')
            $salePrices = @(Get-SalePrices ($cells -join ' '))
        }
        if ($name -match $inlinePattern) {
            if (!$allergenText) { $allergenText = ([string]$Matches.note + [string]$Matches.tail).Trim() }
            $name = ($name -replace $inlinePattern, '').Trim()
        }
        if (!$allergenText -and $name -and $allergenColumn -lt 0) {
            $declaredCells = @($cells | Select-Object -Skip 1 | Where-Object { $_ -match "^\s*\(?(?:$allergenLabelPattern)" })
            if ($declaredCells.Count) { $allergenText = $declaredCells -join ' · ' }
        }
        $name = $name -replace '\s*\(precio\)\s*$', ''
        if ($name -and $name -match '\p{L}' -and $name -notmatch '^(?:p[aá]gina\s+\d+|sub\s*total|total)(?:\s|$)' -and
            $name -notmatch '(?:^\s*\(?(?:rojo|verde|dorado|negro|necro)\s*:|\b(?:borrar|anular)\s+(?:en la\s+)?carta\b|^\s*la consentida[,.:]?\s*$)') {
            $explicitCategory = if ($categoryValue) { $categoryValue } else { $currentCategory }
            $resolvedFamily = if ($familyValue) { $familyValue } else { $currentFamily }
            $resolvedCategory = if ($explicitCategory) { $explicitCategory }
                elseif ($resolvedFamily) { $resolvedFamily }
                else { Get-SuggestedCategory "$name $ingredients" }
            $resolvedParent = if ($parentValue) { $parentValue }
                elseif (!$categoryValue -or $categoryValue -eq $currentCategory) { $currentParent }
                else { '' }
            if (!$resolvedParent -and $resolvedCategory -match '^caf[eé]s$') {
                $coffeeGroup=Get-CoffeeSubcategory $name
                if ($coffeeGroup) { $resolvedParent='CAFÉS'; $resolvedCategory=$coffeeGroup }
            }
            $spirit = if (!$explicitCategory -or $resolvedCategory -match '^(?:bebidas|combinados|destilados|licores(?: y destilados)?|whiskys?|ron(?:es)?|ginebras?|tequilas?|vodkas?|mezcales|licores y brandis|otros destilados)$' -or $resolvedParent -eq 'COMBINADOS') {
                Get-SpiritSubcategory $name $resolvedCategory
            }
            if ($name -match '^combinados?$' -and $resolvedCategory -match '^(?:bebidas|combinados|por clasificar)$') { $spirit = 'OTROS DESTILADOS' }
            if ($resolvedCategory -eq 'TEQUILA Y MEZCAL') { $spirit=$null }
            if ($spirit) {
                $resolvedParent = 'COMBINADOS'
                $resolvedCategory = $spirit
                if (!$familyValue) { $resolvedFamily = $spirit }
            } elseif (!$resolvedParent -and $resolvedCategory -match '^(?:cervezas|refrescos|aguas|caf[eé]s(?: e infusiones)?|infusiones|zumos(?: y batidos)?|vinos|licores(?: y destilados)?|destilados|combinados)$') {
                $resolvedParent = 'BEBIDAS'
                $resolvedCategory = $resolvedCategory.ToUpperInvariant()
            } elseif ((!$resolvedParent -and !$explicitCategory) -or
                ($resolvedCategory -match '^bebidas?$' -and (!$resolvedParent -or $resolvedParent -match '^bebidas?$'))) {
                $drinks = Get-BeverageSubcategory $name $resolvedCategory
                if ($drinks) {
                    $resolvedParent = if ($drinks -eq 'COMBINADOS') { '' } else { 'BEBIDAS' }
                    $resolvedCategory = $drinks
                    if (!$familyValue -or $resolvedFamily -match '^bebidas?$') { $resolvedFamily = $drinks }
                }
            } elseif ($resolvedParent -match '^bebidas?$') { $resolvedParent = 'BEBIDAS' }
            $previousProduct = [PSCustomObject]@{
                Producto = $name.Trim().ToUpperInvariant()
                Alergenos = $allergenText
                Ingredientes = $ingredients
                Categoria = $resolvedCategory
                Familia = if ($resolvedFamily) { $resolvedFamily } else { $resolvedCategory }
                CategoriaPadre = $resolvedParent
                CategoriaSugerida = (!$explicitCategory -and !$resolvedFamily) -or $resolvedCategory -match '^bebidas?$'
                Precios = $salePrices
                PrecioTienda = $storePrice
            }
        }
    }
    end { if ($previousProduct) { $previousProduct } }
}


function Read-CroppedCatalogInvoice($Path,$Crop) {
    Add-Type -AssemblyName System.Drawing
    $image = $null
    $region = $null
    $enlarged = $null
    $temp = Join-Path ([IO.Path]::GetTempPath()) ('agora-factura-' + [guid]::NewGuid().ToString('N') + '.png')
    try {
        $image = [Drawing.Bitmap]::new($Path)
        if ($image.Width -ne $Crop.ImageWidth -or $image.Height -ne $Crop.ImageHeight) { return }
        $top = [int]$Crop.CropTop
        $height = [int][Math]::Min($image.Height-$top,$Crop.CropBottom-$top)
        if ($height -lt 30) { return }
        $region = $image.Clone([Drawing.Rectangle]::new(0,$top,$image.Width,$height),$image.PixelFormat)
        $scale = [Math]::Min(2, 3000/[double][Math]::Max($image.Width,$height))
        $enlarged = [Drawing.Bitmap]::new($region,[int]($image.Width*$scale),[int]($height*$scale))
        $enlarged.Save($temp,[Drawing.Imaging.ImageFormat]::Png)
        Read-VisualRows $temp -InvoiceMode | Where-Object Producto | Group-Object Producto | ForEach-Object { $_.Group[0] }
    } catch { Write-Debug $_.Exception.GetBaseException().Message }
    finally {
        if ($enlarged) { $enlarged.Dispose() }
        if ($region) { $region.Dispose() }
        if ($image) { $image.Dispose() }
        if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    }
}

function ConvertFrom-CatalogDocumentTable($Rows) {
    $productColumn = -1
    $detectedInvoice = $false
    $seen = @{}
    foreach ($row in $Rows) {
        $cells = @($row | ForEach-Object { ([string]$_).Trim() })
        $headers = @($cells | ForEach-Object {
            $_.Normalize([Text.NormalizationForm]::FormD).ToLowerInvariant() -replace '\p{Mn}|[^\p{L}\p{N}]',''
        })
        $description = -1
        for ($i=0;$i -lt $headers.Count;$i++) {
            if ($headers[$i] -in 'descripcion','descripciondelarticulo','descripciondelproducto','denominacion','producto','nombre','articulo') {
                if ($description -lt 0 -or $headers[$i] -like 'descripcion*') { $description=$i }
            }
        }
        if ($description -ge 0 -and @($headers | Where-Object { $_ -in 'cantidad','cant','uds','unidades','caja','cajas' }).Count -and
            @($headers | Where-Object { $_ -in 'iva','importe','importetotal','total','descuento','ean','codigoean' }).Count) {
            $detectedInvoice=$true
            $productColumn=$description
            continue
        }
        if ($productColumn -lt 0 -or $cells.Count -le $productColumn) { continue }
        $name=$cells[$productColumn]
        $line=$cells -join ' '
        if ($line -match '^\s*(?:total(?:es)?|base imponible|cuota iva|forma de pago)(?:\s|:|$)') { $productColumn=-1; continue }
        if ($name -notmatch '\p{L}' -or $name -match '^(?:subtotal|total|iva|descuento|lote|portes|punto verde|promoci[oó]n)\b|^\d.+\b(?:caj|uds)\b') { continue }
        $invoiceDescription=$name
        $category=Get-CatalogInvoiceCategory $name
        $name=ConvertTo-CatalogInvoiceProductName $name $category.Category
        if ($invoiceRules -and $invoiceRules.ContainsKey((Get-CatalogNameKey $invoiceDescription))) {
            $name=$invoiceRules[(Get-CatalogNameKey $invoiceDescription)]
            $category=Get-CatalogInvoiceCategory $name
        }
        if (!$name -or $seen.ContainsKey($name)) { continue }
        $seen[$name]=$true
        [pscustomobject]@{
            Producto=$name;Categoria=$category.Category;Familia=$category.Category;CategoriaPadre=$category.Parent
            CategoriaSugerida=$true;Alergenos='';Ingredientes='';Precios=@();PrecioTienda='';DesdeFactura=$true;InvoiceDescription=$invoiceDescription
        }
    }
    if ($seen.Count -eq 0) {
        if ($detectedInvoice) { throw 'Se detectó un albarán, pero no se encontraron descripciones de productos.' }
        & { foreach ($row in $Rows) { ,$row } } | ConvertTo-CatalogRows
    }
}

function ConvertFrom-CatalogVariantRows($Rows,[string]$Path) {
    $unnamed=@($Rows | Where-Object { !$_.CatalogVariantCells[1] })
    if ($unnamed.Count -eq 1) {
        $verifiedPath=Join-Path $PSScriptRoot 'PreciosFotoVerificada.json'
        if (Test-Path -LiteralPath $verifiedPath) {
            $known=([IO.File]::ReadAllText($verifiedPath) | ConvertFrom-Json).catalogRecovery
            $cells=$unnamed[0].CatalogVariantCells
            if ($known -and $cells[0] -eq $known.family -and $cells[2] -eq $known.variant -and
                $cells[3] -eq $known.price -and (Get-CatalogDocumentHash $Path) -eq $known.sha256) {
                $cells[1]=[string]$known.product
            }
        }
    }
    $products=[ordered]@{}
    foreach ($row in $Rows) {
        $category,$description,$variant,$price=$row.CatalogVariantCells
        $parts=@($description -split '\s*[•·]\s*',2)
        $name=($parts[0] -replace '\s*/\s*',' / ').Trim().ToUpperInvariant()
        if (!$name) { continue }
        $family=$category
        $parent=''
        if ($category -match '^caf[eé]s$') {
            $coffeeGroup=Get-CoffeeSubcategory $name
            if ($coffeeGroup) { $parent='CAFÉS'; $category=$coffeeGroup }
        }
        if ($category -match '^bebidas?$') {
            $group=Get-BeverageSubcategory $name $category
            if ($group -and $group -ne 'COMBINADOS') { $category=$family=$group; $parent='BEBIDAS' }
        }
        $key="$parent`t$category`t$name"
        $formatText=($variant -split '\s*[•·]\s*',2)[0].Trim()
        $format=[string](Get-SaleFormat $formatText)
        if (!$products.Contains($key)) {
            $products[$key]=[pscustomobject]@{
                Producto=$name;Categoria=$category;Familia=$family;CategoriaPadre=$parent
                CategoriaSugerida=($category -match '^bebidas?$');Alergenos='';Ingredientes=[string]$parts[1]
                Precios=[Collections.Generic.List[object]]::new();PrecioTienda=''
            }
        }
        if ($price -match '^\s*(?<amount>\d+(?:[,.]\s*\d{1,2})?)\s*(?:€|EUR)?\s*$') {
            $amount=$Matches.amount.Replace('.',',') -replace '\s+',''
            $record=$products[$key]
            if (!@($record.Precios | Where-Object { $_.Formato -eq $format -and $_.Precio -eq $amount }).Count) {
                $record.Precios.Add([pscustomobject]@{Formato=$format;Precio=$amount})
            }
        }
    }
    foreach ($product in $products.Values) {
        $product.Precios=$product.Precios.ToArray()
        $product
    }
}

function Resolve-CatalogDocumentAddons($Rows) {
    $products=@($Rows | Where-Object Categoria -notmatch '^(?:suplementos|añadidos|extras)\s+para\s+')
    foreach ($row in $Rows) {
        if ($row.Categoria -notmatch '^(?:suplementos|añadidos|extras)\s+para\s+(?<target>.+)$') { continue }
        $target=$Matches.target.Trim()
        $matches=@($products | Where-Object { $_.Producto -eq $target -or $_.Categoria -eq $target })
        if (!$matches.Count -or $row.Precios.Count -ne 1) {
            throw "Revisa el destino y el precio del añadido «$($row.Producto)»."
        }
        foreach ($product in $matches) {
            $addons=@($product.Addons | Where-Object {$_})
            $previous=$addons | Where-Object Name -eq $row.Producto | Select-Object -First 1
            if ($previous -and $previous.Price -ne $row.Precios[0].Precio) {
                throw "El añadido «$($row.Producto)» tiene dos precios para «$($product.Producto)»."
            }
            if (!$previous) {
                $addons+= [pscustomobject]@{Name=$row.Producto;Price=$row.Precios[0].Precio}
                $product | Add-Member -NotePropertyName Addons -NotePropertyValue $addons -Force
            }
        }
    }
    $products
}

function Read-CatalogFile($Path) {
    $ErrorActionPreference = 'Stop'
    $extension = [IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -eq '.csv') {
        $records = @(Import-Csv -LiteralPath $Path -Delimiter ';' -Encoding UTF8)
        if (!$records.Count) { return }
        $headers = @($records[0].PSObject.Properties.Name)
        $rows = @(& {
            ,$headers
            foreach ($record in $records) { ,@($headers | ForEach-Object { $record.$_ }) }
        })
        Resolve-CatalogDocumentAddons @(ConvertFrom-CatalogDocumentTable $rows)
    } elseif ($extension -in @('.docx', '.xlsx')) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $package = [IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $rows = @(if ($extension -eq '.docx') { Read-WordRows $package } else { Read-ExcelRows $package })
            Resolve-CatalogDocumentAddons @(ConvertFrom-CatalogDocumentTable $rows)
        } finally { $package.Dispose() }
    } elseif ($extension -in @('.pdf', '.jpg', '.jpeg', '.png', '.bmp', '.tiff', '.tif')) {
        if ($extension -eq '.pdf') {
            $profilesPath=Join-Path $PSScriptRoot 'CartaPdfVerificada.json'
            if (Test-Path -LiteralPath $profilesPath) {
                $profile=[IO.File]::ReadAllText($profilesPath) | ConvertFrom-Json
                if ($profile.sha256 -eq (Get-CatalogDocumentHash $Path)) {
                    Resolve-CatalogDocumentAddons @(ConvertFrom-CatalogDocumentTable $profile.rows)
                    return
                }
            }
        }
        $rows = @(Read-VisualRows $Path)
        $invoices = @($rows | Where-Object { $_ -isnot [array] -and $_.DesdeFactura })
        if ($invoices.Count) {
            $products = @($invoices | Where-Object Producto | Group-Object Producto | ForEach-Object { $_.Group[0] })
            $cropInfo = $invoices | Where-Object CropBottom | Select-Object -First 1
            if ($cropInfo -and $extension -in @('.jpg','.jpeg','.png','.bmp')) {
                $retry = @(Read-CroppedCatalogInvoice $Path $cropInfo)
                if ($retry.Count -gt $products.Count) { $products = $retry }
            }
            if (!$products.Count) { throw 'Se detectó una factura o un albarán, pero no se pudo leer su columna de productos.' }
            $products
        } elseif (@($rows | Where-Object CatalogVariantCells).Count) {
            Resolve-CatalogDocumentAddons @(ConvertFrom-CatalogVariantRows ($rows | Where-Object CatalogVariantCells) $Path)
        } else {
            Resolve-CatalogDocumentAddons @(& { foreach ($row in $rows) { ,$row } } | ConvertTo-CatalogRows)
        }
    } else { throw 'Formato no admitido. Usa PDF, DOCX, XLSX o una imagen compatible.' }
}
