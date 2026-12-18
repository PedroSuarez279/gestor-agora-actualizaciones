function Get-AgoraInvoiceRulePath {
    Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'GestorCatalogoAgora\reglas-albaranes.json'
}

function Read-AgoraInvoiceRules([string]$LocalPath) {
    $path=Get-AgoraInvoiceRulePath
    if ([IO.File]::Exists($path)) { [IO.File]::ReadAllText($path) | ConvertFrom-Json -ErrorAction Stop }
    if ($LocalPath -and $LocalPath -ne $path -and [IO.File]::Exists($LocalPath)) {
        [IO.File]::ReadAllText($LocalPath) | ConvertFrom-Json -ErrorAction Stop
    }
}

function Set-AgoraInvoiceRule($Owner,$ProductRow,[string]$LocalPath) {
    $raw=[string]$ProductRow.Tag.InvoiceDescription
    if (!$raw) {
        $raw=[Microsoft.VisualBasic.Interaction]::InputBox('Escribe la descripción tal como aparece en el albarán.','Guardar equivalencia').Trim()
        if (!$raw) { return }
        $ProductRow=$null
    }
    $suggestion=if ($ProductRow) { [string]$ProductRow.Cells[0].Value } else { ConvertTo-CatalogInvoiceProductName $raw '' }
    $name=[Microsoft.VisualBasic.Interaction]::InputBox("Nombre para «$raw» en futuras importaciones.",'Guardar equivalencia',$suggestion).Trim().ToUpperInvariant()
    if (!$name) { return }
    if ($name.Length -gt 120) { throw 'El nombre admite hasta 120 caracteres.' }
    $rulePath=if($LocalPath){$LocalPath}else{Get-AgoraInvoiceRulePath}
    $rules=@(if([IO.File]::Exists($rulePath)){[IO.File]::ReadAllText($rulePath) | ConvertFrom-Json -ErrorAction Stop | Where-Object { (Get-CatalogNameKey $_.Description) -ne (Get-CatalogNameKey $raw) }})
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($rulePath))
    Save-CatalogDraft $rulePath ($rules+@(@{Description=$raw;Name=$name}))
    if ($ProductRow) { $ProductRow.Cells[0].Value=$name }
    "Equivalencia guardada para «$raw»."
}

function Show-AgoraGlobalSearch($Owner,$ConnectionString,$Destination) {
    $products=@(Read-AgoraCatalog $ConnectionString)
    $groups=@((Get-AgoraTemplateSnapshot $ConnectionString).Groups)
    $dialog=New-CatalogDialog $Owner 'Buscar productos en Ágora' $Destination
    try {
        $filter=[Windows.Forms.TextBox]::new()
        $filter.SetBounds(24,104,974,28)
        $filter.Anchor='Top, Left, Right'
        $filter.AccessibleName='Buscar por nombre, categoría o formato'
        $list=[Windows.Forms.ListBox]::new()
        $list.SetBounds(24,147,300,430)
        $list.Anchor='Top, Bottom, Left'
        $details=[Windows.Forms.TextBox]::new()
        $details.Multiline=$true
        $details.ReadOnly=$true
        $details.ScrollBars='Vertical'
        $details.SetBounds(340,147,658,430)
        $details.Anchor='Top, Bottom, Left, Right'
        $hits=[Collections.Generic.List[object]]::new()
        $refresh={
            $key=Get-CatalogNameKey $filter.Text
            $list.BeginUpdate()
            try {
                $list.Items.Clear()
                $hits.Clear()
                $details.Clear()
                foreach($product in $products) {
                    $terms=@($product.Name; $product.family; $product.categories.name; $product.formats.label)
                    if ($key -and !(($terms | ForEach-Object { Get-CatalogNameKey $_ }) -match [regex]::Escape($key))) { continue }
                    $hits.Add($product)
                    [void]$list.Items.Add([string]$product.Name)
                }
                if ($list.Items.Count) { $list.SelectedIndex=0 }
            } finally { $list.EndUpdate() }
        }
        $list.Add_SelectedIndexChanged({
            if ($list.SelectedIndex -lt 0) { return }
            $product=$hits[$list.SelectedIndex]
            $details.Text=@(
                $product.Name
                "Familia · $($product.family)"
                "Categorías · $($product.categories.name -join ', ')"
                "Preparación · $($product.preparationType) / $($product.preparationOrder)"
                foreach ($variant in @($product.formats | Where-Object sellable)) {
                    ''
                    $formatName=Get-MaintenanceSaleFormat ([pscustomobject]@{Product=$product.Name;FormatName=$variant.name;Label=$variant.label;IsBase=$variant.isBase})
                    $formatName
                    foreach ($price in $variant.prices) {
                        $amount=if ($null -eq $price.price) {'Sin precio'} else {"$($price.price) €"}
                        "   $($price.tariff) · $amount"
                    }
                    foreach ($group in @($groups | Where-Object { $_.Product -eq $product.Name -and $_.FormatName -eq $variant.name })) {
                        "   $($group.Name) ($($group.MinAddins)–$($group.MaxAddins)) · $($group.Options.FormatName -join ', ')"
                    }
                }
            ) -join [Environment]::NewLine
        })
        $filter.Add_TextChanged({ & $refresh })
        $dialog.Controls.AddRange(@($filter,$list,$details))
        & $refresh
        $dialog.ActiveControl=$filter
        [void]$dialog.ShowDialog($Owner)
    } finally { $dialog.Dispose() }
}

function Copy-AgoraCenterDraft($Source,[string]$Name,$Parts) {
    [pscustomobject]@{
        Name=$Name
        Offers=@(if ('Offers' -in $Parts) { $Source.Offers })
        AvailableCategories=@($Source.AvailableCategories | Where-Object { $_ })
        Tables=@(if ('Tables' -in $Parts) {
            foreach ($table in $Source.Tables) {
                [pscustomobject]@{Name=$table.Name;Seats=$table.Seats;X=$table.X;Y=$table.Y;Shape=$table.Shape;NeedsReview=$table.NeedsReview;OutsidePlan=$table.OutsidePlan}
            }
        })
        Tariff=if ('Tariff' -in $Parts) { [string]$Source.Tariff } else { '' }
        CopyRoutesFrom=if ('Routes' -in $Parts) { [int]$Source.AgoraId } else { 0 }
        CopySourceDestination=[string]$Source.AgoraSource
        IsCenterCopy=$true
    }
}

function New-AgoraBatchAddinGroup($Owner,$ConnectionString,$Product) {
    $variants=@($Product.Prices | Where-Object { $_.Format -and $_.Format -ne 'Por definir' })
    if (!$variants.Count) { throw 'El producto necesita un formato de venta definido.' }
    $label=Select-AgoraUserProfile $Owner @($variants.Format) "Formato de $($Product.Name)"
    if (!$label) { return }
    $available=@(Read-AgoraJson $ConnectionString @'
SELECT p.Name AS Product,f.Name AS FormatName,f.IsBase,
 JSON_QUERY((SELECT pl.Name AS Tariff,fp.Addin AS Amount FROM dbo.SaleFormatPrice fp
      JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
      WHERE fp.SaleFormatId=f.Id AND fp.Addin IS NOT NULL FOR JSON PATH)) AS Prices
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL AND p.Type=N'P'
WHERE f.DeletionDate IS NULL AND f.SaleableAsAddin=1 ORDER BY p.Name,f.Name FOR JSON PATH;
'@ | Where-Object Product -ne $Product.Name)
    if (!$available.Count) { throw 'Ágora no tiene productos disponibles como añadidos.' }
    $options=@(foreach($option in $available) {
        [pscustomobject]@{Name="$($option.Product) · $($option.FormatName)";Option=$option}
    })
    $selected=@(Select-AgoraOpsRows $Owner 'Añadidos que quieres ofrecer' $options -MarkAll)
    if (!$selected.Count) { return }
    $name=[Microsoft.VisualBasic.Interaction]::InputBox('Nombre del grupo de añadidos.','Preparar añadidos').Trim()
    if (!$name) { return }
    if ($name.Length -gt 100) { throw 'El nombre del grupo admite hasta 100 caracteres.' }
    $range=[Microsoft.VisualBasic.Interaction]::InputBox('Mínimo y máximo de añadidos, separados por un guion.','Selección en el TPV','0-1').Trim()
    if (!$range) { return }
    if ($range -notmatch '^(?<min>\d{1,2})\s*-\s*(?<max>\d{1,2})$') { throw 'Escribe un mínimo y un máximo, por ejemplo 0-1.' }
    $min=[int]$Matches.min
    $max=[int]$Matches.max
    if ($min -gt $max -or $max -lt 1 -or $max -gt $selected.Count) { throw 'El máximo debe estar entre 1 y el número de opciones. El mínimo no puede superar al máximo.' }
    $isBase=$label -in 'Plato único','Unidad'
    [pscustomobject]@{
        Name=$name;Product=$Product.Name;IsBase=$isBase
        FormatName=if ($isBase) { $Product.Name } else { "$($Product.Name) · $label" }
        MinAddins=$min;MaxAddins=$max;AdditionMode=0;UsePreparationType=0
        Options=@(for ($i=0;$i -lt $selected.Count;$i++) {
            $option=$selected[$i].Option
            @{Product=$option.Product;FormatName=$option.FormatName;IsBase=$option.IsBase;Position=$i;Prices=@($option.Prices)}
        })
    }
}

function New-AgoraBatchTemplate($Draft,$Published,$Groups) {
    $reference=@{}
    foreach ($product in $Published) { $reference[[string]$product.Name]=$product }
    $items=@(foreach($item in $Draft.Products) {
        $tariffPrices=@()
        $changes=@()
        $product=$reference[[string]$item.Name]
        foreach ($variant in $item.Prices) {
            if ($variant.Tariffs.Count) {
                $tariffPrices+=@(foreach($rate in $variant.Tariffs){
                    @{Format=$variant.Format;Tariff=$rate.Name;Price=[string]$rate.Price}
                })
                continue
            }
            $matching=@(if($item.Source -eq 'Ágora' -and $product){
                foreach($saleFormat in $product.formats) {
                    if(!$saleFormat.sellable){continue}
                    $label=Get-MaintenanceSaleFormat ([pscustomobject]@{
                        Product=$product.Name;FormatName=$saleFormat.name;Label=$saleFormat.label;IsBase=$saleFormat.isBase
                    })
                    if((Get-CatalogNameKey $label) -eq (Get-CatalogNameKey $variant.Format)){ $saleFormat }
                }
            })
            $firstPrice=if ($matching.Count -eq 1) { $matching[0].prices | Select-Object -First 1 }
            if ($matching.Count -eq 1 -and $null -ne $firstPrice.price -and
                ([string]$variant.Price).Trim() -and [decimal](Convert-ServicePrice $variant.Price) -eq [decimal]$firstPrice.price) {
                $tariffPrices+=@(foreach($price in $matching[0].prices) {
                    if ($null -ne $price.price) {
                        @{Format=$variant.Format;Tariff=$price.tariff;Price=([decimal]$price.price).ToString('0.##',[Globalization.CultureInfo]::InvariantCulture)}
                    }
                })
            } else { $changes+=@($variant) }
        }
        [pscustomobject]@{
            Name=$item.Name;Category=$item.Category;Family=$item.Family;Parent=$item.Parent;Source=$item.Source
            PreparationType=$item.PreparationType;PreparationOrder=$item.PreparationOrder;Color=$item.Color;AllergenNote=$item.AllergenNote
            Ingredients=$item.Ingredients;Addons=@($item.Addons | Where-Object {$_})
            Prices=@($item.Prices);PriceChanges=@($changes+$tariffPrices)
        }
    })
    @{Kind='Carta';Version=1;Products=$items;Groups=@($Groups)}
}

function Read-AgoraBatchPrices($ConnectionString,[int]$ProductId=0) {
    Read-AgoraJson $ConnectionString @"
SELECT f.Id AS FormatId,p.Name AS Product,f.Name AS FormatName,f.StyleText AS Label,f.IsBase,
 pl.Id AS TariffId,pl.Name AS Tariff,fp.Main AS Before,CONVERT(varchar(33),fp.UpdatedAt,121) AS Stamp
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.Type=N'P' AND p.DeletionDate IS NULL
CROSS JOIN dbo.PriceList pl
LEFT JOIN dbo.SaleFormatPrice fp ON fp.SaleFormatId=f.Id AND fp.PriceListId=pl.Id
WHERE f.DeletionDate IS NULL AND f.SaleableAsMain=1 AND pl.DeletionDate IS NULL
  AND ($ProductId=0 OR p.Id=$ProductId)
ORDER BY p.Name,f.Id,pl.Id FOR JSON PATH;
"@
}

function Get-AgoraBatchActions($ConnectionString,$Template) {
    foreach($warning in @($Template.Warnings | Where-Object {$_})){
        @{Kind='Revisar';Name=$warning.Name;Detail=$warning.Detail}
    }
    $remote=@(Read-AgoraCatalog $ConnectionString)
    $known=Get-AgoraImportNames $remote
    $tariffs=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PriceList WHERE DeletionDate IS NULL FOR JSON PATH;')
    $prices=@(Read-AgoraBatchPrices $ConnectionString)
    $pricesByProduct=@{}
    foreach ($group in @($prices | Group-Object Product)) { $pricesByProduct[$group.Name]=@($group.Group) }
    foreach ($item in $Template.Products) {
        $name=[string]$item.Name
        if (!$known.Exact.ContainsKey($name)) {
            if ($known.Keys.ContainsKey((Get-CatalogNameKey $name))) {
                @{Kind='Revisar';Name=$name;Detail='Hay una coincidencia aproximada. Revisa el nombre en esta sede.'}
            } else {
                $requested=if ($item.PSObject.Properties['PriceChanges'] -or ($item -is [Collections.IDictionary] -and $item.Contains('PriceChanges'))) { $item.PriceChanges } else { $item.Prices }
                $scoped=@($requested | Where-Object Tariff)
                $initialPrices=@(foreach($variant in $item.Prices) {
                    $initial=if ($variant.Format -notin $scoped.Format) { $variant.Price } else { '' }
                    @{Format=$variant.Format;Price=$initial}
                })
                @{Kind='Alta';Name=$name;Detail="$($item.Category) · $(@($item.Prices).Count) formatos";Data=$item;InitialPrices=$initialPrices}
                foreach ($variant in $scoped) {
                    if (!([string]$variant.Price).Trim()) { continue }
                    if ($variant.Tariff -notin $tariffs.Name) {
                        @{Kind='Revisar';Name="$name · $($variant.Format)";Detail="Tarifa «$($variant.Tariff)» ausente en esta sede."}
                        continue
                    }
                    $amount=Convert-ServicePrice $variant.Price
                    @{Kind='Precio';Name="$name · $($variant.Format)";Detail="$($variant.Tariff) · tras el alta → $amount €";Data=$variant;Amount=$amount;AfterCreate=$name}
                }
            }
            continue
        }
        $requested=if ($item.PSObject.Properties['PriceChanges'] -or ($item -is [Collections.IDictionary] -and $item.Contains('PriceChanges'))) { $item.PriceChanges } else { $item.Prices }
        foreach ($variant in $requested) {
            if (!([string]$variant.Price).Trim()) { continue }
            $amount=Convert-ServicePrice ([string]$variant.Price)
            $formatKey=Get-CatalogNameKey $variant.Format
            if ($formatKey -in 'unidad','platounico') { $formatKey='platounico' }
            $matches=@($pricesByProduct[$name] | Where-Object { (Get-CatalogNameKey (Get-MaintenanceSaleFormat $_)) -eq $formatKey })
            if (@($matches.FormatId | Select-Object -Unique).Count -ne 1) {
                @{Kind='Revisar';Name="$name · $($variant.Format)";Detail='Formato ausente o ambiguo en esta sede.'}
                continue
            }
            if ($variant.Tariff) {
                $matches=@($matches | Where-Object Tariff -eq $variant.Tariff)
                if ($matches.Count -ne 1) {
                    @{Kind='Revisar';Name="$name · $($variant.Format)";Detail="Tarifa «$($variant.Tariff)» ausente o ambigua."}
                    continue
                }
            }
            foreach ($price in $matches) {
                if ($null -ne $price.Before -and [decimal]$price.Before -eq [decimal]$amount) { continue }
                $old=if ($null -eq $price.Before) {'Sin precio'} else {"$($price.Before) €"}
                @{Kind='Precio';Name="$name · $($variant.Format)";Detail="$($price.Tariff) · $old → $amount €";Data=$price;Amount=$amount}
            }
        }
    }

    $existing=@((Get-AgoraTemplateSnapshot $ConnectionString).Groups)
    foreach ($group in $Template.Groups) {
        $found=@($existing | Where-Object {
            $_.Product -eq $group.Product -and $_.Name -eq $group.Name -and
            (($_.IsBase -and $group.IsBase) -or $_.FormatName -eq $group.FormatName)
        })
        if ($found.Count) { continue }
        @{Kind='Añadidos';Name="$($group.Product) · $($group.Name)";Detail="$($group.Options.FormatName -join ', ')";Data=$group}
    }
}

function Get-AgoraGroupVerification($ConnectionString,$Expected) {
    $groups=@((Get-AgoraTemplateSnapshot $ConnectionString).Groups | Where-Object {
        $_.Product -eq $Expected.Product -and $_.Name -eq $Expected.Name -and
        (($_.IsBase -and $Expected.IsBase) -or $_.FormatName -eq $Expected.FormatName)
    })
    if ($groups.Count -ne 1) { 'No se encontró un grupo único de añadidos'; return }
    $group=$groups[0]
    if (!$group.AskForAddins) { 'El formato no solicita añadidos automáticamente' }
    if ($group.MinAddins -ne $Expected.MinAddins -or $group.MaxAddins -ne $Expected.MaxAddins) {
        "Límites esperados $($Expected.MinAddins)–$($Expected.MaxAddins), leídos $($group.MinAddins)–$($group.MaxAddins)"
    }
    foreach ($option in $Expected.Options) {
        $matches=@($group.Options | Where-Object { $_.Product -eq $option.Product -and
            (($_.IsBase -and $option.IsBase) -or $_.FormatName -eq $option.FormatName) })
        if ($matches.Count -ne 1) { "Falta el añadido $($option.Product) · $($option.FormatName)"; continue }
        foreach ($rate in $option.Prices) {
            $actual=$matches[0].Prices | Where-Object Tariff -eq $rate.Tariff | Select-Object -First 1
            if ($null -eq $actual.Amount -or [decimal]$actual.Amount -ne [decimal]$rate.Amount) {
                "$($option.Product) · $($rate.Tariff) · esperado $($rate.Amount) €, leído $(if($null -eq $actual.Amount){'sin precio'}else{$actual.Amount})"
            }
        }
    }
    if ($group.Options.Count -ne $Expected.Options.Count) { 'El número de opciones del grupo difiere' }
}

function Get-AgoraCreatedFormatVerification($ConnectionString,[int]$ProductId,$Expected) {
    $actual=@(Read-AgoraBatchPrices $ConnectionString $ProductId)
    $keys=@($actual | ForEach-Object {Get-CatalogNameKey (Get-MaintenanceSaleFormat $_)} | Sort-Object -Unique)
    foreach ($variant in $Expected) {
        $key=Get-CatalogNameKey $variant.Format
        if ($key -eq 'unidad') { $key='platounico' }
        $rows=@($actual | Where-Object {(Get-CatalogNameKey (Get-MaintenanceSaleFormat $_)) -eq $key})
        if (@($rows.FormatId | Sort-Object -Unique).Count -ne 1) { "$($variant.Format) · formato inexistente o ambiguo"; continue }
        if ([string]$variant.Price) {
            foreach ($rate in $rows) {
                if ($null -eq $rate.Before -or [decimal]$rate.Before -ne [decimal](Convert-ServicePrice $variant.Price)) {
                    "$($variant.Format) · $($rate.Tariff) · esperado $($variant.Price) €, leído $(if($null -eq $rate.Before){'sin precio'}else{$rate.Before})"
                }
            }
        }
    }
    if ($keys.Count -ne @($Expected).Count) { 'El número de formatos vendibles difiere' }
}

function Invoke-AgoraBatchAction($ConnectionString,$Action,$CreatedProducts) {
    switch ($Action.Kind) {
        'Alta' {
            $item=$Action.Data
            $row=[pscustomobject]@{
                Cells=@($item.Name,$item.Category,$item.Family,$item.Parent,$item.Source,$item.PreparationType,$item.PreparationOrder | ForEach-Object { @{Value=$_} })
                Tag=[pscustomobject]@{Alergenos=$item.AllergenNote}
            }
            $variants=@(foreach($variant in $Action.InitialPrices){
                [pscustomobject]@{Tag=$row;Cells=@(@{Value=$item.Name},@{Value=$variant.Format},@{Value=$variant.Price})}
            })
            $colors=@{}
            if ($item.Color -match '^0xFF([0-9a-f]{6})$') {
                $colors[(Get-CatalogGroup $row).Key]=[Drawing.ColorTranslator]::FromHtml("#$($Matches[1])")
            }
            $index=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.Allergen FOR JSON PATH;') |
                Group-Object -Property { Get-CatalogNameKey $_.Name } -AsHashTable
            $allergens=@(Resolve-CatalogAllergens ([string]$item.AllergenNote) $index)
            $values=New-AgoraDirectImportValues $row $variants $colors $allergens
            $connection=[Data.Odbc.OdbcConnection]::new($ConnectionString)
            try {
                $connection.Open()
                $id=Invoke-AgoraDirectImport $connection $values ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ImportacionDirecta.sql')))
                if (!$id) { throw 'El producto ya existe. Vuelve a revisar la publicación.' }
                $CreatedProducts[$Action.Name]=[Math]::Abs($id)
                Confirm-AgoraPublished { Get-AgoraCreatedFormatVerification $ConnectionString ([Math]::Abs($id)) $Action.InitialPrices }
            } finally { $connection.Dispose() }
        }
        'Precio' {
            $price=$Action.Data
            if ($Action.AfterCreate) {
                $productId=[int]$CreatedProducts[$Action.AfterCreate]
                if (!$productId) { throw 'Completa el alta de este producto antes de aplicar el precio.' }
                $targetPrices=@(Read-AgoraBatchPrices $ConnectionString $productId)
                $key=Get-CatalogNameKey $Action.Data.Format
                if ($key -eq 'unidad') { $key='platounico' }
                $matches=@($targetPrices | Where-Object {
                    $_.Tariff -eq $Action.Data.Tariff -and (Get-CatalogNameKey (Get-MaintenanceSaleFormat $_)) -eq $key
                })
                if ($matches.Count -ne 1) { throw 'El formato o la tarifa no se pudo identificar después del alta.' }
                $price=$matches[0]
                if ($null -ne $price.Before) { throw 'El formato ya tiene un precio. Vuelve a revisar la publicación.' }
            }
            $request=New-ServiceXml 'photoPrices' @{}
            $node=Add-AgoraOpsElement $request 'item' @{format=$price.FormatId;tariff=$price.TariffId;amount=$Action.Amount}
            if ($price.Stamp) { $node.SetAttribute('stamp',[string]$price.Stamp) }
            if ($null -ne $price.Before) {
                $node.SetAttribute('before',([decimal]$price.Before).ToString([Globalization.CultureInfo]::InvariantCulture))
            }
            [void](Invoke-AgoraXmlSql $ConnectionString 'MantenimientoAgora.sql' $request.OuterXml)
            $Action.PublishedPrice=@{FormatId=$price.FormatId;TariffId=$price.TariffId;Tariff=$price.Tariff;Name=$Action.Name;
                Before=$price.Before;Published=$Action.Amount;AfterStamp=$null;Restored=$false}
            Confirm-AgoraPublished {
                $seen=Read-AgoraPublishedPrice $ConnectionString $price.FormatId $price.TariffId
                $Action.PublishedPrice.AfterStamp=$seen.Stamp
                if ($null -eq $seen.Amount -or [decimal]$seen.Amount -ne [decimal]$Action.Amount) {
                    "$($price.Tariff) · esperado $(Format-AgoraReviewPrice $Action.Amount), leído $(Format-AgoraReviewPrice $seen.Amount)"
                }
            }
        }
        'Añadidos' {
            $request=New-AgoraOpsTemplateRequest @{Groups=@($Action.Data)} @('Groups')
            $request.DocumentElement.SetAttribute('requireAllOptions','1')
            $nodes=$request.SelectNodes('/template/group/item')
            for ($i=0;$i -lt $nodes.Count;$i++) {
                foreach($price in $Action.Data.Options[$i].Prices) {
                    if ($price.Tariff -and $null -ne $price.Amount) {
                        $amount=([decimal]$price.Amount).ToString([Globalization.CultureInfo]::InvariantCulture)
                        [void](Add-AgoraOpsElement $request 'price' @{tariff=$price.Tariff;amount=$amount} $nodes[$i])
                    }
                }
            }
            $count=Invoke-AgoraXmlSql $ConnectionString 'PlantillasAgora.sql' $request.OuterXml
            if (!$count) { throw 'No se encontró el formato del plato o faltan opciones de añadido activas en esta sede.' }
            Confirm-AgoraPublished { Get-AgoraGroupVerification $ConnectionString $Action.Data }
        }
    }
}

function Get-AgoraBatchExceptionKey($Action) {
    $tariff=if ($Action.Kind -eq 'Precio') { [string]$Action.Data.Tariff }
    $format=if ($Action.Kind -eq 'Añadidos') { [string]$Action.Data.FormatName }
    ConvertTo-Json -InputObject @($Action.Kind,$Action.Name,$tariff,$format) -Compress
}

function Read-AgoraPublishedPrice($ConnectionString,[int]$FormatId,[int]$TariffId) {
    $rows=@(Read-AgoraJson $ConnectionString @"
SELECT fp.Main AS Amount,CONVERT(varchar(33),fp.UpdatedAt,121) AS Stamp
FROM dbo.SaleFormatPrice fp JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
JOIN dbo.SaleFormat f ON f.Id=fp.SaleFormatId AND f.DeletionDate IS NULL AND f.SaleableAsMain=1
WHERE fp.SaleFormatId=$FormatId AND fp.PriceListId=$TariffId FOR JSON PATH;
"@)
    if($rows.Count -ne 1 -or !$rows[0].Stamp){throw 'El precio actual no se pudo identificar en Ágora.'}
    $rows[0]
}

function Format-AgoraReviewPrice($Amount) {
    if($null -eq $Amount -or [string]$Amount -eq ''){return 'Sin precio'}
    ([decimal]$Amount).ToString('0.00',[Globalization.CultureInfo]::GetCultureInfo('es-ES'))+' €'
}

function Undo-AgoraReviewPrice($Owner,$ConnectionString,$Destination,$Receipt) {
    $current=Read-AgoraPublishedPrice $ConnectionString $Receipt.FormatId $Receipt.TariffId
    $changed=!$Receipt.AfterStamp -or $current.Stamp -ne $Receipt.AfterStamp -or
        ($null -eq $current.Amount -or [decimal]$current.Amount -ne [decimal]$Receipt.Published)
    $message=@(
        "$($Receipt.Name) · $($Receipt.Tariff)"
        $Destination
        "Antes de publicar · $(Format-AgoraReviewPrice $Receipt.Before)"
        "Importe publicado · $(Format-AgoraReviewPrice $Receipt.Published)"
        "Importe actual en Ágora · $(Format-AgoraReviewPrice $current.Amount)"
        if($changed){'El importe o su registro difiere de lo publicado. Confirma si quieres sustituir el valor actual.'}
        '¿Recuperar el importe anterior?'
    ) -join [Environment]::NewLine
    if([Windows.Forms.MessageBox]::Show($Owner,$message,'Deshacer cambio de precio','YesNo','Question','Button2') -ne 'Yes'){return}
    $request=New-ServiceXml 'photoPrices' @{undo='1'}
    $attributes=@{format=$Receipt.FormatId;tariff=$Receipt.TariffId;stamp=$current.Stamp}
    if($null -ne $Receipt.Before){$attributes.amount=([decimal]$Receipt.Before).ToString([Globalization.CultureInfo]::InvariantCulture)}
    if($null -ne $current.Amount){$attributes.before=([decimal]$current.Amount).ToString([Globalization.CultureInfo]::InvariantCulture)}
    [void](Add-AgoraOpsElement $request 'item' $attributes)
    $audit=Start-AgoraHistory $Destination 'Deshacer precio publicado' $Receipt.Name @{Tarifa=$Receipt.Tariff;Anterior=$current.Amount;Restaurado=$Receipt.Before}
    [void](Invoke-AgoraXmlSql $ConnectionString 'MantenimientoAgora.sql' $request.OuterXml)
    $status=Confirm-AgoraPublished {
        $restored=Read-AgoraPublishedPrice $ConnectionString $Receipt.FormatId $Receipt.TariffId
        if (($null -eq $restored.Amount) -ne ($null -eq $Receipt.Before) -or
            ($null -ne $Receipt.Before -and [decimal]$restored.Amount -ne [decimal]$Receipt.Before)) {
            "Leído $(Format-AgoraReviewPrice $restored.Amount)"
        }
    }
    Complete-AgoraHistory $audit @{Resultado=$status}
    "Precio restaurado · $status"
}

function Assert-AgoraPrivateServer([string]$Server) {
    if ($Server -notmatch '^(?:tcp:)?([a-z0-9][a-z0-9.-]*)(?:\\[a-z0-9_]+|,\d{1,5})?$') { throw 'Usa el nombre interno del servidor de la red privada.' }
    $addresses=@([Net.Dns]::GetHostAddresses($Matches[1]))
    if (!$addresses.Count) { throw 'Servidor sin dirección. Comprueba la conexión a la red del local.' }
    foreach($address in $addresses){
        if ($address.ToString() -notmatch '^(10\.|192\.168\.|172\.(1[6-9]|2[0-9]|3[01])\.|100\.(6[4-9]|[7-9][0-9]|1[01][0-9]|12[0-7])\.)'){
            throw 'El destino debe estar en una red privada IPv4. Comprueba la red del local y el servidor indicado.'
        }
    }
}

function Get-AgoraTargetIdentity($ConnectionString,$ExpectedDatabase) {
    $db=[Data.Odbc.OdbcConnection]::new($ConnectionString)
    try {
        $db.ConnectionTimeout=6
        $db.Open()
        if ($db.Database -ne $ExpectedDatabase -or !(Get-AgoraImportSchemaCheck $db).Compatible) { throw 'Base de destino incorrecta o incompatible.' }
        $cmd=$db.CreateCommand()
        try {
            $cmd.CommandText="SELECT CONVERT(nvarchar(128),SERVERPROPERTY('ServerName')) + N' / ' + DB_NAME()"
            $identity=[string]$cmd.ExecuteScalar()
            if (!$identity) { throw 'No se pudo identificar la instalación.' }
            $identity
        } finally { $cmd.Dispose() }
    } finally { $db.Dispose() }
}

function Confirm-AgoraRemoteBackup($ConnectionString,$TargetIdentity) {
    $builder=[Data.Odbc.OdbcConnectionStringBuilder]::new($ConnectionString)
    Assert-AgoraPrivateServer $builder['Server']
    if ((Get-AgoraTargetIdentity $ConnectionString $builder['Database']) -ne $TargetIdentity) { throw 'El destino ha cambiado.' }
    $backup=New-AgoraFullDatabaseBackup $ConnectionString
    if (!$backup) { throw 'Copia sin confirmar.' }
    $backup
}

function Show-AgoraBatchReview($Owner,$ConnectionString,$Template,$Destination,[string]$SiteKey=$Destination,[switch]$PassThru,[switch]$SkipAutomaticPersonalization,[string]$TargetIdentity) {
    $exceptionPath=Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'GestorCatalogoAgora\excepciones-carta.json'
    $savedExceptions=@(if ([IO.File]::Exists($exceptionPath)) { [IO.File]::ReadAllText($exceptionPath) | ConvertFrom-Json -ErrorAction Stop })
    $excepted=@($savedExceptions | Where-Object Site -eq $SiteKey | ForEach-Object Key)
    $ErrorActionPreference='Stop'
    $actions=@(Get-AgoraBatchActions $ConnectionString $Template)
    $dialog=New-CatalogDialog $Owner 'Revisar publicación de carta' $Destination
    try {
        $reviewGrid=New-CatalogGrid
        $reviewGrid.SetBounds(24,104,974,450)
        [void]$reviewGrid.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
        $reviewGrid.Columns[0].HeaderText='Aplicar'
        $reviewGrid.Columns[0].FillWeight=38
        foreach($heading in 'Operación','Producto o formato','Tarifa o detalle','Resultado','Antes','Después'){
            $column=$reviewGrid.Columns[$reviewGrid.Columns.Add('', $heading)]
            $column.ReadOnly=$true
        }
        foreach($action in $actions){
            $i=$reviewGrid.Rows.Add(@(($action.Kind -ne 'Revisar' -and (Get-AgoraBatchExceptionKey $action) -notin $excepted),$action.Kind,$action.Name,$action.Detail,'Pendiente'))
            $reviewGrid.Rows[$i].Tag=$action
            if ($action.Kind -eq 'Precio') {
                $reviewGrid.Rows[$i].Cells[3].Value=$action.Data.Tariff
                $reviewGrid.Rows[$i].Cells[5].Value=Format-AgoraReviewPrice $action.Data.Before
                $reviewGrid.Rows[$i].Cells[6].Value=Format-AgoraReviewPrice $action.Amount
                $reviewGrid.Rows[$i].Cells[6].Style.BackColor=[Drawing.Color]::FromArgb(219,240,232)
            }
            if ($action.Kind -eq 'Revisar') {
                $reviewGrid.Rows[$i].Cells[0].ReadOnly=$true
                $reviewGrid.Rows[$i].Cells[4].Value='Revisión manual'
            }
        }
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(24,560,974,24)
        $hint.Anchor='Bottom, Left, Right'
        $hint.Text=if ($actions.Count) {'Desmarca lo que quieras conservar en esta sede. Las filas con error se pueden reintentar.'} else {'La carta coincide con esta sede.'}
        $saveExceptions=New-CatalogAction 'Guardar exclusiones de esta sede' 24 591 250
        $saveExceptions.Anchor='Bottom, Left'
        $saveExceptions.Add_Click({
            try {
                if (!$reviewGrid.EndEdit()) { return }
                $latest=@(if ([IO.File]::Exists($exceptionPath)) { [IO.File]::ReadAllText($exceptionPath) | ConvertFrom-Json -ErrorAction Stop })
                $editable=@($reviewGrid.Rows | Where-Object { !$_.Cells[0].ReadOnly })
                $keys=@($editable | ForEach-Object { Get-AgoraBatchExceptionKey $_.Tag })
                $updated=@($latest | Where-Object { $_.Site -ne $SiteKey -or $_.Key -notin $keys })
                $updated+=@(foreach($row in @($editable | Where-Object { !$_.Cells[0].Value })){
                    @{Site=$SiteKey;Key=(Get-AgoraBatchExceptionKey $row.Tag)}
                })
                [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($exceptionPath))
                Save-CatalogDraft $exceptionPath $updated
                $hint.Text='Exclusiones guardadas para esta sede.'
            } catch { $hint.Text=$_.Exception.GetBaseException().Message }
        })
        $publish=New-CatalogAction 'Publicar marcados' 810 591 188 -Primary
        $publish.Anchor='Bottom, Right'
        $publish.Enabled=[bool]$actions.Count
        $createdProducts=@{}
        $receipts=[Collections.Generic.List[object]]::new()
        $publicationState=@{Attempted=$false;Backup=''}
        if ($TargetIdentity) { $hint.Text='Se hará una copia completa verificada en el servidor antes de publicar.' }
        $undo=New-CatalogAction 'Deshacer precio…' 287 591 185
        $undo.Anchor='Bottom, Left'
        $undo.Enabled=$false
        $reviewGrid.Add_CurrentCellChanged({
            $undo.Enabled=[bool]($reviewGrid.CurrentRow -and $reviewGrid.CurrentRow.Tag.Receipt)
        })
        $undo.Add_Click({
            try {
                $row=$reviewGrid.CurrentRow
                if (!$row -or !$row.Tag.Receipt) {return}
                $result=Undo-AgoraReviewPrice $dialog $ConnectionString $Destination $row.Tag.Receipt
                if($result){
                    $row.Cells[4].Value=$result
                    $row.Cells[4].ToolTipText=$result
                    $row.Tag.Receipt.Restored=$true
                    $row.Tag.Receipt=$null
                    $undo.Enabled=$false
                }
            }catch{$hint.Text=$_.Exception.GetBaseException().Message}
        })
        $publish.Add_Click({
            if (!$reviewGrid.EndEdit()) { return }
            $pending=@($reviewGrid.Rows | Where-Object { $_.Cells[0].Value -and !$_.Cells[0].ReadOnly })
            if (!$pending.Count) { return }
            if ([Windows.Forms.MessageBox]::Show($dialog,"¿Publicar $($pending.Count) cambios en $Destination?",'Publicar carta','YesNo','Question','Button2') -ne 'Yes') { return }
            $dialog.UseWaitCursor=$true
            try {
                if ($TargetIdentity) {
                    try {
                        $hint.Text='Verificando copia en el servidor del local…'
                        $hint.Refresh()
                        $publicationState.Backup=Confirm-AgoraRemoteBackup $ConnectionString $TargetIdentity
                    } catch { $hint.Text="Publicación detenida · $($_.Exception.GetBaseException().Message)"; return }
                }
                $publicationState.Attempted=$true
                foreach($row in @($pending | Sort-Object { switch ($_.Tag.Kind) { Alta {0}; Precio {1}; Añadidos {2} } })){
                    $action=$row.Tag
                    try {
                        $history=Start-AgoraHistory $Destination 'Publicar carta' $action.Name @{Operación=$action.Kind;Cambio=$action.Detail}
                        $result=Invoke-AgoraBatchAction $ConnectionString $action $createdProducts
                        if ($action.Kind -eq 'Alta' -and $createdProducts[$action.Name] -and !$SkipAutomaticPersonalization) {
                            $productId=[int]$createdProducts[$action.Name]
                            try {
                                $record=[pscustomobject]@{Name=$action.Name;ProductId=$productId}
                                $row=[pscustomobject]@{Cells=@(@{Value=$action.Name},@{Value=$action.Data.Category})
                                    Tag=[pscustomobject]@{Ingredientes=$action.Data.Ingredients;Addons=@($action.Data.Addons | Where-Object {$_})}}
                                $options=@(Publish-ImportedDishOptions $ConnectionString @($record) @($row))
                                foreach($option in $options){$result="$result · $($option.Detail)"}
                                if(Set-AgoraCoffeeNotes $ConnectionString @($productId)){$result="$result · Notas de café preparadas"}
                                if(Set-AgoraCarajilloAddins $ConnectionString @($productId)){$result="$result · Añadidos de carajillo preparados"}
                            } catch { $result="$result · Personalización pendiente: $($_.Exception.GetBaseException().Message)" }
                            if($script:AgoraInternetPhotos){
                                $photoResult=Add-AgoraAutomaticInternetPhoto $ConnectionString $Destination $productId $action.Name
                                $result="$result · $photoResult"
                            }
                        }
                        $row.Cells[4].Value=$result
                        if ($action.Kind -eq 'Precio' -and $action.PublishedPrice) {
                            $action.Receipt=$action.PublishedPrice
                            $receipts.Add($action.Receipt)
                            if ($reviewGrid.CurrentRow -eq $row) { $undo.Enabled=$true }
                        }
                        $row.Cells[4].ToolTipText=[string]$result
                        $row.Cells[0].ReadOnly=$true
                        Complete-AgoraHistory $history @{Resultado=$result;Precio=$action.Receipt}
                    } catch {
                        $row.Cells[4].Value=$_.Exception.GetBaseException().Message
                        $row.Cells[4].ToolTipText=[string]$row.Cells[4].Value
                    }
                    $reviewGrid.Refresh()
                }
                $remaining=@($pending | Where-Object { !$_.Cells[0].ReadOnly }).Count
                $verified=@($pending | Where-Object {$_.Cells[4].Value -like 'Verificado en Ágora*'}).Count
                $hint.Text="$verified verificados · $($pending.Count-$remaining-$verified) publicados con avisos · $remaining con error de guardado"
                if ($remaining) { $publish.Text='Reintentar marcados' }
            } finally { $dialog.UseWaitCursor=$false }
        })
        $dialog.Controls.AddRange(@($reviewGrid,$hint,$saveExceptions,$undo,$publish))
        [void]$dialog.ShowDialog($Owner)
        if ($PassThru) {
            $results=@(foreach($row in $reviewGrid.Rows){
                @{Name=$row.Tag.Name;Kind=$row.Tag.Kind;Detail=$row.Tag.Detail;Result=[string]$row.Cells[4].Value;Marked=[bool]$row.Cells[0].Value}
            })
            @{Destination=$Destination;Date=(Get-Date).ToString('o');Results=$results;Attempted=$publicationState.Attempted;Receipts=@($receipts.ToArray());Backup=$publicationState.Backup}
        }
    } finally { $dialog.Dispose() }
}

function Select-AgoraBatchTemplateFile($Owner,[switch]$Save) {
    $picker=if ($Save) { [Windows.Forms.SaveFileDialog]::new() } else { [Windows.Forms.OpenFileDialog]::new() }
    try {
        $picker.Filter='Plantilla de carta|*.carta-agora.json'
        if ($Save) { $picker.FileName='Carta.carta-agora.json' }
        if ($picker.ShowDialog($Owner) -eq 'OK') { $picker.FileName }
    } finally { $picker.Dispose() }
}

function Show-AgoraBatchSites($Owner,$Installations) {
    if (!$Installations.Count) { throw 'Guarda primero las instalaciones de destino en Conexión.' }
    $path=Select-AgoraBatchTemplateFile $Owner
    if (!$path) { return }
    $template=[IO.File]::ReadAllText($path) | ConvertFrom-Json -ErrorAction Stop
    if ($template.Version -ne 1 -or $template.Kind -ne 'Carta' -or !@($template.Products | Where-Object Name).Count) { throw 'El archivo no contiene una plantilla de carta válida.' }
    $sites=@(foreach($site in $Installations) {
        [pscustomobject]@{Name="$($site.Name) · $($site.Server) / $($site.Database)";Record=$site}
    })
    $selected=@(Select-AgoraOpsRows $Owner 'Sedes que quieres revisar' $sites -MarkAll)
    foreach($site in $selected){
        $record=$site.Record
        try {
            $password=Read-CatalogPassword $Owner "Contraseña de $($site.Name)"
            if (!$password) { continue }
            $connection=New-DatabaseConnectionString $record.Server $record.Database $record.User $password
            Show-AgoraBatchReview $Owner $connection $template $site.Name "$($record.Server) / $($record.Database)"
        } catch {
            [void][Windows.Forms.MessageBox]::Show($Owner,"$($site.Name) · $($_.Exception.GetBaseException().Message)",'Revisar sede','OK','Warning')
        }
    }
}
