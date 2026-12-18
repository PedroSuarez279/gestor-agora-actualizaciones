function Get-AgoraOpsPath([string]$Destination) {
    $sha=[Security.Cryptography.SHA256]::Create()
    try { $key=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Destination.Trim().ToLowerInvariant()))).Replace('-','') }
    finally { $sha.Dispose() }
    Join-Path (Split-Path (Get-AgoraHistoryFolder) -Parent) "Operativa\$key.json"
}

function Use-AgoraOpsStore([string]$Path,[scriptblock]$Action) {
    [void][IO.Directory]::CreateDirectory((Split-Path $Path -Parent))
    $lock=[IO.File]::Open("$Path.lock",'OpenOrCreate','ReadWrite','None')
    try {
        $state=@{Requests=@();Jobs=@()}
        if([IO.File]::Exists($Path)){
            $saved=[IO.File]::ReadAllText($Path) | ConvertFrom-Json -ErrorAction Stop
            $state.Requests=@($saved.Requests | Where-Object {$_})
            $state.Jobs=@($saved.Jobs | Where-Object {$_})
        }
        & $Action $state
    } finally { $lock.Dispose() }
}

function ConvertFrom-AgoraRequests([string]$Text) {
    $clean=$Text -replace '(?m)^\[?\d{1,4}[/. -]\d{1,2}[/. -]\d{2,4},?\s+\d{1,2}:\d{2}(?::\d{2})?\]?\s*(?:-\s*)?[^:]+:\s*',''
    foreach($part in ($clean -split '(?:\r?\n|;\s+|(?i)\s+y\s+(?=(?:añad|crea|sub|baj|pon|quit|ocult|cambi|marc|activ|desactiv)))')){
        $idea=($part -replace '^\s*(?:[•*-]|\d+[.)])\s+','').Trim()
        if(!$idea){continue}
        $kind=switch -Regex ($idea){
            '(?i)\bmesa[s]?\b' {'Mesas';break}
            '(?i)\b(agotad[oa]s?|disponibilidad|temporada)\b' {'Disponibilidad';break}
            '(?i)(€|\bprecio[s]?\b|\beuros?\b)' {'Precio';break}
            '(?i)\b(carta|men[uú])\b' {'Carta';break}
            default {'Revisar'}
        }
        [pscustomobject]@{Id=[guid]::NewGuid().ToString('N');Text=$idea;Kind=$kind;Status='Pendiente'}
    }
}

function New-AgoraOpsJob($Description,[datetimeoffset]$Due,[xml]$Request,[string]$RequestId='',[string]$DependsOn='') {
    [pscustomobject]@{
        Id=[guid]::NewGuid().ToString('N');Description=$Description;Due=$Due.ToUniversalTime().ToString('o')
        Xml=$Request.OuterXml;RequestId=$RequestId;DependsOn=$DependsOn;Status='Pendiente';Error=''
    }
}

function Invoke-AgoraOpsDue($ConnectionString,[string]$Destination) {
    $path=Get-AgoraOpsPath $Destination
    if(![IO.File]::Exists($path)){return}
    Use-AgoraOpsStore $path {
        param($ops)
        foreach($job in @($ops.Jobs | Where-Object Status -eq 'Pendiente' | Sort-Object Due)){
            if([datetimeoffset]$job.Due -gt [datetimeoffset]::UtcNow){continue}
            if(!$job.DependsOn){
                $expired=@($ops.Jobs | Where-Object {$_.DependsOn -eq $job.Id -and $_.Status -eq 'Pendiente' -and [datetimeoffset]$_.Due -le [datetimeoffset]::UtcNow})
                if($expired.Count){
                    $job.Status='Caducada'
                    foreach($restore in $expired){$restore.Status='Caducada'}
                    Save-CatalogDraft $path $ops
                    continue
                }
            }
            if($job.DependsOn){
                $dependency=$ops.Jobs | Where-Object Id -eq $job.DependsOn | Select-Object -First 1
                if($dependency.Status -ne 'Aplicada'){continue}
            }
            try{
                [void](Invoke-AgoraXmlSql $ConnectionString 'OperativaAgora.sql' $job.Xml)
                $job.Status='Aplicada'
                $job.Error=''
                if($job.RequestId){
                    $request=$ops.Requests | Where-Object Id -eq $job.RequestId | Select-Object -First 1
                    if($request -and !@($ops.Jobs | Where-Object {$_.RequestId -eq $job.RequestId -and $_.Status -ne 'Aplicada'}).Count){$request.Status='Resuelta'}
                }
            }catch{
                $cause=$_.Exception.GetBaseException()
                $job.Error=$cause.Message
                $canRetry=$cause -is [Data.Odbc.OdbcException] -and @($cause.Errors | Where-Object SQLState -match '^(08|HYT|40001)').Count -gt 0
                if(!$canRetry){$job.Status='Revisar error'}
            }
            Save-CatalogDraft $path $ops
        }
    }
}

function Set-AgoraOpsConnection($ConnectionString,[string]$Destination) {
    $script:agoraOpsConnection=@{Connection=$ConnectionString;Destination=$Destination}
}

function Set-AgoraCatalogAlphabeticalOrder($Owner,$ConnectionString,[string]$Destination,[string]$Mode) {
    $ErrorActionPreference='Stop'
    $title=switch($Mode){
        'root' {'Ordenar familias y categorías'}
        'category' {'Ordenar productos en categoría'}
        'family' {'Ordenar productos en familia'}
        default {throw 'Orden de catálogo no reconocido.'}
    }
    $scopes=@(switch($Mode){
        'root' {Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PosGroup WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;'}
        'category' {
            [pscustomobject]@{Id=0;Name='Todas las categorías'}
            Read-AgoraJson $ConnectionString "SELECT c.Id,CASE WHEN p.Id IS NULL THEN c.Name ELSE CONCAT(p.Name,N' › ',c.Name) END AS Name FROM dbo.Category c LEFT JOIN dbo.Category p ON p.Id=c.ParentCategoryId WHERE c.DeletionDate IS NULL ORDER BY Name,c.Id FOR JSON PATH;"
        }
        'family' {
            [pscustomobject]@{Id=0;Name='Todas las familias'}
            Read-AgoraJson $ConnectionString "SELECT f.Id,CASE WHEN p.Id IS NULL THEN f.Name ELSE CONCAT(p.Name,N' › ',f.Name) END AS Name FROM dbo.Family f LEFT JOIN dbo.Family p ON p.Id=f.ParentFamilyId WHERE f.DeletionDate IS NULL ORDER BY Name,f.Id FOR JSON PATH;"
        }
    })
    if(!$scopes.Count){throw 'No hay grupos disponibles para ordenar.'}
    $scope=$scopes[0]
    if($scopes.Count -gt 1){
        $choices=@($scopes | ForEach-Object {"$($_.Name) · $($_.Id)"})
        $choice=Select-AgoraUserProfile $Owner $choices $title
        if(!$choice){return}
        $scope=$scopes[[array]::IndexOf($choices,$choice)]
    }
    $request=New-ServiceXml 'catalogOrder' @{mode=$Mode;id=$scope.Id;apply=0}
    $count=Invoke-AgoraXmlSql $ConnectionString 'OrdenCatalogoAgora.sql' $request.OuterXml
    if(!$count){return 'No hay elementos para ordenar en esta selección.'}
    $message="¿Ordenar alfabéticamente $count elementos en «$($scope.Name)»?"+[Environment]::NewLine+$Destination
    if([Windows.Forms.MessageBox]::Show($Owner,$message,$title,'YesNo','Question','Button2') -ne 'Yes'){return}
    $request.DocumentElement.SetAttribute('apply','1')
    $audit=Start-AgoraHistory $Destination $title $scope.Name @{Modo=$Mode;Id=$scope.Id;Elementos=$count}
    $saved=Invoke-AgoraXmlSql $ConnectionString 'OrdenCatalogoAgora.sql' $request.OuterXml
    Complete-AgoraHistory $audit @{Ordenados=$saved}
    "$saved elementos ordenados de A a Z. Recarga el TPV para ver el nuevo orden."
}

function Set-AgoraBeverageCategories($Owner,$ConnectionString,[string]$Destination,[ValidateSet('BEBIDAS','CAFÉS')][string]$Section='BEBIDAS') {
    $current=@(Read-AgoraJson $ConnectionString @"
SELECT p.Id,p.Name
FROM dbo.Product p JOIN dbo.ProductCategory pc ON pc.ProductId=p.Id
JOIN dbo.Category c ON c.Id=pc.CategoryId AND c.DeletionDate IS NULL AND c.ShowInPos=1
WHERE c.Name COLLATE Latin1_General_CI_AI=N'$Section' AND c.ParentCategoryId IS NULL
  AND p.Type=N'P' AND p.DeletionDate IS NULL
  AND EXISTS(SELECT 1 FROM dbo.SaleFormat f WHERE f.ProductId=p.Id AND f.DeletionDate IS NULL AND f.SaleableAsMain=1)
ORDER BY p.Name,p.Id FOR JSON PATH;
"@)
    $proposals=@(foreach($product in $current){
        $category=if ($Section -eq 'CAFÉS') { Get-CoffeeSubcategory $product.Name }
            else { Get-BeverageSubcategory $product.Name $Section }
        if ($category -and $category -ne 'COMBINADOS') {
            [pscustomobject]@{Id=$product.Id;Category=$category;Name="$($product.Name) → $Section › $category"}
        }
    })
    if (!$proposals.Count) { return "No hay productos de $Section con una subcategoría identificada para mover." }
    $selected=@(Select-AgoraOpsRows $Owner "$Section · Revisa los botones que se crearán" $proposals -MarkAll -InitiallyChecked)
    if (!$selected.Count) { return }
    $existingRoots=@(Read-AgoraJson $ConnectionString "SELECT Id,Name FROM dbo.Category WHERE ParentCategoryId IS NULL AND DeletionDate IS NULL ORDER BY Name FOR JSON PATH;" |
        Where-Object { $_.Name -in $selected.Category })
    $message="¿Organizar $($selected.Count) bebidas en $Destination? Los productos se moverán a las subcategorías indicadas."
    if ($existingRoots.Count) {
        $message+="`n`nEstas categorías principales pasarán dentro de $Section con sus productos actuales: $($existingRoots.Name -join ', ')."
    }
    if ([Windows.Forms.MessageBox]::Show($Owner,$message,'Organizar bebidas','YesNo','Question','Button2') -ne 'Yes') { return }
    $request=New-ServiceXml 'beverages' @{section=$Section}
    foreach($product in $selected){
        [void](Add-AgoraOpsElement $request 'product' @{id=$product.Id;category=$product.Category})
    }
    foreach($category in $existingRoots) {
        [void](Add-AgoraOpsElement $request 'root' @{id=$category.Id})
    }
    $audit=Start-AgoraHistory $Destination 'Organizar bebidas' $Section @{Propuestas=$selected}
    $count=Invoke-AgoraXmlSql $ConnectionString 'OrganizarBebidasAgora.sql' $request.OuterXml
    Complete-AgoraHistory $audit @{Productos=$count}
    "$count productos organizados en $Section. Recarga el TPV para ver las subcategorías."
}

function Select-AgoraOpsRows($Owner,[string]$Title,$Rows,[switch]$MarkAll,[switch]$InitiallyChecked) {
    $dialog=[Windows.Forms.Form]::new()
    try{
        $dialog.Text=$Title
        $dialog.Font=$Owner.Font
        $dialog.StartPosition='CenterParent'
        $dialog.ClientSize=[Drawing.Size]::new(610,345)
        $list=[Windows.Forms.CheckedListBox]::new()
        $list.CheckOnClick=$true
        $list.SetBounds(18,16,574,246)
        foreach($item in $Rows){[void]$list.Items.Add([string]$item.Name,[bool]$InitiallyChecked)}
        $save=New-CatalogAction 'Continuar' 452 281 140 -Primary
        $save.DialogResult='OK'
        $cancel=New-CatalogAction 'Cancelar' 319 281 120
        $cancel.DialogResult='Cancel'
        $dialog.CancelButton=$cancel
        $dialog.Controls.AddRange(@($list,$save,$cancel))
        if($MarkAll){
            $all=New-CatalogAction 'Marcar todas' 18 281 130
            $none=New-CatalogAction 'Desmarcar todas' 158 281 150
            $all.Add_Click({for($i=0;$i -lt $list.Items.Count;$i++){$list.SetItemChecked($i,$true)}})
            $none.Add_Click({for($i=0;$i -lt $list.Items.Count;$i++){$list.SetItemChecked($i,$false)}})
            $save.Enabled=$list.CheckedItems.Count -gt 0
            $list.Add_ItemCheck({
                param($sender,$eventArgs)
                $count=$sender.CheckedItems.Count-[int]($eventArgs.CurrentValue -eq 'Checked')+[int]($eventArgs.NewValue -eq 'Checked')
                $save.Enabled=$count -gt 0
            })
            $dialog.Controls.AddRange(@($all,$none))
        }
        if($dialog.ShowDialog($Owner) -eq 'OK'){
            foreach($index in $list.CheckedIndices){$Rows[$index]}
        }
    }finally{$dialog.Dispose()}
}

function Read-AgoraOpsDate([string]$Text) {
    if(!$Text.Trim()){return [datetimeoffset]::Now}
    $local=[datetime]::ParseExact($Text.Trim(),'dd/MM/yyyy HH:mm',[Globalization.CultureInfo]::GetCultureInfo('es-ES'))
    if([TimeZoneInfo]::Local.IsInvalidTime($local) -or [TimeZoneInfo]::Local.IsAmbiguousTime($local)){
        throw 'Elige una hora fuera del cambio de horario.'
    }
    [datetimeoffset]::new($local,[TimeZoneInfo]::Local.GetUtcOffset($local))
}

function Add-AgoraOpsElement([xml]$Request,[string]$Name,$Attributes,$Parent=$null) {
    if(!$Parent){$Parent=$Request.DocumentElement}
    $node=$Parent.AppendChild($Request.CreateElement($Name))
    foreach($key in $Attributes.Keys){if($null -ne $Attributes[$key]){$node.SetAttribute($key,[string]$Attributes[$key])}}
    $node
}

function New-AgoraOfferRequest($Category,$Allowed,[bool]$All,$Before,[bool]$BeforeAll,[int]$ProductId=0) {
    $attributes=@{category=$Category.Id;nextAll=[int]$All;previousAll=[int]$BeforeAll}
    if($ProductId){$attributes.product=$ProductId}
    $request=New-ServiceXml 'centerOffer' $attributes
    foreach($id in @($Allowed | Where-Object {$_} | Sort-Object -Unique)){[void](Add-AgoraOpsElement $request 'allow' @{id=$id})}
    foreach($id in @($Before | Where-Object {$_} | Sort-Object -Unique)){[void](Add-AgoraOpsElement $request 'before' @{id=$id})}
    $request
}

function Get-AgoraOpsCategories($ConnectionString,[int]$ProductId=0) {
    $query=@'
SELECT c.Id,c.Name,p.Name AS Parent,c.ValidForAllSaleCenters AS AllCenters,
 JSON_QUERY((SELECT s.SaleCenterId AS Id FROM dbo.CategorySaleCenters s WHERE s.CategoryId=c.Id FOR JSON PATH)) AS Allowed
FROM dbo.Category c LEFT JOIN dbo.Category p ON p.Id=c.ParentCategoryId
WHERE c.DeletionDate IS NULL AND c.ShowInPos=1 /*PRODUCT*/
ORDER BY c.Name,c.Id FOR JSON PATH;
'@
    $condition=if($ProductId){
        "AND EXISTS(SELECT 1 FROM dbo.ProductCategory WHERE ProductId=$ProductId AND CategoryId=c.Id) " +
        "AND NOT EXISTS(SELECT 1 FROM dbo.ProductCategory WHERE ProductId<>$ProductId AND CategoryId=c.Id) " +
        "AND NOT EXISTS(SELECT 1 FROM dbo.Category child WHERE child.ParentCategoryId=c.Id AND child.DeletionDate IS NULL) " +
        "AND NOT EXISTS(SELECT 1 FROM dbo.ProductCategory pc JOIN dbo.Category other ON other.Id=pc.CategoryId WHERE pc.ProductId=$ProductId AND other.Id<>c.Id AND other.ShowInPos=1 AND other.DeletionDate IS NULL)"
    }else{''}
    Read-AgoraJson $ConnectionString $query.Replace('/*PRODUCT*/',$condition)
}

function New-AgoraScheduledPrice($Owner,$ConnectionString,[string]$InitialAmount,[datetimeoffset]$Due,[string]$RequestId) {
    $products=@(Read-AgoraJson $ConnectionString @'
SELECT f.Id, f.Name AS FormatName, p.Name AS Product
FROM dbo.SaleFormat f JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
WHERE f.DeletionDate IS NULL AND f.SaleableAsMain=1 ORDER BY p.Name,f.Name,f.Id FOR JSON PATH;
'@)
    if(!$products.Count){throw 'No hay formatos de venta activos.'}
    $labels=@($products | ForEach-Object {"$($_.Product) · $($_.FormatName) · ID $($_.Id)"})
    $choice=Select-AgoraUserProfile $Owner $labels 'Formato cuyo precio cambiar'
    if(!$choice){return}
    $format=$products[[Array]::IndexOf($labels,$choice)]
    $tariffs=@(Read-AgoraJson $ConnectionString "SELECT Id,Name FROM dbo.PriceList WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;")
    $selected=@(Select-AgoraOpsRows $Owner 'Tarifas a las que se aplicará el precio' $tariffs)
    if(!$selected.Count){return}
    $text=[Microsoft.VisualBasic.Interaction]::InputBox('Nuevo precio de venta en euros.','Programar precio',$InitialAmount)
    if(!$text.Trim()){return}
    $amount=Convert-ServicePrice $text
    $existing=@(Read-AgoraJson $ConnectionString "SELECT PriceListId,Main AS Price FROM dbo.SaleFormatPrice WHERE SaleFormatId=$([int]$format.Id) FOR JSON PATH;")
    foreach($tariff in $selected){
        $prior=($existing | Where-Object PriceListId -eq $tariff.Id | Select-Object -First 1).Price
        $attributes=@{format=$format.Id;tariff=$tariff.Id;amount=$amount}
        if($null -ne $prior){$attributes.previous=([decimal]$prior).ToString([Globalization.CultureInfo]::InvariantCulture)}
        New-AgoraOpsJob "$($format.Product) · $($format.FormatName) · $($tariff.Name) → $amount €" $Due (New-ServiceXml 'price' $attributes) $RequestId
    }
}

function New-AgoraScheduledOffer($Owner,$ConnectionString,[bool]$Temporary,[datetimeoffset]$Due,[string]$RequestId) {
    $product=$null
    if($Temporary){
        $products=@(Read-AgoraJson $ConnectionString "SELECT p.Id,p.Name,p.HasRestrictedAvailability AS Restricted,p.ResetAvailabilityQuantity AS ResetAfterDay,a.Quantity FROM dbo.Product p LEFT JOIN dbo.ProductAvailability a ON a.ProductId=p.Id WHERE p.Type=N'P' AND p.DeletionDate IS NULL ORDER BY p.Name,p.Id FOR JSON PATH;")
        if(!$products.Count){throw 'No hay productos activos.'}
        $productNames=@($products | ForEach-Object {"$($_.Name) · ID $($_.Id)"})
        $selectedProduct=Select-AgoraUserProfile $Owner $productNames 'Producto temporalmente agotado'
        if(!$selectedProduct){return}
        $product=$products[[Array]::IndexOf($productNames,$selectedProduct)]
        $untilText=[Microsoft.VisualBasic.Interaction]::InputBox('Volver a ofrecer el producto el dd/mm/aaaa hh:mm.','Fin de la indisponibilidad')
        if(!$untilText.Trim()){return}
        $until=Read-AgoraOpsDate $untilText
        if($until -le $Due){throw 'La hora de regreso debe ser posterior al inicio.'}
        $mode=Select-AgoraUserProfile $Owner @('Todos los centros (disponibilidad global)','Elegir centros') 'Alcance de la disponibilidad'
        if(!$mode){return}
        if($mode -like 'Todos*'){
            if($product.Restricted -and $product.Quantity -eq 0){throw 'El producto ya figura como agotado en Ágora.'}
            $stock=@{id=$product.Id;oldFlag=[int][bool]$product.Restricted;newFlag=1;oldReset=[int][bool]$product.ResetAfterDay;newReset=0;newQty=0}
            $restore=@{id=$product.Id;oldFlag=1;newFlag=[int][bool]$product.Restricted;oldReset=0;newReset=[int][bool]$product.ResetAfterDay;oldQty=0}
            if($null -ne $product.Quantity){
                $stock.oldQty=$restore.newQty=([decimal]$product.Quantity).ToString([Globalization.CultureInfo]::InvariantCulture)
            }
            $start=New-AgoraOpsJob "Agotar $($product.Name) · todos los centros" $Due (New-ServiceXml 'stock' $stock) $RequestId
            $start
            New-AgoraOpsJob "Reponer $($product.Name)" $until (New-ServiceXml 'stock' $restore) $RequestId $start.Id
            return
        }
    }
    $categories=@(Get-AgoraOpsCategories $ConnectionString ([int]$product.Id))
    if(!$categories.Count){throw 'Para cambiar un plato por centro debe tener una categoría exclusiva. Puedes usar el alcance global.'}
    $allCenters=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.SaleCenter WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    $chosen=@(Select-AgoraOpsRows $Owner $(if($Temporary){'Centros donde se agotará'}else{'Centros donde se activará la carta'}) $allCenters)
    if(!$chosen.Count){return}
    $categoryItems=@($categories | ForEach-Object {[pscustomobject]@{Name="$(if($_.Parent){"$($_.Parent) › "})$($_.Name) · ID $($_.Id)";Category=$_}})
    $selectedCategories=@(Select-AgoraOpsRows $Owner $(if($Temporary){'Categoría exclusiva del producto'}else{'Categorías de la carta que se activarán'}) $categoryItems | ForEach-Object Category)
    if(!$selectedCategories.Count){return}
    if($Temporary -and $selectedCategories.Count -ne 1){throw 'Selecciona la única categoría exclusiva del producto.'}
    $categoriesToHide=@()
    if(!$Temporary){
        $transition=Select-AgoraUserProfile $Owner @('Activar las nuevas categorías','Activar nuevas y retirar categorías anteriores') 'Cambio de carta'
        if(!$transition){return}
        if($transition -like '*retirar*'){
            $candidates=@($categoryItems | Where-Object {$_.Category.Id -notin $selectedCategories.Id})
            if(!$candidates.Count){throw 'No quedan categorías para retirar.'}
            $categoriesToHide=@(Select-AgoraOpsRows $Owner 'Categorías anteriores que se retirarán de los centros elegidos' $candidates | ForEach-Object Category)
            if(!$categoriesToHide.Count){return}
        }
    }
    foreach($category in $selectedCategories){
        $before=@($category.Allowed.Id | Where-Object {$_})
        $active=@(if($category.AllCenters){$allCenters.Id}else{$before})
        $after=@(if($Temporary){$active | Where-Object {$_ -notin $chosen.Id}}else{$active+$chosen.Id})
        $start=New-AgoraOpsJob "$(if($Temporary){'Agotar'}else{'Activar carta'}) · $($category.Name) · $($chosen.Name -join ', ')" $Due (
            New-AgoraOfferRequest $category $after $false $before ([bool]$category.AllCenters) ([int]$product.Id)) $RequestId
        $start
        if($Temporary){
            New-AgoraOpsJob "Restaurar $($category.Name)" $until (
                New-AgoraOfferRequest $category $before ([bool]$category.AllCenters) $after $false ([int]$product.Id)) $RequestId $start.Id
        }
    }
    foreach($category in $categoriesToHide){
        $before=@($category.Allowed.Id | Where-Object {$_})
        $active=@(if($category.AllCenters){$allCenters.Id}else{$before})
        $after=@($active | Where-Object {$_ -notin $chosen.Id})
        New-AgoraOpsJob "Retirar de la carta · $($category.Name) · $($chosen.Name -join ', ')" $Due (
            New-AgoraOfferRequest $category $after $false $before ([bool]$category.AllCenters)) $RequestId
    }
}

function Get-AgoraTemplateSnapshot($ConnectionString) {
    $types=@(Read-AgoraJson $ConnectionString 'SELECT DISTINCT Name FROM dbo.PreparationType WHERE DeletionDate IS NULL ORDER BY Name FOR JSON PATH;')
    $notes=@(Read-AgoraJson $ConnectionString @'
SELECT n.Text AS Name,n.Priority,n.ValidForAllGroups AS GlobalNote,
 JSON_QUERY((SELECT g.ProductGroupType AS Kind,COALESCE(c.Name,f.Name) AS Name,pc.Name AS Parent
   FROM dbo.PredefinedNotesGroups g
   LEFT JOIN dbo.Category c ON g.ProductGroupType=N'Category' AND c.Id=g.ProductGroupId AND c.DeletionDate IS NULL AND c.ShowInPos=1
   LEFT JOIN dbo.Category pc ON pc.Id=c.ParentCategoryId
   LEFT JOIN dbo.Family f ON g.ProductGroupType=N'Family' AND f.Id=g.ProductGroupId AND f.DeletionDate IS NULL
   WHERE g.PredefinedNoteId=n.Id AND COALESCE(c.Name,f.Name) IS NOT NULL FOR JSON PATH)) AS Scopes
FROM dbo.PredefinedNote n WHERE n.DeletionDate IS NULL AND n.ShowInPos=1
AND NOT EXISTS(SELECT 1 FROM dbo.PredefinedNote other WHERE other.Text=n.Text AND other.DeletionDate IS NULL AND other.Id<>n.Id)
ORDER BY n.Text FOR JSON PATH;
'@)
    $groups=@(Read-AgoraJson $ConnectionString @'
SELECT r.Name,p.Name AS Product,f.Name AS FormatName,f.IsBase,f.AskForAddins,r.MinAddins,r.MaxAddins,r.AdditionMode,r.UsePreparationType,
 JSON_QUERY((SELECT ap.Name AS Product,a.Name AS FormatName,a.IsBase,link.AddinIndex AS Position,
 JSON_QUERY((SELECT pl.Name AS Tariff,fp.Addin AS Amount FROM dbo.SaleFormatPrice fp
      JOIN dbo.PriceList pl ON pl.Id=fp.PriceListId AND pl.DeletionDate IS NULL
      WHERE fp.SaleFormatId=a.Id AND fp.Addin IS NOT NULL FOR JSON PATH)) AS Prices
   FROM dbo.AddinRoleAddin link JOIN dbo.SaleFormat a ON a.Id=link.AddinId AND a.DeletionDate IS NULL
   JOIN dbo.Product ap ON ap.Id=a.ProductId AND ap.DeletionDate IS NULL
   WHERE link.AddinRoleId=r.Id ORDER BY link.AddinIndex FOR JSON PATH)) AS Options
FROM dbo.AddinRole r JOIN dbo.SaleFormat f ON f.Id=r.SaleFormatId AND f.DeletionDate IS NULL AND f.SaleableAsMain=1
JOIN dbo.Product p ON p.Id=f.ProductId AND p.DeletionDate IS NULL
ORDER BY p.Name,f.Name,r.AddinRoleIndex,r.Id FOR JSON PATH;
'@)
    @{Version=1;Types=$types;Notes=@($notes | Where-Object {$_.GlobalNote -or $_.Scopes.Count});Groups=$groups}
}

function New-AgoraOpsTemplateRequest($Template,$Sections) {
    $request=New-ServiceXml 'template' @{}
    if('Types' -in $Sections){foreach($type in $Template.Types){[void](Add-AgoraOpsElement $request 'type' @{name=$type.Name})}}
    if('Notes' -in $Sections){
        foreach($note in $Template.Notes){
            $node=Add-AgoraOpsElement $request 'note' @{name=$note.Name;global=[int][bool]$note.GlobalNote;priority=$note.Priority}
            foreach($scope in $note.Scopes){[void](Add-AgoraOpsElement $request 'scope' @{kind=$scope.Kind;name=$scope.Name;parent=[string]$scope.Parent} $node)}
        }
    }
    if('Groups' -in $Sections){
        $index=0
        foreach($group in $Template.Groups){
            if(!$group.Options.Count){continue}
            $index++
            $node=Add-AgoraOpsElement $request 'group' @{
                seq=$index;name=$group.Name;product=$group.Product;format=$group.FormatName;base=[int][bool]$group.IsBase
                min=$group.MinAddins;max=$group.MaxAddins;mode=$group.AdditionMode;prep=$group.UsePreparationType
            }
            if($group.SetMixerPrices){$node.SetAttribute('replacePrices','1')}
            foreach($item in $group.Options){
                [void](Add-AgoraOpsElement $request 'item' @{product=$item.Product;format=$item.FormatName;base=[int][bool]$item.IsBase;index=$item.Position} $node)
            }
        }
    }
    $request
}

function Save-AgoraOpsTemplate($Owner,$ConnectionString) {
    $picker=[Windows.Forms.SaveFileDialog]::new()
    try{
        $picker.Title='Guardar plantilla de local'
        $picker.Filter='Plantilla de local|*.plantilla-agora.json'
        $picker.FileName='Plantilla de local.plantilla-agora.json'
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        Save-CatalogDraft $picker.FileName (Get-AgoraTemplateSnapshot $ConnectionString)
        'Plantilla de local guardada.'
    }finally{$picker.Dispose()}
}

function Import-AgoraOpsTemplate($Owner,$ConnectionString,$Destination) {
    $picker=[Windows.Forms.OpenFileDialog]::new()
    try{
        $picker.Title='Abrir plantilla de local'
        $picker.Filter='Plantilla de local|*.plantilla-agora.json'
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        $template=[IO.File]::ReadAllText($picker.FileName) | ConvertFrom-Json -ErrorAction Stop
        if($template.Version -ne 1 -or !$template.PSObject.Properties['Types'] -or !$template.PSObject.Properties['Groups']){
            throw 'El archivo no es una plantilla de local compatible.'
        }
        $parts=@(
            [pscustomobject]@{Key='Types';Name="Tipos de preparación ($($template.Types.Count))"}
            [pscustomobject]@{Key='Notes';Name="Notas de preparación ($($template.Notes.Count))"}
            [pscustomobject]@{Key='Groups';Name="Grupos de añadidos ($($template.Groups.Count))"}
        )
        $selected=@(Select-AgoraOpsRows $Owner 'Partes de la plantilla que quieres aplicar' $parts)
        if(!$selected.Count){return}
        $preview="¿Aplicar $($selected.Name -join ', ') en $Destination? Los grupos y ámbitos se vinculan por nombre cuando hay una coincidencia única."
        if([Windows.Forms.MessageBox]::Show($Owner,$preview,'Aplicar plantilla','YesNo','Question','Button2') -ne 'Yes'){return}
        $request=New-AgoraOpsTemplateRequest $template $selected.Key
        $audit=Start-AgoraHistory $Destination 'Aplicar plantilla de local' ([IO.Path]::GetFileName($picker.FileName)) @{Partes=$selected.Name}
        $count=Invoke-AgoraXmlSql $ConnectionString 'PlantillasAgora.sql' $request.OuterXml
        Complete-AgoraHistory $audit @{AltasYVinculos=$count}
        "$count altas o vínculos aplicados en Ágora. Las coincidencias ausentes o ambiguas se omiten."
    }finally{$picker.Dispose()}
}

function Show-AgoraOpsDesk($Owner,$ConnectionString,[string]$Destination) {
    $opsPath=Get-AgoraOpsPath $Destination
    $dialog=New-CatalogDialog $Owner 'Peticiones y programación' $Destination
    Set-WorkspaceHeader $dialog.Controls[0]
    $tabs=[Windows.Forms.TabControl]::new()
    $tabs.SetBounds(24,103,974,474)
    $tabs.Anchor='Top, Bottom, Left, Right'
    $requestTab=[Windows.Forms.TabPage]::new('Peticiones del cliente')
    $agendaTab=[Windows.Forms.TabPage]::new('Cambios programados')
    $tabs.TabPages.AddRange(@($requestTab,$agendaTab))
    Set-CatalogTabStyle $tabs
    $requests=New-CatalogGrid
    $agenda=New-CatalogGrid
    foreach($grid in @($requests,$agenda)){
        $grid.SetBounds(12,56,936,370)
        $grid.ReadOnly=$true
    }
    foreach($label in 'Petición','Tipo','Estado'){[void]$requests.Columns.Add($label,$label)}
    $requests.Columns[0].FillWeight=275
    foreach($label in 'Cambio','Fecha local','Estado','Detalle'){[void]$agenda.Columns.Add($label,$label)}
    $agenda.Columns[0].FillWeight=145
    $paste=New-CatalogAction 'Pegar mensaje…' 12 10 151 -Primary
    $prepare=New-CatalogAction 'Preparar cambio…' 173 10 158
    $resolve=New-CatalogAction 'Marcar resuelta' 341 10 148
    $newJob=New-CatalogAction 'Programar cambio…' 12 10 166 -Primary
    $process=New-CatalogAction 'Actualizar agenda' 188 10 157
    $retry=New-CatalogAction 'Reintentar' 355 10 117
    $cancelJob=New-CatalogAction 'Cancelar cambio' 482 10 158
    $status=[Windows.Forms.Label]::new()
    $status.SetBounds(24,588,974,36)
    $status.Anchor='Bottom, Left, Right'
    $requestTab.Controls.AddRange(@($requests,$paste,$prepare,$resolve))
    $agendaTab.Controls.AddRange(@($agenda,$newJob,$process,$retry,$cancelJob))
    $dialog.Controls.AddRange(@($tabs,$status))
    $refresh={
        Use-AgoraOpsStore $opsPath {
            param($ops)
            $requests.Rows.Clear()
            $agenda.Rows.Clear()
            foreach($entry in $ops.Requests){
                $requests.Rows[$requests.Rows.Add(@($entry.Text,$entry.Kind,$entry.Status))].Tag=$entry
            }
            foreach($job in @($ops.Jobs | Sort-Object Due)){
                $time=([datetimeoffset]$job.Due).ToLocalTime().ToString('dd/MM/yyyy HH:mm')
                $agenda.Rows[$agenda.Rows.Add(@($job.Description,$time,$job.Status,$job.Error))].Tag=$job
            }
        }
    }
    $paste.Add_Click({
        try{
            $text=Read-AgoraWhatsAppText $dialog 'Pegar petición del cliente' 'Pega el mensaje de WhatsApp. La app separará las acciones para que las revises.'
            $entries=@(ConvertFrom-AgoraRequests $text)
            if(!$entries.Count){return}
            Use-AgoraOpsStore $opsPath {
                param($ops)
                $ops.Requests+= $entries
                Save-CatalogDraft $opsPath $ops
            }
            & $refresh
            $status.Text="$($entries.Count) peticiones preparadas para revisión."
        }catch{$status.Text=$_.Exception.GetBaseException().Message}
    })
    $prepareChange={
        param($requestItem)
        if($requestItem -and $requestItem.Status -ne 'Pendiente'){return}
        $kind=$requestItem.Kind
        if($kind -notin 'Precio','Disponibilidad','Carta','Mesas'){
            $kind=Select-AgoraUserProfile $dialog @('Precio','Disponibilidad','Carta','Mesas') 'Tipo de cambio'
        }
        if(!$kind){return}
        $timing=Select-AgoraUserProfile $dialog @('Aplicar ahora','Programar fecha y hora') 'Cuándo aplicar el cambio'
        if(!$timing){return}
        $due=[datetimeoffset]::Now
        if($timing -eq 'Programar fecha y hora'){
            $when=[Microsoft.VisualBasic.Interaction]::InputBox('Inicio en dd/mm/aaaa hh:mm.','Programar cambio',(Get-Date).AddMinutes(5).ToString('dd/MM/yyyy HH:mm'))
            if(!$when.Trim()){return}
            $due=Read-AgoraOpsDate $when
        }
        $requestId=[string]$requestItem.Id
        switch($kind){
            'Precio' {
                $suggestion=[regex]::Match([string]$requestItem.Text,'\d+(?:[,.]\d{1,2})?(?=\s*(?:€|euros?\b))').Value
                $jobs=@(New-AgoraScheduledPrice $dialog $ConnectionString $suggestion $due $requestId)
            }
            'Disponibilidad' {$jobs=@(New-AgoraScheduledOffer $dialog $ConnectionString $true $due $requestId)}
            'Carta' {$jobs=@(New-AgoraScheduledOffer $dialog $ConnectionString $false $due $requestId)}
            'Mesas' {$jobs=@(New-AgoraScheduledLocation $dialog $ConnectionString $due $requestId)}
        }
        if(!$jobs.Count){return}
        $details=@($jobs | ForEach-Object {$_.Description}) -join [Environment]::NewLine
        if([Windows.Forms.MessageBox]::Show($dialog,"¿Guardar estos cambios para $Destination?"+[Environment]::NewLine+$details,
            'Confirmar cambios','YesNo','Question','Button2') -ne 'Yes'){return}
        Use-AgoraOpsStore $opsPath {
            param($ops)
            $ops.Jobs+=$jobs
            if($requestId){($ops.Requests | Where-Object Id -eq $requestId).Status='Programada'}
            Save-CatalogDraft $opsPath $ops
        }
        Invoke-AgoraOpsDue $ConnectionString $Destination
        & $refresh
        $tabs.SelectedTab=$agendaTab
        $status.Text='Agenda actualizada. La ejecución automática necesita el gestor abierto y conectado a esta instalación.'
    }
    $prepare.Add_Click({try{if($requests.CurrentRow.Tag){& $prepareChange $requests.CurrentRow.Tag}}catch{$status.Text=$_.Exception.GetBaseException().Message}})
    $newJob.Add_Click({try{& $prepareChange $null}catch{$status.Text=$_.Exception.GetBaseException().Message}})
    $resolve.Add_Click({
        try{
            $entry=$requests.CurrentRow.Tag
            if(!$entry){return}
            Use-AgoraOpsStore $opsPath {
                param($ops)
                ($ops.Requests | Where-Object Id -eq $entry.Id).Status='Resuelta'
                Save-CatalogDraft $opsPath $ops
            }
            & $refresh
        }catch{$status.Text=$_.Exception.GetBaseException().Message}
    })
    $process.Add_Click({try{Invoke-AgoraOpsDue $ConnectionString $Destination;& $refresh}catch{$status.Text=$_.Exception.GetBaseException().Message}})
    $changeJob={
        param($Cancel)
        $entry=$agenda.CurrentRow.Tag
        if(!$entry -or $entry.Status -notin 'Pendiente','Revisar error'){return}
        if($Cancel -and $entry.DependsOn -and $entry.Status -eq 'Pendiente'){
            throw 'La restauración está vinculada al agotado. Cancela el inicio si aún está pendiente.'
        }
        Use-AgoraOpsStore $opsPath {
            param($ops)
            $current=$ops.Jobs | Where-Object Id -eq $entry.Id
            if($current.Status -notin 'Pendiente','Revisar error'){return}
            if($Cancel){
                if($current.DependsOn -and ($ops.Jobs | Where-Object Id -eq $current.DependsOn).Status -eq 'Aplicada'){
                    throw 'El agotado ya se aplicó. Revisa y reintenta la restauración.'
                }
                $current.Status='Cancelada'
                foreach($dependent in @($ops.Jobs | Where-Object DependsOn -eq $current.Id)){$dependent.Status='Cancelada'}
                $requestIds=@($current.RequestId)+@(($ops.Jobs | Where-Object DependsOn -eq $current.Id).RequestId)
                foreach($request in @($ops.Requests | Where-Object {$_.Id -in $requestIds -and $_.Status -eq 'Programada'})){$request.Status='Pendiente'}
            }else{$current.Status='Pendiente';$current.Error=''}
            Save-CatalogDraft $opsPath $ops
        }
        Invoke-AgoraOpsDue $ConnectionString $Destination
        & $refresh
    }
    $retry.Add_Click({try{& $changeJob $false}catch{$status.Text=$_.Exception.GetBaseException().Message}})
    $cancelJob.Add_Click({try{& $changeJob $true}catch{$status.Text=$_.Exception.GetBaseException().Message}})
    try{
        & $refresh
        $status.Text='La ejecución automática necesita el gestor abierto y conectado a esta instalación.'
        [void]$dialog.ShowDialog($Owner)
    }finally{$dialog.Dispose()}
}


function New-AgoraScheduledLocation($Owner,$ConnectionString,[datetimeoffset]$Due,[string]$RequestId) {
    $saleCenters=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.SaleCenter WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    if(!$saleCenters.Count){throw 'No hay centros activos.'}
    $labels=@($saleCenters | ForEach-Object {"$($_.Name) · ID $($_.Id)"})
    $choice=Select-AgoraUserProfile $Owner $labels 'Centro de la nueva mesa'
    if(!$choice){return}
    $center=$saleCenters[[Array]::IndexOf($labels,$choice)]
    $name=[Microsoft.VisualBasic.Interaction]::InputBox("Nombre o número de la nueva mesa en $($center.Name).",'Añadir mesa').Trim()
    if(!$name){return}
    if($name.Length -gt 120){throw 'Usa un nombre de mesa de hasta 120 caracteres.'}
    New-AgoraOpsJob "Añadir mesa $name · $($center.Name)" $Due (New-ServiceXml 'location' @{center=$center.Id;name=$name}) $RequestId
}

function ConvertTo-AgoraReportHtml($Report) {
    $encode={param($value) [Net.WebUtility]::HtmlEncode([string]$value)}
    $body=[Text.StringBuilder]::new()
    $addTable={
        param($Title,[string[]]$Columns,$Rows)
        [void]$body.Append("<h2>$(& $encode $Title)</h2>")
        if(!$Rows.Count){[void]$body.Append('<p>Sin registros.</p>');return}
        [void]$body.Append('<table><thead><tr>')
        foreach($col in $Columns){[void]$body.Append("<th>$(& $encode $col)</th>")}
        [void]$body.Append('</tr></thead><tbody>')
        foreach($row in $Rows){
            [void]$body.Append('<tr>')
            foreach($cell in $row.Cells){[void]$body.Append("<td>$(& $encode $cell)</td>")}
            [void]$body.Append('</tr>')
        }
        [void]$body.Append('</tbody></table>')
    }
    & $addTable 'Centros y ubicaciones' @('Centro','Tarifa','Mesas') @(
        foreach($center in $Report.Centers){[pscustomobject]@{Cells=@($center.Name,$center.Tariff,($center.Locations.Name -join ', '))}}
    )
    [void]$body.Append('<h2>Planos publicados</h2>')
    if(!$Report.Maps.Count){[void]$body.Append('<p>Sin planos publicados.</p>')}
    foreach($map in $Report.Maps){
        $xml=[xml]$map.XmlSerialization
        $node=$xml.SelectSingleNode('/map')
        $size=$node.SelectSingleNode('size')
        $width=if($size -and $size.GetAttribute('width') -match '^\d{1,5}$'){[Math]::Max(1,[int]$size.GetAttribute('width'))}else{1348}
        $height=if($size -and $size.GetAttribute('height') -match '^\d{1,5}$'){[Math]::Max(1,[int]$size.GetAttribute('height'))}else{750}
        [void]$body.Append("<section class='plan'><h3>$(& $encode $map.Name)</h3><svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 $width $height' aria-label='Plano de mesas'>")
        foreach($table in $node.SelectNodes('tables/table')){
            if($table.GetAttribute('x') -notmatch '^-?\d{1,6}$' -or $table.GetAttribute('y') -notmatch '^-?\d{1,6}$'){continue}
            $x=[int]$table.GetAttribute('x')
            $y=[int]$table.GetAttribute('y')
            $w=if($table.GetAttribute('deltaX') -match '^\d{1,5}$'){61+[int]$table.GetAttribute('deltaX')}else{100}
            $h=if($table.GetAttribute('deltaY') -match '^\d{1,5}$'){61+[int]$table.GetAttribute('deltaY')}else{75}
            $label=$table.GetAttribute('saleLocationName')
            [void]$body.Append("<rect x='$x' y='$y' width='$w' height='$h' rx='8' fill='#d7eee4' stroke='#156954'/>")
            $labelX=$x+[int]($w/2)
            $labelY=$y+[int]($h/2)+6
            [void]$body.Append("<text x='$labelX' y='$labelY' text-anchor='middle' font-size='20' fill='#153c31'>$(& $encode $label)</text>")
        }
        [void]$body.Append('</svg></section>')
    }
    & $addTable 'Usuarios y perfiles' @('Usuario','Perfil') @(
        foreach($person in $Report.Users){[pscustomobject]@{Cells=@($person.Name,$person.Profile)}}
    )
    & $addTable 'Rutas de impresión' @('Punto de venta','Preparación','Cola física','Centros','Comandas') @(
        foreach($route in $Report.Routes){
            $centers=if($route.AllCenters){'Todos'}else{$route.Centers.Name -join ', '}
            $mode=if(!$route.PrintOrders){'Desactivada'}elseif($route.IsPrimary){'Principal'}else{'Adicional'}
            [pscustomobject]@{Cells=@($route.Terminal,$route.Preparation,$route.Printer,$centers,$mode)}
        }
    )
    & $addTable 'Revisión de la instalación' @('Comprobación','Elemento','Detalle') @(
        foreach($issue in $Report.Issues){[pscustomobject]@{Cells=@($issue.Area,$issue.Item,$issue.Detail)}}
    )
    @"
<!doctype html>
<html lang="es"><meta charset="utf-8"><title>Informe de entrega de Ágora</title>
<style>
@page{size:A4;margin:16mm 15mm}
*{box-sizing:border-box}
body{margin:0;color:#15342d;font:10pt 'Segoe UI',sans-serif;line-height:1.45}
header{border-top:5px solid #156954;border-bottom:1px solid #b9d1c6;padding:11mm 0 7mm}
h1{font-size:27pt;margin:0 0 3mm}h2{font-size:16pt;margin:7mm 0 2mm;break-after:avoid}
h3{font-size:11pt;margin:0 0 2mm}header p{margin:0;color:#456359}
table{width:100%;border-collapse:collapse;table-layout:auto;margin-bottom:4mm}
thead{display:table-header-group}tr{break-inside:avoid}
th,td{text-align:left;padding:2mm 2.5mm;border-bottom:1px solid #dce8e2;overflow-wrap:anywhere}
th{background:#e2f1e9}tbody tr:nth-child(even){background:#f5faf7}
.plan{break-inside:avoid;margin:3mm 0 5mm}
svg{display:block;width:100%;height:auto;max-height:105mm;border:1px solid #dce8e2;background:#f8fcfa}
html{print-color-adjust:exact;-webkit-print-color-adjust:exact}
</style>
<body><header><h1>Informe de entrega</h1><p>$(& $encode $Report.Destination) · $(& $encode $Report.Date)</p></header>$body</body></html>
"@
}

function Write-AgoraReportPdf([string]$Html,[string]$Path) {
    $browsers=@(foreach($directory in @([Environment]::GetFolderPath('ProgramFilesX86'),[Environment]::GetFolderPath('ProgramFiles')) | Where-Object {$_} | Select-Object -Unique){
        foreach($relativePath in 'Microsoft\Edge\Application\msedge.exe','Google\Chrome\Application\chrome.exe'){
            $candidate=Join-Path $directory $relativePath
            if([IO.File]::Exists($candidate)){$candidate}
        }
    })
    if(!$browsers.Count){throw 'Se necesita Microsoft Edge o Google Chrome para exportar a PDF.'}
    $tempRoot=[IO.Path]::GetFullPath([IO.Path]::GetTempPath())
    $folder=Join-Path $tempRoot ('agora-report-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($folder)
    try{
        $source=Join-Path $folder 'entrega.html'
        $pdf=Join-Path $folder 'entrega.pdf'
        [IO.File]::WriteAllText($source,$Html,[Text.UTF8Encoding]::new($false))
        $uri=([uri]$source).AbsoluteUri
        for($index=0;$index -lt $browsers.Count;$index++){
            $profile=Join-Path $folder "browser-$index"
            $args='--headless --disable-gpu --no-first-run --no-pdf-header-footer --user-data-dir="{0}" --print-to-pdf="{1}" "{2}"' -f $profile,$pdf,$uri
            try{
                $process=Start-Process -FilePath $browsers[$index] -ArgumentList $args -WindowStyle Hidden -PassThru
                try{
                    if(!$process.WaitForExit(30000)){ $process.Kill(); continue }
                }finally{$process.Dispose()}
            }catch{ continue }
            if([IO.File]::Exists($pdf) -and ([IO.FileInfo]::new($pdf)).Length -ge 100){
                [IO.File]::Copy($pdf,$Path,$true)
                return
            }
        }
        throw 'El navegador no pudo generar el PDF.'
    }finally{
        $resolved=[IO.Path]::GetFullPath($folder)
        if($resolved.StartsWith($tempRoot,[StringComparison]::OrdinalIgnoreCase) -and [IO.Path]::GetFileName($resolved) -like 'agora-report-*'){
            Remove-Item -LiteralPath $resolved -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Export-AgoraDeliveryReport($Owner,$ConnectionString,$Destination) {
    $picker=[Windows.Forms.SaveFileDialog]::new()
    try{
        $picker.Title='Guardar informe de entrega'
        $picker.Filter='Documento PDF|*.pdf'
        $picker.FileName='Informe de entrega Ágora.pdf'
        if($picker.ShowDialog($Owner) -ne 'OK'){return}
        $mapRows=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name,CONVERT(nvarchar(max),XmlSerialization) AS XmlSerialization FROM dbo.Map ORDER BY Name,Id FOR JSON PATH;')
        $validMaps=@(foreach($row in $mapRows){
            try{
                $layout=[xml]$row.XmlSerialization
                if($layout.SelectSingleNode('/map/tables/table')){$row}
            }catch{}
        })
        $report=@{
            Destination=$Destination;Date=(Get-Date).ToString('dd/MM/yyyy HH:mm');Maps=$validMaps
            Centers=@(Read-AgoraCenters $ConnectionString)
            Users=@(Read-AgoraJson $ConnectionString 'SELECT u.Name,p.Name AS Profile FROM dbo.[User] u LEFT JOIN dbo.UserProfile p ON p.Id=u.ProfileId AND p.DeletionDate IS NULL WHERE u.DeletionDate IS NULL ORDER BY u.Name,u.Id FOR JSON PATH;')
            Routes=@(Read-AgoraKitchenRoutes $ConnectionString)
            Issues=@(Get-MaintenanceInstallationIssues $ConnectionString)
        }
        Write-AgoraReportPdf (ConvertTo-AgoraReportHtml $report) $picker.FileName
        "Informe PDF guardado en $($picker.FileName)."
    }finally{$picker.Dispose()}
}
