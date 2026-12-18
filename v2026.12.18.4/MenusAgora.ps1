function Read-AgoraMenus($ConnectionString) {
    Read-AgoraJson $ConnectionString @'
SELECT p.Id,p.Name,p.FamilyId,fa.Name AS Family,p.VatId,v.Name AS Vat,p.PriceLookUpCode AS Plu,
       p.UseAsDirectSale AS Direct,p.AllowCustomNoteInDigitalMenu AS Note,p.MenuTag AS Tag,
       a.Quantity AS Stock,f.SaleableAsMain AS Sell,f.StyleText AS Style,f.StyleBackColor AS Color,
       f.StyleImageId AS ImageId,f.DocumentText AS Document,f.PreparationText AS Preparation,ds.[Text] AS Description,
       (SELECT c.Id,c.Name FROM dbo.ProductCategory pc JOIN dbo.Category c ON c.Id=pc.CategoryId
        WHERE pc.ProductId=p.Id AND c.DeletionDate IS NULL ORDER BY c.Name FOR JSON PATH) AS Categories,
       (SELECT g.Name,g.ItemsCategoryId AS CategoryId,g.MaxItems AS Qty,g.PreparationOrderId AS PrepId
        FROM dbo.MenuGroup g WHERE g.ProductId=p.Id ORDER BY g.MenuGroupIndex FOR JSON PATH) AS Groups,
       (SELECT b.Value FROM dbo.ProductBarcode b WHERE b.ProductId=p.Id ORDER BY b.BarcodeIndex FOR JSON PATH) AS Barcodes,
       (SELECT r.PriceListId AS Id,r.Main AS Amount,r.SpecificVatId AS VatId
        FROM dbo.SaleFormatPrice r WHERE r.SaleFormatId=f.Id FOR JSON PATH) AS Prices
FROM dbo.Product p
LEFT JOIN dbo.Family fa ON fa.Id=p.FamilyId
LEFT JOIN dbo.Vat v ON v.Id=p.VatId
LEFT JOIN dbo.ProductAvailability a ON a.ProductId=p.Id AND p.HasRestrictedAvailability=1
OUTER APPLY (SELECT TOP(1) * FROM dbo.SaleFormat WHERE ProductId=p.Id AND IsBase=1 AND DeletionDate IS NULL ORDER BY Id) f
OUTER APPLY (SELECT TOP(1) [Text] FROM dbo.ProductDataSheet WHERE ProductId=p.Id AND DeletionDate IS NULL ORDER BY Id DESC) ds
WHERE p.Type=N'M' AND p.DeletionDate IS NULL ORDER BY p.Name,p.Id FOR JSON PATH;
'@
}

function New-AgoraMenuRequest($Data) {
    $name=([string]$Data.Name).Trim().ToUpperInvariant()
    if (!$name -or $name.Length -gt 120 -or !$Data.VatId) { throw 'Indica el nombre y el impuesto de venta.' }
    if ($Data.Sell -and !$Data.Groups.Count) { throw 'Añade un grupo de platos antes de activar la venta.' }
    $style=if($Data.Style){$Data.Style}else{$name.Substring(0,[Math]::Min(100,$name.Length))}
    $request=New-ServiceXml menu @{
        action='save';id=[int]$Data.Id;name=$name;vat=$Data.VatId;family=[string]$Data.FamilyId;sell=[int][bool]$Data.Sell
        direct=[int][bool]$Data.Direct;plu=[string]$Data.Plu;stock=[string]$Data.Stock;style=$style
        color=$Data.Color;document=$(if($Data.Document){$Data.Document}else{$name})
        prep=$(if($Data.Preparation){$Data.Preparation}else{$name});tag=[string]$Data.Tag
        image=[string]$Data.ImageId;note=[int][bool]$Data.Note
    }
    if($Data.Stock){$request.DocumentElement.SetAttribute('stock',(Convert-ServicePrice $Data.Stock))}
    foreach($categoryId in $Data.Categories){[void](Add-AgoraOpsElement $request category @{id=[int]$categoryId})}
    for($i=0;$i -lt $Data.Groups.Count;$i++){
        $group=$Data.Groups[$i]
        [void](Add-AgoraOpsElement $request group @{position=$i;name=$group.Name;category=$group.CategoryId;qty=$group.Qty;prep=$group.PrepId})
    }
    foreach($price in $Data.Prices){
        $attributes=@{id=$price.Id;vat=$price.VatId}
        if(([string]$price.Amount).Trim()){$attributes.amount=Convert-ServicePrice $price.Amount}
        [void](Add-AgoraOpsElement $request price $attributes)
    }
    $seen=@{}
    for($i=0;$i -lt $Data.Barcodes.Count;$i++){
        $code=([string]$Data.Barcodes[$i]).Trim()
        if(!$code -or $code.Length -gt 50 -or $seen.ContainsKey($code)){throw 'Los códigos de barras deben ser únicos y tener hasta 50 caracteres.'}
        $seen[$code]=$true
        [void](Add-AgoraOpsElement $request barcode @{position=$i;value=$code})
    }
    if($Data.Description){(Add-AgoraOpsElement $request description @{}).InnerText=$Data.Description}
    if($Data.ImageContent){(Add-AgoraOpsElement $request image @{}).InnerText=$Data.ImageContent}
    $request
}

function Get-AgoraMenuLookup($ConnectionString) {
    @{
        Families=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.Family WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
        Categories=@(Read-AgoraJson $ConnectionString 'SELECT c.Id,CASE WHEN p.Id IS NULL THEN c.Name ELSE CONCAT(p.Name,N'' › '',c.Name) END AS Name FROM dbo.Category c LEFT JOIN dbo.Category p ON p.Id=c.ParentCategoryId WHERE c.DeletionDate IS NULL ORDER BY Name,c.Id FOR JSON PATH;')
        Orders=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PreparationOrder WHERE DeletionDate IS NULL ORDER BY Priority,Id FOR JSON PATH;')
        Taxes=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name,VatRate FROM dbo.Vat WHERE Enabled=1 ORDER BY VatRate,Id FOR JSON PATH;')
        Tariffs=@(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PriceList WHERE DeletionDate IS NULL ORDER BY Name,Id FOR JSON PATH;')
    }
}

function New-AgoraMenuCombo($Control,$Entries,$SelectedId) {
    $Control.DisplayMember='Name'
    foreach($entry in $Entries){[void]$Control.Items.Add($entry)}
    for($i=0;$i -lt $Control.Items.Count;$i++){
        if([int]$Control.Items[$i].Id -eq [int]$SelectedId){$Control.SelectedIndex=$i;return}
    }
}

function Edit-AgoraMenuCourse($Owner,$Lookup,$Course) {
    $dialog=[Windows.Forms.Form]::new()
    try {
        $dialog.Text='Grupo de platos'
        $dialog.Font=$Owner.Font
        $dialog.StartPosition='CenterParent'
        $dialog.ClientSize=[Drawing.Size]::new(700,235)
        $dialog.FormBorderStyle='FixedDialog'
        $dialog.MaximizeBox=$false
        $dialog.BackColor=$canvas
        $name=New-ServiceField $dialog 'Nombre del grupo' 20 $null
        $category=New-ServiceField $dialog 'Categoría de platos a elegir' 56 @()
        $quantity=New-ServiceField $dialog 'Número de platos' 92 $null
        $order=New-ServiceField $dialog 'Orden de preparación' 128 @()
        foreach($control in $name,$category,$quantity,$order){$control.Width=430}
        $name.Text=[string]$Course.Name
        $quantity.Text=if($Course.Qty){[string]$Course.Qty}else{'1'}
        New-AgoraMenuCombo $category $Lookup.Categories $Course.CategoryId
        New-AgoraMenuCombo $order (@([pscustomobject]@{Id=0;Name='Por defecto'})+$Lookup.Orders) $Course.PrepId
        $accept=New-CatalogAction 'Guardar grupo' 500 176 174 -Primary
        $result=@{Course=$null}
        $accept.Add_Click({
            $number=0
            if(!$name.Text.Trim() -or $name.Text.Length -gt 120 -or !$category.SelectedItem -or ![int]::TryParse($quantity.Text,[ref]$number) -or $number -lt 1){
                [void][Windows.Forms.MessageBox]::Show($dialog,'Indica un nombre, una categoría y un número de platos mayor que cero.')
                return
            }
            $result.Course=@{Name=$name.Text.Trim();CategoryId=$category.SelectedItem.Id;Qty=$number;PrepId=$(if($order.SelectedItem.Id){$order.SelectedItem.Id})}
            $dialog.DialogResult='OK'
        })
        $cancel=New-CatalogAction 'Cancelar' 358 176 130
        $cancel.DialogResult='Cancel'
        $dialog.CancelButton=$cancel
        $dialog.Controls.AddRange(@($cancel,$accept))
        if($dialog.ShowDialog($Owner) -eq 'OK'){$result.Course}
    } finally {$dialog.Dispose()}
}

function Edit-AgoraMenu($Owner,$Lookup,$Menu,[switch]$Copy) {
    $dialog=New-CatalogDialog $Owner 'Menú con elección' 'Configura grupos de platos, tarifas y presentación'
    try {
        $tabs=[Windows.Forms.TabControl]::new()
        $tabs.SetBounds(24,104,974,440)
        $tabs.Anchor='Top, Bottom, Left, Right'
        $main=[Windows.Forms.TabPage]::new('Menú')
        $courses=[Windows.Forms.TabPage]::new('Grupos de platos')
        $rates=[Windows.Forms.TabPage]::new('Precios y códigos')
        $appearance=[Windows.Forms.TabPage]::new('Estilo y ficha')
        $tabs.TabPages.AddRange(@($main,$courses,$rates,$appearance))
        Set-CatalogTabStyle $tabs
        $name=New-ServiceField $main 'Nombre del menú' 16 $null
        $vat=New-ServiceField $main 'Impuesto de venta' 50 @()
        $family=New-ServiceField $main 'Familia' 84 @()
        $plu=New-ServiceField $main 'Código PLU' 118 $null
        $stock=New-ServiceField $main 'Cantidad disponible' 152 $null
        $stock.AccessibleDescription='Déjalo vacío para usar disponibilidad ilimitada.'
        $stockHint=[Windows.Forms.Label]::new()
        $stockHint.Text='Deja la cantidad vacía para no limitar la disponibilidad.'
        $stockHint.SetBounds(241,180,615,23)
        $sell=[Windows.Forms.CheckBox]::new()
        $sell.SetBounds(18,210,310,30)
        $sell.Text='Permitir la venta del menú'
        $direct=[Windows.Forms.CheckBox]::new()
        $direct.SetBounds(345,210,310,30)
        $direct.Text='Crear botón de venta directa'
        $categoryLabel=[Windows.Forms.Label]::new()
        $categoryLabel.Text='Categorías del menú'
        $categoryLabel.SetBounds(18,251,218,25)
        $categories=[Windows.Forms.CheckedListBox]::new()
        $categories.DisplayMember='Name'
        $categories.CheckOnClick=$true
        $categories.SetBounds(241,250,615,140)
        foreach($entry in $Lookup.Categories){[void]$categories.Items.Add($entry,($entry.Id -in $Menu.Categories.Id))}
        $main.Controls.AddRange(@($stockHint,$sell,$direct,$categoryLabel,$categories))
        $name.Text=if($Copy){"$($Menu.Name) COPIA"}else{[string]$Menu.Name}
        $plu.Text=if(!$Copy){[string]$Menu.Plu}
        $stock.Text=if($null -ne $Menu.Stock){([decimal]$Menu.Stock).ToString('0.##',[Globalization.CultureInfo]::GetCultureInfo('es-ES'))}
        $sell.Checked=if($Menu){[bool]$Menu.Sell}else{$true}
        $direct.Checked=[bool]$Menu.Direct
        $name.MaxLength=120
        $plu.MaxLength=50
        New-AgoraMenuCombo $vat $Lookup.Taxes $Menu.VatId
        New-AgoraMenuCombo $family (@([pscustomobject]@{Id=0;Name='Sin familia'})+$Lookup.Families) $Menu.FamilyId

        $groups=[Collections.Generic.List[object]]::new()
        foreach($group in $Menu.Groups){$groups.Add($group)}
        $courseGrid=New-CatalogGrid
        $courseGrid.SetBounds(18,62,925,326)
        $courseGrid.ReadOnly=$true
        foreach($heading in 'Grupo','Categoría de platos','N.º de platos','Orden de preparación'){[void]$courseGrid.Columns.Add('',$heading)}
        $reload={
            $courseGrid.Rows.Clear()
            foreach($group in $groups){
                $category=$Lookup.Categories | Where-Object Id -eq $group.CategoryId | Select-Object -First 1
                $prepOrder=$Lookup.Orders | Where-Object Id -eq $group.PrepId | Select-Object -First 1
                [void]$courseGrid.Rows.Add(@($group.Name,$category.Name,[string]$group.Qty,$prepOrder.Name))
            }
        }
        $add=New-CatalogAction 'Añadir grupo' 18 12 142 -Primary
        $edit=New-CatalogAction 'Editar' 169 12 100
        $remove=New-CatalogAction 'Quitar' 278 12 100
        $up=New-CatalogAction 'Subir' 387 12 100
        $down=New-CatalogAction 'Bajar' 496 12 100
        $up.Tag=-1; $down.Tag=1
        $add.Add_Click({$group=Edit-AgoraMenuCourse $dialog $Lookup $null;if($group){$groups.Add($group);& $reload}})
        $edit.Add_Click({if($courseGrid.CurrentRow){$i=$courseGrid.CurrentRow.Index;$group=Edit-AgoraMenuCourse $dialog $Lookup $groups[$i];if($group){$groups[$i]=$group;& $reload}}})
        $remove.Add_Click({if($courseGrid.CurrentRow){$groups.RemoveAt($courseGrid.CurrentRow.Index);& $reload}})
        $move={
            param($sender,$eventArgs)
            if(!$courseGrid.CurrentRow){return}
            $i=$courseGrid.CurrentRow.Index
            $j=$i+[int]$sender.Tag
            if($j -lt 0 -or $j -ge $groups.Count){return}
            $group=$groups[$i];$groups[$i]=$groups[$j];$groups[$j]=$group
            & $reload
            $courseGrid.CurrentCell=$courseGrid.Rows[$j].Cells[0]
        }
        $up.Add_Click($move);$down.Add_Click($move)
        $courses.Controls.AddRange(@($courseGrid,$add,$edit,$remove,$up,$down))
        & $reload

        $priceGrid=New-CatalogGrid
        $priceGrid.SetBounds(18,16,925,205)
        [void]$priceGrid.Columns.Add('Tariff','Tarifa')
        $priceGrid.Columns[0].ReadOnly=$true
        [void]$priceGrid.Columns.Add('Amount','Precio (€)')
        $specific=[Windows.Forms.DataGridViewComboBoxColumn]::new()
        $specific.HeaderText='Impuesto de tarifa'
        $specific.DisplayMember='Name'
        $specific.ValueMember='Id'
        $specific.DataSource=@([pscustomobject]@{Id=0;Name='Por defecto'})+$Lookup.Taxes
        [void]$priceGrid.Columns.Add($specific)
        foreach($tariff in $Lookup.Tariffs){
            $price=$Menu.Prices | Where-Object Id -eq $tariff.Id | Select-Object -First 1
            $amount=if($null -ne $price.Amount){([decimal]$price.Amount).ToString('0.##',[Globalization.CultureInfo]::GetCultureInfo('es-ES'))}else{''}
            $i=$priceGrid.Rows.Add(@($tariff.Name,$amount,[int]$price.VatId))
            $priceGrid.Rows[$i].Tag=$tariff.Id
        }
        $barcodeLabel=[Windows.Forms.Label]::new()
        $barcodeLabel.Text='Códigos de barras · uno por línea. El primero es el principal.'
        $barcodeLabel.SetBounds(18,235,925,25)
        $barcodes=[Windows.Forms.TextBox]::new()
        $barcodes.Multiline=$true
        $barcodes.ScrollBars='Vertical'
        $barcodes.SetBounds(18,265,925,112)
        if(!$Copy){$barcodes.Text=$Menu.Barcodes.Value -join [Environment]::NewLine}
        $rates.Controls.AddRange(@($priceGrid,$barcodeLabel,$barcodes))

        $style=New-ServiceField $appearance 'Texto del botón' 16 $null
        $document=New-ServiceField $appearance 'Texto para documento' 50 $null
        $preparation=New-ServiceField $appearance 'Texto para comanda' 84 $null
        $tag=New-ServiceField $appearance 'Indicador de platos en comanda' 118 $null
        $description=New-ServiceField $appearance 'Descripción de la ficha' 238 $null
        $description.Multiline=$true
        $description.Height=108
        $description.ScrollBars='Vertical'
        $style.MaxLength=100;$document.MaxLength=$preparation.MaxLength=120;$tag.MaxLength=3
        if(!$Copy){$style.Text=[string]$Menu.Style;$document.Text=[string]$Menu.Document;$preparation.Text=[string]$Menu.Preparation}
        $tag.Text=[string]$Menu.Tag
        $description.Text=[string]$Menu.Description
        $note=[Windows.Forms.CheckBox]::new()
        $note.SetBounds(241,350,615,31)
        $note.Text='Permitir notas del cliente en la carta digital'
        $note.Checked=[bool]$Menu.Note
        $image=@{Id=$Menu.ImageId;Content=''}
        $colorState=@{Value=if($Menu.Color){[string]$Menu.Color}else{'0xFFBACDE2'}}
        $color=New-CatalogAction 'Color del botón' 241 178 165
        $file=New-CatalogAction 'Elegir imagen…' 415 178 165
        $clear=New-CatalogAction 'Quitar imagen' 589 178 150
        $color.Add_Click({
            $picker=[Windows.Forms.ColorDialog]::new()
            try{
                if($picker.ShowDialog($dialog) -eq 'OK'){
                    $colorState.Value=ConvertTo-AgoraButtonColor $picker.Color
                    $color.BackColor=$picker.Color
                }
            }finally{$picker.Dispose()}
        })
        $file.Add_Click({
            $picker=[Windows.Forms.OpenFileDialog]::new()
            try{
                $picker.Filter='Imágenes|*.jpg;*.jpeg;*.png;*.bmp'
                if($picker.ShowDialog($dialog) -eq 'OK'){
                    $image.Content=Get-CatalogPhotoBytes $picker.FileName
                    $file.Text=[IO.Path]::GetFileName($picker.FileName)
                }
            }catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.GetBaseException().Message)}
            finally{$picker.Dispose()}
        })
        $clear.Add_Click({$image.Id=$null;$image.Content='';$file.Text='Elegir imagen…'})
        $appearance.Controls.AddRange(@($color,$file,$clear,$note))
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(24,563,750,50)
        $hint.Anchor='Bottom, Left, Right'
        $hint.Text='Los cambios del editor se guardan juntos en Ágora.'
        $save=New-CatalogAction 'Guardar en Ágora' 810 569 188 -Primary
        $save.Anchor='Bottom, Right'
        $cancel=New-CatalogAction 'Cancelar' 675 569 125
        $cancel.Anchor='Bottom, Right'
        $cancel.DialogResult='Cancel'
        $dialog.CancelButton=$cancel
        $hint.Width=635
        $result=@{Request=$null}
        $save.Add_Click({
            try{
                if(!$priceGrid.EndEdit()){return}
                $priceRows=@(foreach($row in $priceGrid.Rows){
                    $tax=if($row.Cells[2].Value){[int]$row.Cells[2].Value}
                    @{Id=$row.Tag;Amount=[string]$row.Cells[1].Value;VatId=$tax}
                })
                $result.Request=New-AgoraMenuRequest @{
                    Id=$(if(!$Copy){$Menu.Id});Name=$name.Text;VatId=$vat.SelectedItem.Id
                    FamilyId=$(if($family.SelectedItem.Id){$family.SelectedItem.Id});Plu=$plu.Text;Stock=$stock.Text
                    Sell=$sell.Checked;Direct=$direct.Checked;Categories=@($categories.CheckedItems | ForEach-Object Id)
                    Groups=$groups;Prices=$priceRows;Barcodes=@($barcodes.Lines | Where-Object {$_.Trim()})
                    Style=$style.Text;Document=$document.Text;Preparation=$preparation.Text;Tag=$tag.Text
                    Description=$description.Text;Note=$note.Checked;ImageId=$image.Id;ImageContent=$image.Content;Color=$colorState.Value
                }
                $dialog.DialogResult='OK'
            }catch{$hint.Text=$_.Exception.GetBaseException().Message}
        })
        $dialog.MinimumSize=$dialog.Size
        $dialog.Controls.AddRange(@($tabs,$hint,$cancel,$save))
        if($dialog.ShowDialog($Owner) -eq 'OK'){$result.Request}
    } finally {$dialog.Dispose()}
}

function Show-AgoraMenus($Owner,$ConnectionString,$Destination) {
    $dialog=New-CatalogDialog $Owner 'Menús de Ágora' $Destination
    try {
        $filter=[Windows.Forms.TextBox]::new()
        $filter.SetBounds(825,106,173,28)
        $filter.AccessibleName='Buscar menú'
        $filter.Anchor='Top, Right'
        $table=New-CatalogGrid
        $table.SetBounds(24,154,684,423)
        $table.ReadOnly=$true
        foreach($heading in 'Id','Nombre','Familia','Categorías','Impuesto','Vendible'){[void]$table.Columns.Add('',$heading)}
        $table.Columns[0].FillWeight=38
        $table.Columns[1].FillWeight=150
        $state=@{Menus=@(Read-AgoraMenus $ConnectionString)}
        $tariffLabels=@{}
        foreach ($rate in @(Read-AgoraJson $ConnectionString 'SELECT Id,Name FROM dbo.PriceList WHERE DeletionDate IS NULL ORDER BY Id FOR JSON PATH;')) {
            $tariffLabels[[int]$rate.Id]=$rate.Name
        }
        $menuCard=[Windows.Forms.Panel]::new()
        $menuCard.SetBounds(724,154,274,423)
        $menuCard.Anchor='Top, Bottom, Right'
        $menuCard.BackColor=$white
        Set-CatalogRoundedControl $menuCard 10
        $menuCardTitle=[Windows.Forms.Label]::new()
        $menuCardTitle.Font=[Drawing.Font]::new('Segoe UI Semibold',14)
        $menuCardTitle.SetBounds(16,16,242,58)
        $menuCardTitle.AutoEllipsis=$true
        $menuCardDetail=[Windows.Forms.TextBox]::new()
        $menuCardDetail.SetBounds(16,78,242,327)
        $menuCardDetail.Anchor='Top, Bottom, Left, Right'
        $menuCardDetail.Multiline=$true
        $menuCardDetail.ReadOnly=$true
        $menuCardDetail.ScrollBars='Vertical'
        $menuCardDetail.BorderStyle='None'
        $menuCardDetail.BackColor=$white
        $menuCardDetail.AccessibleName='Tarifas y grupos del menú seleccionado'
        $menuCard.Controls.AddRange(@($menuCardTitle,$menuCardDetail))
        $menuDetails={
            $selected=$table.CurrentRow.Tag
            $menuCardTitle.Text=if ($selected) { $selected.Name } else { 'Detalle del menú' }
            if (!$selected) { $menuCardDetail.Text='Selecciona un menú para ver sus tarifas y sus grupos de platos.'; return }
            $menuCardDetail.Lines=[string[]]@(
                'Precios por tarifa'
                foreach ($rate in $selected.Prices) {
                    $label=$tariffLabels[[int]$rate.Id]
                    if ($label) {
                        $value=if ($null -eq $rate.Amount) {'Pendiente'}else{"$($rate.Amount) €"}
                        "$label · $value"
                    }
                }
                ''
                'Grupos de platos'
                foreach ($group in $selected.Groups) {
                    if ($group.Qty -eq 999) { "$($group.Name) · Ilimitado" }
                    else { "$($group.Name) · $($group.Qty)" }
                }
            )
        }
        $table.Add_CurrentCellChanged($menuDetails)
        $redraw={
            $table.Rows.Clear()
            $key=Get-CatalogNameKey $filter.Text
            foreach($menu in $state.Menus){
                if($key -and !(Get-CatalogNameKey $menu.Name).Contains($key)){continue}
                $i=$table.Rows.Add(@([string]$menu.Id,$menu.Name,$menu.Family,($menu.Categories.Name -join ', '),$menu.Vat,$(if($menu.Sell){'Sí'}else{'No'})))
                $table.Rows[$i].Tag=$menu
            }
            & $menuDetails
        }
        $filter.Add_TextChanged({& $redraw})
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(24,586,974,37)
        $hint.Anchor='Bottom, Left, Right'
        Set-CatalogStatusStyle $hint
        $hint.Text='Busca un menú por nombre o crea uno nuevo.'
        $actions=@(@('Nuevo','new',24,84),@('Copiar','copy',116,82),@('Editar','edit',206,82),@('Eliminar','delete',296,90),@('Importar automáticamente…','auto',394,230),@('Importar con revisión…','import',632,184))
        foreach($entry in $actions){
            $button=New-CatalogAction $entry[0] $entry[2] 101 $entry[3] -Primary:($entry[1] -eq 'auto')
            $button.Tag=$entry[1]
            $button.Add_Click({
                param($sender,$eventArgs)
                try {
                    $action=$sender.Tag
                    $menu=if($table.CurrentRow -and $action -notin 'new','import','auto'){$table.CurrentRow.Tag}
                    if(!$menu -and $action -notin 'new','import','auto'){$hint.Text='Selecciona un menú.';return}
                    if($action -eq 'delete'){
                        if([Windows.Forms.MessageBox]::Show($dialog,"¿Retirar «$($menu.Name)» del catálogo de $Destination?",'Eliminar menú','YesNo','Question','Button2') -ne 'Yes'){return}
                        $request=New-ServiceXml menu @{action='delete';id=$menu.Id}
                    }else{
                        $lookup=Get-AgoraMenuLookup $ConnectionString
                        $request=if($action -in 'import','auto'){Select-AgoraMenuDocument $dialog $ConnectionString $lookup -Automatic:($action -eq 'auto')}
                            else{Edit-AgoraMenu $dialog $lookup $menu -Copy:($action -eq 'copy')}
                        if(!$request){return}
                    }
                    $requests=@($request)
                    $results=foreach($item in $requests){
                        $menuName=[string]$item.DocumentElement.GetAttribute('name')
                        try {
                            $audit=Start-AgoraHistory $Destination 'Gestionar menú' $menuName @{Acción=$action;Id=$menu.Id}
                            $saved=Invoke-AgoraXmlSql $ConnectionString 'MenusAgora.sql' $item.OuterXml
                            @{Id=$saved;Name=$menuName;Audit=$audit}
                        }catch{
                            if($requests.Count -eq 1){throw}
                            @{Name=$menuName;Error=$_.Exception.GetBaseException().Message}
                        }
                    }
                    $state.Menus=@(Read-AgoraMenus $ConnectionString)
                    $verifiedCount=0
                    $failures=@(foreach($result in $results){
                        if($result.Error){"$($result.Name) · $($result.Error)";continue}
                        $matched=@($state.Menus | Where-Object Id -eq $result.Id)
                        $verified=if($action -eq 'delete'){!$matched.Count}else{$matched.Count -eq 1}
                        Complete-AgoraHistory $result.Audit @{Id=$result.Id;Verificado=$verified}
                        if($verified){$verifiedCount++}else{"$($result.Name) · guardado pendiente de comprobar"}
                    })
                    & $redraw
                    $hint.Text=if($requests.Count -eq 1){
                        if($verifiedCount){'Cambio guardado y leído en Ágora.'}else{'Guardado pendiente de comprobar en el listado.'}
                    }else{"$verifiedCount de $($requests.Count) menús guardados y verificados en Ágora."}
                    if($requests.Count -gt 1 -and $failures.Count){
                        [void][Windows.Forms.MessageBox]::Show($dialog, ($failures -join "`n`n"), 'Resultado de la importación', 'OK', 'Warning')
                    }
                }catch{$hint.Text=$_.Exception.GetBaseException().Message}
            })
            $dialog.Controls.Add($button)
        }
        $dialog.Controls.AddRange(@($filter,$table,$menuCard,$hint))
        & $redraw
        [void]$dialog.ShowDialog($Owner)
    }finally{$dialog.Dispose()}
}
