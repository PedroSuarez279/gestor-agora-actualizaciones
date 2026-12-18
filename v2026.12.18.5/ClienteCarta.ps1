function Get-ClientWorkspacePath([string]$Server,[string]$Database,[string]$Client) {
    $sha=[Security.Cryptography.SHA256]::Create()
    try { $key=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes("$Server/$Database/$Client".ToLowerInvariant()))).Replace('-','') }
    finally {$sha.Dispose()}
    Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) "GestorCatalogoAgora\Clientes\$key\carta.agora.json"
}

function ConvertTo-CartaCanonical($Value) {
    if ($null -eq $Value -or $Value -is [string] -or $Value.GetType().IsValueType) { return $Value }
    if ($Value -is [Collections.IDictionary] -or $Value -is [pscustomobject]) {
        $keys=if($Value -is [Collections.IDictionary]){$Value.Keys}else{$Value.PSObject.Properties.Name}
        $ordered=[ordered]@{}
        foreach($key in @($keys | Sort-Object)){ $ordered[$key]=ConvertTo-CartaCanonical $Value.$key }
        return $ordered
    }
    if ($Value -is [Collections.IEnumerable]) {
        return ,@(foreach($element in $Value){ConvertTo-CartaCanonical $element})
    }
    $Value
}

function Get-CartaApprovalKey($Draft) {
    $products=@(foreach($product in $Draft.Products) {
        @{Name=[string]$product.Name;Category=[string]$product.Category;Parent=[string]$product.Parent;Family=[string]$product.Family
          PreparationType=[string]$product.PreparationType;PreparationOrder=[string]$product.PreparationOrder;AllergenNote=[string]$product.AllergenNote
          AllergenReviewed=[bool]$product.AllergenReviewed;Color=[string]$product.Color;Ingredients=[string]$product.Ingredients
          Prices=@(foreach($entry in $product.Prices){
              @{Format=[string]$entry.Format;Price=[string]$entry.Price;Tariffs=@(foreach($rate in $entry.Tariffs){@{Name=[string]$rate.Name;Price=[string]$rate.Price}})}
          })}
    })
    $canonical=ConvertTo-CartaCanonical @{Products=$products;Groups=@($Draft.Groups | Where-Object {$_})}
    $json=ConvertTo-Json -InputObject $canonical -Depth 20 -Compress
    $sha=[Security.Cryptography.SHA256]::Create()
    try { [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($json))).Replace('-','') }
    finally {$sha.Dispose()}
}

function Get-CartaQuestions($Draft) {
    $counter=0
    foreach($issue in @(Get-CatalogDeliveryIssues $Draft | Where-Object {$_.Client})){
        $product=$Draft.Products | Where-Object { $_.Index -eq $issue.Id } | Select-Object -First 1
        if($issue.Kind -eq 'Precio'){
            $variant=$product.Prices | Where-Object {$_.Format -eq $issue.Format} | Select-Object -First 1
            $rates=@($variant.Tariffs | Where-Object {!([string]$_.Price).Trim()} | ForEach-Object Name)
            foreach($rate in @($(if($rates.Count){$rates}else{''}))){
                $counter++
                $question=if($rate){"¿Qué precio tiene «$($issue.Format)» en ${rate}?"}else{"¿Qué precio tiene «$($issue.Format)»?"}
                @{Number=$counter;Product=$issue.Product;Id=$issue.Id;Kind='Precio';Format=$issue.Format;Tariff=$rate;Question=$question}
            }
        } else {
            $counter++
            @{Number=$counter;Product=$issue.Product;Id=$issue.Id;Kind=$issue.Kind;Question=$issue.Detail}
        }
    }
}

function Get-CartaReplyProposals([string]$Text,$Questions) {
    $answers=@{}
    foreach($reply in ($Text -split '\r?\n')){
        if($reply -match '^\s*(?<number>\d+)\s*[.)\-:]\s*(?<answer>.+?)\s*$'){
            $number=0
            if (![int]::TryParse($Matches.number,[ref]$number)) { continue }
            if(!$answers.ContainsKey($number)){$answers[$number]=[Collections.Generic.List[string]]::new()}
            $answers[$number].Add($Matches.answer.Trim())
        }
    }
    foreach($question in $Questions){
        $replies=$answers[[int]$question.Number]
        if(!$replies.Count){continue}
        $unique=@($replies | Sort-Object -Unique)
        $answer=$unique -join ' | '
        $amount=$null
        if($unique.Count -eq 1 -and $question.Kind -eq 'Precio' -and $answer -match '^\s*(?<value>\d{1,9}(?:[.,]\d{1,2})?)\s*(?:€|EUR)?\s*$'){
            $amount=(Convert-ServicePrice $Matches.value).Replace('.',',')
        }
        @{Question=$question;Answer=$answer;Price=$amount}
    }
}

function Show-CartaReplyReview($Owner,$Proposals,$Prices) {
    $dialog=New-CatalogDialog $Owner 'Revisar respuesta del cliente' 'Marca las respuestas que quieres registrar'
    try {
        $table=New-CatalogGrid
        $table.SetBounds(24,104,974,450)
        [void]$table.Columns.Add([Windows.Forms.DataGridViewCheckBoxColumn]::new())
        $table.Columns[0].HeaderText='Usar'
        $table.Columns[0].FillWeight=38
        foreach($label in 'Producto','Pregunta','Respuesta','Acción'){
            $column=$table.Columns[$table.Columns.Add('',$label)]
            $column.ReadOnly=$true
        }
        foreach($proposal in $Proposals){
            $q=$proposal.Question
            $matches=@($Prices.Rows | Where-Object {$_.Tag.Tag.DraftId -eq $q.Id -and $_.Cells[1].Value -eq $q.Format})
            $target=if($matches.Count -eq 1){$matches[0]}
            $rate=if($target -and $q.Tariff){$target.Cells[2].Tag | Where-Object Name -eq $q.Tariff | Select-Object -First 1}
            $previous=if($rate){$rate.Price}elseif($target -and !$q.Tariff){$target.Cells[2].Value}
            $canApply=$proposal.Price -and $target -and $target.Cells[0].Value -eq $q.Product -and !([string]$previous).Trim() -and
                ((!$q.Tariff -and !$target.Cells[2].Tag.Count) -or $rate)
            $action=if($canApply){"Asignar $($proposal.Price) €"}else{'Registrar para revisar'}
            $i=$table.Rows.Add(@([bool]$canApply,$q.Product,$q.Question,$proposal.Answer,$action))
            $table.Rows[$i].Tag=@{Proposal=$proposal;Target=if($canApply){$target};Rate=if($canApply){$rate}}
        }
        $save=New-CatalogAction 'Aplicar marcados' 810 576 188 -Primary
        $save.Anchor='Bottom, Right'
        $save.Add_Click({if($table.EndEdit()){$dialog.DialogResult='OK'}})
        $dialog.Controls.AddRange(@($table,$save))
        if($dialog.ShowDialog($Owner) -eq 'OK'){
            foreach($row in $table.Rows){
                if(!$row.Cells[0].Value){continue}
                $entry=$row.Tag
                if($entry.Rate){$entry.Rate.Price=$entry.Proposal.Price}
                elseif($entry.Target){$entry.Target.Cells[2].Value=$entry.Proposal.Price}
                @{Question=$entry.Proposal.Question;Answer=$entry.Proposal.Answer;Applied=[bool]$entry.Target;Date=(Get-Date).ToString('o')}
            }
        }
    }finally{$dialog.Dispose()}
}

function Show-CartaClientDesk($Owner,$Draft,$State,[string]$Destination) {
    $dialog=New-CatalogDialog $Owner 'Inicio por cliente' $Destination
    try {
        $summary=[Windows.Forms.Label]::new()
        $summary.SetBounds(24,101,974,51)
        Set-CatalogStatusStyle $summary
        $summary.Anchor='Top, Left, Right'
        $issues=@(Get-CatalogDeliveryIssues $Draft)
        $approved=$State.Approval -and $State.Approval.Key -eq (Get-CartaApprovalKey $Draft)
        $last=$State.LastPublication
        $lastIsCurrent=$last -and $approved -and $last.Key -eq $State.Approval.Key
        $stage=if(!$Draft.Products.Count){'Cargar'}elseif(!$approved -and $issues.Count){'Revisar'}elseif(!$approved){'Aprobar'}elseif(!$lastIsCurrent){'Publicar'}else{'Verificar'}
        $client=if($State.Client){$State.Client}else{'Carta actual'}
        $summary.Text="$client · $($Draft.Products.Count) productos · $($issues.Count) avisos · Siguiente paso: $stage"
        $choices=@(
            @('Cargar','Cargar documentos…',24), @('Revisar','Revisar pendientes…',217),
            @('Aprobar','Registrar aprobación…',410), @('Publicar','Comparar y publicar…',603), @('Verificar','Ver última publicación…',796)
        )
        $selection=@{Action='';Document=$null}
        foreach($choice in $choices){
            $actionButton=New-CatalogAction $choice[1] $choice[2] 164 180 -Primary:($choice[0] -eq $stage)
            $actionButton.Tag=$choice[0]
            $actionButton.Enabled=($choice[0] -notin 'Aprobar','Publicar' -or ($Draft.Products.Count -and ($choice[0] -ne 'Publicar' -or $approved)))
            $actionButton.Add_Click({ param($sender,$eventArgs) $selection.Action=$sender.Tag; $dialog.DialogResult='OK' })
            $dialog.Controls.Add($actionButton)
        }
        $tabs=[Windows.Forms.TabControl]::new()
        $tabs.SetBounds(24,218,974,320)
        $tabs.Anchor='Top, Bottom, Left, Right'
        $tabs.TabPages.Add('Documentos','Documentos')
        $tabs.TabPages.Add('Respuestas','Respuestas del cliente')
        $documents=$tabs.TabPages['Documentos']
        $answers=$tabs.TabPages['Respuestas']
        $docsGrid=New-CatalogGrid
        $docsGrid.Dock='Fill'
        $docsGrid.ReadOnly=$true
        [void]$docsGrid.Columns.Add('Name','Documento')
        [void]$docsGrid.Columns.Add('When','Añadido')
        foreach($document in $State.Documents){
            $i=$docsGrid.Rows.Add(@($document.Name,$document.Date))
            $docsGrid.Rows[$i].Tag=$document
        }
        $docsGrid.Add_CellDoubleClick({
            if($docsGrid.CurrentRow){
                $selection.Action='Abrir documento'
                $selection.Document=$docsGrid.CurrentRow.Tag
                $dialog.DialogResult='OK'
            }
        })
        $documents.Controls.Add($docsGrid)
        $answerGrid=New-CatalogGrid
        $answerGrid.Dock='Fill'
        $answerGrid.ReadOnly=$true
        foreach($label in 'Producto','Respuesta','Resultado'){[void]$answerGrid.Columns.Add('',$label)}
        foreach($reply in $State.Replies){
            [void]$answerGrid.Rows.Add(@($reply.Question.Product,$reply.Answer,$(if($reply.Applied){'Precio aplicado'}else{'Revisión manual'})))
        }
        $answers.Controls.Add($answerGrid)
        Set-CatalogTabStyle $tabs
        $buttons=@(@('Copiar dudas','Copiar dudas para WhatsApp',24,240),@('Pegar respuesta','Pegar respuesta del cliente…',275,245),@('Guardar','Guardar trabajo',814,184))
        foreach($choice in $buttons){
            $actionButton=New-CatalogAction $choice[1] $choice[2] 558 $choice[3]
            $actionButton.Anchor='Bottom, Left'
            $actionButton.Tag=$choice[0]
            $actionButton.Add_Click({param($sender,$eventArgs) $selection.Action=$sender.Tag; $dialog.DialogResult='OK'})
            $dialog.Controls.Add($actionButton)
        }
        $dialog.Controls.AddRange(@($summary,$tabs))
        $dialog.MinimumSize=$dialog.Size
        if($dialog.ShowDialog($Owner) -eq 'OK'){$selection}
    } finally {$dialog.Dispose()}
}

function Add-CartaClientDocument($State,[string]$Source) {
    $sourceFile=[IO.FileInfo]::new($Source)
    $known=$State.Documents | Where-Object { $_.Source -eq $Source -and $_.Length -eq $sourceFile.Length -and $_.Modified -eq $sourceFile.LastWriteTimeUtc.ToString('o') } | Select-Object -First 1
    if($known){return}
    $copy=$Source
    if($State.ClientPath){
        $folder=Join-Path ([IO.Path]::GetDirectoryName($State.ClientPath)) 'documentos'
        [void][IO.Directory]::CreateDirectory($folder)
        $copy=Join-Path $folder ("$([guid]::NewGuid().ToString('N'))$($sourceFile.Extension)")
        [IO.File]::Copy($Source,$copy)
    }
    $State.Documents=@($State.Documents)+@(@{Name=$sourceFile.Name;Path=$copy;Source=$Source;Date=(Get-Date).ToString('g');Length=$sourceFile.Length;Modified=$sourceFile.LastWriteTimeUtc.ToString('o')})
}

function Show-CartaPublicationRecord($Owner,$Publication,$GetConnection) {
    if(!$Publication){throw 'Todavía no hay una publicación registrada para esta carta.'}
    $dialog=New-CatalogDialog $Owner 'Última publicación de la carta' "$($Publication.Destination) · $($Publication.Date)"
    try {
        $table=New-CatalogGrid
        $table.ReadOnly=$true
        $table.SetBounds(24,104,974,450)
        foreach($heading in 'Producto o formato','Operación','Cambio','Resultado'){[void]$table.Columns.Add('',$heading)}
        $table.Columns[3].FillWeight=155
        $used=[Collections.Generic.HashSet[int]]::new()
        foreach($record in $Publication.Results){
            $i=$table.Rows.Add(@($record.Name,$record.Kind,$record.Detail,$record.Result))
            $table.Rows[$i].Cells[3].ToolTipText=[string]$record.Result
            for($r=0;$r -lt $Publication.Receipts.Count;$r++){
                $receipt=$Publication.Receipts[$r]
                if($receipt.Name -eq $record.Name -and ([string]$record.Detail).StartsWith("$($receipt.Tariff) · ",[StringComparison]::OrdinalIgnoreCase) -and $used.Add($r)){
                    $table.Rows[$i].Tag=$receipt
                    if($receipt.Restored){$table.Rows[$i].Cells[3].Value='Precio restaurado'}
                    break
                }
            }
        }
        $hint=[Windows.Forms.Label]::new()
        $hint.SetBounds(24,570,716,40)
        $hint.Anchor='Bottom, Left, Right'
        $hint.Text='La restauración comprueba el importe actual antes de escribir en Ágora.'
        $restore=New-CatalogAction 'Deshacer precio…' 810 576 188 -Primary
        $restore.Anchor='Bottom, Right'
        $syncRestore={ $restore.Enabled=[bool]($table.CurrentRow -and $table.CurrentRow.Tag -and !$table.CurrentRow.Tag.Restored) }
        $table.Add_CurrentCellChanged({& $syncRestore})
        $restore.Add_Click({
            try{
                $row=$table.CurrentRow
                if(!$row -or !$row.Tag -or $row.Tag.Restored){return}
                $connection=& $GetConnection
                if(!$connection){return}
                if($connection.Destination -ne $Publication.Destination){throw 'La instalación conectada no coincide con esta publicación.'}
                $result=Undo-AgoraReviewPrice $dialog $connection.Connection $connection.Destination $row.Tag
                if($result){
                    $row.Tag.Restored=$true
                    $row.Cells[3].Value=$result
                    $hint.Text=$result
                    & $syncRestore
                }
            }catch{$hint.Text=$_.Exception.GetBaseException().Message}
        })
        $dialog.Controls.AddRange(@($table,$hint,$restore))
        & $syncRestore
        [void]$dialog.ShowDialog($Owner)
    }finally{$dialog.Dispose()}
}
