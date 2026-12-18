param(
    [string]$InstallRoot=$PSScriptRoot,
    [string]$Source,
    [switch]$PrepareRelease,
    [string]$ReleaseVersion
)
$ErrorActionPreference='Stop'
$root=[IO.Path]::GetFullPath($InstallRoot)
$allowedExtensions=@('.ps1','.sql','.json','.cs','.cmd')
$excluded=@('ReleaseAgora.json','VersionGestor.json')
$sha={param($Path)
    $data=[IO.File]::OpenRead($Path)
    try {
        $hash=[Security.Cryptography.SHA256]::Create()
        try { [BitConverter]::ToString($hash.ComputeHash($data)).Replace('-','') } finally {$hash.Dispose()}
    } finally {$data.Dispose()}
}
$versionFile=Join-Path $root 'VersionGestor.json'
if($PrepareRelease){
    if(!$Source -or !$ReleaseVersion){throw 'Indica la carpeta de la versión y su número.'}
    $releaseFolder=[IO.Path]::GetFullPath($Source)
    [void][IO.Directory]::CreateDirectory($releaseFolder)
    if($releaseFolder.TrimEnd('\') -eq $root.TrimEnd('\')){throw 'La carpeta de publicación debe ser distinta de la instalación.'}
    $files=@(foreach($file in Get-ChildItem -LiteralPath $root -File){
        if($file.Extension -notin $allowedExtensions -or $file.Name -in $excluded){continue}
        [IO.File]::Copy($file.FullName,(Join-Path $releaseFolder $file.Name),$true)
        @{Name=$file.Name;Sha256=(& $sha $file.FullName)}
    })
    [IO.File]::WriteAllText((Join-Path $releaseFolder 'ReleaseAgora.json'),(ConvertTo-Json -InputObject @{Version=[string][version]$ReleaseVersion;Files=$files} -Depth 5))
    return
}
$explicitSource=[bool]$Source
if(!$Source){
    if(Test-Path -LiteralPath (Join-Path (Split-Path $root) 'Panel GLOBALTEC.cmd')){return}
    $base=Join-Path $env:LOCALAPPDATA 'GestorCatalogoAgora'
    $master=Join-Path $base 'editor-central.json'
    if(Test-Path -LiteralPath $master){
        $editor=[IO.File]::ReadAllText($master) | ConvertFrom-Json
        if($editor.Root -eq $root){
            & (Join-Path (Split-Path $root) 'PublicarGestor.ps1')
            return
        }
    }
    $settings=Join-Path $base 'actualizaciones.json'
    $channel=Join-Path $root 'CentralInternet.txt'
    if([IO.File]::Exists($channel)){
        $Source=[IO.File]::ReadAllText($channel).Trim()
    } elseif([IO.File]::Exists($settings)){
        $Source=([IO.File]::ReadAllText($settings) | ConvertFrom-Json).Source
    } elseif($env:OneDrive){
        $Source=Join-Path $env:OneDrive 'Globaltec-Actualizaciones'
    }
}
if(!$Source){return}
$online=$Source -match '^https?://'
function Read-CentralBytes([string]$relative,[int]$limit){
    $request=[Net.HttpWebRequest]::Create($Source.TrimEnd('/')+'/'+$relative)
    $request.AllowAutoRedirect=$false
    $request.Timeout=6000
    $request.ReadWriteTimeout=6000
    $request.UserAgent='Globaltec-Gestor/1.0'
    $response=$request.GetResponse()
    $buffer=[IO.MemoryStream]::new()
    try {
        if([int]$response.StatusCode -ne 200){throw 'Servidor de actualizaciones no disponible.'}
        $stream=$response.GetResponseStream()
        $chunk=[byte[]]::new(32768)
        while(($n=$stream.Read($chunk,0,$chunk.Length)) -gt 0){
            if($buffer.Length+$n -gt $limit){throw 'Descarga demasiado grande.'}
            $buffer.Write($chunk,0,$n)
        }
        return ,$buffer.ToArray()
    } finally {$response.Dispose();$buffer.Dispose()}
}
if($online){
    $uri=[uri]$Source
    if($uri.Scheme -ne 'https' -and $uri.Host -ne '127.0.0.1'){throw 'Se requiere HTTPS.'}
    [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12
    $raw=Read-CentralBytes 'ReleaseAgora.json' 262144
    $signature=Read-CentralBytes 'ReleaseAgora.json.sig' 4096
} else {
    $manifestPath=Join-Path $Source 'ReleaseAgora.json'
    if(![IO.File]::Exists($manifestPath)){return}
    $raw=[IO.File]::ReadAllBytes($manifestPath)
    if([IO.File]::Exists("$manifestPath.sig")){$signature=[IO.File]::ReadAllBytes("$manifestPath.sig")}
}
if($online -or !$explicitSource -or $signature){
    $rsa=[Security.Cryptography.RSACryptoServiceProvider]::new()
    $rsa.PersistKeyInCsp=$false
    try {
        $rsa.FromXmlString('<RSAKeyValue><Modulus>0TTryyUf1zR2bXtlK4qGmq9vou4+WmiA9jGrQ2lbqvkF/mwO0ek0M+BRDxSrxfx6rBKX+axNn2kP/cJxFeDzdyZ7FXqgcOUwZVEDfc6EMW2TjIWd0jDmlJi1FW3BkLz5xe9c9p1BZdGDn2VskoU1W7CEibZoBXnVNk942vUCnSJpUWkTXvqVWnDMIL2ElWtrSekty1z1bSE6P1VgMMtp4oe+7bEDl/eC4Jj+RoAz2zwm+gAufhpe90MFUO22Ue8caX+Tk6CV+I6JXFlMYbPTalyvRNaCHBf+5Mc5anJnrkAqAzwvHzD2mdRI9x7JKHUs+im0dq6DbnXe675pasPDiLa4+vVTiR+bhKT0HFO8xm0cKnbnAneH5m/s178ZQVr3yY2lTRxpAqxWeUWxDgY/P2f46Djr/MVENt+2EJEpymBboLH5jwuzhlHaO6gI8XRIq9QnqlZqp8xQb/+9Yu/me82ISib7YgEygEX2YGQt8MWnY9sgZb8SUAjHbfnz7Tml</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>')
        if(!$signature -or !$rsa.VerifyData($raw,'SHA256',$signature)){
            throw 'Firma de actualización incorrecta o pendiente de sincronización.'
        }
    } finally {$rsa.Dispose()}
}
$manifest=[Text.Encoding]::UTF8.GetString($raw).TrimStart([char]0xfeff) | ConvertFrom-Json
if($manifest.Folder){
    if($manifest.Folder -notmatch '^v[0-9]+(\.[0-9]+){1,3}$'){throw 'Ruta de versión incorrecta.'}
    if($online){$Source=$Source.TrimEnd('/')+'/'+$manifest.Folder}else{$Source=Join-Path $Source $manifest.Folder}
}
$current=if([IO.File]::Exists($versionFile)){[version]([IO.File]::ReadAllText($versionFile) | ConvertFrom-Json).Version}else{[version]'2026.12.18.1'}
$next=[version]$manifest.Version
if($next -le $current){return}
if(!$manifest.Files.Count){throw 'La actualización no contiene archivos.'}
$backupRoot=Join-Path $root ".actualizacion-$([guid]::NewGuid().ToString('N'))"
[void][IO.Directory]::CreateDirectory($backupRoot)
$staged=Join-Path $backupRoot 'nuevos'
$previous=Join-Path $backupRoot 'anteriores'
[void][IO.Directory]::CreateDirectory($staged)
[void][IO.Directory]::CreateDirectory($previous)
$names=@{}
$changed=[Collections.Generic.List[string]]::new()
try {
    foreach($entry in $manifest.Files){
        $name=[string]$entry.Name
        if($name -notmatch '^[\p{L}\p{N} _.-]+\.(?:ps1|sql|json|cs|cmd)$' -or
            $name -in $excluded -or $names.ContainsKey($name) -or [IO.Path]::GetFileName($name) -ne $name){
            throw 'El manifiesto contiene un archivo no permitido o repetido.'
        }
        $names[$name]=$true
        $file=Join-Path $staged $name
        if($online){[IO.File]::WriteAllBytes($file,(Read-CentralBytes ([uri]::EscapeDataString($name)) 8388608))}else{[IO.File]::Copy((Join-Path $Source $name),$file)}
        if($entry.Sha256 -notmatch '^[0-9a-f]{64}$' -or (& $sha $file) -ne $entry.Sha256){throw "No coincide la suma de comprobación de $name."}
        if([IO.Path]::GetExtension($name) -eq '.ps1'){
            $tokens=$errors=$null
            [void][System.Management.Automation.Language.Parser]::ParseFile($file,[ref]$tokens,[ref]$errors)
            if($errors.Count){throw "La nueva versión de $name contiene errores de sintaxis."}
        }
    }
    foreach($name in $names.Keys){
        $target=Join-Path $root $name
        if([IO.File]::Exists($target)){[IO.File]::Copy($target,(Join-Path $previous $name))}
    }
    foreach($name in $names.Keys){
        $changed.Add($name)
        [IO.File]::Copy((Join-Path $staged $name),(Join-Path $root $name),$true)
    }
    [IO.File]::WriteAllText($versionFile,(ConvertTo-Json @{Version=[string]$next}))
    "Gestor actualizado a $next."
} catch {
    foreach($name in $changed){
        $old=Join-Path $previous $name
        $target=Join-Path $root $name
        if([IO.File]::Exists($old)){[IO.File]::Copy($old,$target,$true)}
        elseif([IO.File]::Exists($target)){[IO.File]::Delete($target)}
    }
    throw
}
