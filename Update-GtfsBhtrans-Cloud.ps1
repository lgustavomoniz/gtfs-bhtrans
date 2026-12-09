#Requires -Version 5.1
<#
.SYNOPSIS
    Baixa o GTFS estático da BHTrans (Belo Horizonte) quando existe uma versão nova,
    gera um GeoPackage pronto para o QGIS e guarda tudo em um bucket S3-compatível
    (Cloudflare R2, Backblaze B2, AWS S3...).

    MODO NUVEM (-Bucket informado): todo o processamento acontece numa pasta temporária
    que é apagada no final; ZIP, GeoPackage e o estado da última versão ficam no bucket.

.DESCRIPTION
    Fluxo geral:
      0. Prepara pastas e arquivo de log
      1. Verifica pré-requisitos (PowerShell, GDAL: ogr2ogr / ogrinfo)
      2. Descobre a URL do ZIP no portal de dados abertos da PBH (API CKAN)
      3. Consulta a versão remota (HEAD: ETag / Last-Modified) e compara com a última versão usada
      4. Baixa o ZIP e valida (tamanho, assinatura PK, SHA-256)
      5. Extrai o ZIP
      6. Valida a estrutura do GTFS (arquivos e colunas obrigatórias)
      7. Valida o conteúdo (coordenadas, integridade referencial, vigência do feed)
      8. Gera as camadas (paradas enriquecidas com as rotas que as atendem, trajetos por rota,
         tabelas) e grava em GeoPackage com ogr2ogr
      9. Confere o GeoPackage com ogrinfo (contagem de feições, SRS, extensão)
     10. Publica o resultado, salva o estado da versão e remove versões antigas

    IMPORTANTE: a página do dataset informa que a URL do ZIP é fixa e que a data de
    "Última Atualização" do portal NÃO muda, embora o arquivo seja atualizado diariamente.
    Por isso a versão é identificada pelos cabeçalhos HTTP do arquivo (ETag/Last-Modified)
    e confirmada pelo hash SHA-256 do conteúdo baixado.

.PARAMETER DataDir
    Pasta de trabalho. Padrão: .\data ao lado do script.

.PARAMETER Force
    Ignora a comparação de versão e reprocessa mesmo que nada tenha mudado.

.PARAMETER IncludeStopTimes
    Inclui a tabela stop_times no GeoPackage (arquivo grande; desligado por padrão).

.PARAMETER SkipStopRoutes
    Não enriquece a camada stops com as rotas de cada parada (evita ler o stop_times.txt, que é grande).

.PARAMETER Bucket
    Nome do bucket. Padrão: variável de ambiente GTFS_BUCKET. Ativa o modo nuvem.

.PARAMETER Endpoint
    URL do endpoint S3-compatível. Padrão: variável GTFS_S3_ENDPOINT.
    R2: https://<ACCOUNT_ID>.r2.cloudflarestorage.com | B2: https://s3.<região>.backblazeb2.com

.PARAMETER Prefix
    "Pasta" dentro do bucket. Padrão: gtfs-bhtrans.

.PARAMETER KeepWorkDir
    No modo nuvem, não apaga a pasta temporária no final (útil para depurar).

.PARAMETER KeepVersions
    Quantas versões antigas (ZIP, pasta extraída, GeoPackage) manter. 0 = nunca apagar.

.PARAMETER LocalZip
    Processa um ZIP local em vez de baixar (útil para testes e reprocessamento).

.EXAMPLE
    .\Update-GtfsBhtrans.ps1
.EXAMPLE
    .\Update-GtfsBhtrans.ps1 -Force -IncludeStopTimes
.NOTES
    Credenciais (modo nuvem): variáveis de ambiente AWS_ACCESS_KEY_ID e AWS_SECRET_ACCESS_KEY
    (nunca coloque chaves no código). Requer o AWS CLI ('aws') no PATH, além do GDAL.
    Requer GDAL no PATH. No Windows, abra o "OSGeo4W Shell" (instalado com o QGIS/OSGeo4W)
    ou adicione a pasta bin do GDAL ao PATH antes de executar.
    Códigos de saída: 0 = sucesso (ou sem versão nova); 1 = erro.
#>
[CmdletBinding()]
param(
    [string]$DataDir = '',
    [switch]$Force,
    [switch]$IncludeStopTimes,
    [switch]$SkipStopRoutes,
    [int]$KeepVersions = 7,
    [string]$LocalZip = '',
    [string]$Bucket = $env:GTFS_BUCKET,
    [string]$Endpoint = $env:GTFS_S3_ENDPOINT,
    [string]$Prefix = 'gtfs-bhtrans',
    [switch]$KeepWorkDir
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'          # Para no primeiro erro (como o "set -e" do bash)
$ProgressPreference    = 'SilentlyContinue'   # A barra de progresso deixa o download muito lento no PS 5.1
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# --- Configuração ---------------------------------------------------------

$DatasetUrl     = 'https://dados.pbh.gov.br/dataset/gtfs'
$CkanApiUrl     = 'https://dados.pbh.gov.br/api/3/action/package_show?id=gtfs'
$FallbackZipUrl = 'https://s3.amazonaws.com/mobilibus-uploads/gtfs/GTFSBHTRANS.zip'

# Abaixo disso o download é considerado falho (páginas de erro HTML são pequenas)
$MinZipBytes = 100000

# Caixa aproximada de Belo Horizonte e entorno (margem generosa). Fora dela gera apenas AVISO.
$BhBbox = @{ MinLat = -20.4; MaxLat = -19.5; MinLon = -44.4; MaxLon = -43.6 }

# Arquivos exigidos pela especificação GTFS e colunas mínimas que o script usa
$RequiredFiles   = @('agency.txt', 'stops.txt', 'routes.txt', 'trips.txt', 'stop_times.txt')
$RequiredColumns = @{
    'stops.txt'      = @('stop_id', 'stop_lat', 'stop_lon')
    'routes.txt'     = @('route_id', 'route_type')
    'trips.txt'      = @('route_id', 'service_id', 'trip_id')
    'shapes.txt'     = @('shape_id', 'shape_pt_lat', 'shape_pt_lon', 'shape_pt_sequence')
    'stop_times.txt' = @('trip_id', 'stop_id', 'stop_sequence')
}

# Tabelas sem geometria que vão para o GeoPackage (as que existirem no feed)
$TableFiles = @('agency', 'routes', 'trips', 'calendar', 'calendar_dates', 'feed_info')
if ($IncludeStopTimes) { $TableFiles += 'stop_times' }

$CloudMode   = [bool]$Bucket
$AutoWorkDir = $false
$Prefix      = $Prefix.Trim('/')
if (-not $DataDir) {
    if ($CloudMode) {
        # Nuvem: área de trabalho temporária, apagada no final (nada fica salvo no disco)
        $DataDir = Join-Path ([IO.Path]::GetTempPath()) ('gtfs_bhtrans_' + [guid]::NewGuid().ToString('N'))
        $AutoWorkDir = $true
    }
    else {
        $base    = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
        $DataDir = Join-Path $base 'data'
    }
}
$Dirs = @{
    Downloads = Join-Path $DataDir 'downloads'   # ZIPs baixados
    Raw       = Join-Path $DataDir 'raw'         # GTFS extraído (.txt)
    Output    = Join-Path $DataDir 'output'      # GeoPackages gerados
    State     = Join-Path $DataDir 'state'       # última versão processada
    Logs      = Join-Path $DataDir 'logs'
}
$StateFile  = Join-Path $Dirs.State 'last_version.json'
$script:LogFile   = $null
$script:WarnCount = 0

# --- Funções auxiliares ---------------------------------------------------

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO', 'OK', 'WARN', 'ERRO')][string]$Level = 'INFO'
    )
    $line  = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level.PadRight(4), $Message
    $color = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'ERRO' { 'Red' } default { 'Gray' } }
    Write-Host $line -ForegroundColor $color
    if ($script:LogFile) { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 }
    if ($Level -eq 'WARN') { $script:WarnCount++ }
}

function Write-Step {
    param([int]$Number, [string]$Title)
    Write-Host ''
    Write-Log ("==== Etapa {0}: {1}" -f $Number, $Title)
}

# Hashtable que diferencia maiúsculas de minúsculas: IDs do GTFS são sensíveis a caixa
# (o @{} padrão do PowerShell não é e juntaria 'a1' com 'A1')
function New-IdMap { return [hashtable]::new([StringComparer]::Ordinal) }

# Lê uma propriedade que pode não existir (evita erro do StrictMode)
function Get-Prop {
    param($Object, [string]$Name)
    if ($null -ne $Object -and $Object.PSObject.Properties[$Name]) { return $Object.PSObject.Properties[$Name].Value }
    return $null
}

# Cabeçalhos HTTP: PS 5.1 devolve string, PS 7 devolve string[]; nomes não diferenciam maiúsculas
function Get-HeaderValue {
    param($Headers, [string]$Name)
    if ($null -eq $Headers) { return $null }
    foreach ($key in $Headers.Keys) {
        if ($key -ieq $Name) { return ([string]($Headers[$key] -join ',')).Trim() }
    }
    return $null
}

# Executa GDAL capturando saída e código de retorno (stderr do GDAL não deve derrubar o script no PS 5.1)
function Invoke-Gdal {
    param([string]$Exe, [string[]]$GdalArgs)
    $previous = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $lines = & $Exe @GdalArgs 2>&1 | ForEach-Object { "$_" } | Where-Object { $_ -ne 'System.Management.Automation.RemoteException' }
        $code  = $LASTEXITCODE
    }
    finally { $ErrorActionPreference = $previous }
    [pscustomobject]@{ ExitCode = $code; Output = ($lines -join [Environment]::NewLine) }
}

# Converte texto em double SEMPRE com cultura invariante (pt-BR usaria vírgula decimal)
function ConvertTo-InvariantDouble {
    param([string]$Text)
    $d = 0.0
    if ([double]::TryParse($Text, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return $d }
    return $null
}

# Lê só o cabeçalho de um CSV/TXT (remove BOM e aspas)
function Get-CsvHeader {
    param([string]$Path)
    $reader = [IO.StreamReader]::new($Path, [Text.Encoding]::UTF8, $true)
    try { $line = $reader.ReadLine() } finally { $reader.Dispose() }
    if ([string]::IsNullOrWhiteSpace($line)) { return @() }
    return @($line.TrimStart([char]0xFEFF).Split(',') | ForEach-Object { $_.Trim().Trim('"') })
}

# Divide uma linha CSV que contém aspas (usado só quando a linha tem '"')
function Split-CsvLine {
    param([string]$Line)
    $fields = [Collections.Generic.List[string]]::new()
    $sb = [Text.StringBuilder]::new()
    $inQuotes = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $c = $Line[$i]
        if ($inQuotes) {
            if ($c -eq '"') {
                if ($i + 1 -lt $Line.Length -and $Line[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ }
                else { $inQuotes = $false }
            }
            else { [void]$sb.Append($c) }
        }
        elseif ($c -eq '"') { $inQuotes = $true }
        elseif ($c -eq ',') { $fields.Add($sb.ToString()); [void]$sb.Clear() }
        else { [void]$sb.Append($c) }
    }
    $fields.Add($sb.ToString())
    return , $fields.ToArray()
}

function ConvertTo-CsvField {
    param([string]$Text)
    if ($null -eq $Text) { $Text = '' }
    return '"' + $Text.Replace('"', '""') + '"'
}

# --- Funções de nuvem (AWS CLI apontando para qualquer endpoint S3-compatível) ---

function Get-CloudKey {
    param([string]$Key)
    if ($Prefix) { return "$Prefix/$Key" }
    return $Key
}

function Get-CloudUri {
    param([string]$Key)
    return 's3://{0}/{1}' -f $Bucket, (Get-CloudKey $Key)
}

function Invoke-Aws {
    param([string[]]$AwsArgs)
    $full = @($AwsArgs)
    if ($Endpoint) { $full += @('--endpoint-url', $Endpoint) }
    $previous = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        # Linhas vazias do stderr nativo aparecem como 'RemoteException' no PowerShell: descartamos
        $lines = & aws @full 2>&1 | ForEach-Object { "$_" } | Where-Object { $_ -and $_ -ne 'System.Management.Automation.RemoteException' }
        $code  = $LASTEXITCODE
    }
    finally { $ErrorActionPreference = $previous }
    [pscustomobject]@{ ExitCode = $code; Output = ($lines -join [Environment]::NewLine) }
}

# Metadados de um objeto: $null se NÃO existe; erro para qualquer outra falha (credencial, rede, permissão)
function Get-CloudObject {
    param([string]$Key)
    $r = Invoke-Aws @('s3api', 'head-object', '--bucket', $Bucket, '--key', (Get-CloudKey $Key))
    if ($r.ExitCode -eq 0) { return ($r.Output | ConvertFrom-Json) }
    if ($r.Output -match '\b404\b|Not Found|NoSuchKey') { return $null }
    throw ("Falha ao consultar {0}:`n{1}" -f (Get-CloudUri $Key), $r.Output)
}

function Copy-ToCloud {
    param([string]$LocalPath, [string]$Key)
    $r = Invoke-Aws @('s3', 'cp', $LocalPath, (Get-CloudUri $Key), '--only-show-errors')
    if ($r.ExitCode -ne 0) { throw ("Falha ao enviar {0}:`n{1}" -f (Get-CloudUri $Key), $r.Output) }
}

function Copy-FromCloud {
    param([string]$Key, [string]$LocalPath)
    $r = Invoke-Aws @('s3', 'cp', (Get-CloudUri $Key), $LocalPath, '--only-show-errors')
    if ($r.ExitCode -ne 0) { throw ("Falha ao baixar {0}:`n{1}" -f (Get-CloudUri $Key), $r.Output) }
}

# Cópia dentro do próprio bucket (sem reenviar o arquivo).
# Usa s3api copy-object: o 'aws s3 cp' entre dois caminhos s3:// consulta tags (GetObjectTagging),
# que o Cloudflare R2 não implementa; o copy-object faz só a cópia (limite de 5 GB por objeto).
function Copy-WithinCloud {
    param([string]$FromKey, [string]$ToKey)
    $source = '{0}/{1}' -f $Bucket, (Get-CloudKey $FromKey)
    $r = Invoke-Aws @('s3api', 'copy-object', '--bucket', $Bucket, '--key', (Get-CloudKey $ToKey), '--copy-source', $source)
    if ($r.ExitCode -ne 0) { throw ("Falha ao copiar {0} -> {1}:`n{2}" -f (Get-CloudUri $FromKey), (Get-CloudUri $ToKey), $r.Output) }
}

function Read-State {
    if (-not (Test-Path -LiteralPath $StateFile)) { return $null }
    try { return (Get-Content -LiteralPath $StateFile -Raw -Encoding UTF8 | ConvertFrom-Json) }
    catch { Write-Log 'Arquivo de estado ilegível; será ignorado.' 'WARN'; return $null }
}

function Save-State {
    param([hashtable]$State)
    $State | ConvertTo-Json | Set-Content -LiteralPath $StateFile -Encoding UTF8
}

# Carimbo da versão: usa o Last-Modified do servidor (UTC) ou, se ausente, a hora atual
function Get-VersionStamp {
    param([string]$LastModified)
    if ($LastModified) {
        $dto = [DateTimeOffset]::MinValue
        if ([DateTimeOffset]::TryParse($LastModified, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$dto)) {
            return $dto.UtcDateTime.ToString('yyyyMMdd_HHmm')
        }
    }
    return (Get-Date).ToString('yyyyMMdd_HHmm')
}

# Descobre a URL do ZIP: 1) API CKAN, 2) HTML da página, 3) URL conhecida (com aviso)
function Resolve-GtfsUrl {
    try {
        $resp = Invoke-RestMethod -Uri $CkanApiUrl -TimeoutSec 60
        if (-not $resp.success) { throw 'A API CKAN respondeu success=false.' }
        $res = @($resp.result.resources) | Where-Object { $_.url -match '\.zip(\?|$)' } | Select-Object -First 1
        if (-not $res) { throw 'Nenhum recurso .zip encontrado no dataset.' }
        Write-Log ("metadata_modified do dataset (pode não refletir a atualização diária do arquivo): {0}" -f $resp.result.metadata_modified)
        return [string]$res.url
    }
    catch { Write-Log ("Falha na API CKAN: {0}. Tentando a página HTML..." -f $_.Exception.Message) 'WARN' }

    try {
        $html = (Invoke-WebRequest -Uri $DatasetUrl -UseBasicParsing -TimeoutSec 60).Content
        $m = [regex]::Match($html, 'https?://[^"''\s<>]+\.zip')
        if ($m.Success) { return $m.Value }
        throw 'Nenhum link .zip encontrado na página.'
    }
    catch { Write-Log ("Falha ao ler a página: {0}. Usando a URL conhecida." -f $_.Exception.Message) 'WARN' }

    return $FallbackZipUrl
}

# Lê shapes.txt em fluxo (arquivo grande) e monta uma LINESTRING WKT por shape_id.
# Usa o texto original das coordenadas (sem reformatar números) e ordena por shape_pt_sequence.
function Read-ShapesAsWkt {
    param([string]$Path)

    $header = Get-CsvHeader $Path
    $iId  = [Array]::IndexOf($header, 'shape_id')
    $iLat = [Array]::IndexOf($header, 'shape_pt_lat')
    $iLon = [Array]::IndexOf($header, 'shape_pt_lon')
    $iSeq = [Array]::IndexOf($header, 'shape_pt_sequence')
    $maxIdx = ($iId, $iLat, $iLon, $iSeq | Measure-Object -Maximum).Maximum

    $ci = [Globalization.CultureInfo]::InvariantCulture
    $ns = [Globalization.NumberStyles]::Float
    $shapes = New-IdMap
    $stats  = @{ Rows = 0; BadRows = 0; OutOfBox = 0; ShortShapes = 0; Unsorted = 0 }
    $lat = 0.0; $lon = 0.0; $seq = 0.0

    $reader = [IO.StreamReader]::new($Path, [Text.Encoding]::UTF8, $true)
    try {
        [void]$reader.ReadLine()   # cabeçalho
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($line.Length -eq 0) { continue }
            $stats.Rows++
            if ($line.IndexOf('"') -ge 0) { $f = Split-CsvLine $line } else { $f = $line.Split(',') }

            if ($f.Length -le $maxIdx -or
                -not [double]::TryParse($f[$iLat], $ns, $ci, [ref]$lat) -or
                -not [double]::TryParse($f[$iLon], $ns, $ci, [ref]$lon) -or
                -not [double]::TryParse($f[$iSeq], $ns, $ci, [ref]$seq) -or
                $lat -lt -90 -or $lat -gt 90 -or $lon -lt -180 -or $lon -gt 180) {
                $stats.BadRows++
                continue
            }
            if ($lat -lt $BhBbox.MinLat -or $lat -gt $BhBbox.MaxLat -or $lon -lt $BhBbox.MinLon -or $lon -gt $BhBbox.MaxLon) { $stats.OutOfBox++ }

            $id = $f[$iId].Trim()
            if (-not $shapes.ContainsKey($id)) {
                $shapes[$id] = @{
                    Seq    = [Collections.Generic.List[double]]::new()
                    Xy     = [Collections.Generic.List[string]]::new()
                    Sorted = $true
                }
            }
            $e = $shapes[$id]
            if ($e.Seq.Count -gt 0 -and $seq -lt $e.Seq[$e.Seq.Count - 1]) { $e.Sorted = $false }
            $e.Seq.Add($seq)
            $e.Xy.Add($f[$iLon].Trim() + ' ' + $f[$iLat].Trim())
        }
    }
    finally { $reader.Dispose() }

    $result = New-IdMap
    foreach ($id in $shapes.Keys) {
        $e = $shapes[$id]
        if ($e.Seq.Count -lt 2) { $stats.ShortShapes++; continue }   # linha precisa de 2+ pontos
        $xy = $e.Xy.ToArray()
        if (-not $e.Sorted) {
            $stats.Unsorted++
            $keys = $e.Seq.ToArray()
            [Array]::Sort($keys, $xy)
        }
        $result[$id] = [pscustomobject]@{ Wkt = 'LINESTRING (' + ($xy -join ', ') + ')'; Points = $xy.Length }
    }
    return [pscustomobject]@{ Shapes = $result; Stats = $stats; TotalShapes = $shapes.Count }
}

# Lê stop_times.txt em fluxo (arquivo grande) e descobre quais rotas atendem cada parada.
# Cadeia de relações: stop_times (trip_id, stop_id) -> trips (trip_id -> route_id) -> routes.
function Read-StopRoutes {
    param([string]$Path, [hashtable]$TripRoute, [hashtable]$StopIds)

    $header = Get-CsvHeader $Path
    $iTrip = [Array]::IndexOf($header, 'trip_id')
    $iStop = [Array]::IndexOf($header, 'stop_id')
    $maxIdx = [Math]::Max($iTrip, $iStop)

    $byStop = New-IdMap   # stop_id -> conjunto de route_id (sem repetição)
    $stats  = @{ Rows = 0; BadRows = 0; UnknownTrip = 0; UnknownStop = 0 }

    $reader = [IO.StreamReader]::new($Path, [Text.Encoding]::UTF8, $true)
    try {
        [void]$reader.ReadLine()   # cabeçalho
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($line.Length -eq 0) { continue }
            $stats.Rows++
            if ($stats.Rows % 1000000 -eq 0) { Write-Log ("  stop_times.txt: {0:N0} linhas lidas..." -f $stats.Rows) }
            if ($line.IndexOf('"') -ge 0) { $f = Split-CsvLine $line } else { $f = $line.Split(',') }
            if ($f.Length -le $maxIdx) { $stats.BadRows++; continue }

            $trip = $f[$iTrip].Trim(); $stop = $f[$iStop].Trim()
            if (-not $TripRoute.ContainsKey($trip)) { $stats.UnknownTrip++; continue }
            if (-not $StopIds.ContainsKey($stop))   { $stats.UnknownStop++; continue }
            if (-not $byStop.ContainsKey($stop)) { $byStop[$stop] = [Collections.Generic.HashSet[string]]::new() }
            [void]$byStop[$stop].Add($TripRoute[$trip])
        }
    }
    finally { $reader.Dispose() }
    return [pscustomobject]@{ ByStop = $byStop; Stats = $stats }
}

# Adiciona uma camada ao GeoPackage com ogr2ogr (cria o arquivo na primeira chamada)
function Add-GpkgLayer {
    param([string]$Gpkg, [string]$Source, [string]$Layer, [string[]]$Extra = @())
    $gdalArgs = @('-f', 'GPKG', $Gpkg, $Source, '-nln', $Layer)
    if (Test-Path -LiteralPath $Gpkg) { $gdalArgs += '-update' }
    $gdalArgs += $Extra
    $r = Invoke-Gdal 'ogr2ogr' $gdalArgs
    if ($r.ExitCode -ne 0 -or $r.Output -match '(?im)^\s*ERROR') {
        throw ("ogr2ogr falhou na camada '{0}' (código {1}):`n{2}" -f $Layer, $r.ExitCode, $r.Output)
    }
    if ($r.Output.Trim()) { Write-Log ("ogr2ogr [{0}]: {1}" -f $Layer, $r.Output.Trim()) 'WARN' }
}

function Get-LayerInfo {
    param([string]$Gpkg, [string]$Layer)
    $r = Invoke-Gdal 'ogrinfo' @('-so', $Gpkg, $Layer)
    if ($r.ExitCode -ne 0) { throw ("ogrinfo falhou na camada '{0}':`n{1}" -f $Layer, $r.Output) }
    $count = [regex]::Match($r.Output, 'Feature Count:\s*(\d+)')
    if (-not $count.Success) { throw "Não foi possível ler 'Feature Count' da camada '$Layer'." }
    $ext = [regex]::Match($r.Output, 'Extent:\s*\(([-\d\.eE+]+),\s*([-\d\.eE+]+)\)\s*-\s*\(([-\d\.eE+]+),\s*([-\d\.eE+]+)\)')
    [pscustomobject]@{
        Count  = [int64]$count.Groups[1].Value
        HasSrs = ($r.Output -match '4326|WGS 84')
        Extent = if ($ext.Success) {
            @{
                MinX = ConvertTo-InvariantDouble $ext.Groups[1].Value; MinY = ConvertTo-InvariantDouble $ext.Groups[2].Value
                MaxX = ConvertTo-InvariantDouble $ext.Groups[3].Value; MaxY = ConvertTo-InvariantDouble $ext.Groups[4].Value
            }
        } else { $null }
    }
}

# ===========================================================================
#  EXECUÇÃO PRINCIPAL
# ===========================================================================
try {
    # --- Etapa 0: pastas e log ----------------------------------------------
    foreach ($dir in $Dirs.Values) { [void](New-Item -ItemType Directory -Force -Path $dir) }
    $script:LogFile = Join-Path $Dirs.Logs ('gtfs_bhtrans_{0}.log' -f (Get-Date -Format 'yyyyMMdd'))
    Write-Step 0 'Preparando ambiente'
    if ($CloudMode) {
        Write-Log ("Modo NUVEM | bucket: {0} | prefixo: {1} | endpoint: {2}" -f $Bucket, $Prefix, $(if ($Endpoint) { $Endpoint } else { '(padrão AWS)' }))
        Write-Log "Área de trabalho temporária: $DataDir"
    }
    else { Write-Log "Modo LOCAL | pasta de dados: $DataDir" }

    # --- Etapa 1: pré-requisitos --------------------------------------------
    Write-Step 1 'Verificando pré-requisitos'
    foreach ($tool in 'ogr2ogr', 'ogrinfo') {
        if (-not (Get-Command $tool -ErrorAction SilentlyContinue)) {
            throw "'$tool' não encontrado no PATH. Instale o GDAL (OSGeo4W/QGIS) e execute no OSGeo4W Shell ou adicione a pasta bin do GDAL ao PATH."
        }
    }
    $gdalVersion = (Invoke-Gdal 'ogr2ogr' @('--version')).Output.Trim()
    Write-Log "GDAL encontrado: $gdalVersion" 'OK'
    $v = [regex]::Match($gdalVersion, 'GDAL\s+(\d+)\.(\d+)')
    if ($v.Success -and [int]$v.Groups[1].Value -lt 3) { Write-Log 'GDAL < 3.0: recomendado atualizar.' 'WARN' }
    $formats = (Invoke-Gdal 'ogrinfo' @('--formats')).Output
    foreach ($driver in 'GPKG', 'CSV') {
        if ($formats -notmatch "(?m)^\s*$driver\s+-") { throw "O driver GDAL '$driver' não está disponível nesta instalação." }
    }
    Write-Log 'Drivers GPKG e CSV disponíveis.' 'OK'

    if ($CloudMode) {
        if (-not (Get-Command aws -ErrorAction SilentlyContinue)) {
            throw "'aws' (AWS CLI) não encontrado no PATH. Ele é necessário no modo nuvem (já vem nos runners ubuntu do GitHub Actions)."
        }
        if (-not (($env:AWS_ACCESS_KEY_ID -and $env:AWS_SECRET_ACCESS_KEY) -or $env:AWS_PROFILE)) {
            throw 'Credenciais ausentes: defina AWS_ACCESS_KEY_ID e AWS_SECRET_ACCESS_KEY (ou AWS_PROFILE).'
        }
        if (-not $env:AWS_DEFAULT_REGION) { $env:AWS_DEFAULT_REGION = 'auto' }                  # R2 usa a região 'auto'
        $env:AWS_REQUEST_CHECKSUM_CALCULATION  = 'when_required'    # evita incompatibilidade de checksums novos do AWS CLI
        $env:AWS_RESPONSE_CHECKSUM_VALIDATION  = 'when_required'    # com alguns serviços S3-compatíveis
        $env:AWS_EC2_METADATA_DISABLED = 'true'                     # não tenta buscar credenciais de uma VM da AWS
        $access = Invoke-Aws @('s3api', 'head-bucket', '--bucket', $Bucket)
        if ($access.ExitCode -eq 0) { Write-Log "Acesso ao bucket '$Bucket' confirmado." 'OK' }
        elseif ($access.Output -match '\b404\b|NoSuchBucket|Not Found') {
            throw ("Bucket '{0}' não encontrado (confira o nome e o endpoint):`n{1}" -f $Bucket, $access.Output)
        }
        else {
            # Tokens restritos a objetos podem não ter permissão de HeadBucket; a leitura do estado logo abaixo
            # confirma de verdade o acesso e para com erro claro se as credenciais/permissões estiverem erradas.
            Write-Log ("HeadBucket não confirmou o acesso (pode ser só limitação do token): {0}" -f $access.Output) 'WARN'
        }

        # O estado da última versão mora no bucket (o disco do runner é descartado a cada execução)
        if (Get-CloudObject 'state/last_version.json') {
            Copy-FromCloud 'state/last_version.json' $StateFile
            Write-Log 'Estado da última execução baixado do bucket.'
        }
        else { Write-Log 'Nenhum estado no bucket ainda.' }
    }

    $state = Read-State
    if ($state) { Write-Log ("Última versão processada: {0} (em {1})" -f (Get-Prop $state 'VersionStamp'), (Get-Prop $state 'ProcessedAt')) }
    else        { Write-Log 'Nenhuma versão anterior registrada (primeira execução).' }

    $remote = [pscustomobject]@{ ETag = $null; LastModified = $null; ContentLength = $null }
    $zipPath = $null

    if ($LocalZip) {
        # --- Etapas 2-4 (modo local): usa um ZIP já existente ----------------
        if (-not (Test-Path -LiteralPath $LocalZip)) { throw "ZIP local não encontrado: $LocalZip" }
        $zipPath = (Resolve-Path -LiteralPath $LocalZip).Path
        Write-Step 2 'Modo local: usando ZIP informado (sem consulta ao portal)'
        Write-Log "ZIP: $zipPath"
        $remote.LastModified = ([IO.File]::GetLastWriteTimeUtc($zipPath)).ToString('R')
    }
    else {
        # --- Etapa 2: URL do ZIP ---------------------------------------------
        Write-Step 2 'Localizando o ZIP no portal de dados abertos da PBH'
        $zipUrl = Resolve-GtfsUrl
        Write-Log "URL do ZIP: $zipUrl" 'OK'

        # --- Etapa 3: versão remota vs. última versão ------------------------
        Write-Step 3 'Verificando a versão remota (HEAD: ETag / Last-Modified)'
        try {
            $head = Invoke-WebRequest -Uri $zipUrl -Method Head -UseBasicParsing -TimeoutSec 60
            $remote.ETag          = Get-HeaderValue $head.Headers 'ETag'
            $remote.LastModified  = Get-HeaderValue $head.Headers 'Last-Modified'
            $remote.ContentLength = Get-HeaderValue $head.Headers 'Content-Length'
            Write-Log ("Remoto -> ETag: {0} | Last-Modified: {1} | Tamanho: {2}" -f $remote.ETag, $remote.LastModified, $remote.ContentLength)
        }
        catch { Write-Log ("HEAD falhou ({0}); a decisão será feita pelo hash após o download." -f $_.Exception.Message) 'WARN' }

        $hasRemoteVersion = [bool]($remote.ETag -or $remote.LastModified)
        if (-not $Force -and $state -and $hasRemoteVersion) {
            $sameEtag = (-not $remote.ETag)         -or ($remote.ETag -eq (Get-Prop $state 'ETag'))
            $sameLm   = (-not $remote.LastModified) -or ($remote.LastModified -eq (Get-Prop $state 'LastModified'))
            if ($sameEtag -and $sameLm) {
                Write-Log 'Sem versão nova: cabeçalhos idênticos aos da última execução. Nada a fazer.' 'OK'
                exit 0
            }
        }
        Write-Log 'Versão nova (ou verificação forçada): iniciando download.'

        # --- Etapa 4: download + validação -----------------------------------
        Write-Step 4 'Baixando e validando o ZIP'
        $partFile = Join-Path $Dirs.Downloads ('GTFSBHTRANS_{0:yyyyMMdd_HHmmss}.zip.part' -f (Get-Date))
        Invoke-WebRequest -Uri $zipUrl -OutFile $partFile -UseBasicParsing -TimeoutSec 900
        $zipPath = $partFile
    }

    # Validações do arquivo baixado (valem também para o ZIP local)
    $size = (Get-Item -LiteralPath $zipPath).Length
    if ($size -lt $MinZipBytes) {
        if (-not $LocalZip) { Remove-Item -LiteralPath $zipPath -Force }
        throw "ZIP com apenas $size bytes (mínimo esperado: $MinZipBytes). Download provavelmente falhou."
    }
    $fs = [IO.File]::OpenRead($zipPath)
    try { $magic = New-Object byte[] 4; [void]$fs.Read($magic, 0, 4) } finally { $fs.Dispose() }
    if ($magic[0] -ne 0x50 -or $magic[1] -ne 0x4B) {
        if (-not $LocalZip) { Remove-Item -LiteralPath $zipPath -Force }
        throw 'O arquivo baixado não é um ZIP (assinatura PK ausente) - possivelmente uma página de erro.'
    }
    $sha256 = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash
    Write-Log ("ZIP válido: {0:N0} bytes | SHA-256 {1}" -f $size, $sha256) 'OK'

    # Mesmo conteúdo da última vez? Atualiza só os cabeçalhos no estado e encerra.
    if (-not $Force -and $state -and $sha256 -eq (Get-Prop $state 'Sha256')) {
        if (-not $LocalZip) { Remove-Item -LiteralPath $zipPath -Force }
        $newState = @{}
        foreach ($p in $state.PSObject.Properties) { $newState[$p.Name] = $p.Value }
        $newState['ETag'] = $remote.ETag; $newState['LastModified'] = $remote.LastModified
        $newState['CheckedAt'] = (Get-Date).ToString('o')
        Save-State $newState
        Write-Log 'Conteúdo idêntico ao da última versão (mesmo SHA-256). Nada a fazer.' 'OK'
        exit 0
    }

    # Nomes finais com o carimbo da versão
    $stamp   = Get-VersionStamp $remote.LastModified
    $rawDir  = Join-Path $Dirs.Raw ("gtfs_$stamp")
    $zipFinal = Join-Path $Dirs.Downloads ("GTFSBHTRANS_$stamp.zip")
    if (-not $LocalZip) { Move-Item -LiteralPath $zipPath -Destination $zipFinal -Force; $zipPath = $zipFinal }
    Write-Log "Versão identificada como: $stamp"

    # --- Etapa 5: extração --------------------------------------------------
    Write-Step 5 'Extraindo o ZIP'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($zipPath)   # lança erro se o ZIP estiver corrompido
    try { $entryCount = $archive.Entries.Count } finally { $archive.Dispose() }
    Write-Log "ZIP íntegro: $entryCount entradas."
    if (Test-Path -LiteralPath $rawDir) { Remove-Item -LiteralPath $rawDir -Recurse -Force }
    Expand-Archive -LiteralPath $zipPath -DestinationPath $rawDir -Force
    $stopsHit = Get-ChildItem -LiteralPath $rawDir -Filter 'stops.txt' -Recurse -File | Select-Object -First 1
    if (-not $stopsHit) { throw 'stops.txt não encontrado após a extração; o ZIP não parece ser um GTFS.' }
    $gtfsDir = $stopsHit.DirectoryName   # cobre o caso de os arquivos estarem dentro de uma subpasta
    Write-Log "GTFS extraído em: $gtfsDir" 'OK'

    # --- Etapa 6: estrutura do GTFS -----------------------------------------
    Write-Step 6 'Validando a estrutura do GTFS (arquivos e colunas)'
    $missing = @($RequiredFiles | Where-Object { -not (Test-Path -LiteralPath (Join-Path $gtfsDir $_)) })
    if ($missing.Count -gt 0) { throw ('Arquivos obrigatórios ausentes: ' + ($missing -join ', ')) }
    if (-not ((Test-Path (Join-Path $gtfsDir 'calendar.txt')) -or (Test-Path (Join-Path $gtfsDir 'calendar_dates.txt')))) {
        throw 'É obrigatório existir calendar.txt e/ou calendar_dates.txt.'
    }
    $hasShapes = Test-Path -LiteralPath (Join-Path $gtfsDir 'shapes.txt')
    if (-not $hasShapes) { Write-Log 'shapes.txt ausente: a camada de trajetos NÃO será gerada (só paradas e tabelas).' 'WARN' }

    foreach ($file in $RequiredColumns.Keys) {
        $path = Join-Path $gtfsDir $file
        if (-not (Test-Path -LiteralPath $path)) { continue }
        $cols = Get-CsvHeader $path
        $miss = @($RequiredColumns[$file] | Where-Object { $cols -notcontains $_ })
        if ($miss.Count -gt 0) { throw ("{0}: colunas obrigatórias ausentes: {1}" -f $file, ($miss -join ', ')) }
        # Precisa ter ao menos uma linha de dados além do cabeçalho
        $probe = [IO.StreamReader]::new($path, [Text.Encoding]::UTF8, $true)
        try { [void]$probe.ReadLine(); $firstRow = $probe.ReadLine() } finally { $probe.Dispose() }
        if ([string]::IsNullOrWhiteSpace($firstRow)) { throw "$file não tem nenhuma linha de dados." }
    }
    Write-Log 'Arquivos e colunas obrigatórios presentes.' 'OK'

    # --- Etapa 7: conteúdo --------------------------------------------------
    Write-Step 7 'Validando o conteúdo (coordenadas, relações entre tabelas, vigência)'

    # 7a. Paradas
    $stops = @(Import-Csv -LiteralPath (Join-Path $gtfsDir 'stops.txt') -Encoding UTF8)
    $seenStops = New-IdMap; $dupStops = 0; $badStops = 0; $outStops = 0
    foreach ($s in $stops) {
        if ($seenStops.ContainsKey($s.stop_id)) { $dupStops++ } else { $seenStops[$s.stop_id] = $true }
        $lat = ConvertTo-InvariantDouble $s.stop_lat
        $lon = ConvertTo-InvariantDouble $s.stop_lon
        if ($null -eq $lat -or $null -eq $lon -or ($lat -eq 0 -and $lon -eq 0) -or [math]::Abs($lat) -gt 90 -or [math]::Abs($lon) -gt 180) { $badStops++; continue }
        if ($lat -lt $BhBbox.MinLat -or $lat -gt $BhBbox.MaxLat -or $lon -lt $BhBbox.MinLon -or $lon -gt $BhBbox.MaxLon) { $outStops++ }
    }
    Write-Log ("Paradas: {0} registros" -f $stops.Count)
    if ($dupStops -gt 0) { Write-Log "$dupStops stop_id duplicados em stops.txt." 'WARN' }
    if ($badStops -gt 0) { Write-Log "$badStops paradas sem coordenadas válidas (ficarão sem geometria)." 'WARN' }
    if ($outStops -gt 0) { Write-Log "$outStops paradas fora da caixa esperada de Belo Horizonte (confira a projeção/dados)." 'WARN' }
    if ($badStops -eq $stops.Count) { throw 'Nenhuma parada tem coordenadas válidas.' }

    # 7b. Rotas e viagens (relações route_id / shape_id)
    $routes = @(Import-Csv -LiteralPath (Join-Path $gtfsDir 'routes.txt') -Encoding UTF8)
    $routeById = New-IdMap
    foreach ($r in $routes) { $routeById[$r.route_id] = $r }
    Write-Log ("Rotas: {0} registros" -f $routes.Count)

    $trips = @(Import-Csv -LiteralPath (Join-Path $gtfsDir 'trips.txt') -Encoding UTF8)
    $tripCols    = $trips[0].PSObject.Properties.Name
    $hasShapeCol = $tripCols -contains 'shape_id'
    $hasDirCol   = $tripCols -contains 'direction_id'
    $hasHeadCol  = $tripCols -contains 'trip_headsign'
    if (-not $hasShapeCol) { Write-Log 'trips.txt sem coluna shape_id: não é possível ligar rotas aos trajetos.' 'WARN' }

    $pairs = New-IdMap   # um trajeto por par rota+shape (o mesmo shape pode servir a mais de uma rota)
    $tripRoute = New-IdMap   # trip_id -> route_id (usado para ligar paradas às rotas)
    $tripsNoShape = 0; $tripsBadRoute = 0
    foreach ($t in $trips) {
        $tripRoute[$t.trip_id] = $t.route_id
        if (-not $routeById.ContainsKey($t.route_id)) { $tripsBadRoute++ }
        if ($hasShapeCol -and $t.shape_id) {
            $key = $t.route_id + '|' + $t.shape_id
            if ($pairs.ContainsKey($key)) { $pairs[$key].TripCount++ }
            else {
                $pairs[$key] = [pscustomobject]@{
                    RouteId   = $t.route_id
                    ShapeId   = $t.shape_id
                    Direction = if ($hasDirCol)  { $t.direction_id }  else { '' }
                    Headsign  = if ($hasHeadCol) { $t.trip_headsign } else { '' }
                    TripCount = 1
                }
            }
        }
        else { $tripsNoShape++ }
    }
    Write-Log ("Viagens: {0} registros | pares rota+trajeto: {1}" -f $trips.Count, $pairs.Count)
    if ($tripsBadRoute -gt 0) { Write-Log "$tripsBadRoute viagens apontam para route_id inexistente em routes.txt." 'WARN' }
    if ($tripsNoShape -gt 0)  { Write-Log "$tripsNoShape viagens sem shape_id." 'WARN' }

    # 7c. Vigência do feed
    $feedEnd = $null; $feedVersion = ''
    $feedInfoPath = Join-Path $gtfsDir 'feed_info.txt'
    if (Test-Path -LiteralPath $feedInfoPath) {
        $fi = @(Import-Csv -LiteralPath $feedInfoPath -Encoding UTF8) | Select-Object -First 1
        $feedEnd     = Get-Prop $fi 'feed_end_date'
        $feedVersion = [string](Get-Prop $fi 'feed_version')
    }
    if (-not $feedEnd -and (Test-Path -LiteralPath (Join-Path $gtfsDir 'calendar.txt'))) {
        $cal = @(Import-Csv -LiteralPath (Join-Path $gtfsDir 'calendar.txt') -Encoding UTF8 | Where-Object { $_.end_date })
        if ($cal.Count -gt 0) { $feedEnd = ($cal | Sort-Object end_date -Descending | Select-Object -First 1).end_date }
    }
    if ($feedEnd) {
        Write-Log "Vigência do feed termina em: $feedEnd"
        if ($feedEnd -lt (Get-Date -Format 'yyyyMMdd')) { Write-Log 'O feed está VENCIDO (data final anterior a hoje).' 'WARN' }
    }
    else { Write-Log 'Não foi possível determinar a data final de vigência do feed.' 'WARN' }

    # --- Etapa 8: gerar camadas e gravar o GeoPackage -----------------------
    Write-Step 8 'Gerando camadas e gravando o GeoPackage com ogr2ogr'
    $gisDir = Join-Path $rawDir '_gis'    # CSVs intermediários (o driver CSV do GDAL espera .csv)
    [void](New-Item -ItemType Directory -Force -Path $gisDir)
    $gpkgBuild = Join-Path $Dirs.Output ("bhtrans_gtfs_$stamp.building.gpkg")
    $gpkgFinal = Join-Path $Dirs.Output ("bhtrans_gtfs_$stamp.gpkg")
    if (Test-Path -LiteralPath $gpkgBuild) { Remove-Item -LiteralPath $gpkgBuild -Force }

    # Sem AUTODETECT_TYPE de propósito: stop_id/route_id/shape_id ficam como TEXTO, preservando zeros à esquerda
    # e a fidelidade com o GTFS original (importante para quem vai editar e reexportar).

    # 8a. Paradas: pontos a partir de stop_lon (X) e stop_lat (Y), enriquecidos com as rotas que passam em cada uma
    $stopsCsv = Join-Path $gisDir 'stops.csv'
    $stopsEnriched = $false
    $servedStops = 0
    if ($SkipStopRoutes) {
        Write-Log 'Enriquecimento com rotas desativado (-SkipStopRoutes): stops terá só os atributos originais.'
        Copy-Item -LiteralPath (Join-Path $gtfsDir 'stops.txt') -Destination $stopsCsv -Force
    }
    else {
        Write-Log 'Lendo stop_times.txt para ligar cada parada às suas rotas (pode levar de dezenas de segundos a alguns minutos)...'
        $sr = Read-StopRoutes (Join-Path $gtfsDir 'stop_times.txt') $tripRoute $seenStops
        Write-Log ("stop_times.txt: {0:N0} linhas | paradas com rota: {1}" -f $sr.Stats.Rows, $sr.ByStop.Count)
        if ($sr.Stats.BadRows -gt 0)     { Write-Log ("{0} linhas de stop_times malformadas (ignoradas)." -f $sr.Stats.BadRows) 'WARN' }
        if ($sr.Stats.UnknownTrip -gt 0) { Write-Log ("{0} linhas de stop_times com trip_id inexistente em trips.txt (ignoradas)." -f $sr.Stats.UnknownTrip) 'WARN' }
        if ($sr.Stats.UnknownStop -gt 0) { Write-Log ("{0} linhas de stop_times com stop_id inexistente em stops.txt (ignoradas)." -f $sr.Stats.UnknownStop) 'WARN' }
        if ($sr.ByStop.Count -eq 0) { throw 'Nenhuma parada foi ligada a uma rota: confira as relações stop_times -> trips -> routes.' }

        # Colunas originais (menos as que colidirem com os nomes novos) + 3 colunas novas
        $newCols  = @('n_routes', 'route_ids', 'route_short_names')
        $origCols = @($stops[0].PSObject.Properties.Name | Where-Object { $newCols -notcontains $_ })
        $writer = [IO.StreamWriter]::new($stopsCsv, $false, [Text.UTF8Encoding]::new($false))
        try {
            $headerFields = @($origCols + $newCols | ForEach-Object { ConvertTo-CsvField $_ })
            $writer.WriteLine(($headerFields -join ','))
            foreach ($s in $stops) {
                $routeIds = @(); $names = @()
                if ($sr.ByStop.ContainsKey($s.stop_id)) {
                    $routeIds = @($sr.ByStop[$s.stop_id] | Sort-Object)
                    $names = @($routeIds | ForEach-Object {
                        $n = [string](Get-Prop $routeById[$_] 'route_short_name')
                        if ($n) { $n } else { $_ }      # sem nome curto: usa o route_id
                    } | Sort-Object -Unique)
                }
                if ($routeIds.Count -gt 0) { $servedStops++ }
                $values = @($origCols | ForEach-Object { [string]$s.PSObject.Properties[$_].Value })
                $values += [string]$routeIds.Count
                $values += ($routeIds -join ', ')
                $values += ($names -join ', ')
                $writer.WriteLine((@($values | ForEach-Object { ConvertTo-CsvField $_ }) -join ','))
            }
        }
        finally { $writer.Dispose() }
        # Arquivo .csvt: tipos das colunas (n_routes numérico; o resto texto para preservar IDs com zeros à esquerda)
        $types = @($origCols | ForEach-Object { '"String"' }) + '"Integer"' + '"String"' + '"String"'
        [IO.File]::WriteAllText((Join-Path $gisDir 'stops.csvt'), ($types -join ',') + "`n", [Text.UTF8Encoding]::new($false))
        $stopsEnriched = $true
        $unserved = $stops.Count - $servedStops
        Write-Log ("Paradas atendidas por ao menos uma rota: {0} | sem nenhuma viagem: {1} (normal para estações e paradas inativas)" -f $servedStops, $unserved)
    }
    Add-GpkgLayer $gpkgBuild $stopsCsv 'stops' @(
        '-oo', 'X_POSSIBLE_NAMES=stop_lon', '-oo', 'Y_POSSIBLE_NAMES=stop_lat',
        '-a_srs', 'EPSG:4326', '-nlt', 'POINT')
    Write-Log 'Camada criada: stops (pontos)' 'OK'

    # 8b. Trajetos das rotas: linhas a partir de shapes.txt + atributos de routes/trips
    $expectedShapes = 0
    if ($hasShapes -and $hasShapeCol) {
        Write-Log 'Lendo shapes.txt (pode levar de dezenas de segundos a alguns minutos)...'
        $sh = Read-ShapesAsWkt (Join-Path $gtfsDir 'shapes.txt')
        Write-Log ("shapes.txt: {0:N0} pontos, {1} trajetos" -f $sh.Stats.Rows, $sh.TotalShapes)
        if ($sh.Stats.BadRows -gt 0)     { Write-Log ("{0} pontos de shape inválidos foram descartados." -f $sh.Stats.BadRows) 'WARN' }
        if ($sh.Stats.OutOfBox -gt 0)    { Write-Log ("{0} pontos de shape fora da caixa esperada de BH." -f $sh.Stats.OutOfBox) 'WARN' }
        if ($sh.Stats.ShortShapes -gt 0) { Write-Log ("{0} trajetos com menos de 2 pontos foram ignorados." -f $sh.Stats.ShortShapes) 'WARN' }
        if ($sh.Stats.Unsorted -gt 0)    { Write-Log ("{0} trajetos estavam fora de ordem e foram reordenados por shape_pt_sequence." -f $sh.Stats.Unsorted) }

        $linesCsv = Join-Path $gisDir 'route_shapes.csv'
        $writer = [IO.StreamWriter]::new($linesCsv, $false, [Text.UTF8Encoding]::new($false))
        $usedShapes = New-IdMap; $pairsNoGeom = 0
        try {
            $writer.WriteLine('shape_id,route_id,route_short_name,route_long_name,route_type,route_color_hex,route_text_color_hex,direction_id,trip_headsign,trip_count,n_points,wkt')
            foreach ($p in $pairs.Values) {
                if (-not $sh.Shapes.ContainsKey($p.ShapeId)) { $pairsNoGeom++; continue }
                $shape = $sh.Shapes[$p.ShapeId]
                $route = $routeById[$p.RouteId]
                $color = [string](Get-Prop $route 'route_color');      if ($color) { $color = '#' + $color.Trim().TrimStart('#') }
                $tcolor = [string](Get-Prop $route 'route_text_color'); if ($tcolor) { $tcolor = '#' + $tcolor.Trim().TrimStart('#') }
                $row = @(
                    $p.ShapeId, $p.RouteId,
                    [string](Get-Prop $route 'route_short_name'), [string](Get-Prop $route 'route_long_name'),
                    [string](Get-Prop $route 'route_type'), $color, $tcolor,
                    $p.Direction, $p.Headsign, [string]$p.TripCount, [string]$shape.Points, $shape.Wkt
                ) | ForEach-Object { ConvertTo-CsvField ([string]$_) }
                $writer.WriteLine(($row -join ','))
                $usedShapes[$p.ShapeId] = $true
                $expectedShapes++
            }
        }
        finally { $writer.Dispose() }
        if ($pairsNoGeom -gt 0) { Write-Log "$pairsNoGeom pares rota+trajeto sem geometria válida em shapes.txt (ignorados)." 'WARN' }
        $orphan = @($sh.Shapes.Keys | Where-Object { -not $usedShapes.ContainsKey($_) }).Count
        if ($orphan -gt 0) { Write-Log "$orphan trajetos de shapes.txt não são usados por nenhuma viagem (ignorados)." 'WARN' }
        if ($expectedShapes -eq 0) { throw 'Nenhum trajeto pôde ser gerado a partir de shapes.txt.' }

        Add-GpkgLayer $gpkgBuild $linesCsv 'route_shapes' @(
            '-oo', 'GEOM_POSSIBLE_NAMES=wkt', '-oo', 'KEEP_GEOM_COLUMNS=NO',
            '-a_srs', 'EPSG:4326', '-nlt', 'LINESTRING')
        Write-Log ("Camada criada: route_shapes ({0} linhas)" -f $expectedShapes) 'OK'
    }

    # 8c. Tabelas sem geometria (para consulta e edição dos atributos no QGIS)
    $tableCounts = @{}
    foreach ($name in $TableFiles) {
        $src = Join-Path $gtfsDir "$name.txt"
        if (-not (Test-Path -LiteralPath $src)) { Write-Log "Tabela $name.txt não existe neste feed (ignorada)."; continue }
        $csv = Join-Path $gisDir "$name.csv"
        Copy-Item -LiteralPath $src -Destination $csv -Force
        Add-GpkgLayer $gpkgBuild $csv $name
        $tableCounts[$name] = $true
        Write-Log "Tabela criada: $name" 'OK'
    }

    # --- Etapa 9: verificação do GeoPackage ---------------------------------
    Write-Step 9 'Verificando o GeoPackage gerado (ogrinfo)'
    $checks = @(@{ Layer = 'stops'; Expected = $stops.Count; Spatial = $true })
    if ($expectedShapes -gt 0)     { $checks += @{ Layer = 'route_shapes'; Expected = $expectedShapes; Spatial = $true } }
    if ($tableCounts['routes'])    { $checks += @{ Layer = 'routes'; Expected = $routes.Count; Spatial = $false } }
    if ($tableCounts['trips'])     { $checks += @{ Layer = 'trips';  Expected = $trips.Count;  Spatial = $false } }

    foreach ($c in $checks) {
        $info = Get-LayerInfo $gpkgBuild $c.Layer
        if ($info.Count -ne $c.Expected) { throw ("Camada '{0}': {1} feições no GeoPackage, esperado {2}." -f $c.Layer, $info.Count, $c.Expected) }
        if ($c.Spatial) {
            if (-not $info.HasSrs) { Write-Log ("Camada '{0}' sem SRS EPSG:4326 identificado." -f $c.Layer) 'WARN' }
            $e = $info.Extent
            if ($e -and ($e.MinY -lt $BhBbox.MinLat -or $e.MaxY -gt $BhBbox.MaxLat -or $e.MinX -lt $BhBbox.MinLon -or $e.MaxX -gt $BhBbox.MaxLon)) {
                Write-Log ("Extensão de '{0}' ultrapassa a caixa esperada de BH: ({1},{2}) - ({3},{4})" -f $c.Layer, $e.MinX, $e.MinY, $e.MaxX, $e.MaxY) 'WARN'
            }
        }
        Write-Log ("Camada '{0}': {1} feições (confere com o GTFS)" -f $c.Layer, $info.Count) 'OK'
    }

    if ($stopsEnriched) {
        # Confere que as colunas novas sobreviveram à conversão: nº de paradas com n_routes > 0 deve bater com o calculado
        $q = Invoke-Gdal 'ogrinfo' @('-q', $gpkgBuild, '-sql', 'SELECT COUNT(*) AS c FROM stops WHERE n_routes > 0')
        $m = [regex]::Match($q.Output, '\bc \(Integer(?:64)?\) = (\d+)')
        if (-not $m.Success) { throw "Não foi possível conferir a coluna n_routes em 'stops':`n$($q.Output)" }
        if ([int]$m.Groups[1].Value -ne $servedStops) { throw ("stops: {0} paradas com n_routes > 0 no GeoPackage, esperado {1}." -f $m.Groups[1].Value, $servedStops) }
        Write-Log ("Camada 'stops': enriquecimento com rotas confere ({0} paradas atendidas)" -f $servedStops) 'OK'
    }

    # --- Etapa 10: publicar, salvar estado, limpar versões antigas ----------
    Write-Step 10 'Publicando e registrando a versão'
    Move-Item -LiteralPath $gpkgBuild -Destination $gpkgFinal -Force
    $gpkgLatest = Join-Path $Dirs.Output 'bhtrans_gtfs_latest.gpkg'   # nome estável para o projeto do QGIS
    $stateZip  = $zipPath
    $stateGpkg = $gpkgFinal

    if ($CloudMode) {
        $zipKey    = "downloads/GTFSBHTRANS_$stamp.zip"
        $gpkgKey   = "output/bhtrans_gtfs_$stamp.gpkg"
        $latestKey = 'output/bhtrans_gtfs_latest.gpkg'
        Write-Log 'Enviando arquivos para o bucket...'
        Copy-ToCloud $zipPath $zipKey
        Copy-ToCloud $gpkgFinal $gpkgKey
        Copy-WithinCloud $gpkgKey $latestKey      # "latest" é uma cópia dentro do bucket (não reenvia o arquivo)

        # Confere se cada objeto chegou inteiro (mesmo tamanho do arquivo local)
        $uploads = @(
            @{ Key = $zipKey;    Path = $zipPath },
            @{ Key = $gpkgKey;   Path = $gpkgFinal },
            @{ Key = $latestKey; Path = $gpkgFinal }
        )
        foreach ($u in $uploads) {
            $o = Get-CloudObject $u.Key
            if (-not $o) { throw ("{0} não encontrado no bucket depois do envio." -f (Get-CloudUri $u.Key)) }
            $localSize = (Get-Item -LiteralPath $u.Path).Length
            if ([int64]$o.ContentLength -ne $localSize) {
                throw ("{0}: {1} bytes no bucket, esperado {2}." -f (Get-CloudUri $u.Key), $o.ContentLength, $localSize)
            }
            Write-Log ("Enviado e conferido: {0} ({1:N0} bytes)" -f (Get-CloudUri $u.Key), $localSize) 'OK'
        }
        $stateZip  = Get-CloudUri $zipKey
        $stateGpkg = Get-CloudUri $gpkgKey
        $gpkgLatest = Get-CloudUri $latestKey
    }
    else {
        try { Copy-Item -LiteralPath $gpkgFinal -Destination $gpkgLatest -Force }
        catch { Write-Log ("Não foi possível atualizar bhtrans_gtfs_latest.gpkg (aberto no QGIS?): {0}" -f $_.Exception.Message) 'WARN' }
    }

    Save-State @{
        ETag          = $remote.ETag
        LastModified  = $remote.LastModified
        ContentLength = $remote.ContentLength
        Sha256        = $sha256
        VersionStamp  = $stamp
        FeedVersion   = $feedVersion
        FeedEndDate   = $feedEnd
        ZipPath       = $stateZip
        GeoPackage    = $stateGpkg
        ProcessedAt   = (Get-Date).ToString('o')
    }
    if ($CloudMode) {
        # O estado só vai para o bucket depois de tudo enviado e conferido: se algo falhar, a próxima execução tenta de novo
        Copy-ToCloud $StateFile 'state/last_version.json'
        if (-not (Get-CloudObject 'state/last_version.json')) { throw 'O estado não foi encontrado no bucket depois do envio.' }
        Write-Log 'Estado salvo no bucket (só é atualizado depois de tudo validado).' 'OK'
    }
    else { Write-Log 'Estado salvo (só é atualizado depois de tudo validado).' 'OK' }

    if ($CloudMode) {
        Write-Log 'Retenção no bucket: configure uma regra de ciclo de vida (ex.: apagar downloads/ e output/ datados após 30 dias).'
    }
    elseif ($KeepVersions -gt 0) {
        $specs = @(
            @{ Path = $Dirs.Downloads; Filter = 'GTFSBHTRANS_*.zip';     IsDir = $false },
            @{ Path = $Dirs.Raw;       Filter = 'gtfs_*';                IsDir = $true  },
            @{ Path = $Dirs.Output;    Filter = 'bhtrans_gtfs_2*.gpkg';  IsDir = $false }
        )
        foreach ($spec in $specs) {
            $items = @(Get-ChildItem -LiteralPath $spec.Path -Filter $spec.Filter |
                Where-Object { $_.PSIsContainer -eq $spec.IsDir } | Sort-Object LastWriteTime -Descending)
            if ($items.Count -gt $KeepVersions) {
                $items | Select-Object -Skip $KeepVersions | ForEach-Object {
                    Remove-Item -LiteralPath $_.FullName -Recurse -Force
                    Write-Log "Versão antiga removida: $($_.Name)"
                }
            }
        }
    }

    Write-Host ''
    Write-Log ("Concluído com {0} aviso(s)." -f $script:WarnCount) 'OK'
    Write-Log "GeoPackage: $stateGpkg"
    Write-Log "Último GeoPackage: $gpkgLatest"
    exit 0
}
catch {
    Write-Log $_.Exception.Message 'ERRO'
    if ($_.ScriptStackTrace) { Write-Log $_.ScriptStackTrace 'ERRO' }
    exit 1
}
finally {
    # Modo nuvem: apaga a área de trabalho temporária (roda também nos 'exit' antecipados e nos erros)
    if ($AutoWorkDir -and -not $KeepWorkDir -and (Test-Path -LiteralPath $DataDir)) {
        Remove-Item -LiteralPath $DataDir -Recurse -Force -ErrorAction SilentlyContinue
        Write-Host "Área de trabalho temporária removida."
    }
}
