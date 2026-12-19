param(
    [string]$JsonPath = (Join-Path $PSScriptRoot "repo595.json"),
    [string]$OutputCsv = (Join-Path $PSScriptRoot "reporte_enlaces_r2.csv"),
    [int]$TimeoutSeconds = 25
)

# Compatible con Windows PowerShell 5.1 y PowerShell 7.
$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

if (-not (Test-Path -LiteralPath $JsonPath -PathType Leaf)) {
    Write-Host "No encuentro el archivo JSON: $JsonPath" -ForegroundColor Red
    Write-Host "Coloca repo595.json en la misma carpeta que este script o indica su ruta."
    exit 1
}

try {
    $jsonText = Get-Content -LiteralPath $JsonPath -Raw -Encoding UTF8
    $data = ConvertFrom-Json -InputObject $jsonText
}
catch {
    Write-Host "No se pudo leer el JSON: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

# Recorre objetos y arreglos, localizando cualquier valor que apunte al dominio indicado.
$found = New-Object System.Collections.Generic.List[object]

function Find-R2Links {
    param(
        [object]$Node,
        [string]$Path = '$',
        [string]$Package = ''
    )

    if ($null -eq $Node) { return }

    if ($Node -is [string]) {
        if ($Node -match '^https?://pub-b56ab034fab943febb4e39eb1d5d4ca0\.r2\.dev(?:/|$)') {
            $found.Add([pscustomobject]@{
                Url     = $Node.Trim()
                Package = $Package
                Field   = $Path
            })
        }
        return
    }

    if ($Node -is [System.Collections.IDictionary]) {
        $currentPackage = $Package
        if ($Node.Contains('name') -and $Node['name']) {
            $currentPackage = [string]$Node['name']
        }
        foreach ($key in $Node.Keys) {
            Find-R2Links -Node $Node[$key] -Path "$Path.$key" -Package $currentPackage
        }
        return
    }

    if ($Node -is [System.Collections.IEnumerable] -and $Node -isnot [string]) {
        $i = 0
        foreach ($item in $Node) {
            Find-R2Links -Node $item -Path "$Path[$i]" -Package $Package
            $i++
        }
        return
    }

    if ($Node -is [pscustomobject] -or $Node -is [System.Management.Automation.PSCustomObject]) {
        $currentPackage = $Package
        $nameProperty = $Node.PSObject.Properties['name']
        if ($nameProperty -and $nameProperty.Value) {
            $currentPackage = [string]$nameProperty.Value
        }
        foreach ($property in $Node.PSObject.Properties) {
            Find-R2Links -Node $property.Value -Path "$Path.$($property.Name)" -Package $currentPackage
        }
    }
}

Find-R2Links -Node $data

if ($found.Count -eq 0) {
    Write-Host "No encontré enlaces de ese dominio en el JSON." -ForegroundColor Yellow
    exit 0
}

# Agrupa URLs repetidas para no comprobar el mismo archivo varias veces.
$uniqueLinks = $found | Group-Object -Property Url
$results = New-Object System.Collections.Generic.List[object]

function Get-HttpStatus {
    param([System.Net.HttpWebResponse]$Response)
    if ($null -eq $Response) { return $null }
    return [int]$Response.StatusCode
}

function Test-DownloadUrl {
    param([string]$Url, [int]$Timeout)

    $headStatus = $null
    $getStatus = $null
    $finalUrl = $Url
    $detail = ''
    $methodUsed = 'HEAD'
    $response = $null

    try {
        $request = [System.Net.HttpWebRequest]::Create($Url)
        $request.Method = 'HEAD'
        $request.AllowAutoRedirect = $true
        $request.MaximumAutomaticRedirections = 10
        $request.Timeout = $Timeout * 1000
        $request.ReadWriteTimeout = $Timeout * 1000
        $request.UserAgent = 'R2-Link-Checker/1.0'
        try {
            $response = [System.Net.HttpWebResponse]$request.GetResponse()
        }
        catch [System.Net.WebException] {
            if ($_.Exception.Response) {
                $response = [System.Net.HttpWebResponse]$_.Exception.Response
            } else {
                throw
            }
        }

        $headStatus = Get-HttpStatus -Response $response
        if ($response.ResponseUri) { $finalUrl = $response.ResponseUri.AbsoluteUri }
        $response.Close()
        $response = $null

        # Algunos servidores no admiten HEAD. En ese caso se prueba GET con rango 0-0.
        if ($headStatus -in @(200, 201, 202, 204)) {
            return [pscustomobject]@{
                Estado = 'ACTIVO'
                Http = $headStatus
                Metodo = 'HEAD'
                UrlFinal = $finalUrl
                Detalle = 'El servidor respondió correctamente a HEAD.'
            }
        }

        $methodUsed = 'GET (rango 0-0)'
        $request = [System.Net.HttpWebRequest]::Create($Url)
        $request.Method = 'GET'
        $request.AddRange(0, 0)
        $request.AllowAutoRedirect = $true
        $request.MaximumAutomaticRedirections = 10
        $request.Timeout = $Timeout * 1000
        $request.ReadWriteTimeout = $Timeout * 1000
        $request.UserAgent = 'R2-Link-Checker/1.0'

        try {
            $response = [System.Net.HttpWebResponse]$request.GetResponse()
        }
        catch [System.Net.WebException] {
            if ($_.Exception.Response) {
                $response = [System.Net.HttpWebResponse]$_.Exception.Response
            } else {
                throw
            }
        }

        $getStatus = Get-HttpStatus -Response $response
        if ($response.ResponseUri) { $finalUrl = $response.ResponseUri.AbsoluteUri }

        if ($getStatus -in @(200, 206)) {
            $state = 'ACTIVO'
            $detail = if ($getStatus -eq 206) {
                'El servidor entregó el primer byte del archivo.'
            } else {
                'El servidor respondió a GET; ignoró o no aplicó el rango solicitado.'
            }
        } elseif ($getStatus -eq 403) {
            $state = 'BLOQUEADO (403)'
            $detail = 'El servidor rechazó la solicitud. No confirma que el archivo no exista.'
        } elseif ($getStatus -eq 404 -or $getStatus -eq 410) {
            $state = 'NO DISPONIBLE'
            $detail = 'El servidor indica que el archivo no existe o fue retirado.'
        } else {
            $state = 'ERROR HTTP'
            $detail = "Respuesta HTTP $getStatus."
        }

        $response.Close()
        $response = $null

        return [pscustomobject]@{
            Estado = $state
            Http = $getStatus
            Metodo = $methodUsed
            UrlFinal = $finalUrl
            Detalle = $detail
        }
    }
    catch {
        if ($response) { $response.Close() }
        $message = $_.Exception.Message
        return [pscustomobject]@{
            Estado = 'ERROR DE CONEXIÓN'
            Http = $getStatus
            Metodo = $methodUsed
            UrlFinal = $finalUrl
            Detalle = $message
        }
    }
}

Write-Host ""
Write-Host "Enlaces encontrados: $($found.Count)" -ForegroundColor Cyan
Write-Host "Enlaces únicos a comprobar: $($uniqueLinks.Count)" -ForegroundColor Cyan
Write-Host "Iniciando comprobación...`n"

$counter = 0
foreach ($group in $uniqueLinks) {
    $counter++
    $url = [string]$group.Name
    Write-Progress -Activity "Comprobando enlaces R2" `
        -Status "$counter de $($uniqueLinks.Count)" `
        -PercentComplete (($counter / $uniqueLinks.Count) * 100)

    $check = Test-DownloadUrl -Url $url -Timeout $TimeoutSeconds
    $packages = @($group.Group | ForEach-Object { $_.Package } | Where-Object { $_ } | Select-Object -Unique)
    $fields = @($group.Group | ForEach-Object { $_.Field })

    $results.Add([pscustomobject]@{
        Estado = $check.Estado
        HTTP = $check.Http
        Metodo = $check.Metodo
        Paquetes = ($packages -join '; ')
        Apariciones = $group.Count
        Campos = ($fields -join '; ')
        URL = $url
        URL_Final = $check.UrlFinal
        Detalle = $check.Detalle
    })

    $color = if ($check.Estado -eq 'ACTIVO') { 'Green' } else { 'Yellow' }
    Write-Host "[$counter/$($uniqueLinks.Count)] $($check.Estado) | HTTP $($check.Http) | $url" -ForegroundColor $color

    # Pausa breve para no enviar demasiadas solicitudes seguidas.
    Start-Sleep -Milliseconds 150
}
Write-Progress -Activity "Comprobando enlaces R2" -Completed

try {
    $results | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding UTF8
    Write-Host "`nReporte guardado en: $OutputCsv" -ForegroundColor Green
}
catch {
    Write-Host "No se pudo guardar el CSV: $($_.Exception.Message)" -ForegroundColor Red
}

$active = @($results | Where-Object { $_.Estado -eq 'ACTIVO' }).Count
$unavailable = @($results | Where-Object { $_.Estado -eq 'NO DISPONIBLE' }).Count
$blocked = @($results | Where-Object { $_.Estado -like 'BLOQUEADO*' }).Count
$errors = $results.Count - $active - $unavailable - $blocked

Write-Host "`n========== RESUMEN ==========" -ForegroundColor Cyan
Write-Host "Activos:          $active" -ForegroundColor Green
Write-Host "No disponibles:   $unavailable" -ForegroundColor Red
Write-Host "Bloqueados:       $blocked" -ForegroundColor Yellow
Write-Host "Otros errores:    $errors" -ForegroundColor Yellow
Write-Host "Total revisados:  $($results.Count)"
Write-Host "`nNota: ACTIVO significa que el servidor aceptó HEAD o GET. No verifica la integridad interna del ZIP."
