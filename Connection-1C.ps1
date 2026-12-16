function Get-OneCConnectionPrefix {
    $server = $env:ONEC_SERVER
    $database = $env:ONEC_DATABASE
    $path = $env:ONEC_BASE_PATH
    if ($server -or $database) {
        if (!$server -or !$database -or $path) {
            throw 'Укажите ONEC_SERVER и ONEC_DATABASE вместе. Для файловой базы используйте только ONEC_BASE_PATH.'
        }
        return 'Srvr="{0}";Ref="{1}";' -f $server.Replace('"', '""'), $database.Replace('"', '""')
    }
    if (!$path -or !(Test-Path -LiteralPath (Join-Path $path '1Cv8.1CD') -PathType Leaf)) {
        throw 'Укажите каталог файла 1Cv8.1CD в ONEC_BASE_PATH или настройте ONEC_SERVER и ONEC_DATABASE.'
    }
    return 'File="{0}";' -f $path.Replace('"', '""')
}

function Get-OneCProperty {
    param($Object, [string]$Name)
    return ,($Object.GetType().InvokeMember(
        $Name, [Reflection.BindingFlags]::GetProperty, $null, $Object, $null
    ))
}

function Open-OneCConnector {
    if (!$env:ONEC_PLATFORM_BIN) {
        return ,(New-Object -ComObject 'V83.COMConnector' -ErrorAction Stop)
    }
    if (![Environment]::Is64BitProcess) {
        throw 'Локальная загрузка COM требует 64-разрядного Windows PowerShell.'
    }
    $platformBin = (Resolve-Path -LiteralPath $env:ONEC_PLATFORM_BIN -ErrorAction Stop).Path
    $platformDll = Join-Path $platformBin 'comcntr.dll'
    $localDll = Join-Path $PSScriptRoot 'comcntr.dll'
    if (!(Test-Path -LiteralPath $platformDll -PathType Leaf) -or
        !(Test-Path -LiteralPath $localDll -PathType Leaf)) {
        throw 'Скопируйте comcntr.dll из ONEC_PLATFORM_BIN в каталог скриптов.'
    }
    if ((Get-FileHash -LiteralPath $platformDll).Hash -ne (Get-FileHash -LiteralPath $localDll).Hash) {
        throw 'Локальная копия comcntr.dll отличается от библиотеки установленной платформы.'
    }
    . (Join-Path $PSScriptRoot 'LocalCOM-1C.ps1')
    $script:oneCPreviousPath = $env:PATH
    $env:PATH = "$platformBin;$env:PATH"
    try {
        return ,([OneCComActivation]::Create((Join-Path $PSScriptRoot '1C.COM.manifest'), $PSScriptRoot))
    } catch {
        Close-OneCConnector $null
        throw
    }
}

function Close-OneCConnector {
    param($Connector)
    try {
        if ($null -ne $Connector -and [Runtime.InteropServices.Marshal]::IsComObject($Connector)) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Connector)
        }
    } finally {
        if (Test-Path -LiteralPath 'variable:script:oneCPreviousPath') {
            [OneCComActivation]::Close()
            $env:PATH = $script:oneCPreviousPath
            Remove-Variable -Name oneCPreviousPath -Scope Script
        }
    }
}
