[CmdletBinding()]
param(
    [string]$Warehouse,
    [string]$Product,
    [ValidateRange(1, 1000)]
    [int]$Limit = 20,
    [switch]$SaveCredential,
    [PSCredential]$Credential
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Connection-1C.ps1')
$baseConnection = Get-OneCConnectionPrefix
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$credentialDirectory = Join-Path $env:LOCALAPPDATA 'Codex1C'
$credentialPath = Join-Path $credentialDirectory '1C.credential.xml'

if (!$Credential -and ($SaveCredential -or !(Test-Path -LiteralPath $credentialPath))) {
    $username = Read-Host 'Логин 1С 1С'
    $securePassword = Read-Host 'Пароль 1С 1С' -AsSecureString
    if ([string]::IsNullOrWhiteSpace($username) -or $securePassword.Length -eq 0) {
        throw 'Для входа укажите логин и пароль 1С.'
    }
    $Credential = [PSCredential]::new($username, $securePassword)
} elseif (!$Credential) {
    $Credential = Import-Clixml -LiteralPath $credentialPath
}
if (!$Credential.GetNetworkCredential().Password.Length) {
    throw 'Для входа укажите пароль 1С.'
}

$password = $Credential.GetNetworkCredential().Password
$escapedPassword = $password.Replace('"', '""')
try {
    $connector = Open-OneCConnector
    $username = $credential.UserName.Replace('"', '""')
    $connectionString = $baseConnection + ('Usr="{0}";Pwd="{1}";' -f $username, $escapedPassword)
    $session = $connector.Connect($connectionString)
} catch {
    Close-OneCConnector $connector
    $failure = $_.Exception.GetBaseException()
    $cleanMessage = $failure.Message.Replace($escapedPassword, '[скрыто]').Replace($password, '[скрыто]')
    throw ('Ошибка входа 0x{0:X8}. {1}' -f $failure.HResult, $cleanMessage)
} finally {
    $connectionString = $null
    $escapedPassword = $null
    $password = $null
}

try {
    $query = $session.NewObject('Query')
    $query.Text = @"
ВЫБРАТЬ ПЕРВЫЕ $Limit
    Остатки.Склад.Наименование КАК Склад,
    Остатки.Номенклатура.Код КАК КодНоменклатуры,
    Остатки.Номенклатура.Наименование КАК Номенклатура,
    СУММА(Остатки.ВНаличииОстаток) КАК ВНаличии
ИЗ
    РегистрНакопления.ТоварыНаСкладах.Остатки КАК Остатки
ГДЕ
    (&ВсеСклады ИЛИ Остатки.Склад.Наименование = &Склад)
    И (&ВсяНоменклатура ИЛИ Остатки.Номенклатура.Наименование = &Номенклатура)
СГРУППИРОВАТЬ ПО
    Остатки.Склад.Наименование,
    Остатки.Номенклатура.Код,
    Остатки.Номенклатура.Наименование
ИМЕЮЩИЕ
    СУММА(Остатки.ВНаличииОстаток) <> 0
УПОРЯДОЧИТЬ ПО
    Склад, Номенклатура, КодНоменклатуры
"@
    $query.SetParameter('ВсеСклады', [string]::IsNullOrWhiteSpace($Warehouse))
    $query.SetParameter('Склад', $Warehouse)
    $query.SetParameter('ВсяНоменклатура', [string]::IsNullOrWhiteSpace($Product))
    $query.SetParameter('Номенклатура', $Product)

    $selection = $query.Execute().Select()
    $rows = [System.Collections.Generic.List[object]]::new()
    while ($selection.Next()) {
        # COM exposes the selection's Get method for positional column access.
        $warehouseName = $selection.Get(0)
        $productCode = $selection.Get(1)
        $productName = $selection.Get(2)
        $quantity = $selection.Get(3)

        if ($null -eq $quantity -or $quantity -eq [DBNull]::Value -or [decimal]$quantity -eq 0) {
            throw 'Не удалось прочитать ненулевой остаток из результата запроса 1С.'
        }

        $rows.Add([pscustomobject]@{
            Warehouse = [string]$warehouseName
            ProductCode = [string]$productCode
            Product = [string]$productName
            OnHand = [decimal]$quantity
        })
    }

    if ($SaveCredential) {
        New-Item -ItemType Directory -Force -Path $credentialDirectory | Out-Null
        $credential | Export-Clixml -LiteralPath $credentialPath
    }

    ConvertTo-Json -InputObject ($rows.ToArray()) -Depth 3
} finally {
    foreach ($object in @($selection, $query, $session)) {
        if ($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object)
        }
    }
    Close-OneCConnector $connector
}
