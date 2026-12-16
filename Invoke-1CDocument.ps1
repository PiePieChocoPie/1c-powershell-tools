[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateSet('List', 'Get', 'CopyDraft', 'Post', 'Unpost', 'TestCopyAndPost')]
    [string]$Action,

    [ValidatePattern('^[\p{L}_][\p{L}\p{Nd}_]*$')]
    [string]$DocumentType = 'ВозвратТоваровОтКлиента',

    [string]$Number,
    [datetime]$DocumentDate,
    [ValidateRange(1, 1000)]
    [int]$Limit = 20,
    [PSCredential]$Credential
)

$ErrorActionPreference = 'Stop'
if (!$env:ONEC_BASE_PATH -or !(Test-Path -LiteralPath $env:ONEC_BASE_PATH -PathType Container)) { throw 'Укажите каталог файловой базы в ONEC_BASE_PATH' }
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$basePath = $env:ONEC_BASE_PATH
$credentialPath = Join-Path $env:LOCALAPPDATA 'Codex1C\1C.credential.xml'

if ($Action -notin @('List', 'TestCopyAndPost') -and [string]::IsNullOrWhiteSpace($Number)) {
    throw 'Укажите точный номер документа через -Number. При совпадении номеров укажите дату через -DocumentDate.'
}

if (!$Credential -and (Test-Path -LiteralPath $credentialPath)) {
    $Credential = Import-Clixml -LiteralPath $credentialPath
}
if (!$Credential) {
    throw 'Нет сохранённых учётных данных «1С». Передайте PSCredential или выполните Get-1CStock.ps1 -SaveCredential в текущем профиле Windows.'
}

function Get-ComProperty {
    param($InputObject, [string]$Name)
    return ,($InputObject.GetType().InvokeMember(
        $Name, [Reflection.BindingFlags]::GetProperty, $null, $InputObject, $null
    ))
}

function Convert-DocumentRow {
    param($Selection)
    [pscustomobject]@{
        DocumentType = $DocumentType
        Number = [string]$Selection.Get(1)
        Date = ([datetime]$Selection.Get(2)).ToString('s')
        Posted = [bool]$Selection.Get(3)
    }
}

function Find-Documents {
    param([int]$MaxRows, [ref]$OutputSelection, [switch]$PostedOnly)

    $query = $session.NewObject('Query')
    $query.Text = @"
ВЫБРАТЬ ПЕРВЫЕ $MaxRows
    Док.Ссылка, Док.Номер, Док.Дата, Док.Проведен
ИЗ Документ.$DocumentType КАК Док
ГДЕ
    (&ЛюбойНомер ИЛИ Док.Номер = &Номер)
    И (&ЛюбаяДата ИЛИ (Док.Дата >= &НачалоДня И Док.Дата < &СледующийДень))
    И (&ЛюбоеПроведение ИЛИ Док.Проведен)
УПОРЯДОЧИТЬ ПО Док.Дата УБЫВ, Док.Номер УБЫВ
"@
    [void]$query.SetParameter('ЛюбойНомер', [string]::IsNullOrWhiteSpace($Number))
    [void]$query.SetParameter('Номер', [string]$Number)
    [void]$query.SetParameter('ЛюбаяДата', !$DocumentDate)
    $dateStart = if ($DocumentDate) { $DocumentDate.Date } else { [datetime]'2000-01-01' }
    [void]$query.SetParameter('НачалоДня', $dateStart)
    [void]$query.SetParameter('СледующийДень', $dateStart.AddDays(1))
    [void]$query.SetParameter('ЛюбоеПроведение', !$PostedOnly.IsPresent)
    $OutputSelection.Value = $query.Execute().Select()
}

function Find-DocumentByReference {
    param($Reference)

    $query = $session.NewObject('Query')
    $query.Text = "ВЫБРАТЬ Док.Ссылка, Док.Номер, Док.Дата, Док.Проведен ИЗ Документ.$DocumentType КАК Док ГДЕ Док.Ссылка = &Ссылка"
    [void]$query.SetParameter('Ссылка', $Reference)
    $selection = $query.Execute().Select()
    if ($selection.Next()) { Convert-DocumentRow $selection }
}

$password = $Credential.GetNetworkCredential().Password
$escapedPassword = $password.Replace('"', '""')
try {
    $connector = New-Object -ComObject 'V83.COMConnector'
    $username = $Credential.UserName.Replace('"', '""')
    $connectionString = 'File="{0}";Usr="{1}";Pwd="{2}";' -f $basePath, $username, $escapedPassword
    $session = $connector.Connect($connectionString)
} catch {
    $failure = $_.Exception.GetBaseException()
    $cleanMessage = $failure.Message
    if ($password.Length) {
        $cleanMessage = $cleanMessage.Replace($escapedPassword, '[скрыто]').Replace($password, '[скрыто]')
    }
    throw ('Ошибка входа 0x{0:X8}. {1}' -f $failure.HResult, $cleanMessage)
} finally {
    $connectionString = $null
    $escapedPassword = $null
    $password = $null
}

try {
    if ($Action -eq 'List') {
        $selection = $null
        Find-Documents -MaxRows $Limit -OutputSelection ([ref]$selection)
        $rows = @(while ($selection.Next()) { Convert-DocumentRow $selection })
        ConvertTo-Json -InputObject $rows -Depth 3
        return
    }

    $findLatestPosted = $Action -eq 'TestCopyAndPost' -and [string]::IsNullOrWhiteSpace($Number)
    $maxRows = if ($findLatestPosted) { 1 } else { 2 }
    $selection = $null
    Find-Documents -MaxRows $maxRows -OutputSelection ([ref]$selection) -PostedOnly:$findLatestPosted
    if (!$selection.Next()) { throw 'Документ с указанными параметрами не найден.' }
    $reference = $selection.Get(0)
    $source = Convert-DocumentRow $selection
    if ($selection.Next()) { throw 'Найдено несколько документов. Уточните -DocumentDate.' }
    if ($Action -eq 'Get') {
        $source | ConvertTo-Json
        return
    }

    $target = $reference.GetObject()
    $test = $Action -eq 'TestCopyAndPost'
    if ($test) { [void]$session.BeginTransaction() }
    try {
        if ($Action -in @('CopyDraft', 'TestCopyAndPost')) {
            $target = $reference.Copy()
            $target.Date = if ($test) { [datetime]$source.Date } else { Get-Date }
            [void]$target.Write()
            $reference = Get-ComProperty $target 'Ref'
            $draft = Find-DocumentByReference $reference
            if (!$draft -or $draft.Posted) { throw 'Не удалось подтвердить создание непроведённой копии.' }
        }

        if ($Action -in @('Post', 'Unpost', 'TestCopyAndPost')) {
            $mode = Get-ComProperty $session 'DocumentWriteMode'
            switch ($Action) {
                'Unpost' {
                    if ($source.Posted) { [void]$target.Write((Get-ComProperty $mode 'UndoPosting')) }
                }
                default {
                    if ($test -or !$source.Posted) {
                        $postingMode = Get-ComProperty $session 'DocumentPostingMode'
                        [void]$target.Write((Get-ComProperty $mode 'Posting'), (Get-ComProperty $postingMode 'Regular'))
                    }
                }
            }
        }

        $result = Find-DocumentByReference $reference
        $expectedPosted = $Action -in @('Post', 'TestCopyAndPost')
        if (!$result -or $result.Posted -ne $expectedPosted) { throw 'Статус документа после записи не подтвердился.' }
        if ($test) {
            [void]$target.Write((Get-ComProperty $mode 'UndoPosting'))
            $unposted = Find-DocumentByReference $reference
            if (!$unposted -or $unposted.Posted) { throw 'Отмена проведения тестовой копии не подтвердилась.' }
        }
    } finally {
        if ($test -and $session.TransactionActive()) { [void]$session.RollbackTransaction() }
    }

    if ($test) {
        if (Find-DocumentByReference $reference) { throw 'После отката тестовый документ всё ещё существует.' }
        [pscustomobject]@{ Source = $source; TestDocument = $result; Unposted = $true; RolledBack = $true } |
            ConvertTo-Json -Depth 4
    } else {
        $result | ConvertTo-Json
    }
} finally {
    if ([Runtime.InteropServices.Marshal]::IsComObject($session)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($session)
    }
    if ([Runtime.InteropServices.Marshal]::IsComObject($connector)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($connector)
    }
}





