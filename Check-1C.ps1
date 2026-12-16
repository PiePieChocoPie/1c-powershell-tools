$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Connection-1C.ps1')
$baseConnection = Get-OneCConnectionPrefix
Add-Type -AssemblyName System.Windows.Forms

$form = New-Object Windows.Forms.Form
$form.Text = '1С — проверка подключения'
$form.ClientSize = New-Object Drawing.Size(510,230)
$form.StartPosition = 'CenterScreen'
$form.TopMost = $true

$login = New-Object Windows.Forms.TextBox
$secret = New-Object Windows.Forms.TextBox
$secret.UseSystemPasswordChar = $true
$y = 20
foreach ($field in @($login, $secret)) {
    $label = New-Object Windows.Forms.Label
    $label.Text = if ($y -eq 20) { 'Логин 1С' } else { 'Пароль' }
    $label.SetBounds(14, $y, 100, 25)
    $field.SetBounds(116, $y, 378, 25)
    $form.Controls.AddRange(@($label, $field))
    $y += 40
}

$button = New-Object Windows.Forms.Button
$button.Text = 'Проверить вход'
$button.SetBounds(304, 102, 190, 33)
$form.Controls.Add($button)
$form.AcceptButton = $button

$status = New-Object Windows.Forms.Label
$status.SetBounds(14, 146, 480, 73)
$form.Controls.Add($status)

$button.Add_Click({
    if ([string]::IsNullOrWhiteSpace($login.Text) -or $secret.Text.Length -eq 0) {
        $status.Text = 'Введите логин и пароль от базы «1С».'
        return
    }

    $status.Text = 'Подключаюсь к базе…'
    $status.Refresh()
    $button.Enabled = $false
    $form.UseWaitCursor = $true
    $password = $secret.Text
    $secret.Clear()
    $escapedPassword = $password.Replace('"', '""')

    try {
        $connector = Open-OneCConnector
        $username = $login.Text.Replace('"', '""')
        $connectionString = $baseConnection + ('Usr="{0}";Pwd="{1}";' -f $username, $escapedPassword)
        $session = $connector.Connect($connectionString)
        $metadata = Get-OneCProperty $session 'Metadata'
        $status.Text = 'Вход выполнен. Конфигурация: {0} {1}' -f (Get-OneCProperty $metadata 'Name'), (Get-OneCProperty $metadata 'Version')
    } catch {
        $errorDetails = $_.Exception.GetBaseException()
        $message = $errorDetails.Message.Replace($escapedPassword, '[скрыто]').Replace($password, '[скрыто]')
        $status.Text = 'Ошибка 0x{0:X8}. {1}' -f $errorDetails.HResult, $message
    } finally {
        foreach ($object in @($metadata, $session)) {
            if ($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)) {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object)
            }
        }
        Close-OneCConnector $connector
        $connectionString = $null
        $escapedPassword = $null
        $password = $null
        $form.UseWaitCursor = $false
        $button.Enabled = $true
    }
})

try {
    [void]$form.ShowDialog()
} finally {
    $form.Dispose()
}
