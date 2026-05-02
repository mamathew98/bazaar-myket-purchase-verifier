# -------------------------------
# Myket Purchase Verifier (GUI)
# -------------------------------

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# -------- CONFIG --------
# ============================================================
#   AES‑256 Encryption/Decryption (same as Admin Builder)
# ============================================================
Add-Type -AssemblyName System.Security

function New-AesKey {
    param([string]$Password)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    return $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Password))
}

function Decrypt-Json {
    param(
        [Parameter(Mandatory=$true)][string]$EncryptedJson,
        [string]$Password = "@paeezan1405"
    )

    $obj = $EncryptedJson | ConvertFrom-Json
    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.Key = New-AesKey $Password
    $aes.Mode = "CBC"

    $aes.IV = [System.Convert]::FromBase64String($obj.iv)
    $cipher = [System.Convert]::FromBase64String($obj.payload)

    $decryptor = $aes.CreateDecryptor()
    $plain = $decryptor.TransformFinalBlock($cipher, 0, $cipher.Length)

    return [System.Text.Encoding]::UTF8.GetString($plain)
}
# ---------- Shared token file path helper ----------
function Get-TokenFilePath {
    # 1) PS2EXE compiled EXE
    if ($MyInvocation.MyCommand.Path -and (Test-Path $MyInvocation.MyCommand.Path)) {
        $dir = Split-Path -Parent $MyInvocation.MyCommand.Path
        return Join-Path $dir "tokens.json"
    }
    # 2) Running as .ps1 from a FILE
    if ($PSScriptRoot -and (Test-Path $PSScriptRoot)) {
        return Join-Path $PSScriptRoot "tokens.json"
    }
    # 3) Running via -Command / ISE / dragged into console
    try {
        $scriptPath = $MyInvocation.InvocationName
        if ($scriptPath -and (Test-Path $scriptPath)) {
            $dir = Split-Path -Parent (Resolve-Path $scriptPath)
            return Join-Path $dir "tokens.json"
        }
    } catch {}

    # 4) Fallback – current directory
    return Join-Path (Get-Location) "tokens.json"
}

# ---------- Myket token loader ----------
function Load-MyketTokens {
    $file = Get-TokenFilePath
    if (-not (Test-Path $file)) {
        throw "Token file not found at '$file'. Please run TokenManager-GUI.ps1 and configure Myket tokens."
    }

    $raw = Get-Content $file -Raw
    if ([string]::IsNullOrWhiteSpace($raw)) {
        throw "Token file '$file' is empty. Please configure tokens in Token Manager."
    }

    try {
    $raw = Get-Content $file -Raw
    $json = Decrypt-Json $raw
    $obj = $json | ConvertFrom-Json

    # Important: only return the Myket section.
    return $obj.myket_tokens
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Failed to load or decrypt Myket tokens.json","Error")
        return @{}
    }
}


# Load all Myket tokens once
$MYKET_TOKENS = Load-MyketTokens


# Safe path detection for EXE AND PS1
try {
    $ScriptDir = Split-Path -Parent ([Environment]::GetCommandLineArgs()[0])
} catch {
    $ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
}

$SKU_FOLDER = Join-Path $ScriptDir "sku"

# -------- FUNCTIONS --------

function Convert-Millis-ToDates($millis) {

    if (-not $millis -or $millis -eq 0) {
        return @{
            Jalali = "―"
            Gregorian = "―"
        }
    }

    $tehranTZ = [System.TimeZoneInfo]::CreateCustomTimeZone(
        "Iran Standard Time",
        [System.TimeSpan]::FromHours(3.5),
        "Iran Time",
        "Iran Time"
    )

    # Convert millis → datetime (UTC → Tehran)
    $dtUtc = [DateTimeOffset]::FromUnixTimeMilliseconds($millis)
    $dtLocal = [System.TimeZoneInfo]::ConvertTime($dtUtc, $tehranTZ).DateTime

    # Convert Gregorian → Jalali
    $pc = New-Object System.Globalization.PersianCalendar

    $jy = $pc.GetYear($dtLocal)
    $jm = $pc.GetMonth($dtLocal)
    $jd = $pc.GetDayOfMonth($dtLocal)
    $jh = $pc.GetHour($dtLocal)
    $jmin = $pc.GetMinute($dtLocal)
    $js = $pc.GetSecond($dtLocal)

    $jalali = "{0:D4}-{1:D2}-{2:D2} {3:D2}:{4:D2}:{5:D2}" -f $jy,$jm,$jd,$jh,$jmin,$js
    $greg  = $dtLocal.ToString("yyyy-MM-dd HH:mm:ss")

    return @{
        Jalali = $jalali
        Gregorian = $greg
    }
}

function Read-XLSX($path) {

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false

    $workbook = $excel.Workbooks.Open((Resolve-Path $path))
    $sheet = $workbook.Sheets.Item(1)

    $rows = @()
    $row = 2

    while ($sheet.Cells.Item($row,1).Value() -ne $null) {

        $rows += [PSCustomObject]@{
            ID    = $sheet.Cells.Item($row,1).Value()
            Title = $sheet.Cells.Item($row,2).Value()
            Price = $sheet.Cells.Item($row,3).Value()
        }

        $row++
    }

    $workbook.Close($false)
    $excel.Quit()

    return $rows
}

function Verify-Purchase($package, $sku, $token) {

    $url = "https://developer.myket.ir/api/partners/applications/$package/purchases/products/$sku/verify"

    $accessToken = $MYKET_TOKENS.$package
    if (-not $accessToken) {
        throw "Myket token for package '$package' not found in tokens.json. Please configure it in TokenManager-GUI."
    }

    $headers = @{
        "X-Access-Token" = $accessToken
        "Content-Type"   = "application/json"
    }

    $body = @{
        tokenId = $token
    } | ConvertTo-Json

    $result = Invoke-RestMethod -Method POST -Uri $url -Headers $headers -Body $body

    return $result
}

function Format-Result($data){

    if (-not $data){
        return "No response from server."
    }

    $dates = Convert-Millis-ToDates $data.purchaseTime

    $purchaseState =
        if ($data.purchaseState -eq 0) { "SUCCESSFUL" }
        else { "REFUND" }

    $consumptionState =
        if ($data.consumptionState -eq 1) { "SUCCESSFUL" }
        else { "UNSUCCESSFUL / AD" }

return @"
Purchase State         : $purchaseState
Consumption State      : $consumptionState

Gregorian Purchase Time: $($dates.Gregorian)
Jalali Purchase Time   : $($dates.Jalali)

Developer Payload      : $($data.developerPayload)
"@
}

# -------- UI --------

$form = New-Object System.Windows.Forms.Form
$form.Text = "Myket Purchase Verifier"
$form.Size = New-Object System.Drawing.Size(620,560)
$form.StartPosition = "CenterScreen"
$form.BackColor = "#1e1e1e"
$form.ForeColor = "White"

$lblGame = New-Object System.Windows.Forms.Label
$lblGame.Text = "Game"
$lblGame.Location = New-Object System.Drawing.Point(20,25)
$form.Controls.Add($lblGame)

$cmbGame = New-Object System.Windows.Forms.ComboBox
$cmbGame.Location = New-Object System.Drawing.Point(120,20)
$cmbGame.Width = 420
$form.Controls.Add($cmbGame)

$lblSku = New-Object System.Windows.Forms.Label
$lblSku.Text = "SKU"
$lblSku.Location = New-Object System.Drawing.Point(20,70)
$form.Controls.Add($lblSku)

$cmbSku = New-Object System.Windows.Forms.ComboBox
$cmbSku.Location = New-Object System.Drawing.Point(120,65)
$cmbSku.Width = 420
$form.Controls.Add($cmbSku)

$lblToken = New-Object System.Windows.Forms.Label
$lblToken.Text = "Purchase Token"
$lblToken.Location = New-Object System.Drawing.Point(20,115)
$form.Controls.Add($lblToken)

$txtToken = New-Object System.Windows.Forms.TextBox
$txtToken.Location = New-Object System.Drawing.Point(120,110)
$txtToken.Width = 420
$form.Controls.Add($txtToken)

$btnVerify = New-Object System.Windows.Forms.Button
$btnVerify.Text = "Verify Purchase"
$btnVerify.Location = New-Object System.Drawing.Point(120,150)
$btnVerify.Width = 180
$form.Controls.Add($btnVerify)

$txtResult = New-Object System.Windows.Forms.TextBox
$txtResult.Location = New-Object System.Drawing.Point(20,200)
$txtResult.Size = New-Object System.Drawing.Size(560,160)
$txtResult.Multiline = $true
$txtResult.ScrollBars = "Vertical"
$txtResult.BackColor = "#252526"
$txtResult.ForeColor = "White"
$form.Controls.Add($txtResult)

# Raw response label
$lblRaw = New-Object System.Windows.Forms.Label
$lblRaw.Text = "Raw API Response"
$lblRaw.Location = New-Object System.Drawing.Point(20,365)
$lblRaw.ForeColor = "White"
$form.Controls.Add($lblRaw)

# Raw response textbox
$txtRaw = New-Object System.Windows.Forms.TextBox
$txtRaw.Location = New-Object System.Drawing.Point(20,390)
$txtRaw.Size = New-Object System.Drawing.Size(560,120)
$txtRaw.Multiline = $true
$txtRaw.ScrollBars = "Vertical"
$txtRaw.BackColor = "#002b36"   # different color
$txtRaw.ForeColor = "White"
$txtRaw.ReadOnly = $true
$txtRaw.Font = New-Object System.Drawing.Font("Tahoma", 10)
$form.Controls.Add($txtRaw)

# -------- LOAD GAMES --------

$files = Get-ChildItem $SKU_FOLDER -Filter *.xlsx -ErrorAction SilentlyContinue

if (-not $files) {
    [System.Windows.Forms.MessageBox]::Show("No .xlsx files found inside folder `sku`. Put your game XLSX files there.")
}

$gameSkus = @{}

foreach ($f in $files){
    [void]$cmbGame.Items.Add($f.BaseName)
}

$cmbGame.Add_SelectedIndexChanged({

    $cmbSku.Items.Clear()

    $index = $cmbGame.SelectedIndex
    if ($index -lt 0){ return }

    $file = $files[$index]

    $skus = Read-XLSX $file.FullName
    $gameSkus[$file.BaseName] = $skus

    foreach ($s in $skus){
        [void]$cmbSku.Items.Add("$($s.ID) | $($s.Title) | $($s.Price)")
    }

})

$btnVerify.Add_Click({

    $gameIndex = $cmbGame.SelectedIndex
    $skuIndex  = $cmbSku.SelectedIndex
    $token     = $txtToken.Text.Trim()

    if ($gameIndex -lt 0){
        [System.Windows.Forms.MessageBox]::Show("Select a game.")
        return
    }

    if ($skuIndex -lt 0){
        [System.Windows.Forms.MessageBox]::Show("Select a SKU.")
        return
    }

    if ([string]::IsNullOrWhiteSpace($token)){
        [System.Windows.Forms.MessageBox]::Show("Enter purchase token.")
        return
    }

    $file = $files[$gameIndex]
    $skus = $gameSkus[$file.BaseName]
    $sku  = $skus[$skuIndex]

    $txtResult.Text = "Verifying..."

    try{
        $result = Verify-Purchase $file.BaseName $sku.ID $token

        $txtResult.Text = Format-Result $result

        # show raw json response
        $txtRaw.Text = ($result | ConvertTo-Json -Depth 10)
    }
    catch{
        $txtResult.Text = "Error:`n$($_.Exception.Message)"
        $txtRaw.Text = ""
    }

})

[void]$form.ShowDialog()
