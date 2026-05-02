# ===================================
# Bazaar Purchase Verifier (GUI)
# ===================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ---------- Password for encrypted tokens ----------
$PASSWORD = '@paeezan1405'

# ---------- Shared token file path helper ----------
function Get-TokenFilePath {
    if ($MyInvocation.MyCommand.Path -and (Test-Path $MyInvocation.MyCommand.Path)) {
        $dir = Split-Path -Parent $MyInvocation.MyCommand.Path
        return Join-Path $dir "tokens.json"
    }
    if ($PSScriptRoot -and (Test-Path $PSScriptRoot)) {
        return Join-Path $PSScriptRoot "tokens.json"
    }
    try {
        $scriptPath = $MyInvocation.InvocationName
        if ($scriptPath -and (Test-Path $scriptPath)) {
            $dir = Split-Path -Parent (Resolve-Path $scriptPath)
            return Join-Path $dir "tokens.json"
        }
    } catch {}
    return Join-Path (Get-Location) "tokens.json"
}

# ---------- Crypto Helpers ----------
function Unprotect-JsonIfNeeded([string]$raw,[string]$password){
    $trim = $raw.Trim()
    if (-not $trim) { return $raw }
    $obj = $null
    try { $obj = $trim | ConvertFrom-Json } catch { return $raw }
    if (-not $obj.enc) { return $raw }

    $salt = [Convert]::FromBase64String($obj.salt)
    $iv   = [Convert]::FromBase64String($obj.iv)
    $data = [Convert]::FromBase64String($obj.data)

    $kdf  = New-Object Security.Cryptography.Rfc2898DeriveBytes($password,$salt,100000,[Security.Cryptography.HashAlgorithmName]::SHA256)
    $key  = $kdf.GetBytes(32)

    $aes = [Security.Cryptography.Aes]::Create()
    $aes.Mode = [Security.Cryptography.CipherMode]::CBC
    $aes.Padding = [Security.Cryptography.PaddingMode]::PKCS7
    $aes.Key = $key
    $aes.IV  = $iv

    $plainBytes = $aes.CreateDecryptor().TransformFinalBlock($data,0,$data.Length)
    return [Text.Encoding]::UTF8.GetString($plainBytes)
}

# ===================================
#   AES-256 (Same as StoreAdmin & Myket)
# ===================================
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
    if (-not $obj.iv -or -not $obj.payload) {
        throw "Invalid encrypted JSON: missing iv/payload"
    }

    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.Key = New-AesKey $Password
    $aes.Mode = "CBC"

    $aes.IV = [System.Convert]::FromBase64String($obj.iv)
    $cipher = [System.Convert]::FromBase64String($obj.payload)

    $decryptor = $aes.CreateDecryptor()
    $plain = $decryptor.TransformFinalBlock($cipher, 0, $cipher.Length)

    return [System.Text.Encoding]::UTF8.GetString($plain)
}

# ===================================
#   Load Bazaar Tokens (Encrypted)
# ===================================
function Load-BazaarTokens {

    $file = Get-TokenFilePath
    if (-not (Test-Path $file)) {
        throw "tokens.json not found at: $file"
    }

    $raw = Get-Content $file -Raw
    if ([string]::IsNullOrWhiteSpace($raw)) {
        throw "tokens.json is empty."
    }

    try {
        $json = Decrypt-Json $raw "@paeezan1405"
    }
    catch {
        throw "Failed to decrypt tokens.json. Error: $($_.Exception.Message)"
    }

    try {
        $obj = $json | ConvertFrom-Json
    }
    catch {
        throw "tokens.json is not valid JSON after decryption."
    }

    if (-not $obj.bazaar_tokens) {
        throw "No 'bazaar_tokens' section found in decrypted tokens.json"
    }

    # Convert bazaar_tokens to hashtable
    $tokens = @{}
    foreach ($p in $obj.bazaar_tokens.PSObject.Properties) {
        $tokens[$p.Name] = $p.Value
    }

    return $tokens
}

$BAZAAR_API_TOKENS = Load-BazaarTokens

try {
    $ScriptDir = Split-Path -Parent ([Environment]::GetCommandLineArgs()[0])
} catch {
    $ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
}

$SKU_FOLDER = Join-Path $ScriptDir "sku"

# ===================================
# Functions
# ===================================

function Convert-Millis-ToDates($millis) {
    if (-not $millis -or $millis -eq 0) {
        return @{
            Jalali    = "―"
            Gregorian = "―"
        }
    }

    $tehranTZ = [System.TimeZoneInfo]::CreateCustomTimeZone(
        "Iran Standard Time",
        [System.TimeSpan]::FromHours(3.5),
        "Iran Time",
        "Iran Time"
    )

    $dtUtc   = [DateTimeOffset]::FromUnixTimeMilliseconds([int64]$millis)
    $dtLocal = [System.TimeZoneInfo]::ConvertTime($dtUtc, $tehranTZ).DateTime

    $pc = New-Object System.Globalization.PersianCalendar

    $jy   = $pc.GetYear($dtLocal)
    $jm   = $pc.GetMonth($dtLocal)
    $jd   = $pc.GetDayOfMonth($dtLocal)
    $jh   = $pc.GetHour($dtLocal)
    $jmin = $pc.GetMinute($dtLocal)
    $js   = $pc.GetSecond($dtLocal)

    $jalali = "{0:D4}-{1:D2}-{2:D2} {3:D2}:{4:D2}:{5:D2}" -f $jy,$jm,$jd,$jh,$jmin,$js
    $greg  = $dtLocal.ToString("yyyy-MM-dd HH:mm:ss")

    return @{
        Jalali    = $jalali
        Gregorian = $greg
    }
}

function Read-XLSX($path){
    $excel    = $null
    $workbook = $null
    try{
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $resolvedPath = (Resolve-Path $path).Path
        $workbook = $excel.Workbooks.Open($resolvedPath)
        $sheet    = $workbook.Sheets.Item(1)

        $row  = 2
        $data = @()

        while($sheet.Cells.Item($row,1).Value()){
            $id    = $sheet.Cells.Item($row,1).Value()
            $title = $sheet.Cells.Item($row,2).Value()
            $price = $sheet.Cells.Item($row,3).Value()

            $data += [PSCustomObject]@{
                ID    = $id
                Title = $title
                Price = $price
            }
            $row++
        }
        return $data
    }
    finally{
        if ($workbook){ $workbook.Close($false) | Out-Null }
        if ($excel){ $excel.Quit() | Out-Null }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

function Verify-Bazaar($package, $sku, $token){
    if (-not $package){ throw "package_name را وارد کنید." }
    if (-not $sku){     throw "SKU انتخاب نشده است." }
    if (-not $token){   throw "توکن خرید را وارد کنید." }

    $apiToken = $BAZAAR_API_TOKENS.$package
    if (-not $apiToken){
        throw "توکن بازار برای این بسته تنظیم نشده است: $package"
    }

    $url = "https://pardakht.cafebazaar.ir/devapi/v2/api/validate/$package/inapp/$sku/purchases/$token/"

    $result = curl.exe --ssl-no-revoke -s -X GET `
        -H "Content-Type: application/json" `
        -H "CAFEBAZAAR-PISHKHAN-API-SECRET: $apiToken" `
        $url

    if (-not $result){ throw "No response from Bazaar server." }

    $data = $null
    try{ $data = $result | ConvertFrom-Json }
    catch { throw "خطا در تبدیل پاسخ بازار به JSON. Raw: $result" }

    if ($data.ok -eq $false -and $data.message){
        throw "Bazaar API Error: $($data.message)"
    }

    $purchaseTime =
        if ($data.purchaseTime) { $data.purchaseTime }
        elseif ($data.purchase_time_millis) { $data.purchase_time_millis }
        else { 0 }

    $purchaseStateRaw =
        if ($data.PSObject.Properties.Name -contains 'purchaseState') { $data.purchaseState }
        elseif ($data.PSObject.Properties.Name -contains 'purchase_state') { $data.purchase_state }
        elseif ($data.kind) { 0 }
        else { $null }

    $consumptionStateRaw =
        if ($data.PSObject.Properties.Name -contains 'consumptionState') { $data.consumptionState }
        elseif ($data.PSObject.Properties.Name -contains 'consumption_state') { $data.consumption_state }
        else { $null }

    function Normalize-State($v, $isConsumption){
        if ($null -eq $v){ return $null }
        if ($v -is [bool]){
            if ($isConsumption){
                if ($v -eq $true){ return 1 } else { return 0 }
            } else {
                if ($v -eq $true){ return 0 } else { return 1 }
            }
        }
        if ($v -is [int] -or $v -is [long]){
            return [int]$v
        }
        $n = 0
        if ([int]::TryParse("$v", [ref]$n)){ return $n }
        return $v
    }

    $purchaseState    = Normalize-State $purchaseStateRaw $false
    $consumptionState = Normalize-State $consumptionStateRaw $true

    return [PSCustomObject]@{
        market           = "بازار"
        purchaseState    = $purchaseState
        consumptionState = $consumptionState
        purchaseTime     = $purchaseTime
        developerPayload = $data.developerPayload
        raw              = $data
    }
}

function Format-Result($data){
    if (-not $data){ return "No response from server." }
    if ($data -is [string]){ return $data }
    if ($data.raw -and $data.raw.ok -eq $false -and $data.raw.message){
        return "Bazaar API Error: $($data.raw.message)"
    }

    $dates = Convert-Millis-ToDates $data.purchaseTime
    $purchaseStateText = if ($data.purchaseState -eq 0) { "SUCCESSFUL" } else { "REFUND / UNSUCCESSFUL" }
    $consumptionStateText = if ($data.consumptionState -eq 0) { "SUCCESSFUL" } else { "UNSUCCESSFUL" }

@"
Market                 : $($data.market)
Purchase State         : $purchaseStateText
Consumption State      : $consumptionStateText

Gregorian Purchase Time: $($dates.Gregorian)
Jalali Purchase Time   : $($dates.Jalali)

Developer Payload      : $($data.developerPayload)
"@
}

# ===================================
# UI
# ===================================

$form = New-Object System.Windows.Forms.Form
$form.Text          = "Bazaar Purchase Verifier"
$form.Size          = New-Object System.Drawing.Size(620,560)
$form.StartPosition = "CenterScreen"
$form.BackColor     = "#1e1e1e"
$form.ForeColor     = "White"

$lblGame = New-Object System.Windows.Forms.Label
$lblGame.Text      = "Game"
$lblGame.Location  = New-Object System.Drawing.Point(20,25)
$lblGame.ForeColor = "White"
$form.Controls.Add($lblGame)

$cmbGame = New-Object System.Windows.Forms.ComboBox
$cmbGame.Location      = New-Object System.Drawing.Point(120,20)
$cmbGame.Width         = 420
$cmbGame.DropDownStyle = "DropDownList"
$form.Controls.Add($cmbGame)

$lblSku = New-Object System.Windows.Forms.Label
$lblSku.Text      = "SKU"
$lblSku.Location  = New-Object System.Drawing.Point(20,70)
$lblSku.ForeColor = "White"
$form.Controls.Add($lblSku)

$cmbSku = New-Object System.Windows.Forms.ComboBox
$cmbSku.Location      = New-Object System.Drawing.Point(120,65)
$cmbSku.Width         = 420
$cmbSku.DropDownStyle = "DropDownList"
$form.Controls.Add($cmbSku)

$lblToken = New-Object System.Windows.Forms.Label
$lblToken.Text      = "Purchase Token"
$lblToken.Location  = New-Object System.Drawing.Point(20,115)
$lblToken.ForeColor = "White"
$form.Controls.Add($lblToken)

$txtToken = New-Object System.Windows.Forms.TextBox
$txtToken.Location = New-Object System.Drawing.Point(120,110)
$txtToken.Width    = 420
$form.Controls.Add($txtToken)

$btnVerify = New-Object System.Windows.Forms.Button
$btnVerify.Text     = "Verify Purchase"
$btnVerify.Location = New-Object System.Drawing.Point(120,150)
$btnVerify.Width    = 180
$form.Controls.Add($btnVerify)

$txtResult = New-Object System.Windows.Forms.TextBox
$txtResult.Location   = New-Object System.Drawing.Point(20,200)
$txtResult.Size       = New-Object System.Drawing.Size(560,160)
$txtResult.Multiline  = $true
$txtResult.ScrollBars = "Vertical"
$txtResult.BackColor  = "#252526"
$txtResult.ForeColor  = "White"
$txtResult.ReadOnly   = $true
$form.Controls.Add($txtResult)

$lblRaw = New-Object System.Windows.Forms.Label
$lblRaw.Text      = "Raw API Response"
$lblRaw.Location  = New-Object System.Drawing.Point(20,365)
$lblRaw.ForeColor = "White"
$form.Controls.Add($lblRaw)

$txtRaw = New-Object System.Windows.Forms.TextBox
$txtRaw.Location   = New-Object System.Drawing.Point(20,390)
$txtRaw.Size       = New-Object System.Drawing.Size(560,120)
$txtRaw.Multiline  = $true
$txtRaw.ScrollBars = "Vertical"
$txtRaw.BackColor  = "#003b00"
$txtRaw.ForeColor  = "White"
$txtRaw.ReadOnly   = $true
$form.Controls.Add($txtRaw)

# Load games
$files = Get-ChildItem $SKU_FOLDER -Filter *.xlsx -ErrorAction SilentlyContinue
if (-not $files){
    [System.Windows.Forms.MessageBox]::Show("No .xlsx files found inside folder `sku`.")
}

$gameSkus = @{}
foreach ($f in $files){ [void]$cmbGame.Items.Add($f.BaseName) }

$cmbGame.Add_SelectedIndexChanged({
    $cmbSku.Items.Clear()
    $index = $cmbGame.SelectedIndex
    if ($index -lt 0){ return }
    $file = $files[$index]

    try{
        $skus = Read-XLSX $file.FullName
        $gameSkus[$file.BaseName] = $skus
        foreach ($s in $skus){
            [void]$cmbSku.Items.Add("$($s.ID) | $($s.Title) | $($s.Price)")
        }
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Error reading XLSX file '$($file.Name)': $($_.Exception.Message)")
        $cmbSku.Items.Clear()
    }
})

$btnVerify.Add_Click({
    $gameIndex = $cmbGame.SelectedIndex
    $skuIndex  = $cmbSku.SelectedIndex
    $token     = $txtToken.Text.Trim()

    if ($gameIndex -lt 0){ [System.Windows.Forms.MessageBox]::Show("Select a game."); return }
    if ($skuIndex -lt 0){ [System.Windows.Forms.MessageBox]::Show("Select a SKU."); return }
    if ([string]::IsNullOrWhiteSpace($token)){ [System.Windows.Forms.MessageBox]::Show("Enter purchase token."); return }

    $file        = $files[$gameIndex]
    $packageName = $file.BaseName
    $skus     = $gameSkus[$packageName]
    $skuObj   = $skus[$skuIndex]
    $skuId    = $skuObj.ID

    $txtResult.Text = "Verifying with Bazaar..."
    try{
        $result = Verify-Bazaar $packageName $skuId $token
        $txtResult.Text = Format-Result $result
        if ($result.raw) { $txtRaw.Text = ($result.raw | ConvertTo-Json -Depth 10) }
    }
    catch{
        $txtResult.Text = "Error:`r`n$($_.Exception.Message)"
    }
})

[void]$form.ShowDialog()
