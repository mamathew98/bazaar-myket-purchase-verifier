Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Security
Add-Type -AssemblyName Microsoft.CSharp

# ============================================================
# Load PS2EXE (module or local copy)
# ============================================================

if (-not (Get-Command Invoke-ps2exe -ErrorAction SilentlyContinue)) {

    $LocalPs2Exe = Join-Path (Get-Location) "ps2exe\ps2exe.psd1"

    if (Test-Path $LocalPs2Exe) {
        Import-Module $LocalPs2Exe -Force
    }
}


$BazaarIcon = "icons\bazaar.ico"
$MyketIcon  = "icons\myket.ico"
# ============================================================
#   AES‑256 Encryption / Decryption
# ============================================================
function New-AesKey {
    param([string]$Password)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    return $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Password))
}

function Encrypt-Json {
    param(
        [Parameter(Mandatory=$true)][string]$PlainText,
        [string]$Password = "@paeezan1405"
    )

    $aes = [System.Security.Cryptography.Aes]::Create()
    $aes.Key = New-AesKey $Password
    $aes.Mode = "CBC"
    $aes.GenerateIV()

    $encryptor = $aes.CreateEncryptor()
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($PlainText)
    $cipher = $encryptor.TransformFinalBlock($bytes, 0, $bytes.Length)

    $payload = @{
        iv      = [System.Convert]::ToBase64String($aes.IV)
        payload = [System.Convert]::ToBase64String($cipher)
    }

    return ($payload | ConvertTo-Json -Depth 5)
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
    $plainBytes = $decryptor.TransformFinalBlock($cipher, 0, $cipher.Length)

    return [System.Text.Encoding]::UTF8.GetString($plainBytes)
}

# ============================================================
#   Token Storage Helpers
# ============================================================

$TokenFile = "tokens.json"

function ConvertTo-Hashtable {
    param([Parameter(Mandatory=$true)][object]$InputObject)

    if ($InputObject -is [hashtable]) {
        return $InputObject
    }

    $ht = @{}
    $InputObject.PSObject.Properties | ForEach-Object {
        $ht[$_.Name] = $_.Value
    } | Out-Null   # <‑‑ Add this line (THIS stops 0 1 2 3 4)

    return $ht
}


function Load-Tokens {
    $file = "tokens.json"

    # Create default file if missing
    if (-not (Test-Path $file)) {
        $initial = @{
            bazaar_tokens = @{}
            myket_tokens  = @{}
        }
        $initial | ConvertTo-Json -Depth 5 | Set-Content $file -Encoding UTF8
    }

    try {
        return Get-Content $file -Raw | ConvertFrom-Json
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("tokens.json is corrupt or unreadable.","Error")
        return @{
            bazaar_tokens = @{}
            myket_tokens  = @{}
        }
    }
}


function Save-Tokens($Tokens) {
    $Tokens | ConvertTo-Json -Depth 5 | Set-Content "tokens.json" -Encoding UTF8
}

$Tokens = Load-Tokens


$Tokens.bazaar_tokens = if ($Tokens.bazaar_tokens) { ConvertTo-Hashtable $Tokens.bazaar_tokens } else { @{} }
$Tokens.myket_tokens  = if ($Tokens.myket_tokens)  { ConvertTo-Hashtable $Tokens.myket_tokens }  else { @{} }

# ============================================================
#   Build: Load SKU files
# ============================================================
function Get-SkuPackages {
    $skuFolder = "sku"

    if (-not (Test-Path $skuFolder)) {
        New-Item -ItemType Directory -Path $skuFolder | Out-Null
    }

    $files = Get-ChildItem -Path $skuFolder -Filter *.xlsx
    $files | ForEach-Object { $_.BaseName } | Out-Null
    return $files.BaseName
}

# ============================================================
#   UI Initialization
# ============================================================
$form = New-Object System.Windows.Forms.Form
$form.Text = "Store Admin Builder"
$form.Size = New-Object System.Drawing.Size(1050, 700)
$form.StartPosition = "CenterScreen"

# Grid
$grid = New-Object System.Windows.Forms.DataGridView
$grid.Location = New-Object System.Drawing.Point(10, 10)
$grid.Size = New-Object System.Drawing.Size(1000, 500)
$grid.AllowUserToAddRows = $false
$grid.RowHeadersVisible = $false
$grid.AutoSizeColumnsMode = "Fill"

# Columns
$colInclude = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$colInclude.HeaderText = "Include"
$colInclude.Width = 60
$grid.Columns.Add($colInclude) | Out-Null


$colPackage = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colPackage.HeaderText = "Package"
$colPackage.ReadOnly = $true
$grid.Columns.Add($colPackage) | Out-Null


$colBazaar = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colBazaar.HeaderText = "Bazaar Token"
$grid.Columns.Add($colBazaar) | Out-Null


$colMyket = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colMyket.HeaderText = "Myket Token"
$grid.Columns.Add($colMyket) | Out-Null


$colStatus = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$colStatus.HeaderText = "Status"
$colStatus.ReadOnly = $true
$grid.Columns.Add($colStatus) | Out-Null


$form.Controls.Add($grid)

# ============================================================
#   Buttons
# ============================================================
$btnReload = New-Object System.Windows.Forms.Button
$btnReload.Text = "Reload SKU"
$btnReload.Location = "10,520"
$form.Controls.Add($btnReload)

$btnSaveTokens = New-Object System.Windows.Forms.Button
$btnSaveTokens.Text = "Save Tokens"
$btnSaveTokens.Location = "150,520"
$form.Controls.Add($btnSaveTokens)

$btnSelectAll = New-Object System.Windows.Forms.Button
$btnSelectAll.Text = "Select All"
$btnSelectAll.Location = "300,520"
$form.Controls.Add($btnSelectAll)

$btnClear = New-Object System.Windows.Forms.Button
$btnClear.Text = "Clear"
$btnClear.Location = "420,520"
$form.Controls.Add($btnClear)

$btnDelete = New-Object System.Windows.Forms.Button
$btnDelete.Text = "Delete Token(s)"
$btnDelete.Location = "520,520"
$form.Controls.Add($btnDelete)

# Build for Bazaar
$btnBuildBazaar = New-Object System.Windows.Forms.Button
$btnBuildBazaar.Text = "Create Bazaar Build"
$btnBuildBazaar.Location = "680,520"
$form.Controls.Add($btnBuildBazaar)

# Build for Myket
$btnBuildMyket = New-Object System.Windows.Forms.Button
$btnBuildMyket.Text = "Create Myket Build"
$btnBuildMyket.Location = "860,520"
$form.Controls.Add($btnBuildMyket)

# Status label
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = ""
$statusLabel.AutoSize = $true
$statusLabel.Location = "10,560"
$form.Controls.Add($statusLabel)

# ============================================================
#   Populate Grid
# ============================================================
function Refresh-Grid {
    $grid.Rows.Clear()

    $packages = Get-SkuPackages 
    foreach ($pkg in $packages) {

        $bazaar = $Tokens.bazaar_tokens.$pkg
        $myket  = $Tokens.myket_tokens.$pkg

        $status = "OK"
        if (-not $bazaar -and -not $myket) { $status = "Missing Tokens" }
        elseif (-not $bazaar) { $status = "Missing Bazaar Token" }
        elseif (-not $myket) { $status = "Missing Myket Token" }

        $row = $grid.Rows.Add($false, $pkg, $bazaar, $myket, $status) | Out-Null
    }
}

Refresh-Grid

# ============================================================
#   Button Handlers (Save, Select, Clear, Delete)
# ============================================================
$btnReload.Add_Click({
    Refresh-Grid
    $statusLabel.Text = "SKU reloaded"
})

$btnSelectAll.Add_Click({
    foreach ($row in $grid.Rows) {
        $row.Cells[0].Value = $true
    }
})

$btnClear.Add_Click({
    foreach ($row in $grid.Rows) {
        $row.Cells[0].Value = $false
    }
})

$btnSaveTokens.Add_Click({
    foreach ($row in $grid.Rows) {
        $pkg = $row.Cells[1].Value
        $Tokens.bazaar_tokens[$pkg] = $row.Cells[2].Value
        $Tokens.myket_tokens[$pkg]  = $row.Cells[3].Value
    }
    Save-Tokens $Tokens
    $statusLabel.Text = "Tokens saved."
    Refresh-Grid
})

$btnDelete.Add_Click({
    $toDelete = @()

    foreach ($row in $grid.Rows) {
        if ($row.Cells[0].Value -eq $true) {
            $toDelete += $row
        }
    }

    foreach ($row in $toDelete) {
        $pkg = $row.Cells[1].Value
        $Tokens.bazaar_tokens.Remove($pkg) | Out-Null
        $Tokens.myket_tokens.Remove($pkg)  | Out-Null
        $grid.Rows.Remove($row)
    }

    Save-Tokens $Tokens
    Refresh-Grid
})

# ============================================================
#   Build Functions
# ============================================================
function New-BuildFolder {
    param(
        [Parameter(Mandatory=$true)]
        [ValidateSet("bazaar","myket")]
        [string]$Store
    )

    $timestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")

    # Lowercase store name → prefix
    $prefix = $Store.ToLower()

    # Final folder name
    $folder = "${prefix}_build_$timestamp"

    # Create structure
    New-Item -Path $folder -ItemType Directory | Out-Null
    New-Item -Path "$folder\sku" -ItemType Directory | Out-Null

    return $folder
}

function Copy-SkuFiles {
    param($BuildFolder, $Packages)

    foreach ($pkg in $Packages) {
        $src = "sku\$pkg.xlsx"
        if (Test-Path $src) {
            Copy-Item $src "$BuildFolder\sku\" -Force
        }
    }
}

function Write-EncryptedTokens {
    param($BuildFolder, $Dict)

    $json = $Dict | ConvertTo-Json -Depth 5
    $encrypted = Encrypt-Json $json
    Set-Content -Path "$BuildFolder\tokens.json" -Value $encrypted -Encoding UTF8
}

function Try-BuildExe {
    param(
        [string]$BuildFolder,
        [string]$ScriptFile,
        [string]$ExeName,
        [string]$IconFile
    )

    try {

        if (-not (Get-Command Invoke-ps2exe -ErrorAction SilentlyContinue)) {
            Write-Host "ps2exe not available."
            return
        }

        $out = Join-Path $BuildFolder $ExeName

        if (Test-Path $IconFile) {
            Invoke-ps2exe `
                -inputFile  $ScriptFile `
                -outputFile $out `
                -NoConsole `
                -iconFile   $IconFile
        }
        else {
            Invoke-ps2exe `
                -inputFile  $ScriptFile `
                -outputFile $out `
                -NoConsole
        }

    }
    catch {
        Write-Host "EXE build error: $_"
    }
}



# ============================================================
#   BUILD BAZAAR
# ============================================================
$btnBuildBazaar.Add_Click({
    $selected = foreach ($row in $grid.Rows) {
        if ($row.Cells[0].Value -eq $true) {
            $row.Cells[1].Value
        }
    }

    if (-not $selected) {
        [System.Windows.Forms.MessageBox]::Show("No packages selected.","Error")
        return
    }

    # Ensure tokens exist
    foreach ($pkg in $selected) {
        if (-not $Tokens.bazaar_tokens.$pkg) {
            [System.Windows.Forms.MessageBox]::Show("Missing Bazaar token for: $pkg","Error")
            return
        }
    }

    # Check script exists
    $srcScript = "BazaarVerifier-GUI.ps1"
    if (-not (Test-Path $srcScript)) {
        [System.Windows.Forms.MessageBox]::Show("Missing BazaarVerifier-GUI.ps1","Error")
        return
    }

    # Create folder
    $build = New-BuildFolder "bazaar"

    # Copy SKU
    Copy-SkuFiles -BuildFolder $build -Packages $selected

    # Write tokens.json only with selected Bazaar tokens
    $dict = @{
        bazaar_tokens = @{}
        myket_tokens  = @{}     # Empty for Bazaar build
    }

    foreach ($pkg in $selected) {
        $dict.bazaar_tokens[$pkg] = $Tokens.bazaar_tokens.$pkg
    }

    Write-EncryptedTokens -BuildFolder $build -Dict $dict

    # Copy script
    Copy-Item $srcScript "$build\BazaarVerifier.ps1" -Force

    # Try making EXE
    Try-BuildExe -BuildFolder $build -ScriptFile "$build\BazaarVerifier.ps1" -ExeName "BazaarVerifier.exe" -IconFile $BazaarIcon
    Remove-Item "$build\BazaarVerifier.ps1" -Recurse -Force

    $statusLabel.Text = "Bazaar build created: $build"
    [System.Windows.Forms.MessageBox]::Show("Bazaar build created in folder: $build","Done")
})

# ============================================================
#   BUILD MYKET
# ============================================================
$btnBuildMyket.Add_Click({
    $selected = foreach ($row in $grid.Rows) {
        if ($row.Cells[0].Value -eq $true) {
            $row.Cells[1].Value
        }
    }

    if (-not $selected) {
        [System.Windows.Forms.MessageBox]::Show("No packages selected.", "Error")
        return
    }

    foreach ($pkg in $selected) {
        if (-not $Tokens.myket_tokens.$pkg) {
            [System.Windows.Forms.MessageBox]::Show("Missing Myket token for: $pkg", "Error")
            return
        }
    }

    $srcScript = "MyketVerifier-GUI.ps1"
    if (-not (Test-Path $srcScript)) {
        [System.Windows.Forms.MessageBox]::Show("Missing MyketVerifier-GUI.ps1", "Error")
        return
    }

    $build = New-BuildFolder "myket"
    Copy-SkuFiles -BuildFolder $build -Packages $selected

    $dict = @{
        bazaar_tokens = @{}
        myket_tokens  = @{}
    }

    foreach ($pkg in $selected) {
        $dict.myket_tokens[$pkg] = $Tokens.myket_tokens.$pkg
    }

    Write-EncryptedTokens -BuildFolder $build -Dict $dict


    Copy-Item $srcScript "$build\MyketVerifier.ps1" -Force

    Try-BuildExe -BuildFolder $build -ScriptFile "$build\MyketVerifier.ps1" -ExeName "MyketVerifier.exe" -IconFile $MyketIcon

    Remove-Item "$build\MyketVerifier.ps1" -Recurse -Force

    $statusLabel.Text = "Myket build created: $build"

    [System.Windows.Forms.MessageBox]::Show("Myket build created in folder: $build", "Done")
})

# ============================================================
#   Start UI
# ============================================================
[void]$form.ShowDialog()

