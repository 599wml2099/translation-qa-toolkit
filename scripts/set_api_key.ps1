# Save a Gemini API key with Windows DPAPI.
# Ciphertext path: %USERPROFILE%\.gemini\local_aistudio_key.dpapi
# The file decrypts only for this Windows user. The clear key is not written to disk.

$ErrorActionPreference = "Stop"

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
} catch {
}

$keyDir = Join-Path $env:USERPROFILE ".gemini"
$keyPath = Join-Path $keyDir "local_aistudio_key.dpapi"

Write-Host "Gemini API key (input is hidden)."
$secure = Read-Host -AsSecureString -Prompt "Key"
if ($null -eq $secure -or $secure.Length -eq 0) {
    Write-Host "No key entered."
    exit 1
}

$bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
try {
    $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
} finally {
    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
}

if ([string]::IsNullOrWhiteSpace($plain)) {
    Write-Host "No key entered."
    exit 1
}

$validated = $false
$headers = @{ "x-goog-api-key" = $plain }
try {
    $resp = Invoke-RestMethod -Method Get -Uri "https://generativelanguage.googleapis.com/v1beta/models" -Headers $headers -TimeoutSec 60
    $validated = $true
} catch {
    Write-Host "Could not validate the key against the Gemini model list."
    Write-Host $_.Exception.Message
} finally {
    $plain = $null
    Remove-Variable plain -ErrorAction SilentlyContinue
}

if (-not $validated) {
    exit 1
}

$models = @()
if ($resp -and $resp.models) {
    $models = @($resp.models)
}
if ($models.Count -lt 1) {
    Write-Host "The API returned no models. The key was not saved."
    exit 1
}

New-Item -ItemType Directory -Force -Path $keyDir | Out-Null
$encrypted = ConvertFrom-SecureString -SecureString $secure
$utf8 = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText($keyPath, $encrypted.Trim(), $utf8)

Write-Host "Validated against $($models.Count) models."
Write-Host "Saved encrypted key to $keyPath"
