#Requires -Version 7.0
<#
.SYNOPSIS
    Encrypts a client secret using Windows DPAPI
.PARAMETER Secret
    The plain text secret to encrypt
.NOTES
    v2.9.276: checks the result decrypts back to the same secret before returning it, so Save can
    never store a value this Windows account can't read.
#>
param(
    [Parameter(Mandatory=$true)]
    [string]$Secret
)

try {
    $encSecret = $Secret | ConvertTo-SecureString -AsPlainText -Force -ErrorAction Stop | ConvertFrom-SecureString -ErrorAction Stop
    $check = [System.Net.NetworkCredential]::new('', ($encSecret | ConvertTo-SecureString -ErrorAction Stop)).Password
    if (-not $encSecret -or $check -ne $Secret) { throw "Encrypted secret did not decrypt back to the same value." }
    Write-Output $encSecret
} catch {
    Write-Error $_.Exception.Message
    exit 1
}
