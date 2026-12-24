$ErrorActionPreference = 'Stop'

$msvcToolchain = 'stable-x86_64-pc-windows-msvc'
$toolchainBin = Join-Path $env:USERPROFILE ".rustup/toolchains/$msvcToolchain/bin"
$cargoPath = Join-Path $toolchainBin 'cargo.exe'
$rustcPath = Join-Path $toolchainBin 'rustc.exe'
$corepack = Get-Command corepack -ErrorAction SilentlyContinue

Write-Host "Node:    $(node --version)"
if (-not $corepack) { throw 'Corepack not found. Install Node.js 22 or newer.' }
Write-Host "Corepack: $(& $corepack.Source --version)"

if (-not (Test-Path -LiteralPath $cargoPath)) {
  throw "cargo.exe not found at '$cargoPath'. Install rustup with the stable MSVC toolchain."
}
if (-not (Test-Path -LiteralPath $rustcPath)) {
  throw "rustc.exe not found at '$rustcPath'. Install rustup with the stable MSVC toolchain."
}

Write-Host "Cargo:   $(& $cargoPath --version)"
Write-Host "Rustc:   $(& $rustcPath --version)"
Write-Host 'Build environment is ready.'
