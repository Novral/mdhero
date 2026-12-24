$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$msvcToolchain = 'stable-x86_64-pc-windows-msvc'
$toolchainBin = Join-Path $env:USERPROFILE ".rustup/toolchains/$msvcToolchain/bin"
$cargoPath = Join-Path $toolchainBin 'cargo.exe'
$rustcPath = Join-Path $toolchainBin 'rustc.exe'

if (-not (Test-Path -LiteralPath $cargoPath) -or -not (Test-Path -LiteralPath $rustcPath)) {
  throw "Rust toolchain '$msvcToolchain' was not found at '$toolchainBin'. Install rustup with the stable MSVC toolchain."
}

$corepack = Get-Command corepack -ErrorAction SilentlyContinue
if (-not $corepack) {
  throw 'Corepack was not found. Install Node.js 22 or newer, then run this script again.'
}

$env:Path = "$toolchainBin;$env:Path"
$env:RUSTUP_TOOLCHAIN = $msvcToolchain

Push-Location $repoRoot
try {
  & $cargoPath --version
  & $rustcPath --version
  & $corepack.Source pnpm --version
  & $corepack.Source pnpm tauri build
  if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
finally {
  Pop-Location
}
