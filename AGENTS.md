# MDHero build instructions

## Pinned toolchain

- Node.js 22 or newer
- pnpm 10.15.1, pinned in `package.json` and selected through Corepack
- Rust stable with the `x86_64-pc-windows-msvc` target, pinned by `rust-toolchain.toml`
- Windows builds require the MSVC C++ build tools and WebView2

Run commands from the repository root. Install JavaScript dependencies with `corepack pnpm install`.

## Windows build

Use the wrapper so the build works when the rustup proxy directory is missing from the current PATH. The Tauri config calls `corepack pnpm` directly, so a global `pnpm.exe` shim is not required.

```powershell
Set-ExecutionPolicy -Scope Process Bypass
.\scripts\build-windows.ps1
```

The wrapper locates the pinned stable MSVC Rust toolchain, adds its `bin` directory to the current process only, and runs `corepack pnpm tauri build`. It does not change system settings or require a reboot.

Check the prerequisites without building:

```powershell
Set-ExecutionPolicy -Scope Process Bypass
.\scripts\check-build-env.ps1
```

The Windows bundles are written to `src-tauri/target/release/bundle/msi` and `src-tauri/target/release/bundle/nsis`.

## Other commands

```powershell
corepack pnpm build       # frontend only
corepack pnpm check       # Svelte and TypeScript checks
corepack pnpm test        # unit tests
corepack pnpm tauri dev  # desktop development
```

On CI, install Rust with `dtolnay/rust-toolchain@stable` and pnpm with `pnpm/action-setup@v5`. Keep the local toolchain pins aligned with those workflow steps.

# 仓库地址
- 我的Fork仓库:https://github.com/Novral/mdhero
- 上游仓库：https://github.com/vaibhav-kakde-in/mdhero