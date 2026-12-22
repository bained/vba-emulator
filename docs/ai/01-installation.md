# Installation

Two ways to get the emulator. Neither needs Excel.

## Option A — download the binary (no Rust, no build)

1. Open https://github.com/bained/vba-emulator/releases/latest
2. Download `vba-emulator-1.0.0-windows-x86_64.zip`
3. Unzip it anywhere. It contains `vba-emulator.exe` plus `docs/` and
   `examples/`.
4. Run it from that folder:

```
vba-emulator.exe examples\01-basics\hello.vba
```

To call it from anywhere, put the folder on `PATH` or move the `.exe`
to a folder that already is.

### Verify the download

```
powershell -Command "(Get-FileHash .\vba-emulator-1.0.0-windows-x86_64.zip -Algorithm SHA256).Hash"
```

Compare with the digest on the release page.

### SmartScreen warning

The binary is **not code-signed** (certificates cost money yearly).
On first run Windows may show *"Windows protected your PC"*. Choose
**More info → Run anyway**. The SHA256 hash is the integrity check
instead of a signature.

## Option B — build from source

Requires Rust 1.70 or newer (https://rustup.rs). The project has **zero
dependencies**, so the build is one crate with no network fetch beyond
the standard library.

```
git clone https://github.com/bained/vba-emulator.git
cd vba-emulator
cargo build --release
```

The binary lands in `target/release/vba-emulator.exe`.

Or install it onto your `PATH`:

```
cargo install --path .
```

## Confirm it works

```
$ vba-emulator --version
vba-emulator 1.0.0

$ vba-emulator examples/01-basics/hello.vba
Sum 1..10 = 55
```

If you see `Sum 1..10 = 55`, everything is wired up.

## Run the test suite (only if you built from source)

```
cargo test
```

Expect 417 passing tests, no failures. This is also the check to run
after changing any source file.

## Platform notes

| Platform | Status |
|---|---|
| Windows x64 | **Pre-built binary available** |
| Linux x64 | builds from source (`cargo build --release`) |
| macOS (Intel/ARM) | builds from source |
| Windows ARM | builds from source |

There is no `wasm`, no `no_std`, and no dependency on any OS-specific
API except process spawning (`Shell`) and the temp directory.

## Where the files go

The emulator writes nothing outside a sandbox by default:

- Default sandbox: `%TEMP%\vba_sandbox` (Windows) or `$TMPDIR/vba_sandbox`
- `--sandbox <dir>` — use a chosen directory
- `--sandbox off` — full file system access

See [03-sandbox.md](03-sandbox.md).

## Next

- [CLI reference](02-cli.md) — every flag
- [Overview](00-overview.md) — what it can and cannot do
