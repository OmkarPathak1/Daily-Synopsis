# Daily Synopsis 2.3.0 — build and deployment
Use Python 3.11 or 3.12 on each target OS. Create a fresh virtual environment, then run:

    python -m pip install -r requirements-daily-synopsis.txt
    python -m pip install pyinstaller pip-audit
    python -m pip freeze > build-lock.txt
    python -m pip_audit -r build-lock.txt

Stop and resolve vulnerabilities before release. The supplied runtime pins reflect the development environment, not a vulnerability certification. Optional drag and drop: install tkinterdnd2, record its version in the lock, audit again and add `--collect-all tkinterdnd2` to the build. Without it the file picker works.

Windows and Linux (native build):

    python -m PyInstaller --clean --noconfirm --onedir --windowed --name DailySynopsis daily_synopsis.py

macOS (native build):

    python -m PyInstaller --clean --noconfirm --onedir --windowed --name DailySynopsis --osx-bundle-identifier org.dailysynopsis.desktop daily_synopsis.py

Distribute the entire onedir output, or the macOS app bundle. Use approved internal build infrastructure. Windows publisher metadata can be added using PyInstaller --version-file with your actual approved publisher. No publisher identity is invented. Sign Windows binaries with your organization's Authenticode certificate using SignTool; sign/notarize macOS bundles with your authorized Apple Developer ID and notarytool. Signing credentials are never embedded in the source. Linux release archives can be signed with the organization's approved signing mechanism. Generate checksums AFTER signing and final packaging: `shasum -a 256 release.zip` on macOS, `sha256sum release.zip` on Linux, `Get-FileHash release.zip -Algorithm SHA256` on Windows. Publish through an approved trusted channel.

Runtime: authorize a dedicated workspace at startup; no automatic home/Documents fallback. Explicitly selected external CSVs are read as input. CLI: `python daily_synopsis.py --workspace /path/to/approved/folder --csv /path/to/input.csv`. Raw CSV archive disabled by default. Retention defaults to no deletion; use Configuration > Apply retention to remove expired generated reports and archives. History, backups and logs are not purged by that action. Keep workspace permissions restrictive and avoid synced/network-mounted folders. Path checks are application-level, not a sandbox, and cannot reliably identify every network mount or sync provider or prevent concurrent filesystem manipulation. Clipboard and OS file-opening applications may have independent network behavior. No native builds, signing or dependency vulnerability scan have been performed here.
