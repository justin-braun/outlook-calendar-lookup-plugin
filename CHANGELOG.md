# Changelog

All notable changes to Free Time Finder for Outlook are documented here.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added
- GitHub Actions CI: runs the `FreeTime.Core` tests on every push and pull request. ([#18](https://github.com/justin-braun/outlook-calendar-lookup-plugin/issues/18))

## [1.4.0] - 2026-12-10
### Changed
- Task pane layout rebuilt on one grid: every textbox, button and picker shares one height, settings rows line up, the bottom buttons keep a fixed height, and "You're included automatically" sits right under the name box.
- "Treat tentative as free" is now on by default.

## [1.3.1] - 2026-12-10

### Fixed
- Installer no longer launches a hidden PowerShell script (Sophos "Lockdown" blocked it as malicious behavior); clearing Outlook's disabled-add-in record is now done inside setup.

### Removed
- The zip + PowerShell installer (`FreeTimeFinder.zip`, `Install.cmd`, `Install.ps1`, `Uninstall.ps1`). The Inno Setup exe is now the only installer.

## [1.3.0] - 2026-12-10

### Added
- Per-user Inno Setup installer `FreeTimeFinder-Setup-<version>.exe` (no admin rights, no UAC). The zip installer is still built as a fallback. ([#23](https://github.com/justin-braun/outlook-calendar-lookup-plugin/issues/23))

## [1.2.1] - 2026-12-10

### Security
- Rotated the manifest-signing certificate (new key stored outside the repo and OneDrive, password-protected). Re-run `Install.cmd` to trust the new certificate.
- Builds no longer embed the developer's local path (PathMap).

## [1.2.0] - 2026-12-10

### Changed
- Task pane now follows the Outlook look: Segoe UI, white (or dark, per the Office theme) background instead of the darker system gray, flat Office-style buttons with a blue primary button. Controls scale with display DPI, and the version label is pinned to the bottom of the pane. ([#22](https://github.com/justin-braun/outlook-calendar-lookup-plugin/issues/22))

## [1.1.0] - 2026-12-09

> Entries for 1.0.0 and 1.1.0 were reconstructed from the author's working notes, not from commit history. Dates are approximate.

### Added
- "Whole free windows" selection for the by-day list (`SlotRanker.PickWindows`): the max-slots cap now counts whole windows, spread round-robin across days. One-per-line output still uses `SlotRanker.Pick`.
- Detection of the current user by name and by SMTP address; they are skipped with a note instead of being looked up.
- Installer check for the VSTO runtime that also looks for `VSTOInstaller.exe` and the GAC, and warns (Yes/No) instead of blocking.
- Certificate added to the CurrentUser `TrustedPublisher` store during install.

### Changed
- Installer distributed as `FreeTimeFinder.zip` with `Install.cmd` instead of an IExpress self-extractor (flagged by Sophos).
- VSTO trust (Inclusion) key now uses a plain GUID name.

### Fixed
- Add-in refused to load on a second machine with "administrator has listed ... as untrusted": the installer now runs `Unblock-File` on source and installed files to clear the Zone.Identifier ("from the internet") stream.
- By-day list showed only a few windows on open calendars (capped by 30-minute slots rather than windows).

## 1.0.0 - 2026-12-09 (not tagged)

First working build; it predates the repository, so there is no `v1.0.0` tag.

### Added
- Classic Outlook (Windows) VSTO add-in (.NET Framework 4.8) with a "Find common free time" ribbon button on the Mail and Calendar Home tabs.
- Task pane with people list, name resolution, Address Book picker, date range, meeting length (any multiple of 15 minutes, 30/60 presets), editable working hours (default 9-5 weekdays), and a tentative-as-busy toggle.
- Free/busy read through the existing Outlook profile (`Recipient.FreeBusy`); no Entra app registration.
- Results as by-day or one-per-line lists, copied as text and HTML, or into a new email.
- `FreeTime.Core` library (netstandard2.0): free/busy parser, slot finder, ranker, text/HTML formatter, merging of touching slots. No Outlook dependency.
- 23 xUnit tests for `FreeTime.Core`.
- Per-user installer (no admin rights): `Install.ps1`, `Uninstall.ps1`, `Build-Installer.ps1`.

[Unreleased]: https://github.com/justin-braun/outlook-calendar-lookup-plugin/compare/v1.4.0...HEAD
[1.4.0]: https://github.com/justin-braun/outlook-calendar-lookup-plugin/compare/v1.3.1...v1.4.0
[1.3.1]: https://github.com/justin-braun/outlook-calendar-lookup-plugin/compare/v1.3.0...v1.3.1
[1.3.0]: https://github.com/justin-braun/outlook-calendar-lookup-plugin/compare/v1.2.1...v1.3.0
[1.2.1]: https://github.com/justin-braun/outlook-calendar-lookup-plugin/compare/v1.2.0...v1.2.1
[1.2.0]: https://github.com/justin-braun/outlook-calendar-lookup-plugin/compare/v1.1.0...v1.2.0
[1.1.0]: https://github.com/justin-braun/outlook-calendar-lookup-plugin/releases/tag/v1.1.0
