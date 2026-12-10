# Free Time Finder for Outlook

[![CI](https://github.com/justin-braun/outlook-calendar-lookup-plugin/actions/workflows/ci.yml/badge.svg)](https://github.com/justin-braun/outlook-calendar-lookup-plugin/actions/workflows/ci.yml)

Classic Outlook (Windows) add-in. Enter people from your org, pick dates and a meeting length, and it finds times when everyone is free and gives you a list to paste into an email. It reads free/busy through your existing Outlook profile, so it needs no app registration.

## Use
1. Click **Find common free time** on the Home tab (Mail or Calendar).
2. Enter names or email addresses, separated by `;` or new lines. You're included automatically.
3. Set the dates, meeting length (any multiple of 15 minutes), working hours and options.
4. Click **Find times**, choose **By day** or **One per line**, then **Copy** or **New email with times**.

People whose names can't be resolved, or whose free/busy can't be read, are listed under the results. Their calendars were not checked.

## Install (no admin rights)
Run `FreeTimeFinder-Setup-<version>.exe` from the release page. It installs for the current user only (to `%LOCALAPPDATA%\FreeTimeFinder`, registered under `HKCU`), so there is no UAC prompt. Because the installer is not code-signed, Windows SmartScreen shows "Unknown publisher": click **More info**, then **Run anyway**. Remove it from Apps and features.

### About the certificate
The add-in is signed with a self-signed certificate (not issued by a public authority). The installer adds that certificate to your **current-user** Trusted Publishers store so Outlook will load the add-in. Only install it if you trust this project, and review `installer\FreeTimeFinder.iss` first. Security tools may flag an unsigned/self-signed installer. Uninstalling the add-in also removes the certificate.

## Build
```powershell
dotnet test tests\FreeTime.Core.Tests
powershell -ExecutionPolicy Bypass -File installer\Build-Installer.ps1
```
The build needs Visual Studio with the Office/SharePoint workload and [Inno Setup 6](https://jrsoftware.org/isinfo.php) (per-user install is fine) for the setup exe. The add-in is signed with a self-signed certificate in the current user's store (thumbprint in `FreeTimeFinder.csproj` and `Build-Installer.ps1`).

## Layout
- `src/FreeTime.Core` – slot finding, ranking, formatting (no Outlook dependency; reusable for a New Outlook/OWA version).
- `src/FreeTimeFinder` – the VSTO add-in (ribbon, task pane, Outlook free/busy provider).
- `tests/FreeTime.Core.Tests` – unit tests.
- `installer` – per-user installers (Inno Setup script).

## Not covered yet
New Outlook and Outlook on the web don't run VSTO add-ins. That needs a separate Office.js add-in reusing the Core logic.

## License
MIT. See [LICENSE](LICENSE).
