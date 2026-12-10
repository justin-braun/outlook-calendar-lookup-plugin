# Releasing

Versions follow [Semantic Versioning](https://semver.org/): MAJOR.MINOR.PATCH. Tags are `vMAJOR.MINOR.PATCH`. The changelog is hand-written in [Keep a Changelog](https://keepachangelog.com/) format.

- PATCH: bug fixes, installer fixes.
- MINOR: new user-visible features, backward compatible.
- MAJOR: breaking changes (for example dropping a supported Outlook version).

## While working
Add a line under `## [Unreleased]` in `CHANGELOG.md` (Added / Changed / Deprecated / Removed / Fixed / Security) as part of each change.

## Cutting a release
1. Pick the next version `X.Y.Z`.
2. In `CHANGELOG.md`, rename `[Unreleased]` content to `## [X.Y.Z] - YYYY-MM-DD`, add a fresh empty `## [Unreleased]`, and update the compare links at the bottom.
3. Bump the version in all three places:
   - `src/FreeTimeFinder/Properties/AssemblyInfo.cs` (`AssemblyVersion`, `AssemblyFileVersion`, as `X.Y.Z.0`)
   - `src/FreeTimeFinder/FreeTimeFinder.csproj` (`ApplicationVersion`, as `X.Y.Z.0`)
   - `installer/Install.ps1` (`DisplayVersion`, as `X.Y.Z`)
4. Run tests and build the installer:
   ```powershell
   dotnet test tests\FreeTime.Core.Tests
   powershell -ExecutionPolicy Bypass -File installer\Build-Installer.ps1
   ```
5. Commit: `Release X.Y.Z`, then tag and push:
   ```powershell
   git tag -a vX.Y.Z -m "Release X.Y.Z"
   git push origin main --tags
   ```
6. Publish the GitHub release with the changelog section as notes and the zip attached:
   ```powershell
   gh release create vX.Y.Z installer\dist\FreeTimeFinder-Setup-X.Y.Z.exe installer\dist\FreeTimeFinder.zip --title "X.Y.Z" --notes-file <notes.md>
   ```

The signing certificate lives in the CurrentUser\My store (thumbprint in `FreeTimeFinder.csproj` and `Build-Installer.ps1`). Its password-protected backup is `C:\Keys\FreeTimeFinder_Key.pfx` (outside OneDrive, never commit it). To rotate: create a new code-signing cert, update both thumbprints, and rebuild.
