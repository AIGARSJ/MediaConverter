# Changelog

## [Unreleased]

## [1.0.0] - 2026-12-21

### Added

- Convert PDF, PowerPoint, HEIC and common image files to JPEG or PNG.
- Drag and drop, batch conversion, cancel, progress per page.
- Settings: output format, JPEG quality, DPI, save location.
- Option "Folder per multi-page file": pages go into a folder with the file name.
- Colour profiles (for example iPhone Display P3) and EXIF data are kept.

### Security

- PowerPoint files open with macros disabled. The application quits only a PowerPoint that it started.
- Pinned dependency versions and GitHub Actions commit SHAs. The release job is the only job with write access.
