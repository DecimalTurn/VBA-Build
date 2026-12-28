# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- `test-framework: rubberduck` now also runs the Rubberduck tests of Access databases. They run on a temporary copy, before `access-vcs-config` is applied and before compiling to ACCDE.

### Fixed

- A Rubberduck test run that times out is now reported as not completed.

## [3.0.1] - 2026-10-10

### Changed

- Vendored `msaccess-vcs-build` now comes from the official `AccessCodeLib` repository at release `v1.1.1` instead of a fork with the rate limiting fix.

## [3.0.0] - 2026-09-09

## Breaking changes

- Access database builds now uses `msaccess-vcs-addin` **v5** ([#47])

	Access sources exported with earlier add-in versions (e.g. v4.x `Name.accdb` folders) are no longer
	recognized by the automatic detection. Re-export your database with `msaccess-vcs-addin` v5 so it is stored
	as a `Name.accdb.src` folder before running `VBA-Build`.

### Added

- Build support for Microsoft Access `.accde` (compiled) databases: `.accde` source folders are built and compiled to an ACCDE automatically.
- New `access-vcs-config` input to pass an application config file (database properties, procedures to run, modules/references to remove) through to `msaccess-vcs-build` for Access builds.
- New `access-vcs-url` and `access-vcs-sha` inputs to select the `msaccess-vcs-addin` release used for Access builds and optionally verify its asset digest.
- New `access-vcs-compile` input to force compiling all Access builds to ACCDE (empty = compile only `.accde` source folders).

### Changed

- Reworked the internal Access build path: `Main.ps1` now builds Access databases directly from vendored `msaccess-vcs-build` scripts (pinned `DecimalTurn` fork) instead of the `msaccess-vcs-build-all` composite subaction. Removes the previous 5-folder limit on Access builds; no input changes required.

## [2.0.0] - 2026-02-18

## Breaking changes

-  Use setup action by @DecimalTurn ([#31])

	`VBA-Build` now focuses only on **building and testing VBA-enabled files** from source.
	
	Starting with **v2.0.0**, environment initialization is no longer handled inside this action.
	You must run [`DecimalTurn/setup-vba`](https://github.com/DecimalTurn/setup-vba) before `VBA-Build`.

	In previous versions, `VBA-Build` handled setup tasks like:
	
	- Installing Microsoft Office on the runner
	- Initializing Office applications
	- Configuring VBA security (VBOM access / macro settings)
	
	In **v2.0.0**, these responsibilities were removed from `VBA-Build` and moved to `setup-vba`.
	
	This is an intentional separation of concerns:
	
	- `setup-vba` = prepare runner/runtime
	- `VBA-Build` = build documents from source

	See [Migration Guide](https://github.com/DecimalTurn/VBA-Build/blob/7270b97b7e155824a85d055eb9bbda607f36fd56/RELEASE_NOTES_v2.0.0.md#migration-guide-existing-workflows) for more details on how to upgrade.

## [1.4.0] - 2025-09-14
### Added
- Support for building Access files (`.accdb`) via `msaccess-vcs-build`.
- Support for macro-enabled template formats:
	- `.xltm` (Excel template)
	- `.potm` (PowerPoint template)
	- `.dotm` (Word template)

### Security
- Added `sha256` checksum verification for dependencies.

### Changed
- Updated multiple GitHub Actions dependencies.

## [1.3.0] - 2025-06-02
### Added
- Support for Excel and Word objects.
- Support for PowerPoint `.ppam` add-in format.

## [1.2.0] - 2025-05-23
### Added
- Support for Excel Binary Workbook (`.xlsb`) format.

## [1.1.0] - 2025-05-21
### Added
- Experimental support for running VBA unit tests via Rubberduck.

## [1.0.0] - 2025-04-20
### Added
- Support for Word (`.docm`) and PowerPoint (`.pptm`) files.
- Expanded Excel format support.
- Support for forms (`.frm`) and class modules (`.cls`).
- Support for custom source folder/file naming in generated outputs.

## [0.1.0] - 2025-06-02
### Added
- Initial demo release showing Excel file generation from VBA and XML source code.

[1.4.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v1.4.0
[1.3.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v1.3.0
[1.2.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v1.2.0
[1.1.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v1.1.0
[1.0.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v1.0.0
[0.1.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v0.1.0
[2.0.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v2.0.0
[#31]: https://github.com/DecimalTurn/VBA-Build/pull/31
[#47]: https://github.com/DecimalTurn/VBA-Build/pull/47
[3.0.0]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v3.0.0
[3.0.1]: https://github.com/DecimalTurn/VBA-Build/releases/tag/v3.0.1
