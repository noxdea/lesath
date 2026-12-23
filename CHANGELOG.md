# Changelog

## [Unreleased]

### Fixed

- Parts whose bytes do not match their ZIP checksum are rejected.
- Directory entries and empty parts raise `Lesath::InvalidPackage`.
- Written files get the permissions of a normally created file instead of being
  readable only by their owner, and can be written to volumes without hard links.

## [0.1.0] - 2026-09-24

- Initial release.
