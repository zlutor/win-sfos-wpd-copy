# SFOS-WPD-Copy

A Windows PowerShell utility for copying files from a Windows PC folder to a Sailfish OS (SFOS) phone or another WPD-capable portable device over USB/MTP.

It uses the Windows Portable Devices (WPD) API directly, with an `IStream`-based transfer for each file. It does **not** use Windows Explorer's slow MTP `CopyHere` path and does not require Developer Mode, SSH/SFTP, third-party PowerShell modules, or software installed on the phone.

> **Status: beta v1.2 / community testing requested.** The WPD file-stream transfer was used successfully on a Jolla Phone (2026). A photo migration transferred and verified 669 files (1,861.4 MiB) in 1 minute 24.1 seconds, averaging 22.13 MiB/s including per-file setup and commit. The generic-file implementation and the new optional recursive/folder-creation features should still be tested with other file types and other SFOS devices.

## Requirements

- Windows 10 or Windows 11 with the built-in Windows Portable Devices (WPD) components.
- Windows PowerShell 5.1 (64-bit recommended).
- The phone connected over USB, unlocked, and set to **MTP / File transfer** mode.
- Close File Explorer windows that are currently browsing the phone while the script runs.
- The storage root shown by WPD (for example `Mass storage`) must already exist. The script can optionally create folders below that root, but it cannot create a storage volume.

## Parameters

| Parameter | Required | Default | Description |
|---|---:|---|---|
| `-SourceFolder` | Yes | — | Windows source directory. |
| `-DestinationFolder` | Yes | — | WPD path on the phone, including the storage name. |
| `-DeviceName` | No | Auto-select if one device is connected | Exact WPD friendly name when multiple devices are connected. |
| `-ReportPath` | No | Timestamped CSV on the Desktop | Where to write the transfer report. |
| `-Recurse` | No | **Off** | Include files in source subfolders and preserve their relative directory structure on the phone. |
| `-CreateDestinationFolders` | No | **Off** | Create missing destination path components below the storage root and, with `-Recurse`, the source-relative subfolders required for files. |
| `-ExcludeFileNamePattern` | No | **None** | Exclude source files whose **filename** matches one or more PowerShell-style wildcard patterns. Patterns are matched against the filename, not the relative path. |

The two folder-related switches are independent. Both are off by default, keeping the conservative original behaviour.

## Basic usage

Copy only files directly inside the source folder. The destination folder must already exist:

```powershell
.\SFOS-WPD-Copy.ps1 `
  -SourceFolder "C:\Users\Me\Documents\ToPhone" `
  -DestinationFolder "Mass storage/Documents"
```

If only one WPD device is connected, it is selected automatically. If multiple devices are connected, the script asks you to select one. You can also specify it explicitly:

```powershell
.\SFOS-WPD-Copy.ps1 `
  -SourceFolder "D:\Photos\Selected" `
  -DestinationFolder "Mass storage/Pictures/Camera" `
  -DeviceName "Jolla Phone (2026)"
```

The first destination path component must match the storage name exposed by the device through WPD. Examples include `Mass storage`, `Internal storage`, or an SD-card name. Use `/` or `\` as path separators.

## Optional recursive copying

Enable `-Recurse` to copy files in all source subdirectories. The relative folder structure is preserved on the phone. With this switch alone, the matching destination subfolders must already exist:

```powershell
.\SFOS-WPD-Copy.ps1 `
  -SourceFolder "D:\Project" `
  -DestinationFolder "Mass storage/Documents/Project" `
  -Recurse
```

For example, `D:\Project\Specs\design.pdf` is copied to `Mass storage/Documents/Project/Specs/design.pdf`.

## Optional destination-folder creation

Enable `-CreateDestinationFolders` to create missing components below the storage root. Without `-Recurse`, this creates the destination path if needed, but only top-level source files are copied:

```powershell
.\SFOS-WPD-Copy.ps1 `
  -SourceFolder "D:\Project" `
  -DestinationFolder "Mass storage/Documents/Project" `
  -CreateDestinationFolders
```

Combine both switches to create the destination path and the source-relative subfolders as needed:

```powershell
.\SFOS-WPD-Copy.ps1 `
  -SourceFolder "D:\Project" `
  -DestinationFolder "Mass storage/Documents/Project" `
  -Recurse `
  -CreateDestinationFolders
```

The storage root itself (such as `Mass storage`) must already exist. Folder creation is deferred until the user types `COPY` at the confirmation prompt. If the operation is cancelled, no new folders or files are created. If folder creation is interrupted, rerunning the script is safe: existing folders are reused.


## Optional filename exclusions

Use `-ExcludeFileNamePattern` to omit selected filenames from the source inventory and copy plan. It accepts one or more PowerShell-style wildcard patterns. No files are excluded unless this parameter is supplied.

For example, to skip Windows-style duplicate names such as `photo - Copy.jpg` and `video - Copy.mp4`:

```powershell
.\SFOS-WPD-Copy.ps1 `
  -SourceFolder "D:\Photos" `
  -DestinationFolder "Mass storage/Pictures" `
  -Recurse `
  -ExcludeFileNamePattern '* - Copy.*'
```

Multiple patterns can be supplied as an array:

```powershell
-ExcludeFileNamePattern '* - Copy.*', '*.tmp', '*.bak'
```

Patterns are case-insensitive and apply to the filename only. Matching files are listed in the console summary and are not considered for transfer. This is an opt-in filter: the general-purpose script does not assume that filenames containing `- Copy` are unwanted.

## Copy behaviour and safety

- All file extensions are accepted; the script treats files as generic WPD files.
- Optional filename wildcard exclusions are available through `-ExcludeFileNamePattern`; by default no filenames are excluded.
- Without `-Recurse`, only files directly inside `SourceFolder` are considered.
- With `-Recurse`, subdirectories are traversed and relative paths are preserved.
- Reparse-point files and directories (for example junctions and symbolic links) are skipped to avoid following links outside the selected source tree.
- Empty source directories are not copied; only directories required to contain files are created.
- Existing files with the same name and the same device-reported size in the corresponding destination directory are skipped.
- Same-name files with a different or unavailable size are reported as conflicts and left untouched.
- Existing files are never overwritten. Nothing is deleted from the device.
- The transfer is performed one file at a time through a WPD data stream. A successful `Commit` is followed by destination inventory verification using the exact filename and reported size.
- The script can be rerun after interruption; matching files already present are skipped.
- The CSV report includes each source-relative path, file size, and processing status.
- Windows timestamps, ACLs, alternate data streams, and other NTFS-specific metadata are not preserved.
- Verification is based on the device-reported filename and size; it does not perform a full read-back SHA-256 comparison.
- If a same-name file exists with an unknown or different size, it is not overwritten or automatically repaired. Resolve the conflict manually before rerunning.

## If Windows blocks local scripts

In the same PowerShell window, run this first (it affects only that PowerShell process):

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
```

Then run the script.

## Compatibility notes

The WPD stream-transfer path was successfully used with a **Jolla Phone (2026)** running Sailfish OS over USB/MTP. A photo migration verified 669/669 transferred files and achieved 22.13 MiB/s average throughput (including per-file setup and commit).

The folder-creation path uses WPD properties-only folder objects (`WPD_CONTENT_TYPE_FOLDER` and `WPD_OBJECT_FORMAT_PROPERTIES_ONLY`). Although these are documented WPD mechanisms, the optional recursive and folder-creation paths have not yet been empirically validated across multiple SFOS devices or MTP implementations. Please test first with a small, non-critical source folder and share the device model, SFOS version, Windows version, and any error output.

Some MTP providers may expose different names, metadata, or capabilities. A provider that does not report folder content types or does not support creating properties-only folder objects may not work with the optional folder-creation feature.

## How it works

For files, the script creates a WPD object using `WPD_CONTENT_TYPE_GENERIC_FILE` and `WPD_OBJECT_FORMAT_UNSPECIFIED`, opens a WPD data stream with `IPortableDeviceContent::CreateObjectWithPropertiesAndData`, writes the source bytes using the device-recommended buffer size, and commits the stream.

When `-CreateDestinationFolders` is enabled, missing directories are created as properties-only WPD folder objects using `WPD_CONTENT_TYPE_FOLDER` and `WPD_OBJECT_FORMAT_PROPERTIES_ONLY` through `IPortableDeviceContent::CreateObjectWithPropertiesOnly`.

## Microsoft documentation

- [WPD content type: folder](https://learn.microsoft.com/en-us/windows/win32/wpd_sdk/wpd-content-type-folder)
- [WPD object format GUIDs](https://learn.microsoft.com/en-us/windows/win32/wpd_sdk/object-format-guids)
- [IPortableDeviceContent::CreateObjectWithPropertiesAndData](https://learn.microsoft.com/en-us/windows/win32/api/portabledeviceapi/nf-portabledeviceapi-iportabledevicecontent-createobjectwithpropertiesanddata)
- [IPortableDeviceContent::CreateObjectWithPropertiesOnly](https://learn.microsoft.com/en-us/windows/win32/api/portabledeviceapi/nf-portabledeviceapi-iportabledevicecontent-createobjectwithpropertiesonly)
