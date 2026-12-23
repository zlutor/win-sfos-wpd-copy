<#
.SYNOPSIS
  Copies files from a Windows folder to a Sailfish OS / WPD device over USB/MTP.

.DESCRIPTION
  Uses the Windows Portable Devices (WPD) API directly; no Developer Mode, SSH,
  SFTP, Explorer CopyHere, or third-party PowerShell module is required.

  By default, only files directly inside SourceFolder are copied and DestinationFolder
  must already exist. Optional switches enable recursive copying and creation of missing
  destination folders.

  Existing files with the same name and size are skipped. Same-name conflicts are never
  overwritten. Optional -ExcludeFileNamePattern wildcard filters can omit selected source
  filenames (for example '* - Copy.*'). The script is restartable: rerun after interruption.
  Files are transferred using WPD_CONTENT_TYPE_GENERIC_FILE and WPD_OBJECT_FORMAT_UNSPECIFIED.

.PARAMETER SourceFolder
  Windows directory containing files to upload.

.PARAMETER DestinationFolder
  WPD path on the device, relative to the device root and including the storage name.
  Example: 'Mass storage/Documents/Backup'. Use '/' or '\' as separators.

.PARAMETER DeviceName
  Optional exact WPD friendly name. If omitted, the only connected device is selected
  automatically; if multiple devices are connected, the script asks which one to use.

.PARAMETER ReportPath
  Optional CSV report path. Defaults to a timestamped report on the current user's Desktop.

.PARAMETER Recurse
  Include files in all source subdirectories and preserve the relative directory structure
  on the device. Off by default.

.PARAMETER CreateDestinationFolders
  Create missing destination path components below the device storage root, and (when
  Recurse is also used) missing source-relative subdirectories. Off by default. The storage
  root itself, such as 'Mass storage', must already exist on the device.

.PARAMETER ExcludeFileNamePattern
  Optional one or more PowerShell-style wildcard patterns matched against the filename only
  (not the relative path). Matching source files are excluded from the copy plan. Example:
  -ExcludeFileNamePattern '* - Copy.*','*.tmp'. No exclusions are applied by default.

.EXAMPLE
  .\SFOS-WPD-Copy.ps1 -SourceFolder 'C:\Users\Me\Documents\ToPhone' -DestinationFolder 'Mass storage/Documents'

.EXAMPLE
  .\SFOS-WPD-Copy.ps1 -SourceFolder 'D:\Project' -DestinationFolder 'Mass storage/Documents/Project' -Recurse -CreateDestinationFolders

.EXAMPLE
  .\SFOS-WPD-Copy.ps1 -SourceFolder 'D:\Photos' -DestinationFolder 'Mass storage/Pictures' -Recurse -ExcludeFileNamePattern '* - Copy.*'

.NOTES
  Requires Windows PowerShell 5.1 (64-bit recommended) and a WPD/MTP device connected by USB.
  Keep the phone unlocked and select MTP / File transfer mode. Close Explorer windows browsing
  the device. The WPD stream-transfer path was tested with a Jolla Phone (2026) over USB/MTP.
  Generic file transfer was exercised in the WPD implementation; recursive copying and folder
  creation still need community testing on additional SFOS devices and file types.
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$SourceFolder,

    [Parameter(Mandatory = $true, Position = 1)]
    [ValidateNotNullOrEmpty()]
    [string]$DestinationFolder,

    [Parameter(Mandatory = $false)]
    [string]$DeviceName = '',

    [Parameter(Mandatory = $false)]
    [string]$ReportPath = '',

    [Parameter(Mandatory = $false)]
    [switch]$Recurse,

    [Parameter(Mandatory = $false)]
    [switch]$CreateDestinationFolders,

    [Parameter(Mandatory = $false)]
    [string[]]$ExcludeFileNamePattern = @()
)

$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'This script requires Windows and the Windows Portable Devices (WPD) API.'
}
if (!(Test-Path -LiteralPath $SourceFolder -PathType Container)) {
    throw "SourceFolder does not exist or is not a directory: $SourceFolder"
}
$SourceFolder = (Resolve-Path -LiteralPath $SourceFolder).Path
if ([string]::IsNullOrWhiteSpace($DestinationFolder)) {
    throw 'DestinationFolder must be a WPD path such as Mass storage/Pictures/Camera.'
}
if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    $desktop = [Environment]::GetFolderPath('Desktop')
    $ReportPath = Join-Path $desktop ('SFOS_WPD_Copy_Report_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.csv')
}
$reportDirectory = Split-Path -Parent $ReportPath
if ($reportDirectory -and !(Test-Path -LiteralPath $reportDirectory -PathType Container)) {
    New-Item -ItemType Directory -Path $reportDirectory -Force | Out-Null
}

Write-Host ''
Write-Host 'SFOS folder copy via Windows Portable Devices (WPD)' -ForegroundColor Cyan
Write-Host "Source (Windows): $SourceFolder"
Write-Host "Destination (SFOS): $DestinationFolder"
Write-Host 'USB/MTP only. Keep the phone unlocked and connected.' -ForegroundColor Yellow
Write-Host 'Close File Explorer windows currently browsing the device.' -ForegroundColor Yellow
Write-Host ('Recursive source copy: ' + $(if ($Recurse) { 'ENABLED' } else { 'disabled (top-level files only)' })) -ForegroundColor Cyan
Write-Host ('Create destination folders: ' + $(if ($CreateDestinationFolders) { 'ENABLED' } else { 'disabled (destination must exist)' })) -ForegroundColor Cyan
if ($ExcludeFileNamePattern.Count -gt 0) {
    Write-Host ('Excluded filename pattern(s): ' + ($ExcludeFileNamePattern -join '; ')) -ForegroundColor Yellow
} else {
    Write-Host 'Excluded filename patterns: none' -ForegroundColor Cyan
}
Write-Host 'Existing files are never overwritten; no files are deleted.' -ForegroundColor Green
Write-Host ''

$code = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Diagnostics;
using System.Text.RegularExpressions;

namespace SfosWpdCopyTemplate
{
    [StructLayout(LayoutKind.Sequential)]
    public struct PROPERTYKEY
    {
        public Guid fmtid;
        public uint pid;
        public PROPERTYKEY(string guid, uint id) { fmtid = new Guid(guid); pid = id; }
    }

    [ComImport, Guid("A1567595-4C2F-4574-A6FA-ECEF917B9A40"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPortableDeviceManager
    {
        [PreserveSig] int GetDevices(IntPtr pPnPDeviceIDs, ref uint pcPnPDeviceIDs);
        [PreserveSig] int RefreshDeviceList();
        [PreserveSig] int GetDeviceFriendlyName([MarshalAs(UnmanagedType.LPWStr)] string id, [Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder name, ref uint cchName);
        [PreserveSig] int GetDeviceDescription([MarshalAs(UnmanagedType.LPWStr)] string id, [Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder name, ref uint cchName);
        [PreserveSig] int GetDeviceManufacturer([MarshalAs(UnmanagedType.LPWStr)] string id, [Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder name, ref uint cchName);
        [PreserveSig] int GetDeviceProperty([MarshalAs(UnmanagedType.LPWStr)] string id, [MarshalAs(UnmanagedType.LPWStr)] string propertyName, IntPtr data, ref uint cbData, ref uint type);
        [PreserveSig] int GetPrivateDevices(IntPtr pPnPDeviceIDs, ref uint pcPnPDeviceIDs);
    }

    [ComImport, Guid("625E2DF8-6392-4CF0-9AD1-3CFA5F17775C"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPortableDevice
    {
        [PreserveSig] int Open([MarshalAs(UnmanagedType.LPWStr)] string pnpDeviceId, IPortableDeviceValues clientInfo);
        [PreserveSig] int SendCommand(uint flags, IPortableDeviceValues parameters, out IPortableDeviceValues results);
        [PreserveSig] int Content(out IPortableDeviceContent content);
        [PreserveSig] int Capabilities(out IntPtr capabilities);
        [PreserveSig] int Cancel();
        [PreserveSig] int Close();
        [PreserveSig] int Advise(uint flags, IntPtr callback, IPortableDeviceValues parameters, out IntPtr cookie);
        [PreserveSig] int Unadvise([MarshalAs(UnmanagedType.LPWStr)] string cookie);
        [PreserveSig] int GetPnPDeviceID(out IntPtr pnpDeviceId);
    }

    [ComImport, Guid("6A96ED84-7C73-4480-9938-BF5AF477D426"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPortableDeviceContent
    {
        [PreserveSig] int EnumObjects(uint flags, [MarshalAs(UnmanagedType.LPWStr)] string parentId, IPortableDeviceValues filter, out IEnumPortableDeviceObjectIDs enumIds);
        [PreserveSig] int Properties(out IPortableDeviceProperties properties);
        [PreserveSig] int Transfer(out IntPtr resources);
        [PreserveSig] int CreateObjectWithPropertiesOnly(IPortableDeviceValues values, out IntPtr objectId);
        [PreserveSig] int CreateObjectWithPropertiesAndData(IPortableDeviceValues values, [MarshalAs(UnmanagedType.Interface)] out IStream dataStream, ref uint optimalWriteBufferSize, IntPtr cookie);
        [PreserveSig] int Delete(uint options, IntPtr objectIds, out IntPtr results);
        [PreserveSig] int GetObjectIDsFromPersistentUniqueIDs(IntPtr persistentIds, out IntPtr objectIds);
        [PreserveSig] int Cancel();
        [PreserveSig] int Move(IntPtr objectIds, [MarshalAs(UnmanagedType.LPWStr)] string destinationFolderId, out IntPtr results);
        [PreserveSig] int Copy(IntPtr objectIds, [MarshalAs(UnmanagedType.LPWStr)] string destinationFolderId, out IntPtr results);
    }

    [ComImport, Guid("10ECE955-CF41-4728-BFA0-41EEDF1BBF19"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IEnumPortableDeviceObjectIDs
    {
        [PreserveSig] int Next(uint count, IntPtr objectIds, out uint fetched);
        [PreserveSig] int Skip(uint count);
        [PreserveSig] int Reset();
        [PreserveSig] int Clone(out IEnumPortableDeviceObjectIDs clone);
        [PreserveSig] int Cancel();
    }

    [ComImport, Guid("7F6D695C-03DF-4439-A809-59266BEEE3A6"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPortableDeviceProperties
    {
        [PreserveSig] int GetSupportedProperties([MarshalAs(UnmanagedType.LPWStr)] string objectId, out IPortableDeviceKeyCollection keys);
        [PreserveSig] int GetPropertyAttributes([MarshalAs(UnmanagedType.LPWStr)] string objectId, ref PROPERTYKEY key, out IPortableDeviceValues attributes);
        [PreserveSig] int GetValues([MarshalAs(UnmanagedType.LPWStr)] string objectId, IPortableDeviceKeyCollection keys, out IPortableDeviceValues values);
        [PreserveSig] int SetValues([MarshalAs(UnmanagedType.LPWStr)] string objectId, IPortableDeviceValues values, out IPortableDeviceValues results);
        [PreserveSig] int Delete([MarshalAs(UnmanagedType.LPWStr)] string objectId, IPortableDeviceKeyCollection keys, out IPortableDeviceValues results);
        [PreserveSig] int Cancel();
    }

    [ComImport, Guid("DADA2357-E0AD-492E-98DB-DD61C53BA353"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPortableDeviceKeyCollection
    {
        [PreserveSig] int GetCount(out uint count);
        [PreserveSig] int GetAt(uint index, out PROPERTYKEY key);
        [PreserveSig] int Add(ref PROPERTYKEY key);
        [PreserveSig] int Clear();
        [PreserveSig] int RemoveAt(uint index);
    }

    [ComImport, Guid("6848F6F2-3155-4F86-B6F5-263EEEAB3143"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPortableDeviceValues
    {
        [PreserveSig] int GetCount(out uint count);
        [PreserveSig] int GetAt(uint index, ref PROPERTYKEY key, IntPtr value);
        [PreserveSig] int SetValue(ref PROPERTYKEY key, IntPtr value);
        [PreserveSig] int GetValue(ref PROPERTYKEY key, IntPtr value);
        [PreserveSig] int SetStringValue(ref PROPERTYKEY key, [MarshalAs(UnmanagedType.LPWStr)] string value);
        [PreserveSig] int GetStringValue(ref PROPERTYKEY key, out IntPtr value);
        [PreserveSig] int SetUnsignedIntegerValue(ref PROPERTYKEY key, uint value);
        [PreserveSig] int GetUnsignedIntegerValue(ref PROPERTYKEY key, out uint value);
        [PreserveSig] int SetSignedIntegerValue(ref PROPERTYKEY key, int value);
        [PreserveSig] int GetSignedIntegerValue(ref PROPERTYKEY key, out int value);
        [PreserveSig] int SetUnsignedLargeIntegerValue(ref PROPERTYKEY key, ulong value);
        [PreserveSig] int GetUnsignedLargeIntegerValue(ref PROPERTYKEY key, out ulong value);
        [PreserveSig] int SetSignedLargeIntegerValue(ref PROPERTYKEY key, long value);
        [PreserveSig] int GetSignedLargeIntegerValue(ref PROPERTYKEY key, out long value);
        [PreserveSig] int SetFloatValue(ref PROPERTYKEY key, float value);
        [PreserveSig] int GetFloatValue(ref PROPERTYKEY key, out float value);
        [PreserveSig] int SetErrorValue(ref PROPERTYKEY key, int value);
        [PreserveSig] int GetErrorValue(ref PROPERTYKEY key, out int value);
        [PreserveSig] int SetKeyValue(ref PROPERTYKEY key, ref PROPERTYKEY value);
        [PreserveSig] int GetKeyValue(ref PROPERTYKEY key, out PROPERTYKEY value);
        [PreserveSig] int SetBoolValue(ref PROPERTYKEY key, int value);
        [PreserveSig] int GetBoolValue(ref PROPERTYKEY key, out int value);
        [PreserveSig] int SetIUnknownValue(ref PROPERTYKEY key, IntPtr value);
        [PreserveSig] int GetIUnknownValue(ref PROPERTYKEY key, out IntPtr value);
        [PreserveSig] int SetGuidValue(ref PROPERTYKEY key, ref Guid value);
        [PreserveSig] int GetGuidValue(ref PROPERTYKEY key, out Guid value);
    }

    public class ChildInfo
    {
        public string Id;
        public string Name;
        public ulong Size;
        public bool SizeKnown;
        public Guid ContentType;
        public bool ContentTypeKnown;
        public string Diagnostic;
    }

    public class SourceFile
    {
        public string Path;
        public string Name;
        public string BaseName;
        public string RelativeDirectory;
        public string RelativePath;
        public long Length;
    }

    public static class Runner
    {
        private const uint STGC_DEFAULT = 0;
        private static readonly Guid ClsidManager = new Guid("0AF10CEC-2ECD-4B92-9581-34F6AE0637F3");
        private static readonly Guid ClsidDeviceFtm = new Guid("F7C0039A-4762-488A-B4B3-760EF9A1BA9B");
        private static readonly Guid ClsidValues = new Guid("0C15D503-D017-47CE-9016-7B3F978721CC");
        private static readonly Guid ClsidKeyCollection = new Guid("DE2D022D-2480-43BE-97F0-D1FA2CF98F4F");
        private static readonly PROPERTYKEY KeyObjectName = new PROPERTYKEY("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C", 4);
        private static readonly PROPERTYKEY KeyObjectSize = new PROPERTYKEY("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C", 11);
        private static readonly PROPERTYKEY KeyParentId = new PROPERTYKEY("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C", 3);
        private static readonly PROPERTYKEY KeyOriginalFileName = new PROPERTYKEY("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C", 12);
        private static readonly PROPERTYKEY KeyStorageDescription = new PROPERTYKEY("01A3057A-74D6-4E80-BEA7-DC4C212CE50A", 7);
        private static readonly PROPERTYKEY KeyClientName = new PROPERTYKEY("204D9F0C-2292-4080-9F42-40664E70F859", 2);
        private static readonly PROPERTYKEY KeyClientMajor = new PROPERTYKEY("204D9F0C-2292-4080-9F42-40664E70F859", 3);
        private static readonly PROPERTYKEY KeyClientMinor = new PROPERTYKEY("204D9F0C-2292-4080-9F42-40664E70F859", 4);
        private static readonly PROPERTYKEY KeyClientRevision = new PROPERTYKEY("204D9F0C-2292-4080-9F42-40664E70F859", 5);
        private static readonly PROPERTYKEY KeyClientQos = new PROPERTYKEY("204D9F0C-2292-4080-9F42-40664E70F859", 8);
        private static readonly PROPERTYKEY KeyContentType = new PROPERTYKEY("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C", 7);
        private static readonly PROPERTYKEY KeyFormat = new PROPERTYKEY("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C", 6);
        private static readonly PROPERTYKEY KeySize = new PROPERTYKEY("EF6B490D-5CD8-437A-AFFC-DA8B60EE4A3C", 11);
        private static readonly Guid ContentTypeGenericFile = new Guid("0085E0A6-8D34-45D7-BC5C-447E59C73D48");
        private static readonly Guid ContentTypeFolder = new Guid("27E2E392-A111-48E0-AB0C-E17705A05F85");
        private static readonly Guid FormatUnspecified = new Guid("30000000-AE6C-4804-98BA-C57B46965FE7");
        private static readonly Guid FormatPropertiesOnly = new Guid("30010000-AE6C-4804-98BA-C57B46965FE7");

        private static void Check(int hr, string operation)
        {
            if (hr < 0) throw new COMException(operation + " failed (HRESULT 0x" + hr.ToString("X8") + ")", hr);
        }

        private static T CreateCom<T>(Guid clsid)
        {
            Type t = Type.GetTypeFromCLSID(clsid, true);
            return (T)Activator.CreateInstance(t);
        }

        private static string GetFriendlyName(IPortableDeviceManager manager, string pnp)
        {
            StringBuilder sb = new StringBuilder(1024);
            uint chars = (uint)sb.Capacity;
            int hr = manager.GetDeviceFriendlyName(pnp, sb, ref chars);
            if (hr < 0) return "";
            return sb.ToString();
        }

        private static List<string> GetPnpIds(IPortableDeviceManager manager)
        {
            uint count = 0;
            Check(manager.GetDevices(IntPtr.Zero, ref count), "IPortableDeviceManager.GetDevices(count)");
            List<string> ids = new List<string>();
            if (count == 0) return ids;
            IntPtr array = Marshal.AllocCoTaskMem(IntPtr.Size * (int)count);
            try
            {
                for (int i = 0; i < count; i++) Marshal.WriteIntPtr(array, i * IntPtr.Size, IntPtr.Zero);
                Check(manager.GetDevices(array, ref count), "IPortableDeviceManager.GetDevices(list)");
                for (int i = 0; i < count; i++)
                {
                    IntPtr p = Marshal.ReadIntPtr(array, i * IntPtr.Size);
                    if (p != IntPtr.Zero)
                    {
                        ids.Add(Marshal.PtrToStringUni(p));
                        Marshal.FreeCoTaskMem(p);
                    }
                }
            }
            finally { Marshal.FreeCoTaskMem(array); }
            return ids;
        }

        private static IPortableDeviceKeyCollection BuildReadKeys()
        {
            IPortableDeviceKeyCollection keys = CreateCom<IPortableDeviceKeyCollection>(ClsidKeyCollection);
            PROPERTYKEY k1 = KeyObjectName;
            PROPERTYKEY k2 = KeyObjectSize;
            PROPERTYKEY k3 = KeyOriginalFileName;
            PROPERTYKEY k4 = KeyStorageDescription;
            PROPERTYKEY k5 = KeyContentType;
            Check(keys.Add(ref k1), "Add WPD_OBJECT_NAME key");
            Check(keys.Add(ref k2), "Add WPD_OBJECT_SIZE key");
            Check(keys.Add(ref k3), "Add WPD_OBJECT_ORIGINAL_FILE_NAME key");
            Check(keys.Add(ref k4), "Add WPD_STORAGE_DESCRIPTION key");
            Check(keys.Add(ref k5), "Add WPD_OBJECT_CONTENT_TYPE key");
            return keys;
        }

        private static string TryGetString(IPortableDeviceValues vals, PROPERTYKEY key, out int resultHr)
        {
            IntPtr valuePtr = IntPtr.Zero;
            resultHr = vals.GetStringValue(ref key, out valuePtr);
            if (resultHr < 0 || valuePtr == IntPtr.Zero) return null;
            try { return Marshal.PtrToStringUni(valuePtr); }
            finally { Marshal.FreeCoTaskMem(valuePtr); }
        }

        private static ChildInfo ReadChild(IPortableDeviceProperties props, IPortableDeviceKeyCollection keys, string id)
        {
            IPortableDeviceValues vals = null;
            try
            {
                Check(props.GetValues(id, keys, out vals), "GetValues(" + id + ")");
                int objectNameHr, originalNameHr, storageDescriptionHr = 0;
                string originalName = TryGetString(vals, KeyOriginalFileName, out originalNameHr);
                string objectName = TryGetString(vals, KeyObjectName, out objectNameHr);
                string name = !String.IsNullOrWhiteSpace(originalName) ? originalName : objectName;
                if (String.IsNullOrWhiteSpace(name)) name = TryGetString(vals, KeyStorageDescription, out storageDescriptionHr);
                if (String.IsNullOrWhiteSpace(name)) name = "(unnamed object)";

                ulong size = 0;
                PROPERTYKEY sizeKey = KeyObjectSize;
                int sizeHr = vals.GetUnsignedLargeIntegerValue(ref sizeKey, out size);
                bool sizeKnown = sizeHr >= 0;
                if (!sizeKnown) size = 0;

                Guid contentType = Guid.Empty;
                PROPERTYKEY contentTypeKey = KeyContentType;
                int contentTypeHr = vals.GetGuidValue(ref contentTypeKey, out contentType);
                bool contentTypeKnown = contentTypeHr >= 0;

                string diagnostic = name == "(unnamed object)"
                    ? "GetStringValue HRESULTs: ObjectName=0x" + objectNameHr.ToString("X8") +
                      ", OriginalFileName=0x" + originalNameHr.ToString("X8") +
                      ", StorageDescription=0x" + storageDescriptionHr.ToString("X8")
                    : null;
                return new ChildInfo { Id = id, Name = name, Size = size, SizeKnown = sizeKnown,
                    ContentType = contentType, ContentTypeKnown = contentTypeKnown, Diagnostic = diagnostic };
            }
            finally { if (vals != null && Marshal.IsComObject(vals)) Marshal.ReleaseComObject(vals); }
        }

        private static List<ChildInfo> GetChildren(IPortableDeviceContent content, IPortableDeviceProperties props,
            IPortableDeviceKeyCollection keys, string parentId)
        {
            IEnumPortableDeviceObjectIDs en = null;
            List<ChildInfo> result = new List<ChildInfo>();
            Check(content.EnumObjects(0, parentId, null, out en), "EnumObjects(" + parentId + ")");
            try
            {
                while (true)
                {
                    IntPtr slot = Marshal.AllocCoTaskMem(IntPtr.Size);
                    uint fetched = 0;
                    try
                    {
                        Marshal.WriteIntPtr(slot, IntPtr.Zero);
                        int hr = en.Next(1, slot, out fetched);
                        if (hr < 0) Check(hr, "IEnumPortableDeviceObjectIDs.Next");
                        if (fetched == 0) break;
                        IntPtr idPtr = Marshal.ReadIntPtr(slot);
                        if (idPtr == IntPtr.Zero) continue;
                        string id = Marshal.PtrToStringUni(idPtr);
                        Marshal.FreeCoTaskMem(idPtr);
                        result.Add(ReadChild(props, keys, id));
                    }
                    finally { Marshal.FreeCoTaskMem(slot); }
                }
            }
            finally { if (en != null && Marshal.IsComObject(en)) Marshal.ReleaseComObject(en); }
            return result;
        }

        private static void RejectUnnamedChildren(List<ChildInfo> children, string context)
        {
            foreach (ChildInfo child in children)
                if (String.IsNullOrWhiteSpace(child.Name) || child.Name == "(unnamed object)")
                    throw new InvalidOperationException("WPD returned an unnamed object while examining " + context + ". Refusing to guess and risk a name collision.");
        }

        private static ChildInfo FindUniqueNamedChild(List<ChildInfo> children, string name, string context)
        {
            ChildInfo found = null;
            foreach (ChildInfo child in children)
            {
                if (String.IsNullOrWhiteSpace(child.Name) || child.Name == "(unnamed object)")
                    throw new InvalidOperationException("WPD returned an unnamed object while examining " + context + ". Refusing to guess and risk a name collision.");
                if (String.Equals(child.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    if (found != null) throw new InvalidOperationException("More than one object named '" + name + "' exists in " + context + ". Refusing to choose one.");
                    found = child;
                }
            }
            return found;
        }

        private static bool IsFolder(ChildInfo child)
        {
            return child != null && child.ContentTypeKnown && child.ContentType == ContentTypeFolder;
        }

        private static Dictionary<string, List<ChildInfo>> BuildNameIndex(List<ChildInfo> children, string context)
        {
            Dictionary<string, List<ChildInfo>> result = new Dictionary<string, List<ChildInfo>>(StringComparer.OrdinalIgnoreCase);
            foreach (ChildInfo child in children)
            {
                if (String.IsNullOrWhiteSpace(child.Name) || child.Name == "(unnamed object)")
                    throw new InvalidOperationException("WPD returned an unnamed object in " + context + ". Refusing to copy because file conflicts cannot be checked safely.");
                List<ChildInfo> list;
                if (!result.TryGetValue(child.Name, out list)) { list = new List<ChildInfo>(); result.Add(child.Name, list); }
                list.Add(child);
            }
            return result;
        }

        private static string[] SplitWpdPath(string path, string parameterName)
        {
            string[] parts = path.Split(new char[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0) throw new ArgumentException(parameterName + " must be a WPD path, including the storage name.");
            foreach (string part in parts)
                if (part == "." || part == "..") throw new ArgumentException(parameterName + " must not contain '.' or '..' path segments.");
            return parts;
        }

        // Resolve an existing destination. When allowMissing is true, a missing path component
        // below the storage root returns null instead of creating anything.
        private static string ResolveDestinationFolder(IPortableDeviceContent content, IPortableDeviceProperties props,
            IPortableDeviceKeyCollection keys, string destinationPath, bool allowMissing)
        {
            string[] parts = SplitWpdPath(destinationPath, "DestinationFolder");
            List<ChildInfo> rootChildren = GetChildren(content, props, keys, "DEVICE");
            ChildInfo storage = FindUniqueNamedChild(rootChildren, parts[0], "device root");
            if (storage == null)
                throw new InvalidOperationException("Storage root '" + parts[0] + "' was not found. The storage root must already exist on the device and cannot be created by this script.");

            string parentId = storage.Id;
            for (int i = 1; i < parts.Length; i++)
            {
                List<ChildInfo> children = GetChildren(content, props, keys, parentId);
                ChildInfo child = FindUniqueNamedChild(children, parts[i], "destination path '" + parts[i] + "'");
                if (child == null)
                {
                    if (allowMissing) return null;
                    throw new InvalidOperationException("Destination folder segment not found: '" + parts[i] + "'. Use -CreateDestinationFolders to create missing folders.");
                }
                if (!IsFolder(child)) throw new InvalidOperationException("Destination path segment '" + parts[i] + "' exists but WPD does not identify it as a folder.");
                parentId = child.Id;
            }
            return parentId;
        }

        private static string ResolveRelativeFolder(IPortableDeviceContent content, IPortableDeviceProperties props,
            IPortableDeviceKeyCollection keys, string baseFolderId, string relativeDirectory, bool allowMissing)
        {
            if (String.IsNullOrEmpty(relativeDirectory)) return baseFolderId;
            if (baseFolderId == null) return null;
            string[] parts = relativeDirectory.Split(new char[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
            string parentId = baseFolderId;
            for (int i = 0; i < parts.Length; i++)
            {
                if (parts[i] == "." || parts[i] == "..") throw new ArgumentException("Source-relative path contains an invalid directory segment.");
                List<ChildInfo> children = GetChildren(content, props, keys, parentId);
                ChildInfo child = FindUniqueNamedChild(children, parts[i], "source-relative destination folder '" + parts[i] + "'");
                if (child == null)
                {
                    if (allowMissing) return null;
                    throw new InvalidOperationException("Required destination subfolder '" + relativeDirectory + "' does not exist. Use -CreateDestinationFolders to create it.");
                }
                if (!IsFolder(child)) throw new InvalidOperationException("Destination path component '" + parts[i] + "' exists but is not a WPD folder.");
                parentId = child.Id;
            }
            return parentId;
        }

        private static string CreateFolder(IPortableDeviceContent content, IPortableDeviceProperties props,
            IPortableDeviceKeyCollection keys, string parentId, string folderName)
        {
            IPortableDeviceValues values = null;
            IntPtr objectIdPtr = IntPtr.Zero;
            try
            {
                values = CreateCom<IPortableDeviceValues>(ClsidValues);
                PROPERTYKEY k = KeyParentId; Check(values.SetStringValue(ref k, parentId), "Set new-folder parent ID");
                k = KeyObjectName; Check(values.SetStringValue(ref k, folderName), "Set new-folder name");
                k = KeyContentType; Guid folderType = ContentTypeFolder; Check(values.SetGuidValue(ref k, ref folderType), "Set folder content type");
                k = KeyFormat; Guid propertiesOnly = FormatPropertiesOnly; Check(values.SetGuidValue(ref k, ref propertiesOnly), "Set properties-only folder format");
                Check(content.CreateObjectWithPropertiesOnly(values, out objectIdPtr), "CreateObjectWithPropertiesOnly(" + folderName + ")");

                if (objectIdPtr != IntPtr.Zero)
                {
                    string createdId = Marshal.PtrToStringUni(objectIdPtr);
                    if (!String.IsNullOrWhiteSpace(createdId)) return createdId;
                }

                List<ChildInfo> refreshed = GetChildren(content, props, keys, parentId);
                ChildInfo created = FindUniqueNamedChild(refreshed, folderName, "parent folder after creating '" + folderName + "'");
                if (created == null || !IsFolder(created))
                    throw new InvalidOperationException("WPD reported folder creation success, but the new folder could not be verified: " + folderName);
                return created.Id;
            }
            finally
            {
                if (objectIdPtr != IntPtr.Zero) Marshal.FreeCoTaskMem(objectIdPtr);
                if (values != null && Marshal.IsComObject(values)) Marshal.ReleaseComObject(values);
            }
        }

        private static string EnsureDestinationFolder(IPortableDeviceContent content, IPortableDeviceProperties props,
            IPortableDeviceKeyCollection keys, string destinationPath)
        {
            string[] parts = SplitWpdPath(destinationPath, "DestinationFolder");
            List<ChildInfo> rootChildren = GetChildren(content, props, keys, "DEVICE");
            ChildInfo storage = FindUniqueNamedChild(rootChildren, parts[0], "device root");
            if (storage == null)
                throw new InvalidOperationException("Storage root '" + parts[0] + "' was not found. The storage root itself cannot be created.");
            string parentId = storage.Id;
            for (int i = 1; i < parts.Length; i++)
            {
                List<ChildInfo> children = GetChildren(content, props, keys, parentId);
                ChildInfo child = FindUniqueNamedChild(children, parts[i], "destination path '" + parts[i] + "'");
                if (child == null)
                {
                    Console.WriteLine("  Creating destination folder: " + String.Join("/", parts, 1, i));
                    parentId = CreateFolder(content, props, keys, parentId, parts[i]);
                }
                else
                {
                    if (!IsFolder(child)) throw new InvalidOperationException("Cannot create destination path: '" + parts[i] + "' already exists but is not a folder.");
                    parentId = child.Id;
                }
            }
            return parentId;
        }

        private static string EnsureRelativeFolder(IPortableDeviceContent content, IPortableDeviceProperties props,
            IPortableDeviceKeyCollection keys, string baseFolderId, string relativeDirectory)
        {
            if (String.IsNullOrEmpty(relativeDirectory)) return baseFolderId;
            string[] parts = relativeDirectory.Split(new char[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
            string parentId = baseFolderId;
            string accumulated = "";
            for (int i = 0; i < parts.Length; i++)
            {
                if (parts[i] == "." || parts[i] == "..") throw new ArgumentException("Source-relative path contains an invalid directory segment.");
                accumulated = accumulated.Length == 0 ? parts[i] : accumulated + "/" + parts[i];
                List<ChildInfo> children = GetChildren(content, props, keys, parentId);
                ChildInfo child = FindUniqueNamedChild(children, parts[i], "source-relative destination folder '" + accumulated + "'");
                if (child == null)
                {
                    Console.WriteLine("  Creating source subfolder: " + accumulated);
                    parentId = CreateFolder(content, props, keys, parentId, parts[i]);
                }
                else
                {
                    if (!IsFolder(child)) throw new InvalidOperationException("Cannot create source subfolder: '" + accumulated + "' already exists but is not a folder.");
                    parentId = child.Id;
                }
            }
            return parentId;
        }

        private static bool MatchesExcludePattern(string fileName, string[] patterns)
        {
            if (patterns == null || patterns.Length == 0) return false;
            foreach (string rawPattern in patterns)
            {
                if (String.IsNullOrWhiteSpace(rawPattern)) continue;
                string pattern = rawPattern.Trim();
                string regex = "^" + Regex.Escape(pattern).Replace("\\*", ".*").Replace("\\?", ".") + "$";
                if (Regex.IsMatch(fileName, regex, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                    return true;
            }
            return false;
        }

        private static List<SourceFile> EnumerateSourceFiles(string sourceFolder, bool recurse,
            string[] excludeFileNamePatterns, out int discoveredSubfolders,
            out int skippedReparsePoints, out List<string> excludedFiles)
        {
            string root = Path.GetFullPath(sourceFolder);
            string rootPrefix = root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            if (String.Equals(root, Path.GetPathRoot(root), StringComparison.OrdinalIgnoreCase)) rootPrefix = root;
            Stack<string> pending = new Stack<string>();
            List<SourceFile> files = new List<SourceFile>();
            discoveredSubfolders = 0;
            skippedReparsePoints = 0;
            excludedFiles = new List<string>();
            pending.Push(root);

            while (pending.Count > 0)
            {
                string current = pending.Pop();
                string[] paths = Directory.GetFiles(current, "*", SearchOption.TopDirectoryOnly);
                Array.Sort(paths, StringComparer.OrdinalIgnoreCase);
                foreach (string path in paths)
                {
                    FileInfo info = new FileInfo(path);
                    if ((info.Attributes & FileAttributes.ReparsePoint) != 0)
                    {
                        skippedReparsePoints++;
                        Console.WriteLine("Skipping reparse-point file: " + path);
                        continue;
                    }
                    string relative = path.Substring(rootPrefix.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    string relDir = Path.GetDirectoryName(relative);
                    if (String.IsNullOrEmpty(relDir) || relDir == ".") relDir = "";
                    else relDir = relDir.Replace(Path.AltDirectorySeparatorChar, Path.DirectorySeparatorChar).Replace('/', '\\');
                    string fileName = Path.GetFileName(path);
                    string relativePath = relDir.Length == 0 ? fileName : relDir + "\\" + fileName;
                    if (MatchesExcludePattern(fileName, excludeFileNamePatterns))
                    {
                        excludedFiles.Add(relativePath);
                        continue;
                    }
                    files.Add(new SourceFile { Path = path, Name = fileName,
                        BaseName = Path.GetFileNameWithoutExtension(fileName),
                        RelativeDirectory = relDir, RelativePath = relativePath, Length = info.Length });
                }

                if (recurse)
                {
                    string[] dirs = Directory.GetDirectories(current, "*", SearchOption.TopDirectoryOnly);
                    Array.Sort(dirs, StringComparer.OrdinalIgnoreCase);
                    for (int i = dirs.Length - 1; i >= 0; i--)
                    {
                        string dir = dirs[i];
                        FileAttributes attrs = File.GetAttributes(dir);
                        if ((attrs & FileAttributes.ReparsePoint) != 0)
                        {
                            skippedReparsePoints++;
                            Console.WriteLine("Skipping reparse-point directory: " + dir);
                            continue;
                        }
                        discoveredSubfolders++;
                        pending.Push(dir);
                    }
                }
            }

            files.Sort(delegate(SourceFile a, SourceFile b) { return StringComparer.OrdinalIgnoreCase.Compare(a.RelativePath, b.RelativePath); });
            return files;
        }

        private static long UploadFile(IPortableDeviceContent content, string targetFolderId, SourceFile file)
        {
            IPortableDeviceValues objectValues = null;
            IStream destStream = null;
            bool committed = false;
            IntPtr writtenPtr = IntPtr.Zero;
            Stopwatch sw = Stopwatch.StartNew();
            try
            {
                objectValues = CreateCom<IPortableDeviceValues>(ClsidValues);
                PROPERTYKEY k = KeyParentId; Check(objectValues.SetStringValue(ref k, targetFolderId), "Set parent object ID");
                k = KeySize; Check(objectValues.SetUnsignedLargeIntegerValue(ref k, (ulong)file.Length), "Set object size");
                k = KeyOriginalFileName; Check(objectValues.SetStringValue(ref k, file.Name), "Set original filename");
                k = KeyObjectName; Check(objectValues.SetStringValue(ref k, file.Name), "Set object name");
                k = KeyContentType; Guid genericType = ContentTypeGenericFile; Check(objectValues.SetGuidValue(ref k, ref genericType), "Set generic-file content type");
                k = KeyFormat; Guid unspecifiedFormat = FormatUnspecified; Check(objectValues.SetGuidValue(ref k, ref unspecifiedFormat), "Set unspecified object format");

                uint optimal = 0;
                Check(content.CreateObjectWithPropertiesAndData(objectValues, out destStream, ref optimal, IntPtr.Zero), "CreateObjectWithPropertiesAndData(" + file.RelativePath + ")");
                if (optimal < 16384) optimal = 256 * 1024;
                if (optimal > 4 * 1024 * 1024) optimal = 4 * 1024 * 1024;

                long totalWritten = 0;
                long lastProgress = 0;
                byte[] buffer = new byte[(int)optimal];
                writtenPtr = Marshal.AllocCoTaskMem(sizeof(int));
                using (FileStream fs = new FileStream(file.Path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    int read;
                    while ((read = fs.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        Marshal.WriteInt32(writtenPtr, 0);
                        destStream.Write(buffer, read, writtenPtr);
                        int written = Marshal.ReadInt32(writtenPtr);
                        if (written != read) throw new IOException("WPD stream accepted " + written + " of " + read + " bytes for " + file.RelativePath + ".");
                        totalWritten += written;
                        if (totalWritten - lastProgress >= 16L * 1024L * 1024L || totalWritten == file.Length)
                        {
                            Console.WriteLine("    {0:N1}/{1:N1} MiB ({2:P0}) written", totalWritten / 1048576.0,
                                file.Length / 1048576.0, file.Length == 0 ? 1.0 : (double)totalWritten / file.Length);
                            lastProgress = totalWritten;
                        }
                    }
                }
                if (totalWritten != file.Length)
                    throw new IOException("Source stream ended early for " + file.RelativePath + ": expected " + file.Length + ", wrote " + totalWritten + ".");
                destStream.Commit((int)STGC_DEFAULT);
                committed = true;
                sw.Stop();
                return sw.ElapsedMilliseconds;
            }
            finally
            {
                if (writtenPtr != IntPtr.Zero) Marshal.FreeCoTaskMem(writtenPtr);
                if (destStream != null)
                {
                    if (!committed) { try { destStream.Revert(); } catch { } }
                    if (Marshal.IsComObject(destStream)) Marshal.ReleaseComObject(destStream);
                }
                if (objectValues != null && Marshal.IsComObject(objectValues)) Marshal.ReleaseComObject(objectValues);
            }
        }

        private static string Csv(string value) { return "\"" + (value ?? "").Replace("\"", "\"\"") + "\""; }

        private static void WriteReport(string reportPath, List<SourceFile> sourceFiles,
            HashSet<string> alreadyKeys, HashSet<string> conflictKeys,
            HashSet<string> transferredKeys, HashSet<string> verifiedKeys,
            HashSet<string> failedKeys)
        {
            using (StreamWriter sw = new StreamWriter(reportPath, false, new UTF8Encoding(true)))
            {
                sw.WriteLine("RelativePath,File,SizeBytes,Status");
                foreach (SourceFile sf in sourceFiles)
                {
                    string status = "NotProcessed";
                    if (verifiedKeys.Contains(sf.RelativePath)) status = "TransferredAndVerified_Size";
                    else if (transferredKeys.Contains(sf.RelativePath)) status = "Committed_VerificationNotConfirmed";
                    else if (alreadyKeys.Contains(sf.RelativePath)) status = "AlreadyPresent_SameSize";
                    else if (conflictKeys.Contains(sf.RelativePath)) status = "Skipped_NameExistsDifferentOrUnknownSize";
                    else if (failedKeys.Contains(sf.RelativePath)) status = "Failed";
                    sw.WriteLine(Csv(sf.RelativePath) + "," + Csv(sf.Name) + "," + sf.Length.ToString() + "," + status);
                }
            }
        }

        public static void Run(string sourceFolder, string destinationFolder, string requestedDeviceName,
            string reportPath, bool recurse, bool createDestinationFolders, string[] excludeFileNamePatterns)
        {
            IPortableDeviceManager manager = null;
            IPortableDevice device = null;
            IPortableDeviceValues clientInfo = null;
            IPortableDeviceContent content = null;
            IPortableDeviceProperties props = null;
            IPortableDeviceKeyCollection keys = null;
            bool opened = false;

            List<SourceFile> sourceFiles = new List<SourceFile>();
            HashSet<string> alreadyKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> conflictKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> transferredKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> verifiedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> failedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                sourceFolder = Path.GetFullPath(sourceFolder);
                if (!Directory.Exists(sourceFolder)) throw new DirectoryNotFoundException("Source folder not found: " + sourceFolder);
                int discoveredSubfolders, skippedReparsePoints;
                List<string> excludedFiles;
                sourceFiles = EnumerateSourceFiles(sourceFolder, recurse, excludeFileNamePatterns,
                    out discoveredSubfolders, out skippedReparsePoints, out excludedFiles);
                if (sourceFiles.Count == 0) throw new InvalidOperationException("No files found " + (recurse ? "in source folder tree: " : "directly inside source folder: ") + sourceFolder);

                manager = CreateCom<IPortableDeviceManager>(ClsidManager);
                List<string> pnpIds = GetPnpIds(manager);
                if (pnpIds.Count == 0) throw new InvalidOperationException("No WPD portable devices detected. Connect the SFOS phone by USB and select MTP/File transfer mode.");

                List<string> friendlyNames = new List<string>();
                Console.WriteLine("Detected portable devices:");
                for (int i = 0; i < pnpIds.Count; i++)
                {
                    string friendly = GetFriendlyName(manager, pnpIds[i]);
                    if (String.IsNullOrWhiteSpace(friendly)) friendly = "(name unavailable)";
                    friendlyNames.Add(friendly);
                    Console.WriteLine("  [{0}] {1}", i + 1, friendly);
                }

                int selectedIndex = -1;
                if (!String.IsNullOrWhiteSpace(requestedDeviceName))
                {
                    for (int i = 0; i < friendlyNames.Count; i++)
                        if (String.Equals(friendlyNames[i], requestedDeviceName, StringComparison.OrdinalIgnoreCase))
                        {
                            if (selectedIndex >= 0) throw new InvalidOperationException("More than one WPD device has the requested friendly name. Disconnect the other device or select by disconnecting it.");
                            selectedIndex = i;
                        }
                    if (selectedIndex < 0) throw new InvalidOperationException("Device not found by friendly name: " + requestedDeviceName);
                }
                else if (pnpIds.Count == 1) selectedIndex = 0;
                else
                {
                    Console.Write("Select the target device number: ");
                    int choice;
                    if (!Int32.TryParse(Console.ReadLine(), out choice) || choice < 1 || choice > pnpIds.Count)
                        throw new InvalidOperationException("Invalid device selection.");
                    selectedIndex = choice - 1;
                }

                Console.WriteLine("Selected device: " + friendlyNames[selectedIndex]);
                clientInfo = CreateCom<IPortableDeviceValues>(ClsidValues);
                PROPERTYKEY ck = KeyClientName; Check(clientInfo.SetStringValue(ref ck, "SFOS WPD Folder Copy"), "Set client name");
                ck = KeyClientMajor; Check(clientInfo.SetUnsignedIntegerValue(ref ck, 1), "Set client major version");
                ck = KeyClientMinor; Check(clientInfo.SetUnsignedIntegerValue(ref ck, 1), "Set client minor version");
                ck = KeyClientRevision; Check(clientInfo.SetUnsignedIntegerValue(ref ck, 0), "Set client revision");
                ck = KeyClientQos; Check(clientInfo.SetUnsignedIntegerValue(ref ck, 2), "Set security impersonation QoS");

                device = CreateCom<IPortableDevice>(ClsidDeviceFtm);
                Check(device.Open(pnpIds[selectedIndex], clientInfo), "IPortableDevice.Open");
                opened = true;
                Check(device.Content(out content), "IPortableDevice.Content");
                Check(content.Properties(out props), "IPortableDeviceContent.Properties");
                keys = BuildReadKeys();

                Console.WriteLine("\nResolving SFOS destination path through WPD...");
                string baseTargetId = ResolveDestinationFolder(content, props, keys, destinationFolder, createDestinationFolders);
                if (baseTargetId == null)
                    Console.WriteLine("Destination base folder does not exist yet; it will be created after COPY confirmation.");
                else
                    Console.WriteLine("Destination base folder exists: " + destinationFolder.Replace('\\', '/'));

                // Build one WPD inventory per source-relative target folder.
                List<string> relativeDirectories = new List<string>();
                HashSet<string> seenDirectories = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (SourceFile sf in sourceFiles)
                    if (seenDirectories.Add(sf.RelativeDirectory ?? "")) relativeDirectories.Add(sf.RelativeDirectory ?? "");
                relativeDirectories.Sort(StringComparer.OrdinalIgnoreCase);

                Dictionary<string, string> targetFolderIds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                Dictionary<string, Dictionary<string, List<ChildInfo>>> targetIndexes = new Dictionary<string, Dictionary<string, List<ChildInfo>>>(StringComparer.OrdinalIgnoreCase);
                HashSet<string> foldersMissing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                targetFolderIds[""] = baseTargetId;

                foreach (string relDir in relativeDirectories)
                {
                    string folderId;
                    if (relDir.Length == 0) folderId = baseTargetId;
                    else if (baseTargetId == null) folderId = null;
                    else folderId = ResolveRelativeFolder(content, props, keys, baseTargetId, relDir, createDestinationFolders);

                    targetFolderIds[relDir] = folderId;
                    if (folderId == null)
                    {
                        foldersMissing.Add(relDir);
                        targetIndexes[relDir] = null;
                    }
                    else
                    {
                        List<ChildInfo> children = GetChildren(content, props, keys, folderId);
                        targetIndexes[relDir] = BuildNameIndex(children, "destination folder '" + destinationFolder + (relDir.Length == 0 ? "" : "/" + relDir) + "'");
                    }
                }

                long missingBytes = 0;
                List<SourceFile> missing = new List<SourceFile>();
                foreach (SourceFile sf in sourceFiles)
                {
                    Dictionary<string, List<ChildInfo>> index = targetIndexes[sf.RelativeDirectory ?? ""];
                    List<ChildInfo> matches = null;
                    if (index != null) index.TryGetValue(sf.Name, out matches);
                    bool exact = false;
                    if (matches != null)
                        foreach (ChildInfo child in matches)
                            if (child.SizeKnown && child.Size == (ulong)sf.Length) { exact = true; break; }
                    if (exact) alreadyKeys.Add(sf.RelativePath);
                    else if (matches != null && matches.Count > 0) conflictKeys.Add(sf.RelativePath);
                    else { missing.Add(sf); missingBytes += sf.Length; }
                }

                Console.WriteLine("\n================ COPY PLAN ================");
                Console.WriteLine("Source folder:                          " + sourceFolder);
                Console.WriteLine("Target SFOS folder:                     " + destinationFolder.Replace('\\', '/'));
                Console.WriteLine("Recursive source copy:                  " + (recurse ? "ENABLED" : "disabled"));
                Console.WriteLine("Create destination folders:             " + (createDestinationFolders ? "ENABLED" : "disabled"));
                Console.WriteLine("Source files scanned before exclusions:  " + (sourceFiles.Count + excludedFiles.Count));
                Console.WriteLine("Source files included after exclusions: " + sourceFiles.Count);
                Console.WriteLine("Excluded by filename pattern:           " + excludedFiles.Count);
                if (excludedFiles.Count > 0)
                {
                    foreach (string excluded in excludedFiles)
                        Console.WriteLine("  Excluded: " + excluded);
                }
                Console.WriteLine("Already present (same name + size):     " + alreadyKeys.Count);
                Console.WriteLine("Missing; ready to copy:                 " + missing.Count);
                Console.WriteLine("Name conflicts (different/unknown size): " + conflictKeys.Count);
                Console.WriteLine("Destination subfolders to create:       " + foldersMissing.Count);
                Console.WriteLine("Source subfolders discovered:           " + discoveredSubfolders);
                Console.WriteLine("Reparse points skipped:                 " + skippedReparsePoints);
                Console.WriteLine("Data to transfer:                       " + (missingBytes / 1048576.0).ToString("N1") + " MiB");

                if (missing.Count > 0)
                {
                    Console.WriteLine("\nMissing source files (showing up to 30):");
                    int shown = Math.Min(30, missing.Count);
                    for (int i = 0; i < shown; i++)
                        Console.WriteLine("  " + missing[i].RelativePath + " (" + missing[i].Length.ToString("N0") + " bytes)");
                    if (missing.Count > shown)
                        Console.WriteLine("  ... and " + (missing.Count - shown) + " more; see the CSV report.");
                }

                if (conflictKeys.Count > 0)
                {
                    Console.WriteLine("\nFiles skipped because the same relative path/name exists with a different or unavailable size:");
                    foreach (SourceFile sf in sourceFiles) if (conflictKeys.Contains(sf.RelativePath)) Console.WriteLine("  " + sf.RelativePath);
                }

                if (missing.Count == 0)
                {
                    Console.WriteLine("\nNothing to copy. No files or folders were modified.");
                    WriteReport(reportPath, sourceFiles, alreadyKeys, conflictKeys, transferredKeys, verifiedKeys, failedKeys);
                    Console.WriteLine("CSV report: " + reportPath);
                    return;
                }

                Console.WriteLine("\nTransfer method: direct Windows Portable Devices (WPD) stream per file.");
                Console.WriteLine("Existing files are never overwritten. Nothing is deleted.");
                if (createDestinationFolders)
                    Console.WriteLine("Missing destination folders will be created only after COPY confirmation.");
                Console.Write("Type COPY to transfer the missing files (anything else cancels): ");
                string answer = Console.ReadLine();
                if (!String.Equals(answer, "COPY", StringComparison.Ordinal))
                {
                    Console.WriteLine("Cancelled. No files or folders created.");
                    return;
                }

                // Folder creation is deliberately deferred until after explicit confirmation.
                baseTargetId = EnsureDestinationFolder(content, props, keys, destinationFolder);
                targetFolderIds[""] = baseTargetId;
                foreach (SourceFile sf in missing)
                {
                    string relDir = sf.RelativeDirectory ?? "";
                    if (!targetFolderIds.ContainsKey(relDir) || targetFolderIds[relDir] == null)
                        targetFolderIds[relDir] = EnsureRelativeFolder(content, props, keys, baseTargetId, relDir);
                }

                Stopwatch allTimer = Stopwatch.StartNew();
                long committedBytes = 0;
                int committedCount = 0;
                int failedAt = -1;
                Console.WriteLine("\nStarting WPD transfers. Keep the phone unlocked and connected.");
                for (int i = 0; i < missing.Count; i++)
                {
                    SourceFile sf = missing[i];
                    try
                    {
                        long fileMs = UploadFile(content, targetFolderIds[sf.RelativeDirectory ?? ""], sf);
                        committedCount++;
                        committedBytes += sf.Length;
                        transferredKeys.Add(sf.RelativePath);
                        double avg = (committedBytes / 1048576.0) / Math.Max(allTimer.Elapsed.TotalSeconds, 0.001);
                        Console.WriteLine("[{0}/{1}] COMMITTED {2} ({3:N2} MiB) | done {4}/{1} | left {5} | avg {6:N2} MiB/s | file {7:N2} s | elapsed {8}",
                            i + 1, missing.Count, sf.RelativePath, sf.Length / 1048576.0, committedCount, missing.Count - committedCount,
                            avg, fileMs / 1000.0, allTimer.Elapsed);
                    }
                    catch (Exception ex)
                    {
                        failedAt = i;
                        failedKeys.Add(sf.RelativePath);
                        Console.WriteLine("\nFAILED at file {0}/{1}: {2}", i + 1, missing.Count, sf.RelativePath);
                        Console.WriteLine(ex.ToString());
                        Console.WriteLine("Stopping safely. Rerun after checking the device; already committed files will be skipped.");
                        break;
                    }
                }
                allTimer.Stop();

                Console.WriteLine("\nRefreshing destination inventories for final name/size verification...");
                try
                {
                    Dictionary<string, Dictionary<string, List<ChildInfo>>> finalIndexes = new Dictionary<string, Dictionary<string, List<ChildInfo>>>(StringComparer.OrdinalIgnoreCase);
                    foreach (string relDir in relativeDirectories)
                    {
                        string folderId = relDir.Length == 0 ? baseTargetId : ResolveRelativeFolder(content, props, keys, baseTargetId, relDir, false);
                        List<ChildInfo> children = GetChildren(content, props, keys, folderId);
                        finalIndexes[relDir] = BuildNameIndex(children, "final verification folder '" + destinationFolder + (relDir.Length == 0 ? "" : "/" + relDir) + "'");
                    }
                    foreach (SourceFile sf in sourceFiles)
                    {
                        Dictionary<string, List<ChildInfo>> index = finalIndexes[sf.RelativeDirectory ?? ""];
                        List<ChildInfo> matches;
                        if (index.TryGetValue(sf.Name, out matches))
                            foreach (ChildInfo child in matches)
                                if (child.SizeKnown && child.Size == (ulong)sf.Length)
                                {
                                    if (transferredKeys.Contains(sf.RelativePath)) verifiedKeys.Add(sf.RelativePath);
                                    break;
                                }
                    }
                }
                catch (Exception verifyEx)
                {
                    Console.WriteLine("WARNING: final inventory verification failed: " + verifyEx.Message);
                }

                Console.WriteLine("\n================ FINAL RESULT ================");
                Console.WriteLine("Committed this run:        " + committedCount + "/" + missing.Count);
                Console.WriteLine("Transferred and verified:  " + verifiedKeys.Count);
                Console.WriteLine("Not verified / not attempted: " + (sourceFiles.Count - alreadyKeys.Count - verifiedKeys.Count - conflictKeys.Count));
                Console.WriteLine("Transferred data:          " + (committedBytes / 1048576.0).ToString("N1") + " MiB");
                Console.WriteLine("Transfer elapsed:          " + allTimer.Elapsed.ToString());
                if (committedBytes > 0)
                    Console.WriteLine("Average including setup/commit: " + ((committedBytes / 1048576.0) / Math.Max(allTimer.Elapsed.TotalSeconds, 0.001)).ToString("N2") + " MiB/s");
                if (failedAt >= 0) Console.WriteLine("Stopped after an error. Rerun to continue; completed files will be skipped.");
                WriteReport(reportPath, sourceFiles, alreadyKeys, conflictKeys, transferredKeys, verifiedKeys, failedKeys);
                Console.WriteLine("CSV report: " + reportPath);
            }
            finally
            {
                if (keys != null && Marshal.IsComObject(keys)) Marshal.ReleaseComObject(keys);
                if (props != null && Marshal.IsComObject(props)) Marshal.ReleaseComObject(props);
                if (content != null && Marshal.IsComObject(content)) Marshal.ReleaseComObject(content);
                if (device != null)
                {
                    if (opened) { try { device.Close(); } catch { } }
                    if (Marshal.IsComObject(device)) Marshal.ReleaseComObject(device);
                }
                if (clientInfo != null && Marshal.IsComObject(clientInfo)) Marshal.ReleaseComObject(clientInfo);
                if (manager != null && Marshal.IsComObject(manager)) Marshal.ReleaseComObject(manager);
            }
        }
    }
}
'@

try {
    # Unique namespace allows rerunning this script in the same PowerShell session.
    $runtimeNamespace = 'SfosWpdCopy_' + [Guid]::NewGuid().ToString('N')
    $code = $code.Replace('SfosWpdCopyTemplate', $runtimeNamespace)
    $compiledTypes = Add-Type -TypeDefinition $code -Language CSharp -PassThru -ErrorAction Stop
    $runnerTypeName = $runtimeNamespace + '.Runner'
    $runnerType = $compiledTypes | Where-Object { $_.FullName -eq $runnerTypeName } | Select-Object -First 1
    if ($null -eq $runnerType) { throw "C# runner type '$runnerTypeName' not found after compilation." }

    $runMethod = $runnerType.GetMethod('Run')
    if ($null -eq $runMethod) { throw "Run method not found on '$runnerTypeName'." }

    # Use a plain CLR object[]; avoids PowerShell PSObject wrappers in MethodInfo.Invoke.
    $invokeArgs = [System.Array]::CreateInstance([object], 7)
    $invokeArgs.SetValue([string]$SourceFolder, 0)
    $invokeArgs.SetValue([string]$DestinationFolder, 1)
    $invokeArgs.SetValue([string]$DeviceName, 2)
    $invokeArgs.SetValue([string]$ReportPath, 3)
    $invokeArgs.SetValue([bool]$Recurse.IsPresent, 4)
    $invokeArgs.SetValue([bool]$CreateDestinationFolders.IsPresent, 5)
    $invokeArgs.SetValue([string[]]$ExcludeFileNamePattern, 6)

    [void]$runMethod.Invoke($null, $invokeArgs)
}
catch [System.Reflection.TargetInvocationException] {
    Write-Host ''
    Write-Host 'WPD copy failed:' -ForegroundColor Red
    if ($_.Exception.InnerException) { Write-Host $_.Exception.InnerException.ToString() -ForegroundColor Red }
    else { Write-Host $_.Exception.ToString() -ForegroundColor Red }
    exit 1
}
catch {
    Write-Host ''
    Write-Host 'WPD copy failed:' -ForegroundColor Red
    Write-Host $_.Exception.ToString() -ForegroundColor Red
    exit 1
}
