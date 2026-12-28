<#
  extract_typelibs.ps1 - Read-only COM ITypeLib metadata extractor for Microsoft Office and Windows
  type libraries (MSWORD.OLB, MSO.DLL, scrrun.dll, vbscript.dll\3).

  Uses oleaut32.dll LoadTypeLibEx with REGKIND_NONE (2). Never launches Word/Excel and never
  modifies the registry or any file. Output JSON contains zero local paths or hostnames.

  Usage:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File extract_typelibs.ps1 -OutDir <dir>
#>
param(
  [Parameter(Mandatory = $true)][string]$OutDir
)

$ErrorActionPreference = 'Stop'

Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

using ComTypes = System.Runtime.InteropServices.ComTypes;

public sealed class TypeLibMember {
    public string Name;
    public int Value;
}

public sealed class TypeLibEnum {
    public string Name;
    public List<TypeLibMember> Members = new List<TypeLibMember>();
}

public sealed class TypeLibGlobal {
    public string Name;
    public string Kind;
    public string ReturnType;
    public List<string> Accessors = new List<string>();
}

public sealed class TypeLibEventParam {
    public string Name;
    public string Type;
    public bool ByRef;
}

public sealed class TypeLibEvent {
    public string Name;
    public List<TypeLibEventParam> Params = new List<TypeLibEventParam>();
}

public sealed class TypeLibEventSource {
    public string InterfaceName;
    public List<TypeLibEvent> Events = new List<TypeLibEvent>();
}

public sealed class TypeLibDump {
    public string Library;
    public int MajorVersion;
    public int MinorVersion;
    public string ProductVersion;
    public List<string> Types = new List<string>();
    public List<string> Creatable = new List<string>();
    public SortedDictionary<string, string> Aliases = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    public List<TypeLibGlobal> Globals = new List<TypeLibGlobal>();
    public List<TypeLibEnum> Enums = new List<TypeLibEnum>();
    public SortedDictionary<string, TypeLibEventSource> Events = new SortedDictionary<string, TypeLibEventSource>(StringComparer.OrdinalIgnoreCase);
}

public static class TypeLibExtractor {
    private const int REGKIND_NONE = 2;

    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
    private static extern int LoadTypeLibEx(
        string strTypeLibName,
        int regKind,
        [MarshalAs(UnmanagedType.Interface)] out ITypeLib typeLib
    );

    private static string GetName(ITypeInfo ti, int memid) {
        string name, doc, helpFile;
        int helpCtx;
        ti.GetDocumentation(memid, out name, out doc, out helpCtx, out helpFile);
        return name ?? "";
    }

    private static string GetLibName(ITypeLib tl) {
        string name, doc, helpFile;
        int helpCtx;
        tl.GetDocumentation(-1, out name, out doc, out helpCtx, out helpFile);
        return name ?? "";
    }

    private static string FormatVarType(ITypeInfo owner, ComTypes.TYPEDESC td) {
        VarEnum vt = (VarEnum)td.vt;
        switch (vt) {
            case VarEnum.VT_VOID: return "Void";
            case VarEnum.VT_BOOL: return "Boolean";
            case VarEnum.VT_I1: return "Byte";
            case VarEnum.VT_UI1: return "Byte";
            case VarEnum.VT_I2: return "Integer";
            case VarEnum.VT_UI2: return "Integer";
            case VarEnum.VT_I4: return "Long";
            case VarEnum.VT_UI4: return "Long";
            case VarEnum.VT_INT: return "Long";
            case VarEnum.VT_UINT: return "Long";
            case VarEnum.VT_I8: return "LongLong";
            case VarEnum.VT_UI8: return "LongLong";
            case VarEnum.VT_R4: return "Single";
            case VarEnum.VT_R8: return "Double";
            case VarEnum.VT_CY: return "Currency";
            case VarEnum.VT_DATE: return "Date";
            case VarEnum.VT_BSTR: return "String";
            case VarEnum.VT_LPSTR: return "String";
            case VarEnum.VT_LPWSTR: return "String";
            case VarEnum.VT_DISPATCH: return "Object";
            case VarEnum.VT_UNKNOWN: return "IUnknown";
            case VarEnum.VT_VARIANT: return "Variant";
            case VarEnum.VT_HRESULT: return "Void";
            case VarEnum.VT_PTR: {
                if (td.lpValue == IntPtr.Zero) return "Object";
                var inner = (ComTypes.TYPEDESC)Marshal.PtrToStructure(td.lpValue, typeof(ComTypes.TYPEDESC));
                return FormatVarType(owner, inner);
            }
            case VarEnum.VT_SAFEARRAY: {
                if (td.lpValue == IntPtr.Zero) return "Variant()";
                var inner = (ComTypes.TYPEDESC)Marshal.PtrToStructure(td.lpValue, typeof(ComTypes.TYPEDESC));
                return FormatVarType(owner, inner) + "()";
            }
            case VarEnum.VT_USERDEFINED: {
                try {
                    int hRef = unchecked((int)td.lpValue.ToInt64());
                    ITypeInfo refTi;
                    owner.GetRefTypeInfo(hRef, out refTi);
                    if (refTi != null) {
                        try {
                            string refName = GetName(refTi, -1);
                            if (refName.StartsWith("_")) {
                                string stripped = refName.Substring(1);
                                if (stripped.Length > 0) return stripped;
                            }
                            return refName;
                        } finally {
                            Marshal.ReleaseComObject(refTi);
                        }
                    }
                } catch {
                }
                return "Object";
            }
            default:
                return vt.ToString();
        }
    }

    private static bool TryExtractEnumValue(ComTypes.VARDESC vd, out int result) {
        result = 0;
        if (vd.varkind != ComTypes.VARKIND.VAR_CONST || vd.desc.lpvarValue == IntPtr.Zero) {
            return false;
        }
        try {
            object val = Marshal.GetObjectForNativeVariant(vd.desc.lpvarValue);
            if (val == null) return false;
            if (val is bool) {
                result = ((bool)val) ? -1 : 0;
                return true;
            }
            result = Convert.ToInt32(val);
            return true;
        } catch {
            return false;
        }
    }

    private static bool IsInterfaceUserDefined(ITypeInfo owner, ComTypes.TYPEDESC td) {
        if ((VarEnum)td.vt != VarEnum.VT_USERDEFINED) return false;
        try {
            int hRef = unchecked((int)td.lpValue.ToInt64());
            ITypeInfo refTi;
            owner.GetRefTypeInfo(hRef, out refTi);
            if (refTi == null) return false;
            try {
                IntPtr pAttr;
                refTi.GetTypeAttr(out pAttr);
                try {
                    var attr = (ComTypes.TYPEATTR)Marshal.PtrToStructure(pAttr, typeof(ComTypes.TYPEATTR));
                    return attr.typekind == ComTypes.TYPEKIND.TKIND_INTERFACE ||
                           attr.typekind == ComTypes.TYPEKIND.TKIND_DISPATCH ||
                           attr.typekind == ComTypes.TYPEKIND.TKIND_COCLASS;
                } finally {
                    refTi.ReleaseTypeAttr(pAttr);
                }
            } finally {
                Marshal.ReleaseComObject(refTi);
            }
        } catch {
            return false;
        }
    }

    private static TypeLibEventSource CollectEventsFromInterface(ITypeInfo iface, string ifaceName) {
        var src = new TypeLibEventSource { InterfaceName = ifaceName };
        var byName = new SortedDictionary<string, TypeLibEvent>(StringComparer.OrdinalIgnoreCase);
        IntPtr pAttr;
        iface.GetTypeAttr(out pAttr);
        try {
            var attr = (ComTypes.TYPEATTR)Marshal.PtrToStructure(pAttr, typeof(ComTypes.TYPEATTR));
            for (int f = 0; f < attr.cFuncs; f++) {
                IntPtr pFd;
                iface.GetFuncDesc(f, out pFd);
                try {
                    var fd = (ComTypes.FUNCDESC)Marshal.PtrToStructure(pFd, typeof(ComTypes.FUNCDESC));
                    if (fd.wFuncFlags != 0 && ((fd.wFuncFlags & (int)ComTypes.FUNCFLAGS.FUNCFLAG_FRESTRICTED) != 0)) {
                        continue;
                    }
                    int maxNames = Math.Max(1, fd.cParams + 1);
                    string[] names = new string[maxNames];
                    int cNames;
                    iface.GetNames(fd.memid, names, maxNames, out cNames);
                    if (cNames < 1 || string.IsNullOrEmpty(names[0]) || names[0].StartsWith("_")) {
                        continue;
                    }
                    var ev = new TypeLibEvent { Name = names[0] };
                    int elemSize = Marshal.SizeOf(typeof(ComTypes.ELEMDESC));
                    for (int p = 0; p < fd.cParams; p++) {
                        IntPtr pElem = IntPtr.Add(fd.lprgelemdescParam, p * elemSize);
                        var ed = (ComTypes.ELEMDESC)Marshal.PtrToStructure(pElem, typeof(ComTypes.ELEMDESC));
                        string pName = (p + 1 < cNames && !string.IsNullOrEmpty(names[p + 1])) ? names[p + 1] : ("arg" + p);
                        string pType = FormatVarType(iface, ed.tdesc);
                        bool isByRef = false;
                        if ((VarEnum)ed.tdesc.vt == VarEnum.VT_PTR && ed.tdesc.lpValue != IntPtr.Zero) {
                            var inner = (ComTypes.TYPEDESC)Marshal.PtrToStructure(ed.tdesc.lpValue, typeof(ComTypes.TYPEDESC));
                            isByRef = !IsInterfaceUserDefined(iface, inner);
                        }
                        if ((ed.desc.paramdesc.wParamFlags & ComTypes.PARAMFLAG.PARAMFLAG_FOUT) != 0 &&
                            (VarEnum)ed.tdesc.vt == VarEnum.VT_PTR) {
                            // Double-pointer interface or [in,out] scalar pointer is ByRef.
                            var inner = (ComTypes.TYPEDESC)Marshal.PtrToStructure(ed.tdesc.lpValue, typeof(ComTypes.TYPEDESC));
                            if ((VarEnum)inner.vt == VarEnum.VT_PTR || !IsInterfaceUserDefined(iface, inner)) {
                                isByRef = true;
                            }
                        }
                        ev.Params.Add(new TypeLibEventParam { Name = pName, Type = pType, ByRef = isByRef });
                    }
                    byName[ev.Name] = ev;
                } finally {
                    iface.ReleaseFuncDesc(pFd);
                }
            }
        } finally {
            iface.ReleaseTypeAttr(pAttr);
        }
        foreach (var kv in byName) src.Events.Add(kv.Value);
        return src;
    }

    private static void CollectGlobalsFromInterface(ITypeInfo iface, Dictionary<string, TypeLibGlobal> globals) {
        IntPtr pAttr;
        iface.GetTypeAttr(out pAttr);
        try {
            var attr = (ComTypes.TYPEATTR)Marshal.PtrToStructure(pAttr, typeof(ComTypes.TYPEATTR));
            for (int f = 0; f < attr.cFuncs; f++) {
                IntPtr pFd;
                iface.GetFuncDesc(f, out pFd);
                try {
                    var fd = (ComTypes.FUNCDESC)Marshal.PtrToStructure(pFd, typeof(ComTypes.FUNCDESC));
                    if (fd.wFuncFlags != 0 && ((fd.wFuncFlags & (int)ComTypes.FUNCFLAGS.FUNCFLAG_FRESTRICTED) != 0)) {
                        continue;
                    }
                    string mName = GetName(iface, fd.memid);
                    if (string.IsNullOrEmpty(mName) || mName.StartsWith("_")) continue;
                    string kind = (fd.invkind == ComTypes.INVOKEKIND.INVOKE_FUNC) ? "method" : "property";
                    string accessor = null;
                    if (fd.invkind == ComTypes.INVOKEKIND.INVOKE_PROPERTYGET) accessor = "get";
                    else if (fd.invkind == ComTypes.INVOKEKIND.INVOKE_PROPERTYPUT) accessor = "put";
                    else if (fd.invkind == ComTypes.INVOKEKIND.INVOKE_PROPERTYPUTREF) accessor = "putref";
                    string retType = FormatVarType(iface, fd.elemdescFunc.tdesc);
                    if (fd.invkind == ComTypes.INVOKEKIND.INVOKE_PROPERTYPUT || fd.invkind == ComTypes.INVOKEKIND.INVOKE_PROPERTYPUTREF) {
                        retType = "Void";
                    }
                    TypeLibGlobal existing;
                    if (!globals.TryGetValue(mName, out existing)) {
                        existing = new TypeLibGlobal { Name = mName, Kind = kind, ReturnType = retType };
                        globals[mName] = existing;
                    } else if (fd.invkind == ComTypes.INVOKEKIND.INVOKE_PROPERTYGET && existing.ReturnType == "Void") {
                        existing.ReturnType = retType;
                        existing.Kind = kind;
                    }
                    if (accessor != null && !existing.Accessors.Contains(accessor)) {
                        existing.Accessors.Add(accessor);
                    }
                } finally {
                    iface.ReleaseFuncDesc(pFd);
                }
            }
        } finally {
            iface.ReleaseTypeAttr(pAttr);
        }
    }

    public static TypeLibDump Extract(string path, string fileVersion) {
        ITypeLib tl;
        int hr = LoadTypeLibEx(path, REGKIND_NONE, out tl);
        if (hr != 0 || tl == null) {
            throw new InvalidOperationException("LoadTypeLibEx failed with HRESULT 0x" + hr.ToString("X8") + " for " + path);
        }
        try {
            var dump = new TypeLibDump();
            dump.Library = GetLibName(tl);
            dump.ProductVersion = string.IsNullOrEmpty(fileVersion) ? "unknown" : fileVersion;

            IntPtr pLibAttr;
            tl.GetLibAttr(out pLibAttr);
            try {
                var libAttr = (ComTypes.TYPELIBATTR)Marshal.PtrToStructure(pLibAttr, typeof(ComTypes.TYPELIBATTR));
                dump.MajorVersion = libAttr.wMajorVerNum;
                dump.MinorVersion = libAttr.wMinorVerNum;
            } finally {
                tl.ReleaseTLibAttr(pLibAttr);
            }

            var typeNames = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            var creatableNames = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            var globals = new Dictionary<string, TypeLibGlobal>(StringComparer.OrdinalIgnoreCase);
            var enums = new SortedDictionary<string, SortedDictionary<string, int>>(StringComparer.OrdinalIgnoreCase);

            int count = tl.GetTypeInfoCount();
            for (int i = 0; i < count; i++) {
                ITypeInfo ti;
                tl.GetTypeInfo(i, out ti);
                if (ti == null) continue;
                try {
                    IntPtr pAttr;
                    ti.GetTypeAttr(out pAttr);
                    try {
                        var attr = (ComTypes.TYPEATTR)Marshal.PtrToStructure(pAttr, typeof(ComTypes.TYPEATTR));
                        string name = GetName(ti, -1);
                        if (string.IsNullOrEmpty(name)) continue;

                        if (attr.typekind == ComTypes.TYPEKIND.TKIND_ENUM) {
                            SortedDictionary<string, int> members;
                            if (!enums.TryGetValue(name, out members)) {
                                members = new SortedDictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                                enums[name] = members;
                            }
                            for (int v = 0; v < attr.cVars; v++) {
                                IntPtr pVd;
                                ti.GetVarDesc(v, out pVd);
                                try {
                                    var vd = (ComTypes.VARDESC)Marshal.PtrToStructure(pVd, typeof(ComTypes.VARDESC));
                                    string mName = GetName(ti, vd.memid);
                                    int mVal;
                                    if (!string.IsNullOrEmpty(mName) && TryExtractEnumValue(vd, out mVal)) {
                                        members[mName] = mVal;
                                    }
                                } finally {
                                    ti.ReleaseVarDesc(pVd);
                                }
                            }
                        } else if (attr.typekind == ComTypes.TYPEKIND.TKIND_ALIAS) {
                            bool restricted = (attr.wTypeFlags & ComTypes.TYPEFLAGS.TYPEFLAG_FRESTRICTED) != 0;
                            if (!name.StartsWith("_") && !restricted) {
                                string target = FormatVarType(ti, attr.tdescAlias);
                                dump.Aliases[name] = target;
                                typeNames.Add(name);
                            }
                        } else if (attr.typekind == ComTypes.TYPEKIND.TKIND_COCLASS ||
                                   attr.typekind == ComTypes.TYPEKIND.TKIND_INTERFACE ||
                                   attr.typekind == ComTypes.TYPEKIND.TKIND_DISPATCH) {
                            bool restricted = (attr.wTypeFlags & ComTypes.TYPEFLAGS.TYPEFLAG_FRESTRICTED) != 0;
                            if (!name.StartsWith("_") && !restricted) {
                                typeNames.Add(name);
                                if (attr.typekind == ComTypes.TYPEKIND.TKIND_COCLASS &&
                                    (attr.wTypeFlags & ComTypes.TYPEFLAGS.TYPEFLAG_FCANCREATE) != 0) {
                                    creatableNames.Add(name);
                                }
                            }
                            if (attr.typekind == ComTypes.TYPEKIND.TKIND_COCLASS && !name.StartsWith("_") && !restricted) {
                                for (int impl = 0; impl < attr.cImplTypes; impl++) {
                                    ComTypes.IMPLTYPEFLAGS implFlags;
                                    ti.GetImplTypeFlags(impl, out implFlags);
                                    bool isSource = (implFlags & ComTypes.IMPLTYPEFLAGS.IMPLTYPEFLAG_FSOURCE) != 0;
                                    bool isDefault = (implFlags & ComTypes.IMPLTYPEFLAGS.IMPLTYPEFLAG_FDEFAULT) != 0;
                                    if (isSource && isDefault) {
                                        int hRef;
                                        ti.GetRefTypeOfImplType(impl, out hRef);
                                        ITypeInfo refTi;
                                        ti.GetRefTypeInfo(hRef, out refTi);
                                        if (refTi != null) {
                                            try {
                                                string srcName = GetName(refTi, -1);
                                                var evSrc = CollectEventsFromInterface(refTi, srcName);
                                                if (evSrc.Events.Count > 0) {
                                                    dump.Events[name] = evSrc;
                                                }
                                            } finally {
                                                Marshal.ReleaseComObject(refTi);
                                            }
                                        }
                                    }
                                }
                            }
                            bool isAppObj = attr.typekind == ComTypes.TYPEKIND.TKIND_COCLASS &&
                                            (attr.wTypeFlags & ComTypes.TYPEFLAGS.TYPEFLAG_FAPPOBJECT) != 0;
                            if (isAppObj) {
                                for (int impl = 0; impl < attr.cImplTypes; impl++) {
                                    int hRef;
                                    ti.GetRefTypeOfImplType(impl, out hRef);
                                    ITypeInfo refTi;
                                    ti.GetRefTypeInfo(hRef, out refTi);
                                    if (refTi != null) {
                                        try {
                                            CollectGlobalsFromInterface(refTi, globals);
                                        } finally {
                                            Marshal.ReleaseComObject(refTi);
                                        }
                                    }
                                }
                            }
                        }
                    } finally {
                        ti.ReleaseTypeAttr(pAttr);
                    }
                } finally {
                    Marshal.ReleaseComObject(ti);
                }
            }

            foreach (string t in typeNames) dump.Types.Add(t);
            foreach (string c in creatableNames) dump.Creatable.Add(c);

            var sortedGlobalKeys = new List<string>(globals.Keys);
            sortedGlobalKeys.Sort(StringComparer.OrdinalIgnoreCase);
            foreach (string k in sortedGlobalKeys) {
                globals[k].Accessors.Sort(StringComparer.Ordinal);
                dump.Globals.Add(globals[k]);
            }

            foreach (var kv in enums) {
                var e = new TypeLibEnum { Name = kv.Key };
                foreach (var mv in kv.Value) {
                    e.Members.Add(new TypeLibMember { Name = mv.Key, Value = mv.Value });
                }
                dump.Enums.Add(e);
            }

            return dump;
        } finally {
            Marshal.ReleaseComObject(tl);
        }
    }
}
"@

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

function Export-Dump([string]$LoadPath, [string]$VersionFilePath, [string]$OutFileName) {
  if (-not (Test-Path -LiteralPath $VersionFilePath)) {
    Write-Output "SKIP: missing $VersionFilePath"
    return
  }
  $ver = (Get-Item -LiteralPath $VersionFilePath).VersionInfo.FileVersion
  $dump = [TypeLibExtractor]::Extract($LoadPath, $ver)
  $enumsObj = [ordered]@{}
  $memberCount = 0
  foreach ($e in $dump.Enums) {
    $mObj = [ordered]@{}
    foreach ($m in $e.Members) {
      $mObj[$m.Name] = $m.Value
      $memberCount++
    }
    $enumsObj[$e.Name] = $mObj
  }
  $globalsList = @()
  foreach ($g in $dump.Globals) {
    $gEntry = [ordered]@{
      name = $g.Name
      kind = $g.Kind
      return_type = $g.ReturnType
    }
    if ($g.Accessors.Count -gt 0) {
      $gEntry["accessors"] = @($g.Accessors)
    }
    $globalsList += , $gEntry
  }
  $aliasesObj = [ordered]@{}
  foreach ($kv in $dump.Aliases.GetEnumerator()) {
    $aliasesObj[$kv.Key] = $kv.Value
  }
  $eventsObj = [ordered]@{}
  foreach ($kv in $dump.Events.GetEnumerator()) {
    $evMap = [ordered]@{}
    foreach ($ev in $kv.Value.Events) {
      $pList = @()
      foreach ($pm in $ev.Params) {
        $pList += , ([ordered]@{
          name = $pm.Name
          type = $pm.Type
          by_ref = $pm.ByRef
        })
      }
      $evMap[$ev.Name] = $pList
    }
    $eventsObj[$kv.Key] = [ordered]@{
      interface = $kv.Value.InterfaceName
      events = $evMap
    }
  }
  $payload = [ordered]@{
    schema = 1
    library = $dump.Library
    version = [ordered]@{
      major = $dump.MajorVersion
      minor = $dump.MinorVersion
      product_version = $dump.ProductVersion
    }
    types = @($dump.Types)
    creatable = @($dump.Creatable)
    aliases = $aliasesObj
    globals = $globalsList
    enums = $enumsObj
    events = $eventsObj
  }
  $outPath = Join-Path $OutDir $OutFileName
  $json = $payload | ConvertTo-Json -Depth 6
  [IO.File]::WriteAllText($outPath, $json + "`n", (New-Object System.Text.UTF8Encoding($false)))
  Write-Output ("OK|{0}|lib={1}|ver={2}.{3} ({4})|types={5}|aliases={6}|globals={7}|enums={8}|constants={9}" -f `
    $OutFileName, $dump.Library, $dump.MajorVersion, $dump.MinorVersion, $dump.ProductVersion, `
    $dump.Types.Count, $aliasesObj.Count, $globalsList.Count, $dump.Enums.Count, $memberCount)
}

$officeWord = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\MSWORD.OLB'
$officeExcel = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\EXCEL.EXE'
$officeMso = Join-Path $env:ProgramFiles 'Microsoft Office\root\vfs\ProgramFilesCommonX64\Microsoft Shared\OFFICE16\MSO.DLL'
if (-not (Test-Path -LiteralPath $officeMso)) {
  $officeMso = Join-Path $env:CommonProgramFiles 'Microsoft Shared\OFFICE16\MSO.DLL'
}
$vbide = Join-Path $env:ProgramFiles 'Microsoft Office\root\vfs\ProgramFilesCommonX86\Microsoft Shared\VBA\VBA6\VBE6EXT.OLB'
if (-not (Test-Path -LiteralPath $vbide)) {
  $vbide = Join-Path $env:CommonProgramFiles 'Microsoft Shared\VBA\VBA6\VBE6EXT.OLB'
}
$msforms = Join-Path $env:ProgramFiles 'Microsoft Office\root\vfs\System\FM20.DLL'
if (-not (Test-Path -LiteralPath $msforms)) {
  $msforms = Join-Path $env:SystemRoot 'System32\FM20.DLL'
}
$scrrun = Join-Path $env:SystemRoot 'System32\scrrun.dll'
$vbscript = Join-Path $env:SystemRoot 'System32\vbscript.dll'
$msxml3 = Join-Path $env:SystemRoot 'System32\msxml3.dll'
$msxml6 = Join-Path $env:SystemRoot 'System32\msxml6.dll'
$adodb = Join-Path $env:CommonProgramFiles 'System\ado\msado15.dll'
$cdo = Join-Path $env:SystemRoot 'System32\cdosys.dll'
$winhttp = Join-Path $env:SystemRoot 'System32\winhttpcom.dll'
$shell32 = Join-Path $env:SystemRoot 'System32\shell32.dll'
$shdocvw = Join-Path $env:SystemRoot 'System32\ieframe.dll'
$wshom = Join-Path $env:SystemRoot 'System32\wshom.ocx'
$stdole = Join-Path $env:SystemRoot 'System32\stdole2.tlb'
$mshtml = Join-Path $env:SystemRoot 'System32\mshtml.tlb'
$dao = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\ACEDAO.DLL'
if (-not (Test-Path -LiteralPath $dao)) {
  $dao = Join-Path $env:ProgramFiles 'Microsoft Office\root\vfs\ProgramFilesCommonX64\Microsoft Shared\Office16\ACEDAO.DLL'
}
$outlook = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\MSOUTL.OLB'
$powerpoint = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\MSPPT.OLB'
$access = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\MSACC.OLB'
$adox = Join-Path $env:CommonProgramFiles 'System\ado\msadox.dll'
$speechlib = Join-Path $env:SystemRoot 'System32\Speech\Common\sapi.dll'
$wbemscripting = Join-Path $env:SystemRoot 'System32\wbem\wbemdisp.tlb'
$wia = Join-Path $env:SystemRoot 'System32\wiaaut.dll'
$wuapi = Join-Path $env:SystemRoot 'System32\wuapi.dll'

Export-Dump $officeWord $officeWord 'word16.json'
Export-Dump $officeMso $officeMso 'office16.json'
Export-Dump $vbide $vbide 'vbide.json'
Export-Dump $msforms $msforms 'msforms.json'
Export-Dump $officeExcel $officeExcel 'excel16.json'
Export-Dump $scrrun $scrrun 'scripting.json'
Export-Dump "$vbscript\3" $vbscript 'vbscript_regexp55.json'
Export-Dump $msxml3 $msxml3 'msxml3.json'
Export-Dump $msxml6 $msxml6 'msxml2.json'
Export-Dump $adodb $adodb 'adodb.json'
Export-Dump $cdo $cdo 'cdo.json'
Export-Dump $winhttp $winhttp 'winhttp.json'
Export-Dump $shell32 $shell32 'shell32.json'
Export-Dump $shdocvw $shdocvw 'shdocvw.json'
Export-Dump $wshom $wshom 'wshom.json'
Export-Dump $stdole $stdole 'stdole.json'
Export-Dump $mshtml $mshtml 'mshtml.json'
Export-Dump $dao $dao 'dao.json'
Export-Dump $outlook $outlook 'outlook16.json'
Export-Dump $powerpoint $powerpoint 'powerpoint16.json'
Export-Dump $access $access 'access16.json'
Export-Dump $adox $adox 'adox.json'
Export-Dump $speechlib $speechlib 'speechlib.json'
Export-Dump $wbemscripting $wbemscripting 'wbemscripting.json'
Export-Dump $wia $wia 'wia.json'
Export-Dump $wuapi $wuapi 'wuapilib.json'
