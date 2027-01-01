# Writes the names, parameters and types of the libraries that are installed on this computer, in the
# format that src/library.rs reads. It needs Excel: ./read-libraries.ps1 [<folder>]
param([string]$folder = $PSScriptRoot)
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;

public static class LibraryReader {
    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    static extern void LoadTypeLibEx(string file, int kind, out ITypeLib library);

    static readonly HashSet<string> Common = new HashSet<string> { "QueryInterface", "AddRef", "Release", "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke" };

    static string NameOf(ITypeLib library) { library.GetDocumentation(-1, out var name, out _, out _, out _); return name; }
    static string NameOf(ITypeInfo info) { info.GetDocumentation(-1, out var name, out _, out _, out _); return name; }

    static T Read<T>(IntPtr pointer) => Marshal.PtrToStructure<T>(pointer);

    static TYPEATTR Attributes(ITypeInfo info) {
        info.GetTypeAttr(out var pointer);
        var result = Read<TYPEATTR>(pointer);
        info.ReleaseTypeAttr(pointer);
        return result;
    }

    // `&` for a pointer, `()` for an array
    static string TypeOf(ITypeInfo info, TYPEDESC type, string library) {
        switch ((int)type.vt & 0xFFF) {
            case 2: return "Integer"; case 3: case 22: case 10: return "Long"; case 4: return "Single"; case 5: return "Double";
            case 6: return "Currency"; case 7: return "Date"; case 8: return "String"; case 9: return "Object";
            case 11: return "Boolean"; case 12: return "Variant"; case 13: return "Unknown"; case 14: return "Decimal";
            case 17: return "Byte"; case 20: return "LongLong"; case 24: case 25: return "-";
            case 26: {
                var inner = Read<TYPEDESC>(type.lpValue);
                var text = TypeOf(info, inner, library);
                // A pointer to an interface is the object itself
                return inner.vt == 29 && IsInterface(info, inner) ? text : "&" + text;
            }
            case 30: case 31: return "String";
            case 27: return TypeOf(info, Read<TYPEDESC>(type.lpValue), library) + "()";
            case 29: {
                info.GetRefTypeInfo((int)(long)type.lpValue, out var other);
                other.GetContainingTypeLib(out var home, out _);
                var homeName = NameOf(home);
                return (homeName == library ? "" : homeName + ".") + NameOf(other);
            }
            default: return "?";
        }
    }

    static bool IsInterface(ITypeInfo info, TYPEDESC type) {
        info.GetRefTypeInfo((int)(long)type.lpValue, out var other);
        var kind = Attributes(other).typekind;
        return kind == TYPEKIND.TKIND_DISPATCH || kind == TYPEKIND.TKIND_INTERFACE || kind == TYPEKIND.TKIND_COCLASS;
    }

    // `_B_str_Left` is the function `Left$`, and `_B_var_Left` is `Left`
    static string Visible(string name) =>
        name.StartsWith("_B_str_") ? name.Substring(7) + "$" : name.StartsWith("_B_var_") ? name.Substring(7) : name;

    static void Members(ITypeInfo info, string library, List<string> lines) {
        var attributes = Attributes(info);
        for (int index = 0; index < attributes.cFuncs; index++) {
            info.GetFuncDesc(index, out var pointer);
            var function = Read<FUNCDESC>(pointer);
            var names = new string[function.cParams + 2];
            info.GetNames(function.memid, names, names.Length, out var count);
            var kind = function.invkind == INVOKEKIND.INVOKE_FUNC ? "call" : function.invkind == INVOKEKIND.INVOKE_PROPERTYGET ? "get"
                : function.invkind == INVOKEKIND.INVOKE_PROPERTYPUT ? "let" : "set";
            var flags = (function.wFuncFlags & 1) != 0 ? "!" : "";
            if (function.memid == 0) flags += "*";
            var result = TypeOf(info, function.elemdescFunc.tdesc, library);
            var parameters = new List<string>();
            int size = Marshal.SizeOf<ELEMDESC>();
            for (int position = 0; position < function.cParams; position++) {
                var element = Read<ELEMDESC>(function.lprgelemdescParam + position * size);
                var use = element.desc.paramdesc.wParamFlags;
                var type = TypeOf(info, element.tdesc, library);
                if ((use & PARAMFLAG.PARAMFLAG_FLCID) != 0) continue;
                if ((use & PARAMFLAG.PARAMFLAG_FRETVAL) != 0) { result = type.StartsWith("&") ? type.Substring(1) : type; continue; }
                var mark = (use & PARAMFLAG.PARAMFLAG_FOPT) != 0 || (function.cParamsOpt > 0 && position >= function.cParams - function.cParamsOpt) ? "?" : "";
                if (function.cParamsOpt == -1 && position == function.cParams - 1) mark = "+";
                parameters.Add(mark + (position + 1 < count ? names[position + 1] : "") + ":" + type);
            }
            // All the interfaces have these, and no code uses them
            if (Common.Contains(names[0])) { info.ReleaseFuncDesc(pointer); continue; }
            if (flags.StartsWith("!")) lines.Add("!" + Visible(names[0]));
            else lines.Add(flags + kind + " " + Visible(names[0]) + " " + result + (parameters.Count > 0 ? " " + string.Join(" ", parameters) : ""));
            info.ReleaseFuncDesc(pointer);
        }
        for (int index = 0; index < attributes.cVars; index++) {
            info.GetVarDesc(index, out var pointer);
            var variable = Read<VARDESC>(pointer);
            var names = new string[1];
            info.GetNames(variable.memid, names, 1, out _);
            var type = TypeOf(info, variable.elemdescVar.tdesc, library);
            var flags = (variable.wVarFlags & 0x80) != 0 ? "!" : "";
            if (attributes.typekind == TYPEKIND.TKIND_ENUM) lines.Add(names[0]);
            else if (flags == "!") lines.Add("!" + names[0]);
            else if (variable.varkind == VARKIND.VAR_CONST) lines.Add(flags + "const " + names[0] + " " + type);
            else lines.Add(flags + ((variable.wVarFlags & 1) != 0 ? "read " : "var ") + names[0] + " " + type);
            info.ReleaseVarDesc(pointer);
        }
    }

    public static string Dump(string file) {
        LoadTypeLibEx(file, 2, out var types);
        var library = NameOf(types);
        types.GetLibAttr(out var pointer);
        var version = Read<System.Runtime.InteropServices.ComTypes.TYPELIBATTR>(pointer);
        types.ReleaseTLibAttr(pointer);
        var text = new StringBuilder("library " + library + " " + version.guid.ToString("B").ToUpperInvariant() + " " + version.wMajorVerNum + "." + version.wMinorVerNum + "\n");
        var all = new HashSet<string>();
        for (int index = 0; index < types.GetTypeInfoCount(); index++) {
            types.GetTypeInfo(index, out var info);
            all.Add(NameOf(info));
        }
        for (int index = 0; index < types.GetTypeInfoCount(); index++) {
            types.GetTypeInfo(index, out var info);
            var attributes = Attributes(info);
            var lines = new List<string>();
            string kind;
            var flags = "";
            var typeFlags = (int)attributes.wTypeFlags;
            if ((typeFlags & 0x200) != 0) flags += " restricted";
            if ((typeFlags & 0x80) != 0) flags += " closed";
            if ((typeFlags & 0x1) != 0) flags += " global";
            if ((typeFlags & 0x2) != 0) flags += " new";
            if ((typeFlags & 0x8) != 0) flags += " predeclared";
            switch (attributes.typekind) {
                case TYPEKIND.TKIND_ENUM: kind = "enum"; Members(info, library, lines); break;
                case TYPEKIND.TKIND_RECORD: kind = "record"; Members(info, library, lines); break;
                case TYPEKIND.TKIND_MODULE: kind = "module"; Members(info, library, lines); break;
                case TYPEKIND.TKIND_DISPATCH:
                case TYPEKIND.TKIND_INTERFACE:
                    kind = "interface";
                    // `IRange` repeats `Range`. Without its members, nothing is said about it
                    var title = NameOf(info);
                    if (title.Length > 2 && title[0] == 'I' && char.IsUpper(title[1]) && (all.Contains(title.Substring(1)) || all.Contains("_" + title.Substring(1)))) {
                        flags = "";
                        break;
                    }
                    Members(info, library, lines);
                    if (attributes.typekind == TYPEKIND.TKIND_INTERFACE) for (int parent = 0; parent < attributes.cImplTypes; parent++) {
                        info.GetRefTypeOfImplType(parent, out var reference);
                        info.GetRefTypeInfo(reference, out var other);
                        other.GetContainingTypeLib(out var home, out _);
                        lines.Insert(0, "base " + (NameOf(home) == library ? "" : NameOf(home) + ".") + NameOf(other));
                    }
                    break;
                case TYPEKIND.TKIND_COCLASS:
                    kind = "class";
                    for (int part = 0; part < attributes.cImplTypes; part++) {
                        info.GetRefTypeOfImplType(part, out var reference);
                        info.GetImplTypeFlags(part, out var use);
                        info.GetRefTypeInfo(reference, out var other);
                        other.GetContainingTypeLib(out var home, out _);
                        var name = (NameOf(home) == library ? "" : NameOf(home) + ".") + NameOf(other);
                        lines.Add((((int)use & 1) != 0 ? "default " : "") + (((int)use & 2) != 0 ? "source " : "implements ") + name);
                    }
                    break;
                case TYPEKIND.TKIND_ALIAS: kind = "alias"; lines.Add(TypeOf(info, attributes.tdescAlias, library)); break;
                default: kind = "union"; break;
            }
            text.Append(kind + " " + NameOf(info) + flags + "\n");
            foreach (var line in lines) text.Append("\t" + line + "\n");
        }
        return text.ToString();
    }
}
'@
$office = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun').InstallPath
$shared = "$office\root\VFS\ProgramFilesCommonX64\Microsoft Shared"
$files = [ordered]@{
	VBA = "$shared\VBA\VBA7.1\VBE7.DLL"; Excel = "$office\root\Office16\EXCEL.EXE"; stdole = "$env:SystemRoot\System32\stdole2.tlb"
	Office = "$shared\OFFICE16\MSO.DLL"; MSForms = "$office\root\VFS\System\FM20.DLL"; Scripting = "$env:SystemRoot\System32\scrrun.dll"
}
foreach ($name in $files.Keys) {
	$text = [LibraryReader]::Dump($files[$name])
	[IO.File]::WriteAllText((Join-Path $folder "$($name.ToLower()).txt"), $text)
	"$name $($text.Length)"
}
