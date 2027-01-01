# Writes the declaration file of a COM library that is installed on this computer. The format is in
# docs/design/library-declarations.md. The library is a file, or the GUID and the version of a reference.
# It works in Windows PowerShell 5.1, which only reads C# 5.
param(
	[Parameter(Mandatory = $true)][string]$Output,
	[string]$File,
	[string]$Guid,
	[int]$Major,
	[int]$Minor
)
$ErrorActionPreference = "Stop"
if (-not ("LibraryReader" -as [type])) { Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
// The other namespace has old versions of these
using ELEMDESC = System.Runtime.InteropServices.ComTypes.ELEMDESC;
using FUNCDESC = System.Runtime.InteropServices.ComTypes.FUNCDESC;
using IMPLTYPEFLAGS = System.Runtime.InteropServices.ComTypes.IMPLTYPEFLAGS;
using INVOKEKIND = System.Runtime.InteropServices.ComTypes.INVOKEKIND;
using PARAMFLAG = System.Runtime.InteropServices.ComTypes.PARAMFLAG;
using TYPEATTR = System.Runtime.InteropServices.ComTypes.TYPEATTR;
using TYPEDESC = System.Runtime.InteropServices.ComTypes.TYPEDESC;
using TYPEKIND = System.Runtime.InteropServices.ComTypes.TYPEKIND;
using TYPELIBATTR = System.Runtime.InteropServices.ComTypes.TYPELIBATTR;
using VARDESC = System.Runtime.InteropServices.ComTypes.VARDESC;

public static class LibraryReader {
    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    static extern void LoadTypeLibEx(string file, int kind, out ITypeLib library);

    // It also finds a newer minor version
    [DllImport("oleaut32.dll", PreserveSig = false)]
    static extern void LoadRegTypeLib(ref Guid guid, short major, short minor, int language, out ITypeLib library);

    // All the interfaces have these, and no code uses them
    static readonly HashSet<string> Common = new HashSet<string> { "QueryInterface", "AddRef", "Release", "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke" };

    static readonly HashSet<string> Simple = new HashSet<string> { "Boolean", "Byte", "Currency", "Date", "Double", "Integer", "Long", "LongLong", "LongPtr", "Single", "String", "Variant" };

    // The words that cannot be the name of a type without brackets
    static readonly HashSet<string> Reserved = new HashSet<string>((
        "Abs AddressOf And Any Array As Attribute Boolean ByRef Byte ByVal Call Case CBool CByte CCur CDate CDbl CDec CDecl CInt CLng CLngLng CLngPtr " +
        "Close Const CSng CStr Currency CVar CVErr Circle Date Debug Decimal Declare DefBool DefByte DefCur DefDate DefDbl DefInt DefLng DefLngLng " +
        "DefLngPtr DefObj DefSng DefStr DefVar Dim Do DoEvents Double Each Else ElseIf Empty End EndIf Enum Eqv Erase Event Exit False Fix For Friend " +
        "Function Get Global GoSub GoTo If Imp Implements In Input InputB Int Integer Is LBound Len LenB Let Like Local Lock Long LongLong LongPtr Loop " +
        "LSet Me Mod New Next Not Nothing Null On Open Option Optional Or ParamArray Preserve Print Private PSet Public Put RaiseEvent ReDim Resume " +
        "Return RSet Scale Seek Select Set Sgn Shared Single Spc Static Stop String Sub Tab Then To True Type TypeOf UBound Unlock Until Variant Wend " +
        "While With WithEvents Write Xor").Split(' '), StringComparer.OrdinalIgnoreCase);

    static readonly HashSet<string> BeforeParameter = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "As", "ByRef", "ByVal", "Optional", "ParamArray" };

    // A type of the library that is read
    class Part {
        public ITypeInfo Info;
        public TYPEATTR Attributes;
        public string Name;
        // For an object: the interface with its members, the one with its events and the others
        public ITypeInfo Members;
        public ITypeInfo Events;
        public List<string> Others = new List<string>();
        public bool Has(int flag) { return ((int)Attributes.wTypeFlags & flag) != 0; }
    }

    struct Kind {
        // Nothing for the result of a `Sub`
        public string Name;
        public bool IsPointer;
        public bool IsArray;
    }

    static string library;
    // The names that replace the ones without a meaning, such as `__MIDL___MIDL_itf_scrrun_0000_0000_0001`
    static Dictionary<string, string> renamed;

    static string NameOf(ITypeLib library) { string name, text, file; int context; library.GetDocumentation(-1, out name, out text, out context, out file); return name; }
    static string NameOf(ITypeInfo info) { string name, text, file; int context; info.GetDocumentation(-1, out name, out text, out context, out file); return name; }

    static T Read<T>(IntPtr pointer) { return (T)Marshal.PtrToStructure(pointer, typeof(T)); }

    static V Get<K, V>(Dictionary<K, V> values, K key, V other) { V value; return values.TryGetValue(key, out value) ? value : other; }

    static TYPEATTR AttributesOf(ITypeInfo info) {
        IntPtr pointer;
        info.GetTypeAttr(out pointer);
        var result = Read<TYPEATTR>(pointer);
        info.ReleaseTypeAttr(pointer);
        return result;
    }

    static bool IsPlain(string name) { return char.IsLetter(name[0]) && name.All(letter => char.IsLetterOrDigit(letter) || letter == '_'); }

    static string Bracketed(string name, HashSet<string> refused = null) {
        return IsPlain(name) && !name.Equals("As", StringComparison.OrdinalIgnoreCase) && !(refused != null && refused.Contains(name)) ? name : "[" + name + "]";
    }

    static ITypeInfo Referenced(ITypeInfo info, int reference) { ITypeInfo other; info.GetRefTypeInfo(reference, out other); return other; }

    static string LibraryOf(ITypeInfo info) { ITypeLib home; int index; info.GetContainingTypeLib(out home, out index); return NameOf(home); }

    static string TypeName(ITypeInfo info) {
        var home = LibraryOf(info);
        var name = NameOf(info);
        if (name == "LONG_PTR") return "LongPtr";
        // The name of a type of the language needs its library or brackets
        if (home == library) return Bracketed(Get(renamed, name, name), Reserved);
        return home + "." + Bracketed(name);
    }

    static Kind KindOf(ITypeInfo info, TYPEDESC type) {
        var code = (int)type.vt & 0xFFF;
        var name = "Any";
        switch (code) {
            case 2: name = "Integer"; break;
            case 3: case 10: case 22: name = "Long"; break;
            case 4: name = "Single"; break;
            case 5: name = "Double"; break;
            case 6: name = "Currency"; break;
            case 7: name = "Date"; break;
            case 8: case 30: case 31: name = "String"; break;
            case 9: name = "Object"; break;
            case 11: name = "Boolean"; break;
            case 12: name = "Variant"; break;
            case 17: name = "Byte"; break;
            case 20: name = "LongLong"; break;
            case 24: case 25: name = null; break;
            case 26: {
                var desc = Read<TYPEDESC>(type.lpValue);
                var inner = KindOf(info, desc);
                // A pointer to an interface is the object itself
                inner.IsPointer |= !IsInterface(info, desc);
                inner.Name = inner.Name ?? "Any";
                return inner;
            }
            case 27: {
                var inner = KindOf(info, Read<TYPEDESC>(type.lpValue));
                inner.IsArray = true;
                return inner;
            }
            case 29: name = TypeName(Referenced(info, (int)(long)type.lpValue)); break;
        }
        return new Kind { Name = name };
    }

    static bool IsInterface(ITypeInfo info, TYPEDESC type) {
        if (type.vt != 29) return false;
        var other = Referenced(info, (int)(long)type.lpValue);
        var attributes = AttributesOf(other);
        switch (attributes.typekind) {
            case TYPEKIND.TKIND_ALIAS: return IsInterface(other, attributes.tdescAlias);
            case TYPEKIND.TKIND_DISPATCH: case TYPEKIND.TKIND_INTERFACE: case TYPEKIND.TKIND_COCLASS: return true;
            default: return false;
        }
    }

    // `_B_str_Left` is the function `Left$`, and `_B_var_Left` is `Left`
    static string Visible(string name) {
        return name.StartsWith("_B_str_") ? name.Substring(7) + "$" : Bracketed(name.StartsWith("_B_var_") ? name.Substring(7) : name);
    }

    // The functions and the variables of an interface, a module or the events of an object
    static void WriteMembers(ITypeInfo info, StringBuilder text, bool isEvent) {
        var attributes = AttributesOf(info);
        // The ones that are about all the parts of a property
        var flags = new Dictionary<string, int>();
        var defaults = new HashSet<string>();
        var names = new string[256];
        for (int index = 0; index < attributes.cFuncs; index++) {
            IntPtr pointer, next;
            int count, other;
            info.GetFuncDesc(index, out pointer);
            var function = Read<FUNCDESC>(pointer);
            info.GetNames(function.memid, names, names.Length, out count);
            if (!Common.Contains(names[0])) {
                var name = Visible(names[0]);
                text.Append("\t" + Header(info, function, name, names.Take(count).ToArray(), isEvent) + "\n");
                var hidden = function.wFuncFlags & 0x41;
                flags[name] = Get(flags, name, 0) | hidden;
                if (function.memid == 0) defaults.Add(name);
                info.GetFuncDesc(Math.Min(index + 1, attributes.cFuncs - 1), out next);
                info.GetNames(Read<FUNCDESC>(next).memid, names, names.Length, out other);
                info.ReleaseFuncDesc(next);
                if (index + 1 == attributes.cFuncs || Visible(names[0]) != name) WriteAttributes(text, name, flags[name], defaults.Contains(name));
            }
            info.ReleaseFuncDesc(pointer);
        }
        for (int index = 0; index < attributes.cVars; index++) {
            IntPtr pointer;
            int count;
            info.GetVarDesc(index, out pointer);
            var variable = Read<VARDESC>(pointer);
            info.GetNames(variable.memid, names, 1, out count);
            var name = Bracketed(names[0]);
            var type = KindOf(info, variable.elemdescVar.tdesc);
            if (variable.varkind == VARKIND.VAR_CONST) {
                var value = ValueOf(Marshal.GetObjectForNativeVariant(variable.desc.lpvarValue));
                var clause = Simple.Contains(type.Name) ? " As " + type.Name : "";
                text.Append("\tConst " + name + clause + (value == null ? "" : " = " + value) + "\n");
            } else {
                text.Append("\tPublic " + ((variable.wVarFlags & 1) != 0 ? "ReadOnly " : "") + Variable(name, type) + "\n");
            }
            // The flags are not the same numbers as for a function
            WriteAttributes(text, name, ((variable.wVarFlags & 0x80) != 0 ? 1 : 0) | (variable.wVarFlags & 0x40), variable.varkind != VARKIND.VAR_CONST && variable.memid == 0);
            info.ReleaseVarDesc(pointer);
        }
    }

    static void WriteAttributes(StringBuilder text, string name, int flags, bool isDefault) {
        name = name.TrimEnd('$');
        if (isDefault) text.Append("\tAttribute " + name + ".VB_UserMemId = 0\n");
        if (flags != 0) text.Append("\tAttribute " + name + ".VB_MemberFlags = \"" + flags.ToString("X") + "\"\n");
    }

    static string Variable(string name, Kind type) { return name + (type.IsArray ? "()" : "") + " As " + (type.Name ?? "Any"); }

    // The first line of a procedure
    static string Header(ITypeInfo info, FUNCDESC function, string name, string[] names, bool isEvent) {
        var result = KindOf(info, function.elemdescFunc.tdesc);
        var parameters = new List<string>();
        int size = Marshal.SizeOf(typeof(ELEMDESC));
        var elements = Enumerable.Range(0, function.cParams).Select(position => Read<ELEMDESC>(function.lprgelemdescParam + position * size)).ToList();
        // The language and the result are not in the code
        var last = elements.FindLastIndex(element => (element.desc.paramdesc.wParamFlags & (PARAMFLAG.PARAMFLAG_FLCID | PARAMFLAG.PARAMFLAG_FRETVAL)) == 0);
        for (int position = 0; position < function.cParams; position++) {
            var use = elements[position].desc.paramdesc.wParamFlags;
            var type = KindOf(info, elements[position].tdesc);
            var isLast = position == last;
            if ((use & PARAMFLAG.PARAMFLAG_FLCID) != 0) continue;
            if ((use & PARAMFLAG.PARAMFLAG_FRETVAL) != 0) { result = type; continue; }
            var parameter = Variable(position + 1 < names.Length ? Bracketed(names[position + 1], BeforeParameter) : isLast ? "RHS" : "Arg" + (position + 1), type);
            // `CallByName` does not say that it accepts any number of values
            if (isLast && type.IsArray && type.Name == "Variant" && type.IsPointer) { parameters.Add("ParamArray " + parameter); continue; }
            var isOptional = (use & PARAMFLAG.PARAMFLAG_FOPT) != 0 || (function.cParamsOpt > 0 && position >= function.cParams - function.cParamsOpt);
            parameters.Add((isOptional ? "Optional " : "") + (type.IsPointer || type.IsArray ? "ByRef " : "ByVal ") + parameter);
        }
        var start = isEvent ? "Event"
            : function.invkind == INVOKEKIND.INVOKE_PROPERTYGET ? "Property Get"
            : function.invkind == INVOKEKIND.INVOKE_PROPERTYPUT ? "Property Let"
            : function.invkind == INVOKEKIND.INVOKE_PROPERTYPUTREF ? "Property Set"
            : result.Name == null ? "Sub" : "Function";
        var hasResult = start == "Function" || start == "Property Get";
        // The name of `Left$` already has the type
        var end = !hasResult || name.EndsWith("$") ? "" : " As " + (result.Name ?? "Any") + (result.IsArray ? "()" : "");
        return start + " " + name + "(" + string.Join(", ", parameters) + ")" + end;
    }

    static string ValueOf(object value) {
        if (value is bool) return (bool)value ? "True" : "False";
        if (value is float || value is double) return ((IFormattable)value).ToString("R", CultureInfo.InvariantCulture);
        var letters = value as string;
        if (letters == null) {
            return value is IFormattable && !(value is DateTime) ? ((IFormattable)value).ToString(null, CultureInfo.InvariantCulture) : null;
        }
        var parts = new List<string>();
        var plain = "";
        foreach (var letter in letters + "\0") {
            if (letter >= ' ' && letter <= '~') { plain += letter == '"' ? "\"\"" : letter.ToString(); continue; }
            if (plain != "") parts.Add("\"" + plain + "\"");
            plain = "";
            parts.Add("ChrW(" + (int)letter + ")");
        }
        // The one that was added at the end
        parts.RemoveAt(parts.Count - 1);
        return parts.Count == 0 ? "\"\"" : string.Join(" & ", parts);
    }

    // `Enum` and `Type`
    static void WriteFields(ITypeInfo info, StringBuilder text, bool isEnum) {
        var names = new string[1];
        for (int index = 0; index < AttributesOf(info).cVars; index++) {
            IntPtr pointer;
            int count;
            info.GetVarDesc(index, out pointer);
            var variable = Read<VARDESC>(pointer);
            info.GetNames(variable.memid, names, 1, out count);
            var name = Bracketed(names[0]);
            text.Append("\t" + (isEnum
                ? name + " = " + ValueOf(Marshal.GetObjectForNativeVariant(variable.desc.lpvarValue))
                : Variable(name, KindOf(info, variable.elemdescVar.tdesc))) + "\n");
            info.ReleaseVarDesc(pointer);
        }
    }

    public static string FromFile(string file) {
        ITypeLib types;
        LoadTypeLibEx(file, 2, out types);
        return Dump(types);
    }

    public static string FromReference(string id, int major, int minor) {
        ITypeLib types;
        var guid = new Guid(id);
        LoadRegTypeLib(ref guid, (short)major, (short)minor, 0, out types);
        return Dump(types);
    }

    static string Dump(ITypeLib types) {
        library = NameOf(types);
        renamed = new Dictionary<string, string>();
        var parts = new List<Part>();
        for (int index = 0; index < types.GetTypeInfoCount(); index++) {
            ITypeInfo info;
            types.GetTypeInfo(index, out info);
            var part = new Part { Info = info, Attributes = AttributesOf(info), Name = NameOf(info) };
            parts.Add(part);
            if (part.Attributes.typekind == TYPEKIND.TKIND_ALIAS && part.Attributes.tdescAlias.vt == 29) {
                var target = Referenced(info, (int)(long)part.Attributes.tdescAlias.lpValue);
                if (LibraryOf(target) == library && NameOf(target).StartsWith("__MIDL_")) renamed[NameOf(target)] = part.Name;
            }
        }
        // The interface of an object is another name of it. When several objects have the same one, they
        // are the same object. `New` does not accept another name, so an object that it can create is
        // never one
        var sameAs = new Dictionary<string, string>();
        foreach (var part in parts.Where(part => part.Attributes.typekind == TYPEKIND.TKIND_COCLASS)) {
            for (int index = 0; index < part.Attributes.cImplTypes; index++) {
                int reference;
                IMPLTYPEFLAGS use;
                part.Info.GetRefTypeOfImplType(index, out reference);
                part.Info.GetImplTypeFlags(index, out use);
                var other = Referenced(part.Info, reference);
                var isDefault = ((int)use & 1) != 0;
                var isSource = ((int)use & 2) != 0;
                if (isDefault && isSource) part.Events = other;
                else if (isDefault) part.Members = other;
                else if (!isSource) part.Others.Add(TypeName(other));
            }
            if (part.Members == null || LibraryOf(part.Members) != library) continue;
            var name = NameOf(part.Members);
            if (!sameAs.ContainsKey(name)) sameAs[name] = part.Name;
            else if (!part.Has(0x2)) sameAs[part.Name] = sameAs[name];
        }
        IntPtr pointer;
        types.GetLibAttr(out pointer);
        var version = Read<TYPELIBATTR>(pointer);
        types.ReleaseTLibAttr(pointer);
        var text = new StringBuilder("' Written by `vba declare`\n");
        text.Append("Attribute VB_Name = \"" + library + "\"\n");
        text.Append("Attribute Lib_Guid = \"" + version.guid.ToString("B").ToUpperInvariant() + "\"\n");
        text.Append("Attribute Lib_Version = \"" + version.wMajorVerNum + "." + version.wMinorVerNum + "\"\n");
        text.Append("Attribute Lib_Closed = True\n");
        var all = new HashSet<string>(parts.Select(part => part.Name));
        foreach (var part in parts) {
            var name = part.Name;
            if (sameAs.ContainsKey(name)) {
                text.Append("\nAlias " + Bracketed(name) + " As " + Bracketed(sameAs[name], Reserved) + "\n");
                continue;
            }
            switch (part.Attributes.typekind) {
                case TYPEKIND.TKIND_ENUM: case TYPEKIND.TKIND_RECORD: {
                    // VBA has no type without a member
                    if (part.Attributes.cVars == 0) goto default;
                    var isEnum = part.Attributes.typekind == TYPEKIND.TKIND_ENUM;
                    var word = isEnum ? "Enum" : "Type";
                    text.Append("\n" + word + " " + Bracketed(Get(renamed, name, name)) + "\n");
                    WriteFields(part.Info, text, isEnum);
                    text.Append("End " + word + "\n");
                    break;
                }
                case TYPEKIND.TKIND_MODULE:
                    text.Append("\nModule " + Bracketed(name) + "\n");
                    WriteMembers(part.Info, text, false);
                    text.Append("End Module\n");
                    break;
                case TYPEKIND.TKIND_DISPATCH: case TYPEKIND.TKIND_INTERFACE: {
                    text.Append("\nClass " + Bracketed(name) + "\n");
                    // `IRange` repeats `Range`. Without its members, nothing is said about it
                    var repeats = name.Length > 2 && name[0] == 'I' && char.IsUpper(name[1]) && (all.Contains(name.Substring(1)) || all.Contains("_" + name.Substring(1)));
                    if (!repeats) {
                        if (part.Has(0x80)) text.Append("\tAttribute Lib_Closed = True\n");
                        WriteMembers(part.Info, text, false);
                    }
                    text.Append("End Class\n");
                    break;
                }
                case TYPEKIND.TKIND_COCLASS:
                    text.Append("\nClass " + Bracketed(name) + "\n");
                    if (part.Has(0x2)) text.Append("\tAttribute VB_Creatable = True\n");
                    if (part.Has(0x8)) text.Append("\tAttribute VB_PredeclaredId = True\n");
                    if (part.Has(0x1)) text.Append("\tAttribute VB_GlobalNameSpace = True\n");
                    if (part.Members != null && ((int)AttributesOf(part.Members).wTypeFlags & 0x80) != 0) text.Append("\tAttribute Lib_Closed = True\n");
                    foreach (var other in part.Others) text.Append("\tImplements " + other + "\n");
                    if (part.Events != null) WriteMembers(part.Events, text, true);
                    if (part.Members != null) WriteMembers(part.Members, text, false);
                    text.Append("End Class\n");
                    break;
                case TYPEKIND.TKIND_ALIAS:
                    if (renamed.ContainsValue(name)) break;
                    var type = name == "LONG_PTR" ? "LongPtr" : KindOf(part.Info, part.Attributes.tdescAlias).Name ?? "Any";
                    text.Append("\nAlias " + Bracketed(name) + " As " + type + "\n");
                    break;
                default:
                    text.Append("\nAlias " + Bracketed(name) + " As Any\n");
                    break;
            }
        }
        // Lines with one name follow each other
        return System.Text.RegularExpressions.Regex.Replace(text.ToString(), "(?<=\nAlias [^\n]*\n)\n(?=Alias )", "");
    }
}
'@ }
$text = if ($File) { [LibraryReader]::FromFile($File) } else { [LibraryReader]::FromReference($Guid, $Major, $Minor) }
[IO.File]::WriteAllText($Output, $text)
