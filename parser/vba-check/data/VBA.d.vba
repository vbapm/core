' Written by parser/vba-check/data/read-libraries.ps1
Attribute VB_Name = "VBA"
Attribute Lib_Guid = "{000204EF-0000-0000-C000-000000000046}"
Attribute Lib_Version = "4.2"
Attribute Lib_Closed = True

Enum VbVarType
	vbEmpty = 0
	vbNull = 1
	vbInteger = 2
	vbLong = 3
	vbLongLong = 20
	vbSingle = 4
	vbDouble = 5
	vbCurrency = 6
	vbDate = 7
	vbString = 8
	vbObject = 9
	vbError = 10
	vbBoolean = 11
	vbVariant = 12
	vbDataObject = 13
	vbDecimal = 14
	vbByte = 17
	vbUserDefinedType = 36
	vbArray = 8192
End Enum

Enum VbMsgBoxStyle
	vbOKOnly = 0
	vbOKCancel = 1
	vbAbortRetryIgnore = 2
	vbYesNoCancel = 3
	vbYesNo = 4
	vbRetryCancel = 5
	vbCritical = 16
	vbQuestion = 32
	vbExclamation = 48
	vbInformation = 64
	vbDefaultButton1 = 0
	vbDefaultButton2 = 256
	vbDefaultButton3 = 512
	vbDefaultButton4 = 768
	vbApplicationModal = 0
	vbSystemModal = 4096
	vbMsgBoxHelpButton = 16384
	vbMsgBoxRight = 524288
	vbMsgBoxRtlReading = 1048576
	vbMsgBoxSetForeground = 65536
End Enum

Enum VbMsgBoxResult
	vbOK = 1
	vbCancel = 2
	vbAbort = 3
	vbRetry = 4
	vbIgnore = 5
	vbYes = 6
	vbNo = 7
End Enum

Enum VbFileAttribute
	vbNormal = 0
	vbReadOnly = 1
	vbHidden = 2
	vbSystem = 4
	vbVolume = 8
	vbDirectory = 16
	vbArchive = 32
	vbAlias = 64
End Enum

Enum VbStrConv
	vbUpperCase = 1
	vbLowerCase = 2
	vbProperCase = 3
	vbWide = 4
	vbNarrow = 8
	vbKatakana = 16
	vbHiragana = 32
	vbUnicode = 64
	vbFromUnicode = 128
End Enum

Enum VbDayOfWeek
	vbUseSystemDayOfWeek = 0
	vbSunday = 1
	vbMonday = 2
	vbTuesday = 3
	vbWednesday = 4
	vbThursday = 5
	vbFriday = 6
	vbSaturday = 7
End Enum

Enum VbFirstWeekOfYear
	vbUseSystem = 0
	vbFirstJan1 = 1
	vbFirstFourDays = 2
	vbFirstFullWeek = 3
End Enum

Enum VbIMEStatus
	vbIMENoOp = 0
	vbIMEModeNoControl = 0
	vbIMEOn = 1
	vbIMEModeOn = 1
	vbIMEOff = 2
	vbIMEModeOff = 2
	vbIMEDisable = 3
	vbIMEModeDisable = 3
	vbIMEHiragana = 4
	vbIMEModeHiragana = 4
	vbIMEKatakanaDbl = 5
	vbIMEModeKatakana = 5
	vbIMEKatakanaSng = 6
	vbIMEModeKatakanaHalf = 6
	vbIMEAlphaDbl = 7
	vbIMEModeAlphaFull = 7
	vbIMEAlphaSng = 8
	vbIMEModeAlpha = 8
	vbIMEModeHangulFull = 9
	vbIMEModeHangul = 10
End Enum

Enum VbAppWinStyle
	vbHide = 0
	vbNormalFocus = 1
	vbMinimizedFocus = 2
	vbMaximizedFocus = 3
	vbNormalNoFocus = 4
	vbMinimizedNoFocus = 6
End Enum

Enum VbCompareMethod
	vbBinaryCompare = 0
	vbTextCompare = 1
	vbDatabaseCompare = 2
End Enum

Enum VbCalendar
	vbCalGreg = 0
	vbCalHijri = 1
End Enum

Enum VbDateTimeFormat
	vbGeneralDate = 0
	vbLongDate = 1
	vbShortDate = 2
	vbLongTime = 3
	vbShortTime = 4
End Enum

Enum VbTriState
	vbUseDefault = -2
	vbTrue = -1
	vbFalse = 0
End Enum

Enum VbCallType
	VbMethod = 1
	VbGet = 2
	VbLet = 4
	VbSet = 8
End Enum

Module Constants
	Const vbObjectError As Long = -2147221504
	Const vbNullString As String
	Const vbNullChar As String = ChrW(0)
	Const vbCrLf As String = ChrW(13) & ChrW(10)
	Const vbNewLine As String = ChrW(13) & ChrW(10)
	Const vbCr As String = ChrW(13)
	Const vbLf As String = ChrW(10)
	Const vbBack As String = ChrW(8)
	Const vbFormFeed As String = ChrW(12)
	Const vbTab As String = ChrW(9)
	Const vbVerticalTab As String = ChrW(11)
End Module

Module Strings
	Function Asc(ByVal String As String) As Integer
	Function Chr$(ByVal CharCode As Long)
	Function Chr(ByVal CharCode As Long) As Variant
	Function LCase$(ByVal String As String)
	Function LCase(ByRef String As Variant) As Variant
	Function Mid$(ByVal String As String, ByVal Start As Long, Optional ByRef Length As Variant)
	Function Mid(ByRef String As Variant, ByVal Start As Long, Optional ByRef Length As Variant) As Variant
	Function MidB$(ByVal String As String, ByVal Start As Long, Optional ByRef Length As Variant)
	Function MidB(ByRef String As Variant, ByVal Start As Long, Optional ByRef Length As Variant) As Variant
	Function InStr(Optional ByRef Start As Variant, Optional ByRef String1 As Variant, Optional ByRef String2 As Variant, Optional ByVal Compare As VbCompareMethod) As Variant
	Function InStrB(Optional ByRef Start As Variant, Optional ByRef String1 As Variant, Optional ByRef String2 As Variant, Optional ByVal Compare As VbCompareMethod) As Variant
	Function Left$(ByVal String As String, ByVal Length As Long)
	Function Left(ByRef String As Variant, ByVal Length As Long) As Variant
	Function LeftB$(ByVal String As String, ByVal Length As Long)
	Function LeftB(ByRef String As Variant, ByVal Length As Long) As Variant
	Function LTrim$(ByVal String As String)
	Function LTrim(ByRef String As Variant) As Variant
	Function RightB$(ByVal String As String, ByVal Length As Long)
	Function RightB(ByRef String As Variant, ByVal Length As Long) As Variant
	Function Right$(ByVal String As String, ByVal Length As Long)
	Function Right(ByRef String As Variant, ByVal Length As Long) As Variant
	Function RTrim$(ByVal String As String)
	Function RTrim(ByRef String As Variant) As Variant
	Function Space$(ByVal Number As Long)
	Function Space(ByVal Number As Long) As Variant
	Function StrConv(ByRef String As Variant, ByVal Conversion As VbStrConv, Optional ByVal LocaleID As Long) As Variant
	Function String$(ByVal Number As Long, ByRef Character As Variant)
	Function String(ByVal Number As Long, ByRef Character As Variant) As Variant
	Function Trim$(ByVal String As String)
	Function Trim(ByRef String As Variant) As Variant
	Function UCase$(ByVal String As String)
	Function UCase(ByRef String As Variant) As Variant
	Function StrComp(ByRef String1 As Variant, ByRef String2 As Variant, Optional ByVal Compare As VbCompareMethod) As Variant
	Function Format$(ByRef Expression As Variant, Optional ByRef Format As Variant, Optional ByVal FirstDayOfWeek As VbDayOfWeek, Optional ByVal FirstWeekOfYear As VbFirstWeekOfYear)
	Function Format(ByRef Expression As Variant, Optional ByRef Format As Variant, Optional ByVal FirstDayOfWeek As VbDayOfWeek, Optional ByVal FirstWeekOfYear As VbFirstWeekOfYear) As Variant
	Function Len(ByRef Expression As Variant) As Variant
	Function LenB(ByRef Expression As Variant) As Variant
	Function AscB(ByVal String As String) As Byte
	Function ChrB$(ByVal CharCode As Byte)
	Function ChrB(ByVal CharCode As Byte) As Variant
	Function AscW(ByVal String As String) As Integer
	Function ChrW$(ByVal CharCode As Long)
	Function ChrW(ByVal CharCode As Long) As Variant
	Function FormatDateTime(ByRef Expression As Variant, Optional ByVal NamedFormat As VbDateTimeFormat) As String
	Function FormatNumber(ByRef Expression As Variant, Optional ByVal NumDigitsAfterDecimal As Long, Optional ByVal IncludeLeadingDigit As VbTriState, Optional ByVal UseParensForNegativeNumbers As VbTriState, Optional ByVal GroupDigits As VbTriState) As String
	Function FormatPercent(ByRef Expression As Variant, Optional ByVal NumDigitsAfterDecimal As Long, Optional ByVal IncludeLeadingDigit As VbTriState, Optional ByVal UseParensForNegativeNumbers As VbTriState, Optional ByVal GroupDigits As VbTriState) As String
	Function FormatCurrency(ByRef Expression As Variant, Optional ByVal NumDigitsAfterDecimal As Long, Optional ByVal IncludeLeadingDigit As VbTriState, Optional ByVal UseParensForNegativeNumbers As VbTriState, Optional ByVal GroupDigits As VbTriState) As String
	Function WeekdayName(ByVal Weekday As Long, Optional ByVal Abbreviate As Boolean, Optional ByVal FirstDayOfWeek As VbDayOfWeek) As String
	Function MonthName(ByVal Month As Long, Optional ByVal Abbreviate As Boolean) As String
	Function Replace(ByVal Expression As String, ByVal Find As String, ByVal Replace As String, Optional ByVal Start As Long, Optional ByVal Count As Long, Optional ByVal Compare As VbCompareMethod) As String
	Function StrReverse(ByVal Expression As String) As String
	Function Join(ByRef SourceArray As Variant, Optional ByRef Delimiter As Variant) As String
	Function Filter(ByRef SourceArray As Variant, ByVal Match As String, Optional ByVal Include As Boolean, Optional ByVal Compare As VbCompareMethod) As Variant
	Function InStrRev(ByVal StringCheck As String, ByVal StringMatch As String, Optional ByVal Start As Long, Optional ByVal Compare As VbCompareMethod) As Long
	Function Split(ByVal Expression As String, Optional ByRef Delimiter As Variant, Optional ByVal Limit As Long, Optional ByVal Compare As VbCompareMethod) As Variant
End Module

Module Conversion
	Function Hex$(ByRef Number As Variant)
	Function Hex(ByRef Number As Variant) As Variant
	Function Oct$(ByRef Number As Variant)
	Function Oct(ByRef Number As Variant) As Variant
	Function MacID(ByVal Constant As String) As Long
	Attribute MacID.VB_MemberFlags = "40"
	Function Str$(ByRef Number As Variant)
	Function Str(ByRef Number As Variant) As Variant
	Function Val(ByVal String As String) As Double
	Function CStr(ByRef Expression As Variant) As String
	Function CByte(ByRef Expression As Variant) As Byte
	Function CBool(ByRef Expression As Variant) As Boolean
	Function CCur(ByRef Expression As Variant) As Currency
	Function CDate(ByRef Expression As Variant) As Date
	Function CVDate(ByRef Expression As Variant) As Variant
	Function CInt(ByRef Expression As Variant) As Integer
	Function CLng(ByRef Expression As Variant) As Long
	Function CLngLng(ByRef Expression As Variant) As LongLong
	Function CLngPtr(ByRef Expression As Variant) As LongPtr
	Function CSng(ByRef Expression As Variant) As Single
	Function CDbl(ByRef Expression As Variant) As Double
	Function CVar(ByRef Expression As Variant) As Variant
	Function CVErr(ByRef Expression As Variant) As Variant
	Function Error$(Optional ByRef ErrorNumber As Variant)
	Function Error(Optional ByRef ErrorNumber As Variant) As Variant
	Function Fix(ByRef Number As Variant) As Variant
	Function Int(ByRef Number As Variant) As Variant
	Function CDec(ByRef Expression As Variant) As Variant
End Module

Alias LONG_PTR As LongPtr

Module FileSystem
	Sub ChDir(ByVal Path As String)
	Sub ChDrive(ByVal Drive As String)
	Function EOF(ByVal FileNumber As Integer) As Boolean
	Function FileAttr(ByVal FileNumber As Integer, Optional ByVal ReturnType As Integer) As Long
	Sub FileCopy(ByVal Source As String, ByVal Destination As String)
	Function FileDateTime(ByVal PathName As String) As Variant
	Function FileLen(ByVal PathName As String) As Long
	Function GetAttr(ByVal PathName As String) As VbFileAttribute
	Sub Kill(ByRef PathName As Variant)
	Function Loc(ByVal FileNumber As Integer) As Long
	Function LOF(ByVal FileNumber As Integer) As Long
	Sub MkDir(ByVal Path As String)
	Sub Reset()
	Sub RmDir(ByVal Path As String)
	Function Seek(ByVal FileNumber As Integer) As Long
	Sub SetAttr(ByVal PathName As String, ByVal Attributes As VbFileAttribute)
	Function CurDir$(Optional ByRef Drive As Variant)
	Function CurDir(Optional ByRef Drive As Variant) As Variant
	Function FreeFile(Optional ByRef RangeNumber As Variant) As Integer
	Function Dir(Optional ByRef PathName As Variant, Optional ByVal Attributes As VbFileAttribute) As String
End Module

Module DateTime
	Property Get Date() As Variant
	Property Let Date$(ByVal RHS As String)
	Property Let Date(ByRef RHS As Variant)
	Property Get Date$()
	Function DateSerial(ByVal Year As Integer, ByVal Month As Integer, ByVal Day As Integer) As Variant
	Function DateValue(ByVal Date As String) As Variant
	Function Day(ByRef Date As Variant) As Variant
	Function Hour(ByRef Time As Variant) As Variant
	Function Minute(ByRef Time As Variant) As Variant
	Function Month(ByRef Date As Variant) As Variant
	Property Get Now() As Variant
	Function Second(ByRef Time As Variant) As Variant
	Property Get Time() As Variant
	Property Let Time$(ByVal RHS As String)
	Property Let Time(ByRef RHS As Variant)
	Property Get Time$()
	Property Get Timer() As Single
	Function TimeSerial(ByVal Hour As Integer, ByVal Minute As Integer, ByVal Second As Integer) As Variant
	Function TimeValue(ByVal Time As String) As Variant
	Function Weekday(ByRef Date As Variant, Optional ByVal FirstDayOfWeek As VbDayOfWeek) As Variant
	Function Year(ByRef Date As Variant) As Variant
	Function DateAdd(ByVal Interval As String, ByVal Number As Double, ByRef Date As Variant) As Variant
	Function DateDiff(ByVal Interval As String, ByRef Date1 As Variant, ByRef Date2 As Variant, Optional ByVal FirstDayOfWeek As VbDayOfWeek, Optional ByVal FirstWeekOfYear As VbFirstWeekOfYear) As Variant
	Function DatePart(ByVal Interval As String, ByRef Date As Variant, Optional ByVal FirstDayOfWeek As VbDayOfWeek, Optional ByVal FirstWeekOfYear As VbFirstWeekOfYear) As Variant
	Property Get Calendar() As VbCalendar
	Property Let Calendar(ByVal RHS As VbCalendar)
End Module

Module Information
	Function Erl() As Long
	Attribute Erl.VB_MemberFlags = "40"
	Function Err() As ErrObject
	Function IMEStatus() As VbIMEStatus
	Function IsArray(ByRef VarName As Variant) As Boolean
	Function IsDate(ByRef Expression As Variant) As Boolean
	Function IsEmpty(ByRef Expression As Variant) As Boolean
	Function IsError(ByRef Expression As Variant) As Boolean
	Function IsMissing(ByRef ArgName As Variant) As Boolean
	Function IsNull(ByRef Expression As Variant) As Boolean
	Function IsNumeric(ByRef Expression As Variant) As Boolean
	Function IsObject(ByRef Expression As Variant) As Boolean
	Function TypeName(ByRef VarName As Variant) As String
	Function VarType(ByRef VarName As Variant) As VbVarType
	Function QBColor(ByVal Color As Integer) As Long
	Function RGB(ByVal Red As Integer, ByVal Green As Integer, ByVal Blue As Integer) As Long
End Module

Class ErrObject
	Attribute VB_Creatable = True
	Property Get Number() As Long
	Property Let Number(ByVal RHS As Long)
	Attribute Number.VB_UserMemId = 0
	Property Get Source() As String
	Property Let Source(ByVal RHS As String)
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get HelpContext() As Long
	Property Let HelpContext(ByVal RHS As Long)
	Sub Raise(ByVal Number As Long, Optional ByRef Source As Variant, Optional ByRef Description As Variant, Optional ByRef HelpFile As Variant, Optional ByRef HelpContext As Variant)
	Sub Clear()
	Property Get LastDllError() As Long
End Class

Alias [_ErrObject] As ErrObject

Module Interaction
	Sub AppActivate(ByRef Title As Variant, Optional ByRef Wait As Variant)
	Sub Beep()
	Function CreateObject(ByVal Class As String, Optional ByVal ServerName As String) As Variant
	Function DoEvents() As Integer
	Function GetObject(Optional ByRef PathName As Variant, Optional ByRef Class As Variant) As Variant
	Function InputBox(ByRef Prompt As Variant, Optional ByRef Title As Variant, Optional ByRef Default As Variant, Optional ByRef XPos As Variant, Optional ByRef YPos As Variant, Optional ByRef HelpFile As Variant, Optional ByRef Context As Variant) As String
	Function MacScript(ByVal Script As String) As String
	Attribute MacScript.VB_MemberFlags = "40"
	Function MsgBox(ByRef Prompt As Variant, Optional ByVal Buttons As VbMsgBoxStyle, Optional ByRef Title As Variant, Optional ByRef HelpFile As Variant, Optional ByRef Context As Variant) As VbMsgBoxResult
	Sub SendKeys(ByVal String As String, Optional ByRef Wait As Variant)
	Function Shell(ByRef PathName As Variant, Optional ByVal WindowStyle As VbAppWinStyle) As Double
	Function Partition(ByRef Number As Variant, ByRef Start As Variant, ByRef Stop As Variant, ByRef Interval As Variant) As Variant
	Function Choose(ByVal Index As Single, ParamArray Choice() As Variant) As Variant
	Function Environ(ByRef Expression As Variant) As Variant
	Function Environ$(ByRef Expression As Variant)
	Function Switch(ParamArray VarExpr() As Variant) As Variant
	Function Command() As Variant
	Function Command$()
	Function IIf(ByRef Expression As Variant, ByRef TruePart As Variant, ByRef FalsePart As Variant) As Variant
	Function GetSetting(ByVal AppName As String, ByVal Section As String, ByVal Key As String, Optional ByVal Default As Variant) As String
	Sub SaveSetting(ByVal AppName As String, ByVal Section As String, ByVal Key As String, ByVal Setting As String)
	Sub DeleteSetting(ByVal AppName As String, Optional ByVal Section As Variant, Optional ByVal Key As Variant)
	Function GetAllSettings(ByVal AppName As String, ByVal Section As String) As Variant
	Function CallByName(ByVal Object As Object, ByVal ProcName As String, ByVal CallType As VbCallType, ParamArray Args() As Variant) As Variant
End Module

Module Math
	Function Abs(ByRef Number As Variant) As Variant
	Function Atn(ByVal Number As Double) As Double
	Function Cos(ByVal Number As Double) As Double
	Function Exp(ByVal Number As Double) As Double
	Function Log(ByVal Number As Double) As Double
	Sub Randomize(Optional ByRef Number As Variant)
	Function Rnd(Optional ByRef Number As Variant) As Single
	Function Sin(ByVal Number As Double) As Double
	Function Sqr(ByVal Number As Double) As Double
	Function Tan(ByVal Number As Double) As Double
	Function Sgn(ByRef Number As Variant) As Variant
	Function Round(ByRef Number As Variant, Optional ByVal NumDigitsAfterDecimal As Long) As Variant
End Module

Module Financial
	Function SLN(ByVal Cost As Double, ByVal Salvage As Double, ByVal Life As Double) As Double
	Function SYD(ByVal Cost As Double, ByVal Salvage As Double, ByVal Life As Double, ByVal Period As Double) As Double
	Function DDB(ByVal Cost As Double, ByVal Salvage As Double, ByVal Life As Double, ByVal Period As Double, Optional ByRef Factor As Variant) As Double
	Function IPmt(ByVal Rate As Double, ByVal Per As Double, ByVal NPer As Double, ByVal PV As Double, Optional ByRef FV As Variant, Optional ByRef Due As Variant) As Double
	Function PPmt(ByVal Rate As Double, ByVal Per As Double, ByVal NPer As Double, ByVal PV As Double, Optional ByRef FV As Variant, Optional ByRef Due As Variant) As Double
	Function Pmt(ByVal Rate As Double, ByVal NPer As Double, ByVal PV As Double, Optional ByRef FV As Variant, Optional ByRef Due As Variant) As Double
	Function PV(ByVal Rate As Double, ByVal NPer As Double, ByVal Pmt As Double, Optional ByRef FV As Variant, Optional ByRef Due As Variant) As Double
	Function FV(ByVal Rate As Double, ByVal NPer As Double, ByVal Pmt As Double, Optional ByRef PV As Variant, Optional ByRef Due As Variant) As Double
	Function NPer(ByVal Rate As Double, ByVal Pmt As Double, ByVal PV As Double, Optional ByRef FV As Variant, Optional ByRef Due As Variant) As Double
	Function Rate(ByVal NPer As Double, ByVal Pmt As Double, ByVal PV As Double, Optional ByRef FV As Variant, Optional ByRef Due As Variant, Optional ByRef Guess As Variant) As Double
	Function IRR(ByRef ValueArray() As Double, Optional ByRef Guess As Variant) As Double
	Function MIRR(ByRef ValueArray() As Double, ByVal FinanceRate As Double, ByVal ReinvestRate As Double) As Double
	Function NPV(ByVal Rate As Double, ByRef ValueArray() As Double) As Double
End Module

Module [_HiddenModule]
	Function Array(ParamArray ArgList() As Variant) As Variant
	Function InputB$(ByVal Number As Long, ByVal FileNumber As Integer)
	Function InputB(ByVal Number As Long, ByVal FileNumber As Integer) As Variant
	Function Input$(ByVal Number As Long, ByVal FileNumber As Integer)
	Function Input(ByVal Number As Long, ByVal FileNumber As Integer) As Variant
	Sub Width(ByVal FileNumber As Integer, ByVal Width As Integer)
	Function VarPtr(ByRef Ptr As Any) As LongPtr
	Attribute VarPtr.VB_MemberFlags = "40"
	Function StrPtr(ByVal Ptr As String) As LongPtr
	Attribute StrPtr.VB_MemberFlags = "40"
	Function ObjPtr(ByVal Ptr As Any) As LongPtr
	Attribute ObjPtr.VB_MemberFlags = "40"
End Module

Class [_HiddenInterface]
	Sub LCase()
	Attribute LCase.VB_MemberFlags = "1"
	Sub Left()
	Attribute Left.VB_MemberFlags = "1"
	Sub LTrim()
	Attribute LTrim.VB_MemberFlags = "1"
	Sub Right()
	Attribute Right.VB_MemberFlags = "1"
	Sub RTrim()
	Attribute RTrim.VB_MemberFlags = "1"
	Sub Space()
	Attribute Space.VB_MemberFlags = "1"
	Sub Trim()
	Attribute Trim.VB_MemberFlags = "1"
	Sub String()
	Attribute String.VB_MemberFlags = "1"
	Sub UCase()
	Attribute UCase.VB_MemberFlags = "1"
	Sub Str()
	Attribute Str.VB_MemberFlags = "1"
	Sub Chr()
	Attribute Chr.VB_MemberFlags = "1"
	Sub Date()
	Attribute Date.VB_MemberFlags = "1"
	Sub Time()
	Attribute Time.VB_MemberFlags = "1"
	Sub Hex()
	Attribute Hex.VB_MemberFlags = "1"
	Sub Oct()
	Attribute Oct.VB_MemberFlags = "1"
	Sub LeftB()
	Attribute LeftB.VB_MemberFlags = "1"
	Sub RightB()
	Attribute RightB.VB_MemberFlags = "1"
	Sub Mid()
	Attribute Mid.VB_MemberFlags = "1"
	Sub MidB()
	Attribute MidB.VB_MemberFlags = "1"
	Sub StrConv()
	Attribute StrConv.VB_MemberFlags = "1"
	Sub Error()
	Attribute Error.VB_MemberFlags = "1"
	Sub CurDir()
	Attribute CurDir.VB_MemberFlags = "1"
	Sub Format()
	Attribute Format.VB_MemberFlags = "1"
	Sub Environ()
	Attribute Environ.VB_MemberFlags = "1"
	Sub Command()
	Attribute Command.VB_MemberFlags = "1"
	Sub ChrB()
	Attribute ChrB.VB_MemberFlags = "1"
	Sub ChrW()
	Attribute ChrW.VB_MemberFlags = "1"
End Class

Alias [_Collection] As Collection

Class Collection
	Attribute VB_Creatable = True
	Function Item(ByRef Index As Variant) As Variant
	Attribute Item.VB_UserMemId = 0
	Sub Add(ByRef Item As Variant, Optional ByRef Key As Variant, Optional ByRef Before As Variant, Optional ByRef After As Variant)
	Function Count() As Long
	Sub Remove(ByRef Index As Variant)
	Function [_NewEnum]() As Any
End Class

Alias IRegExp As RegExp
Alias IMatch As Match
Alias IMatchCollection As MatchCollection
Alias ISubMatches As SubMatches

Class RegExp
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Pattern() As String
	Property Let Pattern(ByVal RHS As String)
	Property Get IgnoreCase() As Boolean
	Property Let IgnoreCase(ByVal RHS As Boolean)
	Property Get Global() As Boolean
	Property Let Global(ByVal RHS As Boolean)
	Property Get Multiline() As Boolean
	Property Let Multiline(ByVal RHS As Boolean)
	Function Execute(ByVal sourceString As String) As Object
	Function Test(ByVal sourceString As String) As Boolean
	Function Replace(ByVal sourceString As String, ByVal replaceVar As Variant) As String
End Class

Class Match
	Attribute Lib_Closed = True
	Property Get Value() As String
	Attribute Value.VB_UserMemId = 0
	Property Get FirstIndex() As Long
	Property Get Length() As Long
	Property Get SubMatches() As Object
End Class

Class MatchCollection
	Attribute Lib_Closed = True
	Property Get Item(ByVal Index As Long) As Object
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class SubMatches
	Attribute Lib_Closed = True
	Property Get Item(ByVal Index As Long) As Variant
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Alias VBEGlobal As [Global]

Class Global
	Attribute VB_Creatable = True
	Attribute VB_PredeclaredId = True
	Attribute VB_GlobalNameSpace = True
	Sub Load(ByVal Object As Object)
	Sub Unload(ByVal Object As Object)
	Property Get UserForms() As Object
End Class

Enum VbQueryClose
	vbAppWindows = 2
	vbFormMDIForm = 4
	vbFormCode = 1
	vbFormControlMenu = 0
	vbAppTaskManager = 3
End Enum

Module KeyCodeConstants
	Const vbKeyLButton As Integer = 1
	Const vbKeyRButton As Integer = 2
	Const vbKeyCancel As Integer = 3
	Const vbKeyMButton As Integer = 4
	Const vbKeyBack As Integer = 8
	Const vbKeyTab As Integer = 9
	Const vbKeyClear As Integer = 12
	Const vbKeyReturn As Integer = 13
	Const vbKeyShift As Integer = 16
	Const vbKeyControl As Integer = 17
	Const vbKeyMenu As Integer = 18
	Const vbKeyPause As Integer = 19
	Const vbKeyCapital As Integer = 20
	Const vbKeyEscape As Integer = 27
	Const vbKeySpace As Integer = 32
	Const vbKeyPageUp As Integer = 33
	Const vbKeyPageDown As Integer = 34
	Const vbKeyEnd As Integer = 35
	Const vbKeyHome As Integer = 36
	Const vbKeyLeft As Integer = 37
	Const vbKeyUp As Integer = 38
	Const vbKeyRight As Integer = 39
	Const vbKeyDown As Integer = 40
	Const vbKeySelect As Integer = 41
	Const vbKeyPrint As Integer = 42
	Const vbKeyExecute As Integer = 43
	Const vbKeySnapshot As Integer = 44
	Const vbKeyInsert As Integer = 45
	Const vbKeyDelete As Integer = 46
	Const vbKeyHelp As Integer = 47
	Const vbKeyNumlock As Integer = 144
	Const vbKeyA As Integer = 65
	Const vbKeyB As Integer = 66
	Const vbKeyC As Integer = 67
	Const vbKeyD As Integer = 68
	Const vbKeyE As Integer = 69
	Const vbKeyF As Integer = 70
	Const vbKeyG As Integer = 71
	Const vbKeyH As Integer = 72
	Const vbKeyI As Integer = 73
	Const vbKeyJ As Integer = 74
	Const vbKeyK As Integer = 75
	Const vbKeyL As Integer = 76
	Const vbKeyM As Integer = 77
	Const vbKeyN As Integer = 78
	Const vbKeyO As Integer = 79
	Const vbKeyP As Integer = 80
	Const vbKeyQ As Integer = 81
	Const vbKeyR As Integer = 82
	Const vbKeyS As Integer = 83
	Const vbKeyT As Integer = 84
	Const vbKeyU As Integer = 85
	Const vbKeyV As Integer = 86
	Const vbKeyW As Integer = 87
	Const vbKeyX As Integer = 88
	Const vbKeyY As Integer = 89
	Const vbKeyZ As Integer = 90
	Const vbKey0 As Integer = 48
	Const vbKey1 As Integer = 49
	Const vbKey2 As Integer = 50
	Const vbKey3 As Integer = 51
	Const vbKey4 As Integer = 52
	Const vbKey5 As Integer = 53
	Const vbKey6 As Integer = 54
	Const vbKey7 As Integer = 55
	Const vbKey8 As Integer = 56
	Const vbKey9 As Integer = 57
	Const vbKeyNumpad0 As Integer = 96
	Const vbKeyNumpad1 As Integer = 97
	Const vbKeyNumpad2 As Integer = 98
	Const vbKeyNumpad3 As Integer = 99
	Const vbKeyNumpad4 As Integer = 100
	Const vbKeyNumpad5 As Integer = 101
	Const vbKeyNumpad6 As Integer = 102
	Const vbKeyNumpad7 As Integer = 103
	Const vbKeyNumpad8 As Integer = 104
	Const vbKeyNumpad9 As Integer = 105
	Const vbKeyMultiply As Integer = 106
	Const vbKeyAdd As Integer = 107
	Const vbKeySeparator As Integer = 108
	Const vbKeySubtract As Integer = 109
	Const vbKeyDecimal As Integer = 110
	Const vbKeyDivide As Integer = 111
	Const vbKeyF1 As Integer = 112
	Const vbKeyF2 As Integer = 113
	Const vbKeyF3 As Integer = 114
	Const vbKeyF4 As Integer = 115
	Const vbKeyF5 As Integer = 116
	Const vbKeyF6 As Integer = 117
	Const vbKeyF7 As Integer = 118
	Const vbKeyF8 As Integer = 119
	Const vbKeyF9 As Integer = 120
	Const vbKeyF10 As Integer = 121
	Const vbKeyF11 As Integer = 122
	Const vbKeyF12 As Integer = 123
	Const vbKeyF13 As Integer = 124
	Const vbKeyF14 As Integer = 125
	Const vbKeyF15 As Integer = 126
	Const vbKeyF16 As Integer = 127
End Module

Module ColorConstants
	Const vbBlack As Long = 0
	Const vbRed As Long = 255
	Const vbGreen As Long = 65280
	Const vbYellow As Long = 65535
	Const vbBlue As Long = 16711680
	Const vbMagenta As Long = 16711935
	Const vbCyan As Long = 16776960
	Const vbWhite As Long = 16777215
End Module

Module SystemColorConstants
	Const vbScrollBars As Long = -2147483648
	Const vbDesktop As Long = -2147483647
	Const vbActiveTitleBar As Long = -2147483646
	Const vbInactiveTitleBar As Long = -2147483645
	Const vbMenuBar As Long = -2147483644
	Const vbWindowBackground As Long = -2147483643
	Const vbWindowFrame As Long = -2147483642
	Const vbMenuText As Long = -2147483641
	Const vbWindowText As Long = -2147483640
	Const vbTitleBarText As Long = -2147483639
	Const vbActiveBorder As Long = -2147483638
	Const vbInactiveBorder As Long = -2147483637
	Const vbApplicationWorkspace As Long = -2147483636
	Const vbHighlight As Long = -2147483635
	Const vbHighlightText As Long = -2147483634
	Const vbButtonFace As Long = -2147483633
	Const vbButtonShadow As Long = -2147483632
	Const vbGrayText As Long = -2147483631
	Const vbButtonText As Long = -2147483630
	Const vbInactiveCaptionText As Long = -2147483629
	Const vb3DHighlight As Long = -2147483628
	Const vb3DFace As Long = -2147483633
	Const vbMsgBox As Long = -2147483625
	Const vbMsgBoxText As Long = -2147483624
	Const vb3DShadow As Long = -2147483632
	Const vb3DDKShadow As Long = -2147483627
	Const vb3DLight As Long = -2147483626
	Const vbInfoText As Long = -2147483625
	Const vbInfoBackground As Long = -2147483624
End Module

Alias [_FormShowConstants] As FormShowConstants

Enum FormShowConstants
	vbModeless = 0
	vbModal = 1
End Enum
