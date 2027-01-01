' Written by parser/vba-check/data/read-libraries.ps1
Attribute VB_Name = "stdole"
Attribute Lib_Guid = "{00020430-0000-0000-C000-000000000046}"
Attribute Lib_Version = "2.0"
Attribute Lib_Closed = True

Type GUID
	Data1 As Any
	Data2 As Any
	Data3 As Any
	Data4 As Any
End Type

Type DISPPARAMS
	rgvarg As Variant
	rgdispidNamedArgs As Long
	cArgs As Any
	cNamedArgs As Any
End Type

Type EXCEPINFO
	wCode As Any
	wReserved As Any
	bstrSource As String
	bstrDescription As String
	bstrHelpFile As String
	dwHelpContext As Any
	pvReserved As Any
	pfnDeferredFillIn As Any
	scode As Long
End Type

Class IUnknown
End Class

Class IDispatch
End Class

Class IEnumVARIANT
	Sub Next(ByVal celt As Any, ByRef rgvar As Variant, ByRef pceltFetched As Any)
	Sub Skip(ByVal celt As Any)
	Sub Reset()
	Sub Clone(ByRef ppenum As IEnumVARIANT)
End Class

Alias OLE_COLOR As Any
Alias OLE_XPOS_PIXELS As Long
Alias OLE_YPOS_PIXELS As Long
Alias OLE_XSIZE_PIXELS As Long
Alias OLE_YSIZE_PIXELS As Long
Alias OLE_XPOS_HIMETRIC As Long
Alias OLE_YPOS_HIMETRIC As Long
Alias OLE_XSIZE_HIMETRIC As Long
Alias OLE_YSIZE_HIMETRIC As Long
Alias OLE_XPOS_CONTAINER As Single
Alias OLE_YPOS_CONTAINER As Single
Alias OLE_XSIZE_CONTAINER As Single
Alias OLE_YSIZE_CONTAINER As Single
Alias OLE_HANDLE As Long
Alias OLE_OPTEXCLUSIVE As Boolean
Alias OLE_CANCELBOOL As Boolean
Alias OLE_ENABLEDEFAULTBOOL As Boolean

Enum OLE_TRISTATE
	Unchecked = 0
	Checked = 1
	Gray = 2
End Enum

Alias FONTNAME As String
Alias FONTSIZE As Currency
Alias FONTBOLD As Boolean
Alias FONTITALIC As Boolean
Alias FONTUNDERSCORE As Boolean
Alias FONTSTRIKETHROUGH As Boolean

Class IFont
End Class

Alias Font As StdFont
Alias IFontDisp As Font

Class StdFont
	Attribute VB_Creatable = True
	Implements IFont
	Event FontChanged(ByVal PropertyName As String)
	Public Name As String
	Attribute Name.VB_UserMemId = 0
	Public Size As Currency
	Public Bold As Boolean
	Public Italic As Boolean
	Public Underline As Boolean
	Public Strikethrough As Boolean
	Public Weight As Integer
	Public Charset As Integer
End Class

Class IPicture
End Class

Alias Picture As StdPicture
Alias IPictureDisp As Picture

Class StdPicture
	Attribute VB_Creatable = True
	Implements IPicture
	Sub Render(ByVal hdc As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal xSrc As OLE_XPOS_HIMETRIC, ByVal ySrc As OLE_YPOS_HIMETRIC, ByVal cxSrc As OLE_XSIZE_HIMETRIC, ByVal cySrc As OLE_YSIZE_HIMETRIC, ByRef prcWBounds As Any)
	Public ReadOnly Handle As OLE_HANDLE
	Attribute Handle.VB_UserMemId = 0
	Public hPal As OLE_HANDLE
	Public ReadOnly Type As Integer
	Public ReadOnly Width As OLE_XSIZE_HIMETRIC
	Public ReadOnly Height As OLE_YSIZE_HIMETRIC
End Class

Enum LoadPictureConstants
	Default = 0
	Monochrome = 1
	VgaColor = 2
	Color = 4
End Enum

Module StdFunctions
	Function LoadPicture(Optional ByVal filename As Variant, Optional ByVal widthDesired As Long, Optional ByVal heightDesired As Long, Optional ByVal flags As LoadPictureConstants) As IPictureDisp
	Sub SavePicture(ByVal Picture As IPictureDisp, ByVal filename As String)
End Module

Class FontEvents
	Sub FontChanged(ByVal PropertyName As String)
End Class

Alias IFontEventsDisp As FontEvents
