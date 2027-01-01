' Written by `vba declare`
Attribute VB_Name = "Access"
Attribute Lib_Guid = "{4AFFC9A0-5F99-101B-AF4E-00AA003F0F07}"
Attribute Lib_Version = "9.0"
Attribute Lib_Closed = True

Module OldConstants
	Const V_EMPTY As Integer = 0
	Const V_NULL As Integer = 1
	Const V_INTEGER As Integer = 2
	Const V_LONG As Integer = 3
	Const V_SINGLE As Integer = 4
	Const V_DOUBLE As Integer = 5
	Const V_CURRENCY As Integer = 6
	Const V_DATE As Integer = 7
	Const V_STRING As Integer = 8
	Const DB_BINARY As Integer = 9
	Const DB_OLE As Integer = 11
	Const DB_NONULLS As Integer = 3
	Const A_TABLE As Integer = 0
	Const A_QUERY As Integer = 1
	Const A_FORM As Integer = 2
	Const A_REPORT As Integer = 3
	Const A_MACRO As Integer = 4
	Const A_MODULE As Integer = 5
	Const A_FORMBAR As Integer = 0
	Const A_FILE As Integer = 0
	Const A_EDITMENU As Integer = 1
	Const A_RECORDSMENU As Integer = 3
	Const A_NEW As Integer = 0
	Const A_SAVEFORM As Integer = 2
	Const A_SAVEFORMAS As Integer = 3
	Const A_SAVERECORD As Integer = 4
	Const A_UNDO As Integer = 0
	Const A_UNDOFIELD As Integer = 1
	Const A_CUT As Integer = 2
	Const A_COPY As Integer = 3
	Const A_PASTE As Integer = 4
	Const A_DELETE As Integer = 6
	Const A_SELECTRECORD As Integer = 7
	Const A_SELECTALLRECORDS As Integer = 8
	Const A_OBJECT As Integer = 14
	Const A_REFRESH As Integer = 2
	Const A_OBJECTVERB As Integer = 0
	Const A_OBJECTUPDATE As Integer = 3
	Const A_ANYWHERE As Integer = 0
	Const A_ENTIRE As Integer = 1
	Const A_START As Integer = 2
	Const A_UP As Integer = 0
	Const A_DOWN As Integer = 1
	Const A_CURRENT As Integer = 1
	Const A_ALL As Integer = 0
	Const A_PREVIOUS As Integer = 0
	Const A_NEXT As Integer = 1
	Const A_FIRST As Integer = 2
	Const A_LAST As Integer = 3
	Const A_GOTO As Integer = 4
	Const A_NEWREC As Integer = 5
	Const A_NORMAL As Integer = 0
	Const A_DESIGN As Integer = 1
	Const A_PREVIEW As Integer = 2
	Const A_FORMDS As Integer = 3
	Const A_ADD As Integer = 0
	Const A_EDIT As Integer = 1
	Const A_READONLY As Integer = 2
	Const A_HIDDEN As Integer = 1
	Const A_ICON As Integer = 2
	Const A_DIALOG As Integer = 3
	Const A_PRINTALL As Integer = 0
	Const A_SELECTION As Integer = 1
	Const A_PAGES As Integer = 2
	Const A_HIGH As Integer = 0
	Const A_MEDIUM As Integer = 1
	Const A_LOW As Integer = 2
	Const A_DRAFT As Integer = 3
	Const A_PROMPT As Integer = 0
	Const A_SAVE As Integer = 1
	Const A_EXIT As Integer = 2
	Const A_IMPORT As Integer = 0
	Const A_EXPORT As Integer = 1
	Const A_ATTACH As Integer = 2
	Const A_IMPORTDELIM As Integer = 0
	Const A_IMPORTFIXED As Integer = 1
	Const A_EXPORTDELIM As Integer = 2
	Const A_EXPORTFIXED As Integer = 3
	Const A_EXPORTMERGE As Integer = 4
	Const OLE_CHANGED As Integer = 0
	Const OLE_SAVED As Integer = 1
	Const OLE_CLOSED As Integer = 2
	Const OLE_RENAMED As Integer = 3
	Const OLE_RELEASE As Integer = 5
	Const SHIFT_MASK As Integer = 1
	Const CTRL_MASK As Integer = 2
	Const ALT_MASK As Integer = 4
	Const LEFT_BUTTON As Integer = 1
	Const RIGHT_BUTTON As Integer = 2
	Const MIDDLE_BUTTON As Integer = 4
	Const DATA_ERRCONTINUE As Integer = 0
	Const DATA_ERRDISPLAY As Integer = 1
	Const DATA_ERRADDED As Integer = 2
	Const LB_INITIALIZE As Integer = 0
	Const LB_OPEN As Integer = 1
	Const LB_GETROWCOUNT As Integer = 3
	Const LB_GETCOLUMNCOUNT As Integer = 4
	Const LB_GETCOLUMNWIDTH As Integer = 5
	Const LB_GETVALUE As Integer = 6
	Const LB_GETFORMAT As Integer = 7
	Const LB_CLOSE As Integer = 8
	Const LB_END As Integer = 9
	Const SYSCMD_INITMETER As Integer = 1
	Const SYSCMD_UPDATEMETER As Integer = 2
	Const SYSCMD_REMOVEMETER As Integer = 3
	Const SYSCMD_SETSTATUS As Integer = 4
	Const SYSCMD_CLEARSTATUS As Integer = 5
	Const SYSCMD_RUNTIME As Integer = 6
	Const SYSCMD_ACCESSVER As Integer = 7
	Const SYSCMD_INIFILE As Integer = 8
	Const SYSCMD_ACCESSDIR As Integer = 9
	Const SYSCMD_GETOBJECTSTATE As Integer = 10
	Const SYSCMD_CLEARHELPTOPIC As Integer = 11
	Const OBJSTATE_OPEN As Integer = 1
	Const OBJSTATE_NEW As Integer = 4
	Const OBJSTATE_DIRTY As Integer = 2
	Const A_DELETE_V2 As Integer = 7
	Const A_SELECTRECORD_V2 As Integer = 8
	Const A_SELECTALLRECORDS_V2 As Integer = 9
	Const A_TOOLBAR_YES As Integer = 0
	Const A_TOOLBAR_WHERE_APPROP As Integer = 1
	Const A_TOOLBAR_NO As Integer = 2
	Const DELETE_OK As Integer = 0
	Const DELETE_CANCEL As Integer = 1
	Const DELETE_USER_CANCEL As Integer = 2
	Const DB_SEC_FRMRPT_READDEF As Long = 4
	Const DB_SEC_FRMRPT_WRITEDEF As Long = 65548
	Const DB_SEC_FRMRPT_EXECUTE As Long = 256
	Const DB_SEC_MAC_READDEF As Long = 10
	Const DB_SEC_MAC_WRITEDEF As Long = 65542
	Const DB_SEC_MAC_EXECUTE As Long = 8
	Const DB_SEC_MOD_READDEF As Long = 2
	Const DB_SEC_MOD_WRITEDEF As Long = 65542
	Const A_MENU_VER1X As Integer = 11
	Const A_MENU_VER20 As Integer = 20
	Const A_FORMATRTF As String = "Rich Text Format (*.rtf)"
	Const A_FORMATXLS As String = "Microsoft Excel (*.xls)"
	Const A_FORMATTXT As String = "MS-DOS Text (*.txt)"
	Const DB_OPEN_TABLE As Long = 1
	Const DB_OPEN_DYNASET As Long = 2
	Const DB_OPEN_SNAPSHOT As Long = 4
	Const DB_DENYWRITE As Long = 1
	Const DB_DENYREAD As Long = 2
	Const DB_READONLY As Long = 4
	Const DB_APPENDONLY As Long = 8
	Const DB_INCONSISTENT As Long = 16
	Const DB_CONSISTENT As Long = 32
	Const DB_SQLPASSTHROUGH As Long = 64
	Const DB_FAILONERROR As Long = 128
	Const DB_FORWARDONLY As Long = 256
	Const DB_OPTIONINIPATH As Long = 1
	Const DB_FIXEDFIELD As Long = 1
	Const DB_VARIABLEFIELD As Long = 2
	Const DB_AUTOINCRFIELD As Long = 16
	Const DB_UPDATABLEFIELD As Long = 32
	Const DB_DESCENDING As Long = 1
	Const DB_BOOLEAN As Long = 1
	Const DB_BYTE As Long = 2
	Const DB_INTEGER As Long = 3
	Const DB_LONG As Long = 4
	Const DB_CURRENCY As Long = 5
	Const DB_SINGLE As Long = 6
	Const DB_DOUBLE As Long = 7
	Const DB_DATE As Long = 8
	Const DB_TEXT As Long = 10
	Const DB_LONGBINARY As Long = 11
	Const DB_MEMO As Long = 12
	Const DB_RELATIONUNIQUE As Long = 1
	Const DB_RELATIONDONTENFORCE As Long = 2
	Const DB_RELATIONINHERITED As Long = 4
	Const DB_RELATIONUPDATECASCADE As Long = 256
	Const DB_RELATIONDELETECASCADE As Long = 4096
	Const DB_RELATIONLEFT As Long = 16777216
	Const DB_RELATIONRIGHT As Long = 33554432
	Const DB_ATTACHEXCLUSIVE As Long = 65536
	Const DB_ATTACHSAVEPWD As Long = 131072
	Const DB_SYSTEMOBJECT As Long = -2147483646
	Const DB_ATTACHEDTABLE As Long = 1073741824
	Const DB_ATTACHEDODBC As Long = 536870912
	Const DB_HIDDENOBJECT As Long = 1
	Const DB_TABLE As Long = 1
	Const DB_QUERYDEF As Long = 5
	Const DB_QSELECT As Long = 0
	Const DB_QACTION As Long = 240
	Const DB_QCROSSTAB As Long = 16
	Const DB_QDELETE As Long = 32
	Const DB_QUPDATE As Long = 48
	Const DB_QAPPEND As Long = 64
	Const DB_QMAKETABLE As Long = 80
	Const DB_QDDL As Long = 96
	Const DB_QSQLPASSTHROUGH As Long = 112
	Const DB_QSETOPERATION As Long = 128
	Const DB_QSPTBULK As Long = 144
	Const DB_UNIQUE As Long = 1
	Const DB_PRIMARY As Long = 2
	Const DB_PROHIBITNULL As Long = 4
	Const DB_IGNORENULL As Long = 8
	Const DB_LANG_ARABIC As String = ";LANGID=0x0401;CP=1256;COUNTRY=0"
	Const DB_LANG_CZECH As String = ";LANGID=0x0405;CP=1250;COUNTRY=0"
	Const DB_LANG_DUTCH As String = ";LANGID=0x0413;CP=1252;COUNTRY=0"
	Const DB_LANG_GENERAL As String = ";LANGID=0x0409;CP=1252;COUNTRY=0"
	Const DB_LANG_GREEK As String = ";LANGID=0x0408;CP=1253;COUNTRY=0"
	Const DB_LANG_HEBREW As String = ";LANGID=0x040D;CP=1255;COUNTRY=0"
	Const DB_LANG_HUNGARIAN As String = ";LANGID=0x040E;CP=1250;COUNTRY=0"
	Const DB_LANG_ICELANDIC As String = ";LANGID=0x040F;CP=1252;COUNTRY=0"
	Const DB_LANG_NORDIC As String = ";LANGID=0x041D;CP=1252;COUNTRY=0"
	Const DB_LANG_NORWDAN As String = ";LANGID=0x0414;CP=1252;COUNTRY=0"
	Const DB_LANG_POLISH As String = ";LANGID=0x0415;CP=1250;COUNTRY=0"
	Const DB_LANG_CYRILLIC As String = ";LANGID=0x0419;CP=1251;COUNTRY=0"
	Const DB_LANG_SPANISH As String = ";LANGID=0x040A;CP=1252;COUNTRY=0"
	Const DB_LANG_SWEDFIN As String = ";LANGID=0x040B;CP=1252;COUNTRY=0"
	Const DB_LANG_TURKISH As String = ";LANGID=0x041F;CP=1254;COUNTRY=0"
	Const DB_VERSION10 As Long = 1
	Const DB_ENCRYPT As Long = 2
	Const DB_DECRYPT As Long = 4
	Const DB_VERSION11 As Long = 8
	Const DB_VERSION20 As Long = 16
	Const DB_SORTARABIC As Long = 267
	Const DB_SORTCYRILLIC As Long = 263
	Const DB_SORTCZECH As Long = 264
	Const DB_SORTDUTCH As Long = 259
	Const DB_SORTGENERAL As Long = 256
	Const DB_SORTGREEK As Long = 269
	Const DB_SORTHEBREW As Long = 268
	Const DB_SORTHUNGARIAN As Long = 265
	Const DB_SORTICELANDIC As Long = 262
	Const DB_SORTNORWDAN As Long = 261
	Const DB_SORTPDXINTL As Long = 4096
	Const DB_SORTPDXNOR As Long = 4098
	Const DB_SORTPDXSWE As Long = 4097
	Const DB_SORTPOLISH As Long = 266
	Const DB_SORTSPANISH As Long = 258
	Const DB_SORTSWEDFIN As Long = 260
	Const DB_SORTTURKISH As Long = 270
	Const DB_SORTUNDEFINED As Long = -1
	Const DB_FREELOCKS As Long = 1
	Const DB_SEC_NOACCESS As Long = 0
	Const DB_SEC_FULLACCESS As Long = 1048575
	Const DB_SEC_DELETE As Long = 65536
	Const DB_SEC_READSEC As Long = 131072
	Const DB_SEC_WRITESEC As Long = 262144
	Const DB_SEC_WRITEOWNER As Long = 524288
	Const DB_SEC_DBCREATE As Long = 1
	Const DB_SEC_DBOPEN As Long = 2
	Const DB_SEC_DBEXCLUSIVE As Long = 4
	Const DB_SEC_CREATE As Long = 1
	Const DB_SEC_READDEF As Long = 4
	Const DB_SEC_WRITEDEF As Long = 65548
	Const DB_SEC_RETRIEVEDATA As Long = 20
	Const DB_SEC_INSERTDATA As Long = 32
	Const DB_SEC_REPLACEDATA As Long = 64
	Const DB_SEC_DELETEDATA As Long = 128
End Module

Module Constants
	Const acDataErrContinue As Integer = 0
	Const acDataErrDisplay As Integer = 1
	Const acDataErrAdded As Integer = 2
	Const acDeleteOK As Integer = 0
	Const acDeleteCancel As Integer = 1
	Const acDeleteUserCancel As Integer = 2
	Const acObjStateOpen As Integer = 1
	Const acObjStateNew As Integer = 4
	Const acObjStateDirty As Integer = 2
	Const acLBInitialize As Integer = 0
	Const acLBOpen As Integer = 1
	Const acLBGetRowCount As Integer = 3
	Const acLBGetColumnCount As Integer = 4
	Const acLBGetColumnWidth As Integer = 5
	Const acLBGetValue As Integer = 6
	Const acLBGetFormat As Integer = 7
	Const acLBClose As Integer = 8
	Const acLBEnd As Integer = 9
	Const acPropCatNA As Integer = 0
	Attribute acPropCatNA.VB_MemberFlags = "40"
	Const acPropCatLayout As Integer = 1
	Attribute acPropCatLayout.VB_MemberFlags = "40"
	Const acPropCatData As Integer = 2
	Attribute acPropCatData.VB_MemberFlags = "40"
	Const acPropCatEvent As Integer = 4
	Attribute acPropCatEvent.VB_MemberFlags = "40"
	Const acPropCatOther As Integer = 8
	Attribute acPropCatOther.VB_MemberFlags = "40"
	Const acPrompt As Integer = 0
	Const acSave As Integer = 1
	Const acExit As Integer = 2
	Const acOLEEither As Integer = 2
	Const acOLECreateEmbed As Integer = 0
	Const acOLECreateNew As Integer = 0
	Const acOLECreateLink As Integer = 1
	Const acOLECreateFromFile As Integer = 1
	Const acOLECopy As Integer = 4
	Const acOLEPaste As Integer = 5
	Const acOLEUpdate As Integer = 6
	Const acOLEActivate As Integer = 7
	Const acOLEClose As Integer = 9
	Const acOLEDelete As Integer = 10
	Const acOLEInsertObjDlg As Integer = 14
	Const acOLEPasteSpecialDlg As Integer = 15
	Const acOLEFetchVerbs As Integer = 17
	Const acOLEDisplayContent As Integer = 0
	Const acOLEDisplayIcon As Integer = 1
	Const acOLELinked As Integer = 0
	Const acOLEEmbedded As Integer = 1
	Const acOLENone As Integer = 3
	Const acOLESizeClip As Integer = 0
	Const acOLESizeStretch As Integer = 1
	Const acOLESizeAutoSize As Integer = 2
	Const acOLESizeZoom As Integer = 3
	Const acOLEUpdateAutomatic As Integer = 0
	Const acOLEUpdateFrozen As Integer = 1
	Const acOLEUpdateManual As Integer = 2
	Const acOLEActivateManual As Integer = 0
	Const acOLEActivateGetFocus As Integer = 1
	Const acOLEActivateDoubleClick As Integer = 2
	Const acOLEVerbPrimary As Integer = 0
	Const acOLEVerbShow As Integer = -1
	Const acOLEVerbOpen As Integer = -2
	Const acOLEVerbHide As Integer = -3
	Const acOLEVerbInPlaceUIActivate As Integer = -4
	Const acOLEVerbInPlaceActivate As Integer = -5
	Const acMenuVer1X As Integer = 11
	Const acMenuVer20 As Integer = 20
	Const acMenuVer70 As Integer = 70
	Const acFormBar As Integer = 0
	Const acFile As Integer = 0
	Const acEditMenu As Integer = 1
	Const acRecordsMenu As Integer = 5
	Const acNew As Integer = 0
	Const acSaveForm As Integer = 4
	Const acSaveFormAs As Integer = 5
	Const acSaveRecord As Integer = 4
	Const acUndo As Integer = 0
	Const acCut As Integer = 1
	Const acCopy As Integer = 2
	Const acPaste As Integer = 3
	Const acDelete As Integer = 6
	Const acSelectRecord As Integer = 8
	Const acSelectAllRecords As Integer = 9
	Const acObject As Integer = 14
	Const acRefresh As Integer = 5
	Const acObjectVerb As Integer = 0
	Const acObjectUpdate As Integer = 3
	Const acFormatRTF As String = "Rich Text Format (*.rtf)"
	Const acFormatXLS As String = "Microsoft Excel (*.xls)"
	Const acFormatTXT As String = "MS-DOS Text (*.txt)"
	Const acFormatHTML As String = "HTML (*.html)"
	Const acFormatIIS As String = "Microsoft IIS (*.htx; *.idc)"
	Attribute acFormatIIS.VB_MemberFlags = "40"
	Const acFormatASP As String = "Microsoft Active Server Pages (*.asp)"
	Attribute acFormatASP.VB_MemberFlags = "40"
	Const acFormatDAP As String = "Microsoft Access Data Access Page (*.htm; *.html)"
	Attribute acFormatDAP.VB_MemberFlags = "40"
	Const acFormatSNP As String = "Snapshot Format (*.snp)"
	Const acFormatPDF As String = "PDF Format (*.pdf)"
	Const acFormatXPS As String = "XPS Format (*.xps)"
	Const acFormatXLSB As String = "Microsoft Excel Binary Workbook (*.xlsb)"
	Const acFormatXLSX As String = "Microsoft Excel Workbook (*.xlsx)"
	Const acSecFrmRptReadDef As Long = 4
	Const acSecFrmRptWriteDef As Long = 65548
	Const acSecFrmRptExecute As Long = 256
	Const acSecMacReadDef As Long = 10
	Const acSecMacWriteDef As Long = 65542
	Const acSecMacExecute As Long = 8
	Const acSecModReadDef As Long = 2
	Const acSecModWriteDef As Long = 65542
	Const acMenuUngray As Integer = 0
	Const acMenuGray As Integer = 1
	Const acMenuUncheck As Integer = 2
	Const acMenuCheck As Integer = 3
	Const acEffectNormal As Integer = 0
	Const acEffectRaised As Integer = 1
	Const acEffectSunken As Integer = 2
	Const acEffectEtched As Integer = 3
	Const acEffectShadow As Integer = 4
	Const acEffectChisel As Integer = 5
	Const acGridlinesNone As Integer = 0
	Const acGridlinesHoriz As Integer = 1
	Const acGridlinesVert As Integer = 2
	Const acGridlinesBoth As Integer = 3
	Const acGridlinesBothV2 As Integer = -1
	Const acFilterByForm As Integer = 0
	Const acFilterAdvanced As Integer = 1
	Const acServerFilterByForm As Integer = 2
	Const acShowAllRecords As Integer = 0
	Const acApplyFilter As Integer = 1
	Const acCloseFilterWindow As Integer = 2
	Const acApplyServerFilter As Integer = 3
	Const acCloseServerFilterWindow As Integer = 4
	Const acShiftMask As Integer = 1
	Const acCtrlMask As Integer = 2
	Const acAltMask As Integer = 4
	Const acLeftButton As Integer = 1
	Const acRightButton As Integer = 2
	Const acMiddleButton As Integer = 4
	Const acOLEChanged As Integer = 0
	Const acOLESaved As Integer = 1
	Const acOLEClosed As Integer = 2
	Const acOLERenamed As Integer = 3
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

Enum AcModuleType
	acStandardModule = 0
	acClassModule = 1
End Enum

Enum AcCloseSave
	acSavePrompt = 0
	acSaveYes = 1
	acSaveNo = 2
End Enum

Enum AcQuitOption
	acQuitPrompt = 0
	acQuitSaveAll = 1
	acQuitSaveNone = 2
End Enum

Enum AcSection
	acDetail = 0
	acHeader = 1
	acFooter = 2
	acPageHeader = 3
	acPageFooter = 4
	acGroupLevel1Header = 5
	acGroupLevel1Footer = 6
	acGroupLevel2Header = 7
	acGroupLevel2Footer = 8
End Enum

Enum AcControlType
	acLabel = 100
	acRectangle = 101
	acLine = 102
	acImage = 103
	acCommandButton = 104
	acOptionButton = 105
	acCheckBox = 106
	acOptionGroup = 107
	acBoundObjectFrame = 108
	acTextBox = 109
	acListBox = 110
	acComboBox = 111
	acSubform = 112
	acObjectFrame = 114
	acPageBreak = 118
	acCustomControl = 119
	acToggleButton = 122
	acTabCtl = 123
	acPage = 124
	acAttachment = 126
	acEmptyCell = 127
	acWebBrowser = 128
	acNavigationControl = 129
	acNavigationButton = 130
	acChart = 133
	acEdgeBrowser = 134
End Enum

Enum AcDataObjectType
	acActiveDataObject = -1
	acDataTable = 0
	acDataQuery = 1
	acDataForm = 2
	acDataReport = 3
	acDataServerView = 7
	acDataStoredProcedure = 9
	acDataFunction = 10
End Enum

Enum AcDataTransferType
	acImport = 0
	acExport = 1
	acLink = 2
End Enum

Enum AcSendObjectType
	acSendNoObject = -1
	acSendTable = 0
	acSendQuery = 1
	acSendForm = 2
	acSendReport = 3
	acSendModule = 5
	acSendDataAccessPage = 6
End Enum

Enum AcObjectType
	acDefault = -1
	acTable = 0
	acQuery = 1
	acForm = 2
	acReport = 3
	acMacro = 4
	acModule = 5
	acDataAccessPage = 6
	acServerView = 7
	acDiagram = 8
	acStoredProcedure = 9
	acFunction = 10
	acDatabaseProperties = 11
	acTableDataMacro = 12
End Enum

Enum AcFindField
	acCurrent = -1
	acAll = 0
End Enum

Enum AcFindMatch
	acAnywhere = 0
	acEntire = 1
	acStart = 2
End Enum

Enum AcFormView
	acNormal = 0
	acDesign = 1
	acPreview = 2
	acFormDS = 3
	acFormPivotTable = 4
	acFormPivotChart = 5
	acLayout = 6
End Enum

Enum AcDataAccessPageView
	acDataAccessPageBrowse = 0
	acDataAccessPageDesign = 1
End Enum

Enum AcOpenDataMode
	acAdd = 0
	acEdit = 1
	acReadOnly = 2
End Enum

Enum AcFormOpenDataMode
	acFormPropertySettings = -1
	acFormAdd = 0
	acFormEdit = 1
	acFormReadOnly = 2
End Enum

Enum AcOutputObjectType
	acOutputTable = 0
	acOutputQuery = 1
	acOutputForm = 2
	acOutputReport = 3
	acOutputModule = 5
	acOutputDataAccessPage = 6
	acOutputServerView = 7
	acOutputStoredProcedure = 9
	acOutputFunction = 10
End Enum

Enum AcPrintQuality
	acHigh = 0
	acMedium = 1
	acLow = 2
	acDraft = 3
End Enum

Enum AcPrintRange
	acPrintAll = 0
	acSelection = 1
	acPages = 2
End Enum

Enum AcRecord
	acPrevious = 0
	acNext = 1
	acFirst = 2
	acLast = 3
	acGoTo = 4
	acNewRec = 5
End Enum

Enum AcSearchDirection
	acUp = 0
	acDown = 1
	acSearchAll = 2
End Enum

Enum AcSysCmdAction
	acSysCmdInitMeter = 1
	acSysCmdUpdateMeter = 2
	acSysCmdRemoveMeter = 3
	acSysCmdSetStatus = 4
	acSysCmdClearStatus = 5
	acSysCmdRuntime = 6
	acSysCmdAccessVer = 7
	acSysCmdIniFile = 8
	acSysCmdAccessDir = 9
	acSysCmdGetObjectState = 10
	acSysCmdClearHelpTopic = 11
	acSysCmdProfile = 12
	acSysCmdGetWorkgroupFile = 13
	acSysCmdCompile = 603
	acSysCmdGetMsoBuildNumber = 715
	acSysCmdGetFullVersion = 720
	acSysCmdGetVersion = 721
	acSysCmdGetFullBuildNumber = 722
	acSysCmdGetChannelName = 723
	acSysCmdGetBitness = 724
	acSysCmdGetBuildNumber = 725
End Enum

Enum AcTextTransferType
	acImportDelim = 0
	acImportFixed = 1
	acExportDelim = 2
	acExportFixed = 3
	acExportMerge = 4
	acLinkDelim = 5
	acLinkFixed = 6
	acImportHTML = 7
	acExportHTML = 8
	acLinkHTML = 9
End Enum

Enum AcView
	acViewNormal = 0
	acViewDesign = 1
	acViewPreview = 2
	acViewPivotTable = 3
	acViewPivotChart = 4
	acViewReport = 5
	acViewLayout = 6
	acViewSql = 7
End Enum

Enum AcWindowMode
	acWindowNormal = 0
	acHidden = 1
	acIcon = 2
	acDialog = 3
End Enum

Enum AcFilterType
	acFilterNormal = 0
	acServerFilter = 1
End Enum

Enum AcSpreadSheetType
	acSpreadsheetTypeExcel3 = 0
	acSpreadsheetTypeLotusWK1 = 2
	acSpreadsheetTypeLotusWK3 = 3
	acSpreadsheetTypeLotusWJ2 = 4
	acSpreadsheetTypeExcel5 = 5
	acSpreadsheetTypeExcel7 = 5
	acSpreadsheetTypeExcel4 = 6
	acSpreadsheetTypeLotusWK4 = 7
	acSpreadsheetTypeExcel97 = 8
	acSpreadsheetTypeExcel8 = 8
	acSpreadsheetTypeExcel9 = 8
	acSpreadsheetTypeExcel12 = 9
	acSpreadsheetTypeExcel12Xml = 10
End Enum

Enum AcImeMode
	acImeModeNoControl = 0
	acImeModeOn = 1
	acImeModeOff = 2
	acImeModeDisable = 3
	acImeModeHiragana = 4
	acImeModeKatakana = 5
	acImeModeKatakanaHalf = 6
	acImeModeAlphaFull = 7
	acImeModeAlpha = 8
	acImeModeHangulFull = 9
	acImeModeHangul = 10
End Enum

Enum AcImeSentenceMode
	acImeSentenceModePhrasePredict = 0
	acImeSentenceModePluralClause = 1
	acImeSentenceModeConversation = 2
	acImeSentenceModeNone = 3
End Enum

Enum AcHyperlinkPart
	acDisplayedValue = 0
	acDisplayText = 1
	acAddress = 2
	acSubAddress = 3
	acScreenTip = 4
	acFullAddress = 5
End Enum

Enum AcProjectType
	acNull = 0
	acADP = 1
	acMDB = 2
End Enum

Enum AcCommand
	acCmdWindowUnhide = 1
	acCmdWindowHide = 2
	acCmdExit = 3
	acCmdCompactDatabase = 4
	acCmdEncryptDecryptDatabase = 5
	acCmdRepairDatabase = 6
	acCmdMakeMDEFile = 7
	acCmdMoreWindows = 8
	acCmdAppRestore = 9
	acCmdAppMaximize = 10
	acCmdAppMinimize = 11
	acCmdAppMove = 12
	acCmdAppSize = 13
	acCmdDocRestore = 14
	acCmdDocMaximize = 15
	acCmdDocMove = 16
	acCmdDocSize = 17
	acCmdRefresh = 18
	acCmdFont = 19
	acCmdSave = 20
	acCmdSaveAs = 21
	acCmdWindowCascade = 22
	acCmdTileVertically = 23
	acCmdWindowArrangeIcons = 24
	acCmdOpenDatabase = 25
	acCmdNewDatabase = 26
	acCmdOLEDDELinks = 27
	acCmdRecordsGoToNew = 28
	acCmdReplace = 29
	acCmdFind = 30
	acCmdRunMacro = 31
	acCmdPageSetup = 32
	acCmdInsertObject = 33
	acCmdDuplicate = 34
	acCmdAboutMicrosoftAccess = 35
	acCmdFormHdrFtr = 36
	acCmdReportHdrFtr = 37
	acCmdPasteAppend = 38
	acCmdInsertFile = 39
	acCmdSelectForm = 40
	acCmdTabOrder = 41
	acCmdFieldList = 42
	acCmdAlignLeft = 43
	acCmdAlignRight = 44
	acCmdAlignTop = 45
	acCmdAlignBottom = 46
	acCmdAlignToGrid = 47
	acCmdSizeToGrid = 48
	acCmdOptions = 49
	acCmdSelectRecord = 50
	acCmdSortingAndGrouping = 51
	acCmdBringToFront = 52
	acCmdSendToBack = 53
	acCmdPrintPreview = 54
	acCmdApplyDefault = 55
	acCmdSetControlDefaults = 56
	acCmdOLEObjectDefaultVerb = 57
	acCmdClose = 58
	acCmdSizeToFit = 59
	acCmdDocMinimize = 60
	acCmdViewRuler = 61
	acCmdSnapToGrid = 62
	acCmdViewGrid = 63
	acCmdPasteSpecial = 64
	acCmdRecordsGoToNext = 65
	acCmdRecordsGoToPrevious = 66
	acCmdRecordsGoToFirst = 67
	acCmdRecordsGoToLast = 68
	acCmdSizeToFitForm = 69
	acCmdEditingAllowed = 70
	acCmdClearGrid = 71
	acCmdJoinProperties = 72
	acCmdQueryTotals = 73
	acCmdQueryTypeCrosstab = 74
	acCmdTableNames = 75
	acCmdQueryParameters = 76
	acCmdFormatCells = 77
	acCmdDataEntry = 78
	acCmdHideColumns = 79
	acCmdUnhideColumns = 80
	acCmdDeleteQueryColumn = 81
	acCmdInsertQueryColumn = 82
	acCmdRemoveTable = 84
	acCmdViewToolbox = 85
	acCmdMacroNames = 86
	acCmdMacroConditions = 87
	acCmdSingleStep = 88
	acCmdQueryTypeSelect = 89
	acCmdQueryTypeUpdate = 90
	acCmdQueryTypeAppend = 91
	acCmdQueryTypeDelete = 92
	acCmdApplyFilterSort = 93
	acCmdQueryTypeMakeTable = 94
	acCmdLoadFromQuery = 95
	acCmdSaveAsQuery = 96
	acCmdSaveRecord = 97
	acCmdAdvancedFilterSort = 99
	acCmdMicrosoftAccessHelpTopics = 100
	acCmdLinkTables = 102
	acCmdUserAndGroupPermissions = 103
	acCmdUserAndGroupAccounts = 104
	acCmdFreezeColumn = 105
	acCmdUnfreezeAllColumns = 106
	acCmdPrimaryKey = 107
	acCmdSubformDatasheet = 108
	acCmdSelectAllRecords = 109
	acCmdViewTables = 110
	acCmdViewQueries = 111
	acCmdViewForms = 112
	acCmdViewReports = 113
	acCmdViewMacros = 114
	acCmdViewModules = 115
	acCmdRowHeight = 116
	acCmdColumnWidth = 117
	acCmdInsertFileIntoModule = 118
	acCmdSaveModuleAsText = 119
	acCmdFindPrevious = 120
	acCmdWindowSplit = 121
	acCmdProcedureDefinition = 122
	acCmdDebugWindow = 123
	acCmdReset = 124
	acCmdCompileAllModules = 125
	acCmdCompileAndSaveAllModules = 126
	acCmdGoContinue = 127
	acCmdStepOver = 128
	acCmdSetNextStatement = 129
	acCmdShowNextStatement = 130
	acCmdToggleBreakpoint = 131
	acCmdClearAllBreakpoints = 132
	acCmdRelationships = 133
	acCmdNewObjectTable = 134
	acCmdNewObjectQuery = 135
	acCmdNewObjectForm = 136
	acCmdNewObjectReport = 137
	acCmdNewObjectMacro = 138
	acCmdNewObjectModule = 139
	acCmdNewObjectClassModule = 140
	acCmdLayoutPreview = 141
	acCmdSaveAsReport = 142
	acCmdRename = 143
	acCmdRemoveFilterSort = 144
	acCmdSaveLayout = 145
	acCmdClearAll = 146
	acCmdHideTable = 147
	acCmdShowDirectRelationships = 148
	acCmdShowAllRelationships = 149
	acCmdCreateRelationship = 150
	acCmdEditRelationship = 151
	acCmdIndexes = 152
	acCmdAlignToShortest = 153
	acCmdAlignToTallest = 154
	acCmdSizeToNarrowest = 155
	acCmdSizeToWidest = 156
	acCmdHorizontalSpacingMakeEqual = 157
	acCmdHorizontalSpacingDecrease = 158
	acCmdHorizontalSpacingIncrease = 159
	acCmdVerticalSpacingMakeEqual = 160
	acCmdVerticalSpacingDecrease = 161
	acCmdVerticalSpacingIncrease = 162
	acCmdSortAscending = 163
	acCmdSortDescending = 164
	acCmdToolbarsCustomize = 165
	acCmdOLEObjectConvert = 167
	acCmdQueryTypeSQLDataDefinition = 168
	acCmdQueryTypeSQLPassThrough = 169
	acCmdViewCode = 170
	acCmdConvertDatabase = 171
	acCmdCallStack = 172
	acCmdSend = 173
	acCmdOutputToExcel = 175
	acCmdOutputToRTF = 176
	acCmdOutputToText = 177
	acCmdInvokeBuilder = 178
	acCmdZoomBox = 179
	acCmdQueryTypeSQLUnion = 180
	acCmdRun = 181
	acCmdPageHdrFtr = 182
	acCmdDesignView = 183
	acCmdSQLView = 184
	acCmdShowTable = 185
	acCmdCloseWindow = 186
	acCmdInsertRows = 187
	acCmdDeleteRows = 188
	acCmdCut = 189
	acCmdCopy = 190
	acCmdPaste = 191
	acCmdAutoDial = 192
	acCmdNewObjectAutoForm = 193
	acCmdNewObjectAutoReport = 194
	acCmdWordMailMerge = 195
	acCmdTestValidationRules = 196
	acCmdControlWizardsToggle = 197
	acCmdEnd = 198
	acCmdRedo = 199
	acCmdObjectBrowser = 200
	acCmdAddWatch = 201
	acCmdEditWatch = 202
	acCmdQuickWatch = 203
	acCmdStepToCursor = 204
	acCmdIndent = 205
	acCmdOutdent = 206
	acCmdFilterByForm = 207
	acCmdFilterBySelection = 208
	acCmdViewLargeIcons = 209
	acCmdViewDetails = 210
	acCmdViewSmallIcons = 211
	acCmdViewList = 212
	acCmdLineUpIcons = 213
	acCmdArrangeIconsByName = 214
	acCmdArrangeIconsByType = 215
	acCmdArrangeIconsByCreated = 216
	acCmdArrangeIconsByModified = 217
	acCmdArrangeIconsAuto = 218
	acCmdCreateShortcut = 219
	acCmdToggleFilter = 220
	acCmdOpenTable = 221
	acCmdInsertPicture = 222
	acCmdDeleteRecord = 223
	acCmdStartupProperties = 224
	acCmdPageNumber = 225
	acCmdDateAndTime = 226
	acCmdChangeToTextBox = 227
	acCmdChangeToLabel = 228
	acCmdChangeToListBox = 229
	acCmdChangeToComboBox = 230
	acCmdChangeToCheckBox = 231
	acCmdChangeToToggleButton = 232
	acCmdChangeToOptionButton = 233
	acCmdChangeToImage = 234
	acCmdAnswerWizard = 235
	acCmdMicrosoftOnTheWeb = 236
	acCmdClearItemDefaults = 237
	acCmdZoom200 = 238
	acCmdZoom150 = 239
	acCmdZoom100 = 240
	acCmdZoom75 = 241
	acCmdZoom50 = 242
	acCmdZoom25 = 243
	acCmdZoom10 = 244
	acCmdFitToWindow = 245
	acCmdPreviewOnePage = 246
	acCmdPreviewTwoPages = 247
	acCmdPreviewFourPages = 248
	acCmdPreviewEightPages = 249
	acCmdPreviewTwelvePages = 250
	acCmdOpenURL = 251
	acCmdOpenStartPage = 252
	acCmdOpenSearchPage = 253
	acCmdRegisterActiveXControls = 254
	acCmdDeleteTab = 255
	acCmdDatabaseProperties = 256
	acCmdImport = 257
	acCmdInsertActiveXControl = 258
	acCmdInsertHyperlink = 259
	acCmdReferences = 260
	acCmdAutoCorrect = 261
	acCmdInsertProcedure = 262
	acCmdCreateReplica = 263
	acCmdSynchronizeNow = 264
	acCmdRecoverDesignMaster = 265
	acCmdResolveConflicts = 266
	acCmdDeleteWatch = 267
	acCmdSpelling = 269
	acCmdAutoFormat = 270
	acCmdDeleteTableColumn = 271
	acCmdInsertTableColumn = 272
	acCmdInsertLookupColumn = 273
	acCmdRenameColumn = 274
	acCmdSetDatabasePassword = 275
	acCmdUserLevelSecurityWizard = 276
	acCmdFilterExcludingSelection = 277
	acCmdQuickPrint = 278
	acCmdConvertMacrosToVisualBasic = 279
	acCmdSaveAllModules = 280
	acCmdFormView = 281
	acCmdDatasheetView = 282
	acCmdAnalyzePerformance = 283
	acCmdAnalyzeTable = 284
	acCmdDocumenter = 285
	acCmdTileHorizontally = 286
	acCmdProperties = 287
	acCmdTransparentBackground = 288
	acCmdTransparentBorder = 289
	acCmdCompileLoadedModules = 290
	acCmdInsertLookupField = 291
	acCmdUndo = 292
	acCmdInsertChart = 293
	acCmdGoBack = 294
	acCmdGoForward = 295
	acCmdStopLoadingPage = 296
	acCmdRefreshPage = 297
	acCmdFavoritesOpen = 298
	acCmdFavoritesAddTo = 299
	acCmdShowOnlyWebToolbar = 300
	acCmdToolbarControlProperties = 301
	acCmdShowMembers = 302
	acCmdListConstants = 303
	acCmdQuickInfo = 304
	acCmdParameterInfo = 305
	acCmdCompleteWord = 306
	acCmdBookmarksToggle = 307
	acCmdBookmarksNext = 308
	acCmdBookmarksPrevious = 309
	acCmdBookmarksClearAll = 310
	acCmdStepOut = 311
	acCmdFindPrevWordUnderCursor = 312
	acCmdFindNextWordUnderCursor = 313
	acCmdObjBrwFindWholeWordOnly = 314
	acCmdObjBrwShowHiddenMembers = 315
	acCmdObjBrwHelp = 316
	acCmdObjBrwViewDefinition = 317
	acCmdObjBrwGroupMembers = 318
	acCmdSelectReport = 319
	acCmdSaveAsHTML = 321
	acCmdSaveAsIDC = 322
	acCmdSaveAsASP = 323
	acCmdPublishDefaults = 324
	acCmdEditHyperlink = 325
	acCmdOpenHyperlink = 326
	acCmdOpenNewHyperlink = 327
	acCmdCopyHyperlink = 328
	acCmdHyperlinkDisplayText = 329
	acCmdTabControlPageOrder = 330
	acCmdInsertPage = 331
	acCmdDeletePage = 332
	acCmdSelectAll = 333
	acCmdCreateMenuFromMacro = 334
	acCmdCreateToolbarFromMacro = 335
	acCmdCreateShortcutMenuFromMacro = 336
	acCmdDelete = 337
	acCmdRunOpenMacro = 338
	acCmdLastPosition = 339
	acCmdPrint = 340
	acCmdFindNext = 341
	acCmdStepInto = 342
	acCmdClearHyperlink = 343
	acCmdDataAccessPageBrowse = 344
	acCmdNewObjectDataAccessPage = 346
	acCmdSelectDataAccessPage = 347
	acCmdViewDataAccessPages = 349
	acCmdNewObjectView = 350
	acCmdNewObjectStoredProcedure = 351
	acCmdNewObjectDiagram = 352
	acCmdViewFieldList = 353
	acCmdViewDiagrams = 354
	acCmdViewStoredProcedures = 355
	acCmdViewViews = 356
	acCmdViewShowPaneSQL = 357
	acCmdViewShowPaneDiagram = 358
	acCmdViewShowPaneGrid = 359
	acCmdViewVerifySQL = 360
	acCmdQueryGroupBy = 361
	acCmdQueryAddToOutput = 362
	acCmdViewTableColumnNames = 363
	acCmdViewTableNameOnly = 364
	acCmdHidePane = 365
	acCmdRemove = 366
	acCmdViewTableColumnProperties = 368
	acCmdViewTableKeys = 369
	acCmdViewTableUserView = 370
	acCmdZoomSelection = 371
	acCmdDiagramNewLabel = 372
	acCmdDiagramAddRelatedTables = 373
	acCmdDiagramShowRelationshipLabels = 374
	acCmdDiagramModifyUserDefinedView = 375
	acCmdDiagramViewPageBreaks = 376
	acCmdDiagramRecalculatePageBreaks = 377
	acCmdDiagramAutosizeSelectedTables = 378
	acCmdDiagramLayoutSelection = 379
	acCmdDiagramLayoutDiagram = 380
	acCmdDiagramNewTable = 381
	acCmdDiagramDeleteRelationship = 382
	acCmdConnection = 383
	acCmdEditTriggers = 384
	acCmdDataAccessPageDesignView = 385
	acCmdPromote = 386
	acCmdGroupByTable = 387
	acCmdDemote = 388
	acCmdSaveAsDataAccessPage = 389
	acCmdMicrosoftScriptEditor = 390
	acCmdWorkgroupAdministrator = 391
	acCmdNewObjectFunction = 394
	acCmdViewFunctions = 395
	acCmdPivotTableView = 396
	acCmdPivotChartView = 397
	acCmdPivotAutoFilter = 398
	acCmdPivotTableSubtotal = 399
	acCmdPivotCollapse = 400
	acCmdPivotExpand = 401
	acCmdPivotTableHideDetails = 402
	acCmdPivotTableShowDetails = 403
	acCmdPivotRefresh = 404
	acCmdPivotTableExportToExcel = 405
	acCmdPivotTableMoveToRowArea = 406
	acCmdPivotTableMoveToColumnArea = 407
	acCmdPivotTableMoveToFilterArea = 408
	acCmdPivotTableMoveToDetailArea = 409
	acCmdPivotTablePromote = 410
	acCmdPivotTableDemote = 411
	acCmdPivotAutoSum = 412
	acCmdPivotAutoCount = 413
	acCmdPivotAutoMin = 414
	acCmdPivotAutoMax = 415
	acCmdPivotAutoAverage = 416
	acCmdPivotAutoStdDev = 417
	acCmdPivotAutoVar = 418
	acCmdPivotAutoStdDevP = 419
	acCmdPivotAutoVarP = 420
	acCmdPivotShowTop1 = 421
	acCmdPivotShowTop2 = 422
	acCmdPivotShowTop5 = 423
	acCmdPivotShowTop10 = 424
	acCmdPivotShowTop25 = 425
	acCmdPivotShowTop1Percent = 426
	acCmdPivotShowTop2Percent = 427
	acCmdPivotShowTop5Percent = 428
	acCmdPivotShowTop10Percent = 429
	acCmdPivotShowTop25Percent = 430
	acCmdPivotShowTopOther = 431
	acCmdPivotShowBottom1 = 432
	acCmdPivotShowBottom2 = 433
	acCmdPivotShowBottom5 = 434
	acCmdPivotShowBottom10 = 435
	acCmdPivotShowBottom25 = 436
	acCmdPivotShowBottom1Percent = 437
	acCmdPivotShowBottom2Percent = 438
	acCmdPivotShowBottom5Percent = 439
	acCmdPivotShowBottom10Percent = 440
	acCmdPivotShowBottom25Percent = 441
	acCmdPivotShowBottomOther = 442
	acCmdPivotTableCreateCalcTotal = 443
	acCmdPivotTableCreateCalcField = 444
	acCmdPivotTableShowAsNormal = 445
	acCmdPivotTablePercentRowTotal = 446
	acCmdPivotTablePercentColumnTotal = 447
	acCmdPivotTablePercentParentRowItem = 448
	acCmdPivotTablePercentParentColumnItem = 449
	acCmdPivotTablePercentGrandTotal = 450
	acCmdPivotTableExpandIndicators = 451
	acCmdPivotDropAreas = 452
	acCmdPivotChartType = 453
	acCmdPivotDelete = 454
	acCmdPivotChartShowLegend = 455
	acCmdPivotChartByRowByColumn = 456
	acCmdPivotChartDrillInto = 457
	acCmdPivotChartMultiplePlots = 458
	acCmdPivotChartMultiplePlotsUnifiedScale = 459
	acCmdPivotChartUndo = 460
	acCmdPivotShowAll = 461
	acCmdSubformFormView = 462
	acCmdSubformDatasheetView = 463
	acCmdSubformPivotTableView = 464
	acCmdSubformPivotChartView = 465
	acCmdWebPagePreview = 466
	acCmdPageProperties = 467
	acCmdDataOutline = 468
	acCmdInsertMovieFromFile = 469
	acCmdInsertPivotTable = 470
	acCmdInsertSpreadsheet = 471
	acCmdInsertUnboundSection = 472
	acCmdWebTheme = 473
	acCmdBackgroundPicture = 474
	acCmdBackgroundSound = 475
	acCmdAlignMiddle = 476
	acCmdAlignCenter = 477
	acCmdAlignmentAndSizing = 478
	acCmdDataAccessPageFieldListRefresh = 479
	acCmdDataAccessPageAddToPage = 480
	acCmdZoom500 = 481
	acCmdZoom1000 = 482
	acCmdPrintRelationships = 483
	acCmdGroupControls = 484
	acCmdUngroupControls = 485
	acCmdWebPageProperties = 486
	acCmdExport = 487
	acCmdOfficeClipboard = 488
	acCmdDeleteTable = 489
	acCmdPasteAsHyperlink = 490
	acCmdNewGroup = 491
	acCmdRenameGroup = 492
	acCmdDeleteGroup = 493
	acCmdAddToNewGroup = 494
	acCmdSubformInNewWindow = 495
	acCmdServerProperties = 496
	acCmdTableCustomView = 497
	acCmdTableAddTable = 498
	acCmdInsertSubdatasheet = 499
	acCmdConditionalFormatting = 500
	acCmdChangeToCommandButton = 501
	acCmdSubdatasheetExpandAll = 504
	acCmdSubdatasheetCollapseAll = 505
	acCmdSubdatasheetRemove = 506
	acCmdServerFilterByForm = 507
	acCmdMaximiumRecords = 508
	acCmdSpeech = 511
	acCmdBackup = 513
	acCmdRestore = 514
	acCmdTransferSQLDatabase = 515
	acCmdCopyDatabaseFile = 516
	acCmdDropSQLDatabase = 517
	acCmdLinkedTableManager = 519
	acCmdDatabaseSplitter = 520
	acCmdSwitchboardManager = 521
	acCmdUpsizingWizard = 522
	acCmdPartialReplicaWizard = 524
	acCmdVisualBasicEditor = 525
	acCmdAddInManager = 526
	acCmdPivotTableClearCustomOrdering = 527
	acCmdPivotTableFilterBySelection = 528
	acCmdPivotTableRemove = 529
	acCmdPivotTableGroupItems = 530
	acCmdPivotTableUngroupItems = 531
	acCmdPivotChartDrillOut = 532
	acCmdShowEnvelope = 533
	acCmdPivotChartSortAscByTotal = 534
	acCmdPivotChartSortDescByTotal = 535
	acCmdViewObjectDependencies = 536
	acCmdPublishDatabase = 537
	acCmdCloseDatabase = 538
	acCmdReportView = 539
	acCmdToggleOffline = 540
	acCmdRefreshData = 541
	acCmdShareOnSharePoint = 542
	acCmdSavedImports = 543
	acCmdImportAttachAccess = 544
	acCmdImportAttachExcel = 545
	acCmdImportAttachText = 546
	acCmdImportAttachSharePointList = 547
	acCmdImportAttachXML = 548
	acCmdImportAttachODBC = 549
	acCmdImportAttachHTML = 550
	acCmdImportAttachOutlook = 551
	acCmdImportAttachdBase = 552
	acCmdImportAttachParadox = 553
	acCmdImportAttachLotus = 554
	acCmdSavedExports = 555
	acCmdExportExcel = 556
	acCmdExportSharePointList = 557
	acCmdExportRTF = 558
	acCmdExportAccess = 559
	acCmdExportText = 560
	acCmdExportXML = 561
	acCmdExportODBC = 562
	acCmdExportSnapShot = 563
	acCmdExportHTML = 564
	acCmdExportdBase = 565
	acCmdExportParadox = 566
	acCmdExportLotus = 567
	acCmdStackedLayout = 568
	acCmdTabularLayout = 569
	acCmdSelectEntireRow = 570
	acCmdSelectEntireColumn = 571
	acCmdMoveColumnCellUp = 572
	acCmdMoveColumnCellDown = 573
	acCmdLayoutGridlinesBoth = 574
	acCmdLayoutGridlinesVertical = 575
	acCmdLayoutGridlinesHorizontal = 576
	acCmdLayoutGridlinesNone = 577
	acCmdLayoutGridlinesCrossHatch = 578
	acCmdLayoutGridlinesTop = 579
	acCmdLayoutGridlinesBottom = 580
	acCmdLayoutGridlinesOutline = 581
	acCmdRemoveFromLayout = 582
	acCmdAddFromOutlook = 583
	acCmdSaveAsOutlookContact = 584
	acCmdInsertLogo = 585
	acCmdInsertTitle = 586
	acCmdPasteFormatting = 587
	acCmdMacroArguments = 588
	acCmdMacroAllActions = 589
	acCmdPrintSelection = 590
	acCmdPublishFixedFormat = 591
	acCmdExportFixedFormat = 592
	acCmdLayoutView = 593
	acCmdNewObjectContinuousForm = 594
	acCmdNewObjectSplitForm = 595
	acCmdNewObjectPivotChart = 596
	acCmdNewObjectPivotTable = 597
	acCmdNewObjectDatasheetForm = 598
	acCmdNewObjectModalForm = 599
	acCmdNewObjectBlankForm = 600
	acCmdNewObjectLabelsReport = 601
	acCmdNewObjectBlankReport = 602
	acCmdNewObjectDesignQuery = 603
	acCmdNewObjectDesignForm = 604
	acCmdNewObjectDesignReport = 605
	acCmdNewObjectDesignTable = 606
	acCmdEditListItems = 607
	acCmdCollectDataViaEmail = 608
	acCmdManageReplies = 609
	acCmdAnchorTopLeft = 610
	acCmdAnchorStretchAcross = 611
	acCmdAnchorTopRight = 612
	acCmdAnchorStretchDown = 613
	acCmdAnchorStretchDownAcross = 614
	acCmdAnchorStretchDownRight = 615
	acCmdAnchorBottomLeft = 616
	acCmdAnchorBottomStretchAcross = 617
	acCmdAnchorBottomRight = 618
	acCmdFilterMenu = 619
	acCmdShowColumnHistory = 620
	acCmdBrowseSharePointList = 621
	acCmdModifySharePointList = 622
	acCmdModifySharePointListAlerts = 623
	acCmdModifySharePointListWorkflow = 624
	acCmdModifySharePointListPermissions = 625
	acCmdRefreshSharePointList = 626
	acCmdDeleteSharePointList = 627
	acCmdControlMarginsNone = 628
	acCmdControlMarginsNarrow = 629
	acCmdControlMarginsMedium = 630
	acCmdControlMarginsWide = 631
	acCmdControlPaddingNone = 632
	acCmdControlPaddingNarrow = 633
	acCmdControlPaddingMedium = 634
	acCmdControlPaddingWide = 635
	acCmdShowDatePicker = 636
	acCmdSetCaption = 637
	acCmdSynchronize = 638
	acCmdDiscardChanges = 639
	acCmdDiscardChangesAndRefresh = 640
	acCmdSharePointSiteRecycleBin = 641
	acCmdToggleCacheListData = 642
	acCmdRemoveFilterFromCurrentColumn = 643
	acCmdRemoveAllFilters = 644
	acCmdRemoveAllSorts = 645
	acCmdCloseAll = 646
	acCmdFieldTemplates = 647
	acCmdApplyAutoFormat1 = 648
	acCmdApplyAutoFormat2 = 649
	acCmdApplyAutoFormat3 = 650
	acCmdApplyAutoFormat4 = 651
	acCmdApplyAutoFormat5 = 652
	acCmdApplyAutoFormat6 = 653
	acCmdApplyAutoFormat7 = 654
	acCmdApplyAutoFormat8 = 655
	acCmdApplyAutoFormat9 = 656
	acCmdApplyAutoFormat10 = 657
	acCmdApplyAutoFormat11 = 658
	acCmdApplyAutoFormat12 = 659
	acCmdApplyAutoFormat13 = 660
	acCmdApplyAutoFormat14 = 661
	acCmdApplyAutoFormat15 = 662
	acCmdApplyAutoFormat16 = 663
	acCmdApplyAutoFormat17 = 664
	acCmdApplyAutoFormat18 = 665
	acCmdApplyAutoFormat19 = 666
	acCmdApplyAutoFormat20 = 667
	acCmdApplyAutoFormat21 = 668
	acCmdApplyAutoFormat22 = 669
	acCmdApplyAutoFormat23 = 670
	acCmdApplyAutoFormat24 = 671
	acCmdApplyAutoFormat25 = 672
	acCmdManageAttachments = 673
	acCmdWorkflowTasks = 674
	acCmdStartNewWorkflow = 675
	acCmdShowMessageBar = 676
	acCmdHideMessageBar = 677
	acCmdLayoutInsertRowAbove = 678
	acCmdLayoutInsertRowBelow = 679
	acCmdLayoutInsertColumnLeft = 680
	acCmdLayoutInsertColumnRight = 681
	acCmdLayoutMergeCells = 682
	acCmdLayoutSplitColumnCell = 683
	acCmdLayoutSplitRowCell = 684
	acCmdShowLogicCatalog = 685
	acCmdSaveAsTemplate = 686
	acCmdSaveDatabaseAsNewTemplatePart = 687
	acCmdSaveSelectionAsNewDataType = 688
	acCmdNewObjectNavigationTop = 689
	acCmdNewObjectNavigationLeft = 690
	acCmdNewObjectNavigationRight = 691
	acCmdNewObjectNavigationTopTop = 692
	acCmdNewObjectNavigationTopLeft = 693
	acCmdNewObjectNavigationTopRight = 694
	acCmdCompatCheckDatabase = 695
	acCmdCompatCheckCurrentObject = 696
	acCmdDesignObject = 697
	acCmdCalculatedColumn = 698
	acCmdSyncWebApplication = 699
	acCmdConvertLinkedTableToLocal = 700
	acCmdNewObjectContinuousFormWeb = 701
	acCmdNewObjectDatasheetFormWeb = 702
	acCmdNewObjectBlankFormWeb = 703
	acCmdNewObjectBlankReportWeb = 704
	acCmdNewObjectAutoFormWeb = 705
	acCmdNewObjectAutoReportWeb = 706
	acCmdNewObjectQueryWeb = 707
	acCmdNewObjectMacroWeb = 708
	acCmdNewObjectNavigationTopWeb = 709
	acCmdNewObjectNavigationLeftWeb = 710
	acCmdNewObjectNavigationRightWeb = 711
	acCmdNewObjectNavigationTopTopWeb = 712
	acCmdNewObjectNavigationTopLeftWeb = 713
	acCmdNewObjectNavigationTopRightWeb = 714
	acCmdSelectEntireLayout = 715
	acCmdPrepareDatabaseForWeb = 716
	acCmdManageTableEvents = 717
	acCmdAddDataMacroAfterInsert = 718
	acCmdAddDataMacroAfterUpdate = 719
	acCmdAddDataMacroAfterDelete = 720
	acCmdAddDataMacroBeforeDelete = 721
	acCmdAddDataMacroBeforeChange = 722
	acCmdAddNamedDataMacro = 723
	acCmdInsertNavigationButton = 724
End Enum

Enum AcShowToolbar
	acToolbarYes = 0
	acToolbarWhereApprop = 1
	acToolbarNo = 2
End Enum

Enum AcFormatConditionType
	acFieldValue = 0
	acExpression = 1
	acFieldHasFocus = 2
	acDataBar = 3
End Enum

Enum AcFormatConditionOperator
	acBetween = 0
	acNotBetween = 1
	acEqual = 2
	acNotEqual = 3
	acGreaterThan = 4
	acLessThan = 5
	acGreaterThanOrEqual = 6
	acLessThanOrEqual = 7
End Enum

Enum AcColorIndex
	acColorIndexBlack = 0
	acColorIndexMaroon = 1
	acColorIndexGreen = 2
	acColorIndexOlive = 3
	acColorIndexDarkBlue = 4
	acColorIndexViolet = 5
	acColorIndexTeal = 6
	acColorIndexGray = 7
	acColorIndexSilver = 8
	acColorIndexRed = 9
	acColorIndexBrightGreen = 10
	acColorIndexYellow = 11
	acColorIndexBlue = 12
	acColorIndexFuschia = 13
	acColorIndexAqua = 14
	acColorIndexWhite = 15
End Enum

Class DoCmd
	Attribute Lib_Closed = True
	Sub AddMenu(ByVal MenuName As Variant, ByVal MenuMacroName As Variant, Optional ByVal StatusBarText As Variant)
	Sub ApplyFilterOld0(Optional ByVal FilterName As Variant, Optional ByVal WhereCondition As Variant)
	Attribute ApplyFilterOld0.VB_MemberFlags = "40"
	Sub Beep()
	Sub CancelEvent()
	Sub Close(Optional ByVal ObjectType As AcObjectType, Optional ByVal ObjectName As Variant, Optional ByVal Save As AcCloseSave)
	Sub CopyObject(Optional ByVal DestinationDatabase As Variant, Optional ByVal NewName As Variant, Optional ByVal SourceObjectType As AcObjectType, Optional ByVal SourceObjectName As Variant)
	Sub DoMenuItem(ByVal MenuBar As Variant, ByVal MenuName As Variant, ByVal Command As Variant, Optional ByVal Subcommand As Variant, Optional ByVal Version As Variant)
	Sub Echo(ByVal EchoOn As Variant, Optional ByVal StatusBarText As Variant)
	Sub FindNext()
	Sub FindRecord(ByVal FindWhat As Variant, Optional ByVal Match As AcFindMatch, Optional ByVal MatchCase As Variant, Optional ByVal Search As AcSearchDirection, Optional ByVal SearchAsFormatted As Variant, Optional ByVal OnlyCurrentField As AcFindField, Optional ByVal FindFirst As Variant)
	Sub GoToControl(ByVal ControlName As Variant)
	Sub GoToPage(ByVal PageNumber As Variant, Optional ByVal Right As Variant, Optional ByVal Down As Variant)
	Sub GoToRecord(Optional ByVal ObjectType As AcDataObjectType, Optional ByVal ObjectName As Variant, Optional ByVal Record As AcRecord, Optional ByVal Offset As Variant)
	Sub Hourglass(ByVal HourglassOn As Variant)
	Sub Maximize()
	Sub Minimize()
	Sub MoveSize(Optional ByVal Right As Variant, Optional ByVal Down As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Sub OpenForm(ByVal FormName As Variant, Optional ByVal View As AcFormView, Optional ByVal FilterName As Variant, Optional ByVal WhereCondition As Variant, Optional ByVal DataMode As AcFormOpenDataMode, Optional ByVal WindowMode As AcWindowMode, Optional ByVal OpenArgs As Variant)
	Sub OpenQuery(ByVal QueryName As Variant, Optional ByVal View As AcView, Optional ByVal DataMode As AcOpenDataMode)
	Sub OpenTable(ByVal TableName As Variant, Optional ByVal View As AcView, Optional ByVal DataMode As AcOpenDataMode)
	Sub PrintOut(Optional ByVal PrintRange As AcPrintRange, Optional ByVal PageFrom As Variant, Optional ByVal PageTo As Variant, Optional ByVal PrintQuality As AcPrintQuality, Optional ByVal Copies As Variant, Optional ByVal CollateCopies As Variant)
	Sub Quit(Optional ByVal Options As AcQuitOption)
	Sub Requery(Optional ByVal ControlName As Variant)
	Sub RepaintObject(Optional ByVal ObjectType As AcObjectType, Optional ByVal ObjectName As Variant)
	Sub Rename(ByVal NewName As Variant, Optional ByVal ObjectType As AcObjectType, Optional ByVal OldName As Variant)
	Sub Restore()
	Sub RunMacro(ByVal MacroName As Variant, Optional ByVal RepeatCount As Variant, Optional ByVal RepeatExpression As Variant)
	Sub RunSQL(ByVal SQLStatement As Variant, Optional ByVal UseTransaction As Variant)
	Sub SelectObject(ByVal ObjectType As AcObjectType, Optional ByVal ObjectName As Variant, Optional ByVal InDatabaseWindow As Variant)
	Sub SetWarnings(ByVal WarningsOn As Variant)
	Sub ShowAllRecords()
	Sub OpenReportOld0(ByVal ReportName As Variant, Optional ByVal View As AcView, Optional ByVal FilterName As Variant, Optional ByVal WhereCondition As Variant)
	Attribute OpenReportOld0.VB_MemberFlags = "40"
	Sub TransferDatabase(Optional ByVal TransferType As AcDataTransferType, Optional ByVal DatabaseType As Variant, Optional ByVal DatabaseName As Variant, Optional ByVal ObjectType As AcObjectType, Optional ByVal Source As Variant, Optional ByVal Destination As Variant, Optional ByVal StructureOnly As Variant, Optional ByVal StoreLogin As Variant)
	Sub TransferSpreadsheet(Optional ByVal TransferType As AcDataTransferType, Optional ByVal SpreadsheetType As AcSpreadSheetType, Optional ByVal TableName As Variant, Optional ByVal FileName As Variant, Optional ByVal HasFieldNames As Variant, Optional ByVal Range As Variant, Optional ByVal UseOA As Variant)
	Sub TransferText(Optional ByVal TransferType As AcTextTransferType, Optional ByVal SpecificationName As Variant, Optional ByVal TableName As Variant, Optional ByVal FileName As Variant, Optional ByVal HasFieldNames As Variant, Optional ByVal HTMLTableName As Variant, Optional ByVal CodePage As Variant)
	Sub OutputToOld0(ByVal ObjectType As AcOutputObjectType, Optional ByVal ObjectName As Variant, Optional ByVal OutputFormat As Variant, Optional ByVal OutputFile As Variant, Optional ByVal AutoStart As Variant, Optional ByVal TemplateFile As Variant)
	Attribute OutputToOld0.VB_MemberFlags = "40"
	Sub DeleteObject(Optional ByVal ObjectType As AcObjectType, Optional ByVal ObjectName As Variant)
	Sub OpenModule(Optional ByVal ModuleName As Variant, Optional ByVal ProcedureName As Variant)
	Sub SendObject(Optional ByVal ObjectType As AcSendObjectType, Optional ByVal ObjectName As Variant, Optional ByVal OutputFormat As Variant, Optional ByVal To As Variant, Optional ByVal Cc As Variant, Optional ByVal Bcc As Variant, Optional ByVal Subject As Variant, Optional ByVal MessageText As Variant, Optional ByVal EditMessage As Variant, Optional ByVal TemplateFile As Variant)
	Sub ShowToolbar(ByVal ToolbarName As Variant, Optional ByVal Show As AcShowToolbar)
	Sub Save(Optional ByVal ObjectType As AcObjectType, Optional ByVal ObjectName As Variant)
	Sub SetMenuItem(ByVal MenuIndex As Variant, Optional ByVal CommandIndex As Variant, Optional ByVal SubcommandIndex As Variant, Optional ByVal Flag As Variant)
	Sub RunCommand(ByVal Command As AcCommand)
	Sub OpenDataAccessPage(ByVal DataAccessPageName As Variant, Optional ByVal View As AcDataAccessPageView)
	Sub OpenView(ByVal ViewName As Variant, Optional ByVal View As AcView, Optional ByVal DataMode As AcOpenDataMode)
	Sub OpenDiagram(ByVal DiagramName As Variant)
	Sub OpenStoredProcedure(ByVal ProcedureName As Variant, Optional ByVal View As AcView, Optional ByVal DataMode As AcOpenDataMode)
	Sub OpenReport(ByVal ReportName As Variant, Optional ByVal View As AcView, Optional ByVal FilterName As Variant, Optional ByVal WhereCondition As Variant, Optional ByVal WindowMode As AcWindowMode, Optional ByVal OpenArgs As Variant)
	Sub OutputToOld1(ByVal ObjectType As AcOutputObjectType, Optional ByVal ObjectName As Variant, Optional ByVal OutputFormat As Variant, Optional ByVal OutputFile As Variant, Optional ByVal AutoStart As Variant, Optional ByVal TemplateFile As Variant, Optional ByVal Encoding As Variant)
	Attribute OutputToOld1.VB_MemberFlags = "40"
	Sub TransferSQLDatabase(ByVal Server As Variant, ByVal Database As Variant, Optional ByVal UseTrustedConnection As Variant, Optional ByVal Login As Variant, Optional ByVal Password As Variant, Optional ByVal TransferCopyData As Variant)
	Sub CopyDatabaseFile(ByVal DatabaseFileName As Variant, Optional ByVal OverwriteExistingFile As Variant, Optional ByVal DisconnectAllUsers As Variant)
	Sub OpenFunction(ByVal FunctionName As Variant, Optional ByVal View As AcView, Optional ByVal DataMode As AcOpenDataMode)
	Sub ApplyFilter(Optional ByVal FilterName As Variant, Optional ByVal WhereCondition As Variant, Optional ByVal ControlName As Variant)
	Sub OutputTo(ByVal ObjectType As AcOutputObjectType, Optional ByVal ObjectName As Variant, Optional ByVal OutputFormat As Variant, Optional ByVal OutputFile As Variant, Optional ByVal AutoStart As Variant, Optional ByVal TemplateFile As Variant, Optional ByVal Encoding As Variant, Optional ByVal OutputQuality As AcExportQuality)
	Sub TransferSharePointList(ByVal TransferType As AcSharePointListTransferType, ByVal SiteAddress As Variant, ByVal ListID As Variant, Optional ByVal ViewID As Variant, Optional ByVal TableName As Variant, Optional ByVal GetLookupDisplayValues As Variant)
	Sub CloseDatabase()
	Sub NavigateTo(Optional ByVal Category As Variant, Optional ByVal Group As Variant)
	Sub SearchForRecord(Optional ByVal ObjectType As AcDataObjectType, Optional ByVal ObjectName As Variant, Optional ByVal Record As AcRecord, Optional ByVal WhereCondition As Variant)
	Sub SetProperty(Optional ByVal ControlName As Variant, Optional ByVal Property As AcProperty, Optional ByVal Value As Variant)
	Sub SingleStep()
	Sub ClearMacroError()
	Sub SetDisplayedCategories(ByVal Show As Variant, Optional ByVal Category As Variant)
	Sub LockNavigationPane(ByVal Lock As Variant)
	Sub RunSavedImportExport(ByVal SavedImportExportName As Variant)
	Sub BrowseTo(ByVal ObjectType As AcBrowseToObjectType, ByVal ObjectName As Variant, Optional ByVal PathtoSubformControl As Variant, Optional ByVal WhereCondition As Variant, Optional ByVal Page As Variant, Optional ByVal DataMode As AcFormOpenDataMode)
	Sub SetParameter(ByVal Name As Variant, ByVal Expression As Variant)
	Sub RunDataMacro(ByVal MacroName As Variant)
	Sub SetOrderBy(ByVal OrderBy As Variant, Optional ByVal ControlName As Variant)
	Sub SetFilter(Optional ByVal FilterName As Variant, Optional ByVal WhereCondition As Variant, Optional ByVal ControlName As Variant)
	Sub RefreshRecord()
End Class

Class [_RecordsetEvents]
	Attribute Lib_Closed = True
	Sub WillChangeField(ByVal cFields As Long, ByVal Fields As Variant, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub FieldChangeComplete(ByVal cFields As Long, ByVal Fields As Variant, ByVal pError As Any, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub WillChangeRecord(ByVal adReason As ADODB.EventReasonEnum, ByVal cRecords As Long, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub RecordChangeComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal cRecords As Long, ByVal pError As Any, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub WillChangeRecordset(ByVal adReason As ADODB.EventReasonEnum, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub RecordsetChangeComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As Any, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub WillMove(ByVal adReason As ADODB.EventReasonEnum, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As Any, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub EndOfRecordset(ByRef fMoreData As Integer, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub FetchProgress(ByVal Progress As Long, ByVal MaxProgress As Long, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
	Sub FetchComplete(ByVal pError As Any, ByRef adStatus As ADODB.EventStatusEnum, ByVal pRecordset As Any)
End Class

Class [_AccessProperty]
	Attribute Lib_Closed = True
	Property Get Properties() As DAO.Properties
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Type() As Integer
	Property Let Type(ByVal RHS As Integer)
	Property Get Inherited() As Boolean
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Category() As Integer
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Properties
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Object
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_FormatCondition] As FormatCondition

Class FormatCondition
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get FontBold() As Boolean
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Type() As AcFormatConditionType
	Property Get Operator() As AcFormatConditionOperator
	Property Get Expression1() As String
	Property Get Expression2() As String
	Sub Modify(ByVal Type As AcFormatConditionType, Optional ByVal Operator As AcFormatConditionOperator, Optional ByVal Expression1 As Variant, Optional ByVal Expression2 As Variant)
	Sub Delete()
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get ShortestBarLimit() As AcFormatBarLimits
	Property Let ShortestBarLimit(ByVal RHS As AcFormatBarLimits)
	Property Get ShortestBarValue() As String
	Property Let ShortestBarValue(ByVal RHS As Variant)
	Property Get LongestBarLimit() As AcFormatBarLimits
	Property Let LongestBarLimit(ByVal RHS As AcFormatBarLimits)
	Property Get LongestBarValue() As String
	Property Let LongestBarValue(ByVal RHS As Variant)
	Property Get ShowBarOnly() As Boolean
	Property Let ShowBarOnly(ByVal RHS As Boolean)
End Class

Class FormatConditions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_FormatCondition]
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal Type As AcFormatConditionType, Optional ByVal Operator As AcFormatConditionOperator, Optional ByVal Expression1 As Variant, Optional ByVal Expression2 As Variant) As [_FormatCondition]
	Sub Delete()
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class [_ItemsSelected]
	Attribute Lib_Closed = True
	Property Get Item(ByVal Index As Variant) As Long
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Children
	Attribute Lib_Closed = True
	Property Get Item(ByVal Index As Variant) As Object
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_AccessField] As AccessField

Class AccessField
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class [__Help]
	Property Get FieldName() As Variant
	Property Let FieldName(ByVal pRet As Variant)
	Property Get DataType() As Variant
	Property Let DataType(ByVal pRet As Variant)
	Property Get Description() As Variant
	Property Let Description(ByVal pRet As Variant)
	Property Get FieldSize() As Variant
	Property Let FieldSize(ByVal pRet As Variant)
	Property Get NewValues() As Variant
	Property Let NewValues(ByVal pRet As Variant)
	Property Get Required() As Variant
	Property Let Required(ByVal pRet As Variant)
	Property Get AllowZeroLength() As Variant
	Property Let AllowZeroLength(ByVal pRet As Variant)
	Property Get Indexed() As Variant
	Property Let Indexed(ByVal pRet As Variant)
	Property Get DisplayControl() As Variant
	Property Let DisplayControl(ByVal pRet As Variant)
	Property Get ReplicationConflictFunction() As Variant
	Property Let ReplicationConflictFunction(ByRef pRet As Variant)
	Property Get ProjectName() As Variant
	Property Let ProjectName(ByRef pRet As Variant)
	Property Get MDE() As Variant
	Property Let MDE(ByRef pRet As Variant)
	Property Get AllowBreakIntoCode() As Variant
	Property Let AllowBreakIntoCode(ByVal pRet As Variant)
	Property Get AllowBuiltInToolbars() As Variant
	Property Let AllowBuiltInToolbars(ByVal pRet As Variant)
	Property Get AllowBypassKey() As Variant
	Property Let AllowBypassKey(ByVal pRet As Variant)
	Property Get AllowFullMenus() As Variant
	Property Let AllowFullMenus(ByVal pRet As Variant)
	Property Get AllowSpecialKeys() As Variant
	Property Let AllowSpecialKeys(ByVal pRet As Variant)
	Property Get AllowToolbarChanges() As Variant
	Property Let AllowToolbarChanges(ByVal pRet As Variant)
	Property Get StartUpForm() As Variant
	Property Let StartUpForm(ByVal pRet As Variant)
	Property Get StartUpMenuBar() As Variant
	Property Let StartUpMenuBar(ByVal pRet As Variant)
	Property Get StartUpShortcutMenuBar() As Variant
	Property Let StartUpShortcutMenuBar(ByVal pRet As Variant)
	Property Get StartUpShowDBWindow() As Variant
	Property Let StartUpShowDBWindow(ByVal pRet As Variant)
	Property Get StartUpShowStatusBar() As Variant
	Property Let StartUpShowStatusBar(ByVal pRet As Variant)
	Property Get AppIcon() As Variant
	Property Let AppIcon(ByVal pRet As Variant)
	Property Get AppTitle() As Variant
	Property Let AppTitle(ByVal pRet As Variant)
	Property Get ODBCConnectStr() As Variant
	Property Let ODBCConnectStr(ByVal pRet As Variant)
	Property Get LogMessages() As Variant
	Property Let LogMessages(ByRef pRet As Variant)
End Class

Alias [_Hyperlink] As Hyperlink

Class Hyperlink
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get SubAddress() As String
	Property Let SubAddress(ByVal RHS As Variant)
	Property Get Address() As String
	Property Let Address(ByVal RHS As Variant)
	Sub AddToFavorites()
	Sub Follow(Optional ByVal NewWindow As Boolean, Optional ByVal AddHistory As Boolean, Optional ByVal ExtraInfo As Variant, Optional ByVal Method As Office.MsoExtraInfoMethod, Optional ByVal HeaderInfo As String)
	Property Get EmailSubject() As String
	Property Let EmailSubject(ByVal RHS As Variant)
	Property Get ScreenTip() As String
	Property Let ScreenTip(ByVal RHS As Variant)
	Property Get TextToDisplay() As String
	Property Let TextToDisplay(ByVal RHS As Variant)
	Sub CreateNewDocument(ByVal FileName As String, ByVal EditNow As Boolean, ByVal Overwrite As Boolean)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Page
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PageIndex() As Integer
	Property Let PageIndex(ByVal RHS As Integer)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Sub SetTabOrder()
End Class

Class Pages
	Attribute Lib_Closed = True
	Property Get Item(ByVal Index As Variant) As Page
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function Add(Optional ByVal Before As Variant) As Page
	Sub Remove(Optional ByVal Item As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Control] As Control

Class Control
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Sub Dropdown()
	Property Get Column(ByVal Index As Long, Optional ByVal Row As Variant) As Variant
	Property Get Selected(ByVal lRow As Long) As Long
	Property Let Selected(ByVal lRow As Long, ByVal RHS As Long)
	Property Get OldValue() As Variant
	Property Get Form() As Form
	Property Get Report() As Report
	Property Get ItemData(ByVal Index As Long) As Variant
	Property Get Object() As Object
	Property Get ObjectVerbs(ByVal Index As Long) As String
	Property Get Properties() As Properties
	Sub Requery()
	Sub SizeToFit()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Property Get ItemsSelected() As [_ItemsSelected]
	Sub SetFocus()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Pages() As Pages
	Property Get Controls() As Children
	Property Get Hyperlink() As [_Hyperlink]
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
End Class

Class [__ControlInReportEvents]
End Class

Class [_ControlInReportEvents]
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Sub Dropdown()
	Property Get Column(ByVal Index As Long, Optional ByVal Row As Variant) As Variant
	Property Get Selected(ByVal lRow As Long) As Long
	Property Let Selected(ByVal lRow As Long, ByVal RHS As Long)
	Property Get OldValue() As Variant
	Property Get Form() As Form
	Property Get Report() As Report
	Property Get ItemData(ByVal Index As Long) As Variant
	Property Get Object() As Object
	Property Get ObjectVerbs(ByVal Index As Long) As String
	Property Get Properties() As Properties
	Sub Requery()
	Sub SizeToFit()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Property Get ItemsSelected() As [_ItemsSelected]
	Sub SetFocus()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Pages() As Pages
	Property Get Controls() As Children
	Property Get Hyperlink() As [_Hyperlink]
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
End Class

Class Controls
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Object
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Label] As Label

Class [_LabelEvents]
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class Label
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get HyperlinkAddress() As String
	Property Let HyperlinkAddress(ByVal RHS As String)
	Property Get HyperlinkSubAddress() As String
	Property Let HyperlinkSubAddress(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Vertical() As Boolean
	Property Let Vertical(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get TextAlign() As Byte
	Property Let TextAlign(ByVal RHS As Byte)
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get NumeralShapes() As Byte
	Property Let NumeralShapes(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get LeftMargin() As Integer
	Property Let LeftMargin(ByVal RHS As Integer)
	Property Get TopMargin() As Integer
	Property Let TopMargin(ByVal RHS As Integer)
	Property Get LineSpacing() As Integer
	Property Let LineSpacing(ByVal RHS As Integer)
	Property Get RightMargin() As Integer
	Property Let RightMargin(ByVal RHS As Integer)
	Property Get BottomMargin() As Integer
	Property Let BottomMargin(ByVal RHS As Integer)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get LayoutID() As Long
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Class [_ChildLabelEvents]
End Class

Class [_ChildLabel]
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get HyperlinkAddress() As String
	Property Let HyperlinkAddress(ByVal RHS As String)
	Property Get HyperlinkSubAddress() As String
	Property Let HyperlinkSubAddress(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Vertical() As Boolean
	Property Let Vertical(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get TextAlign() As Byte
	Property Let TextAlign(ByVal RHS As Byte)
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get NumeralShapes() As Byte
	Property Let NumeralShapes(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get LeftMargin() As Integer
	Property Let LeftMargin(ByVal RHS As Integer)
	Property Get TopMargin() As Integer
	Property Let TopMargin(ByVal RHS As Integer)
	Property Get LineSpacing() As Integer
	Property Let LineSpacing(ByVal RHS As Integer)
	Property Get RightMargin() As Integer
	Property Let RightMargin(ByVal RHS As Integer)
	Property Get BottomMargin() As Integer
	Property Let BottomMargin(ByVal RHS As Integer)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get LayoutID() As Long
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_Rectangle] As Rectangle

Class [_RectangleEvents]
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class Rectangle
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
End Class

Alias [_Line] As Line

Class [_LineEvents]
End Class

Class Line
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get LineSlant() As Boolean
	Property Let LineSlant(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
End Class

Alias [_Image] As Image

Class [_ImageEvents]
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class Image
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get SizeMode() As Byte
	Property Let SizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get HyperlinkAddress() As String
	Property Let HyperlinkAddress(ByVal RHS As String)
	Property Get HyperlinkSubAddress() As String
	Property Let HyperlinkSubAddress(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ImageHeight() As Long
	Property Let ImageHeight(ByVal RHS As Long)
	Property Get ImageWidth() As Long
	Property Let ImageWidth(ByVal RHS As Long)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_CommandButton] As CommandButton

Class [_CommandButtonEvents]
	Sub Click()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class CommandButton
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get Transparent() As Boolean
	Property Let Transparent(ByVal RHS As Boolean)
	Property Get Default() As Boolean
	Property Let Default(ByVal RHS As Boolean)
	Property Get Cancel() As Boolean
	Property Let Cancel(ByVal RHS As Boolean)
	Property Get AutoRepeat() As Boolean
	Property Let AutoRepeat(ByVal RHS As Boolean)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get OnPush() As String
	Property Let OnPush(ByVal RHS As String)
	Property Get HyperlinkAddress() As String
	Property Let HyperlinkAddress(ByVal RHS As String)
	Property Get HyperlinkSubAddress() As String
	Property Let HyperlinkSubAddress(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get CursorOnHover() As AcCursorOnHover
	Property Let CursorOnHover(ByVal RHS As AcCursorOnHover)
	Property Get PictureCaptionArrangement() As AcPictureCaptionArrangement
	Property Let PictureCaptionArrangement(ByVal RHS As AcPictureCaptionArrangement)
	Property Get Alignment() As Byte
	Property Let Alignment(ByVal RHS As Byte)
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get HoverColor() As Long
	Property Let HoverColor(ByVal RHS As Long)
	Property Get HoverThemeColorIndex() As Long
	Property Let HoverThemeColorIndex(ByVal RHS As Long)
	Property Get HoverTint() As Single
	Property Let HoverTint(ByVal RHS As Single)
	Property Get HoverShade() As Single
	Property Let HoverShade(ByVal RHS As Single)
	Property Get HoverForeColor() As Long
	Property Let HoverForeColor(ByVal RHS As Long)
	Property Get HoverForeThemeColorIndex() As Long
	Property Let HoverForeThemeColorIndex(ByVal RHS As Long)
	Property Get HoverForeTint() As Single
	Property Let HoverForeTint(ByVal RHS As Single)
	Property Get HoverForeShade() As Single
	Property Let HoverForeShade(ByVal RHS As Single)
	Property Get PressedColor() As Long
	Property Let PressedColor(ByVal RHS As Long)
	Property Get PressedThemeColorIndex() As Long
	Property Let PressedThemeColorIndex(ByVal RHS As Long)
	Property Get PressedTint() As Single
	Property Let PressedTint(ByVal RHS As Single)
	Property Get PressedShade() As Single
	Property Let PressedShade(ByVal RHS As Single)
	Property Get PressedForeColor() As Long
	Property Let PressedForeColor(ByVal RHS As Long)
	Property Get PressedForeThemeColorIndex() As Long
	Property Let PressedForeThemeColorIndex(ByVal RHS As Long)
	Property Get PressedForeTint() As Single
	Property Let PressedForeTint(ByVal RHS As Single)
	Property Get PressedForeShade() As Single
	Property Let PressedForeShade(ByVal RHS As Single)
	Property Get UseTheme() As Boolean
	Property Let UseTheme(ByVal RHS As Boolean)
	Property Get Shape() As Long
	Property Let Shape(ByVal RHS As Long)
	Property Get Bevel() As Long
	Property Let Bevel(ByVal RHS As Long)
	Property Get Glow() As Long
	Property Let Glow(ByVal RHS As Long)
	Property Get Shadow() As Long
	Property Let Shadow(ByVal RHS As Long)
	Property Get SoftEdges() As Long
	Property Let SoftEdges(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get QuickStyle() As Long
	Property Let QuickStyle(ByVal RHS As Long)
	Property Get QuickStyleMask() As Long
	Property Let QuickStyleMask(ByVal RHS As Long)
	Property Get Gradient() As Long
	Property Let Gradient(ByVal RHS As Long)
End Class

Alias [_OptionButton] As OptionButton

Class [_OptionButtonEvents]
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class OptionButton
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get OptionValue() As Long
	Property Let OptionValue(ByVal RHS As Long)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Class [_OptionButtonInOptionEvents]
	Sub GotFocus()
	Sub LostFocus()
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class [_OptionButtonInOption]
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get OptionValue() As Long
	Property Let OptionValue(ByVal RHS As Long)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_Checkbox] As CheckBox

Class [_CheckBoxEvents]
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class CheckBox
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get OptionValue() As Long
	Property Let OptionValue(ByVal RHS As Long)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Class [_CheckBoxInOptionEvents]
	Sub GotFocus()
	Sub LostFocus()
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class [_CheckBoxInOption]
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get OptionValue() As Long
	Property Let OptionValue(ByVal RHS As Long)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_OptionGroup] As OptionGroup

Class [_OptionGroupEvents]
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class OptionGroup
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
End Class

Alias [_BoundObjectFrame] As BoundObjectFrame

Class [_BoundObjectFrameEvents]
	Sub Updated(ByRef Code As Integer)
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class BoundObjectFrame
	Attribute VB_Creatable = True
	Event Updated(ByRef Code As Integer)
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Object() As Object
	Property Get ObjectVerbs(ByVal Index As Long) As String
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get SizeMode() As Byte
	Property Let SizeMode(ByVal RHS As Byte)
	Property Get Class() As String
	Property Let Class(ByVal RHS As String)
	Property Get SourceDoc() As String
	Property Let SourceDoc(ByVal RHS As String)
	Property Get SourceItem() As String
	Property Let SourceItem(ByVal RHS As String)
	Property Get AutoActivate() As Integer
	Property Let AutoActivate(ByVal RHS As Integer)
	Property Get DisplayType() As Boolean
	Property Let DisplayType(ByVal RHS As Boolean)
	Property Get UpdateOptions() As Integer
	Property Let UpdateOptions(ByVal RHS As Integer)
	Property Get Verb() As Long
	Property Let Verb(ByVal RHS As Long)
	Property Get OLETypeAllowed() As Byte
	Property Let OLETypeAllowed(ByVal RHS As Byte)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get LpOleObject() As Long
	Property Let LpOleObject(ByVal RHS As Long)
	Attribute LpOleObject.VB_MemberFlags = "40"
	Property Get ObjectVerbsCount() As Long
	Property Let ObjectVerbsCount(ByVal RHS As Long)
	Property Get Action() As Integer
	Property Let Action(ByVal RHS As Integer)
	Property Get Scaling() As Byte
	Property Let Scaling(ByVal RHS As Byte)
	Property Get OLEType() As Byte
	Property Let OLEType(ByVal RHS As Byte)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnUpdated() As String
	Property Let OnUpdated(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnUpdatedMacro() As String
	Property Let OnUpdatedMacro(ByVal RHS As String)
	Attribute OnUpdatedMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get VarOleObject() As Variant
	Property Let VarOleObject(ByVal RHS As Variant)
End Class

Alias [_Textbox] As TextBox

Class [_TextBoxEvents]
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Change()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Undo(ByRef Cancel As Integer)
End Class

Class TextBox
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Change()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Undo(ByRef Cancel As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get FormatConditions() As FormatConditions
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get Format() As String
	Property Let Format(ByVal RHS As String)
	Property Get DecimalPlaces() As Byte
	Property Let DecimalPlaces(ByVal RHS As Byte)
	Property Get InputMask() As String
	Property Let InputMask(ByVal RHS As String)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get IMEHold() As Boolean
	Property Let IMEHold(ByVal RHS As Boolean)
	Property Get FuriganaControl() As String
	Property Let FuriganaControl(ByVal RHS As String)
	Property Get PostalAddress() As String
	Property Let PostalAddress(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get EnterKeyBehavior() As Boolean
	Property Let EnterKeyBehavior(ByVal RHS As Boolean)
	Property Get AllowAutoCorrect() As Boolean
	Property Let AllowAutoCorrect(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Vertical() As Boolean
	Property Let Vertical(ByVal RHS As Boolean)
	Property Get FELineBreak() As Boolean
	Property Let FELineBreak(ByVal RHS As Boolean)
	Attribute FELineBreak.VB_MemberFlags = "40"
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get FilterLookup() As Byte
	Property Let FilterLookup(ByVal RHS As Byte)
	Property Get AutoTab() As Boolean
	Property Let AutoTab(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get ScrollBars() As Byte
	Property Let ScrollBars(ByVal RHS As Byte)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get CanGrow() As Boolean
	Property Let CanGrow(ByVal RHS As Boolean)
	Property Get CanShrink() As Boolean
	Property Let CanShrink(ByVal RHS As Boolean)
	Property Get RunningSum() As Byte
	Property Let RunningSum(ByVal RHS As Byte)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get TextAlign() As Byte
	Property Let TextAlign(ByVal RHS As Byte)
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get SelText() As String
	Property Let SelText(ByVal RHS As String)
	Property Get SelStart() As Integer
	Property Let SelStart(ByVal RHS As Integer)
	Property Get SelLength() As Integer
	Property Let SelLength(ByVal RHS As Integer)
	Property Get TextAlignGeneral() As Integer
	Property Let TextAlignGeneral(ByVal RHS As Integer)
	Attribute TextAlignGeneral.VB_MemberFlags = "40"
	Property Get Coltyp() As Long
	Property Let Coltyp(ByVal RHS As Long)
	Attribute Coltyp.VB_MemberFlags = "40"
	Property Get FormatPictureText() As String
	Property Let FormatPictureText(ByVal RHS As String)
	Attribute FormatPictureText.VB_MemberFlags = "40"
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnChange() As String
	Property Let OnChange(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get KeyboardLanguage() As Byte
	Property Let KeyboardLanguage(ByVal RHS As Byte)
	Property Get AllowedText() As Byte
	Property Let AllowedText(ByVal RHS As Byte)
	Attribute AllowedText.VB_MemberFlags = "40"
	Property Get ScrollBarAlign() As Byte
	Property Let ScrollBarAlign(ByVal RHS As Byte)
	Property Get NumeralShapes() As Byte
	Property Let NumeralShapes(ByVal RHS As Byte)
	Property Get IMEMode() As AcImeMode
	Property Let IMEMode(ByVal RHS As AcImeMode)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get IMESentenceMode() As AcImeSentenceMode
	Property Let IMESentenceMode(ByVal RHS As AcImeSentenceMode)
	Property Get LeftMargin() As Integer
	Property Let LeftMargin(ByVal RHS As Integer)
	Property Get TopMargin() As Integer
	Property Let TopMargin(ByVal RHS As Integer)
	Property Get LineSpacing() As Integer
	Property Let LineSpacing(ByVal RHS As Integer)
	Property Get RightMargin() As Integer
	Property Let RightMargin(ByVal RHS As Integer)
	Property Get BottomMargin() As Integer
	Property Let BottomMargin(ByVal RHS As Integer)
	Property Get IsHyperlink() As Boolean
	Property Let IsHyperlink(ByVal RHS As Boolean)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get OnDirty() As String
	Property Let OnDirty(ByVal RHS As String)
	Property Get OnUndo() As String
	Property Let OnUndo(ByVal RHS As String)
	Property Get AsianLineBreak() As Boolean
	Property Let AsianLineBreak(ByVal RHS As Boolean)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get TextFormat() As AcTextFormat
	Property Let TextFormat(ByVal RHS As AcTextFormat)
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnChangeMacro() As String
	Property Let OnChangeMacro(ByVal RHS As String)
	Attribute OnChangeMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get LayoutID() As Long
	Property Get DisplayAsHyperlink() As AcDisplayAsHyperlink
	Property Let DisplayAsHyperlink(ByVal RHS As AcDisplayAsHyperlink)
	Property Get ShowDatePicker() As Integer
	Property Let ShowDatePicker(ByVal RHS As Integer)
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_ListBox] As ListBox

Class [_ListBoxEvents]
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class ListBox
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get Column(ByVal Index As Long, Optional ByVal Row As Variant) As Variant
	Property Get Selected(ByVal lRow As Long) As Long
	Property Let Selected(ByVal lRow As Long, ByVal RHS As Long)
	Property Get OldValue() As Variant
	Property Get ItemData(ByVal Index As Long) As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Property Get ItemsSelected() As [_ItemsSelected]
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get RowSourceType() As String
	Property Let RowSourceType(ByVal RHS As String)
	Property Get RowSource() As String
	Property Let RowSource(ByVal RHS As String)
	Property Get ColumnCount() As Integer
	Property Let ColumnCount(ByVal RHS As Integer)
	Property Get ColumnHeads() As Boolean
	Property Let ColumnHeads(ByVal RHS As Boolean)
	Property Get ColumnWidths() As String
	Property Let ColumnWidths(ByVal RHS As String)
	Property Get BoundColumn() As Long
	Property Let BoundColumn(ByVal RHS As Long)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get IMEHold() As Boolean
	Property Let IMEHold(ByVal RHS As Boolean)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get MultiSelect() As Byte
	Property Let MultiSelect(ByVal RHS As Byte)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ListCount() As Long
	Property Let ListCount(ByVal RHS As Long)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get ScrollBarAlign() As Byte
	Property Let ScrollBarAlign(ByVal RHS As Byte)
	Property Get TextAlign() As Byte
	Property Let TextAlign(ByVal RHS As Byte)
	Attribute TextAlign.VB_MemberFlags = "40"
	Property Get NumeralShapes() As Byte
	Property Let NumeralShapes(ByVal RHS As Byte)
	Property Get IMEMode() As AcImeMode
	Property Let IMEMode(ByVal RHS As AcImeMode)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get IMESentenceMode() As AcImeSentenceMode
	Property Let IMESentenceMode(ByVal RHS As AcImeSentenceMode)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Sub AddItem(ByVal Item As String, Optional ByVal Index As Variant)
	Sub RemoveItem(ByVal Index As Variant)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get AllowValueListEdits() As Boolean
	Property Let AllowValueListEdits(ByVal RHS As Boolean)
	Property Get ListItemsEditForm() As String
	Property Let ListItemsEditForm(ByVal RHS As String)
	Property Get InheritValueList() As Boolean
	Property Let InheritValueList(ByVal RHS As Boolean)
	Property Get LayoutID() As Long
	Property Get ShowOnlyRowSourceValues() As Boolean
	Property Let ShowOnlyRowSourceValues(ByVal RHS As Boolean)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_Combobox] As ComboBox

Class [_ComboBoxEvents]
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Change()
	Sub NotInList(ByRef NewData As String, ByRef Response As Integer)
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Undo(ByRef Cancel As Integer)
End Class

Class ComboBox
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Change()
	Event NotInList(ByRef NewData As String, ByRef Response As Integer)
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Undo(ByRef Cancel As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Sub Dropdown()
	Property Get Column(ByVal Index As Long, Optional ByVal Row As Variant) As Variant
	Property Get OldValue() As Variant
	Property Get ItemData(ByVal Index As Long) As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get FormatConditions() As FormatConditions
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get Format() As String
	Property Let Format(ByVal RHS As String)
	Property Get DecimalPlaces() As Byte
	Property Let DecimalPlaces(ByVal RHS As Byte)
	Property Get InputMask() As String
	Property Let InputMask(ByVal RHS As String)
	Property Get RowSourceType() As String
	Property Let RowSourceType(ByVal RHS As String)
	Property Get RowSource() As String
	Property Let RowSource(ByVal RHS As String)
	Property Get ColumnCount() As Integer
	Property Let ColumnCount(ByVal RHS As Integer)
	Property Get ColumnHeads() As Boolean
	Property Let ColumnHeads(ByVal RHS As Boolean)
	Property Get ColumnWidths() As String
	Property Let ColumnWidths(ByVal RHS As String)
	Property Get BoundColumn() As Long
	Property Let BoundColumn(ByVal RHS As Long)
	Property Get ListRows() As Integer
	Property Let ListRows(ByVal RHS As Integer)
	Property Get ListWidth() As String
	Property Let ListWidth(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get LimitToList() As Boolean
	Property Let LimitToList(ByVal RHS As Boolean)
	Property Get AutoExpand() As Boolean
	Property Let AutoExpand(ByVal RHS As Boolean)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get IMEHold() As Boolean
	Property Let IMEHold(ByVal RHS As Boolean)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get AllowAutoCorrect() As Boolean
	Property Let AllowAutoCorrect(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get TextAlign() As Byte
	Property Let TextAlign(ByVal RHS As Byte)
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get SelText() As String
	Property Let SelText(ByVal RHS As String)
	Property Get SelStart() As Integer
	Property Let SelStart(ByVal RHS As Integer)
	Property Get SelLength() As Integer
	Property Let SelLength(ByVal RHS As Integer)
	Property Get TextAlignGeneral() As Integer
	Property Let TextAlignGeneral(ByVal RHS As Integer)
	Attribute TextAlignGeneral.VB_MemberFlags = "40"
	Property Get FormatPictureText() As String
	Property Let FormatPictureText(ByVal RHS As String)
	Attribute FormatPictureText.VB_MemberFlags = "40"
	Property Get Coltyp() As Long
	Property Let Coltyp(ByVal RHS As Long)
	Attribute Coltyp.VB_MemberFlags = "40"
	Property Get ListCount() As Long
	Property Let ListCount(ByVal RHS As Long)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnChange() As String
	Property Let OnChange(ByVal RHS As String)
	Property Get OnNotInList() As String
	Property Let OnNotInList(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get KeyboardLanguage() As Byte
	Property Let KeyboardLanguage(ByVal RHS As Byte)
	Property Get AllowedText() As Byte
	Property Let AllowedText(ByVal RHS As Byte)
	Attribute AllowedText.VB_MemberFlags = "40"
	Property Get ScrollBarAlign() As Byte
	Property Let ScrollBarAlign(ByVal RHS As Byte)
	Property Get NumeralShapes() As Byte
	Property Let NumeralShapes(ByVal RHS As Byte)
	Property Get IMEMode() As AcImeMode
	Property Let IMEMode(ByVal RHS As AcImeMode)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get IMESentenceMode() As AcImeSentenceMode
	Property Let IMESentenceMode(ByVal RHS As AcImeSentenceMode)
	Property Get IsHyperlink() As Boolean
	Property Let IsHyperlink(ByVal RHS As Boolean)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get OnDirty() As String
	Property Let OnDirty(ByVal RHS As String)
	Property Get OnUndo() As String
	Property Let OnUndo(ByVal RHS As String)
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Sub AddItem(ByVal Item As String, Optional ByVal Index As Variant)
	Sub RemoveItem(ByVal Index As Variant)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get Selected(ByVal lRow As Long) As Long
	Property Let Selected(ByVal lRow As Long, ByVal RHS As Long)
	Property Get ItemsSelected() As [_ItemsSelected]
	Property Get CanGrow() As Boolean
	Property Let CanGrow(ByVal RHS As Boolean)
	Property Get CanShrink() As Boolean
	Property Let CanShrink(ByVal RHS As Boolean)
	Property Get SeparatorCharacters() As AcSeparatorCharacters
	Property Let SeparatorCharacters(ByVal RHS As AcSeparatorCharacters)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnChangeMacro() As String
	Property Let OnChangeMacro(ByVal RHS As String)
	Attribute OnChangeMacro.VB_MemberFlags = "40"
	Property Get OnNotInListMacro() As String
	Property Let OnNotInListMacro(ByVal RHS As String)
	Attribute OnNotInListMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get AllowValueListEdits() As Boolean
	Property Let AllowValueListEdits(ByVal RHS As Boolean)
	Property Get ListItemsEditForm() As String
	Property Let ListItemsEditForm(ByVal RHS As String)
	Property Get InheritValueList() As Boolean
	Property Let InheritValueList(ByVal RHS As Boolean)
	Property Get LeftMargin() As Integer
	Property Let LeftMargin(ByVal RHS As Integer)
	Property Get TopMargin() As Integer
	Property Let TopMargin(ByVal RHS As Integer)
	Property Get RightMargin() As Integer
	Property Let RightMargin(ByVal RHS As Integer)
	Property Get BottomMargin() As Integer
	Property Let BottomMargin(ByVal RHS As Integer)
	Property Get LayoutID() As Long
	Property Get ShowOnlyRowSourceValues() As Boolean
	Property Let ShowOnlyRowSourceValues(ByVal RHS As Boolean)
	Property Get DisplayAsHyperlink() As AcDisplayAsHyperlink
	Property Let DisplayAsHyperlink(ByVal RHS As AcDisplayAsHyperlink)
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_ObjectFrame] As ObjectFrame

Class [_ObjectFrameEvents]
	Sub Updated(ByRef Code As Integer)
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class ObjectFrame
	Attribute VB_Creatable = True
	Event Updated(ByRef Code As Integer)
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Object() As Object
	Property Get ObjectVerbs(ByVal Index As Long) As String
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get SizeMode() As Byte
	Property Let SizeMode(ByVal RHS As Byte)
	Property Get OLEClass() As String
	Property Let OLEClass(ByVal RHS As String)
	Property Get Item() As String
	Property Let Item(ByVal RHS As String)
	Property Get RowSourceType() As String
	Property Let RowSourceType(ByVal RHS As String)
	Property Get RowSource() As String
	Property Let RowSource(ByVal RHS As String)
	Property Get LinkChildFields() As String
	Property Let LinkChildFields(ByVal RHS As String)
	Property Get LinkMasterFields() As String
	Property Let LinkMasterFields(ByVal RHS As String)
	Property Get AutoActivate() As Integer
	Property Let AutoActivate(ByVal RHS As Integer)
	Property Get DisplayType() As Boolean
	Property Let DisplayType(ByVal RHS As Boolean)
	Property Get UpdateOptions() As Integer
	Property Let UpdateOptions(ByVal RHS As Integer)
	Property Get Verb() As Long
	Property Let Verb(ByVal RHS As Long)
	Property Get OLEType() As Byte
	Property Let OLEType(ByVal RHS As Byte)
	Property Get OLETypeAllowed() As Byte
	Property Let OLETypeAllowed(ByVal RHS As Byte)
	Property Get SourceObject() As String
	Property Let SourceObject(ByVal RHS As String)
	Property Get Class() As String
	Property Let Class(ByVal RHS As String)
	Property Get SourceDoc() As String
	Property Let SourceDoc(ByVal RHS As String)
	Property Get SourceItem() As String
	Property Let SourceItem(ByVal RHS As String)
	Property Get ColumnCount() As Integer
	Property Let ColumnCount(ByVal RHS As Integer)
	Property Get ColumnHeads() As Boolean
	Property Let ColumnHeads(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get OleData() As Variant
	Property Let OleData(ByVal RHS As Variant)
	Attribute OleData.VB_MemberFlags = "40"
	Property Get UpdateMethod() As Integer
	Property Let UpdateMethod(ByVal RHS As Integer)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Data() As Integer
	Property Let Data(ByVal RHS As Integer)
	Attribute Data.VB_MemberFlags = "40"
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get LpOleObject() As Long
	Property Let LpOleObject(ByVal RHS As Long)
	Attribute LpOleObject.VB_MemberFlags = "40"
	Property Get ObjectVerbsCount() As Long
	Property Let ObjectVerbsCount(ByVal RHS As Long)
	Property Get Action() As Integer
	Property Let Action(ByVal RHS As Integer)
	Property Get Scaling() As Byte
	Property Let Scaling(ByVal RHS As Byte)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnUpdated() As String
	Property Let OnUpdated(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get VarOleObject() As Variant
	Property Let VarOleObject(ByVal RHS As Variant)
End Class

Alias [_PageBreak] As PageBreak

Class [_PageBreakEvents]
End Class

Class PageBreak
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_ToggleButton] As ToggleButton

Class [_ToggleButtonEvents]
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class ToggleButton
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get OptionValue() As Long
	Property Let OptionValue(ByVal RHS As Long)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get HoverColor() As Long
	Property Let HoverColor(ByVal RHS As Long)
	Property Get HoverThemeColorIndex() As Long
	Property Let HoverThemeColorIndex(ByVal RHS As Long)
	Property Get HoverTint() As Single
	Property Let HoverTint(ByVal RHS As Single)
	Property Get HoverShade() As Single
	Property Let HoverShade(ByVal RHS As Single)
	Property Get HoverForeColor() As Long
	Property Let HoverForeColor(ByVal RHS As Long)
	Property Get HoverForeThemeColorIndex() As Long
	Property Let HoverForeThemeColorIndex(ByVal RHS As Long)
	Property Get HoverForeTint() As Single
	Property Let HoverForeTint(ByVal RHS As Single)
	Property Get HoverForeShade() As Single
	Property Let HoverForeShade(ByVal RHS As Single)
	Property Get PressedColor() As Long
	Property Let PressedColor(ByVal RHS As Long)
	Property Get PressedThemeColorIndex() As Long
	Property Let PressedThemeColorIndex(ByVal RHS As Long)
	Property Get PressedTint() As Single
	Property Let PressedTint(ByVal RHS As Single)
	Property Get PressedShade() As Single
	Property Let PressedShade(ByVal RHS As Single)
	Property Get PressedForeColor() As Long
	Property Let PressedForeColor(ByVal RHS As Long)
	Property Get PressedForeThemeColorIndex() As Long
	Property Let PressedForeThemeColorIndex(ByVal RHS As Long)
	Property Get PressedForeTint() As Single
	Property Let PressedForeTint(ByVal RHS As Single)
	Property Get PressedForeShade() As Single
	Property Let PressedForeShade(ByVal RHS As Single)
	Property Get UseTheme() As Boolean
	Property Let UseTheme(ByVal RHS As Boolean)
	Property Get Shape() As Long
	Property Let Shape(ByVal RHS As Long)
	Property Get Bevel() As Long
	Property Let Bevel(ByVal RHS As Long)
	Property Get Glow() As Long
	Property Let Glow(ByVal RHS As Long)
	Property Get Shadow() As Long
	Property Let Shadow(ByVal RHS As Long)
	Property Get SoftEdges() As Long
	Property Let SoftEdges(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get QuickStyle() As Long
	Property Let QuickStyle(ByVal RHS As Long)
	Property Get QuickStyleMask() As Long
	Property Let QuickStyleMask(ByVal RHS As Long)
	Property Get Gradient() As Long
	Property Let Gradient(ByVal RHS As Long)
End Class

Class [_ToggleButtonInOptionEvents]
	Sub GotFocus()
	Sub LostFocus()
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class [_ToggleButtonInOption]
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get OptionValue() As Long
	Property Let OptionValue(ByVal RHS As Long)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get HoverColor() As Long
	Property Let HoverColor(ByVal RHS As Long)
	Property Get HoverThemeColorIndex() As Long
	Property Let HoverThemeColorIndex(ByVal RHS As Long)
	Property Get HoverTint() As Single
	Property Let HoverTint(ByVal RHS As Single)
	Property Get HoverShade() As Single
	Property Let HoverShade(ByVal RHS As Single)
	Property Get HoverForeColor() As Long
	Property Let HoverForeColor(ByVal RHS As Long)
	Property Get HoverForeThemeColorIndex() As Long
	Property Let HoverForeThemeColorIndex(ByVal RHS As Long)
	Property Get HoverForeTint() As Single
	Property Let HoverForeTint(ByVal RHS As Single)
	Property Get HoverForeShade() As Single
	Property Let HoverForeShade(ByVal RHS As Single)
	Property Get PressedColor() As Long
	Property Let PressedColor(ByVal RHS As Long)
	Property Get PressedThemeColorIndex() As Long
	Property Let PressedThemeColorIndex(ByVal RHS As Long)
	Property Get PressedTint() As Single
	Property Let PressedTint(ByVal RHS As Single)
	Property Get PressedShade() As Single
	Property Let PressedShade(ByVal RHS As Single)
	Property Get PressedForeColor() As Long
	Property Let PressedForeColor(ByVal RHS As Long)
	Property Get PressedForeThemeColorIndex() As Long
	Property Let PressedForeThemeColorIndex(ByVal RHS As Long)
	Property Get PressedForeTint() As Single
	Property Let PressedForeTint(ByVal RHS As Single)
	Property Get PressedForeShade() As Single
	Property Let PressedForeShade(ByVal RHS As Single)
	Property Get UseTheme() As Boolean
	Property Let UseTheme(ByVal RHS As Boolean)
	Property Get Shape() As Long
	Property Let Shape(ByVal RHS As Long)
	Property Get Bevel() As Long
	Property Let Bevel(ByVal RHS As Long)
	Property Get Glow() As Long
	Property Let Glow(ByVal RHS As Long)
	Property Get Shadow() As Long
	Property Let Shadow(ByVal RHS As Long)
	Property Get SoftEdges() As Long
	Property Let SoftEdges(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get QuickStyle() As Long
	Property Let QuickStyle(ByVal RHS As Long)
	Property Get QuickStyleMask() As Long
	Property Let QuickStyleMask(ByVal RHS As Long)
	Property Get Gradient() As Long
	Property Let Gradient(ByVal RHS As Long)
End Class

Alias [_PaletteButton] As PaletteButton

Class [_PaletteButtonEvents]
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class PaletteButton
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get OptionValue() As Long
	Property Let OptionValue(ByVal RHS As Long)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DefaultValue() As String
	Property Let DefaultValue(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get HideDuplicates() As Boolean
	Property Let HideDuplicates(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
End Class

Alias [_SubForm] As SubForm

Class [_SubFormEvents]
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
End Class

Class SubForm
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Form() As Form
	Property Get Report() As Report
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Sub Requery()
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get SourceObject() As String
	Property Let SourceObject(ByVal RHS As String)
	Property Get LinkChildFields() As String
	Property Let LinkChildFields(ByVal RHS As String)
	Property Get LinkMasterFields() As String
	Property Let LinkMasterFields(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get CanGrow() As Boolean
	Property Let CanGrow(ByVal RHS As Boolean)
	Property Get CanShrink() As Boolean
	Property Let CanShrink(ByVal RHS As Boolean)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get FilterOnEmptyMaster() As Boolean
	Property Let FilterOnEmptyMaster(ByVal RHS As Boolean)
	Property Get LayoutID() As Long
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Alias [_SubReport] As SubReport

Class [_SubReportEvents]
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
End Class

Class SubReport
	Attribute VB_Creatable = True
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Form() As Form
	Property Get Report() As Report
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_CustomControl] As CustomControl

Class [_CustomControlEvents]
	Sub Updated(ByRef Code As Integer)
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
End Class

Class CustomControl
	Attribute VB_Creatable = True
	Event Updated(ByRef Code As Integer)
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Object() As Object
	Property Get ObjectVerbs(ByVal Index As Long) As String
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get OLEClass() As String
	Property Let OLEClass(ByVal RHS As String)
	Property Get Verb() As Long
	Property Let Verb(ByVal RHS As Long)
	Property Get Class() As String
	Property Let Class(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get OleData() As Variant
	Property Let OleData(ByVal RHS As Variant)
	Attribute OleData.VB_MemberFlags = "40"
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get LpOleObject() As Long
	Property Let LpOleObject(ByVal RHS As Long)
	Attribute LpOleObject.VB_MemberFlags = "40"
	Property Get ObjectVerbsCount() As Long
	Property Let ObjectVerbsCount(ByVal RHS As Long)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnUpdated() As String
	Property Let OnUpdated(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get Default() As Boolean
	Property Let Default(ByVal RHS As Boolean)
	Property Get Cancel() As Boolean
	Property Let Cancel(ByVal RHS As Boolean)
	Property Get Custom() As String
	Property Let Custom(ByVal RHS As String)
	Property Get About() As String
	Property Let About(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnUpdatedMacro() As String
	Property Let OnUpdatedMacro(ByVal RHS As String)
	Attribute OnUpdatedMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get VarOleObject() As Variant
	Property Let VarOleObject(ByVal RHS As Variant)
End Class

Class [_CustomControlInReportEvents]
End Class

Class [_CustomControlInReport]
	Attribute VB_Creatable = True
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Object() As Object
	Property Get ObjectVerbs(ByVal Index As Long) As String
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get OLEClass() As String
	Property Let OLEClass(ByVal RHS As String)
	Property Get Verb() As Long
	Property Let Verb(ByVal RHS As Long)
	Property Get Class() As String
	Property Let Class(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get OleData() As Variant
	Property Let OleData(ByVal RHS As Variant)
	Attribute OleData.VB_MemberFlags = "40"
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get LpOleObject() As Long
	Property Let LpOleObject(ByVal RHS As Long)
	Attribute LpOleObject.VB_MemberFlags = "40"
	Property Get ObjectVerbsCount() As Long
	Property Let ObjectVerbsCount(ByVal RHS As Long)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnUpdated() As String
	Property Let OnUpdated(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get Default() As Boolean
	Property Let Default(ByVal RHS As Boolean)
	Property Get Cancel() As Boolean
	Property Let Cancel(ByVal RHS As Boolean)
	Property Get Custom() As String
	Property Let Custom(ByVal RHS As String)
	Property Get About() As String
	Property Let About(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnUpdatedMacro() As String
	Property Let OnUpdatedMacro(ByVal RHS As String)
	Attribute OnUpdatedMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get VarOleObject() As Variant
	Property Let VarOleObject(ByVal RHS As Variant)
End Class

Alias [_TabControl] As TabControl

Class [_TabControlEvents]
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Change()
End Class

Class TabControl
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Change()
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Property Get Pages() As Pages
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get MultiRow() As Boolean
	Property Let MultiRow(ByVal RHS As Boolean)
	Property Get Style() As Byte
	Property Let Style(ByVal RHS As Byte)
	Property Get TabFixedHeight() As Integer
	Property Let TabFixedHeight(ByVal RHS As Integer)
	Property Get TabFixedWidth() As Integer
	Property Let TabFixedWidth(ByVal RHS As Integer)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnChange() As String
	Property Let OnChange(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnChangeMacro() As String
	Property Let OnChangeMacro(ByVal RHS As String)
	Attribute OnChangeMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get LayoutID() As Long
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get HoverColor() As Long
	Property Let HoverColor(ByVal RHS As Long)
	Property Get HoverThemeColorIndex() As Long
	Property Let HoverThemeColorIndex(ByVal RHS As Long)
	Property Get HoverTint() As Single
	Property Let HoverTint(ByVal RHS As Single)
	Property Get HoverShade() As Single
	Property Let HoverShade(ByVal RHS As Single)
	Property Get HoverForeColor() As Long
	Property Let HoverForeColor(ByVal RHS As Long)
	Property Get HoverForeThemeColorIndex() As Long
	Property Let HoverForeThemeColorIndex(ByVal RHS As Long)
	Property Get HoverForeTint() As Single
	Property Let HoverForeTint(ByVal RHS As Single)
	Property Get HoverForeShade() As Single
	Property Let HoverForeShade(ByVal RHS As Single)
	Property Get PressedColor() As Long
	Property Let PressedColor(ByVal RHS As Long)
	Property Get PressedThemeColorIndex() As Long
	Property Let PressedThemeColorIndex(ByVal RHS As Long)
	Property Get PressedTint() As Single
	Property Let PressedTint(ByVal RHS As Single)
	Property Get PressedShade() As Single
	Property Let PressedShade(ByVal RHS As Single)
	Property Get PressedForeColor() As Long
	Property Let PressedForeColor(ByVal RHS As Long)
	Property Get PressedForeThemeColorIndex() As Long
	Property Let PressedForeThemeColorIndex(ByVal RHS As Long)
	Property Get PressedForeTint() As Single
	Property Let PressedForeTint(ByVal RHS As Single)
	Property Get PressedForeShade() As Single
	Property Let PressedForeShade(ByVal RHS As Single)
	Property Get UseTheme() As Boolean
	Property Let UseTheme(ByVal RHS As Boolean)
	Property Get Shape() As Long
	Property Let Shape(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get Gradient() As Long
	Property Let Gradient(ByVal RHS As Long)
End Class

Alias [_Page] As Page

Class [_PageEvents]
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Alias [_Section] As Section

Class [_SectionEvents]
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub Paint()
End Class

Class Section
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event Paint()
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Property Get Controls() As Children
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ForceNewPage() As Byte
	Property Let ForceNewPage(ByVal RHS As Byte)
	Property Get NewRowOrCol() As Byte
	Property Let NewRowOrCol(ByVal RHS As Byte)
	Property Get KeepTogether() As Boolean
	Property Let KeepTogether(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get CanGrow() As Boolean
	Property Let CanGrow(ByVal RHS As Boolean)
	Property Get CanShrink() As Boolean
	Property Let CanShrink(ByVal RHS As Boolean)
	Property Get RepeatSection() As Boolean
	Property Let RepeatSection(ByVal RHS As Boolean)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get OnFormat() As String
	Property Let OnFormat(ByVal RHS As String)
	Property Get OnPrint() As String
	Property Let OnPrint(ByVal RHS As String)
	Property Get OnRetreat() As String
	Property Let OnRetreat(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get HasContinued() As Boolean
	Property Let HasContinued(ByVal RHS As Boolean)
	Property Get WillContinue() As Boolean
	Property Let WillContinue(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get AutoHeight() As Boolean
	Property Let AutoHeight(ByVal RHS As Boolean)
	Property Get OnFormatMacro() As String
	Property Let OnFormatMacro(ByVal RHS As String)
	Attribute OnFormatMacro.VB_MemberFlags = "40"
	Property Get OnPrintMacro() As String
	Property Let OnPrintMacro(ByVal RHS As String)
	Attribute OnPrintMacro.VB_MemberFlags = "40"
	Property Get OnRetreatMacro() As String
	Property Let OnRetreatMacro(ByVal RHS As String)
	Attribute OnRetreatMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get AlternateBackColor() As Long
	Property Let AlternateBackColor(ByVal RHS As Long)
	Property Get OnPaint() As String
	Property Let OnPaint(ByVal RHS As String)
	Property Get OnPaintMacro() As String
	Property Let OnPaintMacro(ByVal RHS As String)
	Attribute OnPaintMacro.VB_MemberFlags = "40"
	Sub SetTabOrder()
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get AlternateBackThemeColorIndex() As Long
	Property Let AlternateBackThemeColorIndex(ByVal RHS As Long)
	Property Get AlternateBackTint() As Single
	Property Let AlternateBackTint(ByVal RHS As Single)
	Property Get AlternateBackShade() As Single
	Property Let AlternateBackShade(ByVal RHS As Single)
End Class

Alias [_GroupLevel] As GroupLevel

Class GroupLevel
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get SortOrder() As Boolean
	Property Let SortOrder(ByVal RHS As Boolean)
	Property Get GroupHeader() As Boolean
	Property Let GroupHeader(ByVal RHS As Boolean)
	Property Get GroupFooter() As Boolean
	Property Let GroupFooter(ByVal RHS As Boolean)
	Property Get GroupOn() As Integer
	Property Let GroupOn(ByVal RHS As Integer)
	Property Get GroupInterval() As Long
	Property Let GroupInterval(ByVal RHS As Long)
	Property Get KeepTogether() As Byte
	Property Let KeepTogether(ByVal RHS As Byte)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class [_SectionInReportEvents]
	Sub Format(ByRef Cancel As Integer, ByRef FormatCount As Integer)
	Sub Print(ByRef Cancel As Integer, ByRef PrintCount As Integer)
	Sub Retreat()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub Paint()
End Class

Class [_SectionInReport]
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Format(ByRef Cancel As Integer, ByRef FormatCount As Integer)
	Event Print(ByRef Cancel As Integer, ByRef PrintCount As Integer)
	Event Retreat()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event Paint()
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Property Get Controls() As Children
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ForceNewPage() As Byte
	Property Let ForceNewPage(ByVal RHS As Byte)
	Property Get NewRowOrCol() As Byte
	Property Let NewRowOrCol(ByVal RHS As Byte)
	Property Get KeepTogether() As Boolean
	Property Let KeepTogether(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get CanGrow() As Boolean
	Property Let CanGrow(ByVal RHS As Boolean)
	Property Get CanShrink() As Boolean
	Property Let CanShrink(ByVal RHS As Boolean)
	Property Get RepeatSection() As Boolean
	Property Let RepeatSection(ByVal RHS As Boolean)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get OnFormat() As String
	Property Let OnFormat(ByVal RHS As String)
	Property Get OnPrint() As String
	Property Let OnPrint(ByVal RHS As String)
	Property Get OnRetreat() As String
	Property Let OnRetreat(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get HasContinued() As Boolean
	Property Let HasContinued(ByVal RHS As Boolean)
	Property Get WillContinue() As Boolean
	Property Let WillContinue(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get AutoHeight() As Boolean
	Property Let AutoHeight(ByVal RHS As Boolean)
	Property Get OnFormatMacro() As String
	Property Let OnFormatMacro(ByVal RHS As String)
	Attribute OnFormatMacro.VB_MemberFlags = "40"
	Property Get OnPrintMacro() As String
	Property Let OnPrintMacro(ByVal RHS As String)
	Attribute OnPrintMacro.VB_MemberFlags = "40"
	Property Get OnRetreatMacro() As String
	Property Let OnRetreatMacro(ByVal RHS As String)
	Attribute OnRetreatMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get AlternateBackColor() As Long
	Property Let AlternateBackColor(ByVal RHS As Long)
	Property Get OnPaint() As String
	Property Let OnPaint(ByVal RHS As String)
	Property Get OnPaintMacro() As String
	Property Let OnPaintMacro(ByVal RHS As String)
	Attribute OnPaintMacro.VB_MemberFlags = "40"
	Sub SetTabOrder()
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get AlternateBackThemeColorIndex() As Long
	Property Let AlternateBackThemeColorIndex(ByVal RHS As Long)
	Property Get AlternateBackTint() As Single
	Property Let AlternateBackTint(ByVal RHS As Single)
	Property Get AlternateBackShade() As Single
	Property Let AlternateBackShade(ByVal RHS As Single)
End Class

Class [_PageHdrFtrInReportEvents]
	Sub Format(ByRef Cancel As Integer, ByRef FormatCount As Integer)
	Sub Print(ByRef Cancel As Integer, ByRef PrintCount As Integer)
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class [_PageHdrFtrInReport]
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Format(ByRef Cancel As Integer, ByRef FormatCount As Integer)
	Event Print(ByRef Cancel As Integer, ByRef PrintCount As Integer)
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event Paint()
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Property Get Controls() As Children
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ForceNewPage() As Byte
	Property Let ForceNewPage(ByVal RHS As Byte)
	Property Get NewRowOrCol() As Byte
	Property Let NewRowOrCol(ByVal RHS As Byte)
	Property Get KeepTogether() As Boolean
	Property Let KeepTogether(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get CanGrow() As Boolean
	Property Let CanGrow(ByVal RHS As Boolean)
	Property Get CanShrink() As Boolean
	Property Let CanShrink(ByVal RHS As Boolean)
	Property Get RepeatSection() As Boolean
	Property Let RepeatSection(ByVal RHS As Boolean)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get OnFormat() As String
	Property Let OnFormat(ByVal RHS As String)
	Property Get OnPrint() As String
	Property Let OnPrint(ByVal RHS As String)
	Property Get OnRetreat() As String
	Property Let OnRetreat(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get HasContinued() As Boolean
	Property Let HasContinued(ByVal RHS As Boolean)
	Property Get WillContinue() As Boolean
	Property Let WillContinue(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get AutoHeight() As Boolean
	Property Let AutoHeight(ByVal RHS As Boolean)
	Property Get OnFormatMacro() As String
	Property Let OnFormatMacro(ByVal RHS As String)
	Attribute OnFormatMacro.VB_MemberFlags = "40"
	Property Get OnPrintMacro() As String
	Property Let OnPrintMacro(ByVal RHS As String)
	Attribute OnPrintMacro.VB_MemberFlags = "40"
	Property Get OnRetreatMacro() As String
	Property Let OnRetreatMacro(ByVal RHS As String)
	Attribute OnRetreatMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get AlternateBackColor() As Long
	Property Let AlternateBackColor(ByVal RHS As Long)
	Property Get OnPaint() As String
	Property Let OnPaint(ByVal RHS As String)
	Property Get OnPaintMacro() As String
	Property Let OnPaintMacro(ByVal RHS As String)
	Attribute OnPaintMacro.VB_MemberFlags = "40"
	Sub SetTabOrder()
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get AlternateBackThemeColorIndex() As Long
	Property Let AlternateBackThemeColorIndex(ByVal RHS As Long)
	Property Get AlternateBackTint() As Single
	Property Let AlternateBackTint(ByVal RHS As Single)
	Property Get AlternateBackShade() As Single
	Property Let AlternateBackShade(ByVal RHS As Single)
End Class

Enum RefKind
	TypeLib = 0
	Project = 1
End Enum

Enum ProcKind
	Proc = 0
	Let = 1
	Set = 2
	Get = 3
End Enum

Class Module
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub InsertText(ByVal Text As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Attribute Name.VB_UserMemId = 0
	Sub AddFromString(ByVal String As String)
	Sub AddFromFile(ByVal FileName As String)
	Property Get Lines(ByVal Line As Long, ByVal NumLines As Long) As String
	Property Get CountOfLines() As Long
	Sub InsertLines(ByVal Line As Long, ByVal String As String)
	Sub DeleteLines(ByVal StartLine As Long, ByVal Count As Long)
	Sub ReplaceLine(ByVal Line As Long, ByVal String As String)
	Property Get ProcStartLine(ByVal ProcName As String, ByVal ProcKind As VBIDE.vbext_ProcKind) As Long
	Property Get ProcCountLines(ByVal ProcName As String, ByVal ProcKind As VBIDE.vbext_ProcKind) As Long
	Property Get ProcBodyLine(ByVal ProcName As String, ByVal ProcKind As VBIDE.vbext_ProcKind) As Long
	Property Get ProcOfLine(ByVal Line As Long, ByRef pprockind As VBIDE.vbext_ProcKind) As String
	Property Get CountOfDeclarationLines() As Long
	Function CreateEventProc(ByVal EventName As String, ByVal ObjectName As String) As Long
	Function Find(ByVal Target As String, ByRef StartLine As Long, ByRef StartColumn As Long, ByRef EndLine As Long, ByRef EndColumn As Long, Optional ByVal WholeWord As Boolean, Optional ByVal MatchCase As Boolean, Optional ByVal PatternSearch As Boolean) As Boolean
	Property Get Type() As AcModuleType
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Modules
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Module
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Form] As FormOld

Class [_FormEvents]
	Sub Load()
	Sub Current()
	Sub BeforeInsert(ByRef Cancel As Integer)
	Sub AfterInsert()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Delete(ByRef Cancel As Integer)
	Sub BeforeDelConfirm(ByRef Cancel As Integer, ByRef Response As Integer)
	Sub AfterDelConfirm(ByRef Status As Integer)
	Sub Open(ByRef Cancel As Integer)
	Sub Resize()
	Sub Unload(ByRef Cancel As Integer)
	Sub Close()
	Sub Activate()
	Sub Deactivate()
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Sub Timer()
	Sub Filter(ByRef Cancel As Integer, ByRef FilterType As Integer)
	Sub ApplyFilter(ByRef Cancel As Integer, ByRef ApplyType As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Undo(ByRef Cancel As Integer)
	Sub RecordExit(ByRef Cancel As Integer)
	Attribute RecordExit.VB_MemberFlags = "40"
	Sub BeginBatchEdit(ByRef Cancel As Integer)
	Attribute BeginBatchEdit.VB_MemberFlags = "40"
	Sub UndoBatchEdit(ByRef Cancel As Integer)
	Attribute UndoBatchEdit.VB_MemberFlags = "40"
	Sub BeforeBeginTransaction(ByRef Cancel As Integer, ByRef Connection As ADODB.Connection)
	Attribute BeforeBeginTransaction.VB_MemberFlags = "40"
	Sub AfterBeginTransaction(ByRef Connection As ADODB.Connection)
	Attribute AfterBeginTransaction.VB_MemberFlags = "40"
	Sub BeforeCommitTransaction(ByRef Cancel As Integer, ByRef Connection As ADODB.Connection)
	Attribute BeforeCommitTransaction.VB_MemberFlags = "40"
	Sub AfterCommitTransaction(ByRef Connection As ADODB.Connection)
	Attribute AfterCommitTransaction.VB_MemberFlags = "40"
	Sub RollbackTransaction(ByRef Connection As ADODB.Connection)
	Attribute RollbackTransaction.VB_MemberFlags = "40"
	Sub OnConnect()
	Sub OnDisconnect()
	Sub PivotTableChange(ByVal Reason As Long)
	Sub Query()
	Sub BeforeQuery()
	Sub SelectionChange()
	Sub CommandBeforeExecute(ByVal Command As Variant, ByVal Cancel As Object)
	Sub CommandChecked(ByVal Command As Variant, ByVal Checked As Object)
	Sub CommandEnabled(ByVal Command As Variant, ByVal Enabled As Object)
	Sub CommandExecute(ByVal Command As Variant)
	Sub DataSetChange()
	Sub BeforeScreenTip(ByVal ScreenTipText As Object, ByVal SourceObject As Object)
	Sub BeforeRender(ByVal drawObject As Object, ByVal chartObject As Object, ByVal Cancel As Object)
	Sub AfterRender(ByVal drawObject As Object, ByVal chartObject As Object)
	Sub AfterFinalRender(ByVal drawObject As Object)
	Sub AfterLayout(ByVal drawObject As Object)
	Sub MouseWheel(ByVal Page As Boolean, ByVal Count As Long)
	Sub ViewChange(ByVal Reason As Long)
	Sub DataChange(ByVal Reason As Long)
End Class

Class FormOld
	Attribute VB_Creatable = True
	Event Load()
	Event Current()
	Event BeforeInsert(ByRef Cancel As Integer)
	Event AfterInsert()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Delete(ByRef Cancel As Integer)
	Event BeforeDelConfirm(ByRef Cancel As Integer, ByRef Response As Integer)
	Event AfterDelConfirm(ByRef Status As Integer)
	Event Open(ByRef Cancel As Integer)
	Event Resize()
	Event Unload(ByRef Cancel As Integer)
	Event Close()
	Event Activate()
	Event Deactivate()
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Event Timer()
	Event Filter(ByRef Cancel As Integer, ByRef FilterType As Integer)
	Event ApplyFilter(ByRef Cancel As Integer, ByRef ApplyType As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Undo(ByRef Cancel As Integer)
	Event RecordExit(ByRef Cancel As Integer)
	Attribute RecordExit.VB_MemberFlags = "40"
	Event BeginBatchEdit(ByRef Cancel As Integer)
	Attribute BeginBatchEdit.VB_MemberFlags = "40"
	Event UndoBatchEdit(ByRef Cancel As Integer)
	Attribute UndoBatchEdit.VB_MemberFlags = "40"
	Event BeforeBeginTransaction(ByRef Cancel As Integer, ByRef Connection As ADODB.Connection)
	Attribute BeforeBeginTransaction.VB_MemberFlags = "40"
	Event AfterBeginTransaction(ByRef Connection As ADODB.Connection)
	Attribute AfterBeginTransaction.VB_MemberFlags = "40"
	Event BeforeCommitTransaction(ByRef Cancel As Integer, ByRef Connection As ADODB.Connection)
	Attribute BeforeCommitTransaction.VB_MemberFlags = "40"
	Event AfterCommitTransaction(ByRef Connection As ADODB.Connection)
	Attribute AfterCommitTransaction.VB_MemberFlags = "40"
	Event RollbackTransaction(ByRef Connection As ADODB.Connection)
	Attribute RollbackTransaction.VB_MemberFlags = "40"
	Event OnConnect()
	Event OnDisconnect()
	Event PivotTableChange(ByVal Reason As Long)
	Event Query()
	Event BeforeQuery()
	Event SelectionChange()
	Event CommandBeforeExecute(ByVal Command As Variant, ByVal Cancel As Object)
	Event CommandChecked(ByVal Command As Variant, ByVal Checked As Object)
	Event CommandEnabled(ByVal Command As Variant, ByVal Enabled As Object)
	Event CommandExecute(ByVal Command As Variant)
	Event DataSetChange()
	Event BeforeScreenTip(ByVal ScreenTipText As Object, ByVal SourceObject As Object)
	Event BeforeRender(ByVal drawObject As Object, ByVal chartObject As Object, ByVal Cancel As Object)
	Event AfterRender(ByVal drawObject As Object, ByVal chartObject As Object)
	Event AfterFinalRender(ByVal drawObject As Object)
	Event AfterLayout(ByVal drawObject As Object)
	Event MouseWheel(ByVal Page As Boolean, ByVal Count As Long)
	Event ViewChange(ByVal Reason As Long)
	Event DataChange(ByVal Reason As Long)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get FormName() As String
	Property Let FormName(ByVal RHS As String)
	Attribute FormName.VB_MemberFlags = "40"
	Property Get RecordSource() As String
	Property Let RecordSource(ByVal RHS As String)
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get FilterOn() As Boolean
	Property Let FilterOn(ByVal RHS As Boolean)
	Property Get OrderBy() As String
	Property Let OrderBy(ByVal RHS As String)
	Property Get OrderByOn() As Boolean
	Property Let OrderByOn(ByVal RHS As Boolean)
	Property Get AllowFilters() As Boolean
	Property Let AllowFilters(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get DefaultView() As Byte
	Property Let DefaultView(ByVal RHS As Byte)
	Property Get ViewsAllowed() As Byte
	Property Let ViewsAllowed(ByVal RHS As Byte)
	Property Get AllowEditing() As Boolean
	Property Let AllowEditing(ByVal RHS As Boolean)
	Attribute AllowEditing.VB_MemberFlags = "40"
	Property Get DefaultEditing() As Integer
	Property Let DefaultEditing(ByVal RHS As Integer)
	Attribute DefaultEditing.VB_MemberFlags = "40"
	Property Get AllowEdits() As Boolean
	Property Let AllowEdits(ByVal RHS As Boolean)
	Property Get AllowDeletions() As Boolean
	Property Let AllowDeletions(ByVal RHS As Boolean)
	Property Get AllowAdditions() As Boolean
	Property Let AllowAdditions(ByVal RHS As Boolean)
	Property Get DataEntry() As Boolean
	Property Let DataEntry(ByVal RHS As Boolean)
	Property Get AllowUpdating() As Byte
	Property Let AllowUpdating(ByVal RHS As Byte)
	Attribute AllowUpdating.VB_MemberFlags = "40"
	Property Get RecordsetType() As Byte
	Property Let RecordsetType(ByVal RHS As Byte)
	Property Get RecordLocks() As Byte
	Property Let RecordLocks(ByVal RHS As Byte)
	Property Get ScrollBars() As Byte
	Property Let ScrollBars(ByVal RHS As Byte)
	Property Get RecordSelectors() As Boolean
	Property Let RecordSelectors(ByVal RHS As Boolean)
	Property Get NavigationButtons() As Boolean
	Property Let NavigationButtons(ByVal RHS As Boolean)
	Property Get DividingLines() As Boolean
	Property Let DividingLines(ByVal RHS As Boolean)
	Property Get AutoResize() As Boolean
	Property Let AutoResize(ByVal RHS As Boolean)
	Property Get AutoCenter() As Boolean
	Property Let AutoCenter(ByVal RHS As Boolean)
	Property Get PopUp() As Boolean
	Property Let PopUp(ByVal RHS As Boolean)
	Property Get Modal() As Boolean
	Property Let Modal(ByVal RHS As Boolean)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get ControlBox() As Boolean
	Property Let ControlBox(ByVal RHS As Boolean)
	Property Get MinButton() As Boolean
	Property Let MinButton(ByVal RHS As Boolean)
	Attribute MinButton.VB_MemberFlags = "40"
	Property Get MaxButton() As Boolean
	Property Let MaxButton(ByVal RHS As Boolean)
	Attribute MaxButton.VB_MemberFlags = "40"
	Property Get MinMaxButtons() As Byte
	Property Let MinMaxButtons(ByVal RHS As Byte)
	Property Get CloseButton() As Boolean
	Property Let CloseButton(ByVal RHS As Boolean)
	Property Get WhatsThisButton() As Boolean
	Property Let WhatsThisButton(ByVal RHS As Boolean)
	Attribute WhatsThisButton.VB_MemberFlags = "40"
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureSizeMode() As Byte
	Property Let PictureSizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get Cycle() As Byte
	Property Let Cycle(ByVal RHS As Byte)
	Property Get MenuBar() As String
	Property Let MenuBar(ByVal RHS As String)
	Property Get Toolbar() As String
	Property Let Toolbar(ByVal RHS As String)
	Property Get ShortcutMenu() As Boolean
	Property Let ShortcutMenu(ByVal RHS As Boolean)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get GridX() As Integer
	Property Let GridX(ByVal RHS As Integer)
	Property Get GridY() As Integer
	Property Let GridY(ByVal RHS As Integer)
	Property Get LayoutForPrint() As Boolean
	Property Let LayoutForPrint(ByVal RHS As Boolean)
	Property Get FastLaserPrinting() As Boolean
	Property Let FastLaserPrinting(ByVal RHS As Boolean)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get RowHeight() As Integer
	Property Let RowHeight(ByVal RHS As Integer)
	Property Get DatasheetFontName() As String
	Property Let DatasheetFontName(ByVal RHS As String)
	Property Get DatasheetFontHeight() As Integer
	Property Let DatasheetFontHeight(ByVal RHS As Integer)
	Property Get DatasheetFontWeight() As Integer
	Property Let DatasheetFontWeight(ByVal RHS As Integer)
	Property Get DatasheetFontItalic() As Boolean
	Property Let DatasheetFontItalic(ByVal RHS As Boolean)
	Property Get DatasheetFontUnderline() As Boolean
	Property Let DatasheetFontUnderline(ByVal RHS As Boolean)
	Property Get TabularCharSet() As Byte
	Property Let TabularCharSet(ByVal RHS As Byte)
	Attribute TabularCharSet.VB_MemberFlags = "40"
	Property Get DatasheetGridlinesBehavior() As Byte
	Property Let DatasheetGridlinesBehavior(ByVal RHS As Byte)
	Property Get DatasheetGridlinesColor() As Long
	Property Let DatasheetGridlinesColor(ByVal RHS As Long)
	Property Get DatasheetCellsEffect() As Byte
	Property Let DatasheetCellsEffect(ByVal RHS As Byte)
	Property Get DatasheetForeColor() As Long
	Property Let DatasheetForeColor(ByVal RHS As Long)
	Property Get ShowGrid() As Boolean
	Property Let ShowGrid(ByVal RHS As Boolean)
	Attribute ShowGrid.VB_MemberFlags = "40"
	Property Get DatasheetBackColor() As Long
	Property Let DatasheetBackColor(ByVal RHS As Long)
	Property Get Hwnd() As Long
	Property Let Hwnd(ByVal RHS As Long)
	Property Get Count() As Integer
	Property Let Count(ByVal RHS As Integer)
	Property Get Page() As Long
	Property Let Page(ByVal RHS As Long)
	Property Get Pages() As Integer
	Property Let Pages(ByVal RHS As Integer)
	Property Get LogicalPageWidth() As Long
	Property Let LogicalPageWidth(ByVal RHS As Long)
	Attribute LogicalPageWidth.VB_MemberFlags = "40"
	Property Get LogicalPageHeight() As Long
	Property Let LogicalPageHeight(ByVal RHS As Long)
	Attribute LogicalPageHeight.VB_MemberFlags = "40"
	Property Get ZoomControl() As Long
	Property Let ZoomControl(ByVal RHS As Long)
	Attribute ZoomControl.VB_MemberFlags = "40"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Painting() As Boolean
	Property Let Painting(ByVal RHS As Boolean)
	Property Get PrtMip() As Variant
	Property Let PrtMip(ByVal RHS As Variant)
	Property Get PrtDevMode() As Variant
	Property Let PrtDevMode(ByVal RHS As Variant)
	Property Get PrtDevNames() As Variant
	Property Let PrtDevNames(ByVal RHS As Variant)
	Property Get FrozenColumns() As Integer
	Property Let FrozenColumns(ByVal RHS As Integer)
	Property Get Bookmark() As Variant
	Property Let Bookmark(ByVal RHS As Variant)
	Property Get TabularFamily() As Byte
	Property Let TabularFamily(ByVal RHS As Byte)
	Attribute TabularFamily.VB_MemberFlags = "40"
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get PaletteSource() As String
	Property Let PaletteSource(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get PaintPalette() As Variant
	Property Let PaintPalette(ByVal RHS As Variant)
	Property Get OnMenu() As String
	Property Let OnMenu(ByVal RHS As String)
	Property Get OpenArgs() As Variant
	Property Let OpenArgs(ByVal RHS As Variant)
	Property Get ConnectSynch() As Integer
	Property Let ConnectSynch(ByVal RHS As Integer)
	Attribute ConnectSynch.VB_MemberFlags = "40"
	Property Get OnCurrent() As String
	Property Let OnCurrent(ByVal RHS As String)
	Property Get OnInsert() As String
	Property Let OnInsert(ByVal RHS As String)
	Property Get BeforeInsert() As String
	Property Let BeforeInsert(ByVal RHS As String)
	Property Get AfterInsert() As String
	Property Let AfterInsert(ByVal RHS As String)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnDirty() As String
	Property Let OnDirty(ByVal RHS As String)
	Property Get OnDelete() As String
	Property Let OnDelete(ByVal RHS As String)
	Property Get BeforeDelConfirm() As String
	Property Let BeforeDelConfirm(ByVal RHS As String)
	Property Get AfterDelConfirm() As String
	Property Let AfterDelConfirm(ByVal RHS As String)
	Property Get OnOpen() As String
	Property Let OnOpen(ByVal RHS As String)
	Property Get OnLoad() As String
	Property Let OnLoad(ByVal RHS As String)
	Property Get OnResize() As String
	Property Let OnResize(ByVal RHS As String)
	Property Get OnUnload() As String
	Property Let OnUnload(ByVal RHS As String)
	Property Get OnClose() As String
	Property Let OnClose(ByVal RHS As String)
	Property Get OnActivate() As String
	Property Let OnActivate(ByVal RHS As String)
	Property Get OnDeactivate() As String
	Property Let OnDeactivate(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get KeyPreview() As Boolean
	Property Let KeyPreview(ByVal RHS As Boolean)
	Property Get OnError() As String
	Property Let OnError(ByVal RHS As String)
	Property Get OnFilter() As String
	Property Let OnFilter(ByVal RHS As String)
	Property Get OnApplyFilter() As String
	Property Let OnApplyFilter(ByVal RHS As String)
	Property Get OnTimer() As String
	Property Let OnTimer(ByVal RHS As String)
	Property Get TimerInterval() As Long
	Property Let TimerInterval(ByVal RHS As Long)
	Property Get Dirty() As Boolean
	Property Let Dirty(ByVal RHS As Boolean)
	Property Get WindowWidth() As Integer
	Property Let WindowWidth(ByVal RHS As Integer)
	Property Get WindowHeight() As Integer
	Property Let WindowHeight(ByVal RHS As Integer)
	Property Get CurrentView() As Integer
	Property Let CurrentView(ByVal RHS As Integer)
	Property Get CurrentSectionTop() As Integer
	Property Let CurrentSectionTop(ByVal RHS As Integer)
	Property Get CurrentSectionLeft() As Integer
	Property Let CurrentSectionLeft(ByVal RHS As Integer)
	Property Get SelLeft() As Long
	Property Let SelLeft(ByVal RHS As Long)
	Property Get SelTop() As Long
	Property Let SelTop(ByVal RHS As Long)
	Property Get SelWidth() As Long
	Property Let SelWidth(ByVal RHS As Long)
	Property Get SelHeight() As Long
	Property Let SelHeight(ByVal RHS As Long)
	Property Get CurrentRecord() As Long
	Property Let CurrentRecord(ByVal RHS As Long)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get InsideHeight() As Long
	Property Let InsideHeight(ByVal RHS As Long)
	Property Get InsideWidth() As Long
	Property Let InsideWidth(ByVal RHS As Long)
	Property Get PicturePalette() As Variant
	Property Let PicturePalette(ByVal RHS As Variant)
	Property Get HasModule() As Boolean
	Property Let HasModule(ByVal RHS As Boolean)
	Property Get acHiddenCurrentPage() As Long
	Property Let acHiddenCurrentPage(ByVal RHS As Long)
	Attribute acHiddenCurrentPage.VB_MemberFlags = "40"
	Property Get Orientation() As Byte
	Property Let Orientation(ByVal RHS As Byte)
	Property Get AllowDesignChanges() As Boolean
	Property Let AllowDesignChanges(ByVal RHS As Boolean)
	Attribute AllowDesignChanges.VB_MemberFlags = "40"
	Property Get ServerFilter() As String
	Property Let ServerFilter(ByVal RHS As String)
	Property Get ServerFilterByForm() As Boolean
	Property Let ServerFilterByForm(ByVal RHS As Boolean)
	Property Get MaxRecords() As Long
	Property Let MaxRecords(ByVal RHS As Long)
	Property Get UniqueTable() As String
	Property Let UniqueTable(ByVal RHS As String)
	Property Get ResyncCommand() As String
	Property Let ResyncCommand(ByVal RHS As String)
	Property Get InputParameters() As String
	Property Let InputParameters(ByVal RHS As String)
	Property Get MaxRecButton() As Boolean
	Property Let MaxRecButton(ByVal RHS As Boolean)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get NewRecord() As Integer
	Sub Undo()
	Property Get ActiveControl() As Control
	Property Get DefaultControl(ByVal ControlType As Long) As Control
	Property Get Dynaset() As Object
	Attribute Dynaset.VB_MemberFlags = "40"
	Property Get RecordsetClone() As Object
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Property Get Section(ByVal Index As Variant) As Section
	Property Get Form() As Form
	Property Get Module() As Module
	Property Get Properties() As Properties
	Property Get ConnectControl() As Control
	Attribute ConnectControl.VB_MemberFlags = "40"
	Sub Recalc()
	Sub Requery()
	Sub Refresh()
	Sub Repaint()
	Sub GoToPage(ByVal PageNumber As Long, Optional ByVal Right As Long, Optional ByVal Down As Long)
	Sub SetFocus()
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get SubdatasheetHeight() As Integer
	Property Let SubdatasheetHeight(ByVal RHS As Integer)
	Property Get SubdatasheetExpanded() As Boolean
	Property Let SubdatasheetExpanded(ByVal RHS As Boolean)
End Class

Class Forms
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Form
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Report] As ReportOld

Class [_ReportEvents]
	Sub Open(ByRef Cancel As Integer)
	Sub Close()
	Sub Activate()
	Sub Deactivate()
	Sub Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Sub NoData(ByRef Cancel As Integer)
	Sub Page()
End Class

Class ReportOld
	Attribute VB_Creatable = True
	Event Open(ByRef Cancel As Integer)
	Event Close()
	Event Activate()
	Event Deactivate()
	Event Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Event NoData(ByRef Cancel As Integer)
	Event Page()
	Property Get FormName() As String
	Property Let FormName(ByVal RHS As String)
	Attribute FormName.VB_MemberFlags = "40"
	Property Get RecordSource() As String
	Property Let RecordSource(ByVal RHS As String)
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get FilterOn() As Boolean
	Property Let FilterOn(ByVal RHS As Boolean)
	Property Get OrderBy() As String
	Property Let OrderBy(ByVal RHS As String)
	Property Get OrderByOn() As Boolean
	Property Let OrderByOn(ByVal RHS As Boolean)
	Property Get ServerFilter() As String
	Property Let ServerFilter(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get RecordLocks() As Byte
	Property Let RecordLocks(ByVal RHS As Byte)
	Property Get PageHeader() As Byte
	Property Let PageHeader(ByVal RHS As Byte)
	Property Get PageFooter() As Byte
	Property Let PageFooter(ByVal RHS As Byte)
	Property Get DateGrouping() As Byte
	Property Let DateGrouping(ByVal RHS As Byte)
	Property Get GrpKeepTogether() As Byte
	Property Let GrpKeepTogether(ByVal RHS As Byte)
	Property Get MinButton() As Boolean
	Property Let MinButton(ByVal RHS As Boolean)
	Attribute MinButton.VB_MemberFlags = "40"
	Property Get MaxButton() As Boolean
	Property Let MaxButton(ByVal RHS As Boolean)
	Attribute MaxButton.VB_MemberFlags = "40"
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureSizeMode() As Byte
	Property Let PictureSizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PicturePages() As Byte
	Property Let PicturePages(ByVal RHS As Byte)
	Property Get MenuBar() As String
	Property Let MenuBar(ByVal RHS As String)
	Property Get Toolbar() As String
	Property Let Toolbar(ByVal RHS As String)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get GridX() As Integer
	Property Let GridX(ByVal RHS As Integer)
	Property Get GridY() As Integer
	Property Let GridY(ByVal RHS As Integer)
	Property Get LayoutForPrint() As Boolean
	Property Let LayoutForPrint(ByVal RHS As Boolean)
	Property Get FastLaserPrinting() As Boolean
	Property Let FastLaserPrinting(ByVal RHS As Boolean)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Hwnd() As Long
	Property Let Hwnd(ByVal RHS As Long)
	Property Get Count() As Integer
	Property Let Count(ByVal RHS As Integer)
	Property Get Page() As Long
	Property Let Page(ByVal RHS As Long)
	Property Get Pages() As Integer
	Property Let Pages(ByVal RHS As Integer)
	Property Get LogicalPageWidth() As Long
	Property Let LogicalPageWidth(ByVal RHS As Long)
	Attribute LogicalPageWidth.VB_MemberFlags = "40"
	Property Get LogicalPageHeight() As Long
	Property Let LogicalPageHeight(ByVal RHS As Long)
	Attribute LogicalPageHeight.VB_MemberFlags = "40"
	Property Get ZoomControl() As Long
	Property Let ZoomControl(ByVal RHS As Long)
	Attribute ZoomControl.VB_MemberFlags = "40"
	Property Get HasData() As Long
	Property Let HasData(ByVal RHS As Long)
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get PrintSection() As Boolean
	Property Let PrintSection(ByVal RHS As Boolean)
	Property Get NextRecord() As Boolean
	Property Let NextRecord(ByVal RHS As Boolean)
	Property Get MoveLayout() As Boolean
	Property Let MoveLayout(ByVal RHS As Boolean)
	Property Get FormatCount() As Integer
	Property Let FormatCount(ByVal RHS As Integer)
	Property Get PrintCount() As Integer
	Property Let PrintCount(ByVal RHS As Integer)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Painting() As Boolean
	Property Let Painting(ByVal RHS As Boolean)
	Property Get PrtMip() As Variant
	Property Let PrtMip(ByVal RHS As Variant)
	Property Get PrtDevMode() As Variant
	Property Let PrtDevMode(ByVal RHS As Variant)
	Property Get PrtDevNames() As Variant
	Property Let PrtDevNames(ByVal RHS As Variant)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get CurrentX() As Single
	Property Let CurrentX(ByVal RHS As Single)
	Property Get CurrentY() As Single
	Property Let CurrentY(ByVal RHS As Single)
	Property Get ScaleHeight() As Single
	Property Let ScaleHeight(ByVal RHS As Single)
	Property Get ScaleLeft() As Single
	Property Let ScaleLeft(ByVal RHS As Single)
	Property Get ScaleMode() As Integer
	Property Let ScaleMode(ByVal RHS As Integer)
	Property Get ScaleTop() As Single
	Property Let ScaleTop(ByVal RHS As Single)
	Property Get ScaleWidth() As Single
	Property Let ScaleWidth(ByVal RHS As Single)
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get FontItalic() As Integer
	Property Let FontItalic(ByVal RHS As Integer)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontUnderline() As Integer
	Property Let FontUnderline(ByVal RHS As Integer)
	Property Get DrawMode() As Integer
	Property Let DrawMode(ByVal RHS As Integer)
	Property Get DrawStyle() As Integer
	Property Let DrawStyle(ByVal RHS As Integer)
	Property Get DrawWidth() As Integer
	Property Let DrawWidth(ByVal RHS As Integer)
	Property Get FillColor() As Long
	Property Let FillColor(ByVal RHS As Long)
	Property Get FillStyle() As Integer
	Property Let FillStyle(ByVal RHS As Integer)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get PaletteSource() As String
	Property Let PaletteSource(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get PaintPalette() As Variant
	Property Let PaintPalette(ByVal RHS As Variant)
	Property Get OnMenu() As String
	Property Let OnMenu(ByVal RHS As String)
	Property Get OnOpen() As String
	Property Let OnOpen(ByVal RHS As String)
	Property Get OnClose() As String
	Property Let OnClose(ByVal RHS As String)
	Property Get OnActivate() As String
	Property Let OnActivate(ByVal RHS As String)
	Property Get OnDeactivate() As String
	Property Let OnDeactivate(ByVal RHS As String)
	Property Get OnNoData() As String
	Property Let OnNoData(ByVal RHS As String)
	Property Get OnPage() As String
	Property Let OnPage(ByVal RHS As String)
	Property Get OnError() As String
	Property Let OnError(ByVal RHS As String)
	Property Get Dirty() As Boolean
	Property Let Dirty(ByVal RHS As Boolean)
	Property Get CurrentRecord() As Long
	Property Let CurrentRecord(ByVal RHS As Long)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get PicturePalette() As Variant
	Property Let PicturePalette(ByVal RHS As Variant)
	Property Get HasModule() As Boolean
	Property Let HasModule(ByVal RHS As Boolean)
	Property Get acHiddenCurrentPage() As Long
	Property Let acHiddenCurrentPage(ByVal RHS As Long)
	Attribute acHiddenCurrentPage.VB_MemberFlags = "40"
	Property Get Orientation() As Byte
	Property Let Orientation(ByVal RHS As Byte)
	Property Get InputParameters() As String
	Property Let InputParameters(ByVal RHS As String)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ActiveControl() As Control
	Property Get DefaultControl(ByVal ControlType As Long) As Control
	Sub Circle(ByVal flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal radius As Single, ByVal color As Long, ByVal start As Single, ByVal end As Single, ByVal aspect As Single)
	Sub Line(ByVal flags As Integer, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single, ByVal color As Long)
	Sub PSet(ByVal flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal color As Long)
	Sub Scale(ByVal flags As Integer, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single)
	Function TextWidth(ByVal Expr As String) As Single
	Function TextHeight(ByVal Expr As String) As Single
	Sub Print(ByVal Expr As String)
	Property Get Section(ByVal Index As Variant) As Section
	Property Get GroupLevel(ByVal Index As Long) As GroupLevel
	Property Get Report() As Report
	Property Get Module() As Module
	Property Get Properties() As Properties
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
End Class

Class Reports
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Report
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Screen
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ActiveDatasheet() As Form
	Property Get ActiveControl() As Control
	Property Get PreviousControl() As Control
	Property Get ActiveForm() As Form
	Property Get ActiveReport() As Report
	Property Get MousePointer() As Integer
	Property Let MousePointer(ByVal RHS As Integer)
	Property Get ActiveDataAccessPage() As DataAccessPage
	Attribute ActiveDataAccessPage.VB_MemberFlags = "40"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Application] As Application

Class Application
	Attribute VB_Creatable = True
	Attribute VB_PredeclaredId = True
	Attribute VB_GlobalNameSpace = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get CodeContextObject() As Object
	Sub NewCurrentDatabaseOld(ByVal filepath As String)
	Attribute NewCurrentDatabaseOld.VB_MemberFlags = "40"
	Sub OpenCurrentDatabaseOld(ByVal filepath As String, Optional ByVal Exclusive As Boolean)
	Attribute OpenCurrentDatabaseOld.VB_MemberFlags = "40"
	Property Get MenuBar() As String
	Property Let MenuBar(ByVal RHS As String)
	Property Get CurrentObjectType() As AcObjectType
	Property Get CurrentObjectName() As String
	Function GetOption(ByVal OptionName As String) As Variant
	Sub SetOption(ByVal OptionName As String, ByVal Setting As Variant)
	Sub Echo(ByVal EchoOn As Integer, Optional ByVal bstrStatusBarText As String)
	Sub CloseCurrentDatabase()
	Sub Quit(Optional ByVal Option As AcQuitOption)
	Property Get Forms() As Forms
	Property Get Reports() As Reports
	Property Get Screen() As Screen
	Property Get DoCmd() As DoCmd
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get UserControl() As Boolean
	Property Let UserControl(ByVal RHS As Boolean)
	Function SysCmd(ByVal Action As AcSysCmdAction, Optional ByVal Argument2 As Variant, Optional ByVal Argument3 As Variant) As Variant
	Function CreateForm(Optional ByVal Database As Variant, Optional ByVal FormTemplate As Variant) As Form
	Function CreateReport(Optional ByVal Database As Variant, Optional ByVal ReportTemplate As Variant) As Report
	Function CreateControlOld(ByVal FormName As String, ByVal ControlType As AcControlType, Optional ByVal Section As AcSection, Optional ByVal Parent As Variant, Optional ByVal ColumnName As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Control
	Attribute CreateControlOld.VB_MemberFlags = "40"
	Function CreateReportControlOld(ByVal ReportName As String, ByVal ControlType As AcControlType, Optional ByVal Section As AcSection, Optional ByVal Parent As Variant, Optional ByVal ColumnName As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Control
	Attribute CreateReportControlOld.VB_MemberFlags = "40"
	Function CreateControlExOld(ByVal FormName As String, ByVal ControlType As AcControlType, ByVal Section As AcSection, ByVal Parent As String, ByVal ControlSource As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long) As Control
	Attribute CreateControlExOld.VB_MemberFlags = "40"
	Function CreateReportControlExOld(ByVal ReportName As String, ByVal ControlType As AcControlType, ByVal Section As AcSection, ByVal Parent As String, ByVal ControlName As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long) As Control
	Attribute CreateReportControlExOld.VB_MemberFlags = "40"
	Sub DeleteControl(ByVal FormName As String, ByVal ControlName As String)
	Sub DeleteReportControl(ByVal ReportName As String, ByVal ControlName As String)
	Function CreateGroupLevel(ByVal ReportName As String, ByVal Expression As String, ByVal Header As Integer, ByVal Footer As Integer) As Long
	Function DMin(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DMax(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DSum(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DAvg(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DLookup(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DLast(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DVar(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DVarP(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DStDev(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DStDevP(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DFirst(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function DCount(ByVal Expr As String, ByVal Domain As String, Optional ByVal Criteria As Variant) As Variant
	Function Eval(ByVal StringExpr As String) As Variant
	Function CurrentUser() As String
	Function DDEInitiate(ByVal Application As String, ByVal Topic As String) As Variant
	Sub DDEExecute(ByVal ChanNum As Variant, ByVal Command As String)
	Sub DDEPoke(ByVal ChanNum As Variant, ByVal Item As String, ByVal Data As String)
	Function DDERequest(ByVal ChanNum As Variant, ByVal Item As String) As String
	Sub DDETerminate(ByVal ChanNum As Variant)
	Sub DDETerminateAll()
	Property Get DBEngine() As DAO.DBEngine
	Function CurrentDb() As DAO.Database
	Function CodeDb() As DAO.Database
	Sub BeginUndoable(ByVal Hwnd As Long)
	Attribute BeginUndoable.VB_MemberFlags = "40"
	Sub SetUndoRecording(ByVal yesno As Integer)
	Attribute SetUndoRecording.VB_MemberFlags = "40"
	Function BuildCriteria(ByVal Field As String, ByVal FieldType As Integer, ByVal Expression As String) As String
	Sub InsertText(ByVal Text As String, ByVal ModuleName As String)
	Attribute InsertText.VB_MemberFlags = "40"
	Sub ReloadAddIns()
	Attribute ReloadAddIns.VB_MemberFlags = "40"
	Function DefaultWorkspaceClone() As DAO.Workspace
	Sub RefreshTitleBar()
	Sub AddAutoCorrect(ByVal ChangeFrom As String, ByVal ChangeTo As String)
	Attribute AddAutoCorrect.VB_MemberFlags = "40"
	Sub DelAutoCorrect(ByVal ChangeFrom As String)
	Attribute DelAutoCorrect.VB_MemberFlags = "40"
	Function hWndAccessApp() As Long
	Function Run(ByVal Procedure As String, Optional ByRef Arg1 As Variant, Optional ByRef Arg2 As Variant, Optional ByRef Arg3 As Variant, Optional ByRef Arg4 As Variant, Optional ByRef Arg5 As Variant, Optional ByRef Arg6 As Variant, Optional ByRef Arg7 As Variant, Optional ByRef Arg8 As Variant, Optional ByRef Arg9 As Variant, Optional ByRef Arg10 As Variant, Optional ByRef Arg11 As Variant, Optional ByRef Arg12 As Variant, Optional ByRef Arg13 As Variant, Optional ByRef Arg14 As Variant, Optional ByRef Arg15 As Variant, Optional ByRef Arg16 As Variant, Optional ByRef Arg17 As Variant, Optional ByRef Arg18 As Variant, Optional ByRef Arg19 As Variant, Optional ByRef Arg20 As Variant, Optional ByRef Arg21 As Variant, Optional ByRef Arg22 As Variant, Optional ByRef Arg23 As Variant, Optional ByRef Arg24 As Variant, Optional ByRef Arg25 As Variant, Optional ByRef Arg26 As Variant, Optional ByRef Arg27 As Variant, Optional ByRef Arg28 As Variant, Optional ByRef Arg29 As Variant, Optional ByRef Arg30 As Variant) As Variant
	Function Nz(ByVal Value As Variant, Optional ByVal ValueIfNull As Variant) As Variant
	Function LoadPicture(ByVal FileName As String) As Object
	Sub ReplaceModule(ByVal objtyp As Long, ByVal ModuleName As String, ByVal FileName As String, ByVal token As Long)
	Attribute ReplaceModule.VB_MemberFlags = "40"
	Function AccessError(ByVal ErrorNumber As Variant) As Variant
	Function BuilderString() As Variant
	Attribute BuilderString.VB_MemberFlags = "40"
	Function StringFromGUID(ByVal Guid As Variant) As Variant
	Function GUIDFromString(ByVal String As Variant) As Variant
	Function AppLoadString(ByVal id As Long) As Variant
	Attribute AppLoadString.VB_MemberFlags = "40"
	Property Get CommandBars() As Office.CommandBars
	Property Get Assistant() As Office.Assistant
	Attribute Assistant.VB_MemberFlags = "40"
	Sub FollowHyperlink(ByVal Address As String, Optional ByVal SubAddress As String, Optional ByVal NewWindow As Boolean, Optional ByVal AddHistory As Boolean, Optional ByVal ExtraInfo As Variant, Optional ByVal Method As Office.MsoExtraInfoMethod, Optional ByVal HeaderInfo As String)
	Sub SaveAsText(ByVal ObjectType As AcObjectType, ByVal ObjectName As String, ByVal FileName As String)
	Attribute SaveAsText.VB_MemberFlags = "40"
	Sub LoadFromText(ByVal ObjectType As AcObjectType, ByVal ObjectName As String, ByVal FileName As String)
	Attribute LoadFromText.VB_MemberFlags = "40"
	Sub AddToFavorites()
	Sub RefreshDatabaseWindow()
	Property Get References() As References
	Property Get Modules() As Modules
	Property Get FileSearch() As Office.FileSearch
	Attribute FileSearch.VB_MemberFlags = "40"
	Property Get IsCompiled() As Boolean
	Sub RunCommand(ByVal Command As AcCommand)
	Function HyperlinkPart(ByVal Hyperlink As Variant, Optional ByVal Part As AcHyperlinkPart) As String
	Function GetHiddenAttribute(ByVal ObjectType As AcObjectType, ByVal ObjectName As String) As Boolean
	Sub SetHiddenAttribute(ByVal ObjectType As AcObjectType, ByVal ObjectName As String, ByVal fHidden As Boolean)
	Property Get VBE() As VBIDE.VBE
	Property Get DataAccessPages() As DataAccessPages
	Attribute DataAccessPages.VB_MemberFlags = "40"
	Function CreateDataAccessPage(Optional ByVal FileName As Variant, Optional ByVal CreateNewFile As Boolean) As DataAccessPage
	Attribute CreateDataAccessPage.VB_MemberFlags = "40"
	Property Get ADOConnectString() As String
	Attribute ADOConnectString.VB_MemberFlags = "40"
	Property Get CurrentProject() As CurrentProject
	Property Get CurrentData() As CurrentData
	Property Get CodeProject() As CodeProject
	Property Get CodeData() As CodeData
	Sub NewAccessProject(ByVal filepath As String, Optional ByVal Connect As Variant)
	Sub OpenAccessProject(ByVal filepath As String, Optional ByVal Exclusive As Boolean)
	Sub CreateAccessProject(ByVal filepath As String, Optional ByVal Connect As Variant)
	Property Get WizHook() As WizHook
	Attribute WizHook.VB_MemberFlags = "40"
	Property Get ProductCode() As String
	Property Get COMAddIns() As Office.COMAddIns
	Property Get Name() As String
	Property Get DefaultWebOptions() As DefaultWebOptions
	Attribute DefaultWebOptions.VB_MemberFlags = "40"
	Property Get LanguageSettings() As Office.LanguageSettings
	Property Get AnswerWizard() As Office.AnswerWizard
	Attribute AnswerWizard.VB_MemberFlags = "40"
	Property Get FeatureInstall() As Office.MsoFeatureInstall
	Property Let FeatureInstall(ByVal RHS As Office.MsoFeatureInstall)
	Function EuroConvert(ByVal Number As Double, ByVal SourceCurrency As String, ByVal TargetCurrency As String, Optional ByVal FullPrecision As Variant, Optional ByVal TriangulationPrecision As Variant) As Double
	Property Get VGXFrameInterval() As Variant
	Attribute VGXFrameInterval.VB_MemberFlags = "40"
	Property Get FileDialog(ByVal dialogType As Office.MsoFileDialogType) As Office.FileDialog
	Property Get BrokenReference() As Boolean
	Sub CreateNewWorkgroupFile(Optional ByVal Path As String, Optional ByVal Name As String, Optional ByVal Company As String, Optional ByVal WorkgroupID As String, Optional ByVal Replace As Boolean)
	Attribute CreateNewWorkgroupFile.VB_MemberFlags = "40"
	Sub SetDefaultWorkgroupFile(ByVal Path As String)
	Property Get Printers() As Printers
	Property Get Printer() As [_Printer]
	Property Let Printer(ByVal RHS As [_Printer])
	Property Set Printer(ByVal RHS As [_Printer])
	Property Get MsoDebugOptions() As Office.MsoDebugOptions
	Attribute MsoDebugOptions.VB_MemberFlags = "40"
	Sub ConvertAccessProject(ByVal SourceFilename As String, ByVal DestinationFilename As String, ByVal DestinationFileFormat As AcFileFormat)
	Property Get Version() As String
	Property Get Build() As Long
	Sub OpenCurrentDatabase(ByVal filepath As String, Optional ByVal Exclusive As Boolean, Optional ByVal bstrPassword As String)
	Function CompactRepair(ByVal SourceFile As String, ByVal DestinationFile As String, Optional ByVal LogFile As Boolean) As Boolean
	Sub ExportXMLOld(ByVal ObjectType As AcExportXMLObjectType, ByVal DataSource As String, Optional ByVal DataTarget As String, Optional ByVal SchemaTarget As String, Optional ByVal PresentationTarget As String, Optional ByVal ImageTarget As String, Optional ByVal Encoding As AcExportXMLEncoding, Optional ByVal OtherFlags As Long)
	Attribute ExportXMLOld.VB_MemberFlags = "40"
	Sub ImportXML(ByVal DataSource As String, Optional ByVal ImportOptions As AcImportXMLOption)
	Property Get NewFileTaskPane() As Office.NewFile
	Sub TransformXML(ByVal DataSource As String, ByVal TransformSource As String, ByVal OutputTarget As String, Optional ByVal WellFormedXMLOutput As Boolean, Optional ByVal ScriptOption As AcTransformXMLScriptOption)
	Function CreateAdditionalData() As [_AdditionalData]
	Property Get AutoCorrect() As [_AutoCorrect]
	Sub ExportXML(ByVal ObjectType As AcExportXMLObjectType, ByVal DataSource As String, Optional ByVal DataTarget As String, Optional ByVal SchemaTarget As String, Optional ByVal PresentationTarget As String, Optional ByVal ImageTarget As String, Optional ByVal Encoding As AcExportXMLEncoding, Optional ByVal OtherFlags As AcExportXMLOtherFlags, Optional ByVal WhereCondition As String, Optional ByVal AdditionalData As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get AutomationSecurity() As Office.MsoAutomationSecurity
	Property Let AutomationSecurity(ByVal RHS As Office.MsoAutomationSecurity)
	Sub NewCurrentDatabase(ByVal filepath As String, Optional ByVal FileFormat As AcNewDatabaseFormat, Optional ByVal Template As Variant, Optional ByVal SiteAddress As String, Optional ByVal ListID As String)
	Function PlainText(ByVal RichText As Variant, Optional ByVal Length As Variant) As String
	Function HtmlEncode(ByVal PlainText As Variant, Optional ByVal Length As Variant) As String
	Property Get MacroError() As MacroError
	Sub LoadCustomUI(ByVal CustomUIName As String, ByVal CustomUIXML As String)
	Property Get TempVars() As TempVars
	Sub ExportNavigationPane(ByVal Path As String)
	Sub ImportNavigationPane(ByVal Path As String, Optional ByVal fAppendOnly As Boolean)
	Function ColumnHistory(ByVal TableName As String, ByVal ColumnName As String, ByVal queryString As String) As String
	Property Get Assistance() As Office.IAssistance
	Function CreateControl(ByVal FormName As String, ByVal ControlType As AcControlType, Optional ByVal Section As AcSection, Optional ByVal Parent As Variant, Optional ByVal ColumnName As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As [_Control]
	Function CreateReportControl(ByVal ReportName As String, ByVal ControlType As AcControlType, Optional ByVal Section As AcSection, Optional ByVal Parent As Variant, Optional ByVal ColumnName As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As [_Control]
	Function CreateControlEx(ByVal FormName As String, ByVal ControlType As AcControlType, ByVal Section As AcSection, ByVal Parent As String, ByVal ControlSource As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long) As [_Control]
	Attribute CreateControlEx.VB_MemberFlags = "40"
	Function CreateReportControlEx(ByVal ReportName As String, ByVal ControlType As AcControlType, ByVal Section As AcSection, ByVal Parent As String, ByVal ControlName As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long) As [_Control]
	Attribute CreateReportControlEx.VB_MemberFlags = "40"
	Sub ExportCustomFixedFormat(ByVal ExternalExporter As Variant, ByVal OutputFileName As String, ByVal ObjectName As String, ByVal ObjectType As AcOutputObjectType, Optional ByVal SelectedRecords As Boolean, Optional ByVal FromPage As Long, Optional ByVal ToPage As Long)
	Attribute ExportCustomFixedFormat.VB_MemberFlags = "40"
	Sub SaveAsAXL(ByVal ObjectType As AcObjectType, ByVal ObjectName As String, ByVal FileName As String)
	Sub LoadFromAXL(ByVal ObjectType As AcObjectType, ByVal ObjectName As String, ByVal FileName As String)
	Sub SaveAsTemplate(ByVal Path As String, ByVal Title As String, ByVal IconPath As String, ByVal CoreTable As String, ByVal Category As String, Optional ByVal PreviewPath As Variant, Optional ByVal Description As Variant, Optional ByVal InstantiationForm As Variant, Optional ByVal ApplicationPart As Variant, Optional ByVal IncludeData As Variant, Optional ByVal Variation As Variant)
	Sub InstantiateTemplate(ByVal Path As String)
	Property Get WebServices() As WebServices
	Property Get LocalVars() As LocalVars
	Attribute LocalVars.VB_MemberFlags = "40"
	Function CurrentWebUser(ByVal DisplayOption As AcWebUserDisplay) As Variant
	Function CurrentWebUserGroups(ByVal DisplayOption As AcWebUserGroupsDisplay) As Variant
	Function IsCurrentWebUserInGroup(ByVal GroupNameOrID As Variant) As Boolean
	Sub DirtyObject(ByVal ObjectType As AcObjectType, ByVal ObjectName As String)
	Function IsClient() As Boolean
	Attribute IsClient.VB_MemberFlags = "40"
	Property Get ReturnVars() As ReturnVars
End Class

Class Reference
	Attribute Lib_Closed = True
	Property Get Collection() As References
	Property Get Name() As String
	Property Get Guid() As String
	Property Get Major() As Long
	Property Get Minor() As Long
	Property Get FullPath() As String
	Property Get BuiltIn() As Boolean
	Property Get IsBroken() As Boolean
	Property Get Kind() As VBIDE.vbext_RefKind
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_References] As References

Class [_References_Events]
	Attribute Lib_Closed = True
	Sub ItemAdded(ByVal Reference As Reference)
	Attribute ItemAdded.VB_UserMemId = 0
	Sub ItemRemoved(ByVal Reference As Reference)
End Class

Class References
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event ItemAdded(ByVal Reference As Reference)
	Attribute ItemAdded.VB_UserMemId = 0
	Event ItemRemoved(ByVal Reference As Reference)
	Property Get Parent() As Object
	Function Item(ByVal var As Variant) As Reference
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Function AddFromGuid(ByVal Guid As String, ByVal Major As Long, ByVal Minor As Long) As Reference
	Function AddFromFile(ByVal FileName As String) As Reference
	Sub Remove(ByVal Reference As Reference)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Dummy] As Class
Alias [_DataAccessPage] As DataAccessPage

Class DataAccessPage
	Attribute VB_Creatable = True
	Property Get [_Name]() As String
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Attribute Tag.VB_MemberFlags = "40"
	Property Get WindowWidth() As Long
	Property Get WindowHeight() As Long
	Property Get CurrentView() As Integer
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Document() As Object
	Attribute Document.VB_UserMemId = 0
	Sub ApplyTheme(ByVal ThemeName As String)
	Property Get WebOptions() As WebOptions
	Attribute WebOptions.VB_MemberFlags = "40"
	Property Get ConnectionString() As String
	Property Let ConnectionString(ByVal RHS As String)
	Property Get FieldListConnection() As Object
	Attribute FieldListConnection.VB_MemberFlags = "40"
	Property Get MailEnvelope() As Office.MsoEnvelope
	Property Get CurrentSelection() As Object
	Attribute CurrentSelection.VB_MemberFlags = "40"
	Property Get MSODSC() As Object
	Property Get RemovePersonalInformation() As Boolean
	Property Let RemovePersonalInformation(ByVal RHS As Boolean)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class DataAccessPages
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As DataAccessPage
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias AllObjects As AllForms

Class AllForms
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllReports
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllMacros
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllModules
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllDataAccessPages
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllTables
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllQueries
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllViews
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllStoredProcedures
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AllDatabaseDiagrams
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AccessObjectProperty
	Attribute Lib_Closed = True
	Property Get [_Value]() As Variant
	Attribute [_Value].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AccessObjectProperties
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As AccessObjectProperty
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Sub Add(ByVal PropertyName As String, ByVal Value As Variant)
	Sub Remove(ByVal Item As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_CurrentProject] As CurrentProject
Alias [_CurrentData] As CurrentData

Class CurrentProject
	Attribute VB_Creatable = True
	Property Get AllForms() As AllForms
	Property Get AllReports() As AllReports
	Property Get AllMacros() As AllMacros
	Property Get AllModules() As AllModules
	Property Get AllDataAccessPages() As AllDataAccessPages
	Attribute AllDataAccessPages.VB_MemberFlags = "40"
	Property Get ProjectType() As AcProjectType
	Property Get BaseConnectionString() As String
	Property Get IsConnected() As Boolean
	Sub OpenConnection(Optional ByVal BaseConnectionString As Variant, Optional ByVal UserID As Variant, Optional ByVal Password As Variant)
	Sub CloseConnection()
	Property Get Name() As String
	Property Get Path() As String
	Property Get FullName() As String
	Property Get Connection() As ADODB.Connection
	Property Get Properties() As AccessObjectProperties
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get RemovePersonalInformation() As Boolean
	Property Let RemovePersonalInformation(ByVal RHS As Boolean)
	Property Get FileFormat() As AcFileFormat
	Property Get AccessConnection() As ADODB.Connection
	Sub UpdateDependencyInfo()
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get ImportExportSpecifications() As ImportExportSpecifications
	Property Get IsTrusted() As Boolean
	Property Get WebSite() As String
	Property Get IsWeb() As Boolean
	Property Get Resources() As SharedResources
	Sub AddSharedImage(ByVal SharedImageName As String, ByVal FileName As String)
	Property Get IsSQLBackend() As Boolean
End Class

Class CurrentData
	Attribute VB_Creatable = True
	Property Get AllTables() As AllTables
	Property Get AllQueries() As AllQueries
	Property Get AllViews() As AllViews
	Property Get AllStoredProcedures() As AllStoredProcedures
	Property Get AllDatabaseDiagrams() As AllDatabaseDiagrams
	Property Get AllFunctions() As AllFunctions
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class CodeProject
	Attribute VB_Creatable = True
	Property Get AllForms() As AllForms
	Property Get AllReports() As AllReports
	Property Get AllMacros() As AllMacros
	Property Get AllModules() As AllModules
	Property Get AllDataAccessPages() As AllDataAccessPages
	Attribute AllDataAccessPages.VB_MemberFlags = "40"
	Property Get ProjectType() As AcProjectType
	Property Get BaseConnectionString() As String
	Property Get IsConnected() As Boolean
	Sub OpenConnection(Optional ByVal BaseConnectionString As Variant, Optional ByVal UserID As Variant, Optional ByVal Password As Variant)
	Sub CloseConnection()
	Property Get Name() As String
	Property Get Path() As String
	Property Get FullName() As String
	Property Get Connection() As ADODB.Connection
	Property Get Properties() As AccessObjectProperties
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get RemovePersonalInformation() As Boolean
	Property Let RemovePersonalInformation(ByVal RHS As Boolean)
	Property Get FileFormat() As AcFileFormat
	Property Get AccessConnection() As ADODB.Connection
	Sub UpdateDependencyInfo()
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get ImportExportSpecifications() As ImportExportSpecifications
	Property Get IsTrusted() As Boolean
	Property Get WebSite() As String
	Property Get IsWeb() As Boolean
	Property Get Resources() As SharedResources
	Sub AddSharedImage(ByVal SharedImageName As String, ByVal FileName As String)
	Property Get IsSQLBackend() As Boolean
End Class

Class CodeData
	Attribute VB_Creatable = True
	Property Get AllTables() As AllTables
	Property Get AllQueries() As AllQueries
	Property Get AllViews() As AllViews
	Property Get AllStoredProcedures() As AllStoredProcedures
	Property Get AllDatabaseDiagrams() As AllDatabaseDiagrams
	Property Get AllFunctions() As AllFunctions
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class AccessObject
	Property Get Parent() As Object
	Property Get [_Name]() As String
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Type() As AcObjectType
	Property Get Attributes() As Long
	Attribute Attributes.VB_MemberFlags = "40"
	Property Get Properties() As AccessObjectProperties
	Property Get IsLoaded() As Boolean
	Property Get FullName() As String
	Property Let FullName(ByVal RHS As String)
	Property Get DateCreated() As Date
	Property Get DateModified() As Date
	Property Get CurrentView() As AcCurrentView
	Function IsDependentUpon(ByVal ObjectType As AcObjectType, ByVal ObjectName As String) As Boolean
	Function GetDependencyInfo() As [_DependencyInfo]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get IsWeb() As Boolean
End Class

Alias [_WizHook] As WizHook

Class WizHook
	Attribute VB_Creatable = True
	Property Let Key(ByVal RHS As Long)
	Attribute Key.VB_MemberFlags = "40"
	Function NameFromActid(ByVal Actid As Long) As String
	Attribute NameFromActid.VB_MemberFlags = "40"
	Function ArgsOfActid(ByVal Actid As Long) As Long
	Attribute ArgsOfActid.VB_MemberFlags = "40"
	Function OpenScript(ByVal Script As String, ByVal Label As String, ByVal OpenMode As Long, ByRef Extra As Long, ByRef Version As Long) As Long
	Attribute OpenScript.VB_MemberFlags = "40"
	Function GetScriptString(ByVal HScr As Long, ByVal ScriptColumn As Long, ByRef Value As String) As Boolean
	Attribute GetScriptString.VB_MemberFlags = "40"
	Function SaveScriptString(ByVal HScr As Long, ByVal ScriptColumn As Long, ByVal Value As String) As Boolean
	Attribute SaveScriptString.VB_MemberFlags = "40"
	Function GlobalProcExists(ByVal Name As String) As Boolean
	Attribute GlobalProcExists.VB_MemberFlags = "40"
	Function TableFieldHasUniqueIndex(ByVal Table As String, ByVal Columns As String) As Boolean
	Attribute TableFieldHasUniqueIndex.VB_MemberFlags = "40"
	Function BracketString(ByRef String As String, ByVal flags As Long) As Boolean
	Attribute BracketString.VB_MemberFlags = "40"
	Function WizHelp(ByVal HelpFile As String, ByVal wCmd As Long, ByVal ContextID As Long) As Boolean
	Attribute WizHelp.VB_MemberFlags = "40"
	Function OpenPictureFile(ByRef File As String, ByRef Cancelled As Boolean) As Boolean
	Attribute OpenPictureFile.VB_MemberFlags = "40"
	Function EnglishPictToLocal(ByVal In As String, ByRef Out As String) As Boolean
	Attribute EnglishPictToLocal.VB_MemberFlags = "40"
	Function TranslateExpression(ByVal In As String, ByRef Out As String, ByVal ParseFlags As Long, ByVal TranslateFlags As Long) As Boolean
	Attribute TranslateExpression.VB_MemberFlags = "40"
	Function FileExists(ByVal File As String) As Boolean
	Attribute FileExists.VB_MemberFlags = "40"
	Function FullPath(ByVal RelativePath As String, ByRef FullPath As String) As Integer
	Attribute FullPath.VB_MemberFlags = "40"
	Sub SplitPath(ByVal Path As String, ByRef Drive As String, ByRef Dir As String, ByRef File As String, ByRef Ext As String)
	Attribute SplitPath.VB_MemberFlags = "40"
	Function TwipsFromFont(ByVal FontName As String, ByVal Size As Long, ByVal Weight As Long, ByVal Italic As Boolean, ByVal Underline As Boolean, ByVal Cch As Long, ByVal Caption As String, ByVal MaxWidthCch As Long, ByRef dx As Long, ByRef dy As Long) As Boolean
	Attribute TwipsFromFont.VB_MemberFlags = "40"
	Function ObjTypOfRecordSource(ByVal RecordSource As String) As Integer
	Attribute ObjTypOfRecordSource.VB_MemberFlags = "40"
	Function IsValidIdent(ByVal Identifier As String) As Boolean
	Attribute IsValidIdent.VB_MemberFlags = "40"
	Sub SortStringArray(ByRef Array() As String)
	Attribute SortStringArray.VB_MemberFlags = "40"
	Function AnalyzeTable(ByVal Workspace As DAO.Workspace, ByVal Database As DAO.Database, ByVal Table As String, ByVal ReturnDebugInfo As Boolean, ByRef Results As String) As Long
	Attribute AnalyzeTable.VB_MemberFlags = "40"
	Function AnalyzeQuery(ByVal Workspace As DAO.Workspace, ByVal Database As DAO.Database, ByVal Query As String, ByRef Results As String) As Long
	Attribute AnalyzeQuery.VB_MemberFlags = "40"
	Function GetFileName(ByVal hwndOwner As Long, ByVal AppName As String, ByVal DlgTitle As String, ByVal OpenTitle As String, ByRef File As String, ByVal InitialDir As String, ByVal Filter As String, ByVal FilterIndex As Long, ByVal View As Long, ByVal flags As Long, ByVal fOpen As Boolean) As Long
	Attribute GetFileName.VB_MemberFlags = "40"
	Sub CreateDataPageControl(ByVal DpName As String, ByVal CtlName As String, ByVal Typ As Long, ByVal Section As String, ByVal SectionType As Long, ByVal AppletCode As String, ByVal X As Long, ByVal Y As Long, ByVal dx As Long, ByVal dy As Long)
	Attribute CreateDataPageControl.VB_MemberFlags = "40"
	Sub KnownWizLeaks(ByVal fStart As Boolean)
	Attribute KnownWizLeaks.VB_MemberFlags = "40"
	Function SetVbaPassword(ByVal bstrDbName As String, ByVal bstrConnect As String, ByVal bstrPasswd As String) As Boolean
	Attribute SetVbaPassword.VB_MemberFlags = "40"
	Function LocalFont() As String
	Attribute LocalFont.VB_MemberFlags = "40"
	Sub SaveObject(ByVal bstrName As String, ByVal objtyp As Integer)
	Attribute SaveObject.VB_MemberFlags = "40"
	Function CurrentLangID() As Long
	Attribute CurrentLangID.VB_MemberFlags = "40"
	Function KeyboardLangID() As Long
	Attribute KeyboardLangID.VB_MemberFlags = "40"
	Function AccessUserDataDir() As String
	Attribute AccessUserDataDir.VB_MemberFlags = "40"
	Function OfficeAddInDir() As String
	Attribute OfficeAddInDir.VB_MemberFlags = "40"
	Function EmbedFileOnDataPage(ByVal DpName As String, ByVal FileToInsert As String) As String
	Attribute EmbedFileOnDataPage.VB_MemberFlags = "40"
	Property Get DbcVbProject() As VBIDE.[_VBProject]
	Attribute DbcVbProject.VB_MemberFlags = "40"
	Sub ReportLeaksToFile(ByVal fRptToFile As Boolean, ByVal bstrFileOut As String)
	Attribute ReportLeaksToFile.VB_MemberFlags = "40"
	Property Get IsMatchToDbcConnectString(ByVal bstrConnectionString As String) As Boolean
	Attribute IsMatchToDbcConnectString.VB_MemberFlags = "40"
	Sub LoadImexSpecSolution(ByVal bstrFilename As String)
	Attribute LoadImexSpecSolution.VB_MemberFlags = "40"
	Sub SetDpBlockKeyInput(ByVal fBlockKeys As Boolean)
	Attribute SetDpBlockKeyInput.VB_MemberFlags = "40"
	Function FirstDbcDataObject(ByRef Name As String, ByRef ObjType As AcObjectType, ByRef Attribs As Long) As Boolean
	Attribute FirstDbcDataObject.VB_MemberFlags = "40"
	Function CloseCurrentDatabase() As Boolean
	Attribute CloseCurrentDatabase.VB_MemberFlags = "40"
	Function AccessWizFilePath(ByVal bstrWhich As String) As String
	Attribute AccessWizFilePath.VB_MemberFlags = "40"
	Function HideDates() As Boolean
	Attribute HideDates.VB_MemberFlags = "40"
	Function GetColumns(ByVal bstrBase As String) As String
	Attribute GetColumns.VB_MemberFlags = "40"
	Function GetFileOdso(ByVal bstrExt As String, ByRef bstrFilename As String) As Long
	Attribute GetFileOdso.VB_MemberFlags = "40"
	Function GetInfoForColumns(ByVal bstrBase As String) As String
	Attribute GetInfoForColumns.VB_MemberFlags = "40"
	Function GetFileName2(ByVal hwndOwner As Long, ByVal AppName As String, ByVal DlgTitle As String, ByVal OpenTitle As String, ByRef File As String, ByVal InitialDir As String, ByVal Filter As String, ByVal FilterIndex As Long, ByVal View As Long, ByVal flags As Long, ByVal fOpen As Boolean, ByVal fFileSystem As Variant) As Long
	Attribute GetFileName2.VB_MemberFlags = "40"
	Function FGetMSDE(ByVal fBlockKeys As Boolean) As Boolean
	Attribute FGetMSDE.VB_MemberFlags = "40"
	Function WizMsgBox(ByVal bstrText As String, ByVal bstrCaption As String, ByVal wStyle As Long, ByVal idHelpID As Long, ByVal bstrHelpFileName As String) As Long
	Attribute WizMsgBox.VB_MemberFlags = "40"
	Function AdpUIDPwd(ByRef pbstrUID As String, ByRef pbstrPwd As String) As Boolean
	Attribute AdpUIDPwd.VB_MemberFlags = "40"
	Sub SetWizGlob(ByVal lWhich As Long, ByVal vValue As Variant)
	Attribute SetWizGlob.VB_MemberFlags = "40"
	Function GetWizGlob(ByVal lWhich As Long) As Variant
	Attribute GetWizGlob.VB_MemberFlags = "40"
	Sub WizCopyCmdbars(ByVal bstrADPName As String)
	Attribute WizCopyCmdbars.VB_MemberFlags = "40"
	Function GetCurrentView(ByVal bstrTableName As String) As Long
	Attribute GetCurrentView.VB_MemberFlags = "40"
	Function FIsFEWch(ByVal wch As Long) As Boolean
	Attribute FIsFEWch.VB_MemberFlags = "40"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Function GetAccWizRCPath() As String
	Attribute GetAccWizRCPath.VB_MemberFlags = "40"
	Function FCreateNameMap(ByVal objtyp As Integer, ByVal bstrObjName As String) As Boolean
	Attribute FCreateNameMap.VB_MemberFlags = "40"
	Function GetAdeRegistryPath() As String
	Attribute GetAdeRegistryPath.VB_MemberFlags = "40"
	Sub ExecuteTempImexSpec(ByVal bstrSpecXML As String)
	Attribute ExecuteTempImexSpec.VB_MemberFlags = "40"
	Function FCacheStatus() As Boolean
	Attribute FCacheStatus.VB_MemberFlags = "40"
	Sub CacheStatus(ByVal bstrStatus As String)
	Attribute CacheStatus.VB_MemberFlags = "40"
	Sub SetDefaultSpecName(ByVal bstrSpecName As String)
	Attribute SetDefaultSpecName.VB_MemberFlags = "40"
	Function GetImexTblName() As String
	Attribute GetImexTblName.VB_MemberFlags = "40"
	Function GetLinkedListProperty(ByVal bstrTableName As String, ByVal bstrPropertyName As String, ByVal fServer As Boolean) As String
	Attribute GetLinkedListProperty.VB_MemberFlags = "40"
	Function OpenEmScript(ByVal pProperty As [_AccessProperty], ByVal OpenMode As Long, ByRef Extra As Long, ByRef Version As Long) As Long
	Attribute OpenEmScript.VB_MemberFlags = "40"
	Function GetDisabledExtensions() As String
	Attribute GetDisabledExtensions.VB_MemberFlags = "40"
	Function GetObjPubOption(ByVal bstrObjectName As String, ByVal iobjtyp As AcObjectType, ByVal fTablesAsClient As Boolean) As Long
	Attribute GetObjPubOption.VB_MemberFlags = "40"
	Function FIsPublishedXasTable(ByVal bstrObjectName As String) As Boolean
	Attribute FIsPublishedXasTable.VB_MemberFlags = "40"
	Function FIsXasDb() As Boolean
	Attribute FIsXasDb.VB_MemberFlags = "40"
	Function FIsValidXasObjectName(ByVal bstrObjectName As String, ByVal iobjtyp As AcObjectType) As Boolean
	Attribute FIsValidXasObjectName.VB_MemberFlags = "40"
	Function LoadResourceLibrary(ByVal bstrObjectName As String) As Variant
	Attribute LoadResourceLibrary.VB_MemberFlags = "40"
End Class

Alias [_DefaultWebOptions] As DefaultWebOptions

Class DefaultWebOptions
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get HyperlinkColor() As AcColorIndex
	Property Let HyperlinkColor(ByVal RHS As AcColorIndex)
	Property Get FollowedHyperlinkColor() As AcColorIndex
	Property Let FollowedHyperlinkColor(ByVal RHS As AcColorIndex)
	Property Get UnderlineHyperlinks() As Boolean
	Property Let UnderlineHyperlinks(ByVal RHS As Boolean)
	Property Get OrganizeInFolder() As Boolean
	Property Let OrganizeInFolder(ByVal RHS As Boolean)
	Attribute OrganizeInFolder.VB_MemberFlags = "40"
	Property Get UseLongFileNames() As Boolean
	Property Let UseLongFileNames(ByVal RHS As Boolean)
	Attribute UseLongFileNames.VB_MemberFlags = "40"
	Property Get CheckIfOfficeIsHTMLEditor() As Boolean
	Property Let CheckIfOfficeIsHTMLEditor(ByVal RHS As Boolean)
	Attribute CheckIfOfficeIsHTMLEditor.VB_MemberFlags = "40"
	Property Get DownloadComponents() As Boolean
	Property Let DownloadComponents(ByVal RHS As Boolean)
	Attribute DownloadComponents.VB_MemberFlags = "40"
	Property Get LocationOfComponents() As String
	Property Let LocationOfComponents(ByVal RHS As String)
	Attribute LocationOfComponents.VB_MemberFlags = "40"
	Property Get Encoding() As Office.MsoEncoding
	Property Let Encoding(ByVal RHS As Office.MsoEncoding)
	Attribute Encoding.VB_MemberFlags = "40"
	Property Get AlwaysSaveInDefaultEncoding() As Boolean
	Property Let AlwaysSaveInDefaultEncoding(ByVal RHS As Boolean)
	Attribute AlwaysSaveInDefaultEncoding.VB_MemberFlags = "40"
	Property Get FolderSuffix() As String
	Attribute FolderSuffix.VB_MemberFlags = "40"
	Property Get TargetBrowser() As Office.MsoTargetBrowser
	Property Let TargetBrowser(ByVal RHS As Office.MsoTargetBrowser)
	Attribute TargetBrowser.VB_MemberFlags = "40"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_WebOptions] As WebOptions

Class WebOptions
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OrganizeInFolder() As Boolean
	Property Let OrganizeInFolder(ByVal RHS As Boolean)
	Property Get UseLongFileNames() As Boolean
	Property Let UseLongFileNames(ByVal RHS As Boolean)
	Property Get DownloadComponents() As Boolean
	Property Let DownloadComponents(ByVal RHS As Boolean)
	Property Get LocationOfComponents() As String
	Property Let LocationOfComponents(ByVal RHS As String)
	Property Get Encoding() As Office.MsoEncoding
	Property Let Encoding(ByVal RHS As Office.MsoEncoding)
	Property Get FolderSuffix() As String
	Sub UseDefaultFolderSuffix()
	Property Get TargetBrowser() As Office.MsoTargetBrowser
	Property Let TargetBrowser(ByVal RHS As Office.MsoTargetBrowser)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class [_DummyEvents]
	Sub Initialize()
	Sub Terminate()
End Class

Class Class
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Initialize()
	Event Terminate()
End Class

Alias [_Printer] As Printer

Class Printer
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get ColorMode() As AcPrintColor
	Property Let ColorMode(ByVal RHS As AcPrintColor)
	Property Get Copies() As Long
	Property Let Copies(ByVal RHS As Long)
	Property Get DeviceName() As String
	Property Get DriverName() As String
	Property Get Duplex() As AcPrintDuplex
	Property Let Duplex(ByVal RHS As AcPrintDuplex)
	Property Get Orientation() As AcPrintOrientation
	Property Let Orientation(ByVal RHS As AcPrintOrientation)
	Property Get PaperBin() As AcPrintPaperBin
	Property Let PaperBin(ByVal RHS As AcPrintPaperBin)
	Property Get PaperSize() As AcPrintPaperSize
	Property Let PaperSize(ByVal RHS As AcPrintPaperSize)
	Property Get Port() As String
	Property Get PrintQuality() As AcPrintObjQuality
	Property Let PrintQuality(ByVal RHS As AcPrintObjQuality)
	Property Get LeftMargin() As Long
	Property Let LeftMargin(ByVal RHS As Long)
	Property Get RightMargin() As Long
	Property Let RightMargin(ByVal RHS As Long)
	Property Get TopMargin() As Long
	Property Let TopMargin(ByVal RHS As Long)
	Property Get BottomMargin() As Long
	Property Let BottomMargin(ByVal RHS As Long)
	Property Get DataOnly() As Boolean
	Property Let DataOnly(ByVal RHS As Boolean)
	Property Get ItemsAcross() As Long
	Property Let ItemsAcross(ByVal RHS As Long)
	Property Get RowSpacing() As Long
	Property Let RowSpacing(ByVal RHS As Long)
	Property Get ColumnSpacing() As Long
	Property Let ColumnSpacing(ByVal RHS As Long)
	Property Get DefaultSize() As Boolean
	Property Let DefaultSize(ByVal RHS As Boolean)
	Property Get ItemSizeWidth() As Long
	Property Let ItemSizeWidth(ByVal RHS As Long)
	Property Get ItemSizeHeight() As Long
	Property Let ItemSizeHeight(ByVal RHS As Long)
	Property Get ItemLayout() As AcPrintItemLayout
	Property Let ItemLayout(ByVal RHS As AcPrintItemLayout)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Printers
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_Printer]
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Form2] As FormOldV10

Class FormOldV10
	Attribute VB_Creatable = True
	Event Load()
	Event Current()
	Event BeforeInsert(ByRef Cancel As Integer)
	Event AfterInsert()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Delete(ByRef Cancel As Integer)
	Event BeforeDelConfirm(ByRef Cancel As Integer, ByRef Response As Integer)
	Event AfterDelConfirm(ByRef Status As Integer)
	Event Open(ByRef Cancel As Integer)
	Event Resize()
	Event Unload(ByRef Cancel As Integer)
	Event Close()
	Event Activate()
	Event Deactivate()
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Event Timer()
	Event Filter(ByRef Cancel As Integer, ByRef FilterType As Integer)
	Event ApplyFilter(ByRef Cancel As Integer, ByRef ApplyType As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Undo(ByRef Cancel As Integer)
	Event RecordExit(ByRef Cancel As Integer)
	Attribute RecordExit.VB_MemberFlags = "40"
	Event BeginBatchEdit(ByRef Cancel As Integer)
	Attribute BeginBatchEdit.VB_MemberFlags = "40"
	Event UndoBatchEdit(ByRef Cancel As Integer)
	Attribute UndoBatchEdit.VB_MemberFlags = "40"
	Event BeforeBeginTransaction(ByRef Cancel As Integer, ByRef Connection As ADODB.Connection)
	Attribute BeforeBeginTransaction.VB_MemberFlags = "40"
	Event AfterBeginTransaction(ByRef Connection As ADODB.Connection)
	Attribute AfterBeginTransaction.VB_MemberFlags = "40"
	Event BeforeCommitTransaction(ByRef Cancel As Integer, ByRef Connection As ADODB.Connection)
	Attribute BeforeCommitTransaction.VB_MemberFlags = "40"
	Event AfterCommitTransaction(ByRef Connection As ADODB.Connection)
	Attribute AfterCommitTransaction.VB_MemberFlags = "40"
	Event RollbackTransaction(ByRef Connection As ADODB.Connection)
	Attribute RollbackTransaction.VB_MemberFlags = "40"
	Event OnConnect()
	Event OnDisconnect()
	Event PivotTableChange(ByVal Reason As Long)
	Event Query()
	Event BeforeQuery()
	Event SelectionChange()
	Event CommandBeforeExecute(ByVal Command As Variant, ByVal Cancel As Object)
	Event CommandChecked(ByVal Command As Variant, ByVal Checked As Object)
	Event CommandEnabled(ByVal Command As Variant, ByVal Enabled As Object)
	Event CommandExecute(ByVal Command As Variant)
	Event DataSetChange()
	Event BeforeScreenTip(ByVal ScreenTipText As Object, ByVal SourceObject As Object)
	Event BeforeRender(ByVal drawObject As Object, ByVal chartObject As Object, ByVal Cancel As Object)
	Event AfterRender(ByVal drawObject As Object, ByVal chartObject As Object)
	Event AfterFinalRender(ByVal drawObject As Object)
	Event AfterLayout(ByVal drawObject As Object)
	Event MouseWheel(ByVal Page As Boolean, ByVal Count As Long)
	Event ViewChange(ByVal Reason As Long)
	Event DataChange(ByVal Reason As Long)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get FormName() As String
	Property Let FormName(ByVal RHS As String)
	Attribute FormName.VB_MemberFlags = "40"
	Property Get RecordSource() As String
	Property Let RecordSource(ByVal RHS As String)
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get FilterOn() As Boolean
	Property Let FilterOn(ByVal RHS As Boolean)
	Property Get OrderBy() As String
	Property Let OrderBy(ByVal RHS As String)
	Property Get OrderByOn() As Boolean
	Property Let OrderByOn(ByVal RHS As Boolean)
	Property Get AllowFilters() As Boolean
	Property Let AllowFilters(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get DefaultView() As Byte
	Property Let DefaultView(ByVal RHS As Byte)
	Property Get ViewsAllowed() As Byte
	Property Let ViewsAllowed(ByVal RHS As Byte)
	Property Get AllowEditing() As Boolean
	Property Let AllowEditing(ByVal RHS As Boolean)
	Attribute AllowEditing.VB_MemberFlags = "40"
	Property Get DefaultEditing() As Integer
	Property Let DefaultEditing(ByVal RHS As Integer)
	Attribute DefaultEditing.VB_MemberFlags = "40"
	Property Get AllowEdits() As Boolean
	Property Let AllowEdits(ByVal RHS As Boolean)
	Property Get AllowDeletions() As Boolean
	Property Let AllowDeletions(ByVal RHS As Boolean)
	Property Get AllowAdditions() As Boolean
	Property Let AllowAdditions(ByVal RHS As Boolean)
	Property Get DataEntry() As Boolean
	Property Let DataEntry(ByVal RHS As Boolean)
	Property Get AllowUpdating() As Byte
	Property Let AllowUpdating(ByVal RHS As Byte)
	Attribute AllowUpdating.VB_MemberFlags = "40"
	Property Get RecordsetType() As Byte
	Property Let RecordsetType(ByVal RHS As Byte)
	Property Get RecordLocks() As Byte
	Property Let RecordLocks(ByVal RHS As Byte)
	Property Get ScrollBars() As Byte
	Property Let ScrollBars(ByVal RHS As Byte)
	Property Get RecordSelectors() As Boolean
	Property Let RecordSelectors(ByVal RHS As Boolean)
	Property Get NavigationButtons() As Boolean
	Property Let NavigationButtons(ByVal RHS As Boolean)
	Property Get DividingLines() As Boolean
	Property Let DividingLines(ByVal RHS As Boolean)
	Property Get AutoResize() As Boolean
	Property Let AutoResize(ByVal RHS As Boolean)
	Property Get AutoCenter() As Boolean
	Property Let AutoCenter(ByVal RHS As Boolean)
	Property Get PopUp() As Boolean
	Property Let PopUp(ByVal RHS As Boolean)
	Property Get Modal() As Boolean
	Property Let Modal(ByVal RHS As Boolean)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get ControlBox() As Boolean
	Property Let ControlBox(ByVal RHS As Boolean)
	Property Get MinButton() As Boolean
	Property Let MinButton(ByVal RHS As Boolean)
	Attribute MinButton.VB_MemberFlags = "40"
	Property Get MaxButton() As Boolean
	Property Let MaxButton(ByVal RHS As Boolean)
	Attribute MaxButton.VB_MemberFlags = "40"
	Property Get MinMaxButtons() As Byte
	Property Let MinMaxButtons(ByVal RHS As Byte)
	Property Get CloseButton() As Boolean
	Property Let CloseButton(ByVal RHS As Boolean)
	Property Get WhatsThisButton() As Boolean
	Property Let WhatsThisButton(ByVal RHS As Boolean)
	Attribute WhatsThisButton.VB_MemberFlags = "40"
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureSizeMode() As Byte
	Property Let PictureSizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get Cycle() As Byte
	Property Let Cycle(ByVal RHS As Byte)
	Property Get MenuBar() As String
	Property Let MenuBar(ByVal RHS As String)
	Property Get Toolbar() As String
	Property Let Toolbar(ByVal RHS As String)
	Property Get ShortcutMenu() As Boolean
	Property Let ShortcutMenu(ByVal RHS As Boolean)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get GridX() As Integer
	Property Let GridX(ByVal RHS As Integer)
	Property Get GridY() As Integer
	Property Let GridY(ByVal RHS As Integer)
	Property Get LayoutForPrint() As Boolean
	Property Let LayoutForPrint(ByVal RHS As Boolean)
	Property Get FastLaserPrinting() As Boolean
	Property Let FastLaserPrinting(ByVal RHS As Boolean)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get RowHeight() As Integer
	Property Let RowHeight(ByVal RHS As Integer)
	Property Get DatasheetFontName() As String
	Property Let DatasheetFontName(ByVal RHS As String)
	Property Get DatasheetFontHeight() As Integer
	Property Let DatasheetFontHeight(ByVal RHS As Integer)
	Property Get DatasheetFontWeight() As Integer
	Property Let DatasheetFontWeight(ByVal RHS As Integer)
	Property Get DatasheetFontItalic() As Boolean
	Property Let DatasheetFontItalic(ByVal RHS As Boolean)
	Property Get DatasheetFontUnderline() As Boolean
	Property Let DatasheetFontUnderline(ByVal RHS As Boolean)
	Property Get TabularCharSet() As Byte
	Property Let TabularCharSet(ByVal RHS As Byte)
	Attribute TabularCharSet.VB_MemberFlags = "40"
	Property Get DatasheetGridlinesBehavior() As Byte
	Property Let DatasheetGridlinesBehavior(ByVal RHS As Byte)
	Property Get DatasheetGridlinesColor() As Long
	Property Let DatasheetGridlinesColor(ByVal RHS As Long)
	Property Get DatasheetCellsEffect() As Byte
	Property Let DatasheetCellsEffect(ByVal RHS As Byte)
	Property Get DatasheetForeColor() As Long
	Property Let DatasheetForeColor(ByVal RHS As Long)
	Property Get ShowGrid() As Boolean
	Property Let ShowGrid(ByVal RHS As Boolean)
	Attribute ShowGrid.VB_MemberFlags = "40"
	Property Get DatasheetBackColor() As Long
	Property Let DatasheetBackColor(ByVal RHS As Long)
	Property Get Hwnd() As Long
	Property Let Hwnd(ByVal RHS As Long)
	Property Get Count() As Integer
	Property Let Count(ByVal RHS As Integer)
	Property Get Page() As Long
	Property Let Page(ByVal RHS As Long)
	Property Get Pages() As Integer
	Property Let Pages(ByVal RHS As Integer)
	Property Get LogicalPageWidth() As Long
	Property Let LogicalPageWidth(ByVal RHS As Long)
	Attribute LogicalPageWidth.VB_MemberFlags = "40"
	Property Get LogicalPageHeight() As Long
	Property Let LogicalPageHeight(ByVal RHS As Long)
	Attribute LogicalPageHeight.VB_MemberFlags = "40"
	Property Get ZoomControl() As Long
	Property Let ZoomControl(ByVal RHS As Long)
	Attribute ZoomControl.VB_MemberFlags = "40"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Painting() As Boolean
	Property Let Painting(ByVal RHS As Boolean)
	Property Get PrtMip() As Variant
	Property Let PrtMip(ByVal RHS As Variant)
	Property Get PrtDevMode() As Variant
	Property Let PrtDevMode(ByVal RHS As Variant)
	Property Get PrtDevNames() As Variant
	Property Let PrtDevNames(ByVal RHS As Variant)
	Property Get FrozenColumns() As Integer
	Property Let FrozenColumns(ByVal RHS As Integer)
	Property Get Bookmark() As Variant
	Property Let Bookmark(ByVal RHS As Variant)
	Property Get TabularFamily() As Byte
	Property Let TabularFamily(ByVal RHS As Byte)
	Attribute TabularFamily.VB_MemberFlags = "40"
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get PaletteSource() As String
	Property Let PaletteSource(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get PaintPalette() As Variant
	Property Let PaintPalette(ByVal RHS As Variant)
	Property Get OnMenu() As String
	Property Let OnMenu(ByVal RHS As String)
	Property Get OpenArgs() As Variant
	Property Let OpenArgs(ByVal RHS As Variant)
	Property Get ConnectSynch() As Integer
	Property Let ConnectSynch(ByVal RHS As Integer)
	Attribute ConnectSynch.VB_MemberFlags = "40"
	Property Get OnCurrent() As String
	Property Let OnCurrent(ByVal RHS As String)
	Property Get OnInsert() As String
	Property Let OnInsert(ByVal RHS As String)
	Property Get BeforeInsert() As String
	Property Let BeforeInsert(ByVal RHS As String)
	Property Get AfterInsert() As String
	Property Let AfterInsert(ByVal RHS As String)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnDirty() As String
	Property Let OnDirty(ByVal RHS As String)
	Property Get OnDelete() As String
	Property Let OnDelete(ByVal RHS As String)
	Property Get BeforeDelConfirm() As String
	Property Let BeforeDelConfirm(ByVal RHS As String)
	Property Get AfterDelConfirm() As String
	Property Let AfterDelConfirm(ByVal RHS As String)
	Property Get OnOpen() As String
	Property Let OnOpen(ByVal RHS As String)
	Property Get OnLoad() As String
	Property Let OnLoad(ByVal RHS As String)
	Property Get OnResize() As String
	Property Let OnResize(ByVal RHS As String)
	Property Get OnUnload() As String
	Property Let OnUnload(ByVal RHS As String)
	Property Get OnClose() As String
	Property Let OnClose(ByVal RHS As String)
	Property Get OnActivate() As String
	Property Let OnActivate(ByVal RHS As String)
	Property Get OnDeactivate() As String
	Property Let OnDeactivate(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get KeyPreview() As Boolean
	Property Let KeyPreview(ByVal RHS As Boolean)
	Property Get OnError() As String
	Property Let OnError(ByVal RHS As String)
	Property Get OnFilter() As String
	Property Let OnFilter(ByVal RHS As String)
	Property Get OnApplyFilter() As String
	Property Let OnApplyFilter(ByVal RHS As String)
	Property Get OnTimer() As String
	Property Let OnTimer(ByVal RHS As String)
	Property Get TimerInterval() As Long
	Property Let TimerInterval(ByVal RHS As Long)
	Property Get Dirty() As Boolean
	Property Let Dirty(ByVal RHS As Boolean)
	Property Get WindowWidth() As Integer
	Property Let WindowWidth(ByVal RHS As Integer)
	Property Get WindowHeight() As Integer
	Property Let WindowHeight(ByVal RHS As Integer)
	Property Get CurrentView() As Integer
	Property Let CurrentView(ByVal RHS As Integer)
	Property Get CurrentSectionTop() As Integer
	Property Let CurrentSectionTop(ByVal RHS As Integer)
	Property Get CurrentSectionLeft() As Integer
	Property Let CurrentSectionLeft(ByVal RHS As Integer)
	Property Get SelLeft() As Long
	Property Let SelLeft(ByVal RHS As Long)
	Property Get SelTop() As Long
	Property Let SelTop(ByVal RHS As Long)
	Property Get SelWidth() As Long
	Property Let SelWidth(ByVal RHS As Long)
	Property Get SelHeight() As Long
	Property Let SelHeight(ByVal RHS As Long)
	Property Get CurrentRecord() As Long
	Property Let CurrentRecord(ByVal RHS As Long)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get InsideHeight() As Long
	Property Let InsideHeight(ByVal RHS As Long)
	Property Get InsideWidth() As Long
	Property Let InsideWidth(ByVal RHS As Long)
	Property Get PicturePalette() As Variant
	Property Let PicturePalette(ByVal RHS As Variant)
	Property Get HasModule() As Boolean
	Property Let HasModule(ByVal RHS As Boolean)
	Property Get acHiddenCurrentPage() As Long
	Property Let acHiddenCurrentPage(ByVal RHS As Long)
	Attribute acHiddenCurrentPage.VB_MemberFlags = "40"
	Property Get Orientation() As Byte
	Property Let Orientation(ByVal RHS As Byte)
	Property Get AllowDesignChanges() As Boolean
	Property Let AllowDesignChanges(ByVal RHS As Boolean)
	Attribute AllowDesignChanges.VB_MemberFlags = "40"
	Property Get ServerFilter() As String
	Property Let ServerFilter(ByVal RHS As String)
	Property Get ServerFilterByForm() As Boolean
	Property Let ServerFilterByForm(ByVal RHS As Boolean)
	Property Get MaxRecords() As Long
	Property Let MaxRecords(ByVal RHS As Long)
	Property Get UniqueTable() As String
	Property Let UniqueTable(ByVal RHS As String)
	Property Get ResyncCommand() As String
	Property Let ResyncCommand(ByVal RHS As String)
	Property Get InputParameters() As String
	Property Let InputParameters(ByVal RHS As String)
	Property Get MaxRecButton() As Boolean
	Property Let MaxRecButton(ByVal RHS As Boolean)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get NewRecord() As Integer
	Sub Undo()
	Property Get ActiveControl() As Control
	Property Get DefaultControl(ByVal ControlType As Long) As Control
	Property Get Dynaset() As Object
	Attribute Dynaset.VB_MemberFlags = "40"
	Property Get RecordsetClone() As Object
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Property Get Section(ByVal Index As Variant) As Section
	Property Get Form() As Form
	Property Get Module() As Module
	Property Get Properties() As Properties
	Property Get ConnectControl() As Control
	Attribute ConnectControl.VB_MemberFlags = "40"
	Sub Recalc()
	Sub Requery()
	Sub Refresh()
	Sub Repaint()
	Sub GoToPage(ByVal PageNumber As Long, Optional ByVal Right As Long, Optional ByVal Down As Long)
	Sub SetFocus()
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get SubdatasheetHeight() As Integer
	Property Let SubdatasheetHeight(ByVal RHS As Integer)
	Property Get SubdatasheetExpanded() As Boolean
	Property Let SubdatasheetExpanded(ByVal RHS As Boolean)
	Property Get DatasheetBorderLineStyle() As Byte
	Property Let DatasheetBorderLineStyle(ByVal RHS As Byte)
	Property Get DatasheetColumnHeaderUnderlineStyle() As Byte
	Property Let DatasheetColumnHeaderUnderlineStyle(ByVal RHS As Byte)
	Property Get HorizontalDatasheetGridlineStyle() As Byte
	Property Let HorizontalDatasheetGridlineStyle(ByVal RHS As Byte)
	Property Get VerticalDatasheetGridlineStyle() As Byte
	Property Let VerticalDatasheetGridlineStyle(ByVal RHS As Byte)
	Property Get WindowTop() As Integer
	Property Get WindowLeft() As Integer
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get OnUndo() As String
	Property Let OnUndo(ByVal RHS As String)
	Property Get OnRecordExit() As String
	Property Let OnRecordExit(ByVal RHS As String)
	Attribute OnRecordExit.VB_MemberFlags = "40"
	Property Get PivotTable() As Object
	Property Get ChartSpace() As Object
	Property Get Printer() As [_Printer]
	Property Let Printer(ByVal RHS As [_Printer])
	Property Set Printer(ByVal RHS As [_Printer])
	Property Get Moveable() As Boolean
	Property Let Moveable(ByVal RHS As Boolean)
	Property Get BeginBatchEdit() As String
	Property Let BeginBatchEdit(ByVal RHS As String)
	Attribute BeginBatchEdit.VB_MemberFlags = "40"
	Property Get UndoBatchEdit() As String
	Property Let UndoBatchEdit(ByVal RHS As String)
	Attribute UndoBatchEdit.VB_MemberFlags = "40"
	Property Get BeforeBeginTransaction() As String
	Property Let BeforeBeginTransaction(ByVal RHS As String)
	Attribute BeforeBeginTransaction.VB_MemberFlags = "40"
	Property Get AfterBeginTransaction() As String
	Property Let AfterBeginTransaction(ByVal RHS As String)
	Attribute AfterBeginTransaction.VB_MemberFlags = "40"
	Property Get BeforeCommitTransaction() As String
	Property Let BeforeCommitTransaction(ByVal RHS As String)
	Attribute BeforeCommitTransaction.VB_MemberFlags = "40"
	Property Get AfterCommitTransaction() As String
	Property Let AfterCommitTransaction(ByVal RHS As String)
	Attribute AfterCommitTransaction.VB_MemberFlags = "40"
	Property Get RollbackTransaction() As String
	Property Let RollbackTransaction(ByVal RHS As String)
	Attribute RollbackTransaction.VB_MemberFlags = "40"
	Property Get AllowFormView() As Boolean
	Property Let AllowFormView(ByVal RHS As Boolean)
	Property Get AllowDatasheetView() As Boolean
	Property Let AllowDatasheetView(ByVal RHS As Boolean)
	Property Get AllowPivotTableView() As Boolean
	Property Let AllowPivotTableView(ByVal RHS As Boolean)
	Property Get AllowPivotChartView() As Boolean
	Property Let AllowPivotChartView(ByVal RHS As Boolean)
	Property Get OnConnect() As String
	Property Let OnConnect(ByVal RHS As String)
	Property Get OnDisconnect() As String
	Property Let OnDisconnect(ByVal RHS As String)
	Property Get PivotTableChange() As String
	Property Let PivotTableChange(ByVal RHS As String)
	Property Get Query() As String
	Property Let Query(ByVal RHS As String)
	Property Get BeforeQuery() As String
	Property Let BeforeQuery(ByVal RHS As String)
	Property Get SelectionChange() As String
	Property Let SelectionChange(ByVal RHS As String)
	Property Get CommandBeforeExecute() As String
	Property Let CommandBeforeExecute(ByVal RHS As String)
	Property Get CommandChecked() As String
	Property Let CommandChecked(ByVal RHS As String)
	Property Get CommandEnabled() As String
	Property Let CommandEnabled(ByVal RHS As String)
	Property Get CommandExecute() As String
	Property Let CommandExecute(ByVal RHS As String)
	Property Get DataSetChange() As String
	Property Let DataSetChange(ByVal RHS As String)
	Property Get BeforeScreenTip() As String
	Property Let BeforeScreenTip(ByVal RHS As String)
	Property Get AfterFinalRender() As String
	Property Let AfterFinalRender(ByVal RHS As String)
	Property Get AfterRender() As String
	Property Let AfterRender(ByVal RHS As String)
	Property Get AfterLayout() As String
	Property Let AfterLayout(ByVal RHS As String)
	Property Get BeforeRender() As String
	Property Let BeforeRender(ByVal RHS As String)
	Property Get MouseWheel() As String
	Property Let MouseWheel(ByVal RHS As String)
	Property Get ViewChange() As String
	Property Let ViewChange(ByVal RHS As String)
	Property Get DataChange() As String
	Property Let DataChange(ByVal RHS As String)
	Property Get FetchDefaults() As Boolean
	Property Let FetchDefaults(ByVal RHS As Boolean)
	Property Get BatchUpdates() As Boolean
	Property Let BatchUpdates(ByVal RHS As Boolean)
	Attribute BatchUpdates.VB_MemberFlags = "40"
	Property Get CommitOnClose() As Byte
	Property Let CommitOnClose(ByVal RHS As Byte)
	Attribute CommitOnClose.VB_MemberFlags = "40"
	Property Get CommitOnNavigation() As Boolean
	Property Let CommitOnNavigation(ByVal RHS As Boolean)
	Attribute CommitOnNavigation.VB_MemberFlags = "40"
	Property Get UseDefaultPrinter() As Boolean
	Property Let UseDefaultPrinter(ByVal RHS As Boolean)
	Property Get RecordSourceQualifier() As String
	Property Let RecordSourceQualifier(ByVal RHS As String)
End Class

Alias [_Report2] As ReportOldV10

Class ReportOldV10
	Attribute VB_Creatable = True
	Event Open(ByRef Cancel As Integer)
	Event Close()
	Event Activate()
	Event Deactivate()
	Event Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Event NoData(ByRef Cancel As Integer)
	Event Page()
	Property Get FormName() As String
	Property Let FormName(ByVal RHS As String)
	Attribute FormName.VB_MemberFlags = "40"
	Property Get RecordSource() As String
	Property Let RecordSource(ByVal RHS As String)
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get FilterOn() As Boolean
	Property Let FilterOn(ByVal RHS As Boolean)
	Property Get OrderBy() As String
	Property Let OrderBy(ByVal RHS As String)
	Property Get OrderByOn() As Boolean
	Property Let OrderByOn(ByVal RHS As Boolean)
	Property Get ServerFilter() As String
	Property Let ServerFilter(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get RecordLocks() As Byte
	Property Let RecordLocks(ByVal RHS As Byte)
	Property Get PageHeader() As Byte
	Property Let PageHeader(ByVal RHS As Byte)
	Property Get PageFooter() As Byte
	Property Let PageFooter(ByVal RHS As Byte)
	Property Get DateGrouping() As Byte
	Property Let DateGrouping(ByVal RHS As Byte)
	Property Get GrpKeepTogether() As Byte
	Property Let GrpKeepTogether(ByVal RHS As Byte)
	Property Get MinButton() As Boolean
	Property Let MinButton(ByVal RHS As Boolean)
	Attribute MinButton.VB_MemberFlags = "40"
	Property Get MaxButton() As Boolean
	Property Let MaxButton(ByVal RHS As Boolean)
	Attribute MaxButton.VB_MemberFlags = "40"
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureSizeMode() As Byte
	Property Let PictureSizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PicturePages() As Byte
	Property Let PicturePages(ByVal RHS As Byte)
	Property Get MenuBar() As String
	Property Let MenuBar(ByVal RHS As String)
	Property Get Toolbar() As String
	Property Let Toolbar(ByVal RHS As String)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get GridX() As Integer
	Property Let GridX(ByVal RHS As Integer)
	Property Get GridY() As Integer
	Property Let GridY(ByVal RHS As Integer)
	Property Get LayoutForPrint() As Boolean
	Property Let LayoutForPrint(ByVal RHS As Boolean)
	Property Get FastLaserPrinting() As Boolean
	Property Let FastLaserPrinting(ByVal RHS As Boolean)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Hwnd() As Long
	Property Let Hwnd(ByVal RHS As Long)
	Property Get Count() As Integer
	Property Let Count(ByVal RHS As Integer)
	Property Get Page() As Long
	Property Let Page(ByVal RHS As Long)
	Property Get Pages() As Integer
	Property Let Pages(ByVal RHS As Integer)
	Property Get LogicalPageWidth() As Long
	Property Let LogicalPageWidth(ByVal RHS As Long)
	Attribute LogicalPageWidth.VB_MemberFlags = "40"
	Property Get LogicalPageHeight() As Long
	Property Let LogicalPageHeight(ByVal RHS As Long)
	Attribute LogicalPageHeight.VB_MemberFlags = "40"
	Property Get ZoomControl() As Long
	Property Let ZoomControl(ByVal RHS As Long)
	Attribute ZoomControl.VB_MemberFlags = "40"
	Property Get HasData() As Long
	Property Let HasData(ByVal RHS As Long)
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get PrintSection() As Boolean
	Property Let PrintSection(ByVal RHS As Boolean)
	Property Get NextRecord() As Boolean
	Property Let NextRecord(ByVal RHS As Boolean)
	Property Get MoveLayout() As Boolean
	Property Let MoveLayout(ByVal RHS As Boolean)
	Property Get FormatCount() As Integer
	Property Let FormatCount(ByVal RHS As Integer)
	Property Get PrintCount() As Integer
	Property Let PrintCount(ByVal RHS As Integer)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Painting() As Boolean
	Property Let Painting(ByVal RHS As Boolean)
	Property Get PrtMip() As Variant
	Property Let PrtMip(ByVal RHS As Variant)
	Property Get PrtDevMode() As Variant
	Property Let PrtDevMode(ByVal RHS As Variant)
	Property Get PrtDevNames() As Variant
	Property Let PrtDevNames(ByVal RHS As Variant)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get CurrentX() As Single
	Property Let CurrentX(ByVal RHS As Single)
	Property Get CurrentY() As Single
	Property Let CurrentY(ByVal RHS As Single)
	Property Get ScaleHeight() As Single
	Property Let ScaleHeight(ByVal RHS As Single)
	Property Get ScaleLeft() As Single
	Property Let ScaleLeft(ByVal RHS As Single)
	Property Get ScaleMode() As Integer
	Property Let ScaleMode(ByVal RHS As Integer)
	Property Get ScaleTop() As Single
	Property Let ScaleTop(ByVal RHS As Single)
	Property Get ScaleWidth() As Single
	Property Let ScaleWidth(ByVal RHS As Single)
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get FontItalic() As Integer
	Property Let FontItalic(ByVal RHS As Integer)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontUnderline() As Integer
	Property Let FontUnderline(ByVal RHS As Integer)
	Property Get DrawMode() As Integer
	Property Let DrawMode(ByVal RHS As Integer)
	Property Get DrawStyle() As Integer
	Property Let DrawStyle(ByVal RHS As Integer)
	Property Get DrawWidth() As Integer
	Property Let DrawWidth(ByVal RHS As Integer)
	Property Get FillColor() As Long
	Property Let FillColor(ByVal RHS As Long)
	Property Get FillStyle() As Integer
	Property Let FillStyle(ByVal RHS As Integer)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get PaletteSource() As String
	Property Let PaletteSource(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get PaintPalette() As Variant
	Property Let PaintPalette(ByVal RHS As Variant)
	Property Get OnMenu() As String
	Property Let OnMenu(ByVal RHS As String)
	Property Get OnOpen() As String
	Property Let OnOpen(ByVal RHS As String)
	Property Get OnClose() As String
	Property Let OnClose(ByVal RHS As String)
	Property Get OnActivate() As String
	Property Let OnActivate(ByVal RHS As String)
	Property Get OnDeactivate() As String
	Property Let OnDeactivate(ByVal RHS As String)
	Property Get OnNoData() As String
	Property Let OnNoData(ByVal RHS As String)
	Property Get OnPage() As String
	Property Let OnPage(ByVal RHS As String)
	Property Get OnError() As String
	Property Let OnError(ByVal RHS As String)
	Property Get Dirty() As Boolean
	Property Let Dirty(ByVal RHS As Boolean)
	Property Get CurrentRecord() As Long
	Property Let CurrentRecord(ByVal RHS As Long)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get PicturePalette() As Variant
	Property Let PicturePalette(ByVal RHS As Variant)
	Property Get HasModule() As Boolean
	Property Let HasModule(ByVal RHS As Boolean)
	Property Get acHiddenCurrentPage() As Long
	Property Let acHiddenCurrentPage(ByVal RHS As Long)
	Attribute acHiddenCurrentPage.VB_MemberFlags = "40"
	Property Get Orientation() As Byte
	Property Let Orientation(ByVal RHS As Byte)
	Property Get InputParameters() As String
	Property Let InputParameters(ByVal RHS As String)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ActiveControl() As Control
	Property Get DefaultControl(ByVal ControlType As Long) As Control
	Sub Circle(ByVal flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal radius As Single, ByVal color As Long, ByVal start As Single, ByVal end As Single, ByVal aspect As Single)
	Sub Line(ByVal flags As Integer, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single, ByVal color As Long)
	Sub PSet(ByVal flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal color As Long)
	Sub Scale(ByVal flags As Integer, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single)
	Function TextWidth(ByVal Expr As String) As Single
	Function TextHeight(ByVal Expr As String) As Single
	Sub Print(ByVal Expr As String)
	Property Get Section(ByVal Index As Variant) As Section
	Property Get GroupLevel(ByVal Index As Long) As GroupLevel
	Property Get Report() As Report
	Property Get Module() As Module
	Property Get Properties() As Properties
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get AutoResize() As Boolean
	Property Let AutoResize(ByVal RHS As Boolean)
	Property Get AutoCenter() As Boolean
	Property Let AutoCenter(ByVal RHS As Boolean)
	Property Get PopUp() As Boolean
	Property Let PopUp(ByVal RHS As Boolean)
	Property Get Modal() As Boolean
	Property Let Modal(ByVal RHS As Boolean)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get ControlBox() As Boolean
	Property Let ControlBox(ByVal RHS As Boolean)
	Property Get MinMaxButtons() As Byte
	Property Let MinMaxButtons(ByVal RHS As Byte)
	Property Get CloseButton() As Boolean
	Property Let CloseButton(ByVal RHS As Boolean)
	Property Get WindowWidth() As Integer
	Property Let WindowWidth(ByVal RHS As Integer)
	Property Get WindowHeight() As Integer
	Property Let WindowHeight(ByVal RHS As Integer)
	Property Get WindowTop() As Integer
	Property Get WindowLeft() As Integer
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get OpenArgs() As Variant
	Property Let OpenArgs(ByVal RHS As Variant)
	Property Get Printer() As [_Printer]
	Property Let Printer(ByVal RHS As [_Printer])
	Property Set Printer(ByVal RHS As [_Printer])
	Property Get Moveable() As Boolean
	Property Let Moveable(ByVal RHS As Boolean)
	Property Get UseDefaultPrinter() As Boolean
	Property Let UseDefaultPrinter(ByVal RHS As Boolean)
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Property Get RecordSourceQualifier() As String
	Property Let RecordSourceQualifier(ByVal RHS As String)
	Property Get Shape() As String
End Class

Enum AcDefView
	acDefViewSingle = 0
	acDefViewContinuous = 1
	acDefViewDatasheet = 2
	acDefViewPivotTable = 3
	acDefViewPivotChart = 4
	acDefViewSplitForm = 5
End Enum

Enum AcCurrentView
	acCurViewDesign = 0
	acCurViewFormBrowse = 1
	acCurViewDatasheet = 2
	acCurViewPivotTable = 3
	acCurViewPivotChart = 4
	acCurViewPreview = 5
	acCurViewReportBrowse = 6
	acCurViewLayout = 7
End Enum

Enum AcFileFormat
	acFileFormatAccess2 = 2
	acFileFormatAccess95 = 7
	acFileFormatAccess97 = 8
	acFileFormatAccess2000 = 9
	acFileFormatAccess2002 = 10
	acFileFormatAccess2007 = 12
End Enum

Enum AcExportXMLObjectType
	acExportTable = 0
	acExportQuery = 1
	acExportForm = 2
	acExportReport = 3
	acExportServerView = 7
	acExportStoredProcedure = 9
	acExportFunction = 10
End Enum

Enum AcExportXMLSchemaFormat
	acSchemaNone = 0
	acSchemaXSD = 1
End Enum

Enum AcExportXMLEncoding
	acUTF8 = 0
	acUTF16 = 1
End Enum

Enum AcPrintColor
	acPRCMMonochrome = 1
	acPRCMColor = 2
End Enum

Enum AcPrintDuplex
	acPRDPSimplex = 1
	acPRDPHorizontal = 2
	acPRDPVertical = 3
End Enum

Enum AcPrintOrientation
	acPRORPortrait = 1
	acPRORLandscape = 2
End Enum

Enum AcPrintObjQuality
	acPRPQDraft = -1
	acPRPQLow = -2
	acPRPQMedium = -3
	acPRPQHigh = -4
End Enum

Enum AcPrintPaperBin
	acPRBNUpper = 1
	acPRBNLower = 2
	acPRBNMiddle = 3
	acPRBNManual = 4
	acPRBNEnvelope = 5
	acPRBNEnvManual = 6
	acPRBNAuto = 7
	acPRBNTractor = 8
	acPRBNSmallFmt = 9
	acPRBNLargeFmt = 10
	acPRBNLargeCapacity = 11
	acPRBNCassette = 14
	acPRBNFormSource = 15
End Enum

Enum AcPrintPaperSize
	acPRPSLetter = 1
	acPRPSLetterSmall = 2
	acPRPSTabloid = 3
	acPRPSLedger = 4
	acPRPSLegal = 5
	acPRPSStatement = 6
	acPRPSExecutive = 7
	acPRPSA3 = 8
	acPRPSA4 = 9
	acPRPSA4Small = 10
	acPRPSA5 = 11
	acPRPSB4 = 12
	acPRPSB5 = 13
	acPRPSFolio = 14
	acPRPSQuarto = 15
	acPRPS10x14 = 16
	acPRPS11x17 = 17
	acPRPSNote = 18
	acPRPSEnv9 = 19
	acPRPSEnv10 = 20
	acPRPSEnv11 = 21
	acPRPSEnv12 = 22
	acPRPSEnv14 = 23
	acPRPSCSheet = 24
	acPRPSDSheet = 25
	acPRPSESheet = 26
	acPRPSEnvDL = 27
	acPRPSEnvC3 = 29
	acPRPSEnvC4 = 30
	acPRPSEnvC5 = 28
	acPRPSEnvC6 = 31
	acPRPSEnvC65 = 32
	acPRPSEnvB4 = 33
	acPRPSEnvB5 = 34
	acPRPSEnvB6 = 35
	acPRPSEnvItaly = 36
	acPRPSEnvMonarch = 37
	acPRPSEnvPersonal = 38
	acPRPSFanfoldUS = 39
	acPRPSFanfoldStdGerman = 40
	acPRPSFanfoldLglGerman = 41
	acPRPSUser = 256
End Enum

Enum AcPrintItemLayout
	acPRHorizontalColumnLayout = 1953
	acPRVerticalColumnLayout = 1954
End Enum

Enum AcImportXMLOption
	acStructureOnly = 0
	acStructureAndData = 1
	acAppendData = 2
End Enum

Class AllFunctions
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal var As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Enum AcExportXMLOtherFlags
	acEmbedSchema = 1
	acExcludePrimaryKeyAndIndexes = 2
	acRunFromServer = 4
	acLiveReportSource = 8
	acPersistReportML = 16
	acExportAllTableAndFieldProperties = 32
End Enum

Enum AcTransformXMLScriptOption
	acEnableScript = 0
	acPromptScript = 1
	acDisableScript = 2
End Enum

Class AdditionalData
	Attribute VB_Creatable = True
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Item(ByVal Index As Variant) As [_AdditionalData]
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal var As String) As [_AdditionalData]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
End Class

Alias [_AdditionalData] As AdditionalData

Class AutoCorrect
	Attribute VB_Creatable = True
	Property Get DisplayAutoCorrectOptions() As Boolean
	Property Let DisplayAutoCorrectOptions(ByVal RHS As Boolean)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_AutoCorrect] As AutoCorrect

Class DependencyObjects
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As AccessObject
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_DependencyObjects] As DependencyObjects

Class DependencyInfo
	Attribute VB_Creatable = True
	Property Get Parent() As Object
	Property Get Dependants() As [_DependencyObjects]
	Property Get Dependencies() As [_DependencyObjects]
	Property Get OutOfDateObjects() As [_DependencyObjects]
	Property Get InsufficientPermissions() As [_DependencyObjects]
	Property Get UnsupportedObjects() As [_DependencyObjects]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_DependencyInfo] As DependencyInfo

Class SmartTags
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_SmartTag]
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal Name As String) As [_SmartTag]
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_SmartTags] As SmartTags

Class SmartTagAction
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Name() As String
	Sub Execute()
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_SmartTagAction] As SmartTagAction

Class SmartTagActions
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Count() As Long
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_SmartTagAction]
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_SmartTagActions] As SmartTagActions

Class SmartTagProperty
	Attribute VB_Creatable = True
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Attribute Value.VB_UserMemId = 0
	Sub Delete()
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_SmartTagProperty] As SmartTagProperty

Class SmartTagProperties
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Count() As Long
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_SmartTagProperty]
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Value As Variant) As [_SmartTagProperty]
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_SmartTagProperties] As SmartTagProperties

Class SmartTag
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Name() As String
	Property Get Parent() As Object
	Property Get Properties() As [_SmartTagProperties]
	Property Get SmartTagActions() As [_SmartTagActions]
	Property Get XML() As String
	Sub Delete()
	Property Get IsMissing() As Boolean
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_SmartTag] As SmartTag

Class ImportExportSpecification
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Execute(Optional ByVal Prompt As Variant)
	Sub Delete()
	Property Get XML() As String
	Property Let XML(ByVal RHS As String)
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class ImportExportSpecifications
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Count() As Long
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As ImportExportSpecification
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function Add(ByVal Name As String, ByVal SpecificationDefinition As String) As ImportExportSpecification
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_Form3] As Form

Class [_FormEvents2]
	Sub Load()
	Sub Current()
	Sub BeforeInsert(ByRef Cancel As Integer)
	Sub AfterInsert()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Delete(ByRef Cancel As Integer)
	Sub BeforeDelConfirm(ByRef Cancel As Integer, ByRef Response As Integer)
	Sub AfterDelConfirm(ByRef Status As Integer)
	Sub Open(ByRef Cancel As Integer)
	Sub Resize()
	Sub Unload(ByRef Cancel As Integer)
	Sub Close()
	Sub Activate()
	Sub Deactivate()
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Sub Timer()
	Sub Filter(ByRef Cancel As Integer, ByRef FilterType As Integer)
	Sub ApplyFilter(ByRef Cancel As Integer, ByRef ApplyType As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Undo(ByRef Cancel As Integer)
	Sub RecordExit(ByRef Cancel As Integer)
	Attribute RecordExit.VB_MemberFlags = "40"
	Sub BeginBatchEdit(ByRef Cancel As Integer)
	Attribute BeginBatchEdit.VB_MemberFlags = "40"
	Sub UndoBatchEdit(ByRef Cancel As Integer)
	Attribute UndoBatchEdit.VB_MemberFlags = "40"
	Sub OnConnect()
	Sub OnDisconnect()
	Sub PivotTableChange(ByVal Reason As Long)
	Sub Query()
	Sub BeforeQuery()
	Sub SelectionChange()
	Sub CommandBeforeExecute(ByVal Command As Variant, ByVal Cancel As Object)
	Sub CommandChecked(ByVal Command As Variant, ByVal Checked As Object)
	Sub CommandEnabled(ByVal Command As Variant, ByVal Enabled As Object)
	Sub CommandExecute(ByVal Command As Variant)
	Sub DataSetChange()
	Sub BeforeScreenTip(ByVal ScreenTipText As Object, ByVal SourceObject As Object)
	Sub BeforeRender(ByVal drawObject As Object, ByVal chartObject As Object, ByVal Cancel As Object)
	Sub AfterRender(ByVal drawObject As Object, ByVal chartObject As Object)
	Sub AfterFinalRender(ByVal drawObject As Object)
	Sub AfterLayout(ByVal drawObject As Object)
	Sub MouseWheel(ByVal Page As Boolean, ByVal Count As Long)
	Sub ViewChange(ByVal Reason As Long)
	Sub DataChange(ByVal Reason As Long)
End Class

Class Form
	Attribute VB_Creatable = True
	Event Load()
	Event Current()
	Event BeforeInsert(ByRef Cancel As Integer)
	Event AfterInsert()
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Delete(ByRef Cancel As Integer)
	Event BeforeDelConfirm(ByRef Cancel As Integer, ByRef Response As Integer)
	Event AfterDelConfirm(ByRef Status As Integer)
	Event Open(ByRef Cancel As Integer)
	Event Resize()
	Event Unload(ByRef Cancel As Integer)
	Event Close()
	Event Activate()
	Event Deactivate()
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Event Timer()
	Event Filter(ByRef Cancel As Integer, ByRef FilterType As Integer)
	Event ApplyFilter(ByRef Cancel As Integer, ByRef ApplyType As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Undo(ByRef Cancel As Integer)
	Event RecordExit(ByRef Cancel As Integer)
	Attribute RecordExit.VB_MemberFlags = "40"
	Event BeginBatchEdit(ByRef Cancel As Integer)
	Attribute BeginBatchEdit.VB_MemberFlags = "40"
	Event UndoBatchEdit(ByRef Cancel As Integer)
	Attribute UndoBatchEdit.VB_MemberFlags = "40"
	Event OnConnect()
	Event OnDisconnect()
	Event PivotTableChange(ByVal Reason As Long)
	Event Query()
	Event BeforeQuery()
	Event SelectionChange()
	Event CommandBeforeExecute(ByVal Command As Variant, ByVal Cancel As Object)
	Event CommandChecked(ByVal Command As Variant, ByVal Checked As Object)
	Event CommandEnabled(ByVal Command As Variant, ByVal Enabled As Object)
	Event CommandExecute(ByVal Command As Variant)
	Event DataSetChange()
	Event BeforeScreenTip(ByVal ScreenTipText As Object, ByVal SourceObject As Object)
	Event BeforeRender(ByVal drawObject As Object, ByVal chartObject As Object, ByVal Cancel As Object)
	Event AfterRender(ByVal drawObject As Object, ByVal chartObject As Object)
	Event AfterFinalRender(ByVal drawObject As Object)
	Event AfterLayout(ByVal drawObject As Object)
	Event MouseWheel(ByVal Page As Boolean, ByVal Count As Long)
	Event ViewChange(ByVal Reason As Long)
	Event DataChange(ByVal Reason As Long)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get FormName() As String
	Property Let FormName(ByVal RHS As String)
	Attribute FormName.VB_MemberFlags = "40"
	Property Get RecordSource() As String
	Property Let RecordSource(ByVal RHS As String)
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get FilterOn() As Boolean
	Property Let FilterOn(ByVal RHS As Boolean)
	Property Get OrderBy() As String
	Property Let OrderBy(ByVal RHS As String)
	Property Get OrderByOn() As Boolean
	Property Let OrderByOn(ByVal RHS As Boolean)
	Property Get AllowFilters() As Boolean
	Property Let AllowFilters(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get DefaultView() As Byte
	Property Let DefaultView(ByVal RHS As Byte)
	Property Get ViewsAllowed() As Byte
	Property Let ViewsAllowed(ByVal RHS As Byte)
	Property Get AllowEditing() As Boolean
	Property Let AllowEditing(ByVal RHS As Boolean)
	Attribute AllowEditing.VB_MemberFlags = "40"
	Property Get DefaultEditing() As Integer
	Property Let DefaultEditing(ByVal RHS As Integer)
	Attribute DefaultEditing.VB_MemberFlags = "40"
	Property Get AllowEdits() As Boolean
	Property Let AllowEdits(ByVal RHS As Boolean)
	Property Get AllowDeletions() As Boolean
	Property Let AllowDeletions(ByVal RHS As Boolean)
	Property Get AllowAdditions() As Boolean
	Property Let AllowAdditions(ByVal RHS As Boolean)
	Property Get DataEntry() As Boolean
	Property Let DataEntry(ByVal RHS As Boolean)
	Property Get AllowUpdating() As Byte
	Property Let AllowUpdating(ByVal RHS As Byte)
	Attribute AllowUpdating.VB_MemberFlags = "40"
	Property Get RecordsetType() As Byte
	Property Let RecordsetType(ByVal RHS As Byte)
	Property Get RecordLocks() As Byte
	Property Let RecordLocks(ByVal RHS As Byte)
	Property Get ScrollBars() As Byte
	Property Let ScrollBars(ByVal RHS As Byte)
	Property Get RecordSelectors() As Boolean
	Property Let RecordSelectors(ByVal RHS As Boolean)
	Property Get NavigationButtons() As Boolean
	Property Let NavigationButtons(ByVal RHS As Boolean)
	Property Get DividingLines() As Boolean
	Property Let DividingLines(ByVal RHS As Boolean)
	Property Get AutoResize() As Boolean
	Property Let AutoResize(ByVal RHS As Boolean)
	Property Get AutoCenter() As Boolean
	Property Let AutoCenter(ByVal RHS As Boolean)
	Property Get PopUp() As Boolean
	Property Let PopUp(ByVal RHS As Boolean)
	Property Get Modal() As Boolean
	Property Let Modal(ByVal RHS As Boolean)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get ControlBox() As Boolean
	Property Let ControlBox(ByVal RHS As Boolean)
	Property Get MinButton() As Boolean
	Property Let MinButton(ByVal RHS As Boolean)
	Attribute MinButton.VB_MemberFlags = "40"
	Property Get MaxButton() As Boolean
	Property Let MaxButton(ByVal RHS As Boolean)
	Attribute MaxButton.VB_MemberFlags = "40"
	Property Get MinMaxButtons() As Byte
	Property Let MinMaxButtons(ByVal RHS As Byte)
	Property Get CloseButton() As Boolean
	Property Let CloseButton(ByVal RHS As Boolean)
	Property Get WhatsThisButton() As Boolean
	Property Let WhatsThisButton(ByVal RHS As Boolean)
	Attribute WhatsThisButton.VB_MemberFlags = "40"
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureSizeMode() As Byte
	Property Let PictureSizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get Cycle() As Byte
	Property Let Cycle(ByVal RHS As Byte)
	Property Get MenuBar() As String
	Property Let MenuBar(ByVal RHS As String)
	Property Get Toolbar() As String
	Property Let Toolbar(ByVal RHS As String)
	Property Get ShortcutMenu() As Boolean
	Property Let ShortcutMenu(ByVal RHS As Boolean)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get GridX() As Integer
	Property Let GridX(ByVal RHS As Integer)
	Property Get GridY() As Integer
	Property Let GridY(ByVal RHS As Integer)
	Property Get LayoutForPrint() As Boolean
	Property Let LayoutForPrint(ByVal RHS As Boolean)
	Property Get FastLaserPrinting() As Boolean
	Property Let FastLaserPrinting(ByVal RHS As Boolean)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get RowHeight() As Integer
	Property Let RowHeight(ByVal RHS As Integer)
	Property Get DatasheetFontName() As String
	Property Let DatasheetFontName(ByVal RHS As String)
	Property Get DatasheetFontHeight() As Integer
	Property Let DatasheetFontHeight(ByVal RHS As Integer)
	Property Get DatasheetFontWeight() As Integer
	Property Let DatasheetFontWeight(ByVal RHS As Integer)
	Property Get DatasheetFontItalic() As Boolean
	Property Let DatasheetFontItalic(ByVal RHS As Boolean)
	Property Get DatasheetFontUnderline() As Boolean
	Property Let DatasheetFontUnderline(ByVal RHS As Boolean)
	Property Get TabularCharSet() As Byte
	Property Let TabularCharSet(ByVal RHS As Byte)
	Attribute TabularCharSet.VB_MemberFlags = "40"
	Property Get DatasheetGridlinesBehavior() As Byte
	Property Let DatasheetGridlinesBehavior(ByVal RHS As Byte)
	Property Get DatasheetGridlinesColor() As Long
	Property Let DatasheetGridlinesColor(ByVal RHS As Long)
	Property Get DatasheetCellsEffect() As Byte
	Property Let DatasheetCellsEffect(ByVal RHS As Byte)
	Property Get DatasheetForeColor() As Long
	Property Let DatasheetForeColor(ByVal RHS As Long)
	Property Get ShowGrid() As Boolean
	Property Let ShowGrid(ByVal RHS As Boolean)
	Attribute ShowGrid.VB_MemberFlags = "40"
	Property Get DatasheetBackColor() As Long
	Property Let DatasheetBackColor(ByVal RHS As Long)
	Property Get Hwnd() As Long
	Property Let Hwnd(ByVal RHS As Long)
	Property Get Count() As Integer
	Property Let Count(ByVal RHS As Integer)
	Property Get Page() As Long
	Property Let Page(ByVal RHS As Long)
	Property Get Pages() As Integer
	Property Let Pages(ByVal RHS As Integer)
	Property Get LogicalPageWidth() As Long
	Property Let LogicalPageWidth(ByVal RHS As Long)
	Attribute LogicalPageWidth.VB_MemberFlags = "40"
	Property Get LogicalPageHeight() As Long
	Property Let LogicalPageHeight(ByVal RHS As Long)
	Attribute LogicalPageHeight.VB_MemberFlags = "40"
	Property Get ZoomControl() As Long
	Property Let ZoomControl(ByVal RHS As Long)
	Attribute ZoomControl.VB_MemberFlags = "40"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Painting() As Boolean
	Property Let Painting(ByVal RHS As Boolean)
	Property Get PrtMip() As Variant
	Property Let PrtMip(ByVal RHS As Variant)
	Property Get PrtDevMode() As Variant
	Property Let PrtDevMode(ByVal RHS As Variant)
	Property Get PrtDevNames() As Variant
	Property Let PrtDevNames(ByVal RHS As Variant)
	Property Get FrozenColumns() As Integer
	Property Let FrozenColumns(ByVal RHS As Integer)
	Property Get Bookmark() As Variant
	Property Let Bookmark(ByVal RHS As Variant)
	Property Get TabularFamily() As Byte
	Property Let TabularFamily(ByVal RHS As Byte)
	Attribute TabularFamily.VB_MemberFlags = "40"
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get PaletteSource() As String
	Property Let PaletteSource(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get PaintPalette() As Variant
	Property Let PaintPalette(ByVal RHS As Variant)
	Property Get OnMenu() As String
	Property Let OnMenu(ByVal RHS As String)
	Attribute OnMenu.VB_MemberFlags = "40"
	Property Get OpenArgs() As Variant
	Property Let OpenArgs(ByVal RHS As Variant)
	Property Get ConnectSynch() As Integer
	Property Let ConnectSynch(ByVal RHS As Integer)
	Attribute ConnectSynch.VB_MemberFlags = "40"
	Property Get OnCurrent() As String
	Property Let OnCurrent(ByVal RHS As String)
	Property Get OnInsert() As String
	Property Let OnInsert(ByVal RHS As String)
	Property Get BeforeInsert() As String
	Property Let BeforeInsert(ByVal RHS As String)
	Property Get AfterInsert() As String
	Property Let AfterInsert(ByVal RHS As String)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnDirty() As String
	Property Let OnDirty(ByVal RHS As String)
	Property Get OnDelete() As String
	Property Let OnDelete(ByVal RHS As String)
	Property Get BeforeDelConfirm() As String
	Property Let BeforeDelConfirm(ByVal RHS As String)
	Property Get AfterDelConfirm() As String
	Property Let AfterDelConfirm(ByVal RHS As String)
	Property Get OnOpen() As String
	Property Let OnOpen(ByVal RHS As String)
	Property Get OnLoad() As String
	Property Let OnLoad(ByVal RHS As String)
	Property Get OnResize() As String
	Property Let OnResize(ByVal RHS As String)
	Property Get OnUnload() As String
	Property Let OnUnload(ByVal RHS As String)
	Property Get OnClose() As String
	Property Let OnClose(ByVal RHS As String)
	Property Get OnActivate() As String
	Property Let OnActivate(ByVal RHS As String)
	Property Get OnDeactivate() As String
	Property Let OnDeactivate(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get KeyPreview() As Boolean
	Property Let KeyPreview(ByVal RHS As Boolean)
	Property Get OnError() As String
	Property Let OnError(ByVal RHS As String)
	Property Get OnFilter() As String
	Property Let OnFilter(ByVal RHS As String)
	Property Get OnApplyFilter() As String
	Property Let OnApplyFilter(ByVal RHS As String)
	Property Get OnTimer() As String
	Property Let OnTimer(ByVal RHS As String)
	Property Get TimerInterval() As Long
	Property Let TimerInterval(ByVal RHS As Long)
	Property Get Dirty() As Boolean
	Property Let Dirty(ByVal RHS As Boolean)
	Property Get WindowWidth() As Integer
	Property Let WindowWidth(ByVal RHS As Integer)
	Property Get WindowHeight() As Integer
	Property Let WindowHeight(ByVal RHS As Integer)
	Property Get CurrentView() As Integer
	Property Let CurrentView(ByVal RHS As Integer)
	Property Get CurrentSectionTop() As Integer
	Property Let CurrentSectionTop(ByVal RHS As Integer)
	Property Get CurrentSectionLeft() As Integer
	Property Let CurrentSectionLeft(ByVal RHS As Integer)
	Property Get SelLeft() As Long
	Property Let SelLeft(ByVal RHS As Long)
	Property Get SelTop() As Long
	Property Let SelTop(ByVal RHS As Long)
	Property Get SelWidth() As Long
	Property Let SelWidth(ByVal RHS As Long)
	Property Get SelHeight() As Long
	Property Let SelHeight(ByVal RHS As Long)
	Property Get CurrentRecord() As Long
	Property Let CurrentRecord(ByVal RHS As Long)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get InsideHeight() As Long
	Property Let InsideHeight(ByVal RHS As Long)
	Property Get InsideWidth() As Long
	Property Let InsideWidth(ByVal RHS As Long)
	Property Get PicturePalette() As Variant
	Property Let PicturePalette(ByVal RHS As Variant)
	Property Get HasModule() As Boolean
	Property Let HasModule(ByVal RHS As Boolean)
	Property Get acHiddenCurrentPage() As Long
	Property Let acHiddenCurrentPage(ByVal RHS As Long)
	Attribute acHiddenCurrentPage.VB_MemberFlags = "40"
	Property Get Orientation() As Byte
	Property Let Orientation(ByVal RHS As Byte)
	Property Get AllowDesignChanges() As Boolean
	Property Let AllowDesignChanges(ByVal RHS As Boolean)
	Attribute AllowDesignChanges.VB_MemberFlags = "40"
	Property Get ServerFilter() As String
	Property Let ServerFilter(ByVal RHS As String)
	Property Get ServerFilterByForm() As Boolean
	Property Let ServerFilterByForm(ByVal RHS As Boolean)
	Property Get MaxRecords() As Long
	Property Let MaxRecords(ByVal RHS As Long)
	Property Get UniqueTable() As String
	Property Let UniqueTable(ByVal RHS As String)
	Property Get ResyncCommand() As String
	Property Let ResyncCommand(ByVal RHS As String)
	Property Get InputParameters() As String
	Property Let InputParameters(ByVal RHS As String)
	Property Get MaxRecButton() As Boolean
	Property Let MaxRecButton(ByVal RHS As Boolean)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get NewRecord() As Integer
	Sub Undo()
	Property Get ActiveControl() As Control
	Property Get DefaultControl(ByVal ControlType As Long) As Control
	Property Get Dynaset() As Object
	Attribute Dynaset.VB_MemberFlags = "40"
	Property Get RecordsetClone() As Object
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Property Get SectionOld(ByVal Index As Variant) As Section
	Attribute SectionOld.VB_MemberFlags = "40"
	Property Get Form() As Form
	Property Get Module() As Module
	Property Get Properties() As Properties
	Property Get ConnectControl() As Control
	Attribute ConnectControl.VB_MemberFlags = "40"
	Sub Recalc()
	Sub Requery()
	Sub Refresh()
	Sub Repaint()
	Sub GoToPage(ByVal PageNumber As Long, Optional ByVal Right As Long, Optional ByVal Down As Long)
	Sub SetFocus()
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get SubdatasheetHeight() As Integer
	Property Let SubdatasheetHeight(ByVal RHS As Integer)
	Property Get SubdatasheetExpanded() As Boolean
	Property Let SubdatasheetExpanded(ByVal RHS As Boolean)
	Property Get DatasheetBorderLineStyle() As Byte
	Property Let DatasheetBorderLineStyle(ByVal RHS As Byte)
	Property Get DatasheetColumnHeaderUnderlineStyle() As Byte
	Property Let DatasheetColumnHeaderUnderlineStyle(ByVal RHS As Byte)
	Property Get HorizontalDatasheetGridlineStyle() As Byte
	Property Let HorizontalDatasheetGridlineStyle(ByVal RHS As Byte)
	Property Get VerticalDatasheetGridlineStyle() As Byte
	Property Let VerticalDatasheetGridlineStyle(ByVal RHS As Byte)
	Property Get WindowTop() As Integer
	Property Get WindowLeft() As Integer
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get OnUndo() As String
	Property Let OnUndo(ByVal RHS As String)
	Property Get OnRecordExit() As String
	Property Let OnRecordExit(ByVal RHS As String)
	Attribute OnRecordExit.VB_MemberFlags = "40"
	Property Get PivotTable() As Object
	Property Get ChartSpace() As Object
	Property Get Printer() As [_Printer]
	Property Let Printer(ByVal RHS As [_Printer])
	Property Set Printer(ByVal RHS As [_Printer])
	Property Get Moveable() As Boolean
	Property Let Moveable(ByVal RHS As Boolean)
	Property Get BeginBatchEdit() As String
	Property Let BeginBatchEdit(ByVal RHS As String)
	Attribute BeginBatchEdit.VB_MemberFlags = "40"
	Property Get UndoBatchEdit() As String
	Property Let UndoBatchEdit(ByVal RHS As String)
	Attribute UndoBatchEdit.VB_MemberFlags = "40"
	Property Get BeforeBeginTransaction() As String
	Property Let BeforeBeginTransaction(ByVal RHS As String)
	Attribute BeforeBeginTransaction.VB_MemberFlags = "40"
	Property Get AfterBeginTransaction() As String
	Property Let AfterBeginTransaction(ByVal RHS As String)
	Attribute AfterBeginTransaction.VB_MemberFlags = "40"
	Property Get BeforeCommitTransaction() As String
	Property Let BeforeCommitTransaction(ByVal RHS As String)
	Attribute BeforeCommitTransaction.VB_MemberFlags = "40"
	Property Get AfterCommitTransaction() As String
	Property Let AfterCommitTransaction(ByVal RHS As String)
	Attribute AfterCommitTransaction.VB_MemberFlags = "40"
	Property Get RollbackTransaction() As String
	Property Let RollbackTransaction(ByVal RHS As String)
	Attribute RollbackTransaction.VB_MemberFlags = "40"
	Property Get AllowFormView() As Boolean
	Property Let AllowFormView(ByVal RHS As Boolean)
	Property Get AllowDatasheetView() As Boolean
	Property Let AllowDatasheetView(ByVal RHS As Boolean)
	Property Get AllowPivotTableView() As Boolean
	Property Let AllowPivotTableView(ByVal RHS As Boolean)
	Property Get AllowPivotChartView() As Boolean
	Property Let AllowPivotChartView(ByVal RHS As Boolean)
	Property Get OnConnect() As String
	Property Let OnConnect(ByVal RHS As String)
	Property Get OnDisconnect() As String
	Property Let OnDisconnect(ByVal RHS As String)
	Property Get PivotTableChange() As String
	Property Let PivotTableChange(ByVal RHS As String)
	Property Get Query() As String
	Property Let Query(ByVal RHS As String)
	Property Get BeforeQuery() As String
	Property Let BeforeQuery(ByVal RHS As String)
	Property Get SelectionChange() As String
	Property Let SelectionChange(ByVal RHS As String)
	Property Get CommandBeforeExecute() As String
	Property Let CommandBeforeExecute(ByVal RHS As String)
	Property Get CommandChecked() As String
	Property Let CommandChecked(ByVal RHS As String)
	Property Get CommandEnabled() As String
	Property Let CommandEnabled(ByVal RHS As String)
	Property Get CommandExecute() As String
	Property Let CommandExecute(ByVal RHS As String)
	Property Get DataSetChange() As String
	Property Let DataSetChange(ByVal RHS As String)
	Property Get BeforeScreenTip() As String
	Property Let BeforeScreenTip(ByVal RHS As String)
	Property Get AfterFinalRender() As String
	Property Let AfterFinalRender(ByVal RHS As String)
	Property Get AfterRender() As String
	Property Let AfterRender(ByVal RHS As String)
	Property Get AfterLayout() As String
	Property Let AfterLayout(ByVal RHS As String)
	Property Get BeforeRender() As String
	Property Let BeforeRender(ByVal RHS As String)
	Property Get MouseWheel() As String
	Property Let MouseWheel(ByVal RHS As String)
	Property Get ViewChange() As String
	Property Let ViewChange(ByVal RHS As String)
	Property Get DataChange() As String
	Property Let DataChange(ByVal RHS As String)
	Property Get FetchDefaults() As Boolean
	Property Let FetchDefaults(ByVal RHS As Boolean)
	Property Get BatchUpdates() As Boolean
	Property Let BatchUpdates(ByVal RHS As Boolean)
	Attribute BatchUpdates.VB_MemberFlags = "40"
	Property Get CommitOnClose() As Byte
	Property Let CommitOnClose(ByVal RHS As Byte)
	Attribute CommitOnClose.VB_MemberFlags = "40"
	Property Get CommitOnNavigation() As Boolean
	Property Let CommitOnNavigation(ByVal RHS As Boolean)
	Attribute CommitOnNavigation.VB_MemberFlags = "40"
	Property Get UseDefaultPrinter() As Boolean
	Property Let UseDefaultPrinter(ByVal RHS As Boolean)
	Property Get RecordSourceQualifier() As String
	Property Let RecordSourceQualifier(ByVal RHS As String)
	Property Get FilterOnLoad() As Boolean
	Property Let FilterOnLoad(ByVal RHS As Boolean)
	Property Get OrderByOnLoad() As Boolean
	Property Let OrderByOnLoad(ByVal RHS As Boolean)
	Property Get SplitFormOrientation() As AcSplitFormOrientation
	Property Let SplitFormOrientation(ByVal RHS As AcSplitFormOrientation)
	Property Get SplitFormDatasheet() As AcSplitFormDatasheet
	Property Let SplitFormDatasheet(ByVal RHS As AcSplitFormDatasheet)
	Property Get SplitFormSplitterBar() As Boolean
	Property Let SplitFormSplitterBar(ByVal RHS As Boolean)
	Property Get SplitFormPrinting() As AcSplitFormPrinting
	Property Let SplitFormPrinting(ByVal RHS As AcSplitFormPrinting)
	Property Get SplitFormSplitterBarSave() As Boolean
	Property Let SplitFormSplitterBarSave(ByVal RHS As Boolean)
	Property Get NavigationCaption() As String
	Property Let NavigationCaption(ByVal RHS As String)
	Property Get OnCurrentMacro() As String
	Property Let OnCurrentMacro(ByVal RHS As String)
	Attribute OnCurrentMacro.VB_MemberFlags = "40"
	Property Get BeforeInsertMacro() As String
	Property Let BeforeInsertMacro(ByVal RHS As String)
	Attribute BeforeInsertMacro.VB_MemberFlags = "40"
	Property Get AfterInsertMacro() As String
	Property Let AfterInsertMacro(ByVal RHS As String)
	Attribute AfterInsertMacro.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnDirtyMacro() As String
	Property Let OnDirtyMacro(ByVal RHS As String)
	Attribute OnDirtyMacro.VB_MemberFlags = "40"
	Property Get OnDeleteMacro() As String
	Property Let OnDeleteMacro(ByVal RHS As String)
	Attribute OnDeleteMacro.VB_MemberFlags = "40"
	Property Get BeforeDelConfirmMacro() As String
	Property Let BeforeDelConfirmMacro(ByVal RHS As String)
	Attribute BeforeDelConfirmMacro.VB_MemberFlags = "40"
	Property Get AfterDelConfirmMacro() As String
	Property Let AfterDelConfirmMacro(ByVal RHS As String)
	Attribute AfterDelConfirmMacro.VB_MemberFlags = "40"
	Property Get OnOpenMacro() As String
	Property Let OnOpenMacro(ByVal RHS As String)
	Attribute OnOpenMacro.VB_MemberFlags = "40"
	Property Get OnLoadMacro() As String
	Property Let OnLoadMacro(ByVal RHS As String)
	Attribute OnLoadMacro.VB_MemberFlags = "40"
	Property Get OnResizeMacro() As String
	Property Let OnResizeMacro(ByVal RHS As String)
	Attribute OnResizeMacro.VB_MemberFlags = "40"
	Property Get OnUnloadMacro() As String
	Property Let OnUnloadMacro(ByVal RHS As String)
	Attribute OnUnloadMacro.VB_MemberFlags = "40"
	Property Get OnCloseMacro() As String
	Property Let OnCloseMacro(ByVal RHS As String)
	Attribute OnCloseMacro.VB_MemberFlags = "40"
	Property Get OnActivateMacro() As String
	Property Let OnActivateMacro(ByVal RHS As String)
	Attribute OnActivateMacro.VB_MemberFlags = "40"
	Property Get OnDeactivateMacro() As String
	Property Let OnDeactivateMacro(ByVal RHS As String)
	Attribute OnDeactivateMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get OnErrorMacro() As String
	Property Let OnErrorMacro(ByVal RHS As String)
	Attribute OnErrorMacro.VB_MemberFlags = "40"
	Property Get OnFilterMacro() As String
	Property Let OnFilterMacro(ByVal RHS As String)
	Attribute OnFilterMacro.VB_MemberFlags = "40"
	Property Get OnApplyFilterMacro() As String
	Property Let OnApplyFilterMacro(ByVal RHS As String)
	Attribute OnApplyFilterMacro.VB_MemberFlags = "40"
	Property Get OnTimerMacro() As String
	Property Let OnTimerMacro(ByVal RHS As String)
	Attribute OnTimerMacro.VB_MemberFlags = "40"
	Property Get OnUndoMacro() As String
	Property Let OnUndoMacro(ByVal RHS As String)
	Attribute OnUndoMacro.VB_MemberFlags = "40"
	Property Get OnRecordExitMacro() As String
	Property Let OnRecordExitMacro(ByVal RHS As String)
	Attribute OnRecordExitMacro.VB_MemberFlags = "40"
	Property Get BeginBatchEditMacro() As String
	Property Let BeginBatchEditMacro(ByVal RHS As String)
	Attribute BeginBatchEditMacro.VB_MemberFlags = "40"
	Property Get UndoBatchEditMacro() As String
	Property Let UndoBatchEditMacro(ByVal RHS As String)
	Attribute UndoBatchEditMacro.VB_MemberFlags = "40"
	Property Get BeforeBeginTransactionMacro() As String
	Property Let BeforeBeginTransactionMacro(ByVal RHS As String)
	Attribute BeforeBeginTransactionMacro.VB_MemberFlags = "40"
	Property Get AfterBeginTransactionMacro() As String
	Property Let AfterBeginTransactionMacro(ByVal RHS As String)
	Attribute AfterBeginTransactionMacro.VB_MemberFlags = "40"
	Property Get BeforeCommitTransactionMacro() As String
	Property Let BeforeCommitTransactionMacro(ByVal RHS As String)
	Attribute BeforeCommitTransactionMacro.VB_MemberFlags = "40"
	Property Get AfterCommitTransactionMacro() As String
	Property Let AfterCommitTransactionMacro(ByVal RHS As String)
	Attribute AfterCommitTransactionMacro.VB_MemberFlags = "40"
	Property Get RollbackTransactionMacro() As String
	Property Let RollbackTransactionMacro(ByVal RHS As String)
	Attribute RollbackTransactionMacro.VB_MemberFlags = "40"
	Property Get OnConnectMacro() As String
	Property Let OnConnectMacro(ByVal RHS As String)
	Attribute OnConnectMacro.VB_MemberFlags = "40"
	Property Get OnDisconnectMacro() As String
	Property Let OnDisconnectMacro(ByVal RHS As String)
	Attribute OnDisconnectMacro.VB_MemberFlags = "40"
	Property Get PivotTableChangeMacro() As String
	Property Let PivotTableChangeMacro(ByVal RHS As String)
	Attribute PivotTableChangeMacro.VB_MemberFlags = "40"
	Property Get QueryMacro() As String
	Property Let QueryMacro(ByVal RHS As String)
	Attribute QueryMacro.VB_MemberFlags = "40"
	Property Get BeforeQueryMacro() As String
	Property Let BeforeQueryMacro(ByVal RHS As String)
	Attribute BeforeQueryMacro.VB_MemberFlags = "40"
	Property Get SelectionChangeMacro() As String
	Property Let SelectionChangeMacro(ByVal RHS As String)
	Attribute SelectionChangeMacro.VB_MemberFlags = "40"
	Property Get CommandBeforeExecuteMacro() As String
	Property Let CommandBeforeExecuteMacro(ByVal RHS As String)
	Attribute CommandBeforeExecuteMacro.VB_MemberFlags = "40"
	Property Get CommandCheckedMacro() As String
	Property Let CommandCheckedMacro(ByVal RHS As String)
	Attribute CommandCheckedMacro.VB_MemberFlags = "40"
	Property Get CommandEnabledMacro() As String
	Property Let CommandEnabledMacro(ByVal RHS As String)
	Attribute CommandEnabledMacro.VB_MemberFlags = "40"
	Property Get CommandExecuteMacro() As String
	Property Let CommandExecuteMacro(ByVal RHS As String)
	Attribute CommandExecuteMacro.VB_MemberFlags = "40"
	Property Get DataSetChangeMacro() As String
	Property Let DataSetChangeMacro(ByVal RHS As String)
	Attribute DataSetChangeMacro.VB_MemberFlags = "40"
	Property Get BeforeScreenTipMacro() As String
	Property Let BeforeScreenTipMacro(ByVal RHS As String)
	Attribute BeforeScreenTipMacro.VB_MemberFlags = "40"
	Property Get AfterFinalRenderMacro() As String
	Property Let AfterFinalRenderMacro(ByVal RHS As String)
	Attribute AfterFinalRenderMacro.VB_MemberFlags = "40"
	Property Get AfterRenderMacro() As String
	Property Let AfterRenderMacro(ByVal RHS As String)
	Attribute AfterRenderMacro.VB_MemberFlags = "40"
	Property Get AfterLayoutMacro() As String
	Property Let AfterLayoutMacro(ByVal RHS As String)
	Attribute AfterLayoutMacro.VB_MemberFlags = "40"
	Property Get BeforeRenderMacro() As String
	Property Let BeforeRenderMacro(ByVal RHS As String)
	Attribute BeforeRenderMacro.VB_MemberFlags = "40"
	Property Get MouseWheelMacro() As String
	Property Let MouseWheelMacro(ByVal RHS As String)
	Attribute MouseWheelMacro.VB_MemberFlags = "40"
	Property Get ViewChangeMacro() As String
	Property Let ViewChangeMacro(ByVal RHS As String)
	Attribute ViewChangeMacro.VB_MemberFlags = "40"
	Property Get DataChangeMacro() As String
	Property Let DataChangeMacro(ByVal RHS As String)
	Attribute DataChangeMacro.VB_MemberFlags = "40"
	Property Get AllowLayoutView() As Boolean
	Property Let AllowLayoutView(ByVal RHS As Boolean)
	Property Get DatasheetAlternateBackColor() As Long
	Property Let DatasheetAlternateBackColor(ByVal RHS As Long)
	Property Get DisplayOnSharePointSite() As Byte
	Property Let DisplayOnSharePointSite(ByVal RHS As Byte)
	Property Get SplitFormSize() As Long
	Property Let SplitFormSize(ByVal RHS As Long)
	Property Get Section(ByVal Index As Variant) As [_Section]
	Property Get RibbonName() As String
	Property Let RibbonName(ByVal RHS As String)
	Property Get FitToScreen() As Boolean
	Property Let FitToScreen(ByVal RHS As Boolean)
End Class

Alias [_Report3] As Report

Class [_ReportEvents2]
	Sub Open(ByRef Cancel As Integer)
	Sub Close()
	Sub Activate()
	Sub Deactivate()
	Sub Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Sub NoData(ByRef Cancel As Integer)
	Sub Page()
	Sub Current()
	Sub Load()
	Sub Resize()
	Sub Unload(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Timer()
	Sub Filter(ByRef Cancel As Integer, ByRef FilterType As Integer)
	Sub ApplyFilter(ByRef Cancel As Integer, ByRef ApplyType As Integer)
	Sub MouseWheel(ByVal Page As Boolean, ByVal Count As Long)
End Class

Class Report
	Attribute VB_Creatable = True
	Event Open(ByRef Cancel As Integer)
	Event Close()
	Event Activate()
	Event Deactivate()
	Event Error(ByRef DataErr As Integer, ByRef Response As Integer)
	Event NoData(ByRef Cancel As Integer)
	Event Page()
	Event Current()
	Event Load()
	Event Resize()
	Event Unload(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Timer()
	Event Filter(ByRef Cancel As Integer, ByRef FilterType As Integer)
	Event ApplyFilter(ByRef Cancel As Integer, ByRef ApplyType As Integer)
	Event MouseWheel(ByVal Page As Boolean, ByVal Count As Long)
	Property Get FormName() As String
	Property Let FormName(ByVal RHS As String)
	Attribute FormName.VB_MemberFlags = "40"
	Property Get RecordSource() As String
	Property Let RecordSource(ByVal RHS As String)
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get FilterOn() As Boolean
	Property Let FilterOn(ByVal RHS As Boolean)
	Property Get OrderBy() As String
	Property Let OrderBy(ByVal RHS As String)
	Property Get OrderByOn() As Boolean
	Property Let OrderByOn(ByVal RHS As Boolean)
	Property Get ServerFilter() As String
	Property Let ServerFilter(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get RecordLocks() As Byte
	Property Let RecordLocks(ByVal RHS As Byte)
	Property Get PageHeader() As Byte
	Property Let PageHeader(ByVal RHS As Byte)
	Property Get PageFooter() As Byte
	Property Let PageFooter(ByVal RHS As Byte)
	Property Get DateGrouping() As Byte
	Property Let DateGrouping(ByVal RHS As Byte)
	Property Get GrpKeepTogether() As Byte
	Property Let GrpKeepTogether(ByVal RHS As Byte)
	Property Get MinButton() As Boolean
	Property Let MinButton(ByVal RHS As Boolean)
	Attribute MinButton.VB_MemberFlags = "40"
	Property Get MaxButton() As Boolean
	Property Let MaxButton(ByVal RHS As Boolean)
	Attribute MaxButton.VB_MemberFlags = "40"
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureSizeMode() As Byte
	Property Let PictureSizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PicturePages() As Byte
	Property Let PicturePages(ByVal RHS As Byte)
	Property Get MenuBar() As String
	Property Let MenuBar(ByVal RHS As String)
	Property Get Toolbar() As String
	Property Let Toolbar(ByVal RHS As String)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get GridX() As Integer
	Property Let GridX(ByVal RHS As Integer)
	Property Get GridY() As Integer
	Property Let GridY(ByVal RHS As Integer)
	Property Get LayoutForPrint() As Boolean
	Property Let LayoutForPrint(ByVal RHS As Boolean)
	Property Get FastLaserPrinting() As Boolean
	Property Let FastLaserPrinting(ByVal RHS As Boolean)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Hwnd() As Long
	Property Let Hwnd(ByVal RHS As Long)
	Property Get Count() As Integer
	Property Let Count(ByVal RHS As Integer)
	Property Get Page() As Long
	Property Let Page(ByVal RHS As Long)
	Property Get Pages() As Integer
	Property Let Pages(ByVal RHS As Integer)
	Property Get LogicalPageWidth() As Long
	Property Let LogicalPageWidth(ByVal RHS As Long)
	Attribute LogicalPageWidth.VB_MemberFlags = "40"
	Property Get LogicalPageHeight() As Long
	Property Let LogicalPageHeight(ByVal RHS As Long)
	Attribute LogicalPageHeight.VB_MemberFlags = "40"
	Property Get ZoomControl() As Long
	Property Let ZoomControl(ByVal RHS As Long)
	Attribute ZoomControl.VB_MemberFlags = "40"
	Property Get HasData() As Long
	Property Let HasData(ByVal RHS As Long)
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get PrintSection() As Boolean
	Property Let PrintSection(ByVal RHS As Boolean)
	Property Get NextRecord() As Boolean
	Property Let NextRecord(ByVal RHS As Boolean)
	Property Get MoveLayout() As Boolean
	Property Let MoveLayout(ByVal RHS As Boolean)
	Property Get FormatCount() As Integer
	Property Let FormatCount(ByVal RHS As Integer)
	Property Get PrintCount() As Integer
	Property Let PrintCount(ByVal RHS As Integer)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Painting() As Boolean
	Property Let Painting(ByVal RHS As Boolean)
	Property Get PrtMip() As Variant
	Property Let PrtMip(ByVal RHS As Variant)
	Property Get PrtDevMode() As Variant
	Property Let PrtDevMode(ByVal RHS As Variant)
	Property Get PrtDevNames() As Variant
	Property Let PrtDevNames(ByVal RHS As Variant)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get CurrentX() As Single
	Property Let CurrentX(ByVal RHS As Single)
	Property Get CurrentY() As Single
	Property Let CurrentY(ByVal RHS As Single)
	Property Get ScaleHeight() As Single
	Property Let ScaleHeight(ByVal RHS As Single)
	Property Get ScaleLeft() As Single
	Property Let ScaleLeft(ByVal RHS As Single)
	Property Get ScaleMode() As Integer
	Property Let ScaleMode(ByVal RHS As Integer)
	Property Get ScaleTop() As Single
	Property Let ScaleTop(ByVal RHS As Single)
	Property Get ScaleWidth() As Single
	Property Let ScaleWidth(ByVal RHS As Single)
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get FontItalic() As Integer
	Property Let FontItalic(ByVal RHS As Integer)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontUnderline() As Integer
	Property Let FontUnderline(ByVal RHS As Integer)
	Property Get DrawMode() As Integer
	Property Let DrawMode(ByVal RHS As Integer)
	Property Get DrawStyle() As Integer
	Property Let DrawStyle(ByVal RHS As Integer)
	Property Get DrawWidth() As Integer
	Property Let DrawWidth(ByVal RHS As Integer)
	Property Get FillColor() As Long
	Property Let FillColor(ByVal RHS As Long)
	Property Get FillStyle() As Integer
	Property Let FillStyle(ByVal RHS As Integer)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get PaletteSource() As String
	Property Let PaletteSource(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get PaintPalette() As Variant
	Property Let PaintPalette(ByVal RHS As Variant)
	Property Get OnMenu() As String
	Property Let OnMenu(ByVal RHS As String)
	Attribute OnMenu.VB_MemberFlags = "40"
	Property Get OnOpen() As String
	Property Let OnOpen(ByVal RHS As String)
	Property Get OnClose() As String
	Property Let OnClose(ByVal RHS As String)
	Property Get OnActivate() As String
	Property Let OnActivate(ByVal RHS As String)
	Property Get OnDeactivate() As String
	Property Let OnDeactivate(ByVal RHS As String)
	Property Get OnNoData() As String
	Property Let OnNoData(ByVal RHS As String)
	Property Get OnPage() As String
	Property Let OnPage(ByVal RHS As String)
	Property Get OnError() As String
	Property Let OnError(ByVal RHS As String)
	Property Get Dirty() As Boolean
	Property Let Dirty(ByVal RHS As Boolean)
	Property Get CurrentRecord() As Long
	Property Let CurrentRecord(ByVal RHS As Long)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get PicturePalette() As Variant
	Property Let PicturePalette(ByVal RHS As Variant)
	Property Get HasModule() As Boolean
	Property Let HasModule(ByVal RHS As Boolean)
	Property Get acHiddenCurrentPage() As Long
	Property Let acHiddenCurrentPage(ByVal RHS As Long)
	Attribute acHiddenCurrentPage.VB_MemberFlags = "40"
	Property Get Orientation() As Byte
	Property Let Orientation(ByVal RHS As Byte)
	Property Get InputParameters() As String
	Property Let InputParameters(ByVal RHS As String)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ActiveControl() As Control
	Property Get DefaultControl(ByVal ControlType As Long) As Control
	Sub Circle(ByVal flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal radius As Single, ByVal color As Long, ByVal start As Single, ByVal end As Single, ByVal aspect As Single)
	Sub Line(ByVal flags As Integer, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single, ByVal color As Long)
	Sub PSet(ByVal flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal color As Long)
	Sub Scale(ByVal flags As Integer, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single)
	Function TextWidth(ByVal Expr As String) As Single
	Function TextHeight(ByVal Expr As String) As Single
	Sub Print(ByVal Expr As String)
	Property Get SectionOld(ByVal Index As Variant) As Section
	Attribute SectionOld.VB_MemberFlags = "40"
	Property Get GroupLevel(ByVal Index As Long) As GroupLevel
	Property Get Report() As Report
	Property Get Module() As Module
	Property Get Properties() As Properties
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get AutoResize() As Boolean
	Property Let AutoResize(ByVal RHS As Boolean)
	Property Get AutoCenter() As Boolean
	Property Let AutoCenter(ByVal RHS As Boolean)
	Property Get PopUp() As Boolean
	Property Let PopUp(ByVal RHS As Boolean)
	Property Get Modal() As Boolean
	Property Let Modal(ByVal RHS As Boolean)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get ControlBox() As Boolean
	Property Let ControlBox(ByVal RHS As Boolean)
	Property Get MinMaxButtons() As Byte
	Property Let MinMaxButtons(ByVal RHS As Byte)
	Property Get CloseButton() As Boolean
	Property Let CloseButton(ByVal RHS As Boolean)
	Property Get WindowWidth() As Integer
	Property Let WindowWidth(ByVal RHS As Integer)
	Property Get WindowHeight() As Integer
	Property Let WindowHeight(ByVal RHS As Integer)
	Property Get WindowTop() As Integer
	Property Get WindowLeft() As Integer
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get OpenArgs() As Variant
	Property Let OpenArgs(ByVal RHS As Variant)
	Property Get Printer() As [_Printer]
	Property Let Printer(ByVal RHS As [_Printer])
	Property Set Printer(ByVal RHS As [_Printer])
	Property Get Moveable() As Boolean
	Property Let Moveable(ByVal RHS As Boolean)
	Property Get UseDefaultPrinter() As Boolean
	Property Let UseDefaultPrinter(ByVal RHS As Boolean)
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Property Get RecordSourceQualifier() As String
	Property Let RecordSourceQualifier(ByVal RHS As String)
	Property Get Shape() As String
	Property Get FilterOnLoad() As Boolean
	Property Let FilterOnLoad(ByVal RHS As Boolean)
	Property Get OrderByOnLoad() As Boolean
	Property Let OrderByOnLoad(ByVal RHS As Boolean)
	Property Get DefaultView() As Byte
	Property Let DefaultView(ByVal RHS As Byte)
	Property Get AllowReportView() As Boolean
	Property Let AllowReportView(ByVal RHS As Boolean)
	Property Get ScrollBars() As Byte
	Property Let ScrollBars(ByVal RHS As Byte)
	Property Get Cycle() As Byte
	Property Let Cycle(ByVal RHS As Byte)
	Property Get AllowDesignChanges() As Boolean
	Property Let AllowDesignChanges(ByVal RHS As Boolean)
	Attribute AllowDesignChanges.VB_MemberFlags = "40"
	Property Get OnCurrent() As String
	Property Let OnCurrent(ByVal RHS As String)
	Property Get KeyPreview() As Boolean
	Property Let KeyPreview(ByVal RHS As Boolean)
	Property Get TimerInterval() As Long
	Property Let TimerInterval(ByVal RHS As Long)
	Property Get CurrentView() As Integer
	Property Let CurrentView(ByVal RHS As Integer)
	Sub Requery()
	Property Get OnOpenMacro() As String
	Property Let OnOpenMacro(ByVal RHS As String)
	Attribute OnOpenMacro.VB_MemberFlags = "40"
	Property Get OnCloseMacro() As String
	Property Let OnCloseMacro(ByVal RHS As String)
	Attribute OnCloseMacro.VB_MemberFlags = "40"
	Property Get OnActivateMacro() As String
	Property Let OnActivateMacro(ByVal RHS As String)
	Attribute OnActivateMacro.VB_MemberFlags = "40"
	Property Get OnDeactivateMacro() As String
	Property Let OnDeactivateMacro(ByVal RHS As String)
	Attribute OnDeactivateMacro.VB_MemberFlags = "40"
	Property Get OnNoDataMacro() As String
	Property Let OnNoDataMacro(ByVal RHS As String)
	Attribute OnNoDataMacro.VB_MemberFlags = "40"
	Property Get OnPageMacro() As String
	Property Let OnPageMacro(ByVal RHS As String)
	Attribute OnPageMacro.VB_MemberFlags = "40"
	Property Get OnErrorMacro() As String
	Property Let OnErrorMacro(ByVal RHS As String)
	Attribute OnErrorMacro.VB_MemberFlags = "40"
	Property Get OnCurrentMacro() As String
	Property Let OnCurrentMacro(ByVal RHS As String)
	Attribute OnCurrentMacro.VB_MemberFlags = "40"
	Property Get OnLoadMacro() As String
	Property Let OnLoadMacro(ByVal RHS As String)
	Attribute OnLoadMacro.VB_MemberFlags = "40"
	Property Get OnResizeMacro() As String
	Property Let OnResizeMacro(ByVal RHS As String)
	Attribute OnResizeMacro.VB_MemberFlags = "40"
	Property Get OnUnloadMacro() As String
	Property Let OnUnloadMacro(ByVal RHS As String)
	Attribute OnUnloadMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get OnFilterMacro() As String
	Property Let OnFilterMacro(ByVal RHS As String)
	Attribute OnFilterMacro.VB_MemberFlags = "40"
	Property Get OnApplyFilterMacro() As String
	Property Let OnApplyFilterMacro(ByVal RHS As String)
	Attribute OnApplyFilterMacro.VB_MemberFlags = "40"
	Property Get OnTimerMacro() As String
	Property Let OnTimerMacro(ByVal RHS As String)
	Attribute OnTimerMacro.VB_MemberFlags = "40"
	Property Get MouseWheelMacro() As String
	Property Let MouseWheelMacro(ByVal RHS As String)
	Attribute MouseWheelMacro.VB_MemberFlags = "40"
	Property Get ShowPageMargins() As Boolean
	Property Let ShowPageMargins(ByVal RHS As Boolean)
	Property Get FitToPage() As Boolean
	Property Let FitToPage(ByVal RHS As Boolean)
	Property Get AllowLayoutView() As Boolean
	Property Let AllowLayoutView(ByVal RHS As Boolean)
	Property Get OnLoad() As String
	Property Let OnLoad(ByVal RHS As String)
	Property Get OnResize() As String
	Property Let OnResize(ByVal RHS As String)
	Property Get OnUnload() As String
	Property Let OnUnload(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get OnFilter() As String
	Property Let OnFilter(ByVal RHS As String)
	Property Get OnApplyFilter() As String
	Property Let OnApplyFilter(ByVal RHS As String)
	Property Get OnTimer() As String
	Property Let OnTimer(ByVal RHS As String)
	Property Get MouseWheel() As String
	Property Let MouseWheel(ByVal RHS As String)
	Property Get DisplayOnSharePointSite() As Byte
	Property Let DisplayOnSharePointSite(ByVal RHS As Byte)
	Property Get Section(ByVal Index As Variant) As [_Section]
	Property Get RibbonName() As String
	Property Let RibbonName(ByVal RHS As String)
End Class

Alias [_Attachment] As Attachment

Class DispAttachmentEvents
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Change()
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub AttachmentCurrent()
End Class

Class Attachment
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Change()
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event AttachmentCurrent()
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Attribute Hyperlink.VB_MemberFlags = "40"
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get PictureSizeMode() As Byte
	Property Let PictureSizeMode(ByVal RHS As Byte)
	Property Get PictureAlignment() As Byte
	Property Let PictureAlignment(ByVal RHS As Byte)
	Property Get PictureTiling() As Boolean
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get BeforeUpdate() As String
	Property Let BeforeUpdate(ByVal RHS As String)
	Property Get AfterUpdate() As String
	Property Let AfterUpdate(ByVal RHS As String)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnDirty() As String
	Property Let OnDirty(ByVal RHS As String)
	Property Get OnChange() As String
	Property Let OnChange(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get OnAttachmentCurrent() As String
	Property Let OnAttachmentCurrent(ByVal RHS As String)
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnDirtyMacro() As String
	Property Let OnDirtyMacro(ByVal RHS As String)
	Attribute OnDirtyMacro.VB_MemberFlags = "40"
	Property Get OnChangeMacro() As String
	Property Let OnChangeMacro(ByVal RHS As String)
	Attribute OnChangeMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get OnAttachmentCurrentMacro() As String
	Property Let OnAttachmentCurrentMacro(ByVal RHS As String)
	Attribute OnAttachmentCurrentMacro.VB_MemberFlags = "40"
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get DisplayAs() As AcDisplayAs
	Property Let DisplayAs(ByVal RHS As AcDisplayAs)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Sub Forward()
	Sub Back()
	Property Get AttachmentCount() As Long
	Property Get CurrentAttachment() As Long
	Property Let CurrentAttachment(ByVal RHS As Long)
	Property Get FileName(Optional ByVal var As Variant) As String
	Property Get FileType(Optional ByVal var As Variant) As String
	Property Get FileURL(Optional ByVal var As Variant) As String
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get DefaultPicture() As String
	Property Let DefaultPicture(ByVal RHS As String)
	Property Get LayoutID() As Long
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get ColumnWidth() As Integer
	Property Let ColumnWidth(ByVal RHS As Integer)
	Property Get ColumnOrder() As Integer
	Property Let ColumnOrder(ByVal RHS As Integer)
	Property Get ColumnHidden() As Boolean
	Property Let ColumnHidden(ByVal RHS As Boolean)
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get FileData(Optional ByVal var As Variant) As Variant
	Attribute FileData.VB_MemberFlags = "40"
	Property Get PictureDisp(Optional ByVal var As Variant) As Variant
	Attribute PictureDisp.VB_MemberFlags = "40"
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get DefaultPictureType() As Byte
	Property Let DefaultPictureType(ByVal RHS As Byte)
End Class

Enum AcSplitFormPrinting
	acFormOnly = 0
	acGridOnly = 1
End Enum

Enum AcSplitFormOrientation
	acDatasheetOnTop = 0
	acDatasheetOnBottom = 1
	acDatasheetOnLeft = 2
	acDatasheetOnRight = 3
End Enum

Enum AcSplitFormDatasheet
	acDatasheetAllowEdits = 0
	acDatasheetReadOnly = 1
End Enum

Enum AcLayoutType
	acLayoutNone = 0
	acLayoutTabular = 1
	acLayoutStacked = 2
End Enum

Enum AcTextFormat
	acTextFormatPlain = 0
	acTextFormatHTMLRichText = 1
End Enum

Enum AcSeparatorCharacters
	acSeparatorCharactersSystemSeparator = 0
	acSeparatorCharactersNewLine = 1
	acSeparatorCharactersSemiColon = 2
	acSeparatorCharactersComma = 3
End Enum

Enum AcHorizontalAnchor
	acHorizontalAnchorLeft = 0
	acHorizontalAnchorRight = 1
	acHorizontalAnchorBoth = 2
End Enum

Enum AcVerticalAnchor
	acVerticalAnchorTop = 0
	acVerticalAnchorBottom = 1
	acVerticalAnchorBoth = 2
End Enum

Alias [_MacroError] As MacroError

Class MacroError
	Attribute VB_Creatable = True
	Property Get Condition() As String
	Property Get ActionName() As String
	Property Get Arguments() As String
	Property Get Description() As String
	Property Get Number() As Long
	Attribute Number.VB_UserMemId = 0
	Property Get MacroName() As String
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Enum AcDisplayAs
	acDisplayAsImageIcon = 0
	acDisplayAsIcon = 1
	acDisplayAsPaperclip = 2
End Enum

Enum AcExportQuality
	acExportQualityPrint = 0
	acExportQualityScreen = 1
End Enum

Enum AcDefReportView
	acDefViewPreview = 0
	acDefViewReportBrowse = 1
End Enum

Enum AcSharePointListTransferType
	acImportSharePointList = 0
	acLinkSharePointList = 1
End Enum

Alias [_TempVar] As TempVar

Class TempVar
	Attribute VB_Creatable = True
	Property Get [_Value]() As Variant
	Property Let [_Value](ByVal RHS As Variant)
	Attribute [_Value].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_TempVars] As TempVars

Class TempVars
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As TempVar
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Sub Add(ByVal Name As String, ByVal Value As Variant)
	Sub Remove(ByVal var As Variant)
	Sub RemoveAll()
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Enum AcProperty
	acPropertyEnabled = 0
	acPropertyVisible = 1
	acPropertyLocked = 2
	acPropertyLeft = 3
	acPropertyTop = 4
	acPropertyWidth = 5
	acPropertyHeight = 6
	acPropertyForeColor = 7
	acPropertyBackColor = 8
	acPropertyCaption = 9
	acPropertyValue = 10
End Enum

Enum AcNewDatabaseFormat
	acNewDatabaseFormatUserDefault = 0
	acNewDatabaseFormatAccess2000 = 9
	acNewDatabaseFormatAccess2002 = 10
	acNewDatabaseFormatAccess2007 = 12
End Enum

Enum AcCursorOnHover
	acCursorOnHoverDefault = 0
	acCursorOnHoverHyperlinkHand = 1
End Enum

Class DispCommandButtonEvents
	Sub Click()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispBoundObjectFrameEvents
	Sub Updated(ByRef Code As Integer)
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispObjectFrameEvents
	Sub Updated(ByRef Code As Integer)
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class DispCustomControlEvents
	Sub Updated(ByRef Code As Integer)
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
End Class

Class DispCheckBoxEvents
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispOptionButtonEvents
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispToggleButtonEvents
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispRectangleEvents
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class DispImageEvents
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class DispListBoxEvents
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispOptionGroupEvents
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class DispTextBoxEvents
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Change()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Undo(ByRef Cancel As Integer)
End Class

Class DispComboBoxEvents
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Change()
	Sub NotInList(ByRef NewData As String, ByRef Response As Integer)
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Undo(ByRef Cancel As Integer)
End Class

Class DispSubFormEvents
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
End Class

Class DispSubReportEvents
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
End Class

Class DispLineEvents
End Class

Class DispPageBreakEvents
End Class

Class DispSectionEvents
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub Paint()
End Class

Class DispSectionInReportEvents
	Sub Format(ByRef Cancel As Integer, ByRef FormatCount As Integer)
	Sub Print(ByRef Cancel As Integer, ByRef PrintCount As Integer)
	Sub Retreat()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub Paint()
End Class

Class [_DispControlInReportEvents]
End Class

Class DispCustomControlInReportEvents
End Class

Class DispPaletteButtonEvents
	Sub Click()
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispPageHdrFtrInReportEvents
	Sub Format(ByRef Cancel As Integer, ByRef FormatCount As Integer)
	Sub Print(ByRef Cancel As Integer, ByRef PrintCount As Integer)
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub Paint()
End Class

Class DispTabControlEvents
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Change()
End Class

Class DispPageEvents
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Class DispLabelEvents
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
End Class

Enum AcDisplayAsHyperlink
	acDisplayAsHyperlinkIfHyperlink = 0
	acDisplayAsHyperlinkAlways = 1
	acDisplayAsHyperlinkOnScreenOnly = 2
End Enum

Enum AcPictureCaptionArrangement
	acNoPictureCaption = 0
	acGeneral = 1
	acTop = 2
	acBottom = 3
	acLeft = 4
	acRight = 5
End Enum

Class DispChildLabelEvents
End Class

Alias [_EmptyCell] As EmptyCell

Class DispEmptyCellEvents
End Class

Class EmptyCell
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Attribute Hyperlink.VB_MemberFlags = "40"
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get LayoutID() As Long
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
End Class

Enum AcWebBrowserState
	acUnintialized = 0
	acLoading = 1
	acLoaded = 2
	acInteractive = 3
	acComplete = 4
End Enum

Enum AcWebBrowserScrollBars
	acScrollAuto = 0
	acScrollYes = 1
	acScrollNo = 2
End Enum

Alias [_WebBrowserControl] As WebBrowserControl

Class DispWebBrowserControlEvents
	Sub Updated(ByRef Code As Integer)
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Change()
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub BeforeNavigate2(ByVal pDisp As Object, ByRef URL As Variant, ByRef flags As Variant, ByRef TargetFrameName As Variant, ByRef PostData As Variant, ByRef Headers As Variant, ByRef Cancel As Boolean)
	Sub DocumentComplete(ByVal pDisp As Object, ByRef URL As Variant)
	Sub ProgressChange(ByVal Progress As Long, ByVal ProgressMax As Long)
	Sub NavigateError(ByVal pDisp As Object, ByRef URL As Variant, ByRef TargetFrameName As Variant, ByRef StatusCode As Variant, ByRef Cancel As Boolean)
End Class

Class WebBrowserControl
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Updated(ByRef Code As Integer)
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Change()
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event BeforeNavigate2(ByVal pDisp As Object, ByRef URL As Variant, ByRef flags As Variant, ByRef TargetFrameName As Variant, ByRef PostData As Variant, ByRef Headers As Variant, ByRef Cancel As Boolean)
	Event DocumentComplete(ByVal pDisp As Object, ByRef URL As Variant)
	Event ProgressChange(ByVal Progress As Long, ByVal ProgressMax As Long)
	Event NavigateError(ByVal pDisp As Object, ByRef URL As Variant, ByRef TargetFrameName As Variant, ByRef StatusCode As Variant, ByRef Cancel As Boolean)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get ReadyState() As AcWebBrowserState
	Property Get Progress() As Long
	Property Get ScrollBars() As AcWebBrowserScrollBars
	Property Let ScrollBars(ByVal RHS As AcWebBrowserScrollBars)
	Property Get ScrollTop() As Long
	Property Let ScrollTop(ByVal RHS As Long)
	Property Get ScrollLeft() As Long
	Property Let ScrollLeft(ByVal RHS As Long)
	Property Get Transform() As String
	Property Let Transform(ByVal RHS As String)
	Property Get LocationURL() As String
	Property Get Object() As Object
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Integer
	Property Let SpecialEffect(ByVal RHS As Integer)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get LayoutID() As Long
	Property Get OnBeforeNavigate() As String
	Property Let OnBeforeNavigate(ByVal RHS As String)
	Property Get OnDocumentComplete() As String
	Property Let OnDocumentComplete(ByVal RHS As String)
	Property Get OnNavigateError() As String
	Property Let OnNavigateError(ByVal RHS As String)
	Property Get OnProgressChange() As String
	Property Let OnProgressChange(ByVal RHS As String)
	Property Get OnUpdated() As String
	Property Let OnUpdated(ByVal RHS As String)
	Property Get OnBeforeNavigateMacro() As String
	Property Let OnBeforeNavigateMacro(ByVal RHS As String)
	Attribute OnBeforeNavigateMacro.VB_MemberFlags = "40"
	Property Get OnDocumentCompleteMacro() As String
	Property Let OnDocumentCompleteMacro(ByVal RHS As String)
	Attribute OnDocumentCompleteMacro.VB_MemberFlags = "40"
	Property Get OnNavigateErrorMacro() As String
	Property Let OnNavigateErrorMacro(ByVal RHS As String)
	Attribute OnNavigateErrorMacro.VB_MemberFlags = "40"
	Property Get OnProgressChangeMacro() As String
	Property Let OnProgressChangeMacro(ByVal RHS As String)
	Attribute OnProgressChangeMacro.VB_MemberFlags = "40"
	Property Get OnUpdatedMacro() As String
	Property Let OnUpdatedMacro(ByVal RHS As String)
	Attribute OnUpdatedMacro.VB_MemberFlags = "40"
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
End Class

Enum AcFormatBarLimits
	acAutomatic = 0
	acNumber = 1
	acPercent = 2
End Enum

Class WebServices
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As WebService
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class WebService
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Entities() As Entities
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Entities
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Entity
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Entity
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Operations() As Operations
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Operations
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Operation
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class Operation
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get WSParameters() As WSParameters
	Function Execute(Optional ByVal bstrParameters As String) As Variant
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class WSParameters
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As WSParameter
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class WSParameter
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Type() As Integer
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class DispNavigationButtonEvents
	Sub Click()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class DispNavigationControlEvents
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Change()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Undo(ByRef Cancel As Integer)
End Class

Alias [_NavigationButton] As NavigationButton

Class NavigationButton
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Click()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Picture() As String
	Property Let Picture(ByVal RHS As String)
	Property Get PictureType() As Byte
	Property Let PictureType(ByVal RHS As Byte)
	Property Get PictureData() As Variant
	Property Let PictureData(ByVal RHS As Variant)
	Property Get Transparent() As Boolean
	Property Let Transparent(ByVal RHS As Boolean)
	Property Get AutoRepeat() As Boolean
	Property Let AutoRepeat(ByVal RHS As Boolean)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get OnPush() As String
	Property Let OnPush(ByVal RHS As String)
	Property Get HyperlinkAddress() As String
	Property Let HyperlinkAddress(ByVal RHS As String)
	Property Get HyperlinkSubAddress() As String
	Property Let HyperlinkSubAddress(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Get Top() As Integer
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get ForeColor() As Long
	Property Let ForeColor(ByVal RHS As Long)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Integer
	Property Let FontSize(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontItalic() As Boolean
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get TextFontCharSet() As Byte
	Property Let TextFontCharSet(ByVal RHS As Byte)
	Attribute TextFontCharSet.VB_MemberFlags = "40"
	Property Get FontBold() As Integer
	Property Let FontBold(ByVal RHS As Integer)
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get AutoLabel() As Boolean
	Property Let AutoLabel(ByVal RHS As Boolean)
	Property Get AddColon() As Boolean
	Property Let AddColon(ByVal RHS As Boolean)
	Property Get LabelX() As Integer
	Property Let LabelX(ByVal RHS As Integer)
	Property Get LabelY() As Integer
	Property Let LabelY(ByVal RHS As Integer)
	Property Get LabelAlign() As Byte
	Property Let LabelAlign(ByVal RHS As Byte)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get ObjectPalette() As Variant
	Property Let ObjectPalette(ByVal RHS As Variant)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get BeforeUpdateMacro() As String
	Property Let BeforeUpdateMacro(ByVal RHS As String)
	Attribute BeforeUpdateMacro.VB_MemberFlags = "40"
	Property Get AfterUpdateMacro() As String
	Property Let AfterUpdateMacro(ByVal RHS As String)
	Attribute AfterUpdateMacro.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get CursorOnHover() As AcCursorOnHover
	Property Let CursorOnHover(ByVal RHS As AcCursorOnHover)
	Property Get PictureCaptionArrangement() As AcPictureCaptionArrangement
	Property Let PictureCaptionArrangement(ByVal RHS As AcPictureCaptionArrangement)
	Property Get Alignment() As Byte
	Property Let Alignment(ByVal RHS As Byte)
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get ForeThemeColorIndex() As Long
	Property Let ForeThemeColorIndex(ByVal RHS As Long)
	Property Get ForeTint() As Single
	Property Let ForeTint(ByVal RHS As Single)
	Property Get ForeShade() As Single
	Property Let ForeShade(ByVal RHS As Single)
	Property Get ThemeFontIndex() As Long
	Property Let ThemeFontIndex(ByVal RHS As Long)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get NavigationTargetName() As String
	Property Let NavigationTargetName(ByVal RHS As String)
	Property Get NavigationWhereClause() As String
	Property Let NavigationWhereClause(ByVal RHS As String)
	Property Get ParentTab() As NavigationButton
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get HoverColor() As Long
	Property Let HoverColor(ByVal RHS As Long)
	Property Get HoverThemeColorIndex() As Long
	Property Let HoverThemeColorIndex(ByVal RHS As Long)
	Property Get HoverTint() As Single
	Property Let HoverTint(ByVal RHS As Single)
	Property Get HoverShade() As Single
	Property Let HoverShade(ByVal RHS As Single)
	Property Get HoverForeColor() As Long
	Property Let HoverForeColor(ByVal RHS As Long)
	Property Get HoverForeThemeColorIndex() As Long
	Property Let HoverForeThemeColorIndex(ByVal RHS As Long)
	Property Get HoverForeTint() As Single
	Property Let HoverForeTint(ByVal RHS As Single)
	Property Get HoverForeShade() As Single
	Property Let HoverForeShade(ByVal RHS As Single)
	Property Get PressedColor() As Long
	Property Let PressedColor(ByVal RHS As Long)
	Property Get PressedThemeColorIndex() As Long
	Property Let PressedThemeColorIndex(ByVal RHS As Long)
	Property Get PressedTint() As Single
	Property Let PressedTint(ByVal RHS As Single)
	Property Get PressedShade() As Single
	Property Let PressedShade(ByVal RHS As Single)
	Property Get PressedForeColor() As Long
	Property Let PressedForeColor(ByVal RHS As Long)
	Property Get PressedForeThemeColorIndex() As Long
	Property Let PressedForeThemeColorIndex(ByVal RHS As Long)
	Property Get PressedForeTint() As Single
	Property Let PressedForeTint(ByVal RHS As Single)
	Property Get PressedForeShade() As Single
	Property Let PressedForeShade(ByVal RHS As Single)
	Property Get Shape() As Long
	Property Let Shape(ByVal RHS As Long)
	Property Get Bevel() As Long
	Property Let Bevel(ByVal RHS As Long)
	Property Get Glow() As Long
	Property Let Glow(ByVal RHS As Long)
	Property Get Shadow() As Long
	Property Let Shadow(ByVal RHS As Long)
	Property Get SoftEdges() As Long
	Property Let SoftEdges(ByVal RHS As Long)
	Property Get QuickStyle() As Long
	Property Let QuickStyle(ByVal RHS As Long)
	Property Get QuickStyleMask() As Long
	Property Let QuickStyleMask(ByVal RHS As Long)
	Property Get Gradient() As Long
	Property Let Gradient(ByVal RHS As Long)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
End Class

Alias [_NavigationControl] As NavigationControl

Class NavigationControl
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Change()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Undo(ByRef Cancel As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Undo()
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get FormatConditions() As FormatConditions
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get FilterLookup() As Byte
	Property Let FilterLookup(ByVal RHS As Byte)
	Property Get AutoTab() As Boolean
	Property Let AutoTab(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get ReadingOrder() As Byte
	Property Let ReadingOrder(ByVal RHS As Byte)
	Property Get KeyboardLanguage() As Byte
	Property Let KeyboardLanguage(ByVal RHS As Byte)
	Property Get AllowedText() As Byte
	Property Let AllowedText(ByVal RHS As Byte)
	Attribute AllowedText.VB_MemberFlags = "40"
	Property Get ScrollBarAlign() As Byte
	Property Let ScrollBarAlign(ByVal RHS As Byte)
	Property Get NumeralShapes() As Byte
	Property Let NumeralShapes(ByVal RHS As Byte)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get LineSpacing() As Integer
	Property Let LineSpacing(ByVal RHS As Integer)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Property Get SmartTags() As [_SmartTags]
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get LayoutID() As Long
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
	Attribute Target.VB_MemberFlags = "40"
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get SubForm() As String
	Property Let SubForm(ByVal RHS As String)
	Property Get Tabs() As Children
	Property Get SelectedTab() As NavigationButton
	Property Get Span() As AcNavigationSpan
	Property Let Span(ByVal RHS As AcNavigationSpan)
End Class

Alias [_LocalVar] As LocalVar

Class LocalVar
	Attribute VB_Creatable = True
	Property Get [_Value]() As Variant
	Property Let [_Value](ByVal RHS As Variant)
	Attribute [_Value].VB_MemberFlags = "40"
	Property Get Name() As String
	Attribute Name.VB_MemberFlags = "40"
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Attribute Value.VB_MemberFlags = "40"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_LocalVars] As LocalVars

Class LocalVars
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get Item(ByVal Index As Variant) As LocalVar
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
	Property Get Count() As Long
	Attribute Count.VB_MemberFlags = "40"
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Sub Add(ByVal Name As String, ByVal Value As Variant)
	Attribute Add.VB_MemberFlags = "40"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Enum AcBrowseToObjectType
	acBrowseToForm = 2
	acBrowseToReport = 3
End Enum

Enum AcWebUserDisplay
	acWebUserID = 0
	acWebUserName = 1
	acWebUserLoginName = 2
	acWebUserEmail = 3
End Enum

Enum AcWebUserGroupsDisplay
	acWebUserGroupID = 0
	acWebUserGroupName = 1
End Enum

Enum AcResourceType
	acResourceTheme = 0
	acResourceImage = 1
End Enum

Class SharedResources
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Long) As SharedResource
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class SharedResource
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Type() As AcResourceType
	Sub Delete()
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Enum AcNavigationSpan
	acHorizontal = 0
	acVertical = 1
End Enum

Alias [_ReturnVar] As ReturnVar

Class ReturnVar
	Attribute VB_Creatable = True
	Property Get [_Value]() As Variant
	Attribute [_Value].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Value() As Variant
	Attribute Value.VB_UserMemId = 0
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_ReturnVars] As ReturnVars

Class ReturnVars
	Attribute VB_Creatable = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As ReturnVar
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Class [_DesignerReceiver]
	Sub SetReady()
	Attribute SetReady.VB_MemberFlags = "40"
	Sub RefreshRibbon()
	Attribute RefreshRibbon.VB_MemberFlags = "40"
	Function LaunchBuilder(ByVal builder As Integer, ByVal bstrBuilderValue As String) As Variant
	Attribute LaunchBuilder.VB_MemberFlags = "40"
	Function RetrievePropertyValues(ByVal propertytype As Integer, Optional ByVal inputData As Variant) As Variant
	Attribute RetrievePropertyValues.VB_MemberFlags = "40"
	Sub RecordSourceUpdated(ByVal bstrRecordSource As String)
	Attribute RecordSourceUpdated.VB_MemberFlags = "40"
	Function GetEmbeddedRecordSourceSQL() As String
	Attribute GetEmbeddedRecordSourceSQL.VB_MemberFlags = "40"
	Function SetEmbeddedRecordSourceSQL(ByVal bstrRecordSource As String) As String
	Attribute SetEmbeddedRecordSourceSQL.VB_MemberFlags = "40"
	Sub QuickCreateView(ByVal bstrViewName As String, ByVal viewtype As Integer, ByVal bstrRecordSource As String, ByVal fStandalone As Boolean)
	Attribute QuickCreateView.VB_MemberFlags = "40"
	Function IsExpressionValid(ByVal bstrExpression As String) As Variant
	Attribute IsExpressionValid.VB_MemberFlags = "40"
	Sub NotifyControlIDChanged(ByVal bstrOldCtrlID As String, ByVal bstrNewCtrlID As String)
	Attribute NotifyControlIDChanged.VB_MemberFlags = "40"
	Function RetrieveControlSourcesInfo(ByVal bstrRecordSource As String) As Variant
	Attribute RetrieveControlSourcesInfo.VB_MemberFlags = "40"
	Sub OpenAccessObject(ByVal accessObjectType As Long, ByVal accessObjectName As String, ByVal fDesignMode As Boolean)
	Attribute OpenAccessObject.VB_MemberFlags = "40"
	Function DeleteAccessObject(ByVal accessObjectType As Long, ByVal accessObjectName As String, ByVal pdispDependentObjectTypeNamePairArray As Object) As Boolean
	Attribute DeleteAccessObject.VB_MemberFlags = "40"
	Sub DuplicateAccessObject(ByVal accessObjectType As Long, ByVal accessObjectName As String)
	Attribute DuplicateAccessObject.VB_MemberFlags = "40"
	Function RetrieveRecordSourceInfo(ByVal bstrRecordSource As String) As Variant
	Attribute RetrieveRecordSourceInfo.VB_MemberFlags = "40"
	Function RetrieveViewInfo(ByVal bstrViewName As String) As Variant
	Attribute RetrieveViewInfo.VB_MemberFlags = "40"
	Function GetEmbeddedObject(ByVal handlerType As Long, ByVal bstrCtrl As String, ByVal bstrProperty As String) As String
	Attribute GetEmbeddedObject.VB_MemberFlags = "40"
	Sub SaveEmbeddedObject(ByVal handlerType As Long, ByVal bstrCtrl As String, ByVal bstrProperty As String, ByVal bstrExpression As String)
	Attribute SaveEmbeddedObject.VB_MemberFlags = "40"
	Sub DeleteEmbeddedObject(ByVal handlerType As Long, ByVal bstrCtrl As String, ByVal bstrProperty As String)
	Attribute DeleteEmbeddedObject.VB_MemberFlags = "40"
	Function GetFormBodyAndCss(ByVal bstrFormName As String) As Variant
	Attribute GetFormBodyAndCss.VB_MemberFlags = "40"
	Function IsValidAccessObjectName(ByVal accessObjectType As Long, ByVal varName As Variant) As Boolean
	Attribute IsValidAccessObjectName.VB_MemberFlags = "40"
	Sub NotifyToUpdateView(ByVal iId As Long)
	Attribute NotifyToUpdateView.VB_MemberFlags = "40"
End Class

Class [_AddTileUIReceiver]
	Function GetClientProtocolVersion() As String
	Attribute GetClientProtocolVersion.VB_MemberFlags = "40"
	Function CreateCustomTable(ByVal bstrTableName As String, ByVal bstrNounID As String) As String
	Attribute CreateCustomTable.VB_MemberFlags = "40"
	Function GetNounsVersion() As String
	Attribute GetNounsVersion.VB_MemberFlags = "40"
	Function GetNounsMetadata() As String
	Attribute GetNounsMetadata.VB_MemberFlags = "40"
	Function GetDefinitionOfNounID(ByVal bstrNounID As String) As String
	Attribute GetDefinitionOfNounID.VB_MemberFlags = "40"
	Sub CreateObjectFromDefinition(ByVal pdispNounDefArray As Object, ByVal pdispFinalNameArray As Object)
	Attribute CreateObjectFromDefinition.VB_MemberFlags = "40"
	Sub CreateRelationship(ByVal bstrLeftTable As String, ByVal bstrRightTable As String, ByVal bstrLookupFieldName As String, ByVal bstrLookupFieldDescription As String, ByVal lookupFieldPosition As Long, ByVal iOptions As Long)
	Attribute CreateRelationship.VB_MemberFlags = "40"
	Sub ImportData(ByVal Type As Integer)
	Attribute ImportData.VB_MemberFlags = "40"
	Function GetNounTables() As String
	Attribute GetNounTables.VB_MemberFlags = "40"
	Sub RegisterSearchTerm(ByVal bstrSearchTerm As String)
	Attribute RegisterSearchTerm.VB_MemberFlags = "40"
	Sub BeginBatchNounAdd()
	Attribute BeginBatchNounAdd.VB_MemberFlags = "40"
	Sub FinishBatchNounAdd()
	Attribute FinishBatchNounAdd.VB_MemberFlags = "40"
	Sub NotifyAddTileUIVisibilityChange(ByVal fVisible As Boolean)
	Attribute NotifyAddTileUIVisibilityChange.VB_MemberFlags = "40"
	Sub LaunchHyperlink(ByVal Type As Integer, ByVal bstrUrl As String)
	Attribute LaunchHyperlink.VB_MemberFlags = "40"
	Sub MetadataLoaded()
	Attribute MetadataLoaded.VB_MemberFlags = "40"
	Function IsOnlineContentAllowed() As Boolean
	Attribute IsOnlineContentAllowed.VB_MemberFlags = "40"
End Class

Class [_SqmProxyReceiver]
	Sub SetDataPoint(ByVal id As Any, ByVal dwValue As Any)
	Attribute SetDataPoint.VB_MemberFlags = "40"
	Sub SetDataPointMax(ByVal id As Any, ByVal dwValue As Any)
	Attribute SetDataPointMax.VB_MemberFlags = "40"
	Sub SetDataPointMin(ByVal id As Any, ByVal dwValue As Any)
	Attribute SetDataPointMin.VB_MemberFlags = "40"
	Sub CreateStream(ByVal id As Any, ByVal Type As Any, ByVal Width As Any, ByVal maxRows As Any)
	Attribute CreateStream.VB_MemberFlags = "40"
	Sub AddStreamData1(ByVal id As Any, ByVal dw1 As Any)
	Attribute AddStreamData1.VB_MemberFlags = "40"
	Sub AddStreamData2(ByVal id As Any, ByVal dw1 As Any, ByVal dw2 As Any)
	Attribute AddStreamData2.VB_MemberFlags = "40"
	Sub AddStreamData8(ByVal id As Any, ByVal dw1 As Any, ByVal dw2 As Any, ByVal dw3 As Any, ByVal dw4 As Any, ByVal dw5 As Any, ByVal dw6 As Any, ByVal dw7 As Any, ByVal dw8 As Any)
	Attribute AddStreamData8.VB_MemberFlags = "40"
End Class

Enum AcChartType
	acChartColumnClustered = 0
	acChartColumnStacked = 1
	acChartColumnStacked100 = 2
	acChartBarClustered = 3
	acChartBarStacked = 4
	acChartBarStacked100 = 5
	acChartLine = 6
	acChartLineStacked = 7
	acChartLineStacked100 = 8
	acChartPie = 9
	acChartCombo = 10
	acChartArea = 11
	acChartAreaStacked = 12
	acChartAreaStacked100 = 13
	acChartRadar = 14
	acChartRadarFilled = 15
	acChartBoxWhisker = 16
	acChartBubble = 17
	acChartDoughnut = 18
	acChartFunnel = 19
	acChartScatter = 20
	acChartWaterfall = 21
	acChartWordCloud = 22
	acChartArc = 23
	acChartPareto = 24
End Enum

Enum AcLegendPosition
	acLegendPositionLeft = 0
	acLegendPositionTop = 1
	acLegendPositionRight = 2
	acLegendPositionBottom = 3
End Enum

Enum AcAxisUnits
	acAxisUnitsNone = 0
	acAxisUnitsPercentage = 1
	acAxisUnitsHundreds = 2
	acAxisUnitsThousands = 3
	acAxisUnitsTenThousands = 4
	acAxisUnitsHundredThousands = 5
	acAxisUnitsMillions = 6
	acAxisUnitsTenMillions = 7
	acAxisUnitsHundredMillions = 8
	acAxisUnitsBillions = 9
	acAxisUnitsTenBillions = 10
	acAxisUnitsHundredBillions = 11
	acAxisUnitsTrillions = 12
End Enum

Enum AcAxisRange
	acAxisRangeAuto = 0
	acAxisRangeFixed = 1
End Enum

Enum AcValueAxis
	acPrimaryAxis = 0
	acSecondaryAxis = 1
End Enum

Enum AcTrendlineOptions
	acTrendlineNone = 0
	acTrendlineLinear = 1
	acTrendlineExponential = 2
	acTrendlineLogarithmic = 3
	acTrendlinePolynomial = 4
	acTrendlinePower = 5
	acTrendlineMovingAverage = 6
End Enum

Enum AcDashType
	acDashTypeSolid = 0
	acDashTypeDash = 1
	acDashTypeDot = 2
	acDashTypeDashDot = 3
	acDashTypeDashDotDot = 4
End Enum

Enum AcGridlineType
	acGridlineTypeNone = 0
	acGridlineTypeMajor = 1
	acGridlineTypeMinor = 2
	acGridlineTypeMajorMinor = 3
End Enum

Enum AcDataLabelPosition
	acBestFit = 0
	acInsideCenter = 1
	acInsideEnd = 2
	acOutsideCircle = 3
	acOutsideEnd = 4
End Enum

Enum AcWordCloudShape
	acWordCloudRectangle = 0
	acWordCloudOval = 1
	acWordCloudHeart = 2
End Enum

Enum AcWordCloudWordOrientation
	acWordCloudHorizontalVertical = 0
	acWordCloudHorizontal = 1
	acWordCloudVertical = 2
End Enum

Enum AcPercentageDataLabelDecimalPlaces
	acDecimalPlaces0 = 0
	acDecimalPlaces1 = 1
	acDecimalPlaces2 = 2
	acDecimalPlaces3 = 3
	acDecimalPlaces4 = 4
	acDecimalPlaces5 = 5
	acDecimalPlaces6 = 6
	acDecimalPlaces7 = 7
End Enum

Enum AcDataLabelDisplayFormat
	acDataLabelDisplayNone = 0
	acDataLabelDisplayNumber = 1
	acDataLabelDisplayPercentage = 2
End Enum

Enum AcSortOrderType
	acSortOrderTypeNone = 0
	acSortOrderTypeAscending = 1
	acSortOrderTypeDescending = 2
End Enum

Enum AcMissingDataPolicy
	acPlotAsZero = 0
	acDoNotPlot = 1
	acPlotAsInterpolated = 2
End Enum

Enum AcMarkerType
	acMarkerNone = 0
	acMarkerSquare = 1
	acMarkerDiamond = 2
	acMarkerTriangle = 3
	acMarkerX = 4
	acMarkerAsterisk = 5
	acMarkerShortDash = 6
	acMarkerLongDash = 7
	acMarkerCircle = 8
	acMarkerPlus = 9
End Enum

Alias [_ChartSeries] As ChartSeries

Class ChartSeries
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Name() As String
	Property Get PlotSeriesOn() As AcValueAxis
	Property Let PlotSeriesOn(ByVal RHS As AcValueAxis)
	Property Get DisplayDataLabel() As Boolean
	Property Let DisplayDataLabel(ByVal RHS As Boolean)
	Property Get FillColor() As Long
	Property Let FillColor(ByVal RHS As Long)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get TrendlineOptions() As AcTrendlineOptions
	Property Let TrendlineOptions(ByVal RHS As AcTrendlineOptions)
	Property Get TrendlineName() As String
	Property Let TrendlineName(ByVal RHS As String)
	Property Get ComboChartType() As AcChartType
	Property Let ComboChartType(ByVal RHS As AcChartType)
	Property Get DisplayName() As String
	Property Let DisplayName(ByVal RHS As String)
	Property Get DashType() As AcDashType
	Property Let DashType(ByVal RHS As AcDashType)
	Property Get LineWeight() As Long
	Property Let LineWeight(ByVal RHS As Long)
	Property Get MissingDataPolicy() As AcMissingDataPolicy
	Property Let MissingDataPolicy(ByVal RHS As AcMissingDataPolicy)
	Property Get MarkerType() As AcMarkerType
	Property Let MarkerType(ByVal RHS As AcMarkerType)
	Property Get GridlinesType() As AcGridlineType
	Property Let GridlinesType(ByVal RHS As AcGridlineType)
	Property Get DisplayBoxWhiskerDataPoints() As Boolean
	Property Let DisplayBoxWhiskerDataPoints(ByVal RHS As Boolean)
	Property Get DisplayBoxWhiskerMeanMarker() As Boolean
	Property Let DisplayBoxWhiskerMeanMarker(ByVal RHS As Boolean)
	Property Get DataLabelPosition() As AcDataLabelPosition
	Property Let DataLabelPosition(ByVal RHS As AcDataLabelPosition)
	Property Get WordCloudShape() As AcWordCloudShape
	Property Let WordCloudShape(ByVal RHS As AcWordCloudShape)
	Property Get WordCloudWordOrientation() As AcWordCloudWordOrientation
	Property Let WordCloudWordOrientation(ByVal RHS As AcWordCloudWordOrientation)
	Property Get ShowWaterfallConnectorLines() As Boolean
	Property Let ShowWaterfallConnectorLines(ByVal RHS As Boolean)
	Property Get ShowWaterfallTotal() As Boolean
	Property Let ShowWaterfallTotal(ByVal RHS As Boolean)
	Property Get ShowFunnelPercentages() As Boolean
	Property Let ShowFunnelPercentages(ByVal RHS As Boolean)
	Property Get PercentageDataLabelDecimalPlaces() As AcPercentageDataLabelDecimalPlaces
	Property Let PercentageDataLabelDecimalPlaces(ByVal RHS As AcPercentageDataLabelDecimalPlaces)
	Property Get DataLabelDisplayFormat() As AcDataLabelDisplayFormat
	Property Let DataLabelDisplayFormat(ByVal RHS As AcDataLabelDisplayFormat)
	Property Get SortOrderType() As AcSortOrderType
	Property Let SortOrderType(ByVal RHS As AcSortOrderType)
	Property Get GridlinesColor() As Long
	Property Let GridlinesColor(ByVal RHS As Long)
	Property Get ParetoLineColor() As Long
	Property Let ParetoLineColor(ByVal RHS As Long)
End Class

Class ChartSeriesCollection
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_ChartSeries]
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Enum AcDateGroupType
	acDateGroupNone = 0
	acDateGroupYear = 1
	acDateGroupQuarter = 2
	acDateGroupMonth = 3
	acDateGroupDay = 4
End Enum

Alias [_ChartAxis] As ChartAxis

Class ChartAxis
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Name() As String
	Property Get GroupType() As AcDateGroupType
	Property Let GroupType(ByVal RHS As AcDateGroupType)
End Class

Class ChartAxisCollection
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_ChartAxis]
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Enum AcAggregateType
	acAggregateNone = 0
	acAggregateSum = 1
	acAggregateAverage = 2
	acAggregateMinimum = 3
	acAggregateMaximum = 4
	acAggregateCountDistinct = 5
	acAggregateCount = 6
End Enum

Alias [_ChartValues] As ChartValues

Class ChartValues
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Name() As String
	Property Get AggregateType() As AcAggregateType
	Property Let AggregateType(ByVal RHS As AcAggregateType)
End Class

Class ChartValuesCollection
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As [_ChartValues]
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
End Class

Alias [_IvyChart] As Chart

Class DispIvyChartEvents
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
End Class

Class Chart
	Attribute VB_Creatable = True
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Property Get accParent() As Object
	Attribute accParent.VB_MemberFlags = "40"
	Property Get accChildCount() As Long
	Attribute accChildCount.VB_MemberFlags = "40"
	Property Get accChild(ByVal varChild As Variant) As Object
	Attribute accChild.VB_MemberFlags = "40"
	Property Get accName(Optional ByVal varChild As Variant) As String
	Attribute accName.VB_MemberFlags = "40"
	Property Get accValue(Optional ByVal varChild As Variant) As String
	Attribute accValue.VB_MemberFlags = "40"
	Property Get accDescription(Optional ByVal varChild As Variant) As String
	Attribute accDescription.VB_MemberFlags = "40"
	Property Get accRole(Optional ByVal varChild As Variant) As Variant
	Attribute accRole.VB_MemberFlags = "40"
	Property Get accState(Optional ByVal varChild As Variant) As Variant
	Attribute accState.VB_MemberFlags = "40"
	Property Get accHelp(Optional ByVal varChild As Variant) As String
	Attribute accHelp.VB_MemberFlags = "40"
	Property Get accHelpTopic(ByRef pszHelpFile As String, Optional ByVal varChild As Variant) As Long
	Attribute accHelpTopic.VB_MemberFlags = "40"
	Property Get accKeyboardShortcut(Optional ByVal varChild As Variant) As String
	Attribute accKeyboardShortcut.VB_MemberFlags = "40"
	Property Get accFocus() As Variant
	Attribute accFocus.VB_MemberFlags = "40"
	Property Get accSelection() As Variant
	Attribute accSelection.VB_MemberFlags = "40"
	Property Get accDefaultAction(Optional ByVal varChild As Variant) As String
	Attribute accDefaultAction.VB_MemberFlags = "40"
	Sub accSelect(ByVal flagsSelect As Long, Optional ByVal varChild As Variant)
	Attribute accSelect.VB_MemberFlags = "40"
	Sub accLocation(ByRef pxLeft As Long, ByRef pyTop As Long, ByRef pcxWidth As Long, ByRef pcyHeight As Long, Optional ByVal varChild As Variant)
	Attribute accLocation.VB_MemberFlags = "40"
	Function accNavigate(ByVal navDir As Long, Optional ByVal varStart As Variant) As Variant
	Attribute accNavigate.VB_MemberFlags = "40"
	Function accHitTest(ByVal xLeft As Long, ByVal yTop As Long) As Variant
	Attribute accHitTest.VB_MemberFlags = "40"
	Sub accDoDefaultAction(Optional ByVal varChild As Variant)
	Attribute accDoDefaultAction.VB_MemberFlags = "40"
	Property Let accName(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accName.VB_MemberFlags = "40"
	Property Let accValue(Optional ByVal varChild As Variant, Optional ByVal RHS As String)
	Attribute accValue.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get [_Name]() As String
	Property Let [_Name](ByVal RHS As String)
	Attribute [_Name].VB_MemberFlags = "40"
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get RowSource() As String
	Property Let RowSource(ByVal RHS As String)
	Property Get LinkChildFields() As String
	Property Let LinkChildFields(ByVal RHS As String)
	Property Get LinkMasterFields() As String
	Property Let LinkMasterFields(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get BackStyle() As Byte
	Property Let BackStyle(ByVal RHS As Byte)
	Property Get BackColor() As Long
	Property Let BackColor(ByVal RHS As Long)
	Property Get SpecialEffect() As Byte
	Property Let SpecialEffect(ByVal RHS As Byte)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get OldBorderStyle() As Byte
	Property Let OldBorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get ShortcutMenuBar() As String
	Property Let ShortcutMenuBar(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get ControlName() As String
	Property Let ControlName(ByVal RHS As String)
	Attribute ControlName.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get IsVisible() As Boolean
	Property Let IsVisible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get OnEnter() As String
	Property Let OnEnter(ByVal RHS As String)
	Property Get OnExit() As String
	Property Let OnExit(ByVal RHS As String)
	Property Get OnGotFocus() As String
	Property Let OnGotFocus(ByVal RHS As String)
	Property Get OnLostFocus() As String
	Property Let OnLostFocus(ByVal RHS As String)
	Property Get OnClick() As String
	Property Let OnClick(ByVal RHS As String)
	Property Get OnDblClick() As String
	Property Let OnDblClick(ByVal RHS As String)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get OnEnterMacro() As String
	Property Let OnEnterMacro(ByVal RHS As String)
	Attribute OnEnterMacro.VB_MemberFlags = "40"
	Property Get OnExitMacro() As String
	Property Let OnExitMacro(ByVal RHS As String)
	Attribute OnExitMacro.VB_MemberFlags = "40"
	Property Get OnGotFocusMacro() As String
	Property Let OnGotFocusMacro(ByVal RHS As String)
	Attribute OnGotFocusMacro.VB_MemberFlags = "40"
	Property Get OnLostFocusMacro() As String
	Property Let OnLostFocusMacro(ByVal RHS As String)
	Attribute OnLostFocusMacro.VB_MemberFlags = "40"
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get LayoutID() As Long
	Property Get BackThemeColorIndex() As Long
	Property Let BackThemeColorIndex(ByVal RHS As Long)
	Property Get BackTint() As Single
	Property Let BackTint(ByVal RHS As Single)
	Property Get BackShade() As Single
	Property Let BackShade(ByVal RHS As Single)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get ChartAxis() As String
	Property Let ChartAxis(ByVal RHS As String)
	Property Get ChartLegend() As String
	Property Let ChartLegend(ByVal RHS As String)
	Property Get ChartValues() As String
	Property Let ChartValues(ByVal RHS As String)
	Property Get HasLegend() As Boolean
	Property Let HasLegend(ByVal RHS As Boolean)
	Property Get HasTitle() As Boolean
	Property Let HasTitle(ByVal RHS As Boolean)
	Property Get ChartTitle() As String
	Property Let ChartTitle(ByVal RHS As String)
	Property Get HasAxisTitles() As Boolean
	Property Let HasAxisTitles(ByVal RHS As Boolean)
	Property Get CategoryAxisTitle() As String
	Property Let CategoryAxisTitle(ByVal RHS As String)
	Property Get PrimaryValuesAxisTitle() As String
	Property Let PrimaryValuesAxisTitle(ByVal RHS As String)
	Property Get SecondaryValuesAxisTitle() As String
	Property Let SecondaryValuesAxisTitle(ByVal RHS As String)
	Property Get TransformedRowSource() As String
	Property Get ChartType() As AcChartType
	Property Let ChartType(ByVal RHS As AcChartType)
	Property Get LegendPosition() As AcLegendPosition
	Property Let LegendPosition(ByVal RHS As AcLegendPosition)
	Property Get PrimaryValuesAxisMinimum() As Single
	Property Let PrimaryValuesAxisMinimum(ByVal RHS As Single)
	Property Get PrimaryValuesAxisMaximum() As Single
	Property Let PrimaryValuesAxisMaximum(ByVal RHS As Single)
	Property Get SecondaryValuesAxisMinimum() As Single
	Property Let SecondaryValuesAxisMinimum(ByVal RHS As Single)
	Property Get SecondaryValuesAxisMaximum() As Single
	Property Let SecondaryValuesAxisMaximum(ByVal RHS As Single)
	Property Get PrimaryValuesAxisRange() As AcAxisRange
	Property Let PrimaryValuesAxisRange(ByVal RHS As AcAxisRange)
	Property Get SecondaryValuesAxisRange() As AcAxisRange
	Property Let SecondaryValuesAxisRange(ByVal RHS As AcAxisRange)
	Property Get PrimaryValuesAxisFontSize() As Integer
	Property Let PrimaryValuesAxisFontSize(ByVal RHS As Integer)
	Property Get PrimaryValuesAxisFontColor() As Long
	Property Let PrimaryValuesAxisFontColor(ByVal RHS As Long)
	Property Get PrimaryValuesAxisThemeColorIndex() As Long
	Property Let PrimaryValuesAxisThemeColorIndex(ByVal RHS As Long)
	Property Get PrimaryValuesAxisFontTint() As Single
	Property Let PrimaryValuesAxisFontTint(ByVal RHS As Single)
	Property Get PrimaryValuesAxisFontShade() As Single
	Property Let PrimaryValuesAxisFontShade(ByVal RHS As Single)
	Property Get SecondaryValuesAxisFontSize() As Integer
	Property Let SecondaryValuesAxisFontSize(ByVal RHS As Integer)
	Property Get SecondaryValuesAxisThemeColorIndex() As Long
	Property Let SecondaryValuesAxisThemeColorIndex(ByVal RHS As Long)
	Property Get SecondaryValuesAxisFontTint() As Single
	Property Let SecondaryValuesAxisFontTint(ByVal RHS As Single)
	Property Get SecondaryValuesAxisFontShade() As Single
	Property Let SecondaryValuesAxisFontShade(ByVal RHS As Single)
	Property Get SecondaryValuesAxisFontColor() As Long
	Property Let SecondaryValuesAxisFontColor(ByVal RHS As Long)
	Property Get CategoryAxisFontSize() As Integer
	Property Let CategoryAxisFontSize(ByVal RHS As Integer)
	Property Get CategoryAxisFontColor() As Long
	Property Let CategoryAxisFontColor(ByVal RHS As Long)
	Property Get CategoryAxisThemeColorIndex() As Long
	Property Let CategoryAxisThemeColorIndex(ByVal RHS As Long)
	Property Get CategoryAxisFontTint() As Single
	Property Let CategoryAxisFontTint(ByVal RHS As Single)
	Property Get CategoryAxisFontShade() As Single
	Property Let CategoryAxisFontShade(ByVal RHS As Single)
	Property Get ChartTitleFontColor() As Long
	Property Let ChartTitleFontColor(ByVal RHS As Long)
	Property Get ChartTitleThemeColorIndex() As Long
	Property Let ChartTitleThemeColorIndex(ByVal RHS As Long)
	Property Get ChartTitleFontTint() As Single
	Property Let ChartTitleFontTint(ByVal RHS As Single)
	Property Get ChartTitleFontShade() As Single
	Property Let ChartTitleFontShade(ByVal RHS As Single)
	Property Get ChartTitleFontSize() As Integer
	Property Let ChartTitleFontSize(ByVal RHS As Integer)
	Property Get ChartSeriesCollection() As ChartSeriesCollection
	Property Get ChartAxisCollection() As ChartAxisCollection
	Property Get ChartValuesCollection() As ChartValuesCollection
	Property Get PrimaryValuesAxisFormat() As String
	Property Let PrimaryValuesAxisFormat(ByVal RHS As String)
	Property Get SecondaryValuesAxisFormat() As String
	Property Let SecondaryValuesAxisFormat(ByVal RHS As String)
	Property Get PrimaryValuesAxisDisplayUnits() As AcAxisUnits
	Property Let PrimaryValuesAxisDisplayUnits(ByVal RHS As AcAxisUnits)
	Property Get SecondaryValuesAxisDisplayUnits() As AcAxisUnits
	Property Let SecondaryValuesAxisDisplayUnits(ByVal RHS As AcAxisUnits)
	Property Get ChartTitleFontName() As String
	Property Let ChartTitleFontName(ByVal RHS As String)
	Property Get LegendTextFontSize() As Integer
	Property Let LegendTextFontSize(ByVal RHS As Integer)
	Property Get LegendTextFontColor() As Long
	Property Let LegendTextFontColor(ByVal RHS As Long)
	Property Get LegendTextThemeColorIndex() As Long
	Property Let LegendTextThemeColorIndex(ByVal RHS As Long)
	Property Get LegendTextFontTint() As Single
	Property Let LegendTextFontTint(ByVal RHS As Single)
	Property Get LegendTextFontShade() As Single
	Property Let LegendTextFontShade(ByVal RHS As Single)
	Property Get HasSubtitle() As Boolean
	Property Let HasSubtitle(ByVal RHS As Boolean)
	Property Get ChartSubtitle() As String
	Property Let ChartSubtitle(ByVal RHS As String)
	Property Get ChartSubtitleFontSize() As Integer
	Property Let ChartSubtitleFontSize(ByVal RHS As Integer)
	Property Get ChartSubtitleFontColor() As Long
	Property Let ChartSubtitleFontColor(ByVal RHS As Long)
	Property Get ChartSubtitleThemeColorIndex() As Long
	Property Let ChartSubtitleThemeColorIndex(ByVal RHS As Long)
	Property Get ChartSubtitleFontTint() As Single
	Property Let ChartSubtitleFontTint(ByVal RHS As Single)
	Property Get ChartSubtitleFontShade() As Single
	Property Let ChartSubtitleFontShade(ByVal RHS As Single)
End Class

Alias [_Edge] As Edge

Class DispEdgeEvents
	Sub Updated(ByRef Code As Integer)
	Sub BeforeUpdate(ByRef Cancel As Integer)
	Sub AfterUpdate()
	Sub Enter()
	Sub Exit(ByRef Cancel As Integer)
	Sub Dirty(ByRef Cancel As Integer)
	Sub Change()
	Sub GotFocus()
	Sub LostFocus()
	Sub Click()
	Sub DblClick(ByRef Cancel As Integer)
	Sub MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Sub KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub KeyPress(ByRef KeyAscii As Integer)
	Sub KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Sub BeforeNavigate(ByRef Cancel As Integer, ByRef URL As String)
	Sub DocumentComplete(ByRef URL As Variant)
	Sub NavigateError(ByRef URL As String, ByRef StatusCode As Variant)
End Class

Class Edge
	Attribute VB_Creatable = True
	Event Updated(ByRef Code As Integer)
	Event BeforeUpdate(ByRef Cancel As Integer)
	Event AfterUpdate()
	Event Enter()
	Event Exit(ByRef Cancel As Integer)
	Event Dirty(ByRef Cancel As Integer)
	Event Change()
	Event GotFocus()
	Event LostFocus()
	Event Click()
	Event DblClick(ByRef Cancel As Integer)
	Event MouseDown(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseMove(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event MouseUp(ByRef Button As Integer, ByRef Shift As Integer, ByRef X As Single, ByRef Y As Single)
	Event KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event KeyPress(ByRef KeyAscii As Integer)
	Event KeyUp(ByRef KeyCode As Integer, ByRef Shift As Integer)
	Event BeforeNavigate(ByRef Cancel As Integer, ByRef URL As String)
	Event DocumentComplete(ByRef URL As Variant)
	Event NavigateError(ByRef URL As String, ByRef StatusCode As Variant)
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get OldValue() As Variant
	Property Get Properties() As Properties
	Sub SizeToFit()
	Sub Requery()
	Sub Goto()
	Attribute Goto.VB_MemberFlags = "40"
	Sub SetFocus()
	Property Get Controls() As Children
	Function [_Evaluate](ByVal bstrExpr As String, ParamArray ppsa() As Variant) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "40"
	Property Get Hyperlink() As [_Hyperlink]
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get ControlSource() As String
	Property Let ControlSource(ByVal RHS As String)
	Property Get DisplayWhen() As Byte
	Property Let DisplayWhen(ByVal RHS As Byte)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get ReadyState() As AcWebBrowserState
	Property Get ScrollBars() As AcWebBrowserScrollBars
	Property Let ScrollBars(ByVal RHS As AcWebBrowserScrollBars)
	Property Get ScrollTop() As Long
	Property Let ScrollTop(ByVal RHS As Long)
	Property Get ScrollLeft() As Long
	Property Let ScrollLeft(ByVal RHS As Long)
	Property Get LocationURL() As String
	Property Get Left() As Integer
	Property Let Left(ByVal RHS As Integer)
	Property Get Top() As Integer
	Property Let Top(ByVal RHS As Integer)
	Property Get Width() As Integer
	Property Let Width(ByVal RHS As Integer)
	Property Get Height() As Integer
	Property Let Height(ByVal RHS As Integer)
	Property Get SpecialEffect() As Integer
	Property Let SpecialEffect(ByVal RHS As Integer)
	Property Get BorderStyle() As Byte
	Property Let BorderStyle(ByVal RHS As Byte)
	Property Get BorderColor() As Long
	Property Let BorderColor(ByVal RHS As Long)
	Property Get BorderWidth() As Byte
	Property Let BorderWidth(ByVal RHS As Byte)
	Property Get BorderLineStyle() As Byte
	Property Let BorderLineStyle(ByVal RHS As Byte)
	Attribute BorderLineStyle.VB_MemberFlags = "40"
	Property Get Section() As Integer
	Property Let Section(ByVal RHS As Integer)
	Property Get OnMouseDown() As String
	Property Let OnMouseDown(ByVal RHS As String)
	Property Get OnMouseMove() As String
	Property Let OnMouseMove(ByVal RHS As String)
	Property Get OnMouseUp() As String
	Property Let OnMouseUp(ByVal RHS As String)
	Property Get OnKeyDown() As String
	Property Let OnKeyDown(ByVal RHS As String)
	Property Get OnKeyUp() As String
	Property Let OnKeyUp(ByVal RHS As String)
	Property Get OnKeyPress() As String
	Property Let OnKeyPress(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Move(ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant)
	Function IsMemberSafe(ByVal dispid As Long) As Boolean
	Attribute IsMemberSafe.VB_MemberFlags = "40"
	Property Get Layout() As AcLayoutType
	Property Get LeftPadding() As Integer
	Property Let LeftPadding(ByVal RHS As Integer)
	Property Get TopPadding() As Integer
	Property Let TopPadding(ByVal RHS As Integer)
	Property Get RightPadding() As Integer
	Property Let RightPadding(ByVal RHS As Integer)
	Property Get BottomPadding() As Integer
	Property Let BottomPadding(ByVal RHS As Integer)
	Property Get GridlineStyleLeft() As Byte
	Property Let GridlineStyleLeft(ByVal RHS As Byte)
	Property Get GridlineStyleTop() As Byte
	Property Let GridlineStyleTop(ByVal RHS As Byte)
	Property Get GridlineStyleRight() As Byte
	Property Let GridlineStyleRight(ByVal RHS As Byte)
	Property Get GridlineStyleBottom() As Byte
	Property Let GridlineStyleBottom(ByVal RHS As Byte)
	Property Get GridlineWidthLeft() As Byte
	Property Let GridlineWidthLeft(ByVal RHS As Byte)
	Property Get GridlineWidthTop() As Byte
	Property Let GridlineWidthTop(ByVal RHS As Byte)
	Property Get GridlineWidthRight() As Byte
	Property Let GridlineWidthRight(ByVal RHS As Byte)
	Property Get GridlineWidthBottom() As Byte
	Property Let GridlineWidthBottom(ByVal RHS As Byte)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get HorizontalAnchor() As AcHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As AcHorizontalAnchor)
	Property Get VerticalAnchor() As AcVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As AcVerticalAnchor)
	Property Get OnClickMacro() As String
	Property Let OnClickMacro(ByVal RHS As String)
	Attribute OnClickMacro.VB_MemberFlags = "40"
	Property Get OnDblClickMacro() As String
	Property Let OnDblClickMacro(ByVal RHS As String)
	Attribute OnDblClickMacro.VB_MemberFlags = "40"
	Property Get OnMouseDownMacro() As String
	Property Let OnMouseDownMacro(ByVal RHS As String)
	Attribute OnMouseDownMacro.VB_MemberFlags = "40"
	Property Get OnMouseMoveMacro() As String
	Property Let OnMouseMoveMacro(ByVal RHS As String)
	Attribute OnMouseMoveMacro.VB_MemberFlags = "40"
	Property Get OnMouseUpMacro() As String
	Property Let OnMouseUpMacro(ByVal RHS As String)
	Attribute OnMouseUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyDownMacro() As String
	Property Let OnKeyDownMacro(ByVal RHS As String)
	Attribute OnKeyDownMacro.VB_MemberFlags = "40"
	Property Get OnKeyUpMacro() As String
	Property Let OnKeyUpMacro(ByVal RHS As String)
	Attribute OnKeyUpMacro.VB_MemberFlags = "40"
	Property Get OnKeyPressMacro() As String
	Property Let OnKeyPressMacro(ByVal RHS As String)
	Attribute OnKeyPressMacro.VB_MemberFlags = "40"
	Property Get LayoutID() As Long
	Property Get OnBeforeNavigate() As String
	Property Let OnBeforeNavigate(ByVal RHS As String)
	Property Get OnDocumentComplete() As String
	Property Let OnDocumentComplete(ByVal RHS As String)
	Property Get OnNavigateError() As String
	Property Let OnNavigateError(ByVal RHS As String)
	Property Get OnUpdated() As String
	Property Let OnUpdated(ByVal RHS As String)
	Property Get OnBeforeNavigateMacro() As String
	Property Let OnBeforeNavigateMacro(ByVal RHS As String)
	Attribute OnBeforeNavigateMacro.VB_MemberFlags = "40"
	Property Get OnDocumentCompleteMacro() As String
	Property Let OnDocumentCompleteMacro(ByVal RHS As String)
	Attribute OnDocumentCompleteMacro.VB_MemberFlags = "40"
	Property Get OnNavigateErrorMacro() As String
	Property Let OnNavigateErrorMacro(ByVal RHS As String)
	Attribute OnNavigateErrorMacro.VB_MemberFlags = "40"
	Property Get OnUpdatedMacro() As String
	Property Let OnUpdatedMacro(ByVal RHS As String)
	Attribute OnUpdatedMacro.VB_MemberFlags = "40"
	Property Get TabStop() As Boolean
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabIndex() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get ControlType() As Byte
	Property Let ControlType(ByVal RHS As Byte)
	Property Get BorderThemeColorIndex() As Long
	Property Let BorderThemeColorIndex(ByVal RHS As Long)
	Property Get BorderTint() As Single
	Property Let BorderTint(ByVal RHS As Single)
	Property Get BorderShade() As Single
	Property Let BorderShade(ByVal RHS As Single)
	Property Get GridlineThemeColorIndex() As Long
	Property Let GridlineThemeColorIndex(ByVal RHS As Long)
	Property Get GridlineTint() As Single
	Property Let GridlineTint(ByVal RHS As Single)
	Property Get GridlineShade() As Single
	Property Let GridlineShade(ByVal RHS As Single)
	Property Get StatusBarText() As String
	Property Let StatusBarText(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get EventProcPrefix() As String
	Property Let EventProcPrefix(ByVal RHS As String)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Sub ExecuteJavascript(ByVal Script As String)
	Function RetrieveJavascriptValue(ByVal Expression As String) As String
	Sub Navigate(ByVal URL As String)
	Sub Refresh()
End Class
