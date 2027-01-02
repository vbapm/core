' Written by `vba declare`
Attribute VB_Name = "DAO"
Attribute Lib_Guid = "{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28}"
Attribute Lib_Version = "12.0"
Attribute Lib_Closed = True

Enum RecordsetTypeEnum
	dbOpenTable = 1
	dbOpenDynaset = 2
	dbOpenSnapshot = 4
	dbOpenForwardOnly = 8
	dbOpenDynamic = 16
End Enum

Enum EditModeEnum
	dbEditNone = 0
	dbEditInProgress = 1
	dbEditAdd = 2
End Enum

Enum RecordsetOptionEnum
	dbDenyWrite = 1
	dbDenyRead = 2
	dbReadOnly = 4
	dbAppendOnly = 8
	dbInconsistent = 16
	dbConsistent = 32
	dbSQLPassThrough = 64
	dbFailOnError = 128
	dbForwardOnly = 256
	dbSeeChanges = 512
	dbRunAsync = 1024
	dbExecDirect = 2048
End Enum

Enum LockTypeEnum
	dbPessimistic = 2
	dbOptimistic = 3
	dbOptimisticValue = 1
	dbOptimisticBatch = 5
End Enum

Enum UpdateCriteriaEnum
	dbCriteriaKey = 1
	dbCriteriaModValues = 2
	dbCriteriaAllCols = 4
	dbCriteriaTimestamp = 8
	dbCriteriaDeleteInsert = 16
	dbCriteriaUpdate = 32
End Enum

Enum FieldAttributeEnum
	dbFixedField = 1
	dbVariableField = 2
	dbAutoIncrField = 16
	dbUpdatableField = 32
	dbSystemField = 8192
	dbHyperlinkField = 32768
	dbDescending = 1
End Enum

Enum DataTypeEnum
	dbBoolean = 1
	dbByte = 2
	dbInteger = 3
	dbLong = 4
	dbCurrency = 5
	dbSingle = 6
	dbDouble = 7
	dbDate = 8
	dbBinary = 9
	dbText = 10
	dbLongBinary = 11
	dbMemo = 12
	dbGUID = 15
	dbBigInt = 16
	dbVarBinary = 17
	dbChar = 18
	dbNumeric = 19
	dbDecimal = 20
	dbFloat = 21
	dbTime = 22
	dbTimeStamp = 23
	dbDateTimeExtended = 26
	dbAttachment = 101
	dbComplexByte = 102
	dbComplexInteger = 103
	dbComplexLong = 104
	dbComplexSingle = 105
	dbComplexDouble = 106
	dbComplexGUID = 107
	dbComplexDecimal = 108
	dbComplexText = 109
End Enum

Enum RelationAttributeEnum
	dbRelationUnique = 1
	dbRelationDontEnforce = 2
	dbRelationInherited = 4
	dbRelationUpdateCascade = 256
	dbRelationDeleteCascade = 4096
	dbRelationLeft = 16777216
	dbRelationRight = 33554432
End Enum

Enum TableDefAttributeEnum
	dbAttachExclusive = 65536
	dbAttachSavePWD = 131072
	dbSystemObject = -2147483646
	dbAttachedTable = 1073741824
	dbAttachedODBC = 536870912
	dbHiddenObject = 1
End Enum

Enum QueryDefTypeEnum
	dbQSelect = 0
	dbQProcedure = 224
	dbQAction = 240
	dbQCrosstab = 16
	dbQDelete = 32
	dbQUpdate = 48
	dbQAppend = 64
	dbQMakeTable = 80
	dbQDDL = 96
	dbQSQLPassThrough = 112
	dbQSetOperation = 128
	dbQSPTBulk = 144
	dbQCompound = 160
End Enum

Enum QueryDefStateEnum
	dbQPrepare = 1
	dbQUnprepare = 2
End Enum

Enum DatabaseTypeEnum
	dbVersion10 = 1
	dbEncrypt = 2
	dbDecrypt = 4
	dbVersion11 = 8
	dbVersion20 = 16
	dbVersion30 = 32
	dbVersion40 = 64
	dbVersion120 = 128
	dbVersion140 = 256
	dbVersion150 = 512
	dbVersion167 = 1024
End Enum

Enum CollatingOrderEnum
	dbSortNeutral = 1024
	dbSortArabic = 1025
	dbSortCyrillic = 1049
	dbSortCzech = 1029
	dbSortDutch = 1043
	dbSortGeneral = 1033
	dbSortGreek = 1032
	dbSortHebrew = 1037
	dbSortHungarian = 1038
	dbSortIcelandic = 1039
	dbSortNorwdan = 1030
	dbSortPDXIntl = 1033
	dbSortPDXNor = 1030
	dbSortPDXSwe = 1053
	dbSortPolish = 1045
	dbSortSpanish = 1034
	dbSortSwedFin = 1053
	dbSortTurkish = 1055
	dbSortJapanese = 1041
	dbSortChineseSimplified = 2052
	dbSortChineseTraditional = 1028
	dbSortKorean = 1042
	dbSortThai = 1054
	dbSortSlovenian = 1060
	dbSortJapaneseRadicalStrokeCount = 263185
	dbSortHindi = 1081
	dbSortUndefined = -1
End Enum

Enum IdleEnum
	dbFreeLocks = 1
	dbRefreshCache = 8
End Enum

Enum PermissionEnum
	dbSecNoAccess = 0
	dbSecFullAccess = 1048575
	dbSecDelete = 65536
	dbSecReadSec = 131072
	dbSecWriteSec = 262144
	dbSecWriteOwner = 524288
	dbSecDBCreate = 1
	dbSecDBOpen = 2
	dbSecDBExclusive = 4
	dbSecDBAdmin = 8
	dbSecCreate = 1
	dbSecReadDef = 4
	dbSecWriteDef = 65548
	dbSecRetrieveData = 20
	dbSecInsertData = 32
	dbSecReplaceData = 64
	dbSecDeleteData = 128
End Enum

Enum SynchronizeTypeEnum
	dbRepExportChanges = 1
	dbRepImportChanges = 2
	dbRepImpExpChanges = 4
	dbRepSyncInternet = 16
End Enum

Enum ReplicaTypeEnum
	dbRepMakeReadOnly = 2
	dbRepMakePartial = 1
End Enum

Enum WorkspaceTypeEnum
	dbUseODBC = 1
	dbUseJet = 2
End Enum

Enum CursorDriverEnum
	dbUseDefaultCursor = -1
	dbUseODBCCursor = 1
	dbUseServerCursor = 2
	dbUseClientBatchCursor = 3
	dbUseNoCursor = 4
End Enum

Enum DriverPromptEnum
	dbDriverPrompt = 2
	dbDriverNoPrompt = 1
	dbDriverComplete = 0
	dbDriverCompleteRequired = 3
End Enum

Enum SetOptionEnum
	dbPageTimeout = 6
	dbLockRetry = 57
	dbMaxBufferSize = 8
	dbUserCommitSync = 58
	dbImplicitCommitSync = 59
	dbExclusiveAsyncDelay = 60
	dbSharedAsyncDelay = 61
	dbMaxLocksPerFile = 62
	dbLockDelay = 63
	dbRecycleLVs = 65
	dbFlushTransactionTimeout = 66
	dbPagesLockedToTableLock = 70
	dbPasswordEncryptionProvider = 80
	dbPasswordEncryptionAlgorithm = 81
	dbPasswordEncryptionKeyLength = 82
End Enum

Enum ParameterDirectionEnum
	dbParamInput = 1
	dbParamOutput = 2
	dbParamInputOutput = 3
	dbParamReturnValue = 4
End Enum

Enum UpdateTypeEnum
	dbUpdateBatch = 4
	dbUpdateRegular = 1
	dbUpdateCurrentRecord = 2
End Enum

Enum RecordStatusEnum
	dbRecordUnmodified = 0
	dbRecordModified = 1
	dbRecordNew = 2
	dbRecordDeleted = 3
	dbRecordDBDeleted = 4
End Enum

Enum CommitTransOptionsEnum
	dbForceOSFlush = 1
End Enum

Enum [_DAOSuppHelp]
	LogMessages = 0
	KeepLocal = 0
	Replicable = 0
	ReplicableBool = 0
	V1xNullBehavior = 0
End Enum

Module LanguageConstants
	Const dbLangArabic As String = ";LANGID=0x0401;CP=1256;COUNTRY=0"
	Const dbLangCzech As String = ";LANGID=0x0405;CP=1250;COUNTRY=0"
	Const dbLangDutch As String = ";LANGID=0x0413;CP=1252;COUNTRY=0"
	Const dbLangGeneral As String = ";LANGID=0x0409;CP=1252;COUNTRY=0"
	Const dbLangGreek As String = ";LANGID=0x0408;CP=1253;COUNTRY=0"
	Const dbLangHebrew As String = ";LANGID=0x040D;CP=1255;COUNTRY=0"
	Const dbLangHungarian As String = ";LANGID=0x040E;CP=1250;COUNTRY=0"
	Const dbLangIcelandic As String = ";LANGID=0x040F;CP=1252;COUNTRY=0"
	Const dbLangNordic As String = ";LANGID=0x041D;CP=1252;COUNTRY=0"
	Const dbLangNorwDan As String = ";LANGID=0x0406;CP=1252;COUNTRY=0"
	Const dbLangPolish As String = ";LANGID=0x0415;CP=1250;COUNTRY=0"
	Const dbLangCyrillic As String = ";LANGID=0x0419;CP=1251;COUNTRY=0"
	Const dbLangSpanish As String = ";LANGID=0x040A;CP=1252;COUNTRY=0"
	Const dbLangSwedFin As String = ";LANGID=0x041D;CP=1252;COUNTRY=0"
	Const dbLangTurkish As String = ";LANGID=0x041F;CP=1254;COUNTRY=0"
	Const dbLangJapanese As String = ";LANGID=0x0411;CP=932;COUNTRY=0"
	Const dbLangChineseSimplified As String = ";LANGID=0x0804;CP=936;COUNTRY=0"
	Const dbLangChineseTraditional As String = ";LANGID=0x0404;CP=950;COUNTRY=0"
	Const dbLangKorean As String = ";LANGID=0x0412;CP=949;COUNTRY=0"
	Const dbLangThai As String = ";LANGID=0x041E;CP=874;COUNTRY=0"
	Const dbLangSlovenian As String = ";LANGID=0x0424;CP=1250;COUNTRY=0"
	Const dbLangJapaneseRadicalStrokeCount As String = ";LANGID=0x00040411;CP=65001;COUNTRY=0"
	Const dbLangHindi As String = ";LANGID=0x00000439;CP=65001;COUNTRY=0"
End Module

Class [_DAO]
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
End Class

Class Properties
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As Property
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class [_DynaCollection]
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
End Class

Class [_Collection]
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
End Class

Class Property
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Type() As Integer
	Property Let Type(ByVal RHS As Integer)
	Property Get Inherited() As Boolean
End Class

Alias [_DBEngine] As DBEngine

Class Workspaces
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As Workspace
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Workspace
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get UserName() As String
	Attribute UserName.VB_MemberFlags = "40"
	Property Let [_30_UserName](ByVal RHS As String)
	Attribute [_30_UserName].VB_MemberFlags = "1"
	Property Let [_30_Password](ByVal RHS As String)
	Attribute [_30_Password].VB_MemberFlags = "1"
	Property Get IsolateODBCTrans() As Integer
	Property Let IsolateODBCTrans(ByVal RHS As Integer)
	Property Get Databases() As Databases
	Attribute Databases.VB_UserMemId = 0
	Property Get Users() As Users
	Attribute Users.VB_MemberFlags = "40"
	Property Get Groups() As Groups
	Attribute Groups.VB_MemberFlags = "40"
	Sub BeginTrans()
	Sub CommitTrans(Optional ByVal Options As Long)
	Sub Close()
	Sub Rollback()
	Function OpenDatabase(ByVal Name As String, Optional ByVal Options As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Connect As Variant) As Database
	Function CreateDatabase(ByVal Name As String, ByVal Connect As String, Optional ByVal Option As Variant) As Database
	Function CreateUser(Optional ByVal Name As Variant, Optional ByVal PID As Variant, Optional ByVal Password As Variant) As User
	Attribute CreateUser.VB_MemberFlags = "40"
	Function CreateGroup(Optional ByVal Name As Variant, Optional ByVal PID As Variant) As Group
	Attribute CreateGroup.VB_MemberFlags = "40"
	Function OpenConnection(ByVal Name As String, Optional ByVal Options As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Connect As Variant) As Connection
	Property Get LoginTimeout() As Long
	Property Let LoginTimeout(ByVal RHS As Long)
	Property Get DefaultCursorDriver() As Long
	Property Let DefaultCursorDriver(ByVal RHS As Long)
	Property Get hEnv() As Long
	Attribute hEnv.VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Get Connections() As Connections
End Class

Class Databases
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Property Get Item(ByVal Item As Variant) As Database
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Database
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get CollatingOrder() As Long
	Property Get Connect() As String
	Property Get Name() As String
	Property Get QueryTimeout() As Integer
	Property Let QueryTimeout(ByVal RHS As Integer)
	Property Get Transactions() As Boolean
	Property Get Updatable() As Boolean
	Property Get Version() As String
	Property Get RecordsAffected() As Long
	Property Get TableDefs() As TableDefs
	Attribute TableDefs.VB_UserMemId = 0
	Property Get QueryDefs() As QueryDefs
	Property Get Relations() As Relations
	Property Get Containers() As Containers
	Property Get Recordsets() As Recordsets
	Sub Close()
	Sub Execute(ByVal Query As String, Optional ByVal Options As Variant)
	Function [_30_OpenRecordset](ByVal Name As String, Optional ByVal Type As Variant, Optional ByVal Options As Variant) As Recordset
	Attribute [_30_OpenRecordset].VB_MemberFlags = "1"
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
	Function CreateRelation(Optional ByVal Name As Variant, Optional ByVal Table As Variant, Optional ByVal ForeignTable As Variant, Optional ByVal Attributes As Variant) As Relation
	Function CreateTableDef(Optional ByVal Name As Variant, Optional ByVal Attributes As Variant, Optional ByVal SourceTableName As Variant, Optional ByVal Connect As Variant) As TableDef
	Sub BeginTrans()
	Attribute BeginTrans.VB_MemberFlags = "1"
	Sub CommitTrans(Optional ByVal Options As Long)
	Attribute CommitTrans.VB_MemberFlags = "1"
	Sub Rollback()
	Attribute Rollback.VB_MemberFlags = "1"
	Function CreateDynaset(ByVal Name As String, Optional ByVal Options As Variant, Optional ByVal Inconsistent As Variant) As Recordset
	Attribute CreateDynaset.VB_MemberFlags = "1"
	Function CreateQueryDef(Optional ByVal Name As Variant, Optional ByVal SQLText As Variant) As QueryDef
	Function CreateSnapshot(ByVal Source As String, Optional ByVal Options As Variant) As Recordset
	Attribute CreateSnapshot.VB_MemberFlags = "1"
	Sub DeleteQueryDef(ByVal Name As String)
	Attribute DeleteQueryDef.VB_MemberFlags = "1"
	Function ExecuteSQL(ByVal SQL As String) As Long
	Attribute ExecuteSQL.VB_MemberFlags = "1"
	Function ListFields(ByVal Name As String) As Recordset
	Attribute ListFields.VB_MemberFlags = "1"
	Function ListTables() As Recordset
	Attribute ListTables.VB_MemberFlags = "1"
	Function OpenQueryDef(ByVal Name As String) As QueryDef
	Attribute OpenQueryDef.VB_MemberFlags = "1"
	Function OpenTable(ByVal Name As String, Optional ByVal Options As Variant) As Recordset
	Attribute OpenTable.VB_MemberFlags = "1"
	Property Get ReplicaID() As String
	Property Get DesignMasterID() As String
	Property Let DesignMasterID(ByVal RHS As String)
	Sub Synchronize(ByVal DbPathName As String, Optional ByVal ExchangeType As Variant)
	Sub MakeReplica(ByVal PathName As String, ByVal Description As String, Optional ByVal Options As Variant)
	Property Let Connect(ByVal RHS As String)
	Sub NewPassword(ByVal bstrOld As String, ByVal bstrNew As String)
	Function OpenRecordset(ByVal Name As String, Optional ByVal Type As Variant, Optional ByVal Options As Variant, Optional ByVal LockEdit As Variant) As Recordset
	Property Get Connection() As Connection
	Sub PopulatePartial(ByVal DbPathName As String)
End Class

Class TableDefs
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As TableDef
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class TableDef
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Attributes() As Long
	Property Let Attributes(ByVal RHS As Long)
	Property Get Connect() As String
	Property Let Connect(ByVal RHS As String)
	Property Get DateCreated() As Variant
	Property Get LastUpdated() As Variant
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get SourceTableName() As String
	Property Let SourceTableName(ByVal RHS As String)
	Property Get Updatable() As Boolean
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get RecordCount() As Long
	Property Get Fields() As Fields
	Attribute Fields.VB_UserMemId = 0
	Property Get Indexes() As Indexes
	Function OpenRecordset(Optional ByVal Type As Variant, Optional ByVal Options As Variant) As Recordset
	Sub RefreshLink()
	Function CreateField(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Size As Variant) As Field
	Function CreateIndex(Optional ByVal Name As Variant) As Index
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
	Property Get ConflictTable() As String
	Property Get ReplicaFilter() As Variant
	Property Let ReplicaFilter(ByVal RHS As Variant)
End Class

Alias [_TableDef] As TableDef

Class Fields
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As Field
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Field
	Attribute VB_Creatable = True
	Property Get Properties() As Properties
	Property Get CollatingOrder() As Long
	Property Get Type() As Integer
	Property Let Type(ByVal RHS As Integer)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Size() As Long
	Property Let Size(ByVal RHS As Long)
	Property Get SourceField() As String
	Property Get SourceTable() As String
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Attributes() As Long
	Property Let Attributes(ByVal RHS As Long)
	Property Get OrdinalPosition() As Integer
	Property Let OrdinalPosition(ByVal RHS As Integer)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get ValidateOnSet() As Boolean
	Property Let ValidateOnSet(ByVal RHS As Boolean)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get DefaultValue() As Variant
	Property Let DefaultValue(ByVal RHS As Variant)
	Property Get Required() As Boolean
	Property Let Required(ByVal RHS As Boolean)
	Property Get AllowZeroLength() As Boolean
	Property Let AllowZeroLength(ByVal RHS As Boolean)
	Property Get DataUpdatable() As Boolean
	Property Get ForeignName() As String
	Property Let ForeignName(ByVal RHS As String)
	Sub AppendChunk(ByVal Val As Variant)
	Function GetChunk(ByVal Offset As Long, ByVal Bytes As Long) As Variant
	Function [_30_FieldSize]() As Long
	Attribute [_30_FieldSize].VB_MemberFlags = "1"
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
	Property Get CollectionIndex() As Integer
	Attribute CollectionIndex.VB_MemberFlags = "40"
	Property Get OriginalValue() As Variant
	Property Get VisibleValue() As Variant
	Property Get FieldSize() As Long
End Class

Alias [_Field] As Field

Class Indexes
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As Index
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Index
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Foreign() As Boolean
	Property Get Unique() As Boolean
	Property Let Unique(ByVal RHS As Boolean)
	Property Get Clustered() As Boolean
	Property Let Clustered(ByVal RHS As Boolean)
	Property Get Required() As Boolean
	Property Let Required(ByVal RHS As Boolean)
	Property Get IgnoreNulls() As Boolean
	Property Let IgnoreNulls(ByVal RHS As Boolean)
	Property Get Primary() As Boolean
	Property Let Primary(ByVal RHS As Boolean)
	Property Get DistinctCount() As Long
	Property Get Fields() As Variant
	Property Let Fields(ByVal RHS As Variant)
	Function CreateField(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Size As Variant) As Field
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
End Class

Alias [_Index] As Index

Class Recordset
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get BOF() As Boolean
	Property Get Bookmark() As Byte()
	Property Let Bookmark(ByRef RHS() As Byte)
	Property Get Bookmarkable() As Boolean
	Property Get DateCreated() As Variant
	Property Get EOF() As Boolean
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get Index() As String
	Property Let Index(ByVal RHS As String)
	Property Get LastModified() As Byte()
	Property Get LastUpdated() As Variant
	Property Get LockEdits() As Boolean
	Property Let LockEdits(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Get NoMatch() As Boolean
	Property Get Sort() As String
	Property Let Sort(ByVal RHS As String)
	Property Get Transactions() As Boolean
	Property Get Type() As Integer
	Property Get RecordCount() As Long
	Property Get Updatable() As Boolean
	Property Get Restartable() As Boolean
	Property Get ValidationText() As String
	Property Get ValidationRule() As String
	Property Get CacheStart() As Byte()
	Property Let CacheStart(ByRef RHS() As Byte)
	Property Get CacheSize() As Long
	Property Let CacheSize(ByVal RHS As Long)
	Property Get PercentPosition() As Single
	Property Let PercentPosition(ByVal RHS As Single)
	Property Get AbsolutePosition() As Long
	Property Let AbsolutePosition(ByVal RHS As Long)
	Property Get EditMode() As Integer
	Property Get ODBCFetchCount() As Long
	Attribute ODBCFetchCount.VB_MemberFlags = "40"
	Property Get ODBCFetchDelay() As Long
	Attribute ODBCFetchDelay.VB_MemberFlags = "40"
	Property Get Parent() As Database
	Attribute Parent.VB_MemberFlags = "40"
	Property Get Fields() As Fields
	Attribute Fields.VB_UserMemId = 0
	Property Get Indexes() As Indexes
	Attribute Indexes.VB_MemberFlags = "1"
	Sub [_30_CancelUpdate]()
	Attribute [_30_CancelUpdate].VB_MemberFlags = "1"
	Sub AddNew()
	Sub Close()
	Function OpenRecordset(Optional ByVal Type As Variant, Optional ByVal Options As Variant) As Recordset
	Sub Delete()
	Sub Edit()
	Sub FindFirst(ByVal Criteria As String)
	Sub FindLast(ByVal Criteria As String)
	Sub FindNext(ByVal Criteria As String)
	Sub FindPrevious(ByVal Criteria As String)
	Sub MoveFirst()
	Sub [_30_MoveLast]()
	Attribute [_30_MoveLast].VB_MemberFlags = "1"
	Sub MoveNext()
	Sub MovePrevious()
	Sub Seek(ByVal Comparison As String, ByVal Key1 As Variant, Optional ByVal Key2 As Variant, Optional ByVal Key3 As Variant, Optional ByVal Key4 As Variant, Optional ByVal Key5 As Variant, Optional ByVal Key6 As Variant, Optional ByVal Key7 As Variant, Optional ByVal Key8 As Variant, Optional ByVal Key9 As Variant, Optional ByVal Key10 As Variant, Optional ByVal Key11 As Variant, Optional ByVal Key12 As Variant, Optional ByVal Key13 As Variant)
	Sub [_30_Update]()
	Attribute [_30_Update].VB_MemberFlags = "1"
	Function Clone() As Recordset
	Sub Requery(Optional ByVal NewQueryDef As Variant)
	Sub Move(ByVal Rows As Long, Optional ByVal StartBookmark As Variant)
	Sub FillCache(Optional ByVal Rows As Variant, Optional ByVal StartBookmark As Variant)
	Function CreateDynaset(Optional ByVal Options As Variant, Optional ByVal Inconsistent As Variant) As Recordset
	Attribute CreateDynaset.VB_MemberFlags = "1"
	Function CreateSnapshot(Optional ByVal Options As Variant) As Recordset
	Attribute CreateSnapshot.VB_MemberFlags = "1"
	Function CopyQueryDef() As QueryDef
	Function ListFields() As Recordset
	Attribute ListFields.VB_MemberFlags = "1"
	Function ListIndexes() As Recordset
	Attribute ListIndexes.VB_MemberFlags = "1"
	Function GetRows(Optional ByVal NumRows As Variant) As Variant
	Property Get Collect(ByVal Item As Variant) As Variant
	Property Let Collect(ByVal Item As Variant, ByVal RHS As Variant)
	Attribute Collect.VB_MemberFlags = "40"
	Sub Cancel()
	Function NextRecordset() As Boolean
	Property Get hStmt() As Long
	Attribute hStmt.VB_MemberFlags = "40"
	Property Get StillExecuting() As Boolean
	Property Get BatchSize() As Long
	Property Let BatchSize(ByVal RHS As Long)
	Property Get BatchCollisionCount() As Long
	Property Get BatchCollisions() As Variant
	Property Get Connection() As Connection
	Property Set Connection(ByVal RHS As Connection)
	Property Get RecordStatus() As Integer
	Property Get UpdateOptions() As Long
	Property Let UpdateOptions(ByVal RHS As Long)
	Sub CancelUpdate(Optional ByVal UpdateType As Long)
	Sub Update(Optional ByVal UpdateType As Long, Optional ByVal Force As Boolean)
	Sub MoveLast(Optional ByVal Options As Long)
End Class

Class QueryDef
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get DateCreated() As Variant
	Property Get LastUpdated() As Variant
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get ODBCTimeout() As Integer
	Property Let ODBCTimeout(ByVal RHS As Integer)
	Property Get Type() As Integer
	Property Get SQL() As String
	Property Let SQL(ByVal RHS As String)
	Property Get Updatable() As Boolean
	Property Get Connect() As String
	Property Let Connect(ByVal RHS As String)
	Property Get ReturnsRecords() As Boolean
	Property Let ReturnsRecords(ByVal RHS As Boolean)
	Property Get RecordsAffected() As Long
	Property Get Fields() As Fields
	Property Get Parameters() As Parameters
	Attribute Parameters.VB_UserMemId = 0
	Sub Close()
	Function [_30_OpenRecordset](Optional ByVal Type As Variant, Optional ByVal Options As Variant) As Recordset
	Attribute [_30_OpenRecordset].VB_MemberFlags = "1"
	Function [_30__OpenRecordset](Optional ByVal Type As Variant, Optional ByVal Options As Variant) As Recordset
	Attribute [_30__OpenRecordset].VB_MemberFlags = "1"
	Function [_Copy]() As QueryDef
	Attribute [_Copy].VB_MemberFlags = "1"
	Sub Execute(Optional ByVal Options As Variant)
	Sub Compare(ByVal pQdef As QueryDef, ByRef lps As Integer)
	Attribute Compare.VB_MemberFlags = "1"
	Function CreateDynaset(Optional ByVal Options As Variant, Optional ByVal Inconsistent As Variant) As Recordset
	Attribute CreateDynaset.VB_MemberFlags = "1"
	Function CreateSnapshot(Optional ByVal Options As Variant) As Recordset
	Attribute CreateSnapshot.VB_MemberFlags = "1"
	Function ListParameters() As Recordset
	Attribute ListParameters.VB_MemberFlags = "1"
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
	Function OpenRecordset(Optional ByVal Type As Variant, Optional ByVal Options As Variant, Optional ByVal LockEdit As Variant) As Recordset
	Function [_OpenRecordset](Optional ByVal Type As Variant, Optional ByVal Options As Variant, Optional ByVal LockEdit As Variant) As Recordset
	Attribute [_OpenRecordset].VB_MemberFlags = "1"
	Sub Cancel()
	Property Get hStmt() As Long
	Attribute hStmt.VB_MemberFlags = "40"
	Property Get MaxRecords() As Long
	Property Let MaxRecords(ByVal RHS As Long)
	Property Get StillExecuting() As Boolean
	Property Get CacheSize() As Long
	Property Let CacheSize(ByVal RHS As Long)
	Property Get Prepare() As Variant
	Property Let Prepare(ByVal RHS As Variant)
End Class

Alias [_QueryDef] As QueryDef

Class Parameters
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Property Get Item(ByVal Item As Variant) As Parameter
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Parameter
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Type() As Integer
	Property Let Type(ByVal RHS As Integer)
	Property Get Direction() As Integer
	Property Let Direction(ByVal RHS As Integer)
End Class

Class Connection
	Attribute Lib_Closed = True
	Property Get Name() As String
	Property Get Connect() As String
	Property Get Database() As Database
	Property Get hDbc() As Long
	Attribute hDbc.VB_MemberFlags = "40"
	Property Get QueryTimeout() As Integer
	Property Let QueryTimeout(ByVal RHS As Integer)
	Property Get Transactions() As Boolean
	Property Get RecordsAffected() As Long
	Property Get StillExecuting() As Boolean
	Property Get Updatable() As Boolean
	Property Get QueryDefs() As QueryDefs
	Attribute QueryDefs.VB_UserMemId = 0
	Property Get Recordsets() As Recordsets
	Sub Cancel()
	Sub Close()
	Function CreateQueryDef(Optional ByVal Name As Variant, Optional ByVal SQLText As Variant) As QueryDef
	Sub Execute(ByVal Query As String, Optional ByVal Options As Variant)
	Function OpenRecordset(ByVal Name As String, Optional ByVal Type As Variant, Optional ByVal Options As Variant, Optional ByVal LockEdit As Variant) As Recordset
End Class

Class QueryDefs
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As QueryDef
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Recordsets
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Property Get Item(ByVal Item As Variant) As Recordset
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Relations
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As Relation
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Relation
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Table() As String
	Property Let Table(ByVal RHS As String)
	Property Get ForeignTable() As String
	Property Let ForeignTable(ByVal RHS As String)
	Property Get Attributes() As Long
	Property Let Attributes(ByVal RHS As Long)
	Property Get Fields() As Fields
	Attribute Fields.VB_UserMemId = 0
	Function CreateField(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Size As Variant) As Field
	Property Get PartialReplica() As Boolean
	Property Let PartialReplica(ByVal RHS As Boolean)
End Class

Alias [_Relation] As Relation

Class Containers
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Property Get Item(ByVal Item As Variant) As Container
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Container
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Get Owner() As String
	Property Let Owner(ByVal RHS As String)
	Attribute Owner.VB_MemberFlags = "40"
	Property Get UserName() As String
	Property Let UserName(ByVal RHS As String)
	Attribute UserName.VB_MemberFlags = "40"
	Property Get Permissions() As Long
	Property Let Permissions(ByVal RHS As Long)
	Attribute Permissions.VB_MemberFlags = "40"
	Property Get Inherit() As Boolean
	Property Let Inherit(ByVal RHS As Boolean)
	Attribute Inherit.VB_MemberFlags = "40"
	Property Get Documents() As Documents
	Attribute Documents.VB_UserMemId = 0
	Property Get AllPermissions() As Long
	Attribute AllPermissions.VB_MemberFlags = "40"
End Class

Class Documents
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Property Get Item(ByVal Item As Variant) As Document
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Document
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Get Owner() As String
	Property Let Owner(ByVal RHS As String)
	Attribute Owner.VB_MemberFlags = "40"
	Property Get Container() As String
	Property Get UserName() As String
	Property Let UserName(ByVal RHS As String)
	Attribute UserName.VB_MemberFlags = "40"
	Property Get Permissions() As Long
	Property Let Permissions(ByVal RHS As Long)
	Attribute Permissions.VB_MemberFlags = "40"
	Property Get DateCreated() As Variant
	Property Get LastUpdated() As Variant
	Property Get AllPermissions() As Long
	Attribute AllPermissions.VB_MemberFlags = "40"
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
End Class

Class Users
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As User
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class User
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Let PID(ByVal RHS As String)
	Property Let Password(ByVal RHS As String)
	Property Get Groups() As Groups
	Attribute Groups.VB_UserMemId = 0
	Sub NewPassword(ByVal bstrOld As String, ByVal bstrNew As String)
	Function CreateGroup(Optional ByVal Name As Variant, Optional ByVal PID As Variant) As Group
End Class

Alias [_User] As User

Class Groups
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(ByVal Item As Variant) As Group
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Group
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Let PID(ByVal RHS As String)
	Property Get Users() As Users
	Attribute Users.VB_UserMemId = 0
	Function CreateUser(Optional ByVal Name As Variant, Optional ByVal PID As Variant, Optional ByVal Password As Variant) As User
	Attribute CreateUser.VB_MemberFlags = "40"
End Class

Alias [_Group] As Group

Class Connections
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Property Get Item(ByVal Item As Variant) As Connection
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Errors
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Property Get Item(ByVal Item As Variant) As Error
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class Error
	Attribute Lib_Closed = True
	Property Get Number() As Long
	Property Get Source() As String
	Property Get Description() As String
	Attribute Description.VB_UserMemId = 0
	Property Get HelpFile() As String
	Attribute HelpFile.VB_MemberFlags = "40"
	Property Get HelpContext() As Long
	Attribute HelpContext.VB_MemberFlags = "40"
End Class

Class ComplexType
	Attribute Lib_Closed = True
	Property Get Fields() As Fields
	Attribute Fields.VB_UserMemId = 0
End Class

Class DBEngine
	Attribute VB_Creatable = True
	Attribute VB_PredeclaredId = True
	Attribute VB_GlobalNameSpace = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Version() As String
	Property Get IniPath() As String
	Property Let IniPath(ByVal RHS As String)
	Property Let DefaultUser(ByVal RHS As String)
	Property Let DefaultPassword(ByVal RHS As String)
	Property Get LoginTimeout() As Integer
	Property Let LoginTimeout(ByVal RHS As Integer)
	Property Get Workspaces() As Workspaces
	Attribute Workspaces.VB_UserMemId = 0
	Property Get Errors() As Errors
	Sub Idle(Optional ByVal Action As Variant)
	Sub CompactDatabase(ByVal SrcName As String, ByVal DstName As String, Optional ByVal DstLocale As Variant, Optional ByVal Options As Variant, Optional ByVal SrcLocale As Variant)
	Sub RepairDatabase(ByVal Name As String)
	Attribute RepairDatabase.VB_MemberFlags = "40"
	Sub RegisterDatabase(ByVal Dsn As String, ByVal Driver As String, ByVal Silent As Boolean, ByVal Attributes As String)
	Function [_30_CreateWorkspace](ByVal Name As String, ByVal UserName As String, ByVal Password As String) As Workspace
	Attribute [_30_CreateWorkspace].VB_MemberFlags = "1"
	Function OpenDatabase(ByVal Name As String, Optional ByVal Options As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Connect As Variant) As Database
	Function CreateDatabase(ByVal Name As String, ByVal Locale As String, Optional ByVal Option As Variant) As Database
	Sub FreeLocks()
	Attribute FreeLocks.VB_MemberFlags = "1"
	Sub BeginTrans()
	Sub CommitTrans(Optional ByVal Option As Long)
	Sub Rollback()
	Sub SetDefaultWorkspace(ByVal Name As String, ByVal Password As String)
	Attribute SetDefaultWorkspace.VB_MemberFlags = "1"
	Sub SetDataAccessOption(ByVal Option As Integer, ByVal Value As Variant)
	Attribute SetDataAccessOption.VB_MemberFlags = "1"
	Function ISAMStats(ByVal StatNum As Long, Optional ByVal Reset As Variant) As Long
	Attribute ISAMStats.VB_MemberFlags = "40"
	Property Get SystemDB() As String
	Property Let SystemDB(ByVal RHS As String)
	Attribute SystemDB.VB_MemberFlags = "40"
	Function CreateWorkspace(ByVal Name As String, ByVal UserName As String, ByVal Password As String, Optional ByVal UseType As Variant) As Workspace
	Function OpenConnection(ByVal Name As String, Optional ByVal Options As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Connect As Variant) As Connection
	Property Get DefaultType() As Long
	Property Let DefaultType(ByVal RHS As Long)
	Sub SetOption(ByVal Option As Long, ByVal Value As Variant)
End Class

Class PrivDBEngine
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Properties() As Properties
	Property Get Version() As String
	Property Get IniPath() As String
	Property Let IniPath(ByVal RHS As String)
	Property Let DefaultUser(ByVal RHS As String)
	Property Let DefaultPassword(ByVal RHS As String)
	Property Get LoginTimeout() As Integer
	Property Let LoginTimeout(ByVal RHS As Integer)
	Property Get Workspaces() As Workspaces
	Attribute Workspaces.VB_UserMemId = 0
	Property Get Errors() As Errors
	Sub Idle(Optional ByVal Action As Variant)
	Sub CompactDatabase(ByVal SrcName As String, ByVal DstName As String, Optional ByVal DstLocale As Variant, Optional ByVal Options As Variant, Optional ByVal SrcLocale As Variant)
	Sub RepairDatabase(ByVal Name As String)
	Attribute RepairDatabase.VB_MemberFlags = "40"
	Sub RegisterDatabase(ByVal Dsn As String, ByVal Driver As String, ByVal Silent As Boolean, ByVal Attributes As String)
	Function [_30_CreateWorkspace](ByVal Name As String, ByVal UserName As String, ByVal Password As String) As Workspace
	Attribute [_30_CreateWorkspace].VB_MemberFlags = "1"
	Function OpenDatabase(ByVal Name As String, Optional ByVal Options As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Connect As Variant) As Database
	Function CreateDatabase(ByVal Name As String, ByVal Locale As String, Optional ByVal Option As Variant) As Database
	Sub FreeLocks()
	Attribute FreeLocks.VB_MemberFlags = "1"
	Sub BeginTrans()
	Sub CommitTrans(Optional ByVal Option As Long)
	Sub Rollback()
	Sub SetDefaultWorkspace(ByVal Name As String, ByVal Password As String)
	Attribute SetDefaultWorkspace.VB_MemberFlags = "1"
	Sub SetDataAccessOption(ByVal Option As Integer, ByVal Value As Variant)
	Attribute SetDataAccessOption.VB_MemberFlags = "1"
	Function ISAMStats(ByVal StatNum As Long, Optional ByVal Reset As Variant) As Long
	Attribute ISAMStats.VB_MemberFlags = "40"
	Property Get SystemDB() As String
	Property Let SystemDB(ByVal RHS As String)
	Attribute SystemDB.VB_MemberFlags = "40"
	Function CreateWorkspace(ByVal Name As String, ByVal UserName As String, ByVal Password As String, Optional ByVal UseType As Variant) As Workspace
	Function OpenConnection(ByVal Name As String, Optional ByVal Options As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Connect As Variant) As Connection
	Property Get DefaultType() As Long
	Property Let DefaultType(ByVal RHS As Long)
	Sub SetOption(ByVal Option As Long, ByVal Value As Variant)
End Class

Class IndexFields
	Attribute Lib_Closed = True
	Property Get Count() As Integer
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Refresh()
	Sub Append(ByVal Object As Object)
	Sub Delete(ByVal Name As String)
	Property Get Item(Optional ByVal Item As Variant) As Variant
	Attribute Item.VB_UserMemId = 0
End Class

Class Recordset2
	Property Get Properties() As Properties
	Property Get BOF() As Boolean
	Property Get Bookmark() As Byte()
	Property Let Bookmark(ByRef RHS() As Byte)
	Property Get Bookmarkable() As Boolean
	Property Get DateCreated() As Variant
	Property Get EOF() As Boolean
	Property Get Filter() As String
	Property Let Filter(ByVal RHS As String)
	Property Get Index() As String
	Property Let Index(ByVal RHS As String)
	Property Get LastModified() As Byte()
	Property Get LastUpdated() As Variant
	Property Get LockEdits() As Boolean
	Property Let LockEdits(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Get NoMatch() As Boolean
	Property Get Sort() As String
	Property Let Sort(ByVal RHS As String)
	Property Get Transactions() As Boolean
	Property Get Type() As Integer
	Property Get RecordCount() As Long
	Property Get Updatable() As Boolean
	Property Get Restartable() As Boolean
	Property Get ValidationText() As String
	Property Get ValidationRule() As String
	Property Get CacheStart() As Byte()
	Property Let CacheStart(ByRef RHS() As Byte)
	Property Get CacheSize() As Long
	Property Let CacheSize(ByVal RHS As Long)
	Property Get PercentPosition() As Single
	Property Let PercentPosition(ByVal RHS As Single)
	Property Get AbsolutePosition() As Long
	Property Let AbsolutePosition(ByVal RHS As Long)
	Property Get EditMode() As Integer
	Property Get ODBCFetchCount() As Long
	Attribute ODBCFetchCount.VB_MemberFlags = "40"
	Property Get ODBCFetchDelay() As Long
	Attribute ODBCFetchDelay.VB_MemberFlags = "40"
	Property Get Parent() As Database
	Attribute Parent.VB_MemberFlags = "40"
	Property Get Fields() As Fields
	Attribute Fields.VB_UserMemId = 0
	Property Get Indexes() As Indexes
	Attribute Indexes.VB_MemberFlags = "1"
	Sub [_30_CancelUpdate]()
	Attribute [_30_CancelUpdate].VB_MemberFlags = "1"
	Sub AddNew()
	Sub Close()
	Function OpenRecordset(Optional ByVal Type As Variant, Optional ByVal Options As Variant) As Recordset
	Sub Delete()
	Sub Edit()
	Sub FindFirst(ByVal Criteria As String)
	Sub FindLast(ByVal Criteria As String)
	Sub FindNext(ByVal Criteria As String)
	Sub FindPrevious(ByVal Criteria As String)
	Sub MoveFirst()
	Sub [_30_MoveLast]()
	Attribute [_30_MoveLast].VB_MemberFlags = "1"
	Sub MoveNext()
	Sub MovePrevious()
	Sub Seek(ByVal Comparison As String, ByVal Key1 As Variant, Optional ByVal Key2 As Variant, Optional ByVal Key3 As Variant, Optional ByVal Key4 As Variant, Optional ByVal Key5 As Variant, Optional ByVal Key6 As Variant, Optional ByVal Key7 As Variant, Optional ByVal Key8 As Variant, Optional ByVal Key9 As Variant, Optional ByVal Key10 As Variant, Optional ByVal Key11 As Variant, Optional ByVal Key12 As Variant, Optional ByVal Key13 As Variant)
	Sub [_30_Update]()
	Attribute [_30_Update].VB_MemberFlags = "1"
	Function Clone() As Recordset
	Sub Requery(Optional ByVal NewQueryDef As Variant)
	Sub Move(ByVal Rows As Long, Optional ByVal StartBookmark As Variant)
	Sub FillCache(Optional ByVal Rows As Variant, Optional ByVal StartBookmark As Variant)
	Function CreateDynaset(Optional ByVal Options As Variant, Optional ByVal Inconsistent As Variant) As Recordset
	Attribute CreateDynaset.VB_MemberFlags = "1"
	Function CreateSnapshot(Optional ByVal Options As Variant) As Recordset
	Attribute CreateSnapshot.VB_MemberFlags = "1"
	Function CopyQueryDef() As QueryDef
	Function ListFields() As Recordset
	Attribute ListFields.VB_MemberFlags = "1"
	Function ListIndexes() As Recordset
	Attribute ListIndexes.VB_MemberFlags = "1"
	Function GetRows(Optional ByVal NumRows As Variant) As Variant
	Property Get Collect(ByVal Item As Variant) As Variant
	Property Let Collect(ByVal Item As Variant, ByVal RHS As Variant)
	Attribute Collect.VB_MemberFlags = "40"
	Sub Cancel()
	Function NextRecordset() As Boolean
	Property Get hStmt() As Long
	Attribute hStmt.VB_MemberFlags = "40"
	Property Get StillExecuting() As Boolean
	Property Get BatchSize() As Long
	Property Let BatchSize(ByVal RHS As Long)
	Property Get BatchCollisionCount() As Long
	Property Get BatchCollisions() As Variant
	Property Get Connection() As Connection
	Property Set Connection(ByVal RHS As Connection)
	Property Get RecordStatus() As Integer
	Property Get UpdateOptions() As Long
	Property Let UpdateOptions(ByVal RHS As Long)
	Sub CancelUpdate(Optional ByVal UpdateType As Long)
	Sub Update(Optional ByVal UpdateType As Long, Optional ByVal Force As Boolean)
	Sub MoveLast(Optional ByVal Options As Long)
	Property Get ParentRecordset() As Recordset
End Class

Class Field2
	Property Get Properties() As Properties
	Property Get CollatingOrder() As Long
	Property Get Type() As Integer
	Property Let Type(ByVal RHS As Integer)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Size() As Long
	Property Let Size(ByVal RHS As Long)
	Property Get SourceField() As String
	Property Get SourceTable() As String
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Attributes() As Long
	Property Let Attributes(ByVal RHS As Long)
	Property Get OrdinalPosition() As Integer
	Property Let OrdinalPosition(ByVal RHS As Integer)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get ValidateOnSet() As Boolean
	Property Let ValidateOnSet(ByVal RHS As Boolean)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get DefaultValue() As Variant
	Property Let DefaultValue(ByVal RHS As Variant)
	Property Get Required() As Boolean
	Property Let Required(ByVal RHS As Boolean)
	Property Get AllowZeroLength() As Boolean
	Property Let AllowZeroLength(ByVal RHS As Boolean)
	Property Get DataUpdatable() As Boolean
	Property Get ForeignName() As String
	Property Let ForeignName(ByVal RHS As String)
	Sub AppendChunk(ByVal Val As Variant)
	Function GetChunk(ByVal Offset As Long, ByVal Bytes As Long) As Variant
	Function [_30_FieldSize]() As Long
	Attribute [_30_FieldSize].VB_MemberFlags = "1"
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
	Property Get CollectionIndex() As Integer
	Attribute CollectionIndex.VB_MemberFlags = "40"
	Property Get OriginalValue() As Variant
	Property Get VisibleValue() As Variant
	Property Get FieldSize() As Long
	Property Get ComplexType() As ComplexType
	Sub LoadFromFile(ByVal FileName As String)
	Sub SaveToFile(ByVal FileName As String)
	Property Get IsComplex() As Boolean
	Property Get AppendOnly() As Boolean
	Property Let AppendOnly(ByVal RHS As Boolean)
	Property Get Expression() As String
	Property Let Expression(ByVal RHS As String)
End Class

Class Field3
	Property Get Properties() As Properties
	Property Get CollatingOrder() As Long
	Property Get Type() As Integer
	Property Let Type(ByVal RHS As Integer)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Size() As Long
	Property Let Size(ByVal RHS As Long)
	Property Get SourceField() As String
	Property Get SourceTable() As String
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Attributes() As Long
	Property Let Attributes(ByVal RHS As Long)
	Property Get OrdinalPosition() As Integer
	Property Let OrdinalPosition(ByVal RHS As Integer)
	Property Get ValidationText() As String
	Property Let ValidationText(ByVal RHS As String)
	Property Get ValidateOnSet() As Boolean
	Property Let ValidateOnSet(ByVal RHS As Boolean)
	Property Get ValidationRule() As String
	Property Let ValidationRule(ByVal RHS As String)
	Property Get DefaultValue() As Variant
	Property Let DefaultValue(ByVal RHS As Variant)
	Property Get Required() As Boolean
	Property Let Required(ByVal RHS As Boolean)
	Property Get AllowZeroLength() As Boolean
	Property Let AllowZeroLength(ByVal RHS As Boolean)
	Property Get DataUpdatable() As Boolean
	Property Get ForeignName() As String
	Property Let ForeignName(ByVal RHS As String)
	Sub AppendChunk(ByVal Val As Variant)
	Function GetChunk(ByVal Offset As Long, ByVal Bytes As Long) As Variant
	Function [_30_FieldSize]() As Long
	Attribute [_30_FieldSize].VB_MemberFlags = "1"
	Function CreateProperty(Optional ByVal Name As Variant, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal DDL As Variant) As Property
	Property Get CollectionIndex() As Integer
	Attribute CollectionIndex.VB_MemberFlags = "40"
	Property Get OriginalValue() As Variant
	Property Get VisibleValue() As Variant
	Property Get FieldSize() As Long
	Property Get ComplexType() As ComplexType
	Sub LoadFromFile(ByVal FileName As String)
	Sub SaveToFile(ByVal FileName As String)
	Property Get IsComplex() As Boolean
	Property Get AppendOnly() As Boolean
	Property Let AppendOnly(ByVal RHS As Boolean)
	Property Get Expression() As String
	Property Let Expression(ByVal RHS As String)
	Property Get Precision() As Integer
	Property Let Precision(ByVal RHS As Integer)
	Property Get Scale() As Integer
	Property Let Scale(ByVal RHS As Integer)
End Class
