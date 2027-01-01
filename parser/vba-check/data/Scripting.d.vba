' Written by parser/vba-check/data/read-libraries.ps1
Attribute VB_Name = "Scripting"
Attribute Lib_Guid = "{420B2830-E718-11CF-893D-00A0C9054228}"
Attribute Lib_Version = "1.0"
Attribute Lib_Closed = True

Enum CompareMethod
	BinaryCompare = 0
	TextCompare = 1
	DatabaseCompare = 2
End Enum

Enum IOMode
	ForReading = 1
	ForWriting = 2
	ForAppending = 8
End Enum

Enum Tristate
	TristateTrue = -1
	TristateFalse = 0
	TristateUseDefault = -2
	TristateMixed = -2
End Enum

Enum FileAttribute
	Normal = 0
	ReadOnly = 1
	Hidden = 2
	System = 4
	Volume = 8
	Directory = 16
	Archive = 32
	Alias = 1024
	Compressed = 2048
End Enum

Alias IDictionary As Dictionary

Class Dictionary
	Attribute VB_Creatable = True
	Property Set Item(ByRef Key As Variant, ByRef RHS As Variant)
	Property Let Item(ByRef Key As Variant, ByRef RHS As Variant)
	Property Get Item(ByRef Key As Variant) As Variant
	Attribute Item.VB_UserMemId = 0
	Sub Add(ByRef Key As Variant, ByRef Item As Variant)
	Property Get Count() As Long
	Function Exists(ByRef Key As Variant) As Boolean
	Function Items() As Variant
	Property Let Key(ByRef Key As Variant, ByRef RHS As Variant)
	Function Keys() As Variant
	Sub Remove(ByRef Key As Variant)
	Sub RemoveAll()
	Property Let CompareMode(ByVal RHS As CompareMethod)
	Property Get CompareMode() As CompareMethod
	Function [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Property Get HashVal(ByRef Key As Variant) As Variant
	Attribute HashVal.VB_MemberFlags = "40"
End Class

Class IFileSystem
	Attribute Lib_Closed = True
	Property Get Drives() As IDriveCollection
	Function BuildPath(ByVal Path As String, ByVal Name As String) As String
	Function GetDriveName(ByVal Path As String) As String
	Function GetParentFolderName(ByVal Path As String) As String
	Function GetFileName(ByVal Path As String) As String
	Function GetBaseName(ByVal Path As String) As String
	Function GetExtensionName(ByVal Path As String) As String
	Function GetAbsolutePathName(ByVal Path As String) As String
	Function GetTempName() As String
	Function DriveExists(ByVal DriveSpec As String) As Boolean
	Function FileExists(ByVal FileSpec As String) As Boolean
	Function FolderExists(ByVal FolderSpec As String) As Boolean
	Function GetDrive(ByVal DriveSpec As String) As IDrive
	Function GetFile(ByVal FilePath As String) As IFile
	Function GetFolder(ByVal FolderPath As String) As IFolder
	Function GetSpecialFolder(ByVal SpecialFolder As SpecialFolderConst) As IFolder
	Sub DeleteFile(ByVal FileSpec As String, Optional ByVal Force As Boolean)
	Sub DeleteFolder(ByVal FolderSpec As String, Optional ByVal Force As Boolean)
	Sub MoveFile(ByVal Source As String, ByVal Destination As String)
	Sub MoveFolder(ByVal Source As String, ByVal Destination As String)
	Sub CopyFile(ByVal Source As String, ByVal Destination As String, Optional ByVal OverWriteFiles As Boolean)
	Sub CopyFolder(ByVal Source As String, ByVal Destination As String, Optional ByVal OverWriteFiles As Boolean)
	Function CreateFolder(ByVal Path As String) As IFolder
	Function CreateTextFile(ByVal FileName As String, Optional ByVal Overwrite As Boolean, Optional ByVal Unicode As Boolean) As ITextStream
	Function OpenTextFile(ByVal FileName As String, Optional ByVal IOMode As IOMode, Optional ByVal Create As Boolean, Optional ByVal Format As Tristate) As ITextStream
End Class

Alias IDriveCollection As Drives
Alias IDrive As Drive

Enum DriveTypeConst
	UnknownType = 0
	Removable = 1
	Fixed = 2
	Remote = 3
	CDRom = 4
	RamDisk = 5
End Enum

Alias IFolder As Folder
Alias IFolderCollection As Folders
Alias IFileCollection As Files
Alias IFile As File
Alias ITextStream As TextStream

Enum SpecialFolderConst
	WindowsFolder = 0
	SystemFolder = 1
	TemporaryFolder = 2
End Enum

Alias IFileSystem3 As FileSystemObject

Enum StandardStreamTypes
	StdIn = 0
	StdOut = 1
	StdErr = 2
End Enum

Class FileSystemObject
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Drives() As IDriveCollection
	Function BuildPath(ByVal Path As String, ByVal Name As String) As String
	Function GetDriveName(ByVal Path As String) As String
	Function GetParentFolderName(ByVal Path As String) As String
	Function GetFileName(ByVal Path As String) As String
	Function GetBaseName(ByVal Path As String) As String
	Function GetExtensionName(ByVal Path As String) As String
	Function GetAbsolutePathName(ByVal Path As String) As String
	Function GetTempName() As String
	Function DriveExists(ByVal DriveSpec As String) As Boolean
	Function FileExists(ByVal FileSpec As String) As Boolean
	Function FolderExists(ByVal FolderSpec As String) As Boolean
	Function GetDrive(ByVal DriveSpec As String) As IDrive
	Function GetFile(ByVal FilePath As String) As IFile
	Function GetFolder(ByVal FolderPath As String) As IFolder
	Function GetSpecialFolder(ByVal SpecialFolder As SpecialFolderConst) As IFolder
	Sub DeleteFile(ByVal FileSpec As String, Optional ByVal Force As Boolean)
	Sub DeleteFolder(ByVal FolderSpec As String, Optional ByVal Force As Boolean)
	Sub MoveFile(ByVal Source As String, ByVal Destination As String)
	Sub MoveFolder(ByVal Source As String, ByVal Destination As String)
	Sub CopyFile(ByVal Source As String, ByVal Destination As String, Optional ByVal OverWriteFiles As Boolean)
	Sub CopyFolder(ByVal Source As String, ByVal Destination As String, Optional ByVal OverWriteFiles As Boolean)
	Function CreateFolder(ByVal Path As String) As IFolder
	Function CreateTextFile(ByVal FileName As String, Optional ByVal Overwrite As Boolean, Optional ByVal Unicode As Boolean) As ITextStream
	Function OpenTextFile(ByVal FileName As String, Optional ByVal IOMode As IOMode, Optional ByVal Create As Boolean, Optional ByVal Format As Tristate) As ITextStream
	Function GetStandardStream(ByVal StandardStreamType As StandardStreamTypes, Optional ByVal Unicode As Boolean) As ITextStream
	Function GetFileVersion(ByVal FileName As String) As String
End Class

Class Drive
	Attribute Lib_Closed = True
	Property Get Path() As String
	Attribute Path.VB_UserMemId = 0
	Property Get DriveLetter() As String
	Property Get ShareName() As String
	Property Get DriveType() As DriveTypeConst
	Property Get RootFolder() As IFolder
	Property Get AvailableSpace() As Variant
	Property Get FreeSpace() As Variant
	Property Get TotalSize() As Variant
	Property Get VolumeName() As String
	Property Let VolumeName(ByVal RHS As String)
	Property Get FileSystem() As String
	Property Get SerialNumber() As Long
	Property Get IsReady() As Boolean
End Class

Class Drives
	Attribute Lib_Closed = True
	Property Get Item(ByVal Key As Variant) As IDrive
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Property Get Count() As Long
End Class

Class Folder
	Attribute Lib_Closed = True
	Property Get Path() As String
	Attribute Path.VB_UserMemId = 0
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get ShortPath() As String
	Property Get ShortName() As String
	Property Get Drive() As IDrive
	Property Get ParentFolder() As IFolder
	Property Get Attributes() As FileAttribute
	Property Let Attributes(ByVal RHS As FileAttribute)
	Property Get DateCreated() As Date
	Property Get DateLastModified() As Date
	Property Get DateLastAccessed() As Date
	Property Get Type() As String
	Sub Delete(Optional ByVal Force As Boolean)
	Sub Copy(ByVal Destination As String, Optional ByVal OverWriteFiles As Boolean)
	Sub Move(ByVal Destination As String)
	Property Get IsRootFolder() As Boolean
	Property Get Size() As Variant
	Property Get SubFolders() As IFolderCollection
	Property Get Files() As IFileCollection
	Function CreateTextFile(ByVal FileName As String, Optional ByVal Overwrite As Boolean, Optional ByVal Unicode As Boolean) As ITextStream
End Class

Class Folders
	Attribute Lib_Closed = True
	Function Add(ByVal Name As String) As IFolder
	Property Get Item(ByVal Key As Variant) As IFolder
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Property Get Count() As Long
End Class

Class File
	Attribute Lib_Closed = True
	Property Get Path() As String
	Attribute Path.VB_UserMemId = 0
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get ShortPath() As String
	Property Get ShortName() As String
	Property Get Drive() As IDrive
	Property Get ParentFolder() As IFolder
	Property Get Attributes() As FileAttribute
	Property Let Attributes(ByVal RHS As FileAttribute)
	Property Get DateCreated() As Date
	Property Get DateLastModified() As Date
	Property Get DateLastAccessed() As Date
	Property Get Size() As Variant
	Property Get Type() As String
	Sub Delete(Optional ByVal Force As Boolean)
	Sub Copy(ByVal Destination As String, Optional ByVal OverWriteFiles As Boolean)
	Sub Move(ByVal Destination As String)
	Function OpenAsTextStream(Optional ByVal IOMode As IOMode, Optional ByVal Format As Tristate) As ITextStream
End Class

Class Files
	Attribute Lib_Closed = True
	Property Get Item(ByVal Key As Variant) As IFile
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "41"
	Property Get Count() As Long
End Class

Class TextStream
	Attribute Lib_Closed = True
	Property Get Line() As Long
	Property Get Column() As Long
	Property Get AtEndOfStream() As Boolean
	Property Get AtEndOfLine() As Boolean
	Function Read(ByVal Characters As Long) As String
	Function ReadLine() As String
	Function ReadAll() As String
	Sub Write(ByVal Text As String)
	Sub WriteLine(Optional ByVal Text As String)
	Sub WriteBlankLines(ByVal Lines As Long)
	Sub Skip(ByVal Characters As Long)
	Sub SkipLine()
	Sub Close()
End Class

Alias IScriptEncoder As Encoder

Class Encoder
	Attribute VB_Creatable = True
	Function EncodeScriptFile(ByVal szExt As String, ByVal bstrStreamIn As String, ByVal cFlags As Long, ByVal bstrDefaultLang As String) As String
	Attribute EncodeScriptFile.VB_UserMemId = 0
End Class
