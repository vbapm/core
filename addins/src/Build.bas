Attribute VB_Name = "Build"
''
' # Build
'
' Primary build tooling for import, export, and create
'
' @module Build
' @author Tim Hall <tim.hall.engr@gmail.com>
' @repository https://github.com/vba-blocks/vba-blocks
' @license MIT
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

Public Function ImportGraph(Graph As Variant) As String
    On Error GoTo ErrorHandling

    Dim Values As Dictionary
    Dim Document As Object
    Dim App As New OfficeApplication

    Set Values = JsonConverter.ParseJson(Graph)
    Set Document = App.GetDocument(Values("file"))
    If Document Is Nothing Then
        ImportGraph = Output.Result
        Exit Function
    End If

    DebugLog.Clear
    DebugLog.Log "ImportGraph", "Starting import for: " & Values("file")

    ' Set VBA project name (from codename in vbaproject.toml)
    Dim ProjectName As String
    ProjectName = Values("name")
    If ProjectName <> "" And ProjectName <> "VBAProject" Then
        On Error Resume Next
        Document.VBProject.Name = ProjectName
        If Err.Number <> 0 Then
            Output.Warnings.Add "Could not set VBA project name to '" & ProjectName & "': " & Err.Description
            Err.Clear
        End If
        On Error GoTo ErrorHandling
    End If

    ' Capture the currently active VBE code pane (best-effort, non-fatal)
    Dim ActiveComponentName As String
    Dim ActiveStartLine As Long, ActiveStartCol As Long
    Dim ActiveEndLine As Long, ActiveEndCol As Long
    CaptureActiveCodePane Document.VBProject, ActiveComponentName, ActiveStartLine, ActiveStartCol, ActiveEndLine, ActiveEndCol

    If Values.Exists("workbookCodeName") Then
        RestoreWorkbookCodeName Document, CStr(Values("workbookCodeName")), Values("src")
    End If

    Dim Src As Dictionary
    For Each Src In Values("src")
        Output.Messages.Add "src: " & Src("name") & ", " & Src("path")
        If Src.Exists("type") Then
            If Src("type") = "object" Then
                Installer.Import Document.VBProject, Src("name"), Src("path"), Overwrite:=True, HostDocument:=Document, RequireDocument:=True
            Else
                Installer.Import Document.VBProject, Src("name"), Src("path"), Overwrite:=True, HostDocument:=Document
            End If
        Else
            Installer.Import Document.VBProject, Src("name"), Src("path"), Overwrite:=True, HostDocument:=Document
        End If
    Next Src

    Dim Ref As Dictionary
    For Each Ref In Values("references")
        If Ref.Exists("peer") And Ref("peer") = True Then
            Output.Messages.Add "peer-ref: " & Ref("name") & ", " & Ref("path")
            Installer.AddProjectReference Document.VBProject, Ref("path")
        Else
            Output.Messages.Add "ref: " & Ref("name") & ", " & Ref("guid") & ", " & Ref("major") & ", " & Ref("minor")
            Installer.AddReference Document.VBProject, Ref("guid"), CLng(Ref("major")), CLng(Ref("minor"))
        End If
    Next Ref

    If Values.Exists("powerQueries") Then
        Dim PowerQueryInfo As Dictionary
        Dim ExistingQuery As Object
        Dim QueryName As String
        Dim QueryFormula As String

        For Each PowerQueryInfo In Values("powerQueries")
            QueryName = CStr(PowerQueryInfo("name"))
            QueryFormula = Utf8.ReadUtf8File(CStr(PowerQueryInfo("path")))
            Set ExistingQuery = Nothing

            On Error Resume Next
            Set ExistingQuery = Document.Queries.Item(QueryName)
            Err.Clear
            On Error GoTo ErrorHandling

            If ExistingQuery Is Nothing Then
                Set ExistingQuery = Document.Queries.Add(QueryName, QueryFormula)
                Output.Messages.Add "power-query-added: " & QueryName
            ElseIf NormalizeQueryFormula(CStr(ExistingQuery.Formula)) <> NormalizeQueryFormula(QueryFormula) Then
                ExistingQuery.Formula = QueryFormula
                Output.Messages.Add "power-query: " & QueryName
            End If
        Next PowerQueryInfo
    End If

    Document.Save

    ' Restore the previously active code pane (best-effort, non-fatal)
    DebugLog.Log "ImportGraph", "Restore: ComponentName='" & ActiveComponentName & "' StartLine=" & ActiveStartLine & " StartCol=" & ActiveStartCol
    RestoreActiveCodePane Document.VBProject, ActiveComponentName, ActiveStartLine, ActiveStartCol, ActiveEndLine, ActiveEndCol

    ImportGraph = Output.Result
    Exit Function

ErrorHandling:

    Output.Errors.Add Err.Number & ": " & Err.Description
    ImportGraph = Output.Result
End Function

''
' Restore the code name that the target declares for the workbook.
'
' Excel ignores the workbook's declared code name when it creates the VBA project
' of a target, and gives the workbook module its default name instead.
' Without this, the source of the workbook module would be added as a class module.
''
Private Sub RestoreWorkbookCodeName(Document As Object, CodeName As String, Sources As Collection)
    ' The code name is only in sync with the VBA project once its components are loaded
    Dim ComponentCount As Long
    ComponentCount = Document.VBProject.VBComponents.Count

    Dim CurrentName As String
    CurrentName = Document.CodeName
    If CodeName = "" Or CurrentName = "" Or CurrentName = CodeName Then Exit Sub

    Dim DeclaredType As String
    DeclaredType = GetSourceType(Sources, CodeName)

    ' A standard module or a form can't be the workbook module, and needs the name for itself
    If DeclaredType = "module" Or DeclaredType = "form" Then Exit Sub

    ' Keep the current name if that's the one the sources use for the workbook module
    If DeclaredType = "" Then
        Select Case GetSourceType(Sources, CurrentName)
        Case "class", "object"
            Exit Sub
        End Select
    End If

    ' Setting VBComponent.Name instead would not update the workbook's code name,
    ' which leaves a second workbook module in the saved file
    Document.VBProject.VBComponents(CurrentName).Properties("_CodeName").Value = CodeName
End Sub

' Get the type of the source with the given name, or an empty string if there is none
Private Function GetSourceType(Sources As Collection, Name As String) As String
    Dim Source As Dictionary
    For Each Source In Sources
        If StrComp(Source("name"), Name, vbTextCompare) = 0 Then
            GetSourceType = Source("type")
            Exit Function
        End If
    Next Source
End Function

Private Function NormalizeQueryFormula(ByVal Formula As String) As String
    NormalizeQueryFormula = Replace(Replace(Formula, vbCrLf, vbLf), vbCr, vbLf)
End Function

''
' Export given file to the given staging directory
'
' @param {String} Info json value for file and staging
' @param {String} Info.file absolute file path to document to export
' @param {String} Info.staging absolute path to "staging" directory to export to
''
Public Function ExportTo(Info As Variant) As String
    On Error GoTo ErrorHandling

    Dim Values As Dictionary
    Dim Staging As String
    Dim Document As Object
    Dim App As New OfficeApplication
    Dim KeepDocumentOpen As Boolean

    Output.Messages.Add "ExportTo"

    Set Values = JsonConverter.ParseJson(Info)
    KeepDocumentOpen = False
    If Values.Exists("keepOpen") Then KeepDocumentOpen = Values("keepOpen")
    Set Document = App.GetDocument(Values("file"), KeepOpen:=KeepDocumentOpen)
    If Document Is Nothing Then
        ExportTo = Output.Result
        Exit Function
    End If
    Staging = Values("staging")

    ' Respect [source] "include-empty-objects" flag (default: true)
    Dim IncludeEmptyObjects As Boolean
    IncludeEmptyObjects = True
    If Values.Exists("includeEmptyObjects") Then
        IncludeEmptyObjects = Values("includeEmptyObjects")
    End If

    ' Iterate through all components in document and export directly to staging
    Dim Component As VBComponent
    Dim Path As String
    Dim ExportAttempt As Long
    If Not Values.Exists("metadataOnly") Then Values("metadataOnly") = False
    If Not Values("metadataOnly") Then
        For Each Component In Document.VBProject.VBComponents
            Dim Extension As String
            Select Case Component.Type
            Case vbext_ComponentType.vbext_ct_StdModule
                Extension = ".bas"
            Case vbext_ComponentType.vbext_ct_ClassModule, vbext_ComponentType.vbext_ct_Document
                Extension = ".cls"
            Case vbext_ComponentType.vbext_ct_MSForm
                Extension = ".frm"
            Case Else
                ' The only other component type for Excel is vbext_ct_ActiveXDesigner = 11
                ' I'm not sure when this could occur, so just warn for now
                Output.Warnings.Add "Unknown component type: " & Component.Type
            End Select

            ' Skip empty document objects when empty-objects = false
            If Extension <> "" Then
                If IncludeEmptyObjects = False And Installer.IsDocumentComponent(Component, Document) And ComponentIsBlank(Component) Then
                    ' Skip this blank document object
                Else
                    Path = FileSystem.JoinPath(Staging, Component.Name & Extension)
                    For ExportAttempt = 1 To 2
                        Installer.Export Document.VBProject, Component.Name, Path, Overwrite:=True
                        If ExportContainsVBName(Path) Then Exit For

                        If ExportAttempt = 1 Then
                            Output.Warnings.Add "Export of component '" & Component.Name & _
                                "' did not include Attribute VB_Name; retrying once."
                            FileSystem.DeleteFile Path
                        Else
                            Err.Raise vbObjectError + 514, "Build.ExportTo", _
                                "Export of component '" & Component.Name & _
                                "' is missing Attribute VB_Name after retry. File: " & Path
                        End If
                    Next ExportAttempt
                End If
            End If
        Next Component

        Dim QueryFolder As String
        Dim QueryPath As String
        Dim QueryName As String
        Dim QueryFormula As String
        Dim Pquery As Object
        Dim PowerQueryInfos As Collection
        Dim QueryInfo As Dictionary

        QueryFolder = FileSystem.JoinPath(Staging, "pq")
        If VBA.Dir(QueryFolder, vbDirectory) = "" Then VBA.MkDir QueryFolder
        Set PowerQueryInfos = New Collection

        For Each Pquery In Document.Queries
            QueryName = SafeQueryFileName(CStr(Pquery.Name))
            QueryPath = FileSystem.JoinPath(QueryFolder, QueryName & ".pq")
            If FileSystem.FileExists(QueryPath) Then
                Err.Raise vbObjectError + 513, "Build.ExportTo", _
                    "Power Query names map to the same filename: " & QueryName
            End If

            QueryFormula = CStr(Pquery.Formula)
            Utf8.WriteUtf8File QueryPath, QueryFormula

            Set QueryInfo = New Dictionary
            QueryInfo("name") = CStr(Pquery.Name)
            QueryInfo("file") = QueryName & ".pq"
            PowerQueryInfos.Add QueryInfo
        Next Pquery
    End If

    ' For "indirect" values (VBA project name and references)
    ' export to project.json for post-processing by vbapm
    Dim Project As New Dictionary

    Project("name") = Document.VBProject.Name
    Set Project("references") = New Collection
    Set Project("components") = New Collection
    If Not Values("metadataOnly") Then Set Project("powerQueries") = PowerQueryInfos

    Dim CompInfo As Dictionary
    Dim CompType As String
    Dim ComponentNameProperty As Object
    Dim WorksheetName As String

    ' Collect component metadata (name + type) so the CLI can distinguish
    ' document objects (vbext_ct_Document) from class modules (.cls).
    For Each Component In Document.VBProject.VBComponents
        If Installer.IsDocumentComponent(Component, Document) Then
            CompType = "object"
        Else
            Select Case Component.Type
            Case vbext_ComponentType.vbext_ct_StdModule
                CompType = "module"
            Case vbext_ComponentType.vbext_ct_ClassModule
                CompType = "class"
            Case vbext_ComponentType.vbext_ct_MSForm
                CompType = "form"
            Case Else
                CompType = "unknown"
            End Select
        End If

        Set CompInfo = New Dictionary
        CompInfo("name") = Component.Name
        CompInfo("type") = CompType
        If CompType = "object" And Component.Name <> "ThisWorkbook" Then
            WorksheetName = ""
            Set ComponentNameProperty = Nothing
            On Error Resume Next
            Set ComponentNameProperty = Component.Properties("Name")
            If Not ComponentNameProperty Is Nothing Then WorksheetName = CStr(ComponentNameProperty.Value)
            Err.Clear
            On Error GoTo ErrorHandling
            If WorksheetName <> "" Then CompInfo("worksheetName") = WorksheetName
        End If
        Project("components").Add CompInfo
    Next Component

    Dim Ref As Reference
    Dim RefInfo As Dictionary
    Dim BuiltInReferences As Variant
    BuiltInReferences = Array("stdole", "office", "msforms")
    For Each Ref In Document.VBProject.References
        If Not Ref.BuiltIn And Not InArray(VBA.LCase$(Ref.Name), BuiltInReferences) Then
            Set RefInfo = New Dictionary
            RefInfo("name") = Ref.Name
            RefInfo("version") = Ref.Major & "." & Ref.Minor
            RefInfo("guid") = Ref.Guid
            RefInfo("major") = Ref.Major
            RefInfo("minor") = Ref.Minor

            ' Detect peer (VBA project) references by empty GUID
            If Ref.Guid = "" Then
                RefInfo("peer") = True
                RefInfo("path") = Ref.FullPath
            End If

            Project("references").Add RefInfo
        End If
    Next Ref

    Dim ProjectPath As String
    Dim ProjectJson As String

    ProjectPath = FileSystem.JoinPath(Staging, "project.json")
    ProjectJson = JsonConverter.ConvertToJson(Project)

    Open ProjectPath For Output As #1
    Print #1, ProjectJson
    Close #1

    ExportTo = Output.Result
    Exit Function

ErrorHandling:

    Output.Errors.Add Err.Number & ": " & Err.Description
    ExportTo = Output.Result
End Function

Private Function ExportContainsVBName(Path As String) As Boolean
    Dim FileNumber As Integer
    Dim FileIsOpen As Boolean
    Dim FileLine As String
    Dim LineNumber As Long

    On Error GoTo ErrorHandling

    FileNumber = FreeFile
    Open Path For Input As #FileNumber
    FileIsOpen = True

    For LineNumber = 1 To 20
        If EOF(FileNumber) Then Exit For
        Line Input #FileNumber, FileLine
        If InStr(1, FileLine, "Attribute VB_Name", vbTextCompare) > 0 Then
            ExportContainsVBName = True
            Exit For
        End If
    Next LineNumber

    Close #FileNumber
    FileIsOpen = False
    Exit Function

ErrorHandling:
    On Error Resume Next
    If FileIsOpen Then Close #FileNumber
    ExportContainsVBName = False
End Function

Private Function SafeQueryFileName(QueryName As String) As String
    Dim i As Long
    Dim Character As String

    SafeQueryFileName = QueryName
    For i = 1 To Len(QueryName)
        Character = Mid$(QueryName, i, 1)
        If (AscW(Character) >= 0 And AscW(Character) < 32) Or _
            InStr(1, "\/:*?""<>|", Character, vbBinaryCompare) > 0 Then
            Mid$(SafeQueryFileName, i, 1) = "_"
        End If
    Next i

    Do While Len(SafeQueryFileName) > 0 And _
        (Right$(SafeQueryFileName, 1) = "." Or Right$(SafeQueryFileName, 1) = " ")
        SafeQueryFileName = Left$(SafeQueryFileName, Len(SafeQueryFileName) - 1)
    Loop

    If SafeQueryFileName = "" Then SafeQueryFileName = "Query"
    If IsReservedWindowsDeviceName(SafeQueryFileName) Then _
        SafeQueryFileName = "_" & SafeQueryFileName
End Function

Private Function IsReservedWindowsDeviceName(FileName As String) As Boolean
    Dim BaseName As String
    Dim DotPosition As Long
    Dim i As Long

    DotPosition = InStr(1, FileName, ".", vbBinaryCompare)
    If DotPosition > 0 Then
        BaseName = Left$(FileName, DotPosition - 1)
    Else
        BaseName = FileName
    End If

    Do While Len(BaseName) > 0 And _
        (Right$(BaseName, 1) = "." Or Right$(BaseName, 1) = " ")
        BaseName = Left$(BaseName, Len(BaseName) - 1)
    Loop

    BaseName = UCase$(BaseName)
    Select Case BaseName
        Case "CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$"
            IsReservedWindowsDeviceName = True
            Exit Function
    End Select

    For i = 1 To 9
        If BaseName = "COM" & CStr(i) Or BaseName = "LPT" & CStr(i) Then
            IsReservedWindowsDeviceName = True
            Exit Function
        End If
    Next i

    If BaseName = "COM" & ChrW(&HB2) Or BaseName = "COM" & ChrW(&HB3) Or _
        BaseName = "COM" & ChrW(&HB9) Or BaseName = "LPT" & ChrW(&HB2) Or _
        BaseName = "LPT" & ChrW(&HB3) Or BaseName = "LPT" & ChrW(&HB9) Then
        IsReservedWindowsDeviceName = True
    End If
End Function

''
' Create a blank document at path
'
' @param {String} Info.path
''
Public Function CreateDocument(Info As Variant) As String
    On Error GoTo ErrorHandling

    Dim Values As Dictionary
    Dim DocumentPath As String
    Dim App As New OfficeApplication

    Set Values = JsonConverter.ParseJson(Info)
    Dim Doc As Object
    Set Doc = App.CreateDocument(Values("path"))
    If Doc Is Nothing Then
        CreateDocument = Output.Result
        Exit Function
    End If

    CreateDocument = Output.Result
    Exit Function

ErrorHandling:

    Output.Errors.Add Err.Number & ": " & Err.Description
    CreateDocument = Output.Result
End Function

''
' Close a workbook by file path, optionally saving changes
'
' @param {String} Info json value for file and save
' @param {String} Info.file absolute file path to workbook
' @param {Boolean} [Info.save=false] whether to save before closing
''
Public Function CloseFile(Info As Variant) As String
    On Error GoTo ErrorHandling

    Dim Values As Dictionary
    Dim File As String
    Dim SaveFlag As Boolean

    Set Values = JsonConverter.ParseJson(Info)
    File = Values("file")
    SaveFlag = Values("save")    ' defaults to Empty/False if missing

    Dim FileName As String
    FileName = FileSystem.GetBase(File)

    Dim Wb As Workbook
    On Error Resume Next
    Set Wb = Application.Workbooks(FileName)
    On Error GoTo ErrorHandling

    If Wb Is Nothing Then
        Output.Messages.Add "File is not open"
        CloseFile = Output.Result
        Exit Function
    End If

    Wb.Close SaveFlag
    Output.Messages.Add "Workbook closed successfully"

    CloseFile = Output.Result
    Exit Function

ErrorHandling:
    Output.Errors.Add Err.Number & ": " & Err.Description
    CloseFile = Output.Result
End Function

''
' Check whether a workbook has unsaved changes
'
' @param {String} Info json value for file
' @param {String} Info.file absolute file path to workbook
' Returns Output with saved status in messages (messages[0] = "saved:true" or "saved:false")
''
Public Function CheckFileSaved(Info As Variant) As String
    On Error GoTo ErrorHandling

    Dim Values As Dictionary
    Dim File As String

    Set Values = JsonConverter.ParseJson(Info)
    File = Values("file")

    Dim FileName As String
    FileName = FileSystem.GetBase(File)

    Dim Wb As Workbook
    On Error Resume Next
    Set Wb = Application.Workbooks(FileName)
    On Error GoTo ErrorHandling

    If Wb Is Nothing Then
        ' Workbook is not open - treat as saved
        Output.Messages.Add "saved:true"
        CheckFileSaved = Output.Result
        Exit Function
    End If

    If Wb.Saved Then
        Output.Messages.Add "saved:true"
    Else
        Output.Messages.Add "saved:false"
    End If

    CheckFileSaved = Output.Result
    Exit Function

ErrorHandling:
    Output.Errors.Add Err.Number & ": " & Err.Description
    CheckFileSaved = Output.Result
End Function

' ============================================= '

''
' Capture the active VBE CodePane if it belongs to the given VBProject.
' Stores the component name and cursor selection for later restoration.
' All errors are silently ignored - this is a best-effort, non-fatal operation.
''
Private Sub CaptureActiveCodePane( _
    Project As VBProject, _
    ByRef ComponentName As String, _
    ByRef StartLine As Long, _
    ByRef StartCol As Long, _
    ByRef EndLine As Long, _
    ByRef EndCol As Long _
)
    On Error GoTo ExitSub

    DebugLog.Log "CaptureActiveCodePane", "Checking VBE.ActiveCodePane"

    Dim ActivePane As Object
    Set ActivePane = Application.VBE.ActiveCodePane
    If ActivePane Is Nothing Then
        DebugLog.Log "CaptureActiveCodePane", "No active code pane ? skipping"
        Exit Sub
    End If

    DebugLog.Log "CaptureActiveCodePane", "Active pane component: '" & ActivePane.CodeModule.Parent.Name & "'"

    ' Only capture if the pane belongs to the workbook being updated
    If Not ActivePane.CodeModule.Parent.Collection.Parent Is Project Then
        DebugLog.Log "CaptureActiveCodePane", "Pane belongs to a different project ? skipping"
        Exit Sub
    End If

    ComponentName = ActivePane.CodeModule.Parent.Name
    ActivePane.GetSelection StartLine, StartCol, EndLine, EndCol
    DebugLog.Log "CaptureActiveCodePane", "Captured: '" & ComponentName & "' L" & StartLine & ":C" & StartCol & " to L" & EndLine & ":C" & EndCol

ExitSub:
End Sub

''
' Restore the previously captured VBE CodePane in the given VBProject.
' All errors are silently ignored - this is a best-effort, non-fatal operation.
''
Private Sub RestoreActiveCodePane( _
    Project As VBProject, _
    ComponentName As String, _
    StartLine As Long, _
    StartCol As Long, _
    EndLine As Long, _
    EndCol As Long _
)
    On Error GoTo ExitSub

    If ComponentName = "" Then
        DebugLog.Log "RestoreActiveCodePane", "No component name captured ? nothing to restore"
        Exit Sub
    End If

    DebugLog.Log "RestoreActiveCodePane", "Looking for component: '" & ComponentName & "'"

    ' The component was just removed and re-imported, so its old CodePane is gone.
    ' Look it up by name in VBComponents and access CodeModule.CodePane ? this
    ' property opens the pane automatically if it is not already open.
    Dim Component As VBComponent
    Set Component = Project.VBComponents(ComponentName)

    DebugLog.Log "RestoreActiveCodePane", "Found component, accessing CodePane"

    Dim cp As Object
    Set cp = Component.CodeModule.CodePane

    DebugLog.Log "RestoreActiveCodePane", "Activating and setting selection L" & StartLine & ":C" & StartCol
    Set Application.VBE.ActiveCodePane = cp
    cp.SetSelection StartLine, StartCol, EndLine, EndCol

ExitSub:
End Sub

Private Function ComponentIsBlank(Component As VBComponent) As Boolean
    Dim LineNumber As Long
    Dim Line As String

    For LineNumber = 1 To Component.CodeModule.CountOfLines
        Line = Component.CodeModule.Lines(LineNumber, 1)
        If Not (Line = "Option Explicit" Or Line = "") Then
            ComponentIsBlank = False
            Exit Function
        End If
    Next LineNumber

    ComponentIsBlank = True
End Function

Private Function InArray(Value As Variant, Values As Variant) As Boolean
    Dim i As Long
    For i = LBound(Values) To UBound(Values)
        If Values(i) = Value Then
            InArray = True
            Exit Function
        End If
    Next i
End Function
