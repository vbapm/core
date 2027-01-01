' Written by parser/vba-check/data/read-libraries.ps1
Attribute VB_Name = "MSForms"
Attribute Lib_Guid = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}"
Attribute Lib_Version = "2.0"
Attribute Lib_Closed = True

Alias OLE_COLOR As Long
Alias OLE_HANDLE As Long
Alias OLE_OPTEXCLUSIVE As Boolean

Class IFont
End Class

Alias Font As NewFont

Enum fmDropEffect
	fmDropEffectNone = 0
	fmDropEffectCopy = 1
	fmDropEffectMove = 2
	fmDropEffectCopyOrMove = 3
End Enum

Enum fmAction
	fmActionCut = 0
	fmActionCopy = 1
	fmActionPaste = 2
	fmActionDragDrop = 3
End Enum

Alias IDataAutoWrapper As DataObject
Alias IReturnInteger As ReturnInteger
Alias IReturnBoolean As ReturnBoolean
Alias IReturnString As ReturnString
Alias IReturnSingle As ReturnSingle
Alias IReturnEffect As ReturnEffect

Class ReturnInteger
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Let Value(ByVal RHS As Long)
	Property Get Value() As Long
	Attribute Value.VB_UserMemId = 0
End Class

Class ReturnBoolean
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Let Value(ByVal RHS As Boolean)
	Property Get Value() As Boolean
	Attribute Value.VB_UserMemId = 0
End Class

Class ReturnString
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Let Value(ByVal RHS As String)
	Property Get Value() As String
	Attribute Value.VB_UserMemId = 0
End Class

Class ReturnSingle
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Let Value(ByVal RHS As Single)
	Property Get Value() As Single
	Attribute Value.VB_UserMemId = 0
End Class

Class ReturnEffect
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Let Value(ByVal RHS As fmDropEffect)
	Property Get Value() As fmDropEffect
	Attribute Value.VB_UserMemId = 0
End Class

Class DataObject
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Sub Clear()
	Function GetFormat(ByVal Format As Variant) As Boolean
	Function GetText(Optional ByVal Format As Variant) As String
	Sub SetText(ByVal Text As String, Optional ByVal Format As Variant)
	Sub PutInClipboard()
	Sub GetFromClipboard()
	Function StartDrag(Optional ByVal OKEffect As Variant) As fmDropEffect
End Class

Enum fmMode
	fmModeInherit = -2
	fmModeOn = -1
	fmModeOff = 0
End Enum

Enum fmMousePointer
	fmMousePointerDefault = 0
	fmMousePointerArrow = 1
	fmMousePointerCross = 2
	fmMousePointerIBeam = 3
	fmMousePointerSizeNESW = 6
	fmMousePointerSizeNS = 7
	fmMousePointerSizeNWSE = 8
	fmMousePointerSizeWE = 9
	fmMousePointerUpArrow = 10
	fmMousePointerHourGlass = 11
	fmMousePointerNoDrop = 12
	fmMousePointerAppStarting = 13
	fmMousePointerHelp = 14
	fmMousePointerSizeAll = 15
	fmMousePointerCustom = 99
End Enum

Enum fmScrollBars
	fmScrollBarsNone = 0
	fmScrollBarsHorizontal = 1
	fmScrollBarsVertical = 2
	fmScrollBarsBoth = 3
End Enum

Enum fmScrollAction
	fmScrollActionNoChange = 0
	fmScrollActionLineUp = 1
	fmScrollActionLineDown = 2
	fmScrollActionPageUp = 3
	fmScrollActionPageDown = 4
	fmScrollActionBegin = 5
	fmScrollActionEnd = 6
	[_fmScrollActionAbsoluteChange] = 7
	fmScrollActionPropertyChange = 8
	fmScrollActionControlRequest = 9
	fmScrollActionFocusRequest = 10
End Enum

Enum fmCycle
	fmCycleAllForms = 0
	fmCycleCurrentForm = 2
End Enum

Enum fmZOrder
	fmZOrderFront = 0
	fmZOrderBack = 1
End Enum

Enum fmBorderStyle
	fmBorderStyleNone = 0
	fmBorderStyleSingle = 1
End Enum

Enum fmTextAlign
	fmTextAlignLeft = 1
	fmTextAlignCenter = 2
	fmTextAlignRight = 3
End Enum

Enum fmAlignment
	fmAlignmentLeft = 0
	fmAlignmentRight = 1
End Enum

Enum fmBorders
	fmBordersNone = 0
	fmBordersBox = 1
	fmBordersLeft = 2
	fmBordersTop = 3
End Enum

Enum fmBackStyle
	fmBackStyleTransparent = 0
	fmBackStyleOpaque = 1
End Enum

Enum fmButtonStyle
	fmButtonStylePushButton = 0
	fmButtonStyleToggleButton = 1
End Enum

Enum fmPicPosition
	fmPicPositionCenter = 0
	fmPicPositionTopLeft = 1
	fmPicPositionTopCenter = 2
	fmPicPositionTopRight = 3
	fmPicPositionCenterLeft = 4
	fmPicPositionCenterRight = 5
	fmPicPositionBottomLeft = 6
	fmPicPositionBottomCenter = 7
	fmPicPositionBottomRight = 8
End Enum

Enum fmVerticalScrollBarSide
	fmVerticalScrollBarSideRight = 0
	fmVerticalScrollBarSideLeft = 1
End Enum

Enum fmLayoutEffect
	fmLayoutEffectNone = 0
	fmLayoutEffectInitiate = 1
	[_fmLayoutEffectRespond] = 2
End Enum

Enum fmSpecialEffect
	fmSpecialEffectFlat = 0
	fmSpecialEffectRaised = 1
	fmSpecialEffectSunken = 2
	fmSpecialEffectEtched = 3
	fmSpecialEffectBump = 6
End Enum

Enum fmDragState
	fmDragStateEnter = 0
	fmDragStateLeave = 1
	fmDragStateOver = 2
End Enum

Enum fmPictureSizeMode
	fmPictureSizeModeClip = 0
	fmPictureSizeModeStretch = 1
	fmPictureSizeModeZoom = 3
End Enum

Enum fmPictureAlignment
	fmPictureAlignmentTopLeft = 0
	fmPictureAlignmentTopRight = 1
	fmPictureAlignmentCenter = 2
	fmPictureAlignmentBottomLeft = 3
	fmPictureAlignmentBottomRight = 4
End Enum

Alias IControl As Control

Class Controls
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal varg As Variant) As Object
	Attribute Item.VB_UserMemId = 0
	Sub Clear()
	Sub [_Move](ByVal cx As Long, ByVal cy As Long)
	Sub SelectAll()
	Attribute SelectAll.VB_MemberFlags = "40"
	Function [_AddByClass](ByRef clsid As Long) As Control
	Sub AlignToGrid()
	Attribute AlignToGrid.VB_MemberFlags = "40"
	Sub BringForward()
	Attribute BringForward.VB_MemberFlags = "40"
	Sub BringToFront()
	Attribute BringToFront.VB_MemberFlags = "40"
	Sub Copy()
	Attribute Copy.VB_MemberFlags = "40"
	Sub Cut()
	Attribute Cut.VB_MemberFlags = "40"
	Function Enum() As Any
	Function [_GetItemByIndex](ByVal lIndex As Long) As Control
	Function [_GetItemByName](ByVal pstr As String) As Control
	Function [_GetItemByID](ByVal ID As Long) As Control
	Sub SendBackward()
	Sub SendToBack()
	Sub Move(ByVal cx As Single, ByVal cy As Single)
	Function Add(ByVal bstrProgID As String, Optional ByVal Name As Variant, Optional ByVal Visible As Variant) As Control
	Sub Remove(ByVal varg As Variant)
End Class

Alias IOptionFrame As Frame
Alias [_UserForm] As UserForm

Class ControlEvents
	Sub Enter()
	Sub Exit(ByVal Cancel As ReturnBoolean)
	Sub BeforeUpdate(ByVal Cancel As ReturnBoolean)
	Sub AfterUpdate()
End Class

Class Control
	Attribute VB_Creatable = True
	Event Enter()
	Event Exit(ByVal Cancel As ReturnBoolean)
	Event BeforeUpdate(ByVal Cancel As ReturnBoolean)
	Event AfterUpdate()
	Property Let Cancel(ByVal RHS As Boolean)
	Property Get Cancel() As Boolean
	Property Let ControlSource(ByVal RHS As String)
	Property Get ControlSource() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let Default(ByVal RHS As Boolean)
	Property Get Default() As Boolean
	Sub [_SetHeight](ByVal Height As Long)
	Sub [_GetHeight](ByRef Height As Long)
	Property Let Height(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let HelpContextID(ByVal RHS As Long)
	Property Get HelpContextID() As Long
	Property Let InSelection(ByVal RHS As Boolean)
	Property Get InSelection() As Boolean
	Attribute InSelection.VB_MemberFlags = "40"
	Property Get LayoutEffect() As fmLayoutEffect
	Sub [_SetLeft](ByVal Left As Long)
	Sub [_GetLeft](ByRef Left As Long)
	Property Let Left(ByVal RHS As Single)
	Property Get Left() As Single
	Property Let Name(ByVal RHS As String)
	Property Get Name() As String
	Sub [_GetOldHeight](ByRef OldHeight As Long)
	Property Get OldHeight() As Single
	Sub [_GetOldLeft](ByRef OldLeft As Long)
	Property Get OldLeft() As Single
	Sub [_GetOldTop](ByRef OldTop As Long)
	Property Get OldTop() As Single
	Sub [_GetOldWidth](ByRef OldWidth As Long)
	Property Get OldWidth() As Single
	Property Get Object() As Object
	Property Get Parent() As Object
	Property Let RowSource(ByVal RHS As String)
	Property Get RowSource() As String
	Property Let RowSourceType(ByVal RHS As Integer)
	Property Get RowSourceType() As Integer
	Property Let TabIndex(ByVal RHS As Integer)
	Property Get TabIndex() As Integer
	Property Let TabStop(ByVal RHS As Boolean)
	Property Get TabStop() As Boolean
	Property Let Tag(ByVal RHS As String)
	Property Get Tag() As String
	Sub [_SetTop](ByVal Top As Long)
	Sub [_GetTop](ByRef Top As Long)
	Property Let Top(ByVal RHS As Single)
	Property Get Top() As Single
	Property Let BoundValue(ByRef RHS As Variant)
	Property Get BoundValue() As Variant
	Attribute BoundValue.VB_MemberFlags = "40"
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Sub [_SetWidth](ByVal Width As Long)
	Sub [_GetWidth](ByRef Width As Long)
	Property Let Width(ByVal RHS As Single)
	Property Get Width() As Single
	Sub Move(Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant, Optional ByVal Layout As Variant)
	Sub ZOrder(Optional ByVal zPosition As Variant)
	Sub Select(ByVal SelectInGroup As Boolean)
	Attribute Select.VB_MemberFlags = "40"
	Sub SetFocus()
	Function [_GethWnd]() As Long
	Function [_GetID]() As Long
	Sub [_Move](ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long)
	Sub [_ZOrder](ByVal zPosition As fmZOrder)
End Class

Class FormEvents
	Sub AddControl(ByVal Control As Control)
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal State As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub Layout()
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub RemoveControl(ByVal Control As Control)
	Sub Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)
	Sub Zoom(ByRef Percent As Integer)
End Class

Class OptionFrameEvents
	Sub AddControl(ByVal Control As Control)
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal State As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub Layout()
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub RemoveControl(ByVal Control As Control)
	Sub Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)
	Sub Zoom(ByRef Percent As Integer)
End Class

Class UserForm
	Event AddControl(ByVal Control As Control)
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal State As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event Layout()
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event RemoveControl(ByVal Control As Control)
	Event Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)
	Event Zoom(ByRef Percent As Integer)
	Property Get ActiveControl() As Control
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Get CanPaste() As Boolean
	Property Get CanRedo() As Boolean
	Property Get CanUndo() As Boolean
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Property Let Cycle(ByVal RHS As fmCycle)
	Property Get Cycle() As fmCycle
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Sub [_GetInsideHeight](ByRef InsideHeight As Long)
	Property Get InsideHeight() As Single
	Sub [_GetInsideWidth](ByRef InsideWidth As Long)
	Property Get InsideWidth() As Single
	Property Let KeepScrollBarsVisible(ByVal RHS As fmScrollBars)
	Property Get KeepScrollBarsVisible() As fmScrollBars
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let PictureAlignment(ByVal RHS As fmPictureAlignment)
	Property Get PictureAlignment() As fmPictureAlignment
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PictureSizeMode(ByVal RHS As fmPictureSizeMode)
	Property Get PictureSizeMode() As fmPictureSizeMode
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PictureTiling() As Boolean
	Property Let ScrollBars(ByVal RHS As fmScrollBars)
	Property Get ScrollBars() As fmScrollBars
	Sub [_SetScrollHeight](ByVal ScrollHeight As Long)
	Sub [_GetScrollHeight](ByRef ScrollHeight As Long)
	Property Let ScrollHeight(ByVal RHS As Single)
	Property Get ScrollHeight() As Single
	Sub [_SetScrollLeft](ByVal ScrollLeft As Long)
	Sub [_GetScrollLeft](ByRef ScrollLeft As Long)
	Property Let ScrollLeft(ByVal RHS As Single)
	Property Get ScrollLeft() As Single
	Sub [_SetScrollTop](ByVal ScrollTop As Long)
	Sub [_GetScrollTop](ByRef ScrollTop As Long)
	Property Let ScrollTop(ByVal RHS As Single)
	Property Get ScrollTop() As Single
	Sub [_SetScrollWidth](ByVal ScrollWidth As Long)
	Sub [_GetScrollWidth](ByRef ScrollWidth As Long)
	Property Let ScrollWidth(ByVal RHS As Single)
	Property Get ScrollWidth() As Single
	Property Get Selected() As Controls
	Attribute Selected.VB_MemberFlags = "40"
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
	Property Let VerticalScrollBarSide(ByVal RHS As fmVerticalScrollBarSide)
	Property Get VerticalScrollBarSide() As fmVerticalScrollBarSide
	Property Let Zoom(ByVal RHS As Integer)
	Property Get Zoom() As Integer
	Sub Copy()
	Sub Cut()
	Sub Paste()
	Sub RedoAction()
	Sub Repaint()
	Sub Scroll(Optional ByVal xAction As Variant, Optional ByVal yAction As Variant)
	Sub SetDefaultTabOrder()
	Sub UndoAction()
	Property Let DesignMode(ByVal RHS As fmMode)
	Property Get DesignMode() As fmMode
	Attribute DesignMode.VB_MemberFlags = "40"
	Property Let ShowToolbox(ByVal RHS As fmMode)
	Property Get ShowToolbox() As fmMode
	Attribute ShowToolbox.VB_MemberFlags = "40"
	Property Let ShowGridDots(ByVal RHS As fmMode)
	Property Get ShowGridDots() As fmMode
	Attribute ShowGridDots.VB_MemberFlags = "40"
	Property Let SnapToGrid(ByVal RHS As fmMode)
	Property Get SnapToGrid() As fmMode
	Attribute SnapToGrid.VB_MemberFlags = "40"
	Property Let GridX(ByVal RHS As Single)
	Property Get GridX() As Single
	Attribute GridX.VB_MemberFlags = "40"
	Sub [_SetGridX](ByVal GridX As Long)
	Sub [_GetGridX](ByRef GridX As Long)
	Property Let GridY(ByVal RHS As Single)
	Property Get GridY() As Single
	Attribute GridY.VB_MemberFlags = "40"
	Sub [_SetGridY](ByVal GridY As Long)
	Sub [_GetGridY](ByRef GridY As Long)
	Property Let DrawBuffer(ByVal RHS As Long)
	Property Get DrawBuffer() As Long
End Class

Class Frame
	Event AddControl(ByVal Control As Control)
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal State As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event Layout()
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event RemoveControl(ByVal Control As Control)
	Event Scroll(ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)
	Event Zoom(ByRef Percent As Integer)
	Property Get ActiveControl() As Control
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Get CanPaste() As Boolean
	Property Get CanRedo() As Boolean
	Property Get CanUndo() As Boolean
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Property Let Cycle(ByVal RHS As fmCycle)
	Property Get Cycle() As fmCycle
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Sub [_GetInsideHeight](ByRef InsideHeight As Long)
	Property Get InsideHeight() As Single
	Sub [_GetInsideWidth](ByRef InsideWidth As Long)
	Property Get InsideWidth() As Single
	Property Let KeepScrollBarsVisible(ByVal RHS As fmScrollBars)
	Property Get KeepScrollBarsVisible() As fmScrollBars
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let PictureAlignment(ByVal RHS As fmPictureAlignment)
	Property Get PictureAlignment() As fmPictureAlignment
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PictureSizeMode(ByVal RHS As fmPictureSizeMode)
	Property Get PictureSizeMode() As fmPictureSizeMode
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PictureTiling() As Boolean
	Property Let ScrollBars(ByVal RHS As fmScrollBars)
	Property Get ScrollBars() As fmScrollBars
	Sub [_SetScrollHeight](ByVal ScrollHeight As Long)
	Sub [_GetScrollHeight](ByRef ScrollHeight As Long)
	Property Let ScrollHeight(ByVal RHS As Single)
	Property Get ScrollHeight() As Single
	Sub [_SetScrollLeft](ByVal ScrollLeft As Long)
	Sub [_GetScrollLeft](ByRef ScrollLeft As Long)
	Property Let ScrollLeft(ByVal RHS As Single)
	Property Get ScrollLeft() As Single
	Sub [_SetScrollTop](ByVal ScrollTop As Long)
	Sub [_GetScrollTop](ByRef ScrollTop As Long)
	Property Let ScrollTop(ByVal RHS As Single)
	Property Get ScrollTop() As Single
	Sub [_SetScrollWidth](ByVal ScrollWidth As Long)
	Sub [_GetScrollWidth](ByRef ScrollWidth As Long)
	Property Let ScrollWidth(ByVal RHS As Single)
	Property Get ScrollWidth() As Single
	Property Get Selected() As Controls
	Attribute Selected.VB_MemberFlags = "40"
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
	Property Let VerticalScrollBarSide(ByVal RHS As fmVerticalScrollBarSide)
	Property Get VerticalScrollBarSide() As fmVerticalScrollBarSide
	Property Let Zoom(ByVal RHS As Integer)
	Property Get Zoom() As Integer
	Sub Copy()
	Sub Cut()
	Sub Paste()
	Sub RedoAction()
	Sub Repaint()
	Sub Scroll(Optional ByVal xAction As Variant, Optional ByVal yAction As Variant)
	Sub SetDefaultTabOrder()
	Sub UndoAction()
	Property Let DesignMode(ByVal RHS As fmMode)
	Property Get DesignMode() As fmMode
	Attribute DesignMode.VB_MemberFlags = "40"
	Property Let ShowToolbox(ByVal RHS As fmMode)
	Property Get ShowToolbox() As fmMode
	Attribute ShowToolbox.VB_MemberFlags = "40"
	Property Let ShowGridDots(ByVal RHS As fmMode)
	Property Get ShowGridDots() As fmMode
	Attribute ShowGridDots.VB_MemberFlags = "40"
	Property Let SnapToGrid(ByVal RHS As fmMode)
	Property Get SnapToGrid() As fmMode
	Attribute SnapToGrid.VB_MemberFlags = "40"
	Property Let GridX(ByVal RHS As Single)
	Property Get GridX() As Single
	Attribute GridX.VB_MemberFlags = "40"
	Sub [_SetGridX](ByVal GridX As Long)
	Sub [_GetGridX](ByRef GridX As Long)
	Property Let GridY(ByVal RHS As Single)
	Property Get GridY() As Single
	Attribute GridY.VB_MemberFlags = "40"
	Sub [_SetGridY](ByVal GridY As Long)
	Sub [_GetGridY](ByRef GridY As Long)
End Class

Enum fmButtonEffect
	fmButtonEffectFlat = 0
	fmButtonEffectSunken = 2
End Enum

Enum fmOrientation
	fmOrientationAuto = -1
	fmOrientationVertical = 0
	fmOrientationHorizontal = 1
End Enum

Enum fmSnapPoint
	fmSnapPointTopLeft = 0
	fmSnapPointTopCenter = 1
	fmSnapPointTopRight = 2
	fmSnapPointCenterLeft = 3
	fmSnapPointCenter = 4
	fmSnapPointCenterRight = 5
	fmSnapPointBottomLeft = 6
	fmSnapPointBottomCenter = 7
	fmSnapPointBottomRight = 8
End Enum

Enum fmPicturePosition
	fmPicturePositionLeftTop = 0
	fmPicturePositionLeftCenter = 1
	fmPicturePositionLeftBottom = 2
	fmPicturePositionRightTop = 3
	fmPicturePositionRightCenter = 4
	fmPicturePositionRightBottom = 5
	fmPicturePositionAboveLeft = 6
	fmPicturePositionAboveCenter = 7
	fmPicturePositionAboveRight = 8
	fmPicturePositionBelowLeft = 9
	fmPicturePositionBelowCenter = 10
	fmPicturePositionBelowRight = 11
	fmPicturePositionCenter = 12
End Enum

Enum fmDisplayStyle
	fmDisplayStyleText = 1
	fmDisplayStyleList = 2
	fmDisplayStyleCombo = 3
	fmDisplayStyleCheckBox = 4
	fmDisplayStyleOptionButton = 5
	fmDisplayStyleToggle = 6
	fmDisplayStyleDropList = 7
End Enum

Enum fmShowListWhen
	fmShowListWhenNever = 0
	fmShowListWhenButton = 1
	fmShowListWhenFocus = 2
	fmShowListWhenAlways = 3
End Enum

Enum fmShowDropButtonWhen
	fmShowDropButtonWhenNever = 0
	fmShowDropButtonWhenFocus = 1
	fmShowDropButtonWhenAlways = 2
End Enum

Enum fmMultiSelect
	fmMultiSelectSingle = 0
	fmMultiSelectMulti = 1
	fmMultiSelectExtended = 2
End Enum

Enum fmListStyle
	fmListStylePlain = 0
	fmListStyleOption = 1
End Enum

Enum fmEnterFieldBehavior
	fmEnterFieldBehaviorSelectAll = 0
	fmEnterFieldBehaviorRecallSelection = 1
End Enum

Enum fmDragBehavior
	fmDragBehaviorDisabled = 0
	fmDragBehaviorEnabled = 1
End Enum

Enum fmMatchEntry
	fmMatchEntryFirstLetter = 0
	fmMatchEntryComplete = 1
	fmMatchEntryNone = 2
End Enum

Enum fmDropButtonStyle
	fmDropButtonStylePlain = 0
	fmDropButtonStyleArrow = 1
	fmDropButtonStyleEllipsis = 2
	fmDropButtonStyleReduce = 3
End Enum

Enum fmStyle
	fmStyleDropDownCombo = 0
	fmStyleDropDownList = 2
End Enum

Enum fmTabOrientation
	fmTabOrientationTop = 0
	fmTabOrientationBottom = 1
	fmTabOrientationLeft = 2
	fmTabOrientationRight = 3
End Enum

Enum fmTabStyle
	fmTabStyleTabs = 0
	fmTabStyleButtons = 1
	fmTabStyleNone = 2
End Enum

Enum fmIMEMode
	fmIMEModeNoControl = 0
	fmIMEModeOn = 1
	fmIMEModeOff = 2
	fmIMEModeDisable = 3
	fmIMEModeHiragana = 4
	fmIMEModeKatakana = 5
	fmIMEModeKatakanaHalf = 6
	fmIMEModeAlphaFull = 7
	fmIMEModeAlpha = 8
	fmIMEModeHangulFull = 9
	fmIMEModeHangul = 10
	fmIMEModeHanziFull = 11
	fmIMEModeHanzi = 12
End Enum

Alias ILabelControl As Label
Alias ICommandButton As CommandButton
Alias PIROWSET As Any
Alias IMdcText As TextBox
Alias IMdcList As ListBox
Alias IMdcCombo As ComboBox
Alias IMdcCheckBox As CheckBox
Alias IMdcOptionButton As OptionButton
Alias IMdcToggleButton As ToggleButton
Alias IScrollbar As ScrollBar

Class Tab
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let Index(ByVal RHS As Long)
	Property Get Index() As Long
	Property Let Name(ByVal RHS As String)
	Property Get Name() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Tag() As String
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Accelerator(ByVal RHS As String)
	Property Get Accelerator() As String
End Class

Class Tabs
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function [_GetItemByIndex](ByVal lIndex As Long) As [Tab]
	Function [_GetItemByName](ByVal bstr As String) As [Tab]
	Function Item(ByVal varg As Variant) As Object
	Attribute Item.VB_UserMemId = 0
	Function Enum() As Any
	Function Add(Optional ByVal bstrName As Variant, Optional ByVal bstrCaption As Variant, Optional ByVal lIndex As Variant) As [Tab]
	Function [_Add](ByVal bstrName As String, ByVal bstrCaption As String) As [Tab]
	Function [_Insert](ByVal bstrName As String, ByVal bstrCaption As String, ByVal lIndex As Long) As [Tab]
	Sub Remove(ByVal varg As Variant)
	Sub Clear()
End Class

Alias ITabStrip As TabStrip
Alias ISpinbutton As SpinButton
Alias IImage As Image
Alias IWHTMLSubmitButton As HTMLSubmit
Alias IWHTMLImage As HTMLImage
Alias IWHTMLReset As HTMLReset
Alias IWHTMLCheckbox As HTMLCheckbox
Alias IWHTMLOption As HTMLOption
Alias IWHTMLText As HTMLText
Alias IWHTMLHidden As HTMLHidden
Alias IWHTMLPassword As HTMLPassword
Alias IWHTMLSelect As HTMLSelect
Alias IWHTMLTextArea As HTMLTextArea

Class LabelControlEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class Label
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Attribute Caption.VB_UserMemId = 0
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PicturePosition(ByVal RHS As fmPicturePosition)
	Property Get PicturePosition() As fmPicturePosition
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
	Property Let TextAlign(ByVal RHS As fmTextAlign)
	Property Get TextAlign() As fmTextAlign
	Property Let WordWrap(ByVal RHS As Boolean)
	Property Get WordWrap() As Boolean
	Property Let Accelerator(ByVal RHS As String)
	Property Get Accelerator() As String
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
	Property Let [_Value](ByVal RHS As String)
	Property Get [_Value]() As String
	Attribute [_Value].VB_MemberFlags = "40"
End Class

Class CommandButtonEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class CommandButton
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let TakeFocusOnClick(ByVal RHS As Boolean)
	Property Get TakeFocusOnClick() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PicturePosition(ByVal RHS As fmPicturePosition)
	Property Get PicturePosition() As fmPicturePosition
	Property Let Accelerator(ByVal RHS As String)
	Property Get Accelerator() As String
	Property Let WordWrap(ByVal RHS As Boolean)
	Property Get WordWrap() As Boolean
	Property Let Value(ByVal RHS As Boolean)
	Property Get Value() As Boolean
	Attribute Value.VB_UserMemId = 0
	Attribute Value.VB_MemberFlags = "40"
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
End Class

Class MdcTextEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub DropButtonClick()
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class TextBox
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event DropButtonClick()
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let AutoTab(ByVal RHS As Boolean)
	Property Get AutoTab() As Boolean
	Property Let AutoWordSelect(ByVal RHS As Boolean)
	Property Get AutoWordSelect() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Let BordersSuppress(ByVal RHS As Boolean)
	Property Get BordersSuppress() As Boolean
	Attribute BordersSuppress.VB_MemberFlags = "40"
	Property Get CanPaste() As Boolean
	Property Let CurLine(ByVal RHS As Long)
	Property Get CurLine() As Long
	Property Get CurTargetX() As Long
	Property Get CurTargetY() As Long
	Attribute CurTargetY.VB_MemberFlags = "40"
	Property Let CurX(ByVal RHS As Long)
	Property Get CurX() As Long
	Property Let CurY(ByVal RHS As Long)
	Property Get CurY() As Long
	Attribute CurY.VB_MemberFlags = "40"
	Property Let DropButtonStyle(ByVal RHS As fmDropButtonStyle)
	Property Get DropButtonStyle() As fmDropButtonStyle
	Attribute DropButtonStyle.VB_MemberFlags = "40"
	Property Let EnterKeyBehavior(ByVal RHS As Boolean)
	Property Get EnterKeyBehavior() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let HideSelection(ByVal RHS As Boolean)
	Property Get HideSelection() As Boolean
	Property Let IntegralHeight(ByVal RHS As Boolean)
	Property Get IntegralHeight() As Boolean
	Property Get LineCount() As Long
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let MaxLength(ByVal RHS As Long)
	Property Get MaxLength() As Long
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let MultiLine(ByVal RHS As Boolean)
	Property Get MultiLine() As Boolean
	Property Let PasswordChar(ByVal RHS As String)
	Property Get PasswordChar() As String
	Property Let ScrollBars(ByVal RHS As fmScrollBars)
	Property Get ScrollBars() As fmScrollBars
	Property Let SelectionMargin(ByVal RHS As Boolean)
	Property Get SelectionMargin() As Boolean
	Property Let SelLength(ByVal RHS As Long)
	Property Get SelLength() As Long
	Property Let SelStart(ByVal RHS As Long)
	Property Get SelStart() As Long
	Property Let SelText(ByVal RHS As String)
	Property Get SelText() As String
	Property Let ShowDropButtonWhen(ByVal RHS As fmShowDropButtonWhen)
	Property Get ShowDropButtonWhen() As fmShowDropButtonWhen
	Attribute ShowDropButtonWhen.VB_MemberFlags = "40"
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
	Property Let TabKeyBehavior(ByVal RHS As Boolean)
	Property Get TabKeyBehavior() As Boolean
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
	Property Let TextAlign(ByVal RHS As fmTextAlign)
	Property Get TextAlign() As fmTextAlign
	Property Get TextLength() As Long
	Property Get Valid() As Boolean
	Attribute Valid.VB_MemberFlags = "40"
	Property Let Value(ByRef RHS As Variant)
	Property Get Value() As Variant
	Attribute Value.VB_UserMemId = 0
	Property Let WordWrap(ByVal RHS As Boolean)
	Property Get WordWrap() As Boolean
	Sub Copy()
	Sub Cut()
	Sub Paste()
	Property Let IMEMode(ByVal RHS As fmIMEMode)
	Property Get IMEMode() As fmIMEMode
	Property Let EnterFieldBehavior(ByVal RHS As fmEnterFieldBehavior)
	Property Get EnterFieldBehavior() As fmEnterFieldBehavior
	Property Let DragBehavior(ByVal RHS As fmDragBehavior)
	Property Get DragBehavior() As fmDragBehavior
	Property Get DisplayStyle() As fmDisplayStyle
	Attribute DisplayStyle.VB_MemberFlags = "40"
End Class

Class MdcListEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class ListBox
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Let BordersSuppress(ByVal RHS As Boolean)
	Property Get BordersSuppress() As Boolean
	Attribute BordersSuppress.VB_MemberFlags = "40"
	Property Let BoundColumn(ByRef RHS As Variant)
	Property Get BoundColumn() As Variant
	Property Let ColumnCount(ByVal RHS As Long)
	Property Get ColumnCount() As Long
	Property Let ColumnHeads(ByVal RHS As Boolean)
	Property Get ColumnHeads() As Boolean
	Property Let ColumnWidths(ByVal RHS As String)
	Property Get ColumnWidths() As String
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let IntegralHeight(ByVal RHS As Boolean)
	Property Get IntegralHeight() As Boolean
	Property Get ListCount() As Long
	Property Let ListCursor(ByVal RHS As PIROWSET)
	Property Get ListCursor() As PIROWSET
	Attribute ListCursor.VB_MemberFlags = "40"
	Property Let ListIndex(ByRef RHS As Variant)
	Property Get ListIndex() As Variant
	Property Let ListStyle(ByVal RHS As fmListStyle)
	Property Get ListStyle() As fmListStyle
	Property Let ListWidth(ByRef RHS As Variant)
	Property Get ListWidth() As Variant
	Attribute ListWidth.VB_MemberFlags = "40"
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let MatchEntry(ByVal RHS As fmMatchEntry)
	Property Get MatchEntry() As fmMatchEntry
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let MultiSelect(ByVal RHS As fmMultiSelect)
	Property Get MultiSelect() As fmMultiSelect
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
	Property Let TextColumn(ByRef RHS As Variant)
	Property Get TextColumn() As Variant
	Property Let TopIndex(ByRef RHS As Variant)
	Property Get TopIndex() As Variant
	Property Get Valid() As Boolean
	Attribute Valid.VB_MemberFlags = "40"
	Property Let Value(ByRef RHS As Variant)
	Property Get Value() As Variant
	Attribute Value.VB_UserMemId = 0
	Property Get Column(Optional ByRef pvargColumn As Variant, Optional ByRef pvargIndex As Variant) As Variant
	Property Let Column(Optional ByRef pvargColumn As Variant, Optional ByRef pvargIndex As Variant, Optional ByRef RHS As Variant)
	Property Get List(Optional ByRef pvargIndex As Variant, Optional ByRef pvargColumn As Variant) As Variant
	Property Let List(Optional ByRef pvargIndex As Variant, Optional ByRef pvargColumn As Variant, Optional ByRef RHS As Variant)
	Property Get Selected(ByRef pvargIndex As Variant) As Boolean
	Property Let Selected(ByRef pvargIndex As Variant, ByVal RHS As Boolean)
	Sub AddItem(Optional ByRef pvargItem As Variant, Optional ByRef pvargIndex As Variant)
	Sub Clear()
	Sub RemoveItem(ByRef pvargIndex As Variant)
	Property Let IMEMode(ByVal RHS As fmIMEMode)
	Property Get IMEMode() As fmIMEMode
	Property Get DisplayStyle() As fmDisplayStyle
	Attribute DisplayStyle.VB_MemberFlags = "40"
	Property Let TextAlign(ByVal RHS As fmTextAlign)
	Property Get TextAlign() As fmTextAlign
End Class

Class MdcComboEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub DropButtonClick()
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class ComboBox
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event DropButtonClick()
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let AutoTab(ByVal RHS As Boolean)
	Property Get AutoTab() As Boolean
	Property Let AutoWordSelect(ByVal RHS As Boolean)
	Property Get AutoWordSelect() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Let BordersSuppress(ByVal RHS As Boolean)
	Property Get BordersSuppress() As Boolean
	Attribute BordersSuppress.VB_MemberFlags = "40"
	Property Let BoundColumn(ByRef RHS As Variant)
	Property Get BoundColumn() As Variant
	Property Get CanPaste() As Boolean
	Property Let ColumnCount(ByVal RHS As Long)
	Property Get ColumnCount() As Long
	Property Let ColumnHeads(ByVal RHS As Boolean)
	Property Get ColumnHeads() As Boolean
	Property Let ColumnWidths(ByVal RHS As String)
	Property Get ColumnWidths() As String
	Property Get CurTargetX() As Long
	Property Get CurTargetY() As Long
	Attribute CurTargetY.VB_MemberFlags = "40"
	Property Let CurX(ByVal RHS As Long)
	Property Get CurX() As Long
	Property Let DropButtonStyle(ByVal RHS As fmDropButtonStyle)
	Property Get DropButtonStyle() As fmDropButtonStyle
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let HideSelection(ByVal RHS As Boolean)
	Property Get HideSelection() As Boolean
	Property Get LineCount() As Long
	Property Get ListCount() As Long
	Property Let ListCursor(ByVal RHS As PIROWSET)
	Property Get ListCursor() As PIROWSET
	Attribute ListCursor.VB_MemberFlags = "40"
	Property Let ListIndex(ByRef RHS As Variant)
	Property Get ListIndex() As Variant
	Property Let ListRows(ByVal RHS As Long)
	Property Get ListRows() As Long
	Property Let ListStyle(ByVal RHS As fmListStyle)
	Property Get ListStyle() As fmListStyle
	Property Let ListWidth(ByRef RHS As Variant)
	Property Get ListWidth() As Variant
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let MatchEntry(ByVal RHS As fmMatchEntry)
	Property Get MatchEntry() As fmMatchEntry
	Property Get MatchFound() As Boolean
	Property Let MatchRequired(ByVal RHS As Boolean)
	Property Get MatchRequired() As Boolean
	Property Let MaxLength(ByVal RHS As Long)
	Property Get MaxLength() As Long
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let SelectionMargin(ByVal RHS As Boolean)
	Property Get SelectionMargin() As Boolean
	Property Let SelLength(ByVal RHS As Long)
	Property Get SelLength() As Long
	Property Let SelStart(ByVal RHS As Long)
	Property Get SelStart() As Long
	Property Let SelText(ByVal RHS As String)
	Property Get SelText() As String
	Property Let ShowDropButtonWhen(ByVal RHS As fmShowDropButtonWhen)
	Property Get ShowDropButtonWhen() As fmShowDropButtonWhen
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
	Property Let Style(ByVal RHS As fmStyle)
	Property Get Style() As fmStyle
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
	Property Let TextAlign(ByVal RHS As fmTextAlign)
	Property Get TextAlign() As fmTextAlign
	Property Let TextColumn(ByRef RHS As Variant)
	Property Get TextColumn() As Variant
	Property Get TextLength() As Long
	Property Let TopIndex(ByRef RHS As Variant)
	Property Get TopIndex() As Variant
	Property Get Valid() As Boolean
	Attribute Valid.VB_MemberFlags = "40"
	Property Let Value(ByRef RHS As Variant)
	Property Get Value() As Variant
	Attribute Value.VB_UserMemId = 0
	Property Get Column(Optional ByRef pvargColumn As Variant, Optional ByRef pvargIndex As Variant) As Variant
	Property Let Column(Optional ByRef pvargColumn As Variant, Optional ByRef pvargIndex As Variant, Optional ByRef RHS As Variant)
	Property Get List(Optional ByRef pvargIndex As Variant, Optional ByRef pvargColumn As Variant) As Variant
	Property Let List(Optional ByRef pvargIndex As Variant, Optional ByRef pvargColumn As Variant, Optional ByRef RHS As Variant)
	Sub AddItem(Optional ByRef pvargItem As Variant, Optional ByRef pvargIndex As Variant)
	Sub Clear()
	Sub DropDown()
	Sub RemoveItem(ByRef pvargIndex As Variant)
	Sub Copy()
	Sub Cut()
	Sub Paste()
	Property Let IMEMode(ByVal RHS As fmIMEMode)
	Property Get IMEMode() As fmIMEMode
	Property Let EnterFieldBehavior(ByVal RHS As fmEnterFieldBehavior)
	Property Get EnterFieldBehavior() As fmEnterFieldBehavior
	Property Let DragBehavior(ByVal RHS As fmDragBehavior)
	Property Get DragBehavior() As fmDragBehavior
	Property Get DisplayStyle() As fmDisplayStyle
	Attribute DisplayStyle.VB_MemberFlags = "40"
End Class

Class MdcCheckBoxEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class MdcOptionButtonEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class MdcToggleButtonEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Click()
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class CheckBox
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let Accelerator(ByVal RHS As String)
	Property Get Accelerator() As String
	Property Let Alignment(ByVal RHS As fmAlignment)
	Property Get Alignment() As fmAlignment
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BordersSuppress(ByVal RHS As Boolean)
	Property Get BordersSuppress() As Boolean
	Attribute BordersSuppress.VB_MemberFlags = "40"
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let MultiSelect(ByVal RHS As fmMultiSelect)
	Property Get MultiSelect() As fmMultiSelect
	Attribute MultiSelect.VB_MemberFlags = "40"
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PicturePosition(ByVal RHS As fmPicturePosition)
	Property Get PicturePosition() As fmPicturePosition
	Property Let SpecialEffect(ByVal RHS As fmButtonEffect)
	Property Get SpecialEffect() As fmButtonEffect
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Get Valid() As Boolean
	Attribute Valid.VB_MemberFlags = "40"
	Property Let Value(ByRef RHS As Variant)
	Property Get Value() As Variant
	Attribute Value.VB_UserMemId = 0
	Property Let WordWrap(ByVal RHS As Boolean)
	Property Get WordWrap() As Boolean
	Property Get DisplayStyle() As fmDisplayStyle
	Attribute DisplayStyle.VB_MemberFlags = "40"
	Property Let GroupName(ByVal RHS As String)
	Property Get GroupName() As String
	Property Let TextAlign(ByVal RHS As fmTextAlign)
	Property Get TextAlign() As fmTextAlign
End Class

Class OptionButton
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let Accelerator(ByVal RHS As String)
	Property Get Accelerator() As String
	Property Let Alignment(ByVal RHS As fmAlignment)
	Property Get Alignment() As fmAlignment
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BordersSuppress(ByVal RHS As Boolean)
	Property Get BordersSuppress() As Boolean
	Attribute BordersSuppress.VB_MemberFlags = "40"
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let MultiSelect(ByVal RHS As fmMultiSelect)
	Property Get MultiSelect() As fmMultiSelect
	Attribute MultiSelect.VB_MemberFlags = "40"
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PicturePosition(ByVal RHS As fmPicturePosition)
	Property Get PicturePosition() As fmPicturePosition
	Property Let SpecialEffect(ByVal RHS As fmButtonEffect)
	Property Get SpecialEffect() As fmButtonEffect
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Get Valid() As Boolean
	Attribute Valid.VB_MemberFlags = "40"
	Property Let Value(ByRef RHS As Variant)
	Property Get Value() As Variant
	Attribute Value.VB_UserMemId = 0
	Property Let WordWrap(ByVal RHS As Boolean)
	Property Get WordWrap() As Boolean
	Property Get DisplayStyle() As fmDisplayStyle
	Attribute DisplayStyle.VB_MemberFlags = "40"
	Property Let GroupName(ByVal RHS As String)
	Property Get GroupName() As String
	Property Let TextAlign(ByVal RHS As fmTextAlign)
	Property Get TextAlign() As fmTextAlign
End Class

Class ToggleButton
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Click()
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let Accelerator(ByVal RHS As String)
	Property Get Accelerator() As String
	Property Let Alignment(ByVal RHS As fmAlignment)
	Property Get Alignment() As fmAlignment
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BordersSuppress(ByVal RHS As Boolean)
	Property Get BordersSuppress() As Boolean
	Attribute BordersSuppress.VB_MemberFlags = "40"
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let MultiSelect(ByVal RHS As fmMultiSelect)
	Property Get MultiSelect() As fmMultiSelect
	Attribute MultiSelect.VB_MemberFlags = "40"
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PicturePosition(ByVal RHS As fmPicturePosition)
	Property Get PicturePosition() As fmPicturePosition
	Property Let SpecialEffect(ByVal RHS As fmButtonEffect)
	Property Get SpecialEffect() As fmButtonEffect
	Property Let TripleState(ByVal RHS As Boolean)
	Property Get TripleState() As Boolean
	Property Get Valid() As Boolean
	Attribute Valid.VB_MemberFlags = "40"
	Property Let Value(ByRef RHS As Variant)
	Property Get Value() As Variant
	Attribute Value.VB_UserMemId = 0
	Property Let WordWrap(ByVal RHS As Boolean)
	Property Get WordWrap() As Boolean
	Property Get DisplayStyle() As fmDisplayStyle
	Attribute DisplayStyle.VB_MemberFlags = "40"
	Property Let GroupName(ByVal RHS As String)
	Property Get GroupName() As String
	Property Let TextAlign(ByVal RHS As fmTextAlign)
	Property Get TextAlign() As fmTextAlign
End Class

Class NewFont
	Attribute VB_Creatable = True
	Implements stdole.IUnknown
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

Class ScrollbarEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub Scroll()
End Class

Class ScrollBar
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event Scroll()
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let Value(ByVal RHS As Long)
	Property Get Value() As Long
	Attribute Value.VB_UserMemId = 0
	Property Let Min(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Max() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get SmallChange() As Long
	Property Let LargeChange(ByVal RHS As Long)
	Property Get LargeChange() As Long
	Property Let ProportionalThumb(ByVal RHS As Boolean)
	Property Get ProportionalThumb() As Boolean
	Property Let Orientation(ByVal RHS As fmOrientation)
	Property Get Orientation() As fmOrientation
	Property Let Delay(ByVal RHS As Long)
	Property Get Delay() As Long
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
End Class

Class TabStripEvents
	Sub BeforeDragOver(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Click(ByVal Index As Long)
	Sub DblClick(ByVal Index As Long, ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class TabStrip
	Event BeforeDragOver(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Click(ByVal Index As Long)
	Event DblClick(ByVal Index As Long, ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let MultiRow(ByVal RHS As Boolean)
	Property Get MultiRow() As Boolean
	Property Let Style(ByVal RHS As fmTabStyle)
	Property Get Style() As fmTabStyle
	Property Let TabOrientation(ByVal RHS As fmTabOrientation)
	Property Get TabOrientation() As fmTabOrientation
	Sub [_SetTabFixedWidth](ByVal TabFixedWidth As Long)
	Sub [_GetTabFixedWidth](ByRef TabFixedWidth As Long)
	Sub [_SetTabFixedHeight](ByVal TabFixedHeight As Long)
	Sub [_GetTabFixedHeight](ByRef TabFixedHeight As Long)
	Sub [_GetClientTop](ByRef ClientTop As Long)
	Property Get ClientTop() As Single
	Sub [_GetClientLeft](ByRef ClientLeft As Long)
	Property Get ClientLeft() As Single
	Sub [_GetClientWidth](ByRef ClientWidth As Long)
	Property Get ClientWidth() As Single
	Sub [_GetClientHeight](ByRef ClientHeight As Long)
	Property Get ClientHeight() As Single
	Property Get Tabs() As Tabs
	Attribute Tabs.VB_UserMemId = 0
	Property Get SelectedItem() As [Tab]
	Property Let Value(ByVal RHS As Long)
	Property Get Value() As Long
	Property Let TabFixedWidth(ByVal RHS As Single)
	Property Get TabFixedWidth() As Single
	Property Let TabFixedHeight(ByVal RHS As Single)
	Property Get TabFixedHeight() As Single
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
End Class

Class SpinbuttonEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub SpinUp()
	Sub SpinDown()
End Class

Class SpinButton
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event SpinUp()
	Event SpinDown()
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let Value(ByVal RHS As Long)
	Property Get Value() As Long
	Attribute Value.VB_UserMemId = 0
	Property Let Min(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Max() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get SmallChange() As Long
	Property Let Orientation(ByVal RHS As fmOrientation)
	Property Get Orientation() As fmOrientation
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let Delay(ByVal RHS As Long)
	Property Get Delay() As Long
End Class

Class ImageEvents
	Sub BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Click()
	Attribute Click.VB_MemberFlags = "40"
	Sub DblClick(ByVal Cancel As ReturnBoolean)
	Attribute DblClick.VB_MemberFlags = "40"
	Sub Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
End Class

Class Image
	Attribute VB_Creatable = True
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Click()
	Attribute Click.VB_MemberFlags = "40"
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Attribute DblClick.VB_MemberFlags = "40"
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let PictureSizeMode(ByVal RHS As fmPictureSizeMode)
	Property Get PictureSizeMode() As fmPictureSizeMode
	Property Let PictureAlignment(ByVal RHS As fmPictureAlignment)
	Property Get PictureAlignment() As fmPictureAlignment
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PictureTiling() As Boolean
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
End Class

Class WHTMLControlEvents
	Sub Click()
End Class

Class WHTMLControlEvents1
	Sub Click()
End Class

Class WHTMLControlEvents2
	Sub Click()
End Class

Class WHTMLControlEvents3
	Sub Click()
End Class

Class WHTMLControlEvents4
	Sub Click()
End Class

Class WHTMLControlEvents5
	Sub Click()
End Class

Class WHTMLControlEvents6
	Sub Click()
End Class

Class WHTMLControlEvents7
	Sub Click()
End Class

Class WHTMLControlEvents9
	Sub Click()
End Class

Class WHTMLControlEvents10
	Sub Click()
End Class

Class HTMLSubmit
	Event Click()
	Property Let Action(ByVal RHS As String)
	Property Get Action() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Encoding(ByVal RHS As String)
	Property Get Encoding() As String
	Property Let Method(ByVal RHS As String)
	Property Get Method() As String
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
End Class

Class HTMLImage
	Event Click()
	Property Let Action(ByVal RHS As String)
	Property Get Action() As String
	Property Let Source(ByVal RHS As String)
	Property Get Source() As String
	Property Let Encoding(ByVal RHS As String)
	Property Get Encoding() As String
	Property Let Method(ByVal RHS As String)
	Property Get Method() As String
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
End Class

Class HTMLReset
	Event Click()
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
End Class

Class HTMLCheckbox
	Event Click()
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let Value(ByVal RHS As String)
	Property Get Value() As String
	Property Let Checked(ByVal RHS As Boolean)
	Property Get Checked() As Boolean
	Attribute Checked.VB_UserMemId = 0
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
End Class

Class HTMLOption
	Event Click()
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let Value(ByVal RHS As String)
	Property Get Value() As String
	Property Let Checked(ByVal RHS As Boolean)
	Property Get Checked() As Boolean
	Attribute Checked.VB_UserMemId = 0
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
	Property Get DisplayStyle() As fmDisplayStyle
	Attribute DisplayStyle.VB_MemberFlags = "40"
End Class

Class HTMLText
	Event Click()
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let Value(ByVal RHS As String)
	Property Get Value() As String
	Attribute Value.VB_UserMemId = 0
	Property Let MaxLength(ByVal RHS As Long)
	Property Get MaxLength() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Width() As Long
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
End Class

Class HTMLHidden
	Event Click()
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let Value(ByVal RHS As String)
	Property Get Value() As String
	Attribute Value.VB_UserMemId = 0
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
End Class

Class HTMLPassword
	Event Click()
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let Value(ByVal RHS As String)
	Property Get Value() As String
	Attribute Value.VB_UserMemId = 0
	Property Let MaxLength(ByVal RHS As Long)
	Property Get MaxLength() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Width() As Long
	Property Let HTMLType(ByVal RHS As String)
	Property Get HTMLType() As String
	Attribute HTMLType.VB_MemberFlags = "40"
End Class

Class HTMLSelect
	Event Click()
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let Values(ByRef RHS As Variant)
	Property Get Values() As Variant
	Property Let DisplayValues(ByRef RHS As Variant)
	Property Get DisplayValues() As Variant
	Property Let Selected(ByVal RHS As String)
	Property Get Selected() As String
	Property Let MultiSelect(ByVal RHS As Boolean)
	Property Get MultiSelect() As Boolean
	Property Let Size(ByVal RHS As Long)
	Property Get Size() As Long
End Class

Class HTMLTextArea
	Event Click()
	Property Let HTMLName(ByVal RHS As String)
	Property Get HTMLName() As String
	Property Let Value(ByVal RHS As String)
	Property Get Value() As String
	Attribute Value.VB_UserMemId = 0
	Property Let Rows(ByVal RHS As Long)
	Property Get Rows() As Long
	Property Let Columns(ByVal RHS As Long)
	Property Get Columns() As Long
	Property Let WordWrap(ByVal RHS As String)
	Property Get WordWrap() As String
End Class

Enum fmTransitionEffect
	fmTransitionEffectNone = 0
	fmTransitionEffectCoverUp = 1
	fmTransitionEffectCoverRightUp = 2
	fmTransitionEffectCoverRight = 3
	fmTransitionEffectCoverRightDown = 4
	fmTransitionEffectCoverDown = 5
	fmTransitionEffectCoverLeftDown = 6
	fmTransitionEffectCoverLeft = 7
	fmTransitionEffectCoverLeftUp = 8
	fmTransitionEffectPushUp = 9
	fmTransitionEffectPushRight = 10
	fmTransitionEffectPushDown = 11
	fmTransitionEffectPushLeft = 12
End Enum

Alias IPage As Page

Class Pages
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal varg As Variant) As Object
	Attribute Item.VB_UserMemId = 0
	Function Enum() As Any
	Function Add(Optional ByVal bstrName As Variant, Optional ByVal bstrCaption As Variant, Optional ByVal lIndex As Variant) As Page
	Function [_AddCtrl](ByRef clsid As Long, ByVal bstrName As String, ByVal bstrCaption As String) As Page
	Function [_InsertCtrl](ByRef clsid As Long, ByVal bstrName As String, ByVal bstrCaption As String, ByVal lIndex As Long) As Page
	Function [_GetItemByIndex](ByVal lIndex As Long) As Control
	Function [_GetItemByName](ByVal pstrName As String) As Control
	Sub Remove(ByVal varg As Variant)
	Sub Clear()
End Class

Alias IMultiPage As MultiPage

Class MultiPageEvents
	Sub AddControl(ByVal Index As Long, ByVal Control As Control)
	Sub BeforeDragOver(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal State As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub BeforeDropOrPaste(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Sub Change()
	Sub Click(ByVal Index As Long)
	Sub DblClick(ByVal Index As Long, ByVal Cancel As ReturnBoolean)
	Sub Error(ByVal Index As Long, ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Sub KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub KeyPress(ByVal KeyAscii As ReturnInteger)
	Sub KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Sub Layout(ByVal Index As Long)
	Sub MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseMove(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Sub RemoveControl(ByVal Index As Long, ByVal Control As Control)
	Sub Scroll(ByVal Index As Long, ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)
	Sub Zoom(ByVal Index As Long, ByRef Percent As Integer)
End Class

Class MultiPage
	Event AddControl(ByVal Index As Long, ByVal Control As Control)
	Event BeforeDragOver(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal State As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Index As Long, ByVal Cancel As ReturnBoolean, ByVal Control As Control, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Change()
	Event Click(ByVal Index As Long)
	Event DblClick(ByVal Index As Long, ByVal Cancel As ReturnBoolean)
	Event Error(ByVal Index As Long, ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event KeyDown(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event KeyPress(ByVal KeyAscii As ReturnInteger)
	Event KeyUp(ByVal KeyCode As ReturnInteger, ByVal Shift As Integer)
	Event Layout(ByVal Index As Long)
	Event MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event RemoveControl(ByVal Index As Long, ByVal Control As Control)
	Event Scroll(ByVal Index As Long, ByVal ActionX As fmScrollAction, ByVal ActionY As fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As ReturnSingle, ByVal ActualDy As ReturnSingle)
	Event Zoom(ByVal Index As Long, ByRef Percent As Integer)
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let ForeColor(ByVal RHS As OLE_COLOR)
	Property Get ForeColor() As OLE_COLOR
	Property Let [_Font_Reserved](ByVal RHS As Font)
	Attribute [_Font_Reserved].VB_MemberFlags = "40"
	Property Set Font(ByVal RHS As Font)
	Property Get Font() As Font
	Property Let FontName(ByVal RHS As String)
	Property Get FontName() As String
	Attribute FontName.VB_MemberFlags = "40"
	Property Let FontBold(ByVal RHS As Boolean)
	Property Get FontBold() As Boolean
	Attribute FontBold.VB_MemberFlags = "40"
	Property Let FontItalic(ByVal RHS As Boolean)
	Property Get FontItalic() As Boolean
	Attribute FontItalic.VB_MemberFlags = "40"
	Property Let FontUnderline(ByVal RHS As Boolean)
	Property Get FontUnderline() As Boolean
	Attribute FontUnderline.VB_MemberFlags = "40"
	Property Let FontStrikethru(ByVal RHS As Boolean)
	Property Get FontStrikethru() As Boolean
	Attribute FontStrikethru.VB_MemberFlags = "40"
	Property Let FontSize(ByVal RHS As Currency)
	Property Get FontSize() As Currency
	Attribute FontSize.VB_MemberFlags = "40"
	Property Let MultiRow(ByVal RHS As Boolean)
	Property Get MultiRow() As Boolean
	Property Let Style(ByVal RHS As fmTabStyle)
	Property Get Style() As fmTabStyle
	Property Let TabOrientation(ByVal RHS As fmTabOrientation)
	Property Get TabOrientation() As fmTabOrientation
	Sub [_SetTabFixedWidth](ByVal Width As Long)
	Sub [_GetTabFixedWidth](ByRef Width As Long)
	Sub [_SetTabFixedHeight](ByVal Height As Long)
	Sub [_GetTabFixedHeight](ByRef Height As Long)
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Get SelectedItem() As Page
	Property Get Pages() As Pages
	Attribute Pages.VB_UserMemId = 0
	Property Let Value(ByVal RHS As Long)
	Property Get Value() As Long
	Property Let TabFixedWidth(ByVal RHS As Single)
	Property Get TabFixedWidth() As Single
	Property Let TabFixedHeight(ByVal RHS As Single)
	Property Get TabFixedHeight() As Single
	Property Let FontWeight(ByVal RHS As Integer)
	Property Get FontWeight() As Integer
	Attribute FontWeight.VB_MemberFlags = "40"
End Class

Class Page
	Attribute VB_Creatable = True
	Property Get Controls() As Controls
	Attribute Controls.VB_UserMemId = 0
	Property Get Selected() As Controls
	Attribute Selected.VB_MemberFlags = "40"
	Property Get ActiveControl() As Control
	Property Get CanPaste() As Boolean
	Property Get CanRedo() As Boolean
	Property Get CanUndo() As Boolean
	Property Let Cycle(ByVal RHS As fmCycle)
	Property Get Cycle() As fmCycle
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Let ControlTipText(ByVal RHS As String)
	Property Get ControlTipText() As String
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let Index(ByVal RHS As Long)
	Property Get Index() As Long
	Sub [_GetInsideHeight](ByRef InsideHeight As Long)
	Property Get InsideHeight() As Single
	Sub [_GetInsideWidth](ByRef InsideWidth As Long)
	Property Get InsideWidth() As Single
	Property Let KeepScrollBarsVisible(ByVal RHS As fmScrollBars)
	Property Get KeepScrollBarsVisible() As fmScrollBars
	Property Let Name(ByVal RHS As String)
	Property Get Name() As String
	Property Let PictureAlignment(ByVal RHS As fmPictureAlignment)
	Property Get PictureAlignment() As fmPictureAlignment
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let PictureSizeMode(ByVal RHS As fmPictureSizeMode)
	Property Get PictureSizeMode() As fmPictureSizeMode
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PictureTiling() As Boolean
	Property Let ScrollBars(ByVal RHS As fmScrollBars)
	Property Get ScrollBars() As fmScrollBars
	Sub [_SetScrollHeight](ByVal ScrollHeight As Long)
	Sub [_GetScrollHeight](ByRef ScrollHeight As Long)
	Property Let ScrollHeight(ByVal RHS As Single)
	Property Get ScrollHeight() As Single
	Sub [_SetScrollLeft](ByVal ScrollLeft As Long)
	Sub [_GetScrollLeft](ByRef ScrollLeft As Long)
	Property Let ScrollLeft(ByVal RHS As Single)
	Property Get ScrollLeft() As Single
	Sub [_SetScrollTop](ByVal ScrollTop As Long)
	Sub [_GetScrollTop](ByRef ScrollTop As Long)
	Property Let ScrollTop(ByVal RHS As Single)
	Property Get ScrollTop() As Single
	Sub [_SetScrollWidth](ByVal ScrollWidth As Long)
	Sub [_GetScrollWidth](ByRef ScrollWidth As Long)
	Property Let ScrollWidth(ByVal RHS As Single)
	Property Get ScrollWidth() As Single
	Property Let Tag(ByVal RHS As String)
	Property Get Tag() As String
	Property Let TransitionEffect(ByVal RHS As fmTransitionEffect)
	Property Get TransitionEffect() As fmTransitionEffect
	Property Let TransitionPeriod(ByVal RHS As Long)
	Property Get TransitionPeriod() As Long
	Property Let VerticalScrollBarSide(ByVal RHS As fmVerticalScrollBarSide)
	Property Get VerticalScrollBarSide() As fmVerticalScrollBarSide
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Zoom(ByVal RHS As Integer)
	Property Get Zoom() As Integer
	Property Let DesignMode(ByVal RHS As fmMode)
	Property Get DesignMode() As fmMode
	Attribute DesignMode.VB_MemberFlags = "40"
	Property Let ShowToolbox(ByVal RHS As fmMode)
	Property Get ShowToolbox() As fmMode
	Attribute ShowToolbox.VB_MemberFlags = "40"
	Property Let ShowGridDots(ByVal RHS As fmMode)
	Property Get ShowGridDots() As fmMode
	Attribute ShowGridDots.VB_MemberFlags = "40"
	Property Let SnapToGrid(ByVal RHS As fmMode)
	Property Get SnapToGrid() As fmMode
	Attribute SnapToGrid.VB_MemberFlags = "40"
	Property Let GridX(ByVal RHS As Single)
	Property Get GridX() As Single
	Attribute GridX.VB_MemberFlags = "40"
	Sub [_SetGridX](ByVal GridX As Long)
	Sub [_GetGridX](ByRef GridX As Long)
	Property Let GridY(ByVal RHS As Single)
	Property Get GridY() As Single
	Attribute GridY.VB_MemberFlags = "40"
	Sub [_SetGridY](ByVal GridY As Long)
	Sub [_GetGridY](ByRef GridY As Long)
	Sub Copy()
	Sub Cut()
	Sub Paste()
	Sub RedoAction()
	Sub Repaint()
	Sub Scroll(Optional ByVal xAction As Variant, Optional ByVal yAction As Variant)
	Sub SetDefaultTabOrder()
	Sub UndoAction()
	Property Let Accelerator(ByVal RHS As String)
	Property Get Accelerator() As String
	Property Get Parent() As Object
End Class

Enum fmListBoxStyles
	[_fmListBoxStylesNone] = 0
	[_fmListBoxStylesListBox] = 1
	[_fmListBoxStylesComboBox] = 2
End Enum

Enum fmRepeatDirection
	[_fmRepeatDirectionHorizontal] = 0
	[_fmRepeatDirectionVertical] = 1
End Enum

Enum fmEnAutoSize
	[_fmEnAutoSizeNone] = 0
	[_fmEnAutoSizeHorizontal] = 1
	[_fmEnAutoSizeVertical] = 2
	[_fmEnAutoSizeBoth] = 3
End Enum

Alias TextBox2 As TextBox
Alias CommandButton2 As CommandButton

Class Image2
	Attribute VB_Creatable = True
	Event BeforeDragOver(ByVal Cancel As ReturnBoolean, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As fmDragState, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event BeforeDropOrPaste(ByVal Cancel As ReturnBoolean, ByVal Action As fmAction, ByVal Data As DataObject, ByVal X As Single, ByVal Y As Single, ByVal Effect As ReturnEffect, ByVal Shift As Integer)
	Event Click()
	Attribute Click.VB_MemberFlags = "40"
	Event DblClick(ByVal Cancel As ReturnBoolean)
	Attribute DblClick.VB_MemberFlags = "40"
	Event Error(ByVal Number As Integer, ByVal Description As ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As ReturnBoolean)
	Event MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Enabled() As Boolean
	Property Let MousePointer(ByVal RHS As fmMousePointer)
	Property Get MousePointer() As fmMousePointer
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get AutoSize() As Boolean
	Property Let BackColor(ByVal RHS As OLE_COLOR)
	Property Get BackColor() As OLE_COLOR
	Property Let BackStyle(ByVal RHS As fmBackStyle)
	Property Get BackStyle() As fmBackStyle
	Property Let BorderColor(ByVal RHS As OLE_COLOR)
	Property Get BorderColor() As OLE_COLOR
	Property Let BorderStyle(ByVal RHS As fmBorderStyle)
	Property Get BorderStyle() As fmBorderStyle
	Property Let Picture(ByVal RHS As stdole.Picture)
	Property Set Picture(ByVal RHS As stdole.Picture)
	Property Get Picture() As stdole.Picture
	Property Let MouseIcon(ByVal RHS As stdole.Picture)
	Property Set MouseIcon(ByVal RHS As stdole.Picture)
	Property Get MouseIcon() As stdole.Picture
	Property Let PictureSizeMode(ByVal RHS As fmPictureSizeMode)
	Property Get PictureSizeMode() As fmPictureSizeMode
	Property Let PictureAlignment(ByVal RHS As fmPictureAlignment)
	Property Get PictureAlignment() As fmPictureAlignment
	Property Let PictureTiling(ByVal RHS As Boolean)
	Property Get PictureTiling() As Boolean
	Property Let SpecialEffect(ByVal RHS As fmSpecialEffect)
	Property Get SpecialEffect() As fmSpecialEffect
End Class

Alias Label2 As Label
Alias ScrollBar2 As ScrollBar
Alias SpinButton2 As SpinButton
Alias TabStrip2 As TabStrip
Alias ListBox2 As ListBox
Alias ComboBox2 As ComboBox
Alias CheckBox2 As CheckBox
Alias OptionButton2 As OptionButton
Alias ToggleButton2 As ToggleButton
Alias UserForm2 As UserForm
Alias Frame2 As Frame
Alias DataObject2 As DataObject
Alias MultiPage2 As MultiPage
Alias HTMLSubmit2 As HTMLSubmit
Alias HTMLImage2 As HTMLImage
Alias HTMLReset2 As HTMLReset
Alias HTMLCheckbox2 As HTMLCheckbox
Alias HTMLOption2 As HTMLOption
Alias HTMLText2 As HTMLText
Alias HTMLHidden2 As HTMLHidden
Alias HTMLPassword2 As HTMLPassword
Alias HTMLSelect2 As HTMLSelect
Alias HTMLTextArea2 As HTMLTextArea
