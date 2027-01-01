' Written by parser/vba-check/data/read-libraries.ps1
Attribute VB_Name = "Excel"
Attribute Lib_Guid = "{00020813-0000-0000-C000-000000000046}"
Attribute Lib_Version = "1.9"
Attribute Lib_Closed = True

Class Adjustments
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As Single
	Property Let Item(ByVal Index As Long, ByVal RHS As Single)
	Attribute Item.VB_UserMemId = 0
End Class

Class CalloutFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub AutomaticLength()
	Sub CustomDrop(ByVal Drop As Single)
	Sub CustomLength(ByVal Length As Single)
	Sub PresetDrop(ByVal DropType As Office.MsoCalloutDropType)
	Property Get Accent() As Office.MsoTriState
	Property Let Accent(ByVal RHS As Office.MsoTriState)
	Property Get Angle() As Office.MsoCalloutAngleType
	Property Let Angle(ByVal RHS As Office.MsoCalloutAngleType)
	Property Get AutoAttach() As Office.MsoTriState
	Property Let AutoAttach(ByVal RHS As Office.MsoTriState)
	Property Get AutoLength() As Office.MsoTriState
	Property Get Border() As Office.MsoTriState
	Property Let Border(ByVal RHS As Office.MsoTriState)
	Property Get Drop() As Single
	Property Get DropType() As Office.MsoCalloutDropType
	Property Get Gap() As Single
	Property Let Gap(ByVal RHS As Single)
	Property Get Length() As Single
	Property Get Type() As Office.MsoCalloutType
	Property Let Type(ByVal RHS As Office.MsoCalloutType)
End Class

Class ColorFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get RGB() As Office.MsoRGBType
	Property Let RGB(ByVal RHS As Office.MsoRGBType)
	Attribute RGB.VB_UserMemId = 0
	Property Get SchemeColor() As Long
	Property Let SchemeColor(ByVal RHS As Long)
	Property Get Type() As Office.MsoColorType
	Property Get TintAndShade() As Single
	Property Let TintAndShade(ByVal RHS As Single)
	Property Get ObjectThemeColor() As Office.MsoThemeColorIndex
	Property Let ObjectThemeColor(ByVal RHS As Office.MsoThemeColorIndex)
	Property Get Brightness() As Single
	Property Let Brightness(ByVal RHS As Single)
End Class

Class LineFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get BackColor() As ColorFormat
	Property Let BackColor(ByVal RHS As ColorFormat)
	Property Get BeginArrowheadLength() As Office.MsoArrowheadLength
	Property Let BeginArrowheadLength(ByVal RHS As Office.MsoArrowheadLength)
	Property Get BeginArrowheadStyle() As Office.MsoArrowheadStyle
	Property Let BeginArrowheadStyle(ByVal RHS As Office.MsoArrowheadStyle)
	Property Get BeginArrowheadWidth() As Office.MsoArrowheadWidth
	Property Let BeginArrowheadWidth(ByVal RHS As Office.MsoArrowheadWidth)
	Property Get DashStyle() As Office.MsoLineDashStyle
	Property Let DashStyle(ByVal RHS As Office.MsoLineDashStyle)
	Property Get EndArrowheadLength() As Office.MsoArrowheadLength
	Property Let EndArrowheadLength(ByVal RHS As Office.MsoArrowheadLength)
	Property Get EndArrowheadStyle() As Office.MsoArrowheadStyle
	Property Let EndArrowheadStyle(ByVal RHS As Office.MsoArrowheadStyle)
	Property Get EndArrowheadWidth() As Office.MsoArrowheadWidth
	Property Let EndArrowheadWidth(ByVal RHS As Office.MsoArrowheadWidth)
	Property Get ForeColor() As ColorFormat
	Property Let ForeColor(ByVal RHS As ColorFormat)
	Property Get Pattern() As Office.MsoPatternType
	Property Let Pattern(ByVal RHS As Office.MsoPatternType)
	Property Get Style() As Office.MsoLineStyle
	Property Let Style(ByVal RHS As Office.MsoLineStyle)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Property Get Weight() As Single
	Property Let Weight(ByVal RHS As Single)
	Property Get InsetPen() As Office.MsoTriState
	Property Let InsetPen(ByVal RHS As Office.MsoTriState)
End Class

Class ShapeNode
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get EditingType() As Office.MsoEditingType
	Property Get Points() As Variant
	Property Get SegmentType() As Office.MsoSegmentType
End Class

Class ShapeNodes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ShapeNode
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Delete(ByVal Index As Long)
	Sub Insert(ByVal Index As Long, ByVal SegmentType As Office.MsoSegmentType, ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single, Optional ByVal X2 As Single, Optional ByVal Y2 As Single, Optional ByVal X3 As Single, Optional ByVal Y3 As Single)
	Sub SetEditingType(ByVal Index As Long, ByVal EditingType As Office.MsoEditingType)
	Sub SetPosition(ByVal Index As Long, ByVal X1 As Single, ByVal Y1 As Single)
	Sub SetSegmentType(ByVal Index As Long, ByVal SegmentType As Office.MsoSegmentType)
End Class

Class PictureFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub IncrementBrightness(ByVal Increment As Single)
	Sub IncrementContrast(ByVal Increment As Single)
	Property Get Brightness() As Single
	Property Let Brightness(ByVal RHS As Single)
	Property Get ColorType() As Office.MsoPictureColorType
	Property Let ColorType(ByVal RHS As Office.MsoPictureColorType)
	Property Get Contrast() As Single
	Property Let Contrast(ByVal RHS As Single)
	Property Get CropBottom() As Single
	Property Let CropBottom(ByVal RHS As Single)
	Property Get CropLeft() As Single
	Property Let CropLeft(ByVal RHS As Single)
	Property Get CropRight() As Single
	Property Let CropRight(ByVal RHS As Single)
	Property Get CropTop() As Single
	Property Let CropTop(ByVal RHS As Single)
	Property Get TransparencyColor() As Office.MsoRGBType
	Property Let TransparencyColor(ByVal RHS As Office.MsoRGBType)
	Property Get TransparentBackground() As Office.MsoTriState
	Property Let TransparentBackground(ByVal RHS As Office.MsoTriState)
	Property Get Crop() As Office.Crop
End Class

Class ShadowFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub IncrementOffsetX(ByVal Increment As Single)
	Sub IncrementOffsetY(ByVal Increment As Single)
	Property Get ForeColor() As ColorFormat
	Property Let ForeColor(ByVal RHS As ColorFormat)
	Property Get Obscured() As Office.MsoTriState
	Property Let Obscured(ByVal RHS As Office.MsoTriState)
	Property Get OffsetX() As Single
	Property Let OffsetX(ByVal RHS As Single)
	Property Get OffsetY() As Single
	Property Let OffsetY(ByVal RHS As Single)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Type() As Office.MsoShadowType
	Property Let Type(ByVal RHS As Office.MsoShadowType)
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Property Get Style() As Office.MsoShadowStyle
	Property Let Style(ByVal RHS As Office.MsoShadowStyle)
	Property Get Blur() As Single
	Property Let Blur(ByVal RHS As Single)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get RotateWithShape() As Office.MsoTriState
	Property Let RotateWithShape(ByVal RHS As Office.MsoTriState)
End Class

Class TextEffectFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub ToggleVerticalText()
	Property Get Alignment() As Office.MsoTextEffectAlignment
	Property Let Alignment(ByVal RHS As Office.MsoTextEffectAlignment)
	Property Get FontBold() As Office.MsoTriState
	Property Let FontBold(ByVal RHS As Office.MsoTriState)
	Property Get FontItalic() As Office.MsoTriState
	Property Let FontItalic(ByVal RHS As Office.MsoTriState)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Single
	Property Let FontSize(ByVal RHS As Single)
	Property Get KernedPairs() As Office.MsoTriState
	Property Let KernedPairs(ByVal RHS As Office.MsoTriState)
	Property Get NormalizedHeight() As Office.MsoTriState
	Property Let NormalizedHeight(ByVal RHS As Office.MsoTriState)
	Property Get PresetShape() As Office.MsoPresetTextEffectShape
	Property Let PresetShape(ByVal RHS As Office.MsoPresetTextEffectShape)
	Property Get PresetTextEffect() As Office.MsoPresetTextEffect
	Property Let PresetTextEffect(ByVal RHS As Office.MsoPresetTextEffect)
	Property Get RotatedChars() As Office.MsoTriState
	Property Let RotatedChars(ByVal RHS As Office.MsoTriState)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Tracking() As Single
	Property Let Tracking(ByVal RHS As Single)
End Class

Class ThreeDFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub IncrementRotationX(ByVal Increment As Single)
	Sub IncrementRotationY(ByVal Increment As Single)
	Sub ResetRotation()
	Sub SetThreeDFormat(ByVal PresetThreeDFormat As Office.MsoPresetThreeDFormat)
	Sub SetExtrusionDirection(ByVal PresetExtrusionDirection As Office.MsoPresetExtrusionDirection)
	Property Get Depth() As Single
	Property Let Depth(ByVal RHS As Single)
	Property Get ExtrusionColor() As ColorFormat
	Property Get ExtrusionColorType() As Office.MsoExtrusionColorType
	Property Let ExtrusionColorType(ByVal RHS As Office.MsoExtrusionColorType)
	Property Get Perspective() As Office.MsoTriState
	Property Let Perspective(ByVal RHS As Office.MsoTriState)
	Property Get PresetExtrusionDirection() As Office.MsoPresetExtrusionDirection
	Property Get PresetLightingDirection() As Office.MsoPresetLightingDirection
	Property Let PresetLightingDirection(ByVal RHS As Office.MsoPresetLightingDirection)
	Property Get PresetLightingSoftness() As Office.MsoPresetLightingSoftness
	Property Let PresetLightingSoftness(ByVal RHS As Office.MsoPresetLightingSoftness)
	Property Get PresetMaterial() As Office.MsoPresetMaterial
	Property Let PresetMaterial(ByVal RHS As Office.MsoPresetMaterial)
	Property Get PresetThreeDFormat() As Office.MsoPresetThreeDFormat
	Property Get RotationX() As Single
	Property Let RotationX(ByVal RHS As Single)
	Property Get RotationY() As Single
	Property Let RotationY(ByVal RHS As Single)
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Sub SetPresetCamera(ByVal PresetCamera As Office.MsoPresetCamera)
	Sub IncrementRotationZ(ByVal Increment As Single)
	Sub IncrementRotationHorizontal(ByVal Increment As Single)
	Sub IncrementRotationVertical(ByVal Increment As Single)
	Property Get PresetLighting() As Office.MsoLightRigType
	Property Let PresetLighting(ByVal RHS As Office.MsoLightRigType)
	Property Get Z() As Single
	Property Let Z(ByVal RHS As Single)
	Property Get BevelTopType() As Office.MsoBevelType
	Property Let BevelTopType(ByVal RHS As Office.MsoBevelType)
	Property Get BevelTopInset() As Single
	Property Let BevelTopInset(ByVal RHS As Single)
	Property Get BevelTopDepth() As Single
	Property Let BevelTopDepth(ByVal RHS As Single)
	Property Get BevelBottomType() As Office.MsoBevelType
	Property Let BevelBottomType(ByVal RHS As Office.MsoBevelType)
	Property Get BevelBottomInset() As Single
	Property Let BevelBottomInset(ByVal RHS As Single)
	Property Get BevelBottomDepth() As Single
	Property Let BevelBottomDepth(ByVal RHS As Single)
	Property Get PresetCamera() As Office.MsoPresetCamera
	Property Get RotationZ() As Single
	Property Let RotationZ(ByVal RHS As Single)
	Property Get ContourWidth() As Single
	Property Let ContourWidth(ByVal RHS As Single)
	Property Get ContourColor() As ColorFormat
	Property Get FieldOfView() As Single
	Property Let FieldOfView(ByVal RHS As Single)
	Property Get ProjectText() As Office.MsoTriState
	Property Let ProjectText(ByVal RHS As Office.MsoTriState)
	Property Get LightAngle() As Single
	Property Let LightAngle(ByVal RHS As Single)
End Class

Class FillFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Background()
	Attribute Background.VB_MemberFlags = "40"
	Sub OneColorGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long, ByVal Degree As Single)
	Sub Patterned(ByVal Pattern As Office.MsoPatternType)
	Sub PresetGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long, ByVal PresetGradientType As Office.MsoPresetGradientType)
	Sub PresetTextured(ByVal PresetTexture As Office.MsoPresetTexture)
	Sub Solid()
	Sub TwoColorGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long)
	Sub UserPicture(ByVal PictureFile As String)
	Sub UserTextured(ByVal TextureFile As String)
	Property Get BackColor() As ColorFormat
	Property Let BackColor(ByVal RHS As ColorFormat)
	Property Get ForeColor() As ColorFormat
	Property Let ForeColor(ByVal RHS As ColorFormat)
	Property Get GradientColorType() As Office.MsoGradientColorType
	Property Get GradientDegree() As Single
	Property Get GradientStyle() As Office.MsoGradientStyle
	Property Get GradientVariant() As Long
	Property Get Pattern() As Office.MsoPatternType
	Property Get PresetGradientType() As Office.MsoPresetGradientType
	Property Get PresetTexture() As Office.MsoPresetTexture
	Property Get TextureName() As String
	Property Get TextureType() As Office.MsoTextureType
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Type() As Office.MsoFillType
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Property Get GradientStops() As Office.GradientStops
	Property Get TextureOffsetX() As Single
	Property Let TextureOffsetX(ByVal RHS As Single)
	Property Get TextureOffsetY() As Single
	Property Let TextureOffsetY(ByVal RHS As Single)
	Property Get TextureAlignment() As Office.MsoTextureAlignment
	Property Let TextureAlignment(ByVal RHS As Office.MsoTextureAlignment)
	Property Get TextureHorizontalScale() As Single
	Property Let TextureHorizontalScale(ByVal RHS As Single)
	Property Get TextureVerticalScale() As Single
	Property Let TextureVerticalScale(ByVal RHS As Single)
	Property Get TextureTile() As Office.MsoTriState
	Property Let TextureTile(ByVal RHS As Office.MsoTriState)
	Property Get RotateWithObject() As Office.MsoTriState
	Property Let RotateWithObject(ByVal RHS As Office.MsoTriState)
	Property Get PictureEffects() As Office.PictureEffects
	Property Get GradientAngle() As Single
	Property Let GradientAngle(ByVal RHS As Single)
End Class

Class DiagramNodes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As DiagramNode
	Attribute Item.VB_UserMemId = 0
	Sub SelectAll()
	Property Get Parent() As Object
	Property Get Count() As Long
End Class

Class DiagramNodeChildren
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As DiagramNode
	Attribute Item.VB_UserMemId = 0
	Function AddNode(Optional ByVal Index As Variant, Optional ByVal nodeType As Office.MsoDiagramNodeType) As DiagramNode
	Sub SelectAll()
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get FirstChild() As DiagramNode
	Property Get LastChild() As DiagramNode
End Class

Class DiagramNode
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function AddNode(Optional ByVal pos As Office.MsoRelativeNodePosition, Optional ByVal nodeType As Office.MsoDiagramNodeType) As DiagramNode
	Sub Delete()
	Sub MoveNode(ByVal pTargetNode As DiagramNode, ByVal pos As Office.MsoRelativeNodePosition)
	Sub ReplaceNode(ByVal pTargetNode As DiagramNode)
	Sub SwapNode(ByVal pTargetNode As DiagramNode, Optional ByVal swapChildren As Boolean)
	Function CloneNode(ByVal copyChildren As Boolean, ByVal pTargetNode As DiagramNode, Optional ByVal pos As Office.MsoRelativeNodePosition) As DiagramNode
	Sub TransferChildren(ByVal pReceivingNode As DiagramNode)
	Function NextNode() As DiagramNode
	Function PrevNode() As DiagramNode
	Property Get Parent() As Object
	Property Get Children() As DiagramNodeChildren
	Property Get Shape() As Shape
	Property Get Root() As DiagramNode
	Property Get Diagram() As Office.IMsoDiagram
	Property Get Layout() As Office.MsoOrgChartLayoutType
	Property Let Layout(ByVal RHS As Office.MsoOrgChartLayoutType)
	Property Get TextShape() As Shape
End Class

Class IRTDUpdateEvent
	Sub UpdateNotify()
	Property Get HeartbeatInterval() As Long
	Property Let HeartbeatInterval(ByVal RHS As Long)
	Sub Disconnect()
End Class

Class IRtdServer
	Function ServerStart(ByVal CallbackObject As IRTDUpdateEvent) As Long
	Function ConnectData(ByVal TopicID As Long, ByRef Strings() As Variant, ByRef GetNewValues As Boolean) As Variant
	Function RefreshData(ByRef TopicCount As Long) As Variant()
	Sub DisconnectData(ByVal TopicID As Long)
	Function Heartbeat() As Long
	Sub ServerTerminate()
End Class

Class TextFrame2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get MarginBottom() As Single
	Property Let MarginBottom(ByVal RHS As Single)
	Property Get MarginLeft() As Single
	Property Let MarginLeft(ByVal RHS As Single)
	Property Get MarginRight() As Single
	Property Let MarginRight(ByVal RHS As Single)
	Property Get MarginTop() As Single
	Property Let MarginTop(ByVal RHS As Single)
	Property Get Orientation() As Office.MsoTextOrientation
	Property Let Orientation(ByVal RHS As Office.MsoTextOrientation)
	Property Get HorizontalAnchor() As Office.MsoHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As Office.MsoHorizontalAnchor)
	Property Get VerticalAnchor() As Office.MsoVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As Office.MsoVerticalAnchor)
	Property Get PathFormat() As Office.MsoPathFormat
	Property Let PathFormat(ByVal RHS As Office.MsoPathFormat)
	Property Get WarpFormat() As Office.MsoWarpFormat
	Property Let WarpFormat(ByVal RHS As Office.MsoWarpFormat)
	Property Get WordArtformat() As Office.MsoPresetTextEffect
	Property Let WordArtformat(ByVal RHS As Office.MsoPresetTextEffect)
	Property Get WordWrap() As Office.MsoTriState
	Property Let WordWrap(ByVal RHS As Office.MsoTriState)
	Property Get AutoSize() As Office.MsoAutoSize
	Property Let AutoSize(ByVal RHS As Office.MsoAutoSize)
	Property Get ThreeD() As ThreeDFormat
	Property Get HasText() As Office.MsoTriState
	Property Get TextRange() As Office.TextRange2
	Property Get Column() As Office.TextColumn2
	Property Get Ruler() As Office.Ruler2
	Sub DeleteText()
	Property Get NoTextRotation() As Office.MsoTriState
	Property Let NoTextRotation(ByVal RHS As Office.MsoTriState)
End Class

Class Model3DFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AutoFit() As Office.MsoTriState
	Property Let AutoFit(ByVal RHS As Office.MsoTriState)
	Property Get RotationX() As Single
	Property Let RotationX(ByVal RHS As Single)
	Property Get RotationY() As Single
	Property Let RotationY(ByVal RHS As Single)
	Property Get RotationZ() As Single
	Property Let RotationZ(ByVal RHS As Single)
	Property Get FieldOfView() As Single
	Property Let FieldOfView(ByVal RHS As Single)
	Property Get CameraPositionX() As Single
	Property Let CameraPositionX(ByVal RHS As Single)
	Property Get CameraPositionY() As Single
	Property Let CameraPositionY(ByVal RHS As Single)
	Property Get CameraPositionZ() As Single
	Property Let CameraPositionZ(ByVal RHS As Single)
	Property Get LookAtPointX() As Single
	Property Let LookAtPointX(ByVal RHS As Single)
	Property Get LookAtPointY() As Single
	Property Let LookAtPointY(ByVal RHS As Single)
	Property Get LookAtPointZ() As Single
	Property Let LookAtPointZ(ByVal RHS As Single)
	Sub ResetModel(Optional ByVal ResetSize As Boolean)
	Sub IncrementRotationX(ByVal Increment As Single)
	Sub IncrementRotationY(ByVal Increment As Single)
	Sub IncrementRotationZ(ByVal Increment As Single)
End Class

Enum Constants
	xlAll = -4104
	xlAutomatic = -4105
	xlBoth = 1
	xlCenter = -4108
	xlChecker = 9
	xlCircle = 8
	xlCorner = 2
	xlCrissCross = 16
	xlCross = 4
	xlDiamond = 2
	xlDistributed = -4117
	xlDoubleAccounting = 5
	xlFixedValue = 1
	xlFormats = -4122
	xlGray16 = 17
	xlGray8 = 18
	xlGrid = 15
	xlHigh = -4127
	xlInside = 2
	xlJustify = -4130
	xlLightDown = 13
	xlLightHorizontal = 11
	xlLightUp = 14
	xlLightVertical = 12
	xlLow = -4134
	xlManual = -4135
	xlMinusValues = 3
	xlModule = -4141
	xlNextToAxis = 4
	xlNone = -4142
	xlNotes = -4144
	xlOff = -4146
	xlOn = 1
	xlPercent = 2
	xlPlus = 9
	xlPlusValues = 2
	xlSemiGray75 = 10
	xlShowLabel = 4
	xlShowLabelAndPercent = 5
	xlShowPercent = 3
	xlShowValue = 2
	xlSimple = -4154
	xlSingle = 2
	xlSingleAccounting = 4
	xlSolid = 1
	xlSquare = 1
	xlStar = 5
	xlStError = 4
	xlToolbarButton = 2
	xlTriangle = 3
	xlGray25 = -4124
	xlGray50 = -4125
	xlGray75 = -4126
	xlBottom = -4107
	xlLeft = -4131
	xlRight = -4152
	xlTop = -4160
	xl3DBar = -4099
	xl3DSurface = -4103
	xlBar = 2
	xlColumn = 3
	xlCombination = -4111
	xlCustom = -4114
	xlDefaultAutoFormat = -1
	xlMaximum = 2
	xlMinimum = 4
	xlOpaque = 3
	xlTransparent = 2
	xlBidi = -5000
	xlLatin = -5001
	xlContext = -5002
	xlLTR = -5003
	xlRTL = -5004
	xlFullScript = 1
	xlPartialScript = 2
	xlMixedScript = 3
	xlMixedAuthorizedScript = 4
	xlVisualCursor = 2
	xlLogicalCursor = 1
	xlSystem = 1
	xlPartial = 3
	xlHindiNumerals = 3
	xlBidiCalendar = 3
	xlGregorian = 2
	xlComplete = 4
	xlScale = 3
	xlClosed = 3
	xlColor1 = 7
	xlColor2 = 8
	xlColor3 = 9
	xlConstants = 2
	xlContents = 2
	xlBelow = 1
	xlCascade = 7
	xlCenterAcrossSelection = 7
	xlChart4 = 2
	xlChartSeries = 17
	xlChartShort = 6
	xlChartTitles = 18
	xlClassic1 = 1
	xlClassic2 = 2
	xlClassic3 = 3
	xl3DEffects1 = 13
	xl3DEffects2 = 14
	xlAbove = 0
	xlAccounting1 = 4
	xlAccounting2 = 5
	xlAccounting3 = 6
	xlAccounting4 = 17
	xlAdd = 2
	xlDebugCodePane = 13
	xlDesktop = 9
	xlDirect = 1
	xlDivide = 5
	xlDoubleClosed = 5
	xlDoubleOpen = 4
	xlDoubleQuote = 1
	xlEntireChart = 20
	xlExcelMenus = 1
	xlExtended = 3
	xlFill = 5
	xlFirst = 0
	xlFloating = 5
	xlFormula = 5
	xlGeneral = 1
	xlGridline = 22
	xlIcons = 1
	xlImmediatePane = 12
	xlInteger = 2
	xlLast = 1
	xlLastCell = 11
	xlList1 = 10
	xlList2 = 11
	xlList3 = 12
	xlLocalFormat1 = 15
	xlLocalFormat2 = 16
	xlLong = 3
	xlLotusHelp = 2
	xlMacrosheetCell = 7
	xlMixed = 2
	xlMultiply = 4
	xlNarrow = 1
	xlNoDocuments = 3
	xlOpen = 2
	xlOutside = 3
	xlReference = 4
	xlSemiautomatic = 2
	xlShort = 1
	xlSingleQuote = 2
	xlStrict = 2
	xlSubtract = 3
	xlTextBox = 16
	xlTiled = 1
	xlTitleBar = 8
	xlToolbar = 1
	xlVisible = 12
	xlWatchPane = 11
	xlWide = 3
	xlWorkbookTab = 6
	xlWorksheet4 = 1
	xlWorksheetCell = 3
	xlWorksheetShort = 5
	xlAllExceptBorders = 7
	xlLeftToRight = 2
	xlTopToBottom = 1
	xlVeryHidden = 2
	xlDrawingObject = 14
End Enum

Enum XlCreator
	xlCreatorCode = 1480803660
End Enum

Enum XlChartGallery
	xlBuiltIn = 21
	xlUserDefined = 22
	xlAnyGallery = 23
End Enum

Enum XlColorIndex
	xlColorIndexAutomatic = -4105
	xlColorIndexNone = -4142
End Enum

Enum XlEndStyleCap
	xlCap = 1
	xlNoCap = 2
End Enum

Enum XlRowCol
	xlColumns = 2
	xlRows = 1
End Enum

Enum XlScaleType
	xlScaleLinear = -4132
	xlScaleLogarithmic = -4133
End Enum

Enum XlDataSeriesType
	xlAutoFill = 4
	xlChronological = 3
	xlGrowth = 2
	xlDataSeriesLinear = -4132
End Enum

Enum XlAxisCrosses
	xlAxisCrossesAutomatic = -4105
	xlAxisCrossesCustom = -4114
	xlAxisCrossesMaximum = 2
	xlAxisCrossesMinimum = 4
End Enum

Enum XlAxisGroup
	xlPrimary = 1
	xlSecondary = 2
End Enum

Enum XlBackground
	xlBackgroundAutomatic = -4105
	xlBackgroundOpaque = 3
	xlBackgroundTransparent = 2
End Enum

Enum XlWindowState
	xlMaximized = -4137
	xlMinimized = -4140
	xlNormal = -4143
End Enum

Enum XlAxisType
	xlCategory = 1
	xlSeriesAxis = 3
	xlValue = 2
End Enum

Enum XlArrowHeadLength
	xlArrowHeadLengthLong = 3
	xlArrowHeadLengthMedium = -4138
	xlArrowHeadLengthShort = 1
End Enum

Enum XlVAlign
	xlVAlignBottom = -4107
	xlVAlignCenter = -4108
	xlVAlignDistributed = -4117
	xlVAlignJustify = -4130
	xlVAlignTop = -4160
End Enum

Enum XlTickMark
	xlTickMarkCross = 4
	xlTickMarkInside = 2
	xlTickMarkNone = -4142
	xlTickMarkOutside = 3
End Enum

Enum XlErrorBarDirection
	xlX = -4168
	xlY = 1
End Enum

Enum XlErrorBarInclude
	xlErrorBarIncludeBoth = 1
	xlErrorBarIncludeMinusValues = 3
	xlErrorBarIncludeNone = -4142
	xlErrorBarIncludePlusValues = 2
End Enum

Enum XlDisplayBlanksAs
	xlInterpolated = 3
	xlNotPlotted = 1
	xlZero = 2
End Enum

Enum XlArrowHeadStyle
	xlArrowHeadStyleClosed = 3
	xlArrowHeadStyleDoubleClosed = 5
	xlArrowHeadStyleDoubleOpen = 4
	xlArrowHeadStyleNone = -4142
	xlArrowHeadStyleOpen = 2
End Enum

Enum XlArrowHeadWidth
	xlArrowHeadWidthMedium = -4138
	xlArrowHeadWidthNarrow = 1
	xlArrowHeadWidthWide = 3
End Enum

Enum XlHAlign
	xlHAlignCenter = -4108
	xlHAlignCenterAcrossSelection = 7
	xlHAlignDistributed = -4117
	xlHAlignFill = 5
	xlHAlignGeneral = 1
	xlHAlignJustify = -4130
	xlHAlignLeft = -4131
	xlHAlignRight = -4152
End Enum

Enum XlTickLabelPosition
	xlTickLabelPositionHigh = -4127
	xlTickLabelPositionLow = -4134
	xlTickLabelPositionNextToAxis = 4
	xlTickLabelPositionNone = -4142
End Enum

Enum XlLegendPosition
	xlLegendPositionBottom = -4107
	xlLegendPositionCorner = 2
	xlLegendPositionLeft = -4131
	xlLegendPositionRight = -4152
	xlLegendPositionTop = -4160
	xlLegendPositionCustom = -4161
End Enum

Enum XlChartPictureType
	xlStackScale = 3
	xlStack = 2
	xlStretch = 1
End Enum

Enum XlChartPicturePlacement
	xlSides = 1
	xlEnd = 2
	xlEndSides = 3
	xlFront = 4
	xlFrontSides = 5
	xlFrontEnd = 6
	xlAllFaces = 7
End Enum

Enum XlOrientation
	xlDownward = -4170
	xlHorizontal = -4128
	xlUpward = -4171
	xlVertical = -4166
End Enum

Enum XlTickLabelOrientation
	xlTickLabelOrientationAutomatic = -4105
	xlTickLabelOrientationDownward = -4170
	xlTickLabelOrientationHorizontal = -4128
	xlTickLabelOrientationUpward = -4171
	xlTickLabelOrientationVertical = -4166
End Enum

Enum XlBorderWeight
	xlHairline = 1
	xlMedium = -4138
	xlThick = 4
	xlThin = 2
End Enum

Enum XlDataSeriesDate
	xlDay = 1
	xlMonth = 3
	xlWeekday = 2
	xlYear = 4
End Enum

Enum XlUnderlineStyle
	xlUnderlineStyleDouble = -4119
	xlUnderlineStyleDoubleAccounting = 5
	xlUnderlineStyleNone = -4142
	xlUnderlineStyleSingle = 2
	xlUnderlineStyleSingleAccounting = 4
End Enum

Enum XlErrorBarType
	xlErrorBarTypeCustom = -4114
	xlErrorBarTypeFixedValue = 1
	xlErrorBarTypePercent = 2
	xlErrorBarTypeStDev = -4155
	xlErrorBarTypeStError = 4
End Enum

Enum XlTrendlineType
	xlExponential = 5
	xlLinear = -4132
	xlLogarithmic = -4133
	xlMovingAvg = 6
	xlPolynomial = 3
	xlPower = 4
End Enum

Enum XlLineStyle
	xlContinuous = 1
	xlDash = -4115
	xlDashDot = 4
	xlDashDotDot = 5
	xlDot = -4118
	xlDouble = -4119
	xlSlantDashDot = 13
	xlLineStyleNone = -4142
End Enum

Enum XlDataLabelsType
	xlDataLabelsShowNone = -4142
	xlDataLabelsShowValue = 2
	xlDataLabelsShowPercent = 3
	xlDataLabelsShowLabel = 4
	xlDataLabelsShowLabelAndPercent = 5
	xlDataLabelsShowBubbleSizes = 6
End Enum

Enum XlMarkerStyle
	xlMarkerStyleAutomatic = -4105
	xlMarkerStyleCircle = 8
	xlMarkerStyleDash = -4115
	xlMarkerStyleDiamond = 2
	xlMarkerStyleDot = -4118
	xlMarkerStyleNone = -4142
	xlMarkerStylePicture = -4147
	xlMarkerStylePlus = 9
	xlMarkerStyleSquare = 1
	xlMarkerStyleStar = 5
	xlMarkerStyleTriangle = 3
	xlMarkerStyleX = -4168
End Enum

Enum XlPictureConvertorType
	xlBMP = 1
	xlCGM = 7
	xlDRW = 4
	xlDXF = 5
	xlEPS = 8
	xlHGL = 6
	xlPCT = 13
	xlPCX = 10
	xlPIC = 11
	xlPLT = 12
	xlTIF = 9
	xlWMF = 2
	xlWPG = 3
End Enum

Enum XlPattern
	xlPatternAutomatic = -4105
	xlPatternChecker = 9
	xlPatternCrissCross = 16
	xlPatternDown = -4121
	xlPatternGray16 = 17
	xlPatternGray25 = -4124
	xlPatternGray50 = -4125
	xlPatternGray75 = -4126
	xlPatternGray8 = 18
	xlPatternGrid = 15
	xlPatternHorizontal = -4128
	xlPatternLightDown = 13
	xlPatternLightHorizontal = 11
	xlPatternLightUp = 14
	xlPatternLightVertical = 12
	xlPatternNone = -4142
	xlPatternSemiGray75 = 10
	xlPatternSolid = 1
	xlPatternUp = -4162
	xlPatternVertical = -4166
	xlPatternLinearGradient = 4000
	xlPatternRectangularGradient = 4001
End Enum

Enum XlChartSplitType
	xlSplitByPosition = 1
	xlSplitByPercentValue = 3
	xlSplitByCustomSplit = 4
	xlSplitByValue = 2
End Enum

Enum XlDisplayUnit
	xlHundreds = -2
	xlThousands = -3
	xlTenThousands = -4
	xlHundredThousands = -5
	xlMillions = -6
	xlTenMillions = -7
	xlHundredMillions = -8
	xlThousandMillions = -9
	xlMillionMillions = -10
End Enum

Enum XlDataLabelPosition
	xlLabelPositionCenter = -4108
	xlLabelPositionAbove = 0
	xlLabelPositionBelow = 1
	xlLabelPositionLeft = -4131
	xlLabelPositionRight = -4152
	xlLabelPositionOutsideEnd = 2
	xlLabelPositionInsideEnd = 3
	xlLabelPositionInsideBase = 4
	xlLabelPositionBestFit = 5
	xlLabelPositionMixed = 6
	xlLabelPositionCustom = 7
End Enum

Enum XlTimeUnit
	xlDays = 0
	xlMonths = 1
	xlYears = 2
End Enum

Enum XlCategoryType
	xlCategoryScale = 2
	xlTimeScale = 3
	xlAutomaticScale = -4105
End Enum

Enum XlBarShape
	xlBox = 0
	xlPyramidToPoint = 1
	xlPyramidToMax = 2
	xlCylinder = 3
	xlConeToPoint = 4
	xlConeToMax = 5
End Enum

Enum XlChartType
	xlColumnClustered = 51
	xlColumnStacked = 52
	xlColumnStacked100 = 53
	xl3DColumnClustered = 54
	xl3DColumnStacked = 55
	xl3DColumnStacked100 = 56
	xlBarClustered = 57
	xlBarStacked = 58
	xlBarStacked100 = 59
	xl3DBarClustered = 60
	xl3DBarStacked = 61
	xl3DBarStacked100 = 62
	xlLineStacked = 63
	xlLineStacked100 = 64
	xlLineMarkers = 65
	xlLineMarkersStacked = 66
	xlLineMarkersStacked100 = 67
	xlPieOfPie = 68
	xlPieExploded = 69
	xl3DPieExploded = 70
	xlBarOfPie = 71
	xlXYScatterSmooth = 72
	xlXYScatterSmoothNoMarkers = 73
	xlXYScatterLines = 74
	xlXYScatterLinesNoMarkers = 75
	xlAreaStacked = 76
	xlAreaStacked100 = 77
	xl3DAreaStacked = 78
	xl3DAreaStacked100 = 79
	xlDoughnutExploded = 80
	xlRadarMarkers = 81
	xlRadarFilled = 82
	xlSurface = 83
	xlSurfaceWireframe = 84
	xlSurfaceTopView = 85
	xlSurfaceTopViewWireframe = 86
	xlBubble = 15
	xlBubble3DEffect = 87
	xlStockHLC = 88
	xlStockOHLC = 89
	xlStockVHLC = 90
	xlStockVOHLC = 91
	xlCylinderColClustered = 92
	xlCylinderColStacked = 93
	xlCylinderColStacked100 = 94
	xlCylinderBarClustered = 95
	xlCylinderBarStacked = 96
	xlCylinderBarStacked100 = 97
	xlCylinderCol = 98
	xlConeColClustered = 99
	xlConeColStacked = 100
	xlConeColStacked100 = 101
	xlConeBarClustered = 102
	xlConeBarStacked = 103
	xlConeBarStacked100 = 104
	xlConeCol = 105
	xlPyramidColClustered = 106
	xlPyramidColStacked = 107
	xlPyramidColStacked100 = 108
	xlPyramidBarClustered = 109
	xlPyramidBarStacked = 110
	xlPyramidBarStacked100 = 111
	xlPyramidCol = 112
	xl3DColumn = -4100
	xlLine = 4
	xl3DLine = -4101
	xl3DPie = -4102
	xlPie = 5
	xlXYScatter = -4169
	xl3DArea = -4098
	xlArea = 1
	xlDoughnut = -4120
	xlRadar = -4151
	xlTreemap = 117
	xlHistogram = 118
	xlWaterfall = 119
	xlSunburst = 120
	xlBoxwhisker = 121
	xlPareto = 122
	xlFunnel = 123
	xlRegionMap = 140
End Enum

Enum XlChartItem
	xlDataLabel = 0
	xlChartArea = 2
	xlSeries = 3
	xlChartTitle = 4
	xlWalls = 5
	xlCorners = 6
	xlDataTable = 7
	xlTrendline = 8
	xlErrorBars = 9
	xlXErrorBars = 10
	xlYErrorBars = 11
	xlLegendEntry = 12
	xlLegendKey = 13
	xlShape = 14
	xlMajorGridlines = 15
	xlMinorGridlines = 16
	xlAxisTitle = 17
	xlUpBars = 18
	xlPlotArea = 19
	xlDownBars = 20
	xlAxis = 21
	xlSeriesLines = 22
	xlFloor = 23
	xlLegend = 24
	xlHiLoLines = 25
	xlDropLines = 26
	xlRadarAxisLabels = 27
	xlNothing = 28
	xlLeaderLines = 29
	xlDisplayUnitLabel = 30
	xlPivotChartFieldButton = 31
	xlPivotChartDropZone = 32
	xlPivotChartExpandEntireFieldButton = 33
	xlPivotChartCollapseEntireFieldButton = 34
End Enum

Enum XlSizeRepresents
	xlSizeIsWidth = 2
	xlSizeIsArea = 1
End Enum

Enum XlInsertShiftDirection
	xlShiftDown = -4121
	xlShiftToRight = -4161
End Enum

Enum XlDeleteShiftDirection
	xlShiftToLeft = -4159
	xlShiftUp = -4162
End Enum

Enum XlDirection
	xlDown = -4121
	xlToLeft = -4159
	xlToRight = -4161
	xlUp = -4162
End Enum

Enum XlConsolidationFunction
	xlAverage = -4106
	xlCount = -4112
	xlCountNums = -4113
	xlMax = -4136
	xlMin = -4139
	xlProduct = -4149
	xlStDev = -4155
	xlStDevP = -4156
	xlSum = -4157
	xlVar = -4164
	xlVarP = -4165
	xlUnknown = 1000
	xlDistinctCount = 11
	xlMedian = 12
End Enum

Enum XlSheetType
	xlChart = -4109
	xlDialogSheet = -4116
	xlExcel4IntlMacroSheet = 4
	xlExcel4MacroSheet = 3
	xlWorksheet = -4167
End Enum

Enum XlLocationInTable
	xlColumnHeader = -4110
	xlColumnItem = 5
	xlDataHeader = 3
	xlDataItem = 7
	xlPageHeader = 2
	xlPageItem = 6
	xlRowHeader = -4153
	xlRowItem = 4
	xlTableBody = 8
End Enum

Enum XlFindLookIn
	xlFormulas = -4123
	xlComments = -4144
	xlValues = -4163
	xlCommentsThreaded = -4184
	xlFormulas2 = -4185
End Enum

Enum XlWindowType
	xlChartAsWindow = 5
	xlChartInPlace = 4
	xlClipboard = 3
	xlInfo = -4129
	xlWorkbook = 1
End Enum

Enum XlPivotFieldDataType
	xlDate = 2
	xlNumber = -4145
	xlText = -4158
End Enum

Enum XlCopyPictureFormat
	xlBitmap = 2
	xlPicture = -4147
End Enum

Enum XlPivotTableSourceType
	xlScenario = 4
	xlConsolidation = 3
	xlDatabase = 1
	xlExternal = 2
	xlPivotTable = -4148
End Enum

Enum XlReferenceStyle
	xlA1 = 1
	xlR1C1 = -4150
End Enum

Enum XlMSApplication
	xlMicrosoftAccess = 4
	xlMicrosoftFoxPro = 5
	xlMicrosoftMail = 3
	xlMicrosoftPowerPoint = 2
	xlMicrosoftProject = 6
	xlMicrosoftSchedulePlus = 7
	xlMicrosoftWord = 1
End Enum

Enum XlMouseButton
	xlNoButton = 0
	xlPrimaryButton = 1
	xlSecondaryButton = 2
End Enum

Enum XlCutCopyMode
	xlCopy = 1
	xlCut = 2
End Enum

Enum XlFillWith
	xlFillWithAll = -4104
	xlFillWithContents = 2
	xlFillWithFormats = -4122
End Enum

Enum XlFilterAction
	xlFilterCopy = 2
	xlFilterInPlace = 1
End Enum

Enum XlOrder
	xlDownThenOver = 1
	xlOverThenDown = 2
End Enum

Enum XlLinkType
	xlLinkTypeExcelLinks = 1
	xlLinkTypeOLELinks = 2
End Enum

Enum XlApplyNamesOrder
	xlColumnThenRow = 2
	xlRowThenColumn = 1
End Enum

Enum XlEnableCancelKey
	xlDisabled = 0
	xlErrorHandler = 2
	xlInterrupt = 1
End Enum

Enum XlPageBreak
	xlPageBreakAutomatic = -4105
	xlPageBreakManual = -4135
	xlPageBreakNone = -4142
End Enum

Enum XlOLEType
	xlOLEControl = 2
	xlOLEEmbed = 1
	xlOLELink = 0
End Enum

Enum XlPageOrientation
	xlLandscape = 2
	xlPortrait = 1
End Enum

Enum XlLinkInfo
	xlEditionDate = 2
	xlUpdateState = 1
	xlLinkInfoStatus = 3
End Enum

Enum XlCommandUnderlines
	xlCommandUnderlinesAutomatic = -4105
	xlCommandUnderlinesOff = -4146
	xlCommandUnderlinesOn = 1
End Enum

Enum XlOLEVerb
	xlVerbOpen = 2
	xlVerbPrimary = 1
End Enum

Enum XlCalculation
	xlCalculationAutomatic = -4105
	xlCalculationManual = -4135
	xlCalculationSemiautomatic = 2
End Enum

Enum XlFileAccess
	xlReadOnly = 3
	xlReadWrite = 2
End Enum

Enum XlEditionType
	xlPublisher = 1
	xlSubscriber = 2
End Enum

Enum XlObjectSize
	xlFitToPage = 2
	xlFullPage = 3
	xlScreenSize = 1
End Enum

Enum XlLookAt
	xlPart = 2
	xlWhole = 1
End Enum

Enum XlMailSystem
	xlMAPI = 1
	xlNoMailSystem = 0
	xlPowerTalk = 2
End Enum

Enum XlLinkInfoType
	xlLinkInfoOLELinks = 2
	xlLinkInfoPublishers = 5
	xlLinkInfoSubscribers = 6
End Enum

Enum XlCVError
	xlErrBlocked = 2047
	xlErrCalc = 2050
	xlErrConnect = 2046
	xlErrDiv0 = 2007
	xlErrField = 2049
	xlErrGettingData = 2043
	xlErrNA = 2042
	xlErrName = 2029
	xlErrSpill = 2045
	xlErrNull = 2000
	xlErrNum = 2036
	xlErrRef = 2023
	xlErrUnknown = 2048
	xlErrValue = 2015
End Enum

Enum XlEditionFormat
	xlBIFF = 2
	xlPICT = 1
	xlRTF = 4
	xlVALU = 8
End Enum

Enum XlLink
	xlExcelLinks = 1
	xlOLELinks = 2
	xlPublishers = 5
	xlSubscribers = 6
End Enum

Enum XlCellType
	xlCellTypeBlanks = 4
	xlCellTypeConstants = 2
	xlCellTypeFormulas = -4123
	xlCellTypeLastCell = 11
	xlCellTypeComments = -4144
	xlCellTypeVisible = 12
	xlCellTypeAllFormatConditions = -4172
	xlCellTypeSameFormatConditions = -4173
	xlCellTypeAllValidation = -4174
	xlCellTypeSameValidation = -4175
	xlCellTypeDirtyFormulas = 16
End Enum

Enum XlArrangeStyle
	xlArrangeStyleCascade = 7
	xlArrangeStyleHorizontal = -4128
	xlArrangeStyleTiled = 1
	xlArrangeStyleVertical = -4166
End Enum

Enum XlMousePointer
	xlIBeam = 3
	xlDefault = -4143
	xlNorthwestArrow = 1
	xlWait = 2
End Enum

Enum XlEditionOptionsOption
	xlAutomaticUpdate = 4
	xlCancel = 1
	xlChangeAttributes = 6
	xlManualUpdate = 5
	xlOpenSource = 3
	xlSelect = 3
	xlSendPublisher = 2
	xlUpdateSubscriber = 2
End Enum

Enum XlAutoFillType
	xlFillCopy = 1
	xlFillDays = 5
	xlFillDefault = 0
	xlFillFormats = 3
	xlFillMonths = 7
	xlFillSeries = 2
	xlFillValues = 4
	xlFillWeekdays = 6
	xlFillYears = 8
	xlGrowthTrend = 10
	xlLinearTrend = 9
	xlFlashFill = 11
End Enum

Enum XlAutoFilterOperator
	xlAnd = 1
	xlBottom10Items = 4
	xlBottom10Percent = 6
	xlOr = 2
	xlTop10Items = 3
	xlTop10Percent = 5
	xlFilterValues = 7
	xlFilterCellColor = 8
	xlFilterFontColor = 9
	xlFilterIcon = 10
	xlFilterDynamic = 11
	xlFilterNoFill = 12
	xlFilterAutomaticFontColor = 13
	xlFilterNoIcon = 14
End Enum

Enum XlClipboardFormat
	xlClipboardFormatBIFF12 = 63
	xlClipboardFormatBIFF = 8
	xlClipboardFormatBIFF2 = 18
	xlClipboardFormatBIFF3 = 20
	xlClipboardFormatBIFF4 = 30
	xlClipboardFormatBinary = 15
	xlClipboardFormatBitmap = 9
	xlClipboardFormatCGM = 13
	xlClipboardFormatCSV = 5
	xlClipboardFormatDIF = 4
	xlClipboardFormatDspText = 12
	xlClipboardFormatEmbeddedObject = 21
	xlClipboardFormatEmbedSource = 22
	xlClipboardFormatLink = 11
	xlClipboardFormatLinkSource = 23
	xlClipboardFormatLinkSourceDesc = 32
	xlClipboardFormatMovie = 24
	xlClipboardFormatNative = 14
	xlClipboardFormatObjectDesc = 31
	xlClipboardFormatObjectLink = 19
	xlClipboardFormatOwnerLink = 17
	xlClipboardFormatPICT = 2
	xlClipboardFormatPrintPICT = 3
	xlClipboardFormatRTF = 7
	xlClipboardFormatScreenPICT = 29
	xlClipboardFormatStandardFont = 28
	xlClipboardFormatStandardScale = 27
	xlClipboardFormatSYLK = 6
	xlClipboardFormatTable = 16
	xlClipboardFormatText = 0
	xlClipboardFormatToolFace = 25
	xlClipboardFormatToolFacePICT = 26
	xlClipboardFormatVALU = 1
	xlClipboardFormatWK1 = 10
End Enum

Enum XlFileFormat
	xlAddIn = 18
	xlCSV = 6
	xlCSVMac = 22
	xlCSVMSDOS = 24
	xlCSVWindows = 23
	xlDBF2 = 7
	xlDBF3 = 8
	xlDBF4 = 11
	xlDIF = 9
	xlExcel2 = 16
	xlExcel2FarEast = 27
	xlExcel3 = 29
	xlExcel4 = 33
	xlExcel5 = 39
	xlExcel7 = 39
	xlExcel9795 = 43
	xlExcel4Workbook = 35
	xlIntlAddIn = 26
	xlIntlMacro = 25
	xlWorkbookNormal = -4143
	xlSYLK = 2
	xlTemplate = 17
	xlCurrentPlatformText = -4158
	xlTextMac = 19
	xlTextMSDOS = 21
	xlTextPrinter = 36
	xlTextWindows = 20
	xlWJ2WD1 = 14
	xlWK1 = 5
	xlWK1ALL = 31
	xlWK1FMT = 30
	xlWK3 = 15
	xlWK4 = 38
	xlWK3FM3 = 32
	xlWKS = 4
	xlWorks2FarEast = 28
	xlWQ1 = 34
	xlWJ3 = 40
	xlWJ3FJ3 = 41
	xlUnicodeText = 42
	xlHtml = 44
	xlWebArchive = 45
	xlXMLSpreadsheet = 46
	xlExcel12 = 50
	xlOpenXMLWorkbook = 51
	xlOpenXMLWorkbookMacroEnabled = 52
	xlOpenXMLTemplateMacroEnabled = 53
	xlTemplate8 = 17
	xlOpenXMLTemplate = 54
	xlAddIn8 = 18
	xlOpenXMLAddIn = 55
	xlExcel8 = 56
	xlOpenDocumentSpreadsheet = 60
	xlOpenXMLStrictWorkbook = 61
	xlCSVUTF8 = 62
	xlWorkbookDefault = 51
End Enum

Enum XlApplicationInternational
	xl24HourClock = 33
	xl4DigitYears = 43
	xlAlternateArraySeparator = 16
	xlColumnSeparator = 14
	xlCountryCode = 1
	xlCountrySetting = 2
	xlCurrencyBefore = 37
	xlCurrencyCode = 25
	xlCurrencyDigits = 27
	xlCurrencyLeadingZeros = 40
	xlCurrencyMinusSign = 38
	xlCurrencyNegative = 28
	xlCurrencySpaceBefore = 36
	xlCurrencyTrailingZeros = 39
	xlDateOrder = 32
	xlDateSeparator = 17
	xlDayCode = 21
	xlDayLeadingZero = 42
	xlDecimalSeparator = 3
	xlGeneralFormatName = 26
	xlHourCode = 22
	xlLeftBrace = 12
	xlLeftBracket = 10
	xlListSeparator = 5
	xlLowerCaseColumnLetter = 9
	xlLowerCaseRowLetter = 8
	xlMDY = 44
	xlMetric = 35
	xlMinuteCode = 23
	xlMonthCode = 20
	xlMonthLeadingZero = 41
	xlMonthNameChars = 30
	xlNoncurrencyDigits = 29
	xlNonEnglishFunctions = 34
	xlRightBrace = 13
	xlRightBracket = 11
	xlRowSeparator = 15
	xlSecondCode = 24
	xlThousandsSeparator = 4
	xlTimeLeadingZero = 45
	xlTimeSeparator = 18
	xlUpperCaseColumnLetter = 7
	xlUpperCaseRowLetter = 6
	xlWeekdayNameChars = 31
	xlYearCode = 19
	xlUICultureTag = 46
End Enum

Enum XlPageBreakExtent
	xlPageBreakFull = 1
	xlPageBreakPartial = 2
End Enum

Enum XlCellInsertionMode
	xlOverwriteCells = 0
	xlInsertDeleteCells = 1
	xlInsertEntireRows = 2
End Enum

Enum XlFormulaLabel
	xlNoLabels = -4142
	xlRowLabels = 1
	xlColumnLabels = 2
	xlMixedLabels = 3
End Enum

Enum XlHighlightChangesTime
	xlSinceMyLastSave = 1
	xlAllChanges = 2
	xlNotYetReviewed = 3
End Enum

Enum XlCommentDisplayMode
	xlNoIndicator = 0
	xlCommentIndicatorOnly = -1
	xlCommentAndIndicator = 1
End Enum

Enum XlFormatConditionType
	xlCellValue = 1
	xlExpression = 2
	xlColorScale = 3
	xlDatabar = 4
	xlTop10 = 5
	xlIconSets = 6
	xlUniqueValues = 8
	xlTextString = 9
	xlBlanksCondition = 10
	xlTimePeriod = 11
	xlAboveAverageCondition = 12
	xlNoBlanksCondition = 13
	xlErrorsCondition = 16
	xlNoErrorsCondition = 17
End Enum

Enum XlFormatConditionOperator
	xlBetween = 1
	xlNotBetween = 2
	xlEqual = 3
	xlNotEqual = 4
	xlGreater = 5
	xlLess = 6
	xlGreaterEqual = 7
	xlLessEqual = 8
End Enum

Enum XlEnableSelection
	xlNoRestrictions = 0
	xlUnlockedCells = 1
	xlNoSelection = -4142
End Enum

Enum XlDVType
	xlValidateInputOnly = 0
	xlValidateWholeNumber = 1
	xlValidateDecimal = 2
	xlValidateList = 3
	xlValidateDate = 4
	xlValidateTime = 5
	xlValidateTextLength = 6
	xlValidateCustom = 7
End Enum

Enum XlIMEMode
	xlIMEModeNoControl = 0
	xlIMEModeOn = 1
	xlIMEModeOff = 2
	xlIMEModeDisable = 3
	xlIMEModeHiragana = 4
	xlIMEModeKatakana = 5
	xlIMEModeKatakanaHalf = 6
	xlIMEModeAlphaFull = 7
	xlIMEModeAlpha = 8
	xlIMEModeHangulFull = 9
	xlIMEModeHangul = 10
End Enum

Enum XlDVAlertStyle
	xlValidAlertStop = 1
	xlValidAlertWarning = 2
	xlValidAlertInformation = 3
End Enum

Enum XlChartLocation
	xlLocationAsNewSheet = 1
	xlLocationAsObject = 2
	xlLocationAutomatic = 3
End Enum

Enum XlPaperSize
	xlPaper10x14 = 16
	xlPaper11x17 = 17
	xlPaperA3 = 8
	xlPaperA4 = 9
	xlPaperA4Small = 10
	xlPaperA5 = 11
	xlPaperB4 = 12
	xlPaperB5 = 13
	xlPaperCsheet = 24
	xlPaperDsheet = 25
	xlPaperEnvelope10 = 20
	xlPaperEnvelope11 = 21
	xlPaperEnvelope12 = 22
	xlPaperEnvelope14 = 23
	xlPaperEnvelope9 = 19
	xlPaperEnvelopeB4 = 33
	xlPaperEnvelopeB5 = 34
	xlPaperEnvelopeB6 = 35
	xlPaperEnvelopeC3 = 29
	xlPaperEnvelopeC4 = 30
	xlPaperEnvelopeC5 = 28
	xlPaperEnvelopeC6 = 31
	xlPaperEnvelopeC65 = 32
	xlPaperEnvelopeDL = 27
	xlPaperEnvelopeItaly = 36
	xlPaperEnvelopeMonarch = 37
	xlPaperEnvelopePersonal = 38
	xlPaperEsheet = 26
	xlPaperExecutive = 7
	xlPaperFanfoldLegalGerman = 41
	xlPaperFanfoldStdGerman = 40
	xlPaperFanfoldUS = 39
	xlPaperFolio = 14
	xlPaperLedger = 4
	xlPaperLegal = 5
	xlPaperLetter = 1
	xlPaperLetterSmall = 2
	xlPaperNote = 18
	xlPaperQuarto = 15
	xlPaperStatement = 6
	xlPaperTabloid = 3
	xlPaperUser = 256
End Enum

Enum XlPasteSpecialOperation
	xlPasteSpecialOperationAdd = 2
	xlPasteSpecialOperationDivide = 5
	xlPasteSpecialOperationMultiply = 4
	xlPasteSpecialOperationNone = -4142
	xlPasteSpecialOperationSubtract = 3
End Enum

Enum XlPasteType
	xlPasteAll = -4104
	xlPasteAllUsingSourceTheme = 13
	xlPasteAllMergingConditionalFormats = 14
	xlPasteAllExceptBorders = 7
	xlPasteFormats = -4122
	xlPasteFormulas = -4123
	xlPasteComments = -4144
	xlPasteValues = -4163
	xlPasteColumnWidths = 8
	xlPasteValidation = 6
	xlPasteFormulasAndNumberFormats = 11
	xlPasteValuesAndNumberFormats = 12
End Enum

Enum XlPhoneticCharacterType
	xlKatakanaHalf = 0
	xlKatakana = 1
	xlHiragana = 2
	xlNoConversion = 3
End Enum

Enum XlPhoneticAlignment
	xlPhoneticAlignNoControl = 0
	xlPhoneticAlignLeft = 1
	xlPhoneticAlignCenter = 2
	xlPhoneticAlignDistributed = 3
End Enum

Enum XlPictureAppearance
	xlPrinter = 2
	xlScreen = 1
End Enum

Enum XlPivotFieldOrientation
	xlColumnField = 2
	xlDataField = 4
	xlHidden = 0
	xlPageField = 3
	xlRowField = 1
End Enum

Enum XlPivotFieldCalculation
	xlDifferenceFrom = 2
	xlIndex = 9
	xlNoAdditionalCalculation = -4143
	xlPercentDifferenceFrom = 4
	xlPercentOf = 3
	xlPercentOfColumn = 7
	xlPercentOfRow = 6
	xlPercentOfTotal = 8
	xlRunningTotal = 5
	xlPercentOfParentRow = 10
	xlPercentOfParentColumn = 11
	xlPercentOfParent = 12
	xlPercentRunningTotal = 13
	xlRankAscending = 14
	xlRankDecending = 15
End Enum

Enum XlPlacement
	xlFreeFloating = 3
	xlMove = 2
	xlMoveAndSize = 1
End Enum

Enum XlPlatform
	xlMacintosh = 1
	xlMSDOS = 3
	xlWindows = 2
End Enum

Enum XlPrintLocation
	xlPrintSheetEnd = 1
	xlPrintInPlace = 16
	xlPrintNoComments = -4142
End Enum

Enum XlPriority
	xlPriorityHigh = -4127
	xlPriorityLow = -4134
	xlPriorityNormal = -4143
End Enum

Enum XlPTSelectionMode
	xlLabelOnly = 1
	xlDataAndLabel = 0
	xlDataOnly = 2
	xlOrigin = 3
	xlButton = 15
	xlBlanks = 4
	xlFirstRow = 256
End Enum

Enum XlRangeAutoFormat
	xlRangeAutoFormat3DEffects1 = 13
	xlRangeAutoFormat3DEffects2 = 14
	xlRangeAutoFormatAccounting1 = 4
	xlRangeAutoFormatAccounting2 = 5
	xlRangeAutoFormatAccounting3 = 6
	xlRangeAutoFormatAccounting4 = 17
	xlRangeAutoFormatClassic1 = 1
	xlRangeAutoFormatClassic2 = 2
	xlRangeAutoFormatClassic3 = 3
	xlRangeAutoFormatColor1 = 7
	xlRangeAutoFormatColor2 = 8
	xlRangeAutoFormatColor3 = 9
	xlRangeAutoFormatList1 = 10
	xlRangeAutoFormatList2 = 11
	xlRangeAutoFormatList3 = 12
	xlRangeAutoFormatLocalFormat1 = 15
	xlRangeAutoFormatLocalFormat2 = 16
	xlRangeAutoFormatLocalFormat3 = 19
	xlRangeAutoFormatLocalFormat4 = 20
	xlRangeAutoFormatReport1 = 21
	xlRangeAutoFormatReport2 = 22
	xlRangeAutoFormatReport3 = 23
	xlRangeAutoFormatReport4 = 24
	xlRangeAutoFormatReport5 = 25
	xlRangeAutoFormatReport6 = 26
	xlRangeAutoFormatReport7 = 27
	xlRangeAutoFormatReport8 = 28
	xlRangeAutoFormatReport9 = 29
	xlRangeAutoFormatReport10 = 30
	xlRangeAutoFormatClassicPivotTable = 31
	xlRangeAutoFormatTable1 = 32
	xlRangeAutoFormatTable2 = 33
	xlRangeAutoFormatTable3 = 34
	xlRangeAutoFormatTable4 = 35
	xlRangeAutoFormatTable5 = 36
	xlRangeAutoFormatTable6 = 37
	xlRangeAutoFormatTable7 = 38
	xlRangeAutoFormatTable8 = 39
	xlRangeAutoFormatTable9 = 40
	xlRangeAutoFormatTable10 = 41
	xlRangeAutoFormatPTNone = 42
	xlRangeAutoFormatNone = -4142
	xlRangeAutoFormatSimple = -4154
End Enum

Enum XlReferenceType
	xlAbsolute = 1
	xlAbsRowRelColumn = 2
	xlRelative = 4
	xlRelRowAbsColumn = 3
End Enum

Enum XlLayoutFormType
	xlTabular = 0
	xlOutline = 1
End Enum

Enum XlRoutingSlipDelivery
	xlAllAtOnce = 2
	xlOneAfterAnother = 1
End Enum

Enum XlRoutingSlipStatus
	xlNotYetRouted = 0
	xlRoutingComplete = 2
	xlRoutingInProgress = 1
End Enum

Enum XlRunAutoMacro
	xlAutoActivate = 3
	xlAutoClose = 2
	xlAutoDeactivate = 4
	xlAutoOpen = 1
End Enum

Enum XlSaveAction
	xlDoNotSaveChanges = 2
	xlSaveChanges = 1
End Enum

Enum XlSaveAsAccessMode
	xlExclusive = 3
	xlNoChange = 1
	xlShared = 2
End Enum

Enum XlSaveConflictResolution
	xlLocalSessionChanges = 2
	xlOtherSessionChanges = 3
	xlUserResolution = 1
End Enum

Enum XlSearchDirection
	xlNext = 1
	xlPrevious = 2
End Enum

Enum XlSearchOrder
	xlByColumns = 2
	xlByRows = 1
End Enum

Enum XlSheetVisibility
	xlSheetVisible = -1
	xlSheetHidden = 0
	xlSheetVeryHidden = 2
End Enum

Enum XlSortMethod
	xlPinYin = 1
	xlStroke = 2
End Enum

Enum XlSortMethodOld
	xlCodePage = 2
	xlSyllabary = 1
End Enum

Enum XlSortOrder
	xlAscending = 1
	xlDescending = 2
End Enum

Enum XlSortOrientation
	xlSortRows = 2
	xlSortColumns = 1
End Enum

Enum XlSortType
	xlSortLabels = 2
	xlSortValues = 1
End Enum

Enum XlSpecialCellsValue
	xlErrors = 16
	xlLogical = 4
	xlNumbers = 1
	xlTextValues = 2
End Enum

Enum XlSubscribeToFormat
	xlSubscribeToPicture = -4147
	xlSubscribeToText = -4158
End Enum

Enum XlSummaryRow
	xlSummaryAbove = 0
	xlSummaryBelow = 1
End Enum

Enum XlSummaryColumn
	xlSummaryOnLeft = -4131
	xlSummaryOnRight = -4152
End Enum

Enum XlSummaryReportType
	xlSummaryPivotTable = -4148
	xlStandardSummary = 1
End Enum

Enum XlTabPosition
	xlTabPositionFirst = 0
	xlTabPositionLast = 1
End Enum

Enum XlTextParsingType
	xlDelimited = 1
	xlFixedWidth = 2
End Enum

Enum XlTextQualifier
	xlTextQualifierDoubleQuote = 1
	xlTextQualifierNone = -4142
	xlTextQualifierSingleQuote = 2
End Enum

Enum XlWBATemplate
	xlWBATChart = -4109
	xlWBATExcel4IntlMacroSheet = 4
	xlWBATExcel4MacroSheet = 3
	xlWBATWorksheet = -4167
End Enum

Enum XlWindowView
	xlNormalView = 1
	xlPageBreakPreview = 2
	xlPageLayoutView = 3
End Enum

Enum XlXLMMacroType
	xlCommand = 2
	xlFunction = 1
	xlNotXLM = 3
End Enum

Enum XlYesNoGuess
	xlGuess = 0
	xlNo = 2
	xlYes = 1
End Enum

Enum XlBordersIndex
	xlInsideHorizontal = 12
	xlInsideVertical = 11
	xlDiagonalDown = 5
	xlDiagonalUp = 6
	xlEdgeBottom = 9
	xlEdgeLeft = 7
	xlEdgeRight = 10
	xlEdgeTop = 8
End Enum

Enum XlToolbarProtection
	xlNoButtonChanges = 1
	xlNoChanges = 4
	xlNoDockingChanges = 3
	xlToolbarProtectionNone = -4143
	xlNoShapeChanges = 2
End Enum

Enum XlBuiltInDialog
	xlDialogOpen = 1
	xlDialogOpenLinks = 2
	xlDialogSaveAs = 5
	xlDialogFileDelete = 6
	xlDialogPageSetup = 7
	xlDialogPrint = 8
	xlDialogPrinterSetup = 9
	xlDialogArrangeAll = 12
	xlDialogWindowSize = 13
	xlDialogWindowMove = 14
	xlDialogRun = 17
	xlDialogSetPrintTitles = 23
	xlDialogFont = 26
	xlDialogDisplay = 27
	xlDialogProtectDocument = 28
	xlDialogCalculation = 32
	xlDialogExtract = 35
	xlDialogDataDelete = 36
	xlDialogSort = 39
	xlDialogDataSeries = 40
	xlDialogTable = 41
	xlDialogFormatNumber = 42
	xlDialogAlignment = 43
	xlDialogStyle = 44
	xlDialogBorder = 45
	xlDialogCellProtection = 46
	xlDialogColumnWidth = 47
	xlDialogClear = 52
	xlDialogPasteSpecial = 53
	xlDialogEditDelete = 54
	xlDialogInsert = 55
	xlDialogPasteNames = 58
	xlDialogDefineName = 61
	xlDialogCreateNames = 62
	xlDialogFormulaGoto = 63
	xlDialogFormulaFind = 64
	xlDialogGalleryArea = 67
	xlDialogGalleryBar = 68
	xlDialogGalleryColumn = 69
	xlDialogGalleryLine = 70
	xlDialogGalleryPie = 71
	xlDialogGalleryScatter = 72
	xlDialogCombination = 73
	xlDialogGridlines = 76
	xlDialogAxes = 78
	xlDialogAttachText = 80
	xlDialogPatterns = 84
	xlDialogMainChart = 85
	xlDialogOverlay = 86
	xlDialogScale = 87
	xlDialogFormatLegend = 88
	xlDialogFormatText = 89
	xlDialogParse = 91
	xlDialogUnhide = 94
	xlDialogWorkspace = 95
	xlDialogActivate = 103
	xlDialogCopyPicture = 108
	xlDialogDeleteName = 110
	xlDialogDeleteFormat = 111
	xlDialogNew = 119
	xlDialogRowHeight = 127
	xlDialogFormatMove = 128
	xlDialogFormatSize = 129
	xlDialogFormulaReplace = 130
	xlDialogSelectSpecial = 132
	xlDialogApplyNames = 133
	xlDialogReplaceFont = 134
	xlDialogSplit = 137
	xlDialogOutline = 142
	xlDialogSaveWorkbook = 145
	xlDialogCopyChart = 147
	xlDialogFormatFont = 150
	xlDialogNote = 154
	xlDialogSetUpdateStatus = 159
	xlDialogColorPalette = 161
	xlDialogChangeLink = 166
	xlDialogAppMove = 170
	xlDialogAppSize = 171
	xlDialogMainChartType = 185
	xlDialogOverlayChartType = 186
	xlDialogOpenMail = 188
	xlDialogSendMail = 189
	xlDialogStandardFont = 190
	xlDialogConsolidate = 191
	xlDialogSortSpecial = 192
	xlDialogGallery3dArea = 193
	xlDialogGallery3dColumn = 194
	xlDialogGallery3dLine = 195
	xlDialogGallery3dPie = 196
	xlDialogView3d = 197
	xlDialogGoalSeek = 198
	xlDialogWorkgroup = 199
	xlDialogFillGroup = 200
	xlDialogUpdateLink = 201
	xlDialogPromote = 202
	xlDialogDemote = 203
	xlDialogShowDetail = 204
	xlDialogObjectProperties = 207
	xlDialogSaveNewObject = 208
	xlDialogApplyStyle = 212
	xlDialogAssignToObject = 213
	xlDialogObjectProtection = 214
	xlDialogCreatePublisher = 217
	xlDialogSubscribeTo = 218
	xlDialogShowToolbar = 220
	xlDialogPrintPreview = 222
	xlDialogEditColor = 223
	xlDialogFormatMain = 225
	xlDialogFormatOverlay = 226
	xlDialogEditSeries = 228
	xlDialogDefineStyle = 229
	xlDialogGalleryRadar = 249
	xlDialogEditionOptions = 251
	xlDialogZoom = 256
	xlDialogInsertObject = 259
	xlDialogSize = 261
	xlDialogMove = 262
	xlDialogFormatAuto = 269
	xlDialogGallery3dBar = 272
	xlDialogGallery3dSurface = 273
	xlDialogCustomizeToolbar = 276
	xlDialogWorkbookAdd = 281
	xlDialogWorkbookMove = 282
	xlDialogWorkbookCopy = 283
	xlDialogWorkbookOptions = 284
	xlDialogSaveWorkspace = 285
	xlDialogChartWizard = 288
	xlDialogAssignToTool = 293
	xlDialogPlacement = 300
	xlDialogFillWorkgroup = 301
	xlDialogWorkbookNew = 302
	xlDialogScenarioCells = 305
	xlDialogScenarioAdd = 307
	xlDialogScenarioEdit = 308
	xlDialogScenarioSummary = 311
	xlDialogPivotTableWizard = 312
	xlDialogPivotFieldProperties = 313
	xlDialogOptionsCalculation = 318
	xlDialogOptionsEdit = 319
	xlDialogOptionsView = 320
	xlDialogAddinManager = 321
	xlDialogMenuEditor = 322
	xlDialogAttachToolbars = 323
	xlDialogOptionsChart = 325
	xlDialogVbaInsertFile = 328
	xlDialogVbaProcedureDefinition = 330
	xlDialogRoutingSlip = 336
	xlDialogMailLogon = 339
	xlDialogInsertPicture = 342
	xlDialogGalleryDoughnut = 344
	xlDialogChartTrend = 350
	xlDialogWorkbookInsert = 354
	xlDialogOptionsTransition = 355
	xlDialogOptionsGeneral = 356
	xlDialogFilterAdvanced = 370
	xlDialogMailNextLetter = 378
	xlDialogDataLabel = 379
	xlDialogInsertTitle = 380
	xlDialogFontProperties = 381
	xlDialogMacroOptions = 382
	xlDialogWorkbookUnhide = 384
	xlDialogWorkbookName = 386
	xlDialogGalleryCustom = 388
	xlDialogAddChartAutoformat = 390
	xlDialogChartAddData = 392
	xlDialogTabOrder = 394
	xlDialogSubtotalCreate = 398
	xlDialogWorkbookTabSplit = 415
	xlDialogWorkbookProtect = 417
	xlDialogScrollbarProperties = 420
	xlDialogPivotShowPages = 421
	xlDialogTextToColumns = 422
	xlDialogFormatCharttype = 423
	xlDialogPivotFieldGroup = 433
	xlDialogPivotFieldUngroup = 434
	xlDialogCheckboxProperties = 435
	xlDialogLabelProperties = 436
	xlDialogListboxProperties = 437
	xlDialogEditboxProperties = 438
	xlDialogOpenText = 441
	xlDialogPushbuttonProperties = 445
	xlDialogFilter = 447
	xlDialogFunctionWizard = 450
	xlDialogSaveCopyAs = 456
	xlDialogOptionsListsAdd = 458
	xlDialogSeriesAxes = 460
	xlDialogSeriesX = 461
	xlDialogSeriesY = 462
	xlDialogErrorbarX = 463
	xlDialogErrorbarY = 464
	xlDialogFormatChart = 465
	xlDialogSeriesOrder = 466
	xlDialogMailEditMailer = 470
	xlDialogStandardWidth = 472
	xlDialogScenarioMerge = 473
	xlDialogProperties = 474
	xlDialogSummaryInfo = 474
	xlDialogFindFile = 475
	xlDialogActiveCellFont = 476
	xlDialogVbaMakeAddin = 478
	xlDialogFileSharing = 481
	xlDialogAutoCorrect = 485
	xlDialogCustomViews = 493
	xlDialogInsertNameLabel = 496
	xlDialogSeriesShape = 504
	xlDialogChartOptionsDataLabels = 505
	xlDialogChartOptionsDataTable = 506
	xlDialogSetBackgroundPicture = 509
	xlDialogDataValidation = 525
	xlDialogChartType = 526
	xlDialogChartLocation = 527
	[_xlDialogPhonetic] = 538
	xlDialogChartSourceData = 540
	[_xlDialogChartSourceData] = 541
	xlDialogSeriesOptions = 557
	xlDialogPivotTableOptions = 567
	xlDialogPivotSolveOrder = 568
	xlDialogPivotCalculatedField = 570
	xlDialogPivotCalculatedItem = 572
	xlDialogConditionalFormatting = 583
	xlDialogInsertHyperlink = 596
	xlDialogProtectSharing = 620
	xlDialogOptionsME = 647
	xlDialogPublishAsWebPage = 653
	xlDialogPhonetic = 656
	xlDialogNewWebQuery = 667
	xlDialogImportTextFile = 666
	xlDialogExternalDataProperties = 530
	xlDialogWebOptionsGeneral = 683
	xlDialogWebOptionsFiles = 684
	xlDialogWebOptionsPictures = 685
	xlDialogWebOptionsEncoding = 686
	xlDialogWebOptionsFonts = 687
	xlDialogPivotClientServerSet = 689
	xlDialogPropertyFields = 754
	xlDialogSearch = 731
	xlDialogEvaluateFormula = 709
	xlDialogDataLabelMultiple = 723
	xlDialogChartOptionsDataLabelMultiple = 724
	xlDialogErrorChecking = 732
	xlDialogWebOptionsBrowsers = 773
	xlDialogCreateList = 796
	xlDialogPermission = 832
	xlDialogMyPermission = 834
	xlDialogDocumentInspector = 862
	xlDialogNameManager = 977
	xlDialogNewName = 978
	xlDialogSparklineInsertLine = 1133
	xlDialogSparklineInsertColumn = 1134
	xlDialogSparklineInsertWinLoss = 1135
	xlDialogSlicerSettings = 1179
	xlDialogSlicerCreation = 1182
	xlDialogSlicerPivotTableConnections = 1184
	xlDialogPivotTableSlicerConnections = 1183
	xlDialogPivotTableWhatIfAnalysisSettings = 1153
	xlDialogSetManager = 1109
	xlDialogSetMDXEditor = 1208
	xlDialogSetTupleEditorOnRows = 1107
	xlDialogSetTupleEditorOnColumns = 1108
	xlDialogManageRelationships = 1271
	xlDialogCreateRelationship = 1272
	xlDialogRecommendedPivotTables = 1258
	xlDialogForecastETS = 1300
	xlDialogPivotDefaultLayout = 1361
End Enum

Enum XlParameterType
	xlPrompt = 0
	xlConstant = 1
	xlRange = 2
End Enum

Enum XlParameterDataType
	xlParamTypeUnknown = 0
	xlParamTypeChar = 1
	xlParamTypeNumeric = 2
	xlParamTypeDecimal = 3
	xlParamTypeInteger = 4
	xlParamTypeSmallInt = 5
	xlParamTypeFloat = 6
	xlParamTypeReal = 7
	xlParamTypeDouble = 8
	xlParamTypeVarChar = 12
	xlParamTypeDate = 9
	xlParamTypeTime = 10
	xlParamTypeTimestamp = 11
	xlParamTypeLongVarChar = -1
	xlParamTypeBinary = -2
	xlParamTypeVarBinary = -3
	xlParamTypeLongVarBinary = -4
	xlParamTypeBigInt = -5
	xlParamTypeTinyInt = -6
	xlParamTypeBit = -7
	xlParamTypeWChar = -8
End Enum

Enum XlFormControl
	xlButtonControl = 0
	xlCheckBox = 1
	xlDropDown = 2
	xlEditBox = 3
	xlGroupBox = 4
	xlLabel = 5
	xlListBox = 6
	xlOptionButton = 7
	xlScrollBar = 8
	xlSpinner = 9
End Enum

Enum XlSourceType
	xlSourceWorkbook = 0
	xlSourceSheet = 1
	xlSourcePrintArea = 2
	xlSourceAutoFilter = 3
	xlSourceRange = 4
	xlSourceChart = 5
	xlSourcePivotTable = 6
	xlSourceQuery = 7
End Enum

Enum XlHtmlType
	xlHtmlStatic = 0
	xlHtmlCalc = 1
	xlHtmlList = 2
	xlHtmlChart = 3
End Enum

Enum XlPivotFormatType
	xlReport1 = 0
	xlReport2 = 1
	xlReport3 = 2
	xlReport4 = 3
	xlReport5 = 4
	xlReport6 = 5
	xlReport7 = 6
	xlReport8 = 7
	xlReport9 = 8
	xlReport10 = 9
	xlTable1 = 10
	xlTable2 = 11
	xlTable3 = 12
	xlTable4 = 13
	xlTable5 = 14
	xlTable6 = 15
	xlTable7 = 16
	xlTable8 = 17
	xlTable9 = 18
	xlTable10 = 19
	xlPTClassic = 20
	xlPTNone = 21
End Enum

Enum XlCmdType
	xlCmdCube = 1
	xlCmdSql = 2
	xlCmdTable = 3
	xlCmdDefault = 4
	xlCmdList = 5
	xlCmdTableCollection = 6
	xlCmdExcel = 7
	xlCmdDAX = 8
End Enum

Enum XlColumnDataType
	xlGeneralFormat = 1
	xlTextFormat = 2
	xlMDYFormat = 3
	xlDMYFormat = 4
	xlYMDFormat = 5
	xlMYDFormat = 6
	xlDYMFormat = 7
	xlYDMFormat = 8
	xlSkipColumn = 9
	xlEMDFormat = 10
End Enum

Enum XlQueryType
	xlODBCQuery = 1
	xlDAORecordset = 2
	xlWebQuery = 4
	xlOLEDBQuery = 5
	xlTextImport = 6
	xlADORecordset = 7
End Enum

Enum XlWebSelectionType
	xlEntirePage = 1
	xlAllTables = 2
	xlSpecifiedTables = 3
End Enum

Enum XlCubeFieldType
	xlHierarchy = 1
	xlMeasure = 2
	xlSet = 3
End Enum

Enum XlWebFormatting
	xlWebFormattingAll = 1
	xlWebFormattingRTF = 2
	xlWebFormattingNone = 3
End Enum

Enum XlDisplayDrawingObjects
	xlDisplayShapes = -4104
	xlHide = 3
	xlPlaceholders = 2
End Enum

Enum XlSubtototalLocationType
	xlAtTop = 1
	xlAtBottom = 2
End Enum

Enum XlPivotTableVersionList
	xlPivotTableVersion2000 = 0
	xlPivotTableVersion10 = 1
	xlPivotTableVersion11 = 2
	xlPivotTableVersion12 = 3
	xlPivotTableVersion14 = 4
	xlPivotTableVersion15 = 5
	xlPivotTableVersion16 = 6
	xlPivotTableVersion17 = 7
	xlPivotTableVersion18 = 8
	xlPivotTableVersionCurrent = -1
End Enum

Enum XlPrintErrors
	xlPrintErrorsDisplayed = 0
	xlPrintErrorsBlank = 1
	xlPrintErrorsDash = 2
	xlPrintErrorsNA = 3
End Enum

Enum XlPivotCellType
	xlPivotCellValue = 0
	xlPivotCellPivotItem = 1
	xlPivotCellSubtotal = 2
	xlPivotCellGrandTotal = 3
	xlPivotCellDataField = 4
	xlPivotCellPivotField = 5
	xlPivotCellPageFieldItem = 6
	xlPivotCellCustomSubtotal = 7
	xlPivotCellDataPivotField = 8
	xlPivotCellBlankCell = 9
End Enum

Enum XlPivotTableMissingItems
	xlMissingItemsDefault = -1
	xlMissingItemsNone = 0
	xlMissingItemsMax = 32500
	xlMissingItemsMax2 = 1048576
End Enum

Enum XlCalculationState
	xlDone = 0
	xlCalculating = 1
	xlPending = 2
End Enum

Enum XlCalculationInterruptKey
	xlNoKey = 0
	xlEscKey = 1
	xlAnyKey = 2
End Enum

Enum XlSortDataOption
	xlSortNormal = 0
	xlSortTextAsNumbers = 1
End Enum

Enum XlUpdateLinks
	xlUpdateLinksUserSetting = 1
	xlUpdateLinksNever = 2
	xlUpdateLinksAlways = 3
End Enum

Enum XlLinkStatus
	xlLinkStatusOK = 0
	xlLinkStatusMissingFile = 1
	xlLinkStatusMissingSheet = 2
	xlLinkStatusOld = 3
	xlLinkStatusSourceNotCalculated = 4
	xlLinkStatusIndeterminate = 5
	xlLinkStatusNotStarted = 6
	xlLinkStatusInvalidName = 7
	xlLinkStatusSourceNotOpen = 8
	xlLinkStatusSourceOpen = 9
	xlLinkStatusCopiedValues = 10
End Enum

Enum XlSearchWithin
	xlWithinSheet = 1
	xlWithinWorkbook = 2
End Enum

Enum XlCorruptLoad
	xlNormalLoad = 0
	xlRepairFile = 1
	xlExtractData = 2
End Enum

Enum XlRobustConnect
	xlAsRequired = 0
	xlAlways = 1
	xlNever = 2
End Enum

Enum XlErrorChecks
	xlEvaluateToError = 1
	xlTextDate = 2
	xlNumberAsText = 3
	xlInconsistentFormula = 4
	xlOmittedCells = 5
	xlUnlockedFormulaCells = 6
	xlEmptyCellReferences = 7
	xlListDataValidation = 8
	xlInconsistentListFormula = 9
	xlMisleadingFormat = 10
	xlOutdatedLinkedDataType = 11
	xlStaleValue = 12
End Enum

Enum XlDataLabelSeparator
	xlDataLabelSeparatorDefault = 1
End Enum

Enum XlSmartTagDisplayMode
	xlIndicatorAndButton = 0
	xlDisplayNone = 1
	xlButtonOnly = 2
End Enum

Enum XlRangeValueDataType
	xlRangeValueDefault = 10
	xlRangeValueXMLSpreadsheet = 11
	xlRangeValueMSPersistXML = 12
End Enum

Enum XlSpeakDirection
	xlSpeakByRows = 0
	xlSpeakByColumns = 1
End Enum

Enum XlInsertFormatOrigin
	xlFormatFromLeftOrAbove = 0
	xlFormatFromRightOrBelow = 1
End Enum

Enum XlArabicModes
	xlArabicNone = 0
	xlArabicStrictAlefHamza = 1
	xlArabicStrictFinalYaa = 2
	xlArabicBothStrict = 3
End Enum

Enum XlImportDataAs
	xlQueryTable = 0
	xlPivotTableReport = 1
	xlTable = 2
End Enum

Enum XlCalculatedMemberType
	xlCalculatedMember = 0
	xlCalculatedSet = 1
	xlCalculatedMeasure = 2
End Enum

Enum XlHebrewModes
	xlHebrewFullScript = 0
	xlHebrewPartialScript = 1
	xlHebrewMixedScript = 2
	xlHebrewMixedAuthorizedScript = 3
End Enum

Enum XlListObjectSourceType
	xlSrcExternal = 0
	xlSrcRange = 1
	xlSrcXml = 2
	xlSrcQuery = 3
	xlSrcModel = 4
End Enum

Enum XlTextVisualLayoutType
	xlTextVisualLTR = 1
	xlTextVisualRTL = 2
End Enum

Enum XlListDataType
	xlListDataTypeNone = 0
	xlListDataTypeText = 1
	xlListDataTypeMultiLineText = 2
	xlListDataTypeNumber = 3
	xlListDataTypeCurrency = 4
	xlListDataTypeDateTime = 5
	xlListDataTypeChoice = 6
	xlListDataTypeChoiceMulti = 7
	xlListDataTypeListLookup = 8
	xlListDataTypeCheckbox = 9
	xlListDataTypeHyperLink = 10
	xlListDataTypeCounter = 11
	xlListDataTypeMultiLineRichText = 12
End Enum

Enum XlTotalsCalculation
	xlTotalsCalculationNone = 0
	xlTotalsCalculationSum = 1
	xlTotalsCalculationAverage = 2
	xlTotalsCalculationCount = 3
	xlTotalsCalculationCountNums = 4
	xlTotalsCalculationMin = 5
	xlTotalsCalculationMax = 6
	xlTotalsCalculationStdDev = 7
	xlTotalsCalculationVar = 8
	xlTotalsCalculationCustom = 9
End Enum

Enum XlXmlLoadOption
	xlXmlLoadPromptUser = 0
	xlXmlLoadOpenXml = 1
	xlXmlLoadImportToList = 2
	xlXmlLoadMapXml = 3
End Enum

Enum XlSmartTagControlType
	xlSmartTagControlSmartTag = 1
	xlSmartTagControlLink = 2
	xlSmartTagControlHelp = 3
	xlSmartTagControlHelpURL = 4
	xlSmartTagControlSeparator = 5
	xlSmartTagControlButton = 6
	xlSmartTagControlLabel = 7
	xlSmartTagControlImage = 8
	xlSmartTagControlCheckbox = 9
	xlSmartTagControlTextbox = 10
	xlSmartTagControlListbox = 11
	xlSmartTagControlCombo = 12
	xlSmartTagControlActiveX = 13
	xlSmartTagControlRadioGroup = 14
End Enum

Enum XlListConflict
	xlListConflictDialog = 0
	xlListConflictRetryAllConflicts = 1
	xlListConflictDiscardAllConflicts = 2
	xlListConflictError = 3
End Enum

Enum XlXmlExportResult
	xlXmlExportSuccess = 0
	xlXmlExportValidationFailed = 1
End Enum

Enum XlXmlImportResult
	xlXmlImportSuccess = 0
	xlXmlImportElementsTruncated = 1
	xlXmlImportValidationFailed = 2
End Enum

Enum XlRemoveDocInfoType
	xlRDIComments = 1
	xlRDIRemovePersonalInformation = 4
	xlRDIEmailHeader = 5
	xlRDIRoutingSlip = 6
	xlRDISendForReview = 7
	xlRDIDocumentProperties = 8
	xlRDIDocumentWorkspace = 10
	xlRDIInkAnnotations = 11
	xlRDIScenarioComments = 12
	xlRDIPublishInfo = 13
	xlRDIDocumentServerProperties = 14
	xlRDIDocumentManagementPolicy = 15
	xlRDIContentType = 16
	xlRDIDefinedNameComments = 18
	xlRDIInactiveDataConnections = 19
	xlRDIPrinterPath = 20
	xlRDIInlineWebExtensions = 21
	xlRDITaskpaneWebExtensions = 22
	xlRDIExcelDataModel = 23
	xlRDIAll = 99
End Enum

Enum XlRgbColor
	rgbAliceBlue = 16775408
	rgbAntiqueWhite = 14150650
	rgbAqua = 16776960
	rgbAquamarine = 13959039
	rgbAzure = 16777200
	rgbBeige = 14480885
	rgbBisque = 12903679
	rgbBlack = 0
	rgbBlanchedAlmond = 13495295
	rgbBlue = 16711680
	rgbBlueViolet = 14822282
	rgbBrown = 2763429
	rgbBurlyWood = 8894686
	rgbCadetBlue = 10526303
	rgbChartreuse = 65407
	rgbCoral = 5275647
	rgbCornflowerBlue = 15570276
	rgbCornsilk = 14481663
	rgbCrimson = 3937500
	rgbDarkBlue = 9109504
	rgbDarkCyan = 9145088
	rgbDarkGoldenrod = 755384
	rgbDarkGreen = 25600
	rgbDarkGray = 11119017
	rgbDarkGrey = 11119017
	rgbDarkKhaki = 7059389
	rgbDarkMagenta = 9109643
	rgbDarkOliveGreen = 3107669
	rgbDarkOrange = 36095
	rgbDarkOrchid = 13382297
	rgbDarkRed = 139
	rgbDarkSalmon = 8034025
	rgbDarkSeaGreen = 9419919
	rgbDarkSlateBlue = 9125192
	rgbDarkSlateGray = 5197615
	rgbDarkSlateGrey = 5197615
	rgbDarkTurquoise = 13749760
	rgbDarkViolet = 13828244
	rgbDeepPink = 9639167
	rgbDeepSkyBlue = 16760576
	rgbDimGray = 6908265
	rgbDimGrey = 6908265
	rgbDodgerBlue = 16748574
	rgbFireBrick = 2237106
	rgbFloralWhite = 15792895
	rgbForestGreen = 2263842
	rgbFuchsia = 16711935
	rgbGainsboro = 14474460
	rgbGhostWhite = 16775416
	rgbGold = 55295
	rgbGoldenrod = 2139610
	rgbGray = 8421504
	rgbGreen = 32768
	rgbGrey = 8421504
	rgbGreenYellow = 3145645
	rgbHoneydew = 15794160
	rgbHotPink = 11823615
	rgbIndianRed = 6053069
	rgbIndigo = 8519755
	rgbIvory = 15794175
	rgbKhaki = 9234160
	rgbLavender = 16443110
	rgbLavenderBlush = 16118015
	rgbLawnGreen = 64636
	rgbLemonChiffon = 13499135
	rgbLightBlue = 15128749
	rgbLightCoral = 8421616
	rgbLightCyan = 9145088
	rgbLightGoldenrodYellow = 13826810
	rgbLightGray = 13882323
	rgbLightGreen = 9498256
	rgbLightGrey = 13882323
	rgbLightPink = 12695295
	rgbLightSalmon = 8036607
	rgbLightSeaGreen = 11186720
	rgbLightSkyBlue = 16436871
	rgbLightSlateGray = 10061943
	rgbLightSlateGrey = 10061943
	rgbLightSteelBlue = 14599344
	rgbLightYellow = 14745599
	rgbLime = 65280
	rgbLimeGreen = 3329330
	rgbLinen = 15134970
	rgbMaroon = 128
	rgbMediumAquamarine = 11206502
	rgbMediumBlue = 13434880
	rgbMediumOrchid = 13850042
	rgbMediumPurple = 14381203
	rgbMediumSeaGreen = 7451452
	rgbMediumSlateBlue = 15624315
	rgbMediumSpringGreen = 10156544
	rgbMediumTurquoise = 13422920
	rgbMediumVioletRed = 8721863
	rgbMidnightBlue = 7346457
	rgbMintCream = 16449525
	rgbMistyRose = 14804223
	rgbMoccasin = 11920639
	rgbNavajoWhite = 11394815
	rgbNavy = 8388608
	rgbNavyBlue = 8388608
	rgbOldLace = 15136253
	rgbOlive = 32896
	rgbOliveDrab = 2330219
	rgbOrange = 42495
	rgbOrangeRed = 17919
	rgbOrchid = 14053594
	rgbPaleGoldenrod = 7071982
	rgbPaleGreen = 10025880
	rgbPaleTurquoise = 15658671
	rgbPaleVioletRed = 9662683
	rgbPapayaWhip = 14020607
	rgbPeachPuff = 12180223
	rgbPeru = 4163021
	rgbPink = 13353215
	rgbPlum = 14524637
	rgbPowderBlue = 15130800
	rgbPurple = 8388736
	rgbRed = 255
	rgbRosyBrown = 9408444
	rgbRoyalBlue = 14772545
	rgbSalmon = 7504122
	rgbSandyBrown = 6333684
	rgbSeaGreen = 5737262
	rgbSeashell = 15660543
	rgbSienna = 2970272
	rgbSilver = 12632256
	rgbSkyBlue = 15453831
	rgbSlateBlue = 13458026
	rgbSlateGray = 9470064
	rgbSlateGrey = 9470064
	rgbSnow = 16448255
	rgbSpringGreen = 8388352
	rgbSteelBlue = 11829830
	rgbTan = 9221330
	rgbTeal = 8421376
	rgbThistle = 14204888
	rgbTomato = 4678655
	rgbTurquoise = 13688896
	rgbYellow = 65535
	rgbYellowGreen = 3329434
	rgbViolet = 15631086
	rgbWheat = 11788021
	rgbWhite = 16777215
	rgbWhiteSmoke = 16119285
End Enum

Enum XlStdColorScale
	xlColorScaleRYG = 1
	xlColorScaleGYR = 2
	xlColorScaleBlackWhite = 3
	xlColorScaleWhiteBlack = 4
End Enum

Enum XlConditionValueTypes
	xlConditionValueNone = -1
	xlConditionValueNumber = 0
	xlConditionValueLowestValue = 1
	xlConditionValueHighestValue = 2
	xlConditionValuePercent = 3
	xlConditionValueFormula = 4
	xlConditionValuePercentile = 5
	xlConditionValueAutomaticMin = 6
	xlConditionValueAutomaticMax = 7
End Enum

Enum XlFormatFilterTypes
	xlFilterBottom = 0
	xlFilterTop = 1
	xlFilterBottomPercent = 2
	xlFilterTopPercent = 3
End Enum

Enum XlContainsOperator
	xlContains = 0
	xlDoesNotContain = 1
	xlBeginsWith = 2
	xlEndsWith = 3
End Enum

Enum XlAboveBelow
	xlAboveAverage = 0
	xlBelowAverage = 1
	xlEqualAboveAverage = 2
	xlEqualBelowAverage = 3
	xlAboveStdDev = 4
	xlBelowStdDev = 5
End Enum

Enum XlLookFor
	xlLookForBlanks = 0
	xlLookForErrors = 1
	xlLookForFormulas = 2
End Enum

Enum XlTimePeriods
	xlToday = 0
	xlYesterday = 1
	xlLast7Days = 2
	xlThisWeek = 3
	xlLastWeek = 4
	xlLastMonth = 5
	xlTomorrow = 6
	xlNextWeek = 7
	xlNextMonth = 8
	xlThisMonth = 9
End Enum

Enum XlDupeUnique
	xlUnique = 0
	xlDuplicate = 1
End Enum

Enum XlTopBottom
	xlTop10Top = 1
	xlTop10Bottom = 0
End Enum

Enum XlIconSet
	xlCustomSet = -1
	xl3Arrows = 1
	xl3ArrowsGray = 2
	xl3Flags = 3
	xl3TrafficLights1 = 4
	xl3TrafficLights2 = 5
	xl3Signs = 6
	xl3Symbols = 7
	xl3Symbols2 = 8
	xl4Arrows = 9
	xl4ArrowsGray = 10
	xl4RedToBlack = 11
	xl4CRV = 12
	xl4TrafficLights = 13
	xl5Arrows = 14
	xl5ArrowsGray = 15
	xl5CRV = 16
	xl5Quarters = 17
	xl3Stars = 18
	xl3Triangles = 19
	xl5Boxes = 20
End Enum

Enum XlThemeFont
	xlThemeFontNone = 0
	xlThemeFontMajor = 1
	xlThemeFontMinor = 2
End Enum

Enum XlPivotLineType
	xlPivotLineRegular = 0
	xlPivotLineSubtotal = 1
	xlPivotLineGrandTotal = 2
	xlPivotLineBlank = 3
End Enum

Enum XlCheckInVersionType
	xlCheckInMinorVersion = 0
	xlCheckInMajorVersion = 1
	xlCheckInOverwriteVersion = 2
End Enum

Enum XlPropertyDisplayedIn
	xlDisplayPropertyInPivotTable = 1
	xlDisplayPropertyInTooltip = 2
	xlDisplayPropertyInPivotTableAndTooltip = 3
End Enum

Enum XlConnectionType
	xlConnectionTypeOLEDB = 1
	xlConnectionTypeODBC = 2
	xlConnectionTypeXMLMAP = 3
	xlConnectionTypeTEXT = 4
	xlConnectionTypeWEB = 5
	xlConnectionTypeDATAFEED = 6
	xlConnectionTypeMODEL = 7
	xlConnectionTypeWORKSHEET = 8
	xlConnectionTypeNOSOURCE = 9
End Enum

Enum XlActionType
	xlActionTypeUrl = 1
	xlActionTypeRowset = 16
	xlActionTypeReport = 128
	xlActionTypeDrillthrough = 256
End Enum

Enum XlLayoutRowType
	xlCompactRow = 0
	xlTabularRow = 1
	xlOutlineRow = 2
End Enum

Enum XlMeasurementUnits
	xlInches = 0
	xlCentimeters = 1
	xlMillimeters = 2
End Enum

Enum XlPivotFilterType
	xlTopCount = 1
	xlBottomCount = 2
	xlTopPercent = 3
	xlBottomPercent = 4
	xlTopSum = 5
	xlBottomSum = 6
	xlValueEquals = 7
	xlValueDoesNotEqual = 8
	xlValueIsGreaterThan = 9
	xlValueIsGreaterThanOrEqualTo = 10
	xlValueIsLessThan = 11
	xlValueIsLessThanOrEqualTo = 12
	xlValueIsBetween = 13
	xlValueIsNotBetween = 14
	xlCaptionEquals = 15
	xlCaptionDoesNotEqual = 16
	xlCaptionBeginsWith = 17
	xlCaptionDoesNotBeginWith = 18
	xlCaptionEndsWith = 19
	xlCaptionDoesNotEndWith = 20
	xlCaptionContains = 21
	xlCaptionDoesNotContain = 22
	xlCaptionIsGreaterThan = 23
	xlCaptionIsGreaterThanOrEqualTo = 24
	xlCaptionIsLessThan = 25
	xlCaptionIsLessThanOrEqualTo = 26
	xlCaptionIsBetween = 27
	xlCaptionIsNotBetween = 28
	xlSpecificDate = 29
	xlNotSpecificDate = 30
	xlBefore = 31
	xlBeforeOrEqualTo = 32
	xlAfter = 33
	xlAfterOrEqualTo = 34
	xlDateBetween = 35
	xlDateNotBetween = 36
	xlDateTomorrow = 37
	xlDateToday = 38
	xlDateYesterday = 39
	xlDateNextWeek = 40
	xlDateThisWeek = 41
	xlDateLastWeek = 42
	xlDateNextMonth = 43
	xlDateThisMonth = 44
	xlDateLastMonth = 45
	xlDateNextQuarter = 46
	xlDateThisQuarter = 47
	xlDateLastQuarter = 48
	xlDateNextYear = 49
	xlDateThisYear = 50
	xlDateLastYear = 51
	xlYearToDate = 52
	xlAllDatesInPeriodQuarter1 = 53
	xlAllDatesInPeriodQuarter2 = 54
	xlAllDatesInPeriodQuarter3 = 55
	xlAllDatesInPeriodQuarter4 = 56
	xlAllDatesInPeriodJanuary = 57
	xlAllDatesInPeriodFebruary = 58
	xlAllDatesInPeriodMarch = 59
	xlAllDatesInPeriodApril = 60
	xlAllDatesInPeriodMay = 61
	xlAllDatesInPeriodJune = 62
	xlAllDatesInPeriodJuly = 63
	xlAllDatesInPeriodAugust = 64
	xlAllDatesInPeriodSeptember = 65
	xlAllDatesInPeriodOctober = 66
	xlAllDatesInPeriodNovember = 67
	xlAllDatesInPeriodDecember = 68
End Enum

Enum XlCredentialsMethod
	xlCredentialsMethodIntegrated = 0
	xlCredentialsMethodNone = 1
	xlCredentialsMethodStored = 2
End Enum

Enum XlCubeFieldSubType
	xlCubeHierarchy = 1
	xlCubeMeasure = 2
	xlCubeSet = 3
	xlCubeAttribute = 4
	xlCubeCalculatedMeasure = 5
	xlCubeKPIValue = 6
	xlCubeKPIGoal = 7
	xlCubeKPIStatus = 8
	xlCubeKPITrend = 9
	xlCubeKPIWeight = 10
	xlCubeImplicitMeasure = 11
End Enum

Enum XlSortOn
	xlSortOnValues = 0
	xlSortOnCellColor = 1
	xlSortOnFontColor = 2
	xlSortOnIcon = 3
End Enum

Enum XlDynamicFilterCriteria
	xlFilterToday = 1
	xlFilterYesterday = 2
	xlFilterTomorrow = 3
	xlFilterThisWeek = 4
	xlFilterLastWeek = 5
	xlFilterNextWeek = 6
	xlFilterThisMonth = 7
	xlFilterLastMonth = 8
	xlFilterNextMonth = 9
	xlFilterThisQuarter = 10
	xlFilterLastQuarter = 11
	xlFilterNextQuarter = 12
	xlFilterThisYear = 13
	xlFilterLastYear = 14
	xlFilterNextYear = 15
	xlFilterYearToDate = 16
	xlFilterAllDatesInPeriodQuarter1 = 17
	xlFilterAllDatesInPeriodQuarter2 = 18
	xlFilterAllDatesInPeriodQuarter3 = 19
	xlFilterAllDatesInPeriodQuarter4 = 20
	xlFilterAllDatesInPeriodJanuary = 21
	xlFilterAllDatesInPeriodFebruray = 22
	xlFilterAllDatesInPeriodMarch = 23
	xlFilterAllDatesInPeriodApril = 24
	xlFilterAllDatesInPeriodMay = 25
	xlFilterAllDatesInPeriodJune = 26
	xlFilterAllDatesInPeriodJuly = 27
	xlFilterAllDatesInPeriodAugust = 28
	xlFilterAllDatesInPeriodSeptember = 29
	xlFilterAllDatesInPeriodOctober = 30
	xlFilterAllDatesInPeriodNovember = 31
	xlFilterAllDatesInPeriodDecember = 32
	xlFilterAboveAverage = 33
	xlFilterBelowAverage = 34
End Enum

Enum XlFilterAllDatesInPeriod
	xlFilterAllDatesInPeriodYear = 0
	xlFilterAllDatesInPeriodMonth = 1
	xlFilterAllDatesInPeriodDay = 2
	xlFilterAllDatesInPeriodHour = 3
	xlFilterAllDatesInPeriodMinute = 4
	xlFilterAllDatesInPeriodSecond = 5
End Enum

Enum XlTableStyleElementType
	xlWholeTable = 0
	xlHeaderRow = 1
	xlTotalRow = 2
	xlGrandTotalRow = 2
	xlFirstColumn = 3
	xlLastColumn = 4
	xlGrandTotalColumn = 4
	xlRowStripe1 = 5
	xlRowStripe2 = 6
	xlColumnStripe1 = 7
	xlColumnStripe2 = 8
	xlFirstHeaderCell = 9
	xlLastHeaderCell = 10
	xlFirstTotalCell = 11
	xlLastTotalCell = 12
	xlSubtotalColumn1 = 13
	xlSubtotalColumn2 = 14
	xlSubtotalColumn3 = 15
	xlSubtotalRow1 = 16
	xlSubtotalRow2 = 17
	xlSubtotalRow3 = 18
	xlBlankRow = 19
	xlColumnSubheading1 = 20
	xlColumnSubheading2 = 21
	xlColumnSubheading3 = 22
	xlRowSubheading1 = 23
	xlRowSubheading2 = 24
	xlRowSubheading3 = 25
	xlPageFieldLabels = 26
	xlPageFieldValues = 27
	xlSlicerUnselectedItemWithData = 28
	xlSlicerUnselectedItemWithNoData = 29
	xlSlicerSelectedItemWithData = 30
	xlSlicerSelectedItemWithNoData = 31
	xlSlicerHoveredUnselectedItemWithData = 32
	xlSlicerHoveredSelectedItemWithData = 33
	xlSlicerHoveredUnselectedItemWithNoData = 34
	xlSlicerHoveredSelectedItemWithNoData = 35
	xlTimelineSelectionLabel = 36
	xlTimelineTimeLevel = 37
	xlTimelinePeriodLabels1 = 38
	xlTimelinePeriodLabels2 = 39
	xlTimelineSelectedTimeBlock = 40
	xlTimelineUnselectedTimeBlock = 41
	xlTimelineSelectedTimeBlockSpace = 42
End Enum

Enum XlPivotConditionScope
	xlSelectionScope = 0
	xlFieldsScope = 1
	xlDataFieldScope = 2
End Enum

Enum XlCalcFor
	xlAllValues = 0
	xlRowGroups = 1
	xlColGroups = 2
End Enum

Enum XlThemeColor
	xlThemeColorDark1 = 1
	xlThemeColorLight1 = 2
	xlThemeColorDark2 = 3
	xlThemeColorLight2 = 4
	xlThemeColorAccent1 = 5
	xlThemeColorAccent2 = 6
	xlThemeColorAccent3 = 7
	xlThemeColorAccent4 = 8
	xlThemeColorAccent5 = 9
	xlThemeColorAccent6 = 10
	xlThemeColorHyperlink = 11
	xlThemeColorFollowedHyperlink = 12
End Enum

Enum XlFixedFormatType
	xlTypePDF = 0
	xlTypeXPS = 1
End Enum

Enum XlFixedFormatQuality
	xlQualityStandard = 0
	xlQualityMinimum = 1
End Enum

Enum XlChartElementPosition
	xlChartElementPositionAutomatic = -4105
	xlChartElementPositionCustom = -4114
End Enum

Enum XlGenerateTableRefs
	xlGenerateTableRefA1 = 0
	xlGenerateTableRefStruct = 1
End Enum

Enum XlGradientFillType
	xlGradientFillLinear = 0
	xlGradientFillPath = 1
End Enum

Enum XlThreadMode
	xlThreadModeAutomatic = 0
	xlThreadModeManual = 1
End Enum

Enum XlOartHorizontalOverflow
	xlOartHorizontalOverflowOverflow = 0
	xlOartHorizontalOverflowClip = 1
End Enum

Enum XlOartVerticalOverflow
	xlOartVerticalOverflowOverflow = 0
	xlOartVerticalOverflowClip = 1
	xlOartVerticalOverflowEllipsis = 2
End Enum

Enum XlSparkScale
	xlSparkScaleGroup = 1
	xlSparkScaleSingle = 2
	xlSparkScaleCustom = 3
End Enum

Enum XlSparkType
	xlSparkLine = 1
	xlSparkColumn = 2
	xlSparkColumnStacked100 = 3
End Enum

Enum XlSparklineRowCol
	xlSparklineNonSquare = 0
	xlSparklineRowsSquare = 1
	xlSparklineColumnsSquare = 2
End Enum

Enum XlDataBarFillType
	xlDataBarFillSolid = 0
	xlDataBarFillGradient = 1
End Enum

Enum XlDataBarBorderType
	xlDataBarBorderNone = 0
	xlDataBarBorderSolid = 1
End Enum

Enum XlDataBarAxisPosition
	xlDataBarAxisAutomatic = 0
	xlDataBarAxisMidpoint = 1
	xlDataBarAxisNone = 2
End Enum

Enum XlDataBarNegativeColorType
	xlDataBarColor = 0
	xlDataBarSameAsPositive = 1
End Enum

Enum XlAllocation
	xlManualAllocation = 1
	xlAutomaticAllocation = 2
End Enum

Enum XlAllocationValue
	xlAllocateValue = 1
	xlAllocateIncrement = 2
End Enum

Enum XlAllocationMethod
	xlEqualAllocation = 1
	xlWeightedAllocation = 2
End Enum

Enum XlCellChangedState
	xlCellNotChanged = 1
	xlCellChanged = 2
	xlCellChangeApplied = 3
End Enum

Enum XlPivotFieldRepeatLabels
	xlDoNotRepeatLabels = 1
	xlRepeatLabels = 2
End Enum

Enum XlPieSliceIndex
	xlOuterCounterClockwisePoint = 1
	xlOuterCenterPoint = 2
	xlOuterClockwisePoint = 3
	xlMidClockwiseRadiusPoint = 4
	xlCenterPoint = 5
	xlMidCounterClockwiseRadiusPoint = 6
	xlInnerClockwisePoint = 7
	xlInnerCenterPoint = 8
	xlInnerCounterClockwisePoint = 9
End Enum

Enum XlSpanishModes
	xlSpanishTuteoOnly = 0
	xlSpanishTuteoAndVoseo = 1
	xlSpanishVoseoOnly = 2
End Enum

Enum XlSlicerCrossFilterType
	xlSlicerNoCrossFilter = 1
	xlSlicerCrossFilterShowItemsWithDataAtTop = 2
	xlSlicerCrossFilterShowItemsWithNoData = 3
	xlSlicerCrossFilterHideButtonsWithNoData = 4
End Enum

Enum XlSlicerSort
	xlSlicerSortDataSourceOrder = 1
	xlSlicerSortAscending = 2
	xlSlicerSortDescending = 3
End Enum

Enum XlIcon
	xlIconNoCellIcon = -1
	xlIconGreenUpArrow = 1
	xlIconYellowSideArrow = 2
	xlIconRedDownArrow = 3
	xlIconGrayUpArrow = 4
	xlIconGraySideArrow = 5
	xlIconGrayDownArrow = 6
	xlIconGreenFlag = 7
	xlIconYellowFlag = 8
	xlIconRedFlag = 9
	xlIconGreenCircle = 10
	xlIconYellowCircle = 11
	xlIconRedCircleWithBorder = 12
	xlIconBlackCircleWithBorder = 13
	xlIconGreenTrafficLight = 14
	xlIconYellowTrafficLight = 15
	xlIconRedTrafficLight = 16
	xlIconYellowTriangle = 17
	xlIconRedDiamond = 18
	xlIconGreenCheckSymbol = 19
	xlIconYellowExclamationSymbol = 20
	xlIconRedCrossSymbol = 21
	xlIconGreenCheck = 22
	xlIconYellowExclamation = 23
	xlIconRedCross = 24
	xlIconYellowUpInclineArrow = 25
	xlIconYellowDownInclineArrow = 26
	xlIconGrayUpInclineArrow = 27
	xlIconGrayDownInclineArrow = 28
	xlIconRedCircle = 29
	xlIconPinkCircle = 30
	xlIconGrayCircle = 31
	xlIconBlackCircle = 32
	xlIconCircleWithOneWhiteQuarter = 33
	xlIconCircleWithTwoWhiteQuarters = 34
	xlIconCircleWithThreeWhiteQuarters = 35
	xlIconWhiteCircleAllWhiteQuarters = 36
	xlIcon0Bars = 37
	xlIcon1Bar = 38
	xlIcon2Bars = 39
	xlIcon3Bars = 40
	xlIcon4Bars = 41
	xlIconGoldStar = 42
	xlIconHalfGoldStar = 43
	xlIconSilverStar = 44
	xlIconGreenUpTriangle = 45
	xlIconYellowDash = 46
	xlIconRedDownTriangle = 47
	xlIcon4FilledBoxes = 48
	xlIcon3FilledBoxes = 49
	xlIcon2FilledBoxes = 50
	xlIcon1FilledBox = 51
	xlIcon0FilledBoxes = 52
End Enum

Enum XlProtectedViewCloseReason
	xlProtectedViewCloseNormal = 0
	xlProtectedViewCloseEdit = 1
	xlProtectedViewCloseForced = 2
End Enum

Enum XlProtectedViewWindowState
	xlProtectedViewWindowNormal = 0
	xlProtectedViewWindowMinimized = 1
	xlProtectedViewWindowMaximized = 2
End Enum

Enum XlFileValidationPivotMode
	xlFileValidationPivotDefault = 0
	xlFileValidationPivotRun = 1
	xlFileValidationPivotSkip = 2
End Enum

Enum XlPieSliceLocation
	xlHorizontalCoordinate = 1
	xlVerticalCoordinate = 2
End Enum

Enum XlPortugueseReform
	xlPortuguesePreReform = 1
	xlPortuguesePostReform = 2
	xlPortugueseBoth = 3
End Enum

Enum XlQuickAnalysisMode
	xlLensOnly = 0
	xlFormatConditions = 1
	xlRecommendedCharts = 2
	xlTotals = 3
	xlTables = 4
	xlSparklines = 5
End Enum

Enum XlSlicerCacheType
	xlSlicer = 1
	xlTimeline = 2
End Enum

Enum XlCategoryLabelLevel
	xlCategoryLabelLevelNone = -3
	xlCategoryLabelLevelCustom = -2
	xlCategoryLabelLevelAll = -1
End Enum

Enum XlSeriesNameLevel
	xlSeriesNameLevelNone = -3
	xlSeriesNameLevelCustom = -2
	xlSeriesNameLevelAll = -1
End Enum

Enum XlCalcMemNumberFormatType
	xlNumberFormatTypeDefault = 0
	xlNumberFormatTypeNumber = 1
	xlNumberFormatTypePercent = 2
End Enum

Enum XlTimelineLevel
	xlTimelineLevelYears = 0
	xlTimelineLevelQuarters = 1
	xlTimelineLevelMonths = 2
	xlTimelineLevelDays = 3
End Enum

Enum XlFilterStatus
	xlFilterStatusOK = 0
	xlFilterStatusDateWrongOrder = 1
	xlFilterStatusDateHasTime = 2
	xlFilterStatusInvalidDate = 3
End Enum

Enum XlModelChangeSource
	xlChangeByExcel = 0
	xlChangeByPowerPivotAddIn = 1
End Enum

Enum XlParentDataLabelOptions
	xlParentDataLabelOptionsNone = 0
	xlParentDataLabelOptionsBanner = 1
	xlParentDataLabelOptionsOverlapping = 2
End Enum

Enum XlBinsType
	xlBinsTypeAutomatic = 0
	xlBinsTypeCategorical = 1
	xlBinsTypeManual = 2
	xlBinsTypeBinSize = 3
	xlBinsTypeBinCount = 4
End Enum

Enum XlForecastDataCompletion
	xlForecastDataCompletionZeros = 0
	xlForecastDataCompletionInterpolate = 1
End Enum

Enum XlForecastAggregation
	xlForecastAggregationAverage = 1
	xlForecastAggregationCount = 2
	xlForecastAggregationCountA = 3
	xlForecastAggregationMax = 4
	xlForecastAggregationMedian = 5
	xlForecastAggregationMin = 6
	xlForecastAggregationSum = 7
End Enum

Enum XlForecastChartType
	xlForecastChartTypeLine = 0
	xlForecastChartTypeColumn = 1
End Enum

Enum XlPublishToDocsDisclosureScope
	msoPublic = 0
	msoLimited = 1
	msoOrganization = 2
	msoNoOverwrite = 3
End Enum

Enum XlCategorySortOrder
	xlIndexAscending = 0
	xlIndexDescending = 1
	xlCategoryAscending = 2
	xlCategoryDescending = 3
End Enum

Enum XlValueSortOrder
	xlValueNone = 0
	xlValueAscending = 1
	xlValueDescending = 2
End Enum

Enum XlGeoProjectionType
	xlGeoProjectionTypeAutomatic = 0
	xlGeoProjectionTypeMercator = 1
	xlGeoProjectionTypeMiller = 2
	xlGeoProjectionTypeAlbers = 3
	xlGeoProjectionTypeRobinson = 4
End Enum

Enum XlGeoMappingLevel
	xlGeoMappingLevelAutomatic = 0
	xlGeoMappingLevelDataOnly = 1
	xlGeoMappingLevelPostalCode = 2
	xlGeoMappingLevelCounty = 3
	xlGeoMappingLevelState = 4
	xlGeoMappingLevelCountryRegion = 5
	xlGeoMappingLevelCountryRegionList = 6
	xlGeoMappingLevelWorld = 7
End Enum

Enum XlRegionLabelOptions
	xlRegionLabelOptionsNone = 0
	xlRegionLabelOptionsBestFitOnly = 1
	xlRegionLabelOptionsShowAll = 2
End Enum

Enum XlPublishToPBIPublishType
	msoPBIExport = 0
	msoPBIUpload = 1
End Enum

Enum XlPublishToPBINameConflictAction
	msoPBIIgnore = 0
	msoPBIAbort = 1
	msoPBIOverwrite = 2
End Enum

Enum XlSeriesColorGradientStyle
	xlSeriesColorGradientStyleSequential = 0
	xlSeriesColorGradientStyleDiverging = 1
End Enum

Enum XlGradientStopPositionType
	xlGradientStopPositionTypeExtremeValue = 0
	xlGradientStopPositionTypeNumber = 1
	xlGradientStopPositionTypePercent = 2
End Enum

Enum XlLinkedDataTypeState
	xlLinkedDataTypeStateNone = 0
	xlLinkedDataTypeStateValidLinkedData = 1
	xlLinkedDataTypeStateDisambiguationNeeded = 2
	xlLinkedDataTypeStateBrokenLinkedData = 3
	xlLinkedDataTypeStateFetchingData = 4
End Enum

Enum XlFormulaVersion
	xlReplaceFormula = 0
	xlReplaceFormula2 = 1
End Enum

Enum XlCellControlType
	xlTypeNone = 0
	xlTypeUnknown = 1
	xlTypeCheckbox = 2
End Enum

Enum XlPythonMarshalMode
	xlPythonObject = 1
	xlExcelValue = 2
End Enum

Enum XlPythonRuntime
	xlStable = 0
	xlLatest = 1
End Enum

Class IFont
End Class

Class IWindow
End Class

Class IWindows
End Class

Class IAppEvents
End Class

Alias [_Application] As Application

Class IWorksheetFunction
End Class

Class IRange
End Class

Class IChartEvents
End Class

Alias [_Chart] As Chart

Class Sheets
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant, Optional ByVal Type As Variant) As Object
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Count() As Long
	Sub Delete()
	Sub FillAcrossSheets(ByVal Range As Range, Optional ByVal Type As XlFillWith)
	Property Get Item(ByVal Index As Variant) As Object
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get [_NewEnum]() As Any
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub Select(Optional ByVal Replace As Variant)
	Property Get HPageBreaks() As HPageBreaks
	Property Get VPageBreaks() As VPageBreaks
	Property Get Visible() As Variant
	Property Let Visible(ByVal RHS As Variant)
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant, Optional ByVal IgnorePrintAreas As Variant)
	Function Add2(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant, Optional ByVal NewLayout As Variant) As Object
End Class

Class IVPageBreak
End Class

Class IHPageBreak
End Class

Class IHPageBreaks
End Class

Class IVPageBreaks
End Class

Class IRecentFile
End Class

Class IRecentFiles
End Class

Class IDocEvents
End Class

Alias [_Worksheet] As Worksheet

Class IStyle
End Class

Class IStyles
End Class

Class IBorders
End Class

Alias [_Global] As [Global]

Class IAddIn
End Class

Class IAddIns
End Class

Class IToolbar
End Class

Class IToolbars
End Class

Class IToolbarButton
End Class

Class IToolbarButtons
End Class

Class IAreas
End Class

Class IWorkbookEvents
End Class

Alias [_Workbook] As Workbook

Class Workbooks
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Template As Variant) As Workbook
	Sub Close()
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As Workbook
	Property Get [_NewEnum]() As Any
	Function [_Open](ByVal Filename As String, Optional ByVal UpdateLinks As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Format As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal IgnoreReadOnlyRecommended As Variant, Optional ByVal Origin As Variant, Optional ByVal Delimiter As Variant, Optional ByVal Editable As Variant, Optional ByVal Notify As Variant, Optional ByVal Converter As Variant, Optional ByVal AddToMru As Variant) As Workbook
	Attribute [_Open].VB_MemberFlags = "40"
	Sub [__OpenText](ByVal Filename As String, Optional ByVal Origin As Variant, Optional ByVal StartRow As Variant, Optional ByVal DataType As Variant, Optional ByVal TextQualifier As XlTextQualifier, Optional ByVal ConsecutiveDelimiter As Variant, Optional ByVal Tab As Variant, Optional ByVal Semicolon As Variant, Optional ByVal Comma As Variant, Optional ByVal Space As Variant, Optional ByVal Other As Variant, Optional ByVal OtherChar As Variant, Optional ByVal FieldInfo As Variant, Optional ByVal TextVisualLayout As Variant)
	Attribute [__OpenText].VB_MemberFlags = "40"
	Property Get [_Default](ByVal Index As Variant) As Workbook
	Attribute [_Default].VB_UserMemId = 0
	Sub [_OpenText](ByVal Filename As String, Optional ByVal Origin As Variant, Optional ByVal StartRow As Variant, Optional ByVal DataType As Variant, Optional ByVal TextQualifier As XlTextQualifier, Optional ByVal ConsecutiveDelimiter As Variant, Optional ByVal Tab As Variant, Optional ByVal Semicolon As Variant, Optional ByVal Comma As Variant, Optional ByVal Space As Variant, Optional ByVal Other As Variant, Optional ByVal OtherChar As Variant, Optional ByVal FieldInfo As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal DecimalSeparator As Variant, Optional ByVal ThousandsSeparator As Variant)
	Attribute [_OpenText].VB_MemberFlags = "40"
	Function Open(ByVal Filename As String, Optional ByVal UpdateLinks As Variant, Optional ByVal ReadOnly As Variant, Optional ByVal Format As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal IgnoreReadOnlyRecommended As Variant, Optional ByVal Origin As Variant, Optional ByVal Delimiter As Variant, Optional ByVal Editable As Variant, Optional ByVal Notify As Variant, Optional ByVal Converter As Variant, Optional ByVal AddToMru As Variant, Optional ByVal Local As Variant, Optional ByVal CorruptLoad As Variant) As Workbook
	Sub OpenText(ByVal Filename As String, Optional ByVal Origin As Variant, Optional ByVal StartRow As Variant, Optional ByVal DataType As Variant, Optional ByVal TextQualifier As XlTextQualifier, Optional ByVal ConsecutiveDelimiter As Variant, Optional ByVal Tab As Variant, Optional ByVal Semicolon As Variant, Optional ByVal Comma As Variant, Optional ByVal Space As Variant, Optional ByVal Other As Variant, Optional ByVal OtherChar As Variant, Optional ByVal FieldInfo As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal DecimalSeparator As Variant, Optional ByVal ThousandsSeparator As Variant, Optional ByVal TrailingMinusNumbers As Variant, Optional ByVal Local As Variant)
	Function OpenDatabase(ByVal Filename As String, Optional ByVal CommandText As Variant, Optional ByVal CommandType As Variant, Optional ByVal BackgroundQuery As Variant, Optional ByVal ImportDataAs As Variant) As Workbook
	Sub CheckOut(ByVal Filename As String)
	Function CanCheckOut(ByVal Filename As String) As Boolean
	Function [_OpenXML](ByVal Filename As String, Optional ByVal Stylesheets As Variant) As Workbook
	Attribute [_OpenXML].VB_MemberFlags = "40"
	Function OpenXML(ByVal Filename As String, Optional ByVal Stylesheets As Variant, Optional ByVal LoadOption As Variant) As Workbook
End Class

Class IMenuBars
End Class

Class IMenuBar
End Class

Class IMenus
End Class

Class IMenu
End Class

Class IMenuItems
End Class

Class IMenuItem
End Class

Class ICharts
End Class

Class IDrawingObjects
End Class

Class IPivotCache
End Class

Class IPivotCaches
End Class

Class IPivotFormula
End Class

Class IPivotFormulas
End Class

Class IPivotTable
End Class

Class IPivotTables
End Class

Class IPivotField
End Class

Class IPivotFields
End Class

Class ICalculatedFields
End Class

Class IPivotItem
End Class

Class IPivotItems
End Class

Class ICalculatedItems
End Class

Class ICharacters
End Class

Class IDialogs
End Class

Class IDialog
End Class

Class ISoundNote
End Class

Class IButton
End Class

Class IButtons
End Class

Class ICheckBox
End Class

Class ICheckBoxes
End Class

Class IOptionButton
End Class

Class IOptionButtons
End Class

Class IEditBox
End Class

Class IEditBoxes
End Class

Class IScrollBar
End Class

Class IScrollBars
End Class

Class IListBox
End Class

Class IListBoxes
End Class

Class IGroupBox
End Class

Class IGroupBoxes
End Class

Class IDropDown
End Class

Class IDropDowns
End Class

Class ISpinner
End Class

Class ISpinners
End Class

Class IDialogFrame
End Class

Class ILabel
End Class

Class ILabels
End Class

Class IPanes
End Class

Class IPane
End Class

Class IScenarios
End Class

Class IScenario
End Class

Class IGroupObject
End Class

Class IGroupObjects
End Class

Class ILine
End Class

Class ILines
End Class

Class IRectangle
End Class

Class IRectangles
End Class

Class IOval
End Class

Class IOvals
End Class

Class IArc
End Class

Class IArcs
End Class

Class IOLEObjectEvents
End Class

Class [_IOLEObject]
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function Activate() As Variant
	Property Get AutoLoad() As Boolean
	Property Let AutoLoad(ByVal RHS As Boolean)
	Property Get AutoUpdate() As Boolean
	Property Let AutoUpdate(ByVal RHS As Boolean)
	Property Get Object() As Object
	Property Get OLEType() As Variant
	Property Get SourceName() As String
	Property Let SourceName(ByVal RHS As String)
	Function Update() As Variant
	Function Verb(Optional ByVal Verb As XlOLEVerb) As Variant
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get progID() As String
	Property Get AltHTML() As String
	Property Let AltHTML(ByVal RHS As String)
	Attribute AltHTML.VB_MemberFlags = "40"
End Class

Class IOLEObjects
End Class

Class ITextBox
End Class

Class ITextBoxes
End Class

Class IPicture
End Class

Class IPictures
End Class

Class IDrawing
End Class

Class IDrawings
End Class

Class IRoutingSlip
End Class

Class IOutline
End Class

Class IModule
End Class

Class IModules
End Class

Class IDialogSheet
End Class

Class IDialogSheets
End Class

Class IWorksheets
End Class

Class IPageSetup
End Class

Class INames
End Class

Class IName
End Class

Class IChartObject
End Class

Class IChartObjects
End Class

Class IMailer
End Class

Class ICustomViews
End Class

Class ICustomView
End Class

Class IFormatConditions
End Class

Class IFormatCondition
End Class

Class IComments
End Class

Class IComment
End Class

Class IRefreshEvents
End Class

Class [_IQueryTable]
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get FieldNames() As Boolean
	Property Let FieldNames(ByVal RHS As Boolean)
	Property Get RowNumbers() As Boolean
	Property Let RowNumbers(ByVal RHS As Boolean)
	Property Get FillAdjacentFormulas() As Boolean
	Property Let FillAdjacentFormulas(ByVal RHS As Boolean)
	Property Get HasAutoFormat() As Boolean
	Property Let HasAutoFormat(ByVal RHS As Boolean)
	Attribute HasAutoFormat.VB_MemberFlags = "40"
	Property Get RefreshOnFileOpen() As Boolean
	Property Let RefreshOnFileOpen(ByVal RHS As Boolean)
	Property Get Refreshing() As Boolean
	Property Get FetchedRowOverflow() As Boolean
	Property Get BackgroundQuery() As Boolean
	Property Let BackgroundQuery(ByVal RHS As Boolean)
	Sub CancelRefresh()
	Property Get RefreshStyle() As XlCellInsertionMode
	Property Let RefreshStyle(ByVal RHS As XlCellInsertionMode)
	Property Get EnableRefresh() As Boolean
	Property Let EnableRefresh(ByVal RHS As Boolean)
	Property Get SavePassword() As Boolean
	Property Let SavePassword(ByVal RHS As Boolean)
	Property Get Destination() As Range
	Property Get Connection() As Variant
	Property Let Connection(ByVal RHS As Variant)
	Property Get Sql() As Variant
	Property Let Sql(ByVal RHS As Variant)
	Attribute Sql.VB_MemberFlags = "40"
	Property Get PostText() As String
	Property Let PostText(ByVal RHS As String)
	Property Get ResultRange() As Range
	Sub Delete()
	Function Refresh(Optional ByVal BackgroundQuery As Variant) As Boolean
	Property Get Parameters() As Parameters
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Property Get SaveData() As Boolean
	Property Let SaveData(ByVal RHS As Boolean)
	Property Get TablesOnlyFromHTML() As Boolean
	Property Let TablesOnlyFromHTML(ByVal RHS As Boolean)
	Attribute TablesOnlyFromHTML.VB_MemberFlags = "40"
	Property Get EnableEditing() As Boolean
	Property Let EnableEditing(ByVal RHS As Boolean)
	Property Get TextFilePlatform() As Long
	Property Let TextFilePlatform(ByVal RHS As Long)
	Property Get TextFileStartRow() As Long
	Property Let TextFileStartRow(ByVal RHS As Long)
	Property Get TextFileParseType() As XlTextParsingType
	Property Let TextFileParseType(ByVal RHS As XlTextParsingType)
	Property Get TextFileTextQualifier() As XlTextQualifier
	Property Let TextFileTextQualifier(ByVal RHS As XlTextQualifier)
	Property Get TextFileConsecutiveDelimiter() As Boolean
	Property Let TextFileConsecutiveDelimiter(ByVal RHS As Boolean)
	Property Get TextFileTabDelimiter() As Boolean
	Property Let TextFileTabDelimiter(ByVal RHS As Boolean)
	Property Get TextFileSemicolonDelimiter() As Boolean
	Property Let TextFileSemicolonDelimiter(ByVal RHS As Boolean)
	Property Get TextFileCommaDelimiter() As Boolean
	Property Let TextFileCommaDelimiter(ByVal RHS As Boolean)
	Property Get TextFileSpaceDelimiter() As Boolean
	Property Let TextFileSpaceDelimiter(ByVal RHS As Boolean)
	Property Get TextFileOtherDelimiter() As String
	Property Let TextFileOtherDelimiter(ByVal RHS As String)
	Property Get TextFileColumnDataTypes() As Variant
	Property Let TextFileColumnDataTypes(ByVal RHS As Variant)
	Property Get TextFileFixedColumnWidths() As Variant
	Property Let TextFileFixedColumnWidths(ByVal RHS As Variant)
	Property Get PreserveColumnInfo() As Boolean
	Property Let PreserveColumnInfo(ByVal RHS As Boolean)
	Property Get PreserveFormatting() As Boolean
	Property Let PreserveFormatting(ByVal RHS As Boolean)
	Property Get AdjustColumnWidth() As Boolean
	Property Let AdjustColumnWidth(ByVal RHS As Boolean)
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
	Property Get TextFilePromptOnRefresh() As Boolean
	Property Let TextFilePromptOnRefresh(ByVal RHS As Boolean)
	Property Get QueryType() As XlQueryType
	Property Get MaintainConnection() As Boolean
	Property Let MaintainConnection(ByVal RHS As Boolean)
	Property Get TextFileDecimalSeparator() As String
	Property Let TextFileDecimalSeparator(ByVal RHS As String)
	Property Get TextFileThousandsSeparator() As String
	Property Let TextFileThousandsSeparator(ByVal RHS As String)
	Property Get RefreshPeriod() As Long
	Property Let RefreshPeriod(ByVal RHS As Long)
	Sub ResetTimer()
	Property Get WebSelectionType() As XlWebSelectionType
	Property Let WebSelectionType(ByVal RHS As XlWebSelectionType)
	Property Get WebFormatting() As XlWebFormatting
	Property Let WebFormatting(ByVal RHS As XlWebFormatting)
	Property Get WebTables() As String
	Property Let WebTables(ByVal RHS As String)
	Property Get WebPreFormattedTextToColumns() As Boolean
	Property Let WebPreFormattedTextToColumns(ByVal RHS As Boolean)
	Property Get WebSingleBlockTextImport() As Boolean
	Property Let WebSingleBlockTextImport(ByVal RHS As Boolean)
	Property Get WebDisableDateRecognition() As Boolean
	Property Let WebDisableDateRecognition(ByVal RHS As Boolean)
	Property Get WebConsecutiveDelimitersAsOne() As Boolean
	Property Let WebConsecutiveDelimitersAsOne(ByVal RHS As Boolean)
	Property Get WebDisableRedirections() As Boolean
	Property Let WebDisableRedirections(ByVal RHS As Boolean)
	Property Get EditWebPage() As Variant
	Property Let EditWebPage(ByVal RHS As Variant)
	Property Get SourceConnectionFile() As String
	Property Let SourceConnectionFile(ByVal RHS As String)
	Property Get SourceDataFile() As String
	Property Let SourceDataFile(ByVal RHS As String)
	Property Get RobustConnect() As XlRobustConnect
	Property Let RobustConnect(ByVal RHS As XlRobustConnect)
	Property Get TextFileTrailingMinusNumbers() As Boolean
	Property Let TextFileTrailingMinusNumbers(ByVal RHS As Boolean)
	Sub SaveAsODC(ByVal ODCFileName As String, Optional ByVal Description As Variant, Optional ByVal Keywords As Variant)
	Property Get ListObject() As ListObject
	Property Get TextFileVisualLayout() As XlTextVisualLayoutType
	Property Let TextFileVisualLayout(ByVal RHS As XlTextVisualLayoutType)
	Property Get WorkbookConnection() As WorkbookConnection
	Property Get [_Sort]() As Sort
	Attribute [_Sort].VB_MemberFlags = "40"
	Property Get Sort() As Sort
End Class

Class IQueryTables
End Class

Class IParameter
End Class

Class IParameters
End Class

Class IODBCError
End Class

Class IODBCErrors
End Class

Class IValidation
End Class

Class IHyperlinks
End Class

Class IHyperlink
End Class

Class IAutoFilter
End Class

Class IFilters
End Class

Class IFilter
End Class

Class IAutoCorrect
End Class

Class IBorder
End Class

Class IInterior
End Class

Class IChartFillFormat
End Class

Class IChartColorFormat
End Class

Class IAxis
End Class

Class IChartTitle
End Class

Class IAxisTitle
End Class

Class IChartGroup
End Class

Class IChartGroups
End Class

Class IAxes
End Class

Class IPoints
End Class

Class IPoint
End Class

Class ISeries
End Class

Class ISeriesCollection
End Class

Class IDataLabel
End Class

Class IDataLabels
End Class

Class ILegendEntry
End Class

Class ILegendEntries
End Class

Class ILegendKey
End Class

Class ITrendlines
End Class

Class ITrendline
End Class

Class ICorners
End Class

Class ISeriesLines
End Class

Class IHiLoLines
End Class

Class IGridlines
End Class

Class IDropLines
End Class

Class ILeaderLines
End Class

Class IUpBars
End Class

Class IDownBars
End Class

Class IFloor
End Class

Class IWalls
End Class

Class ITickLabels
End Class

Class IPlotArea
End Class

Class IChartArea
End Class

Class ILegend
End Class

Class IErrorBars
End Class

Class IDataTable
End Class

Class IPhonetic
End Class

Class IShape
End Class

Class IShapes
End Class

Class IShapeRange
End Class

Class IGroupShapes
End Class

Class ITextFrame
End Class

Class IConnectorFormat
End Class

Class IFreeformBuilder
End Class

Class IControlFormat
End Class

Class IOLEFormat
End Class

Class ILinkFormat
End Class

Class IPublishObjects
End Class

Class PublishObject
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Delete()
	Sub Publish(Optional ByVal Create As Variant)
	Property Get DivID() As String
	Property Get Sheet() As String
	Property Get SourceType() As XlSourceType
	Property Get Source() As String
	Property Get HtmlType() As XlHtmlType
	Property Let HtmlType(ByVal RHS As XlHtmlType)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get Filename() As String
	Property Let Filename(ByVal RHS As String)
	Property Get AutoRepublish() As Boolean
	Property Let AutoRepublish(ByVal RHS As Boolean)
End Class

Class IOLEDBError
End Class

Class IOLEDBErrors
End Class

Class IPhonetics
End Class

Class DefaultWebOptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get RelyOnCSS() As Boolean
	Property Let RelyOnCSS(ByVal RHS As Boolean)
	Property Get SaveHiddenData() As Boolean
	Property Let SaveHiddenData(ByVal RHS As Boolean)
	Property Get LoadPictures() As Boolean
	Property Let LoadPictures(ByVal RHS As Boolean)
	Property Get OrganizeInFolder() As Boolean
	Property Let OrganizeInFolder(ByVal RHS As Boolean)
	Property Get UpdateLinksOnSave() As Boolean
	Property Let UpdateLinksOnSave(ByVal RHS As Boolean)
	Property Get UseLongFileNames() As Boolean
	Property Let UseLongFileNames(ByVal RHS As Boolean)
	Property Get CheckIfOfficeIsHTMLEditor() As Boolean
	Property Let CheckIfOfficeIsHTMLEditor(ByVal RHS As Boolean)
	Property Get DownloadComponents() As Boolean
	Property Let DownloadComponents(ByVal RHS As Boolean)
	Property Get RelyOnVML() As Boolean
	Property Let RelyOnVML(ByVal RHS As Boolean)
	Property Get AllowPNG() As Boolean
	Property Let AllowPNG(ByVal RHS As Boolean)
	Property Get ScreenSize() As Office.MsoScreenSize
	Property Let ScreenSize(ByVal RHS As Office.MsoScreenSize)
	Property Get PixelsPerInch() As Long
	Property Let PixelsPerInch(ByVal RHS As Long)
	Property Get LocationOfComponents() As String
	Property Let LocationOfComponents(ByVal RHS As String)
	Property Get Encoding() As Office.MsoEncoding
	Property Let Encoding(ByVal RHS As Office.MsoEncoding)
	Property Get AlwaysSaveInDefaultEncoding() As Boolean
	Property Let AlwaysSaveInDefaultEncoding(ByVal RHS As Boolean)
	Property Get Fonts() As Office.WebPageFonts
	Property Get FolderSuffix() As String
	Property Get TargetBrowser() As Office.MsoTargetBrowser
	Property Let TargetBrowser(ByVal RHS As Office.MsoTargetBrowser)
	Property Get SaveNewWebPagesAsWebArchives() As Boolean
	Property Let SaveNewWebPagesAsWebArchives(ByVal RHS As Boolean)
End Class

Class WebOptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get RelyOnCSS() As Boolean
	Property Let RelyOnCSS(ByVal RHS As Boolean)
	Property Get OrganizeInFolder() As Boolean
	Property Let OrganizeInFolder(ByVal RHS As Boolean)
	Property Get UseLongFileNames() As Boolean
	Property Let UseLongFileNames(ByVal RHS As Boolean)
	Property Get DownloadComponents() As Boolean
	Property Let DownloadComponents(ByVal RHS As Boolean)
	Property Get RelyOnVML() As Boolean
	Property Let RelyOnVML(ByVal RHS As Boolean)
	Property Get AllowPNG() As Boolean
	Property Let AllowPNG(ByVal RHS As Boolean)
	Property Get ScreenSize() As Office.MsoScreenSize
	Property Let ScreenSize(ByVal RHS As Office.MsoScreenSize)
	Property Get PixelsPerInch() As Long
	Property Let PixelsPerInch(ByVal RHS As Long)
	Property Get LocationOfComponents() As String
	Property Let LocationOfComponents(ByVal RHS As String)
	Property Get Encoding() As Office.MsoEncoding
	Property Let Encoding(ByVal RHS As Office.MsoEncoding)
	Property Get FolderSuffix() As String
	Sub UseDefaultFolderSuffix()
	Property Get TargetBrowser() As Office.MsoTargetBrowser
	Property Let TargetBrowser(ByVal RHS As Office.MsoTargetBrowser)
End Class

Class IPivotLayout
End Class

Class TreeviewControl
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Hidden() As Variant
	Property Let Hidden(ByVal RHS As Variant)
	Property Get Drilled() As Variant
	Property Let Drilled(ByVal RHS As Variant)
End Class

Class CubeField
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get CubeFieldType() As XlCubeFieldType
	Property Get [_Caption]() As String
	Attribute [_Caption].VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Value() As String
	Property Get Orientation() As XlPivotFieldOrientation
	Property Let Orientation(ByVal RHS As XlPivotFieldOrientation)
	Property Get Position() As Long
	Property Let Position(ByVal RHS As Long)
	Property Get TreeviewControl() As TreeviewControl
	Property Get DragToColumn() As Boolean
	Property Let DragToColumn(ByVal RHS As Boolean)
	Property Get DragToHide() As Boolean
	Property Let DragToHide(ByVal RHS As Boolean)
	Property Get DragToPage() As Boolean
	Property Let DragToPage(ByVal RHS As Boolean)
	Property Get DragToRow() As Boolean
	Property Let DragToRow(ByVal RHS As Boolean)
	Property Get DragToData() As Boolean
	Property Let DragToData(ByVal RHS As Boolean)
	Property Get HiddenLevels() As Long
	Property Let HiddenLevels(ByVal RHS As Long)
	Attribute HiddenLevels.VB_MemberFlags = "40"
	Property Get HasMemberProperties() As Boolean
	Property Get LayoutForm() As XlLayoutFormType
	Property Let LayoutForm(ByVal RHS As XlLayoutFormType)
	Property Get PivotFields() As PivotFields
	Sub [_AddMemberPropertyField](ByVal Property As String, Optional ByVal PropertyOrder As Variant)
	Attribute [_AddMemberPropertyField].VB_MemberFlags = "40"
	Property Get EnableMultiplePageItems() As Boolean
	Property Let EnableMultiplePageItems(ByVal RHS As Boolean)
	Property Get LayoutSubtotalLocation() As XlSubtototalLocationType
	Property Let LayoutSubtotalLocation(ByVal RHS As XlSubtototalLocationType)
	Property Get ShowInFieldList() As Boolean
	Property Let ShowInFieldList(ByVal RHS As Boolean)
	Sub Delete()
	Sub AddMemberPropertyField(ByVal Property As String, Optional ByVal PropertyOrder As Variant, Optional ByVal PropertyDisplayedIn As Variant)
	Property Get IncludeNewItemsInFilter() As Boolean
	Property Let IncludeNewItemsInFilter(ByVal RHS As Boolean)
	Property Get CubeFieldSubType() As XlCubeFieldSubType
	Property Get AllItemsVisible() As Boolean
	Sub ClearManualFilter()
	Sub CreatePivotFields()
	Property Get CurrentPageName() As String
	Property Let CurrentPageName(ByVal RHS As String)
	Property Get IsDate() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get FlattenHierarchies() As Boolean
	Property Let FlattenHierarchies(ByVal RHS As Boolean)
	Property Get HierarchizeDistinct() As Boolean
	Property Let HierarchizeDistinct(ByVal RHS As Boolean)
	Sub AutoGroup(Optional ByVal Orientation As Variant, Optional ByVal Position As Variant)
End Class

Class CubeFields
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As CubeField
	Property Get [_Default](ByVal Index As Variant) As CubeField
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function AddSet(ByVal Name As String, ByVal Caption As String) As CubeField
	Function GetMeasure(ByVal AttributeHierarchy As Variant, ByVal Function As XlConsolidationFunction, Optional ByVal Caption As Variant) As CubeField
End Class

Class IDisplayUnitLabel
End Class

Class ICellFormat
End Class

Class IUsedObjects
End Class

Class ICustomProperties
End Class

Class ICustomProperty
End Class

Class ICalculatedMembers
End Class

Class ICalculatedMember
End Class

Class IWatches
End Class

Class IWatch
End Class

Class IPivotCell
End Class

Class IGraphic
End Class

Class IAutoRecover
End Class

Class IErrorCheckingOptions
End Class

Class IErrors
End Class

Class IError
End Class

Class ISmartTagAction
End Class

Class ISmartTagActions
End Class

Class ISmartTag
End Class

Class ISmartTags
End Class

Class ISmartTagRecognizer
End Class

Class ISmartTagRecognizers
End Class

Class ISmartTagOptions
End Class

Class ISpellingOptions
End Class

Class ISpeech
End Class

Class IProtection
End Class

Class IPivotItemList
End Class

Class ITab
End Class

Class IAllowEditRanges
End Class

Class IAllowEditRange
End Class

Class IUserAccessList
End Class

Class IUserAccess
End Class

Class IRTD
End Class

Class IDiagram
End Class

Class IListObjects
End Class

Class IListObject
End Class

Class IListColumns
End Class

Class IListColumn
End Class

Class IListRows
End Class

Class IListRow
End Class

Class IXmlNamespace
End Class

Class IXmlNamespaces
End Class

Class IXmlDataBinding
End Class

Class IXmlSchema
End Class

Class IXmlSchemas
End Class

Class IXmlMap
End Class

Class IXmlMaps
End Class

Class IListDataFormat
End Class

Class IXPath
End Class

Class IPivotLineCells
End Class

Class IPivotLine
End Class

Class IPivotLines
End Class

Class IPivotAxis
End Class

Class IPivotFilter
End Class

Class IPivotFilters
End Class

Class IWorkbookConnection
End Class

Class IConnections
End Class

Class IWorksheetView
End Class

Class IChartView
End Class

Class IModuleView
End Class

Class IDialogSheetView
End Class

Class ISheetViews
End Class

Class IOLEDBConnection
End Class

Class IODBCConnection
End Class

Class IAction
End Class

Class IActions
End Class

Class IFormatColor
End Class

Class IConditionValue
End Class

Class IColorScale
End Class

Class IColorScaleCriteria
End Class

Class IColorScaleCriterion
End Class

Class IDatabar
End Class

Class IIconSetCondition
End Class

Class IIconCriteria
End Class

Class IIconCriterion
End Class

Class IIcon
End Class

Class IIconSet
End Class

Class IIconSets
End Class

Class ITop10
End Class

Class IAboveAverage
End Class

Class IUniqueValues
End Class

Class IRanges
End Class

Class IHeaderFooter
End Class

Class IPage
End Class

Class IPages
End Class

Class IServerViewableItems
End Class

Class ITableStyleElement
End Class

Class ITableStyleElements
End Class

Class ITableStyle
End Class

Class ITableStyles
End Class

Class ISortField
End Class

Class ISortFields
End Class

Class ISort
End Class

Class IResearch
End Class

Class IColorStop
End Class

Class IColorStops
End Class

Class ILinearGradient
End Class

Class IRectangularGradient
End Class

Class IMultiThreadedCalculation
End Class

Class IChartFormat
End Class

Class IFileExportConverter
End Class

Class IFileExportConverters
End Class

Class IAddIns2
End Class

Class ISparklineGroups
End Class

Class ISparklineGroup
End Class

Class ISparkPoints
End Class

Class ISparkline
End Class

Class ISparkAxes
End Class

Class ISparkHorizontalAxis
End Class

Class ISparkVerticalAxis
End Class

Class ISparkColor
End Class

Class IDataBarBorder
End Class

Class INegativeBarFormat
End Class

Class IValueChange
End Class

Class IPivotTableChangeList
End Class

Class IDisplayFormat
End Class

Class ISlicerCaches
End Class

Class ISlicerCache
End Class

Class ISlicerCacheLevels
End Class

Class ISlicerCacheLevel
End Class

Class ISlicers
End Class

Class ISlicer
End Class

Class ISlicerItem
End Class

Class ISlicerItems
End Class

Class ISlicerPivotTables
End Class

Class IProtectedViewWindows
End Class

Class IProtectedViewWindow
End Class

Class ITableObject
End Class

Class IPivotValueCell
End Class

Class IQuickAnalysis
End Class

Class IModelConnection
End Class

Class IWorksheetDataConnection
End Class

Class ITextConnection
End Class

Class IDataFeedConnection
End Class

Class IModelTableColumn
End Class

Class IModelTableColumns
End Class

Class IModelTable
End Class

Class IModelTables
End Class

Class IModelRelationship
End Class

Class IModelRelationships
End Class

Class IModel
End Class

Class IFullSeriesCollection
End Class

Class IChartCategory
End Class

Class ICategoryCollection
End Class

Class ITimelineState
End Class

Class ITimelineViewState
End Class

Class IModelTableNames
End Class

Class IModelTableNameChange
End Class

Class IModelTableNameChanges
End Class

Class IModelChanges
End Class

Class IModelColumnName
End Class

Class IModelColumnNames
End Class

Class IModelColumnChange
End Class

Class IModelColumnChanges
End Class

Class IModelMeasureName
End Class

Class IModelMeasureNames
End Class

Class IWorkbookQuery
End Class

Class IQueries
End Class

Class IModelMeasure
End Class

Class IModelMeasures
End Class

Class IModelFormatGeneral
End Class

Class IModelFormatDate
End Class

Class IModelFormatDecimalNumber
End Class

Class IModelFormatWholeNumber
End Class

Class IModelFormatPercentageNumber
End Class

Class IModelFormatScientificNumber
End Class

Class IModelFormatCurrency
End Class

Class IModelFormatBoolean
End Class

Class IPublishedDocs
End Class

Class IPublishedDoc
End Class

Class ISeriesGradientStopColorFormat
End Class

Class IChartSeriesGradientStopData
End Class

Class IDefaultPivotTableLayoutOptions
End Class

Class ICommentsThreaded
End Class

Class ICommentThreaded
End Class

Class IAuthor
End Class

Class INamedSheetViewCollection
End Class

Class INamedSheetView
End Class

Class ICellControl
End Class

Class Font
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Background() As Variant
	Property Let Background(ByVal RHS As Variant)
	Property Get Bold() As Variant
	Property Let Bold(ByVal RHS As Variant)
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get FontStyle() As Variant
	Property Let FontStyle(ByVal RHS As Variant)
	Property Get Italic() As Variant
	Property Let Italic(ByVal RHS As Variant)
	Property Get Name() As Variant
	Property Let Name(ByVal RHS As Variant)
	Property Get OutlineFont() As Variant
	Property Let OutlineFont(ByVal RHS As Variant)
	Attribute OutlineFont.VB_MemberFlags = "40"
	Property Get Shadow() As Variant
	Property Let Shadow(ByVal RHS As Variant)
	Attribute Shadow.VB_MemberFlags = "40"
	Property Get Size() As Variant
	Property Let Size(ByVal RHS As Variant)
	Property Get Strikethrough() As Variant
	Property Let Strikethrough(ByVal RHS As Variant)
	Property Get Subscript() As Variant
	Property Let Subscript(ByVal RHS As Variant)
	Property Get Superscript() As Variant
	Property Let Superscript(ByVal RHS As Variant)
	Property Get Underline() As Variant
	Property Let Underline(ByVal RHS As Variant)
	Property Get ThemeColor() As Variant
	Property Let ThemeColor(ByVal RHS As Variant)
	Property Get TintAndShade() As Variant
	Property Let TintAndShade(ByVal RHS As Variant)
	Property Get ThemeFont() As XlThemeFont
	Property Let ThemeFont(ByVal RHS As XlThemeFont)
End Class

Class Window
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Activate() As Variant
	Function ActivateNext() As Variant
	Function ActivatePrevious() As Variant
	Property Get ActiveCell() As Range
	Property Get ActiveChart() As Chart
	Property Get ActivePane() As Pane
	Property Get ActiveSheet() As Object
	Property Get Caption() As Variant
	Property Let Caption(ByVal RHS As Variant)
	Function Close(Optional ByVal SaveChanges As Variant, Optional ByVal Filename As Variant, Optional ByVal RouteWorkbook As Variant) As Boolean
	Property Get DisplayFormulas() As Boolean
	Property Let DisplayFormulas(ByVal RHS As Boolean)
	Property Get DisplayGridlines() As Boolean
	Property Let DisplayGridlines(ByVal RHS As Boolean)
	Property Get DisplayHeadings() As Boolean
	Property Let DisplayHeadings(ByVal RHS As Boolean)
	Property Get DisplayHorizontalScrollBar() As Boolean
	Property Let DisplayHorizontalScrollBar(ByVal RHS As Boolean)
	Property Get DisplayOutline() As Boolean
	Property Let DisplayOutline(ByVal RHS As Boolean)
	Property Get [_DisplayRightToLeft]() As Boolean
	Property Let [_DisplayRightToLeft](ByVal RHS As Boolean)
	Attribute [_DisplayRightToLeft].VB_MemberFlags = "40"
	Property Get DisplayVerticalScrollBar() As Boolean
	Property Let DisplayVerticalScrollBar(ByVal RHS As Boolean)
	Property Get DisplayWorkbookTabs() As Boolean
	Property Let DisplayWorkbookTabs(ByVal RHS As Boolean)
	Property Get DisplayZeros() As Boolean
	Property Let DisplayZeros(ByVal RHS As Boolean)
	Property Get EnableResize() As Boolean
	Property Let EnableResize(ByVal RHS As Boolean)
	Property Get FreezePanes() As Boolean
	Property Let FreezePanes(ByVal RHS As Boolean)
	Property Get GridlineColor() As Long
	Property Let GridlineColor(ByVal RHS As Long)
	Property Get GridlineColorIndex() As XlColorIndex
	Property Let GridlineColorIndex(ByVal RHS As XlColorIndex)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Function LargeScroll(Optional ByVal Down As Variant, Optional ByVal Up As Variant, Optional ByVal ToRight As Variant, Optional ByVal ToLeft As Variant) As Variant
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Function NewWindow() As Window
	Property Get OnWindow() As String
	Property Let OnWindow(ByVal RHS As String)
	Property Get Panes() As Panes
	Function [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant) As Variant
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Function PrintPreview(Optional ByVal EnableChanges As Variant) As Variant
	Property Get RangeSelection() As Range
	Property Get ScrollColumn() As Long
	Property Let ScrollColumn(ByVal RHS As Long)
	Property Get ScrollRow() As Long
	Property Let ScrollRow(ByVal RHS As Long)
	Function ScrollWorkbookTabs(Optional ByVal Sheets As Variant, Optional ByVal Position As Variant) As Variant
	Property Get SelectedSheets() As Sheets
	Property Get Selection() As Object
	Function SmallScroll(Optional ByVal Down As Variant, Optional ByVal Up As Variant, Optional ByVal ToRight As Variant, Optional ByVal ToLeft As Variant) As Variant
	Property Get Split() As Boolean
	Property Let Split(ByVal RHS As Boolean)
	Property Get SplitColumn() As Long
	Property Let SplitColumn(ByVal RHS As Long)
	Property Get SplitHorizontal() As Double
	Property Let SplitHorizontal(ByVal RHS As Double)
	Property Get SplitRow() As Long
	Property Let SplitRow(ByVal RHS As Long)
	Property Get SplitVertical() As Double
	Property Let SplitVertical(ByVal RHS As Double)
	Property Get TabRatio() As Double
	Property Let TabRatio(ByVal RHS As Double)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Type() As XlWindowType
	Property Get UsableHeight() As Double
	Property Get UsableWidth() As Double
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get VisibleRange() As Range
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get WindowNumber() As Long
	Property Get WindowState() As XlWindowState
	Property Let WindowState(ByVal RHS As XlWindowState)
	Property Get Zoom() As Variant
	Property Let Zoom(ByVal RHS As Variant)
	Property Get View() As XlWindowView
	Property Let View(ByVal RHS As XlWindowView)
	Property Get DisplayRightToLeft() As Boolean
	Property Let DisplayRightToLeft(ByVal RHS As Boolean)
	Function PointsToScreenPixelsX(ByVal Points As Long) As Long
	Function PointsToScreenPixelsY(ByVal Points As Long) As Long
	Function RangeFromPoint(ByVal x As Long, ByVal y As Long) As Object
	Sub ScrollIntoView(ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal Start As Variant)
	Property Get SheetViews() As SheetViews
	Property Get ActiveSheetView() As Object
	Function PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant) As Variant
	Property Get DisplayRuler() As Boolean
	Property Let DisplayRuler(ByVal RHS As Boolean)
	Property Get AutoFilterDateGrouping() As Boolean
	Property Let AutoFilterDateGrouping(ByVal RHS As Boolean)
	Property Get DisplayWhitespace() As Boolean
	Property Let DisplayWhitespace(ByVal RHS As Boolean)
	Property Get Hwnd() As Long
	Property Get DisplayDataTypeIcons() As Boolean
	Property Let DisplayDataTypeIcons(ByVal RHS As Boolean)
End Class

Class Windows
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Arrange(Optional ByVal ArrangeStyle As XlArrangeStyle, Optional ByVal ActiveWorkbook As Variant, Optional ByVal SyncHorizontal As Variant, Optional ByVal SyncVertical As Variant) As Variant
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As Window
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Variant) As Window
	Attribute [_Default].VB_UserMemId = 0
	Function CompareSideBySideWith(ByVal WindowName As Variant) As Boolean
	Function BreakSideBySide() As Boolean
	Property Get SyncScrollingSideBySide() As Boolean
	Property Let SyncScrollingSideBySide(ByVal RHS As Boolean)
	Sub ResetPositionsSideBySide()
End Class

Class AppEvents
	Sub NewWorkbook(ByVal Wb As Workbook)
	Sub SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
	Sub SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Sub SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Sub SheetActivate(ByVal Sh As Object)
	Sub SheetDeactivate(ByVal Sh As Object)
	Sub SheetCalculate(ByVal Sh As Object)
	Sub SheetChange(ByVal Sh As Object, ByVal Target As Range)
	Sub WorkbookOpen(ByVal Wb As Workbook)
	Sub WorkbookActivate(ByVal Wb As Workbook)
	Sub WorkbookDeactivate(ByVal Wb As Workbook)
	Sub WorkbookBeforeClose(ByVal Wb As Workbook, ByRef Cancel As Boolean)
	Sub WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Sub WorkbookBeforePrint(ByVal Wb As Workbook, ByRef Cancel As Boolean)
	Sub WorkbookNewSheet(ByVal Wb As Workbook, ByVal Sh As Object)
	Sub WorkbookAddinInstall(ByVal Wb As Workbook)
	Sub WorkbookAddinUninstall(ByVal Wb As Workbook)
	Sub WindowResize(ByVal Wb As Workbook, ByVal Wn As Window)
	Sub WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
	Sub WindowDeactivate(ByVal Wb As Workbook, ByVal Wn As Window)
	Sub SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
	Sub SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Sub WorkbookPivotTableCloseConnection(ByVal Wb As Workbook, ByVal Target As PivotTable)
	Sub WorkbookPivotTableOpenConnection(ByVal Wb As Workbook, ByVal Target As PivotTable)
	Sub WorkbookSync(ByVal Wb As Workbook, ByVal SyncEventType As Office.MsoSyncEventType)
	Sub WorkbookBeforeXmlImport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByVal IsRefresh As Boolean, ByRef Cancel As Boolean)
	Sub WorkbookAfterXmlImport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal IsRefresh As Boolean, ByVal Result As XlXmlImportResult)
	Sub WorkbookBeforeXmlExport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByRef Cancel As Boolean)
	Sub WorkbookAfterXmlExport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByVal Result As XlXmlExportResult)
	Sub WorkbookRowsetComplete(ByVal Wb As Workbook, ByVal Description As String, ByVal Sheet As String, ByVal Success As Boolean)
	Sub AfterCalculate()
	Sub SheetPivotTableAfterValueChange(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal TargetRange As Range)
	Sub SheetPivotTableBeforeAllocateChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Sub SheetPivotTableBeforeCommitChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Sub SheetPivotTableBeforeDiscardChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long)
	Sub ProtectedViewWindowOpen(ByVal Pvw As ProtectedViewWindow)
	Sub ProtectedViewWindowBeforeEdit(ByVal Pvw As ProtectedViewWindow, ByRef Cancel As Boolean)
	Sub ProtectedViewWindowBeforeClose(ByVal Pvw As ProtectedViewWindow, ByVal Reason As XlProtectedViewCloseReason, ByRef Cancel As Boolean)
	Sub ProtectedViewWindowResize(ByVal Pvw As ProtectedViewWindow)
	Sub ProtectedViewWindowActivate(ByVal Pvw As ProtectedViewWindow)
	Sub ProtectedViewWindowDeactivate(ByVal Pvw As ProtectedViewWindow)
	Sub WorkbookAfterSave(ByVal Wb As Workbook, ByVal Success As Boolean)
	Sub WorkbookNewChart(ByVal Wb As Workbook, ByVal Ch As Chart)
	Sub SheetLensGalleryRenderComplete(ByVal Sh As Object)
	Sub SheetTableUpdate(ByVal Sh As Object, ByVal Target As TableObject)
	Sub WorkbookModelChange(ByVal Wb As Workbook, ByVal Changes As ModelChanges)
	Sub SheetBeforeDelete(ByVal Sh As Object)
	Sub WorkbookBeforeRemoteChange(ByVal Wb As Workbook)
	Sub WorkbookAfterRemoteChange(ByVal Wb As Workbook)
	Sub RemoteSheetChange(ByVal Sh As Object, ByVal Target As Range)
	Attribute RemoteSheetChange.VB_MemberFlags = "40"
	Sub RemoteWorkbookNewSheet(ByVal Wb As Workbook, ByVal Sh As Object)
	Attribute RemoteWorkbookNewSheet.VB_MemberFlags = "40"
	Sub RemoteWorkbookNewChart(ByVal Wb As Workbook, ByVal Ch As Chart)
	Attribute RemoteWorkbookNewChart.VB_MemberFlags = "40"
	Sub RemoteSheetBeforeDelete(ByVal Sh As Object)
	Attribute RemoteSheetBeforeDelete.VB_MemberFlags = "40"
	Sub RemoteSheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Attribute RemoteSheetPivotTableUpdate.VB_MemberFlags = "40"
End Class

Class WorksheetFunction
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function [_WSFunction](Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Attribute [_WSFunction].VB_MemberFlags = "40"
	Function Count(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function IsNA(ByVal Arg1 As Variant) As Boolean
	Function IsError(ByVal Arg1 As Variant) As Boolean
	Function Sum(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Average(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Min(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Max(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Npv(ByVal Arg1 As Double, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function StDev(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Dollar(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant) As String
	Function Fixed(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As String
	Function Pi() As Double
	Function Ln(ByVal Arg1 As Double) As Double
	Function Log10(ByVal Arg1 As Double) As Double
	Function Round(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Lookup(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Variant
	Function Index(ByVal Arg1 As Variant, ByVal Arg2 As Double, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function Rept(ByVal Arg1 As String, ByVal Arg2 As Double) As String
	Function And(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Boolean
	Function Or(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Boolean
	Function DCount(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function DSum(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function DAverage(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function DMin(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function DMax(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function DStDev(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function Var(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function DVar(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function Text(ByVal Arg1 As Variant, ByVal Arg2 As String) As String
	Function LinEst(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function Trend(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function LogEst(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function Growth(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function Pv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function Fv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function NPer(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function Pmt(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function Rate(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function MIrr(ByVal Arg1 As Variant, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Irr(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As Double
	Function Match(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function Weekday(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As Double
	Function Search(ByVal Arg1 As String, ByVal Arg2 As String, Optional ByVal Arg3 As Variant) As Double
	Function Transpose(ByVal Arg1 As Variant) As Variant
	Function Atan2(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Asin(ByVal Arg1 As Double) As Double
	Function Acos(ByVal Arg1 As Double) As Double
	Function Choose(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Function HLookup(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function VLookup(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function Log(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant) As Double
	Function Proper(ByVal Arg1 As String) As String
	Function Trim(ByVal Arg1 As String) As String
	Function Replace(ByVal Arg1 As String, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As String) As String
	Function Substitute(ByVal Arg1 As String, ByVal Arg2 As String, ByVal Arg3 As String, Optional ByVal Arg4 As Variant) As String
	Function Find(ByVal Arg1 As String, ByVal Arg2 As String, Optional ByVal Arg3 As Variant) As Double
	Function IsErr(ByVal Arg1 As Variant) As Boolean
	Function IsText(ByVal Arg1 As Variant) As Boolean
	Function IsNumber(ByVal Arg1 As Variant) As Boolean
	Function Sln(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Syd(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double) As Double
	Function Ddb(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double, Optional ByVal Arg5 As Variant) As Double
	Function Clean(ByVal Arg1 As String) As String
	Function MDeterm(ByVal Arg1 As Variant) As Double
	Function MInverse(ByVal Arg1 As Variant) As Variant
	Function MMult(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Variant
	Function Ipmt(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function Ppmt(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function CountA(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Product(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Fact(ByVal Arg1 As Double) As Double
	Function DProduct(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function IsNonText(ByVal Arg1 As Variant) As Boolean
	Function StDevP(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function VarP(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function DStDevP(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function DVarP(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function IsLogical(ByVal Arg1 As Variant) As Boolean
	Function DCountA(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function USDollar(ByVal Arg1 As Double, ByVal Arg2 As Double) As String
	Function FindB(ByVal Arg1 As String, ByVal Arg2 As String, Optional ByVal Arg3 As Variant) As Double
	Function SearchB(ByVal Arg1 As String, ByVal Arg2 As String, Optional ByVal Arg3 As Variant) As Double
	Function ReplaceB(ByVal Arg1 As String, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As String) As String
	Function RoundUp(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function RoundDown(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Rank(ByVal Arg1 As Double, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant) As Double
	Function Days360(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function Vdb(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double, ByVal Arg5 As Double, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant) As Double
	Function Median(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function SumProduct(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Sinh(ByVal Arg1 As Double) As Double
	Function Cosh(ByVal Arg1 As Double) As Double
	Function Tanh(ByVal Arg1 As Double) As Double
	Function Asinh(ByVal Arg1 As Double) As Double
	Function Acosh(ByVal Arg1 As Double) As Double
	Function Atanh(ByVal Arg1 As Double) As Double
	Function DGet(ByVal Arg1 As Range, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Variant
	Function Db(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double, Optional ByVal Arg5 As Variant) As Double
	Function Frequency(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Variant
	Function AveDev(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function BetaDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function GammaLn(ByVal Arg1 As Double) As Double
	Function BetaInv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function BinomDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function ChiDist(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function ChiInv(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Combin(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Confidence(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function CritBinom(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Even(ByVal Arg1 As Double) As Double
	Function ExponDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Boolean) As Double
	Function FDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function FInv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Fisher(ByVal Arg1 As Double) As Double
	Function FisherInv(ByVal Arg1 As Double) As Double
	Function Floor(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function GammaDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function GammaInv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Ceiling(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function HypGeomDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double) As Double
	Function LogNormDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function LogInv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function NegBinomDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function NormDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function NormSDist(ByVal Arg1 As Double) As Double
	Function NormInv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function NormSInv(ByVal Arg1 As Double) As Double
	Function Standardize(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Odd(ByVal Arg1 As Double) As Double
	Function Permut(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Poisson(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Boolean) As Double
	Function TDist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Weibull(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function SumXMY2(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function SumX2MY2(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function SumX2PY2(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function ChiTest(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Correl(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Covar(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Forecast(ByVal Arg1 As Double, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Attribute Forecast.VB_MemberFlags = "40"
	Function FTest(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Intercept(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Pearson(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function RSq(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function StEyx(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Slope(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function TTest(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Double, ByVal Arg4 As Double) As Double
	Function Prob(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant) As Double
	Function DevSq(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function GeoMean(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function HarMean(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function SumSq(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Kurt(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Skew(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function ZTest(ByVal Arg1 As Variant, ByVal Arg2 As Double, Optional ByVal Arg3 As Variant) As Double
	Function Large(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function Small(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function Quartile(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function Percentile(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function PercentRank(ByVal Arg1 As Variant, ByVal Arg2 As Double, Optional ByVal Arg3 As Variant) As Double
	Function Mode(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function TrimMean(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function TInv(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Power(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Radians(ByVal Arg1 As Double) As Double
	Function Degrees(ByVal Arg1 As Double) As Double
	Function Subtotal(ByVal Arg1 As Double, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function SumIf(ByVal Arg1 As Range, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function CountIf(ByVal Arg1 As Range, ByVal Arg2 As Variant) As Double
	Function CountBlank(ByVal Arg1 As Range) As Double
	Function Ispmt(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double) As Double
	Function Roman(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant) As String
	Function Asc(ByVal Arg1 As String) As String
	Function Dbcs(ByVal Arg1 As String) As String
	Function Phonetic(ByVal Arg1 As Range) As String
	Function BahtText(ByVal Arg1 As Double) As String
	Function ThaiDayOfWeek(ByVal Arg1 As Double) As String
	Attribute ThaiDayOfWeek.VB_MemberFlags = "40"
	Function ThaiDigit(ByVal Arg1 As String) As String
	Attribute ThaiDigit.VB_MemberFlags = "40"
	Function ThaiMonthOfYear(ByVal Arg1 As Double) As String
	Attribute ThaiMonthOfYear.VB_MemberFlags = "40"
	Function ThaiNumSound(ByVal Arg1 As Double) As String
	Attribute ThaiNumSound.VB_MemberFlags = "40"
	Function ThaiNumString(ByVal Arg1 As Double) As String
	Attribute ThaiNumString.VB_MemberFlags = "40"
	Function ThaiStringLength(ByVal Arg1 As String) As Double
	Attribute ThaiStringLength.VB_MemberFlags = "40"
	Function IsThaiDigit(ByVal Arg1 As String) As Boolean
	Attribute IsThaiDigit.VB_MemberFlags = "40"
	Function RoundBahtDown(ByVal Arg1 As Double) As Double
	Attribute RoundBahtDown.VB_MemberFlags = "40"
	Function RoundBahtUp(ByVal Arg1 As Double) As Double
	Attribute RoundBahtUp.VB_MemberFlags = "40"
	Function ThaiYear(ByVal Arg1 As Double) As Double
	Attribute ThaiYear.VB_MemberFlags = "40"
	Function RTD(ByVal progID As Variant, ByVal server As Variant, ByVal topic1 As Variant, Optional ByVal topic2 As Variant, Optional ByVal topic3 As Variant, Optional ByVal topic4 As Variant, Optional ByVal topic5 As Variant, Optional ByVal topic6 As Variant, Optional ByVal topic7 As Variant, Optional ByVal topic8 As Variant, Optional ByVal topic9 As Variant, Optional ByVal topic10 As Variant, Optional ByVal topic11 As Variant, Optional ByVal topic12 As Variant, Optional ByVal topic13 As Variant, Optional ByVal topic14 As Variant, Optional ByVal topic15 As Variant, Optional ByVal topic16 As Variant, Optional ByVal topic17 As Variant, Optional ByVal topic18 As Variant, Optional ByVal topic19 As Variant, Optional ByVal topic20 As Variant, Optional ByVal topic21 As Variant, Optional ByVal topic22 As Variant, Optional ByVal topic23 As Variant, Optional ByVal topic24 As Variant, Optional ByVal topic25 As Variant, Optional ByVal topic26 As Variant, Optional ByVal topic27 As Variant, Optional ByVal topic28 As Variant) As Variant
	Function Hex2Bin(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Hex2Dec(ByVal Arg1 As Variant) As String
	Function Hex2Oct(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Dec2Bin(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Dec2Hex(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Dec2Oct(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Oct2Bin(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Oct2Hex(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Oct2Dec(ByVal Arg1 As Variant) As String
	Function Bin2Dec(ByVal Arg1 As Variant) As String
	Function Bin2Oct(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function Bin2Hex(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function ImSub(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As String
	Function ImDiv(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As String
	Function ImPower(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As String
	Function ImAbs(ByVal Arg1 As Variant) As String
	Function ImSqrt(ByVal Arg1 As Variant) As String
	Function ImLn(ByVal Arg1 As Variant) As String
	Function ImLog2(ByVal Arg1 As Variant) As String
	Function ImLog10(ByVal Arg1 As Variant) As String
	Function ImSin(ByVal Arg1 As Variant) As String
	Function ImCos(ByVal Arg1 As Variant) As String
	Function ImExp(ByVal Arg1 As Variant) As String
	Function ImArgument(ByVal Arg1 As Variant) As String
	Function ImConjugate(ByVal Arg1 As Variant) As String
	Function Imaginary(ByVal Arg1 As Variant) As Double
	Function ImReal(ByVal Arg1 As Variant) As Double
	Function Complex(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As String
	Function ImSum(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As String
	Function ImProduct(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As String
	Function SeriesSum(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant) As Double
	Function FactDouble(ByVal Arg1 As Variant) As Double
	Function SqrtPi(ByVal Arg1 As Variant) As Double
	Function Quotient(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Delta(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As Double
	Function GeStep(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As Double
	Function IsEven(ByVal Arg1 As Variant) As Boolean
	Function IsOdd(ByVal Arg1 As Variant) As Boolean
	Function MRound(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Erf(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As Double
	Function ErfC(ByVal Arg1 As Variant) As Double
	Function BesselJ(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function BesselK(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function BesselY(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function BesselI(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Xirr(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function Xnpv(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function PriceMat(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function YieldMat(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function IntRate(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function Received(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function Disc(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function PriceDisc(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function YieldDisc(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function TBillEq(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function TBillPrice(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function TBillYield(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function Price(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant) As Double
	Function DollarDe(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function DollarFr(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Nominal(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Effect(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function CumPrinc(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant) As Double
	Function CumIPmt(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant) As Double
	Function EDate(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function EoMonth(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function YearFrac(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function CoupDayBs(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function CoupDays(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function CoupDaysNc(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function CoupNcd(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function CoupNum(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function CoupPcd(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function Duration(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function MDuration(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function OddLPrice(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant) As Double
	Function OddLYield(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant) As Double
	Function OddFPrice(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, ByVal Arg7 As Variant, ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant) As Double
	Function OddFYield(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, ByVal Arg7 As Variant, ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant) As Double
	Function RandBetween(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function WeekNum(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As Double
	Function AmorDegrc(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant) As Double
	Function AmorLinc(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant) As Double
	Function Convert(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function AccrInt(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, ByVal Arg5 As Variant, ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant) As Double
	Function AccrIntM(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function WorkDay(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function NetworkDays(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function Gcd(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function MultiNomial(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Lcm(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function FVSchedule(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function SumIfs(ByVal Arg1 As Range, ByVal Arg2 As Range, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant) As Double
	Function CountIfs(ByVal Arg1 As Range, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function AverageIf(ByVal Arg1 As Range, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function AverageIfs(ByVal Arg1 As Range, ByVal Arg2 As Range, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant) As Double
	Function IfError(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Variant
	Function Aggregate(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Range, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Confidence_Norm(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Confidence_T(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function ChiSq_Test(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function F_Test(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Covariance_P(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Covariance_S(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Expon_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Boolean) As Double
	Function Gamma_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function Gamma_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Mode_Mult(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Function Mode_Sngl(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Norm_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function Norm_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Percentile_Exc(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function Percentile_Inc(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function PercentRank_Exc(ByVal Arg1 As Variant, ByVal Arg2 As Double, Optional ByVal Arg3 As Variant) As Double
	Function PercentRank_Inc(ByVal Arg1 As Variant, ByVal Arg2 As Double, Optional ByVal Arg3 As Variant) As Double
	Function Poisson_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Boolean) As Double
	Function Quartile_Exc(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function Quartile_Inc(ByVal Arg1 As Variant, ByVal Arg2 As Double) As Double
	Function Rank_Avg(ByVal Arg1 As Double, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant) As Double
	Function Rank_Eq(ByVal Arg1 As Double, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant) As Double
	Function StDev_S(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function StDev_P(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function T_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Boolean) As Double
	Function T_Dist_2T(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function T_Dist_RT(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function T_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function T_Inv_2T(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Var_S(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Var_P(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Weibull_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function NetworkDays_Intl(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function WorkDay_Intl(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function ISO_Ceiling(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant) As Double
	Function Dummy21(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Attribute Dummy21.VB_MemberFlags = "40"
	Function Dummy19(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Attribute Dummy19.VB_MemberFlags = "40"
	Function Beta_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function Beta_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Double
	Function ChiSq_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Boolean) As Double
	Function ChiSq_Dist_RT(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function ChiSq_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function ChiSq_Inv_RT(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function F_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function F_Dist_RT(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function F_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function F_Inv_RT(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function HypGeom_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Double, ByVal Arg5 As Boolean) As Double
	Function LogNorm_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function LogNorm_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function NegBinom_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function Norm_S_Dist(ByVal Arg1 As Double, ByVal Arg2 As Boolean) As Double
	Function Norm_S_Inv(ByVal Arg1 As Double) As Double
	Function T_Test(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Double, ByVal Arg4 As Double) As Double
	Function Z_Test(ByVal Arg1 As Variant, ByVal Arg2 As Double, Optional ByVal Arg3 As Variant) As Double
	Function Binom_Dist(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, ByVal Arg4 As Boolean) As Double
	Function Binom_Inv(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Erf_Precise(ByVal Arg1 As Variant) As Double
	Function ErfC_Precise(ByVal Arg1 As Variant) As Double
	Function GammaLn_Precise(ByVal Arg1 As Double) As Double
	Function Ceiling_Precise(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant) As Double
	Function Floor_Precise(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant) As Double
	Function Acot(ByVal Arg1 As Double) As Double
	Function Acoth(ByVal Arg1 As Double) As Double
	Function Cot(ByVal Arg1 As Double) As Double
	Function Coth(ByVal Arg1 As Double) As Double
	Function Csc(ByVal Arg1 As Double) As Double
	Function Csch(ByVal Arg1 As Double) As Double
	Function Sec(ByVal Arg1 As Double) As Double
	Function Sech(ByVal Arg1 As Double) As Double
	Function ImCot(ByVal Arg1 As Variant) As String
	Function ImTan(ByVal Arg1 As Variant) As String
	Function ImCsc(ByVal Arg1 As Variant) As String
	Function ImCsch(ByVal Arg1 As Variant) As String
	Function ImSec(ByVal Arg1 As Variant) As String
	Function ImSech(ByVal Arg1 As Variant) As String
	Function Bitand(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Bitor(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Bitxor(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Bitlshift(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Bitrshift(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Xor(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Boolean
	Function Combina(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function Permutationa(ByVal Arg1 As Double, ByVal Arg2 As Double) As Double
	Function PDuration(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Base(ByVal Arg1 As Double, ByVal Arg2 As Double, Optional ByVal Arg3 As Variant) As String
	Function Decimal(ByVal Arg1 As String, ByVal Arg2 As Double) As Double
	Function Days(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
	Function Binom_Dist_Range(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant) As Double
	Function Gamma(ByVal Arg1 As Double) As Double
	Function Gauss(ByVal Arg1 As Double) As Double
	Function Phi(ByVal Arg1 As Double) As Double
	Function Skew_p(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Double
	Function Rri(ByVal Arg1 As Double, ByVal Arg2 As Double, ByVal Arg3 As Double) As Double
	Function Unichar(ByVal Arg1 As Double) As String
	Function Unicode(ByVal Arg1 As String) As Double
	Function Munit(ByVal Arg1 As Double) As Variant
	Function Arabic(ByVal Arg1 As String) As Double
	Function IsoWeekNum(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant) As Double
	Function NumberValue(ByVal Arg1 As String, ByVal Arg2 As String, ByVal Arg3 As String) As Double
	Function IsFormula(ByVal Arg1 As Range) As Boolean
	Function IfNa(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Variant
	Function Ceiling_Math(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function Floor_Math(ByVal Arg1 As Double, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Double
	Function ImSinh(ByVal Arg1 As Variant) As String
	Function ImCosh(ByVal Arg1 As Variant) As String
	Function FilterXML(ByVal Arg1 As String, ByVal Arg2 As String) As Variant
	Function WebService(ByVal Arg1 As String) As Variant
	Function EncodeURL(ByVal Arg1 As String) As Variant
	Function Forecast_ETS(ByVal Arg1 As Double, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function Forecast_ETS_ConfInt(ByVal Arg1 As Double, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant) As Double
	Function Forecast_ETS_Seasonality(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function Forecast_Linear(ByVal Arg1 As Double, ByVal Arg2 As Variant, ByVal Arg3 As Variant) As Double
	Function Forecast_ETS_STAT(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Double, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Double
	Function MaxIfs(ByVal Arg1 As Range, ByVal Arg2 As Range, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant) As Double
	Function MinIfs(ByVal Arg1 As Range, ByVal Arg2 As Range, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant) As Double
	Function TextJoin(ByRef Arg1 As String, ByVal Arg2 As Boolean, ByRef Arg3 As String, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant) As String
	Function Concat(ByRef Arg1 As String, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant) As String
	Function Sort(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function Unique(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Variant
	Function FieldValue(ByVal Arg1 As Variant, ByVal Arg2 As String) As Variant
	Function Filter(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant) As Variant
	Function Sequence(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Function RandArray(Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant) As Variant
	Function Single(ByVal Arg1 As Variant) As Variant
	Function SortBy(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Function XMatch(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Double
	Function XLookup(ByVal Arg1 As Variant, ByVal Arg2 As Variant, ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant) As Variant
	Function StockHistory(ByVal Arg1 As Variant, ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant) As Variant
	Function ValueToText(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
	Function ArrayToText(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant) As String
End Class

Class Range
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Activate() As Variant
	Property Get AddIndent() As Variant
	Property Let AddIndent(ByVal RHS As Variant)
	Property Get Address(Optional ByVal RowAbsolute As Variant, Optional ByVal ColumnAbsolute As Variant, Optional ByVal ReferenceStyle As XlReferenceStyle, Optional ByVal External As Variant, Optional ByVal RelativeTo As Variant) As String
	Property Get AddressLocal(Optional ByVal RowAbsolute As Variant, Optional ByVal ColumnAbsolute As Variant, Optional ByVal ReferenceStyle As XlReferenceStyle, Optional ByVal External As Variant, Optional ByVal RelativeTo As Variant) As String
	Function AdvancedFilter(ByVal Action As XlFilterAction, Optional ByVal CriteriaRange As Variant, Optional ByVal CopyToRange As Variant, Optional ByVal Unique As Variant) As Variant
	Function ApplyNames(Optional ByVal Names As Variant, Optional ByVal IgnoreRelativeAbsolute As Variant, Optional ByVal UseRowColumnNames As Variant, Optional ByVal OmitColumn As Variant, Optional ByVal OmitRow As Variant, Optional ByVal Order As XlApplyNamesOrder, Optional ByVal AppendLast As Variant) As Variant
	Function ApplyOutlineStyles() As Variant
	Property Get Areas() As Areas
	Function AutoComplete(ByVal String As String) As String
	Function AutoFill(ByVal Destination As Range, Optional ByVal Type As XlAutoFillType) As Variant
	Function [_AutoFilter](Optional ByVal Field As Variant, Optional ByVal Criteria1 As Variant, Optional ByVal Operator As XlAutoFilterOperator, Optional ByVal Criteria2 As Variant, Optional ByVal VisibleDropDown As Variant) As Variant
	Attribute [_AutoFilter].VB_MemberFlags = "40"
	Function AutoFit() As Variant
	Function AutoFormat(Optional ByVal Format As XlRangeAutoFormat, Optional ByVal Number As Variant, Optional ByVal Font As Variant, Optional ByVal Alignment As Variant, Optional ByVal Border As Variant, Optional ByVal Pattern As Variant, Optional ByVal Width As Variant) As Variant
	Attribute AutoFormat.VB_MemberFlags = "40"
	Function AutoOutline() As Variant
	Function [_BorderAround](Optional ByVal LineStyle As Variant, Optional ByVal Weight As XlBorderWeight, Optional ByVal ColorIndex As XlColorIndex, Optional ByVal Color As Variant) As Variant
	Attribute [_BorderAround].VB_MemberFlags = "40"
	Property Get Borders() As Borders
	Function Calculate() As Variant
	Property Get Cells() As Range
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Function Clear() As Variant
	Function [_ClearContents]() As Variant
	Attribute [_ClearContents].VB_MemberFlags = "40"
	Function ClearFormats() As Variant
	Function ClearNotes() As Variant
	Function ClearOutline() As Variant
	Property Get Column() As Long
	Function ColumnDifferences(ByVal Comparison As Variant) As Range
	Property Get Columns() As Range
	Property Get ColumnWidth() As Variant
	Property Let ColumnWidth(ByVal RHS As Variant)
	Function Consolidate(Optional ByVal Sources As Variant, Optional ByVal Function As Variant, Optional ByVal TopRow As Variant, Optional ByVal LeftColumn As Variant, Optional ByVal CreateLinks As Variant) As Variant
	Function Copy(Optional ByVal Destination As Variant) As Variant
	Function CopyFromRecordset(ByVal Data As Any, Optional ByVal MaxRows As Variant, Optional ByVal MaxColumns As Variant) As Long
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Property Get Count() As Long
	Function CreateNames(Optional ByVal Top As Variant, Optional ByVal Left As Variant, Optional ByVal Bottom As Variant, Optional ByVal Right As Variant) As Variant
	Function CreatePublisher(Optional ByVal Edition As Variant, Optional ByVal Appearance As XlPictureAppearance, Optional ByVal ContainsPICT As Variant, Optional ByVal ContainsBIFF As Variant, Optional ByVal ContainsRTF As Variant, Optional ByVal ContainsVALU As Variant) As Variant
	Attribute CreatePublisher.VB_MemberFlags = "40"
	Property Get CurrentArray() As Range
	Property Get CurrentRegion() As Range
	Function Cut(Optional ByVal Destination As Variant) As Variant
	Function DataSeries(Optional ByVal Rowcol As Variant, Optional ByVal Type As XlDataSeriesType, Optional ByVal Date As XlDataSeriesDate, Optional ByVal Step As Variant, Optional ByVal Stop As Variant, Optional ByVal Trend As Variant) As Variant
	Property Get [_Default](Optional ByVal RowIndex As Variant, Optional ByVal ColumnIndex As Variant) As Variant
	Property Let [_Default](Optional ByVal RowIndex As Variant, Optional ByVal ColumnIndex As Variant, Optional ByVal RHS As Variant)
	Attribute [_Default].VB_UserMemId = 0
	Function Delete(Optional ByVal Shift As Variant) As Variant
	Property Get Dependents() As Range
	Function DialogBox() As Variant
	Property Get DirectDependents() As Range
	Property Get DirectPrecedents() As Range
	Function EditionOptions(ByVal Type As XlEditionType, ByVal Option As XlEditionOptionsOption, Optional ByVal Name As Variant, Optional ByVal Reference As Variant, Optional ByVal Appearance As XlPictureAppearance, Optional ByVal ChartSize As XlPictureAppearance, Optional ByVal Format As Variant) As Variant
	Property Get End(ByVal Direction As XlDirection) As Range
	Property Get EntireColumn() As Range
	Property Get EntireRow() As Range
	Function FillDown() As Variant
	Function FillLeft() As Variant
	Function FillRight() As Variant
	Function FillUp() As Variant
	Function Find(ByVal What As Variant, Optional ByVal After As Variant, Optional ByVal LookIn As Variant, Optional ByVal LookAt As Variant, Optional ByVal SearchOrder As Variant, Optional ByVal SearchDirection As XlSearchDirection, Optional ByVal MatchCase As Variant, Optional ByVal MatchByte As Variant, Optional ByVal SearchFormat As Variant) As Range
	Function FindNext(Optional ByVal After As Variant) As Range
	Function FindPrevious(Optional ByVal After As Variant) As Range
	Property Get Font() As Font
	Property Get Formula() As Variant
	Property Let Formula(ByVal RHS As Variant)
	Property Get FormulaArray() As Variant
	Property Let FormulaArray(ByVal RHS As Variant)
	Property Get FormulaLabel() As XlFormulaLabel
	Property Let FormulaLabel(ByVal RHS As XlFormulaLabel)
	Attribute FormulaLabel.VB_MemberFlags = "40"
	Property Get FormulaHidden() As Variant
	Property Let FormulaHidden(ByVal RHS As Variant)
	Property Get FormulaLocal() As Variant
	Property Let FormulaLocal(ByVal RHS As Variant)
	Property Get FormulaR1C1() As Variant
	Property Let FormulaR1C1(ByVal RHS As Variant)
	Property Get FormulaR1C1Local() As Variant
	Property Let FormulaR1C1Local(ByVal RHS As Variant)
	Function FunctionWizard() As Variant
	Function GoalSeek(ByVal Goal As Variant, ByVal ChangingCell As Range) As Boolean
	Attribute GoalSeek.VB_MemberFlags = "40"
	Function Group(Optional ByVal Start As Variant, Optional ByVal End As Variant, Optional ByVal By As Variant, Optional ByVal Periods As Variant) As Variant
	Property Get HasArray() As Variant
	Property Get HasFormula() As Variant
	Property Get Height() As Variant
	Property Get Hidden() As Variant
	Property Let Hidden(ByVal RHS As Variant)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get IndentLevel() As Variant
	Property Let IndentLevel(ByVal RHS As Variant)
	Sub InsertIndent(ByVal InsertAmount As Long)
	Function Insert(Optional ByVal Shift As Variant, Optional ByVal CopyOrigin As Variant) As Variant
	Property Get Interior() As Interior
	Property Get Item(ByVal RowIndex As Variant, Optional ByVal ColumnIndex As Variant) As Variant
	Property Let Item(ByVal RowIndex As Variant, Optional ByVal ColumnIndex As Variant, Optional ByVal RHS As Variant)
	Function Justify() As Variant
	Property Get Left() As Variant
	Property Get ListHeaderRows() As Long
	Function ListNames() As Variant
	Property Get LocationInTable() As XlLocationInTable
	Property Get Locked() As Variant
	Property Let Locked(ByVal RHS As Variant)
	Sub Merge(Optional ByVal Across As Variant)
	Sub UnMerge()
	Property Get MergeArea() As Range
	Property Get MergeCells() As Variant
	Property Let MergeCells(ByVal RHS As Variant)
	Property Get Name() As Variant
	Property Let Name(ByVal RHS As Variant)
	Function NavigateArrow(Optional ByVal TowardPrecedent As Variant, Optional ByVal ArrowNumber As Variant, Optional ByVal LinkNumber As Variant) As Variant
	Property Get [_NewEnum]() As Any
	Property Get Next() As Range
	Function NoteText(Optional ByVal Text As Variant, Optional ByVal Start As Variant, Optional ByVal Length As Variant) As String
	Property Get NumberFormat() As Variant
	Property Let NumberFormat(ByVal RHS As Variant)
	Property Get NumberFormatLocal() As Variant
	Property Let NumberFormatLocal(ByVal RHS As Variant)
	Property Get Offset(Optional ByVal RowOffset As Variant, Optional ByVal ColumnOffset As Variant) As Range
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get OutlineLevel() As Variant
	Property Let OutlineLevel(ByVal RHS As Variant)
	Property Get PageBreak() As Long
	Property Let PageBreak(ByVal RHS As Long)
	Function Parse(Optional ByVal ParseLine As Variant, Optional ByVal Destination As Variant) As Variant
	Function [_PasteSpecial](Optional ByVal Paste As XlPasteType, Optional ByVal Operation As XlPasteSpecialOperation, Optional ByVal SkipBlanks As Variant, Optional ByVal Transpose As Variant) As Variant
	Attribute [_PasteSpecial].VB_MemberFlags = "40"
	Property Get PivotField() As PivotField
	Property Get PivotItem() As PivotItem
	Property Get PivotTable() As PivotTable
	Property Get Precedents() As Range
	Property Get PrefixCharacter() As Variant
	Property Get Previous() As Range
	Function [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant) As Variant
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Function PrintPreview(Optional ByVal EnableChanges As Variant) As Variant
	Property Get QueryTable() As QueryTable
	Property Get Range(ByVal Cell1 As Variant, Optional ByVal Cell2 As Variant) As Range
	Function RemoveSubtotal() As Variant
	Function [_Replace](ByVal What As Variant, ByVal Replacement As Variant, Optional ByVal LookAt As Variant, Optional ByVal SearchOrder As Variant, Optional ByVal MatchCase As Variant, Optional ByVal MatchByte As Variant, Optional ByVal SearchFormat As Variant, Optional ByVal ReplaceFormat As Variant) As Boolean
	Attribute [_Replace].VB_MemberFlags = "40"
	Property Get Resize(Optional ByVal RowSize As Variant, Optional ByVal ColumnSize As Variant) As Range
	Property Get Row() As Long
	Function RowDifferences(ByVal Comparison As Variant) As Range
	Property Get RowHeight() As Variant
	Property Let RowHeight(ByVal RHS As Variant)
	Property Get Rows() As Range
	Function Run(Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Function Select() As Variant
	Function Show() As Variant
	Function ShowDependents(Optional ByVal Remove As Variant) As Variant
	Property Get ShowDetail() As Variant
	Property Let ShowDetail(ByVal RHS As Variant)
	Function ShowErrors() As Variant
	Function ShowPrecedents(Optional ByVal Remove As Variant) As Variant
	Property Get ShrinkToFit() As Variant
	Property Let ShrinkToFit(ByVal RHS As Variant)
	Function [_Sort](Optional ByVal Key1 As Variant, Optional ByVal Order1 As XlSortOrder, Optional ByVal Key2 As Variant, Optional ByVal Type As Variant, Optional ByVal Order2 As XlSortOrder, Optional ByVal Key3 As Variant, Optional ByVal Order3 As XlSortOrder, Optional ByVal Header As XlYesNoGuess, Optional ByVal OrderCustom As Variant, Optional ByVal MatchCase As Variant, Optional ByVal Orientation As XlSortOrientation, Optional ByVal SortMethod As XlSortMethod, Optional ByVal DataOption1 As XlSortDataOption, Optional ByVal DataOption2 As XlSortDataOption, Optional ByVal DataOption3 As XlSortDataOption) As Variant
	Attribute [_Sort].VB_MemberFlags = "40"
	Function SortSpecial(Optional ByVal SortMethod As XlSortMethod, Optional ByVal Key1 As Variant, Optional ByVal Order1 As XlSortOrder, Optional ByVal Type As Variant, Optional ByVal Key2 As Variant, Optional ByVal Order2 As XlSortOrder, Optional ByVal Key3 As Variant, Optional ByVal Order3 As XlSortOrder, Optional ByVal Header As XlYesNoGuess, Optional ByVal OrderCustom As Variant, Optional ByVal MatchCase As Variant, Optional ByVal Orientation As XlSortOrientation, Optional ByVal DataOption1 As XlSortDataOption, Optional ByVal DataOption2 As XlSortDataOption, Optional ByVal DataOption3 As XlSortDataOption) As Variant
	Property Get SoundNote() As SoundNote
	Function SpecialCells(ByVal Type As XlCellType, Optional ByVal Value As Variant) As Range
	Property Get Style() As Variant
	Property Let Style(ByVal RHS As Variant)
	Function SubscribeTo(ByVal Edition As String, Optional ByVal Format As XlSubscribeToFormat) As Variant
	Function Subtotal(ByVal GroupBy As Long, ByVal Function As XlConsolidationFunction, ByVal TotalList As Variant, Optional ByVal Replace As Variant, Optional ByVal PageBreaks As Variant, Optional ByVal SummaryBelowData As XlSummaryRow) As Variant
	Property Get Summary() As Variant
	Function Table(Optional ByVal RowInput As Variant, Optional ByVal ColumnInput As Variant) As Variant
	Property Get Text() As Variant
	Function TextToColumns(Optional ByVal Destination As Variant, Optional ByVal DataType As XlTextParsingType, Optional ByVal TextQualifier As XlTextQualifier, Optional ByVal ConsecutiveDelimiter As Variant, Optional ByVal Tab As Variant, Optional ByVal Semicolon As Variant, Optional ByVal Comma As Variant, Optional ByVal Space As Variant, Optional ByVal Other As Variant, Optional ByVal OtherChar As Variant, Optional ByVal FieldInfo As Variant, Optional ByVal DecimalSeparator As Variant, Optional ByVal ThousandsSeparator As Variant, Optional ByVal TrailingMinusNumbers As Variant) As Variant
	Property Get Top() As Variant
	Function Ungroup() As Variant
	Property Get UseStandardHeight() As Variant
	Property Let UseStandardHeight(ByVal RHS As Variant)
	Property Get UseStandardWidth() As Variant
	Property Let UseStandardWidth(ByVal RHS As Variant)
	Property Get Validation() As Validation
	Property Get Value(Optional ByVal RangeValueDataType As Variant) As Variant
	Property Let Value(Optional ByVal RangeValueDataType As Variant, Optional ByVal RHS As Variant)
	Property Get Value2() As Variant
	Property Let Value2(ByVal RHS As Variant)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get Width() As Variant
	Property Get Worksheet() As Worksheet
	Property Get WrapText() As Variant
	Property Let WrapText(ByVal RHS As Variant)
	Function AddComment(Optional ByVal Text As Variant) As Comment
	Property Get Comment() As Comment
	Sub ClearComments()
	Property Get Phonetic() As Phonetic
	Property Get FormatConditions() As FormatConditions
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Hyperlinks() As Hyperlinks
	Property Get Phonetics() As Phonetics
	Sub SetPhonetic()
	Property Get ID() As String
	Property Let ID(ByVal RHS As String)
	Function [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant) As Variant
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Property Get PivotCell() As PivotCell
	Sub Dirty()
	Property Get Errors() As Errors
	Property Get SmartTags() As SmartTags
	Attribute SmartTags.VB_MemberFlags = "40"
	Sub Speak(Optional ByVal SpeakDirection As Variant, Optional ByVal SpeakFormulas As Variant)
	Function PasteSpecial(Optional ByVal Paste As XlPasteType, Optional ByVal Operation As XlPasteSpecialOperation, Optional ByVal SkipBlanks As Variant, Optional ByVal Transpose As Variant) As Variant
	Property Get AllowEdit() As Boolean
	Property Get ListObject() As ListObject
	Property Get XPath() As XPath
	Property Get ServerActions() As Actions
	Sub RemoveDuplicates(Optional ByVal Columns As Variant, Optional ByVal Header As XlYesNoGuess)
	Function PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant) As Variant
	Property Get MDX() As String
	Sub [_ExportAsFixedFormat](ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant)
	Attribute [_ExportAsFixedFormat].VB_MemberFlags = "40"
	Property Get CountLarge() As Variant
	Function CalculateRowMajorOrder() As Variant
	Property Get SparklineGroups() As SparklineGroups
	Sub ClearHyperlinks()
	Property Get DisplayFormat() As DisplayFormat
	Function BorderAround(Optional ByVal LineStyle As Variant, Optional ByVal Weight As XlBorderWeight, Optional ByVal ColorIndex As XlColorIndex, Optional ByVal Color As Variant, Optional ByVal ThemeColor As Variant) As Variant
	Sub AllocateChanges()
	Sub DiscardChanges()
	Sub FlashFill()
	Sub ExportAsFixedFormat(ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant, Optional ByVal WorkIdentity As Variant)
	Property Get HasRichDataType() As Variant
	Sub ShowCard()
	Function AddCommentThreaded(ByVal Text As String) As CommentThreaded
	Property Get CommentThreaded() As CommentThreaded
	Function Sort(Optional ByVal Key1 As Variant, Optional ByVal Order1 As XlSortOrder, Optional ByVal Key2 As Variant, Optional ByVal Type As Variant, Optional ByVal Order2 As XlSortOrder, Optional ByVal Key3 As Variant, Optional ByVal Order3 As XlSortOrder, Optional ByVal Header As XlYesNoGuess, Optional ByVal OrderCustom As Variant, Optional ByVal MatchCase As Variant, Optional ByVal Orientation As XlSortOrientation, Optional ByVal SortMethod As XlSortMethod, Optional ByVal DataOption1 As XlSortDataOption, Optional ByVal DataOption2 As XlSortDataOption, Optional ByVal DataOption3 As XlSortDataOption, Optional ByVal SubField1 As Variant) As Variant
	Function AutoFilter(Optional ByVal Field As Variant, Optional ByVal Criteria1 As Variant, Optional ByVal Operator As XlAutoFilterOperator, Optional ByVal Criteria2 As Variant, Optional ByVal VisibleDropDown As Variant, Optional ByVal SubField As Variant) As Variant
	Sub ConvertToLinkedDataType(ByVal ServiceID As Long, ByVal LanguageCulture As String)
	Property Get LinkedDataTypeState() As Variant
	Sub SetCellDataTypeFromCell(ByVal SourceCell As Range)
	Sub DataTypeToText()
	Property Get HasSpill() As Variant
	Property Get SpillingToRange() As Range
	Property Get SpillParent() As Range
	Sub RefreshLinkedDataType(Optional ByVal DomainID As Variant)
	Property Get Formula2() As Variant
	Property Let Formula2(ByVal RHS As Variant)
	Property Get Formula2Local() As Variant
	Property Let Formula2Local(ByVal RHS As Variant)
	Property Get Formula2R1C1() As Variant
	Property Let Formula2R1C1(ByVal RHS As Variant)
	Property Get Formula2R1C1Local() As Variant
	Property Let Formula2R1C1Local(ByVal RHS As Variant)
	Property Get SavedAsArray() As Variant
	Function Replace(ByVal What As Variant, ByVal Replacement As Variant, Optional ByVal LookAt As Variant, Optional ByVal SearchOrder As Variant, Optional ByVal MatchCase As Variant, Optional ByVal MatchByte As Variant, Optional ByVal SearchFormat As Variant, Optional ByVal ReplaceFormat As Variant, Optional ByVal FormulaVersion As Variant) As Boolean
	Sub InsertPictureInCell(ByVal PictureURI As String)
	Sub PastePictureInCell()
	Sub PlacePictureOverCells(Optional ByVal AsReference As Variant)
	Sub UpdatePictureInCellAlternativeText(ByVal AlternativeText As String)
	Property Get CellControl() As CellControl
	Function ClearContents(Optional ByVal RemoveControls As Variant) As Variant
	Sub ResetContents()
	Sub RemoveControls()
	Sub TogglePythonMarshalMode(Optional ByVal MarshalMode As Variant)
End Class

Class ChartEvents
	Sub Activate()
	Sub Deactivate()
	Sub Resize()
	Sub MouseDown(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
	Sub MouseUp(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
	Sub MouseMove(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
	Sub BeforeRightClick(ByRef Cancel As Boolean)
	Sub DragPlot()
	Attribute DragPlot.VB_MemberFlags = "40"
	Sub DragOver()
	Attribute DragOver.VB_MemberFlags = "40"
	Sub BeforeDoubleClick(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long, ByRef Cancel As Boolean)
	Sub Select(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long)
	Sub SeriesChange(ByVal SeriesIndex As Long, ByVal PointIndex As Long)
	Sub Calculate()
	Sub RemoteResize()
	Attribute RemoteResize.VB_MemberFlags = "40"
	Sub RemoteSeriesChange(ByVal SeriesIndex As Long, ByVal PointIndex As Long)
	Attribute RemoteSeriesChange.VB_MemberFlags = "40"
End Class

Class VPageBreak
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Worksheet
	Sub Delete()
	Sub DragOff(ByVal Direction As XlDirection, ByVal RegionIndex As Long)
	Property Get Type() As XlPageBreak
	Property Let Type(ByVal RHS As XlPageBreak)
	Property Get Extent() As XlPageBreakExtent
	Property Get Location() As Range
	Property Set Location(ByVal RHS As Range)
End Class

Class HPageBreak
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Worksheet
	Sub Delete()
	Sub DragOff(ByVal Direction As XlDirection, ByVal RegionIndex As Long)
	Property Get Type() As XlPageBreak
	Property Let Type(ByVal RHS As XlPageBreak)
	Property Get Extent() As XlPageBreakExtent
	Property Get Location() As Range
	Property Set Location(ByVal RHS As Range)
End Class

Class HPageBreaks
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As HPageBreak
	Property Get [_Default](ByVal Index As Long) As HPageBreak
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add(ByVal Before As Object) As HPageBreak
End Class

Class VPageBreaks
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As VPageBreak
	Property Get [_Default](ByVal Index As Long) As VPageBreak
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add(ByVal Before As Object) As VPageBreak
End Class

Class RecentFile
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Path() As String
	Property Get Index() As Long
	Function Open() As Workbook
	Sub Delete()
End Class

Class RecentFiles
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Maximum() As Long
	Property Let Maximum(ByVal RHS As Long)
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As RecentFile
	Property Get [_Default](ByVal Index As Long) As RecentFile
	Attribute [_Default].VB_UserMemId = 0
	Function Add(ByVal Name As String) As RecentFile
	Property Get [_NewEnum]() As Any
End Class

Class DocEvents
	Sub SelectionChange(ByVal Target As Range)
	Sub BeforeDoubleClick(ByVal Target As Range, ByRef Cancel As Boolean)
	Sub BeforeRightClick(ByVal Target As Range, ByRef Cancel As Boolean)
	Sub Activate()
	Sub Deactivate()
	Sub Calculate()
	Sub Change(ByVal Target As Range)
	Sub FollowHyperlink(ByVal Target As Hyperlink)
	Sub PivotTableUpdate(ByVal Target As PivotTable)
	Sub PivotTableAfterValueChange(ByVal TargetPivotTable As PivotTable, ByVal TargetRange As Range)
	Sub PivotTableBeforeAllocateChanges(ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Sub PivotTableBeforeCommitChanges(ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Sub PivotTableBeforeDiscardChanges(ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long)
	Sub PivotTableChangeSync(ByVal Target As PivotTable)
	Sub LensGalleryRenderComplete()
	Sub TableUpdate(ByVal Target As TableObject)
	Sub BeforeDelete()
	Sub RemoteChange(ByVal Target As Range)
	Attribute RemoteChange.VB_MemberFlags = "40"
	Sub RemoteBeforeDelete()
	Attribute RemoteBeforeDelete.VB_MemberFlags = "40"
	Sub RemotePivotTableUpdate(ByVal Target As PivotTable)
	Attribute RemotePivotTableUpdate.VB_MemberFlags = "40"
	Sub RemotePivotTableChangeSync(ByVal Target As PivotTable)
	Attribute RemotePivotTableChangeSync.VB_MemberFlags = "40"
End Class

Class Style
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get BuiltIn() As Boolean
	Property Get Borders() As Borders
	Function Delete() As Variant
	Property Get Font() As Font
	Property Get FormulaHidden() As Boolean
	Property Let FormulaHidden(ByVal RHS As Boolean)
	Property Get HorizontalAlignment() As XlHAlign
	Property Let HorizontalAlignment(ByVal RHS As XlHAlign)
	Property Get IncludeAlignment() As Boolean
	Property Let IncludeAlignment(ByVal RHS As Boolean)
	Property Get IncludeBorder() As Boolean
	Property Let IncludeBorder(ByVal RHS As Boolean)
	Property Get IncludeFont() As Boolean
	Property Let IncludeFont(ByVal RHS As Boolean)
	Property Get IncludeNumber() As Boolean
	Property Let IncludeNumber(ByVal RHS As Boolean)
	Property Get IncludePatterns() As Boolean
	Property Let IncludePatterns(ByVal RHS As Boolean)
	Property Get IncludeProtection() As Boolean
	Property Let IncludeProtection(ByVal RHS As Boolean)
	Property Get IndentLevel() As Long
	Property Let IndentLevel(ByVal RHS As Long)
	Property Get Interior() As Interior
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get MergeCells() As Variant
	Property Let MergeCells(ByVal RHS As Variant)
	Property Get Name() As String
	Property Get NameLocal() As String
	Property Get NumberFormat() As String
	Property Let NumberFormat(ByVal RHS As String)
	Property Get NumberFormatLocal() As String
	Property Let NumberFormatLocal(ByVal RHS As String)
	Property Get Orientation() As XlOrientation
	Property Let Orientation(ByVal RHS As XlOrientation)
	Property Get ShrinkToFit() As Boolean
	Property Let ShrinkToFit(ByVal RHS As Boolean)
	Property Get Value() As String
	Property Get VerticalAlignment() As XlVAlign
	Property Let VerticalAlignment(ByVal RHS As XlVAlign)
	Property Get WrapText() As Boolean
	Property Let WrapText(ByVal RHS As Boolean)
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
End Class

Class Styles
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Name As String, Optional ByVal BasedOn As Variant) As Style
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As Style
	Function Merge(ByVal Workbook As Variant) As Variant
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Variant) As Style
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Borders
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get Count() As Long
	Property Get Item(ByVal Index As XlBordersIndex) As Border
	Property Get LineStyle() As Variant
	Property Let LineStyle(ByVal RHS As Variant)
	Property Get [_NewEnum]() As Any
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Property Get Weight() As Variant
	Property Let Weight(ByVal RHS As Variant)
	Property Get [_Default](ByVal Index As XlBordersIndex) As Border
	Attribute [_Default].VB_UserMemId = 0
	Property Get ThemeColor() As Variant
	Property Let ThemeColor(ByVal RHS As Variant)
	Property Get TintAndShade() As Variant
	Property Let TintAndShade(ByVal RHS As Variant)
End Class

Class AddIn
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Author() As String
	Attribute Author.VB_MemberFlags = "40"
	Property Get Comments() As String
	Attribute Comments.VB_MemberFlags = "40"
	Property Get FullName() As String
	Property Get Installed() As Boolean
	Property Let Installed(ByVal RHS As Boolean)
	Property Get Keywords() As String
	Attribute Keywords.VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Path() As String
	Property Get Subject() As String
	Attribute Subject.VB_MemberFlags = "40"
	Property Get Title() As String
	Attribute Title.VB_MemberFlags = "40"
	Property Get progID() As String
	Property Get CLSID() As String
	Property Get IsOpen() As Boolean
End Class

Class AddIns
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Filename As String, Optional ByVal CopyFile As Variant) As AddIn
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As AddIn
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Variant) As AddIn
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Toolbar
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BuiltIn() As Boolean
	Sub Delete()
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Name() As String
	Property Get Position() As Long
	Property Let Position(ByVal RHS As Long)
	Property Get Protection() As XlToolbarProtection
	Property Let Protection(ByVal RHS As XlToolbarProtection)
	Sub Reset()
	Property Get ToolbarButtons() As ToolbarButtons
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
End Class

Class Toolbars
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Name As Variant) As Toolbar
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As Toolbar
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As Toolbar
	Property Get [_NewEnum]() As Any
End Class

Class ToolbarButton
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BuiltIn() As Boolean
	Property Get BuiltInFace() As Boolean
	Property Let BuiltInFace(ByVal RHS As Boolean)
	Sub Copy(ByVal Toolbar As Toolbar, ByVal Before As Long)
	Sub CopyFace()
	Sub Delete()
	Sub Edit()
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get HelpContextID() As Long
	Property Let HelpContextID(ByVal RHS As Long)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get ID() As Long
	Property Get IsGap() As Boolean
	Sub Move(ByVal Toolbar As Toolbar, ByVal Before As Long)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Sub PasteFace()
	Property Get Pushed() As Boolean
	Property Let Pushed(ByVal RHS As Boolean)
	Sub Reset()
	Property Get StatusBar() As String
	Property Let StatusBar(ByVal RHS As String)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
End Class

Class ToolbarButtons
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Button As Variant, Optional ByVal Before As Variant, Optional ByVal OnAction As Variant, Optional ByVal Pushed As Variant, Optional ByVal Enabled As Variant, Optional ByVal StatusBar As Variant, Optional ByVal HelpFile As Variant, Optional ByVal HelpContextID As Variant) As ToolbarButton
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As ToolbarButton
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Long) As ToolbarButton
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Areas
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As Range
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Long) As Range
	Attribute [_Default].VB_UserMemId = 0
End Class

Class WorkbookEvents
	Sub Open()
	Sub Activate()
	Sub Deactivate()
	Sub BeforeClose(ByRef Cancel As Boolean)
	Sub BeforeSave(ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Sub BeforePrint(ByRef Cancel As Boolean)
	Sub NewSheet(ByVal Sh As Object)
	Sub AddinInstall()
	Sub AddinUninstall()
	Sub WindowResize(ByVal Wn As Window)
	Sub WindowActivate(ByVal Wn As Window)
	Sub WindowDeactivate(ByVal Wn As Window)
	Sub SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
	Sub SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Sub SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Sub SheetActivate(ByVal Sh As Object)
	Sub SheetDeactivate(ByVal Sh As Object)
	Sub SheetCalculate(ByVal Sh As Object)
	Sub SheetChange(ByVal Sh As Object, ByVal Target As Range)
	Sub SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
	Sub SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Sub PivotTableCloseConnection(ByVal Target As PivotTable)
	Sub PivotTableOpenConnection(ByVal Target As PivotTable)
	Sub Sync(ByVal SyncEventType As Office.MsoSyncEventType)
	Sub BeforeXmlImport(ByVal Map As XmlMap, ByVal Url As String, ByVal IsRefresh As Boolean, ByRef Cancel As Boolean)
	Sub AfterXmlImport(ByVal Map As XmlMap, ByVal IsRefresh As Boolean, ByVal Result As XlXmlImportResult)
	Sub BeforeXmlExport(ByVal Map As XmlMap, ByVal Url As String, ByRef Cancel As Boolean)
	Sub AfterXmlExport(ByVal Map As XmlMap, ByVal Url As String, ByVal Result As XlXmlExportResult)
	Sub RowsetComplete(ByVal Description As String, ByVal Sheet As String, ByVal Success As Boolean)
	Sub SheetPivotTableAfterValueChange(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal TargetRange As Range)
	Sub SheetPivotTableBeforeAllocateChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Sub SheetPivotTableBeforeCommitChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Sub SheetPivotTableBeforeDiscardChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long)
	Sub SheetPivotTableChangeSync(ByVal Sh As Object, ByVal Target As PivotTable)
	Sub AfterSave(ByVal Success As Boolean)
	Sub NewChart(ByVal Ch As Chart)
	Sub SheetLensGalleryRenderComplete(ByVal Sh As Object)
	Sub SheetTableUpdate(ByVal Sh As Object, ByVal Target As TableObject)
	Sub ModelChange(ByVal Changes As ModelChanges)
	Sub SheetBeforeDelete(ByVal Sh As Object)
	Sub BeforeRemoteChange()
	Sub AfterRemoteChange()
	Sub RemoteSheetChange(ByVal Sh As Object, ByVal Target As Range)
	Attribute RemoteSheetChange.VB_MemberFlags = "40"
	Sub RemoteNewSheet(ByVal Sh As Object)
	Attribute RemoteNewSheet.VB_MemberFlags = "40"
	Sub RemoteNewChart(ByVal Ch As Chart)
	Attribute RemoteNewChart.VB_MemberFlags = "40"
	Sub RemoteSheetBeforeDelete(ByVal Sh As Object)
	Attribute RemoteSheetBeforeDelete.VB_MemberFlags = "40"
	Sub RemoteSheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Attribute RemoteSheetPivotTableUpdate.VB_MemberFlags = "40"
	Sub RemoteSheetPivotTableChangeSync(ByVal Sh As Object, ByVal Target As PivotTable)
	Attribute RemoteSheetPivotTableChangeSync.VB_MemberFlags = "40"
End Class

Class MenuBars
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Name As Variant) As MenuBar
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As MenuBar
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As MenuBar
	Property Get [_NewEnum]() As Any
End Class

Class MenuBar
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Activate()
	Property Get BuiltIn() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Sub Delete()
	Property Get Index() As Long
	Property Get Menus() As Menus
	Sub Reset()
End Class

Class Menus
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Caption As String, Optional ByVal Before As Variant, Optional ByVal Restore As Variant) As Menu
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As Menu
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As Menu
	Property Get [_NewEnum]() As Any
End Class

Class Menu
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Sub Delete()
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Index() As Long
	Property Get MenuItems() As MenuItems
End Class

Class MenuItems
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Caption As String, Optional ByVal OnAction As Variant, Optional ByVal ShortcutKey As Variant, Optional ByVal Before As Variant, Optional ByVal Restore As Variant, Optional ByVal StatusBar As Variant, Optional ByVal HelpFile As Variant, Optional ByVal HelpContextID As Variant) As MenuItem
	Function AddMenu(ByVal Caption As String, Optional ByVal Before As Variant, Optional ByVal Restore As Variant) As Menu
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As Object
	Property Get [_NewEnum]() As Any
End Class

Class MenuItem
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Checked() As Boolean
	Property Let Checked(ByVal RHS As Boolean)
	Sub Delete()
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get HelpContextID() As Long
	Property Let HelpContextID(ByVal RHS As Long)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get Index() As Long
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Property Get StatusBar() As String
	Property Let StatusBar(ByVal RHS As String)
End Class

Class Charts
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant) As Chart
	Attribute Add.VB_MemberFlags = "40"
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Count() As Long
	Sub Delete()
	Sub [_Dummy7]()
	Attribute [_Dummy7].VB_MemberFlags = "41"
	Property Get Item(ByVal Index As Variant) As Object
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get [_NewEnum]() As Any
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub Select(Optional ByVal Replace As Variant)
	Property Get HPageBreaks() As HPageBreaks
	Property Get VPageBreaks() As VPageBreaks
	Property Get Visible() As Variant
	Property Let Visible(ByVal RHS As Variant)
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Function Add2(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant, Optional ByVal NewLayout As Variant) As Chart
End Class

Class DrawingObjects
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Sub [_Dummy28]()
	Attribute [_Dummy28].VB_MemberFlags = "41"
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Function AddItem(ByVal Text As Variant, Optional ByVal Index As Variant) As Variant
	Property Get ArrowHeadLength() As Variant
	Property Let ArrowHeadLength(ByVal RHS As Variant)
	Property Get ArrowHeadStyle() As Variant
	Property Let ArrowHeadStyle(ByVal RHS As Variant)
	Property Get ArrowHeadWidth() As Variant
	Property Let ArrowHeadWidth(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Border() As Border
	Property Get CancelButton() As Boolean
	Property Let CancelButton(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get DefaultButton() As Boolean
	Property Let DefaultButton(ByVal RHS As Boolean)
	Property Get DismissButton() As Boolean
	Property Let DismissButton(ByVal RHS As Boolean)
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get DisplayVerticalScrollBar() As Boolean
	Property Let DisplayVerticalScrollBar(ByVal RHS As Boolean)
	Property Get DropDownLines() As Long
	Property Let DropDownLines(ByVal RHS As Long)
	Property Get Font() As Font
	Sub [_Dummy47]()
	Attribute [_Dummy47].VB_MemberFlags = "41"
	Property Get HelpButton() As Boolean
	Property Let HelpButton(ByVal RHS As Boolean)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get InputType() As Long
	Property Let InputType(ByVal RHS As Long)
	Property Get Interior() As Interior
	Property Get LargeChange() As Long
	Property Let LargeChange(ByVal RHS As Long)
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Sub [_Dummy54]()
	Attribute [_Dummy54].VB_MemberFlags = "41"
	Function List(Optional ByVal Index As Variant) As Variant
	Sub [_Dummy56]()
	Attribute [_Dummy56].VB_MemberFlags = "41"
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Max() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Min(ByVal RHS As Long)
	Property Get MultiLine() As Boolean
	Property Let MultiLine(ByVal RHS As Boolean)
	Property Get MultiSelect() As Boolean
	Property Let MultiSelect(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Function RemoveAllItems() As Variant
	Function RemoveItem(ByVal Index As Long, Optional ByVal Count As Variant) As Variant
	Function Reshape(ByVal Vertex As Long, ByVal Insert As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant) As Variant
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Function Selected(Optional ByVal Index As Variant) As Variant
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get SmallChange() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Function Ungroup() As Object
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Function Vertices(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant) As Variant
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Object
	Function Group() As GroupObject
	Function LinkCombo(Optional ByVal Link As Variant) As Variant
	Function [_NewEnum]() As Any
End Class

Class PivotCache
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BackgroundQuery() As Boolean
	Property Let BackgroundQuery(ByVal RHS As Boolean)
	Property Get Connection() As Variant
	Property Let Connection(ByVal RHS As Variant)
	Property Get EnableRefresh() As Boolean
	Property Let EnableRefresh(ByVal RHS As Boolean)
	Property Get Index() As Long
	Property Get MemoryUsed() As Long
	Property Get OptimizeCache() As Boolean
	Property Let OptimizeCache(ByVal RHS As Boolean)
	Property Get RecordCount() As Long
	Sub Refresh()
	Property Get RefreshDate() As Date
	Property Get RefreshName() As String
	Property Get RefreshOnFileOpen() As Boolean
	Property Let RefreshOnFileOpen(ByVal RHS As Boolean)
	Property Get Sql() As Variant
	Property Let Sql(ByVal RHS As Variant)
	Attribute Sql.VB_MemberFlags = "40"
	Property Get SavePassword() As Boolean
	Property Let SavePassword(ByVal RHS As Boolean)
	Property Get SourceData() As Variant
	Property Let SourceData(ByVal RHS As Variant)
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
	Property Get QueryType() As XlQueryType
	Property Get MaintainConnection() As Boolean
	Property Let MaintainConnection(ByVal RHS As Boolean)
	Property Get RefreshPeriod() As Long
	Property Let RefreshPeriod(ByVal RHS As Long)
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Sub ResetTimer()
	Property Get LocalConnection() As Variant
	Property Let LocalConnection(ByVal RHS As Variant)
	Function CreatePivotTable(ByVal TableDestination As Variant, Optional ByVal TableName As Variant, Optional ByVal ReadData As Variant, Optional ByVal DefaultVersion As Variant) As PivotTable
	Property Get UseLocalConnection() As Boolean
	Property Let UseLocalConnection(ByVal RHS As Boolean)
	Property Get ADOConnection() As Object
	Property Get IsConnected() As Boolean
	Sub MakeConnection()
	Property Get OLAP() As Boolean
	Property Get SourceType() As XlPivotTableSourceType
	Property Get MissingItemsLimit() As XlPivotTableMissingItems
	Property Let MissingItemsLimit(ByVal RHS As XlPivotTableMissingItems)
	Property Get SourceConnectionFile() As String
	Property Let SourceConnectionFile(ByVal RHS As String)
	Property Get SourceDataFile() As String
	Property Get RobustConnect() As XlRobustConnect
	Property Let RobustConnect(ByVal RHS As XlRobustConnect)
	Sub SaveAsODC(ByVal ODCFileName As String, Optional ByVal Description As Variant, Optional ByVal Keywords As Variant)
	Property Get WorkbookConnection() As WorkbookConnection
	Property Get Version() As XlPivotTableVersionList
	Property Get UpgradeOnRefresh() As Boolean
	Property Let UpgradeOnRefresh(ByVal RHS As Boolean)
	Function CreatePivotChart(ByVal ChartDestination As Variant, Optional ByVal XlChartType As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Shape
End Class

Class PivotCaches
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As PivotCache
	Property Get [_Default](ByVal Index As Variant) As PivotCache
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Function Add(ByVal SourceType As XlPivotTableSourceType, Optional ByVal SourceData As Variant) As PivotCache
	Attribute Add.VB_MemberFlags = "40"
	Function Create(ByVal SourceType As XlPivotTableSourceType, Optional ByVal SourceData As Variant, Optional ByVal Version As Variant) As PivotCache
End Class

Class PivotFormula
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Delete()
	Property Get [_Default]() As String
	Property Let [_Default](ByVal RHS As String)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Property Get Index() As Long
	Property Let Index(ByVal RHS As Long)
	Property Get StandardFormula() As String
	Property Let StandardFormula(ByVal RHS As String)
End Class

Class PivotFormulas
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function [_Add](ByVal Formula As String) As PivotFormula
	Attribute [_Add].VB_MemberFlags = "40"
	Function Item(ByVal Index As Variant) As PivotFormula
	Property Get [_Default](ByVal Index As Variant) As PivotFormula
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Function Add(ByVal Formula As String, Optional ByVal UseStandardFormula As Variant) As PivotFormula
End Class

Class PivotTable
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function AddFields(Optional ByVal RowFields As Variant, Optional ByVal ColumnFields As Variant, Optional ByVal PageFields As Variant, Optional ByVal AddToTable As Variant) As Variant
	Property Get ColumnFields(Optional ByVal Index As Variant) As Object
	Property Get ColumnGrand() As Boolean
	Property Let ColumnGrand(ByVal RHS As Boolean)
	Property Get ColumnRange() As Range
	Function ShowPages(Optional ByVal PageField As Variant) As Variant
	Property Get DataBodyRange() As Range
	Property Get DataFields(Optional ByVal Index As Variant) As Object
	Property Get DataLabelRange() As Range
	Property Get [_Default]() As String
	Property Let [_Default](ByVal RHS As String)
	Attribute [_Default].VB_UserMemId = 0
	Property Get HasAutoFormat() As Boolean
	Property Let HasAutoFormat(ByVal RHS As Boolean)
	Property Get HiddenFields(Optional ByVal Index As Variant) As Object
	Property Get InnerDetail() As String
	Property Let InnerDetail(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get PageFields(Optional ByVal Index As Variant) As Object
	Property Get PageRange() As Range
	Property Get PageRangeCells() As Range
	Function PivotFields(Optional ByVal Index As Variant) As Object
	Property Get RefreshDate() As Date
	Property Get RefreshName() As String
	Function RefreshTable() As Boolean
	Property Get RowFields(Optional ByVal Index As Variant) As Object
	Property Get RowGrand() As Boolean
	Property Let RowGrand(ByVal RHS As Boolean)
	Property Get RowRange() As Range
	Property Get SaveData() As Boolean
	Property Let SaveData(ByVal RHS As Boolean)
	Property Get SourceData() As Variant
	Property Let SourceData(ByVal RHS As Variant)
	Property Get TableRange1() As Range
	Property Get TableRange2() As Range
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Property Get VisibleFields(Optional ByVal Index As Variant) As Object
	Property Get CacheIndex() As Long
	Property Let CacheIndex(ByVal RHS As Long)
	Function CalculatedFields() As CalculatedFields
	Property Get DisplayErrorString() As Boolean
	Property Let DisplayErrorString(ByVal RHS As Boolean)
	Property Get DisplayNullString() As Boolean
	Property Let DisplayNullString(ByVal RHS As Boolean)
	Property Get EnableDrilldown() As Boolean
	Property Let EnableDrilldown(ByVal RHS As Boolean)
	Property Get EnableFieldDialog() As Boolean
	Property Let EnableFieldDialog(ByVal RHS As Boolean)
	Property Get EnableWizard() As Boolean
	Property Let EnableWizard(ByVal RHS As Boolean)
	Property Get ErrorString() As String
	Property Let ErrorString(ByVal RHS As String)
	Function GetData(ByVal Name As String) As Double
	Sub ListFormulas()
	Property Get ManualUpdate() As Boolean
	Property Let ManualUpdate(ByVal RHS As Boolean)
	Property Get MergeLabels() As Boolean
	Property Let MergeLabels(ByVal RHS As Boolean)
	Property Get NullString() As String
	Property Let NullString(ByVal RHS As String)
	Function PivotCache() As PivotCache
	Property Get PivotFormulas() As PivotFormulas
	Sub PivotTableWizard(Optional ByVal SourceType As Variant, Optional ByVal SourceData As Variant, Optional ByVal TableDestination As Variant, Optional ByVal TableName As Variant, Optional ByVal RowGrand As Variant, Optional ByVal ColumnGrand As Variant, Optional ByVal SaveData As Variant, Optional ByVal HasAutoFormat As Variant, Optional ByVal AutoPage As Variant, Optional ByVal Reserved As Variant, Optional ByVal BackgroundQuery As Variant, Optional ByVal OptimizeCache As Variant, Optional ByVal PageFieldOrder As Variant, Optional ByVal PageFieldWrapCount As Variant, Optional ByVal ReadData As Variant, Optional ByVal Connection As Variant)
	Property Get SubtotalHiddenPageItems() As Boolean
	Property Let SubtotalHiddenPageItems(ByVal RHS As Boolean)
	Property Get PageFieldOrder() As Long
	Property Let PageFieldOrder(ByVal RHS As Long)
	Property Get PageFieldStyle() As String
	Property Let PageFieldStyle(ByVal RHS As String)
	Property Get PageFieldWrapCount() As Long
	Property Let PageFieldWrapCount(ByVal RHS As Long)
	Property Get PreserveFormatting() As Boolean
	Property Let PreserveFormatting(ByVal RHS As Boolean)
	Sub [_PivotSelect](ByVal Name As String, Optional ByVal Mode As XlPTSelectionMode)
	Attribute [_PivotSelect].VB_MemberFlags = "40"
	Property Get PivotSelection() As String
	Property Let PivotSelection(ByVal RHS As String)
	Property Get SelectionMode() As XlPTSelectionMode
	Property Let SelectionMode(ByVal RHS As XlPTSelectionMode)
	Property Get TableStyle() As String
	Property Let TableStyle(ByVal RHS As String)
	Attribute TableStyle.VB_MemberFlags = "40"
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Sub Update()
	Property Get VacatedStyle() As String
	Property Let VacatedStyle(ByVal RHS As String)
	Sub Format(ByVal Format As XlPivotFormatType)
	Attribute Format.VB_MemberFlags = "40"
	Property Get PrintTitles() As Boolean
	Property Let PrintTitles(ByVal RHS As Boolean)
	Property Get CubeFields() As CubeFields
	Property Get GrandTotalName() As String
	Property Let GrandTotalName(ByVal RHS As String)
	Property Get SmallGrid() As Boolean
	Property Let SmallGrid(ByVal RHS As Boolean)
	Property Get RepeatItemsOnEachPrintedPage() As Boolean
	Property Let RepeatItemsOnEachPrintedPage(ByVal RHS As Boolean)
	Property Get TotalsAnnotation() As Boolean
	Property Let TotalsAnnotation(ByVal RHS As Boolean)
	Sub PivotSelect(ByVal Name As String, Optional ByVal Mode As XlPTSelectionMode, Optional ByVal UseStandardName As Variant)
	Property Get PivotSelectionStandard() As String
	Property Let PivotSelectionStandard(ByVal RHS As String)
	Function GetPivotData(Optional ByVal DataField As Variant, Optional ByVal Field1 As Variant, Optional ByVal Item1 As Variant, Optional ByVal Field2 As Variant, Optional ByVal Item2 As Variant, Optional ByVal Field3 As Variant, Optional ByVal Item3 As Variant, Optional ByVal Field4 As Variant, Optional ByVal Item4 As Variant, Optional ByVal Field5 As Variant, Optional ByVal Item5 As Variant, Optional ByVal Field6 As Variant, Optional ByVal Item6 As Variant, Optional ByVal Field7 As Variant, Optional ByVal Item7 As Variant, Optional ByVal Field8 As Variant, Optional ByVal Item8 As Variant, Optional ByVal Field9 As Variant, Optional ByVal Item9 As Variant, Optional ByVal Field10 As Variant, Optional ByVal Item10 As Variant, Optional ByVal Field11 As Variant, Optional ByVal Item11 As Variant, Optional ByVal Field12 As Variant, Optional ByVal Item12 As Variant, Optional ByVal Field13 As Variant, Optional ByVal Item13 As Variant, Optional ByVal Field14 As Variant, Optional ByVal Item14 As Variant) As Range
	Property Get DataPivotField() As PivotField
	Property Get EnableDataValueEditing() As Boolean
	Property Let EnableDataValueEditing(ByVal RHS As Boolean)
	Function AddDataField(ByVal Field As Object, Optional ByVal Caption As Variant, Optional ByVal Function As Variant) As PivotField
	Property Get MDX() As String
	Property Get ViewCalculatedMembers() As Boolean
	Property Let ViewCalculatedMembers(ByVal RHS As Boolean)
	Property Get CalculatedMembers() As CalculatedMembers
	Property Get DisplayImmediateItems() As Boolean
	Property Let DisplayImmediateItems(ByVal RHS As Boolean)
	Function Dummy15(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Attribute Dummy15.VB_MemberFlags = "40"
	Property Get EnableFieldList() As Boolean
	Property Let EnableFieldList(ByVal RHS As Boolean)
	Property Get VisualTotals() As Boolean
	Property Let VisualTotals(ByVal RHS As Boolean)
	Property Get ShowPageMultipleItemLabel() As Boolean
	Property Let ShowPageMultipleItemLabel(ByVal RHS As Boolean)
	Property Get Version() As XlPivotTableVersionList
	Function CreateCubeFile(ByVal File As String, Optional ByVal Measures As Variant, Optional ByVal Levels As Variant, Optional ByVal Members As Variant, Optional ByVal Properties As Variant) As String
	Property Get DisplayEmptyRow() As Boolean
	Property Let DisplayEmptyRow(ByVal RHS As Boolean)
	Property Get DisplayEmptyColumn() As Boolean
	Property Let DisplayEmptyColumn(ByVal RHS As Boolean)
	Property Get ShowCellBackgroundFromOLAP() As Boolean
	Property Let ShowCellBackgroundFromOLAP(ByVal RHS As Boolean)
	Attribute ShowCellBackgroundFromOLAP.VB_MemberFlags = "40"
	Property Get PivotColumnAxis() As PivotAxis
	Property Get PivotRowAxis() As PivotAxis
	Property Get ShowDrillIndicators() As Boolean
	Property Let ShowDrillIndicators(ByVal RHS As Boolean)
	Property Get PrintDrillIndicators() As Boolean
	Property Let PrintDrillIndicators(ByVal RHS As Boolean)
	Property Get DisplayMemberPropertyTooltips() As Boolean
	Property Let DisplayMemberPropertyTooltips(ByVal RHS As Boolean)
	Property Get DisplayContextTooltips() As Boolean
	Property Let DisplayContextTooltips(ByVal RHS As Boolean)
	Sub ClearTable()
	Property Get CompactRowIndent() As Long
	Property Let CompactRowIndent(ByVal RHS As Long)
	Property Get LayoutRowDefault() As XlLayoutRowType
	Property Let LayoutRowDefault(ByVal RHS As XlLayoutRowType)
	Property Get DisplayFieldCaptions() As Boolean
	Property Let DisplayFieldCaptions(ByVal RHS As Boolean)
	Sub RowAxisLayout(ByVal RowLayout As XlLayoutRowType)
	Sub SubtotalLocation(ByVal Location As XlSubtototalLocationType)
	Property Get ActiveFilters() As PivotFilters
	Property Get InGridDropZones() As Boolean
	Property Let InGridDropZones(ByVal RHS As Boolean)
	Sub ClearAllFilters()
	Property Get TableStyle2() As Variant
	Property Let TableStyle2(ByVal RHS As Variant)
	Property Get ShowTableStyleLastColumn() As Boolean
	Property Let ShowTableStyleLastColumn(ByVal RHS As Boolean)
	Property Get ShowTableStyleRowStripes() As Boolean
	Property Let ShowTableStyleRowStripes(ByVal RHS As Boolean)
	Property Get ShowTableStyleColumnStripes() As Boolean
	Property Let ShowTableStyleColumnStripes(ByVal RHS As Boolean)
	Property Get ShowTableStyleRowHeaders() As Boolean
	Property Let ShowTableStyleRowHeaders(ByVal RHS As Boolean)
	Property Get ShowTableStyleColumnHeaders() As Boolean
	Property Let ShowTableStyleColumnHeaders(ByVal RHS As Boolean)
	Sub ConvertToFormulas(ByVal ConvertFilters As Boolean)
	Property Get AllowMultipleFilters() As Boolean
	Property Let AllowMultipleFilters(ByVal RHS As Boolean)
	Property Get CompactLayoutRowHeader() As String
	Property Let CompactLayoutRowHeader(ByVal RHS As String)
	Property Get CompactLayoutColumnHeader() As String
	Property Let CompactLayoutColumnHeader(ByVal RHS As String)
	Property Get FieldListSortAscending() As Boolean
	Property Let FieldListSortAscending(ByVal RHS As Boolean)
	Property Get SortUsingCustomLists() As Boolean
	Property Let SortUsingCustomLists(ByVal RHS As Boolean)
	Sub ChangeConnection(ByVal conn As WorkbookConnection)
	Sub ChangePivotCache(ByVal PivotCache As Variant)
	Property Get Location() As String
	Property Let Location(ByVal RHS As String)
	Property Get EnableWriteback() As Boolean
	Property Let EnableWriteback(ByVal RHS As Boolean)
	Property Get Allocation() As XlAllocation
	Property Let Allocation(ByVal RHS As XlAllocation)
	Property Get AllocationValue() As XlAllocationValue
	Property Let AllocationValue(ByVal RHS As XlAllocationValue)
	Property Get AllocationMethod() As XlAllocationMethod
	Property Let AllocationMethod(ByVal RHS As XlAllocationMethod)
	Property Get AllocationWeightExpression() As String
	Property Let AllocationWeightExpression(ByVal RHS As String)
	Sub AllocateChanges()
	Sub CommitChanges()
	Sub DiscardChanges()
	Sub RefreshDataSourceValues()
	Sub RepeatAllLabels(ByVal Repeat As XlPivotFieldRepeatLabels)
	Property Get ChangeList() As PivotTableChangeList
	Property Get Slicers() As Slicers
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get Summary() As String
	Property Let Summary(ByVal RHS As String)
	Property Get VisualTotalsForSets() As Boolean
	Property Let VisualTotalsForSets(ByVal RHS As Boolean)
	Property Get ShowValuesRow() As Boolean
	Property Let ShowValuesRow(ByVal RHS As Boolean)
	Property Get CalculatedMembersInFilters() As Boolean
	Property Let CalculatedMembersInFilters(ByVal RHS As Boolean)
	Function PivotValueCell(Optional ByVal rowline As Variant, Optional ByVal columnline As Variant) As PivotValueCell
	Property Get Hidden() As Boolean
	Property Get PivotChart() As Shape
	Sub DrillDown(ByVal PivotItem As PivotItem, Optional ByVal PivotLine As Variant)
	Sub DrillUp(ByVal PivotItem As PivotItem, Optional ByVal PivotLine As Variant, Optional ByVal LevelUniqueName As Variant)
	Sub DrillTo(ByVal PivotItem As PivotItem, ByVal CubeField As CubeField, Optional ByVal PivotLine As Variant)
	Function Dummy2(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Attribute Dummy2.VB_MemberFlags = "40"
	Sub ApplyLayout()
	Property Get AutoRefresh() As Boolean
	Property Let AutoRefresh(ByVal RHS As Boolean)
	Property Get Dummy16() As String
	Property Let Dummy16(ByVal RHS As String)
	Attribute Dummy16.VB_MemberFlags = "40"
End Class

Class PivotTables
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As PivotTable
	Function [_NewEnum]() As Any
	Function Add(ByVal PivotCache As PivotCache, ByVal TableDestination As Variant, Optional ByVal TableName As Variant, Optional ByVal ReadData As Variant, Optional ByVal DefaultVersion As Variant) As PivotTable
End Class

Class PivotField
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Calculation() As XlPivotFieldCalculation
	Property Let Calculation(ByVal RHS As XlPivotFieldCalculation)
	Property Get ChildField() As PivotField
	Property Get ChildItems(Optional ByVal Index As Variant) As Variant
	Property Get CurrentPage() As Variant
	Property Let CurrentPage(ByVal RHS As Variant)
	Property Get DataRange() As Range
	Property Get DataType() As XlPivotFieldDataType
	Property Get [_Default]() As String
	Property Let [_Default](ByVal RHS As String)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Function() As XlConsolidationFunction
	Property Let Function(ByVal RHS As XlConsolidationFunction)
	Property Get GroupLevel() As Variant
	Property Get HiddenItems(Optional ByVal Index As Variant) As Variant
	Property Get LabelRange() As Range
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get NumberFormat() As String
	Property Let NumberFormat(ByVal RHS As String)
	Property Get Orientation() As XlPivotFieldOrientation
	Property Let Orientation(ByVal RHS As XlPivotFieldOrientation)
	Property Get ShowAllItems() As Boolean
	Property Let ShowAllItems(ByVal RHS As Boolean)
	Property Get ParentField() As PivotField
	Property Get ParentItems(Optional ByVal Index As Variant) As Variant
	Function PivotItems(Optional ByVal Index As Variant) As Variant
	Property Get Position() As Variant
	Property Let Position(ByVal RHS As Variant)
	Property Get SourceName() As String
	Property Get Subtotals(Optional ByVal Index As Variant) As Variant
	Property Let Subtotals(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get BaseField() As Variant
	Property Let BaseField(ByVal RHS As Variant)
	Property Get BaseItem() As Variant
	Property Let BaseItem(ByVal RHS As Variant)
	Property Get TotalLevels() As Variant
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Property Get VisibleItems(Optional ByVal Index As Variant) As Variant
	Function CalculatedItems() As CalculatedItems
	Sub Delete()
	Property Get DragToColumn() As Boolean
	Property Let DragToColumn(ByVal RHS As Boolean)
	Property Get DragToHide() As Boolean
	Property Let DragToHide(ByVal RHS As Boolean)
	Property Get DragToPage() As Boolean
	Property Let DragToPage(ByVal RHS As Boolean)
	Property Get DragToRow() As Boolean
	Property Let DragToRow(ByVal RHS As Boolean)
	Property Get DragToData() As Boolean
	Property Let DragToData(ByVal RHS As Boolean)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get IsCalculated() As Boolean
	Property Get MemoryUsed() As Long
	Property Get ServerBased() As Boolean
	Property Let ServerBased(ByVal RHS As Boolean)
	Sub [_AutoSort](ByVal Order As Long, ByVal Field As String)
	Attribute [_AutoSort].VB_MemberFlags = "40"
	Sub AutoShow(ByVal Type As Long, ByVal Range As Long, ByVal Count As Long, ByVal Field As String)
	Property Get AutoSortOrder() As Long
	Property Get AutoSortField() As String
	Property Get AutoShowType() As Long
	Property Get AutoShowRange() As Long
	Property Get AutoShowCount() As Long
	Property Get AutoShowField() As String
	Property Get LayoutBlankLine() As Boolean
	Property Let LayoutBlankLine(ByVal RHS As Boolean)
	Property Get LayoutSubtotalLocation() As XlSubtototalLocationType
	Property Let LayoutSubtotalLocation(ByVal RHS As XlSubtototalLocationType)
	Property Get LayoutPageBreak() As Boolean
	Property Let LayoutPageBreak(ByVal RHS As Boolean)
	Property Get LayoutForm() As XlLayoutFormType
	Property Let LayoutForm(ByVal RHS As XlLayoutFormType)
	Property Get SubtotalName() As String
	Property Let SubtotalName(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get DrilledDown() As Boolean
	Property Let DrilledDown(ByVal RHS As Boolean)
	Property Get CubeField() As CubeField
	Property Get CurrentPageName() As String
	Property Let CurrentPageName(ByVal RHS As String)
	Property Get StandardFormula() As String
	Property Let StandardFormula(ByVal RHS As String)
	Property Get HiddenItemsList() As Variant
	Property Let HiddenItemsList(ByVal RHS As Variant)
	Property Get DatabaseSort() As Boolean
	Property Let DatabaseSort(ByVal RHS As Boolean)
	Property Get IsMemberProperty() As Boolean
	Property Get PropertyParentField() As PivotField
	Property Get PropertyOrder() As Long
	Property Let PropertyOrder(ByVal RHS As Long)
	Property Get EnableItemSelection() As Boolean
	Property Let EnableItemSelection(ByVal RHS As Boolean)
	Property Get CurrentPageList() As Variant
	Property Let CurrentPageList(ByVal RHS As Variant)
	Sub AddPageItem(ByVal Item As String, Optional ByVal ClearList As Variant)
	Property Get Hidden() As Boolean
	Property Let Hidden(ByVal RHS As Boolean)
	Sub DrillTo(ByVal Field As String)
	Property Get UseMemberPropertyAsCaption() As Boolean
	Property Let UseMemberPropertyAsCaption(ByVal RHS As Boolean)
	Property Get MemberPropertyCaption() As String
	Property Let MemberPropertyCaption(ByVal RHS As String)
	Property Get DisplayAsTooltip() As Boolean
	Property Let DisplayAsTooltip(ByVal RHS As Boolean)
	Property Get DisplayInReport() As Boolean
	Property Let DisplayInReport(ByVal RHS As Boolean)
	Property Get DisplayAsCaption() As Boolean
	Property Get LayoutCompactRow() As Boolean
	Property Let LayoutCompactRow(ByVal RHS As Boolean)
	Property Get IncludeNewItemsInFilter() As Boolean
	Property Let IncludeNewItemsInFilter(ByVal RHS As Boolean)
	Property Get VisibleItemsList() As Variant
	Property Let VisibleItemsList(ByVal RHS As Variant)
	Property Get PivotFilters() As PivotFilters
	Property Get AutoSortPivotLine() As PivotLine
	Property Get AutoSortCustomSubtotal() As Long
	Property Get ShowingInAxis() As Boolean
	Property Get EnableMultiplePageItems() As Boolean
	Property Let EnableMultiplePageItems(ByVal RHS As Boolean)
	Property Get AllItemsVisible() As Boolean
	Sub ClearManualFilter()
	Sub ClearAllFilters()
	Sub ClearValueFilters()
	Sub ClearLabelFilters()
	Sub AutoSort(ByVal Order As Long, ByVal Field As String, Optional ByVal PivotLine As Variant, Optional ByVal CustomSubtotal As Variant)
	Property Get SourceCaption() As String
	Property Get ShowDetail() As Boolean
	Property Let ShowDetail(ByVal RHS As Boolean)
	Property Get RepeatLabels() As Boolean
	Property Let RepeatLabels(ByVal RHS As Boolean)
	Sub AutoGroup()
End Class

Class PivotFields
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As PivotTable
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class CalculatedFields
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function [_Add](ByVal Name As String, ByVal Formula As String) As PivotField
	Attribute [_Add].VB_MemberFlags = "40"
	Function Item(ByVal Index As Variant) As PivotField
	Property Get [_Default](ByVal Field As Variant) As PivotField
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Function Add(ByVal Name As String, ByVal Formula As String, Optional ByVal UseStandardFormula As Variant) As PivotField
End Class

Class PivotItem
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As PivotField
	Property Get ChildItems(Optional ByVal Index As Variant) As Variant
	Property Get DataRange() As Range
	Property Get [_Default]() As String
	Property Let [_Default](ByVal RHS As String)
	Attribute [_Default].VB_UserMemId = 0
	Property Get LabelRange() As Range
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get ParentItem() As PivotItem
	Property Get ParentShowDetail() As Boolean
	Property Get Position() As Long
	Property Let Position(ByVal RHS As Long)
	Property Get ShowDetail() As Boolean
	Property Let ShowDetail(ByVal RHS As Boolean)
	Property Get SourceName() As Variant
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Sub Delete()
	Property Get IsCalculated() As Boolean
	Property Get RecordCount() As Long
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get DrilledDown() As Boolean
	Property Let DrilledDown(ByVal RHS As Boolean)
	Property Get StandardFormula() As String
	Property Let StandardFormula(ByVal RHS As String)
	Property Get SourceNameStandard() As String
	Sub DrillTo(ByVal Field As String)
End Class

Class PivotItems
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As PivotField
	Sub Add(ByVal Name As String)
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class CalculatedItems
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function [_Add](ByVal Name As String, ByVal Formula As String) As PivotItem
	Attribute [_Add].VB_MemberFlags = "40"
	Function Item(ByVal Index As Variant) As PivotItem
	Property Get [_Default](ByVal Field As Variant) As PivotItem
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Function Add(ByVal Name As String, ByVal Formula As String, Optional ByVal UseStandardFormula As Variant) As PivotItem
End Class

Class Characters
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Count() As Long
	Function Delete() As Variant
	Property Get Font() As Font
	Function Insert(ByVal String As String) As Variant
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get PhoneticCharacters() As String
	Property Let PhoneticCharacters(ByVal RHS As String)
End Class

Class Dialogs
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As XlBuiltInDialog) As Dialog
	Property Get [_Default](ByVal Index As XlBuiltInDialog) As Dialog
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class Dialog
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Show(Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Boolean
End Class

Class SoundNote
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Delete() As Variant
	Function Import(ByVal Filename As String) As Variant
	Function Play() As Variant
	Function Record() As Variant
End Class

Class Button
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get CancelButton() As Boolean
	Property Let CancelButton(ByVal RHS As Boolean)
	Property Get DefaultButton() As Boolean
	Property Let DefaultButton(ByVal RHS As Boolean)
	Property Get DismissButton() As Boolean
	Property Let DismissButton(ByVal RHS As Boolean)
	Property Get HelpButton() As Boolean
	Property Let HelpButton(ByVal RHS As Boolean)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
End Class

Class Buttons
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get CancelButton() As Boolean
	Property Let CancelButton(ByVal RHS As Boolean)
	Property Get DefaultButton() As Boolean
	Property Let DefaultButton(ByVal RHS As Boolean)
	Property Get DismissButton() As Boolean
	Property Let DismissButton(ByVal RHS As Boolean)
	Property Get HelpButton() As Boolean
	Property Let HelpButton(ByVal RHS As Boolean)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As Button
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class CheckBox
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get Border() As Border
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get Interior() As Interior
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
End Class

Class CheckBoxes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get Border() As Border
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get Interior() As Interior
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As CheckBox
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class OptionButton
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get Border() As Border
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get Interior() As Interior
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Property Get GroupBox() As GroupBox
End Class

Class OptionButtons
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get Border() As Border
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get Interior() As Interior
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Property Get GroupBox() As GroupBox
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As OptionButton
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class EditBox
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get DisplayVerticalScrollBar() As Boolean
	Property Let DisplayVerticalScrollBar(ByVal RHS As Boolean)
	Property Get InputType() As Long
	Property Let InputType(ByVal RHS As Long)
	Property Get LinkedObject() As String
	Property Get MultiLine() As Boolean
	Property Let MultiLine(ByVal RHS As Boolean)
	Property Get PasswordEdit() As Boolean
	Property Let PasswordEdit(ByVal RHS As Boolean)
End Class

Class EditBoxes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get DisplayVerticalScrollBar() As Boolean
	Property Let DisplayVerticalScrollBar(ByVal RHS As Boolean)
	Property Get InputType() As Long
	Property Let InputType(ByVal RHS As Long)
	Sub [_Dummy34]()
	Attribute [_Dummy34].VB_MemberFlags = "41"
	Property Get MultiLine() As Boolean
	Property Let MultiLine(ByVal RHS As Boolean)
	Property Get PasswordEdit() As Boolean
	Property Let PasswordEdit(ByVal RHS As Boolean)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As EditBox
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Variant
	Function [_NewEnum]() As Any
End Class

Class ScrollBar
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get Max() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Min(ByVal RHS As Long)
	Property Get SmallChange() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Property Get LargeChange() As Long
	Property Let LargeChange(ByVal RHS As Long)
End Class

Class ScrollBars
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get Max() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Min(ByVal RHS As Long)
	Property Get SmallChange() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Property Get LargeChange() As Long
	Property Let LargeChange(ByVal RHS As Long)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As ScrollBar
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class ListBox
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Function AddItem(ByVal Text As Variant, Optional ByVal Index As Variant) As Variant
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get LinkedObject() As Variant
	Property Get List(Optional ByVal Index As Variant) As Variant
	Property Let List(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get ListCount() As Long
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Property Get MultiSelect() As Long
	Property Let MultiSelect(ByVal RHS As Long)
	Function RemoveAllItems() As Variant
	Function RemoveItem(ByVal Index As Long, Optional ByVal Count As Variant) As Variant
	Property Get Selected(Optional ByVal Index As Variant) As Variant
	Property Let Selected(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
End Class

Class ListBoxes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Function AddItem(ByVal Text As Variant, Optional ByVal Index As Variant) As Variant
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Sub [_Dummy31]()
	Attribute [_Dummy31].VB_MemberFlags = "41"
	Property Get List(Optional ByVal Index As Variant) As Variant
	Property Let List(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Sub [_Dummy33]()
	Attribute [_Dummy33].VB_MemberFlags = "41"
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Property Get MultiSelect() As Long
	Property Let MultiSelect(ByVal RHS As Long)
	Function RemoveAllItems() As Variant
	Function RemoveItem(ByVal Index As Long, Optional ByVal Count As Variant) As Variant
	Property Get Selected(Optional ByVal Index As Variant) As Variant
	Property Let Selected(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As ListBox
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class GroupBox
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
End Class

Class GroupBoxes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As GroupBox
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class DropDown
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Function AddItem(ByVal Text As Variant, Optional ByVal Index As Variant) As Variant
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get LinkedObject() As Variant
	Property Get List(Optional ByVal Index As Variant) As Variant
	Property Let List(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get ListCount() As Long
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Sub [_Dummy36]()
	Attribute [_Dummy36].VB_MemberFlags = "41"
	Function RemoveAllItems() As Variant
	Function RemoveItem(ByVal Index As Long, Optional ByVal Count As Variant) As Variant
	Property Get Selected(Optional ByVal Index As Variant) As Variant
	Property Let Selected(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get DropDownLines() As Long
	Property Let DropDownLines(ByVal RHS As Long)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
End Class

Class DropDowns
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Function AddItem(ByVal Text As Variant, Optional ByVal Index As Variant) As Variant
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Sub [_Dummy31]()
	Attribute [_Dummy31].VB_MemberFlags = "41"
	Property Get List(Optional ByVal Index As Variant) As Variant
	Property Let List(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Sub [_Dummy33]()
	Attribute [_Dummy33].VB_MemberFlags = "41"
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Sub [_Dummy36]()
	Attribute [_Dummy36].VB_MemberFlags = "41"
	Function RemoveAllItems() As Variant
	Function RemoveItem(ByVal Index As Long, Optional ByVal Count As Variant) As Variant
	Property Get Selected(Optional ByVal Index As Variant) As Variant
	Property Let Selected(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get DropDownLines() As Long
	Property Let DropDownLines(ByVal RHS As Long)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double, Optional ByVal Editable As Variant) As DropDown
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class Spinner
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get Max() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Min(ByVal RHS As Long)
	Property Get SmallChange() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
End Class

Class Spinners
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Display3DShading() As Boolean
	Property Let Display3DShading(ByVal RHS As Boolean)
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get Max() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Min(ByVal RHS As Long)
	Property Get SmallChange() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As Spinner
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class DialogFrame
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Sub [_Dummy4]()
	Attribute [_Dummy4].VB_MemberFlags = "41"
	Sub [_Dummy5]()
	Attribute [_Dummy5].VB_MemberFlags = "41"
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Sub [_Dummy7]()
	Attribute [_Dummy7].VB_MemberFlags = "41"
	Sub [_Dummy8]()
	Attribute [_Dummy8].VB_MemberFlags = "41"
	Sub [_Dummy9]()
	Attribute [_Dummy9].VB_MemberFlags = "41"
	Sub [_Dummy10]()
	Attribute [_Dummy10].VB_MemberFlags = "41"
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Sub [_Dummy17]()
	Attribute [_Dummy17].VB_MemberFlags = "41"
	Sub [_Dummy18]()
	Attribute [_Dummy18].VB_MemberFlags = "41"
	Function Select(Optional ByVal Replace As Variant) As Variant
	Sub [_Dummy20]()
	Attribute [_Dummy20].VB_MemberFlags = "41"
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Sub [_Dummy23]()
	Attribute [_Dummy23].VB_MemberFlags = "41"
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Sub [_Dummy25]()
	Attribute [_Dummy25].VB_MemberFlags = "41"
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
End Class

Class Label
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Sub [_Dummy33]()
	Attribute [_Dummy33].VB_MemberFlags = "41"
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
End Class

Class Labels
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Accelerator() As Variant
	Property Let Accelerator(ByVal RHS As Variant)
	Sub [_Dummy33]()
	Attribute [_Dummy33].VB_MemberFlags = "41"
	Property Get PhoneticAccelerator() As Variant
	Property Let PhoneticAccelerator(ByVal RHS As Variant)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As Label
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class Panes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As Pane
	Property Get [_Default](ByVal Index As Long) As Pane
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Pane
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Activate() As Boolean
	Property Get Index() As Long
	Function LargeScroll(Optional ByVal Down As Variant, Optional ByVal Up As Variant, Optional ByVal ToRight As Variant, Optional ByVal ToLeft As Variant) As Variant
	Property Get ScrollColumn() As Long
	Property Let ScrollColumn(ByVal RHS As Long)
	Property Get ScrollRow() As Long
	Property Let ScrollRow(ByVal RHS As Long)
	Function SmallScroll(Optional ByVal Down As Variant, Optional ByVal Up As Variant, Optional ByVal ToRight As Variant, Optional ByVal ToLeft As Variant) As Variant
	Property Get VisibleRange() As Range
	Sub ScrollIntoView(ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal Start As Variant)
	Function PointsToScreenPixelsX(ByVal Points As Long) As Long
	Function PointsToScreenPixelsY(ByVal Points As Long) As Long
End Class

Class Scenarios
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Name As String, ByVal ChangingCells As Variant, Optional ByVal Values As Variant, Optional ByVal Comment As Variant, Optional ByVal Locked As Variant, Optional ByVal Hidden As Variant) As Scenario
	Property Get Count() As Long
	Function CreateSummary(Optional ByVal ReportType As XlSummaryReportType, Optional ByVal ResultCells As Variant) As Variant
	Function Item(ByVal Index As Variant) As Scenario
	Function Merge(ByVal Source As Variant) As Variant
	Function [_NewEnum]() As Any
End Class

Class Scenario
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function ChangeScenario(ByVal ChangingCells As Variant, Optional ByVal Values As Variant) As Variant
	Property Get ChangingCells() As Range
	Property Get Comment() As String
	Property Let Comment(ByVal RHS As String)
	Function Delete() As Variant
	Property Get Hidden() As Boolean
	Property Let Hidden(ByVal RHS As Boolean)
	Property Get Index() As Long
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Function Show() As Variant
	Property Get Values(Optional ByVal Index As Variant) As Variant
End Class

Class GroupObject
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Sub [_Dummy27]()
	Attribute [_Dummy27].VB_MemberFlags = "41"
	Sub [_Dummy28]()
	Attribute [_Dummy28].VB_MemberFlags = "41"
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Sub [_Dummy30]()
	Attribute [_Dummy30].VB_MemberFlags = "41"
	Property Get ArrowHeadLength() As Variant
	Property Let ArrowHeadLength(ByVal RHS As Variant)
	Property Get ArrowHeadStyle() As Variant
	Property Let ArrowHeadStyle(ByVal RHS As Variant)
	Property Get ArrowHeadWidth() As Variant
	Property Let ArrowHeadWidth(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Border() As Border
	Sub [_Dummy36]()
	Attribute [_Dummy36].VB_MemberFlags = "41"
	Sub [_Dummy37]()
	Attribute [_Dummy37].VB_MemberFlags = "41"
	Sub [_Dummy38]()
	Attribute [_Dummy38].VB_MemberFlags = "41"
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Sub [_Dummy41]()
	Attribute [_Dummy41].VB_MemberFlags = "41"
	Sub [_Dummy42]()
	Attribute [_Dummy42].VB_MemberFlags = "41"
	Sub [_Dummy43]()
	Attribute [_Dummy43].VB_MemberFlags = "41"
	Sub [_Dummy44]()
	Attribute [_Dummy44].VB_MemberFlags = "41"
	Sub [_Dummy45]()
	Attribute [_Dummy45].VB_MemberFlags = "41"
	Property Get Font() As Font
	Sub [_Dummy47]()
	Attribute [_Dummy47].VB_MemberFlags = "41"
	Sub [_Dummy48]()
	Attribute [_Dummy48].VB_MemberFlags = "41"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Sub [_Dummy50]()
	Attribute [_Dummy50].VB_MemberFlags = "41"
	Property Get Interior() As Interior
	Sub [_Dummy52]()
	Attribute [_Dummy52].VB_MemberFlags = "41"
	Sub [_Dummy53]()
	Attribute [_Dummy53].VB_MemberFlags = "41"
	Sub [_Dummy54]()
	Attribute [_Dummy54].VB_MemberFlags = "41"
	Sub [_Dummy55]()
	Attribute [_Dummy55].VB_MemberFlags = "41"
	Sub [_Dummy56]()
	Attribute [_Dummy56].VB_MemberFlags = "41"
	Sub [_Dummy57]()
	Attribute [_Dummy57].VB_MemberFlags = "41"
	Sub [_Dummy58]()
	Attribute [_Dummy58].VB_MemberFlags = "41"
	Sub [_Dummy59]()
	Attribute [_Dummy59].VB_MemberFlags = "41"
	Sub [_Dummy60]()
	Attribute [_Dummy60].VB_MemberFlags = "41"
	Sub [_Dummy61]()
	Attribute [_Dummy61].VB_MemberFlags = "41"
	Sub [_Dummy62]()
	Attribute [_Dummy62].VB_MemberFlags = "41"
	Sub [_Dummy63]()
	Attribute [_Dummy63].VB_MemberFlags = "41"
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Sub [_Dummy65]()
	Attribute [_Dummy65].VB_MemberFlags = "41"
	Sub [_Dummy66]()
	Attribute [_Dummy66].VB_MemberFlags = "41"
	Sub [_Dummy67]()
	Attribute [_Dummy67].VB_MemberFlags = "41"
	Sub [_Dummy68]()
	Attribute [_Dummy68].VB_MemberFlags = "41"
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Sub [_Dummy70]()
	Attribute [_Dummy70].VB_MemberFlags = "41"
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Sub [_Dummy72]()
	Attribute [_Dummy72].VB_MemberFlags = "41"
	Sub [_Dummy73]()
	Attribute [_Dummy73].VB_MemberFlags = "41"
	Function Ungroup() As Object
	Sub [_Dummy75]()
	Attribute [_Dummy75].VB_MemberFlags = "41"
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Sub [_Dummy77]()
	Attribute [_Dummy77].VB_MemberFlags = "41"
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
End Class

Class GroupObjects
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Sub [_Dummy27]()
	Attribute [_Dummy27].VB_MemberFlags = "41"
	Sub [_Dummy28]()
	Attribute [_Dummy28].VB_MemberFlags = "41"
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Sub [_Dummy30]()
	Attribute [_Dummy30].VB_MemberFlags = "41"
	Property Get ArrowHeadLength() As Variant
	Property Let ArrowHeadLength(ByVal RHS As Variant)
	Property Get ArrowHeadStyle() As Variant
	Property Let ArrowHeadStyle(ByVal RHS As Variant)
	Property Get ArrowHeadWidth() As Variant
	Property Let ArrowHeadWidth(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Border() As Border
	Sub [_Dummy36]()
	Attribute [_Dummy36].VB_MemberFlags = "41"
	Sub [_Dummy37]()
	Attribute [_Dummy37].VB_MemberFlags = "41"
	Sub [_Dummy38]()
	Attribute [_Dummy38].VB_MemberFlags = "41"
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Sub [_Dummy41]()
	Attribute [_Dummy41].VB_MemberFlags = "41"
	Sub [_Dummy42]()
	Attribute [_Dummy42].VB_MemberFlags = "41"
	Sub [_Dummy43]()
	Attribute [_Dummy43].VB_MemberFlags = "41"
	Sub [_Dummy44]()
	Attribute [_Dummy44].VB_MemberFlags = "41"
	Sub [_Dummy45]()
	Attribute [_Dummy45].VB_MemberFlags = "41"
	Property Get Font() As Font
	Sub [_Dummy47]()
	Attribute [_Dummy47].VB_MemberFlags = "41"
	Sub [_Dummy48]()
	Attribute [_Dummy48].VB_MemberFlags = "41"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Sub [_Dummy50]()
	Attribute [_Dummy50].VB_MemberFlags = "41"
	Property Get Interior() As Interior
	Sub [_Dummy52]()
	Attribute [_Dummy52].VB_MemberFlags = "41"
	Sub [_Dummy53]()
	Attribute [_Dummy53].VB_MemberFlags = "41"
	Sub [_Dummy54]()
	Attribute [_Dummy54].VB_MemberFlags = "41"
	Sub [_Dummy55]()
	Attribute [_Dummy55].VB_MemberFlags = "41"
	Sub [_Dummy56]()
	Attribute [_Dummy56].VB_MemberFlags = "41"
	Sub [_Dummy57]()
	Attribute [_Dummy57].VB_MemberFlags = "41"
	Sub [_Dummy58]()
	Attribute [_Dummy58].VB_MemberFlags = "41"
	Sub [_Dummy59]()
	Attribute [_Dummy59].VB_MemberFlags = "41"
	Sub [_Dummy60]()
	Attribute [_Dummy60].VB_MemberFlags = "41"
	Sub [_Dummy61]()
	Attribute [_Dummy61].VB_MemberFlags = "41"
	Sub [_Dummy62]()
	Attribute [_Dummy62].VB_MemberFlags = "41"
	Sub [_Dummy63]()
	Attribute [_Dummy63].VB_MemberFlags = "41"
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Sub [_Dummy65]()
	Attribute [_Dummy65].VB_MemberFlags = "41"
	Sub [_Dummy66]()
	Attribute [_Dummy66].VB_MemberFlags = "41"
	Sub [_Dummy67]()
	Attribute [_Dummy67].VB_MemberFlags = "41"
	Sub [_Dummy68]()
	Attribute [_Dummy68].VB_MemberFlags = "41"
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Sub [_Dummy70]()
	Attribute [_Dummy70].VB_MemberFlags = "41"
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Sub [_Dummy72]()
	Attribute [_Dummy72].VB_MemberFlags = "41"
	Sub [_Dummy73]()
	Attribute [_Dummy73].VB_MemberFlags = "41"
	Function Ungroup() As Object
	Sub [_Dummy75]()
	Attribute [_Dummy75].VB_MemberFlags = "41"
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Sub [_Dummy77]()
	Attribute [_Dummy77].VB_MemberFlags = "41"
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class Line
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get ArrowHeadLength() As Variant
	Property Let ArrowHeadLength(ByVal RHS As Variant)
	Property Get ArrowHeadStyle() As Variant
	Property Let ArrowHeadStyle(ByVal RHS As Variant)
	Property Get ArrowHeadWidth() As Variant
	Property Let ArrowHeadWidth(ByVal RHS As Variant)
	Property Get Border() As Border
End Class

Class Lines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get ArrowHeadLength() As Variant
	Property Let ArrowHeadLength(ByVal RHS As Variant)
	Property Get ArrowHeadStyle() As Variant
	Property Let ArrowHeadStyle(ByVal RHS As Variant)
	Property Get ArrowHeadWidth() As Variant
	Property Let ArrowHeadWidth(ByVal RHS As Variant)
	Property Get Border() As Border
	Function Add(ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double) As Line
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class Rectangle
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
End Class

Class Rectangles
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As Rectangle
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class Oval
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
End Class

Class Ovals
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As Oval
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class Arc
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Sub [_Dummy43]()
	Attribute [_Dummy43].VB_MemberFlags = "41"
End Class

Class Arcs
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Sub [_Dummy43]()
	Attribute [_Dummy43].VB_MemberFlags = "41"
	Function Add(ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double) As Arc
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class OLEObjectEvents
	Sub GotFocus()
	Sub LostFocus()
End Class

Alias [_OLEObject] As OLEObject

Class OLEObjects
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Sub [_Dummy30]()
	Attribute [_Dummy30].VB_MemberFlags = "41"
	Property Get AutoLoad() As Boolean
	Property Let AutoLoad(ByVal RHS As Boolean)
	Sub [_Dummy32]()
	Attribute [_Dummy32].VB_MemberFlags = "41"
	Sub [_Dummy33]()
	Attribute [_Dummy33].VB_MemberFlags = "41"
	Sub [_Dummy34]()
	Attribute [_Dummy34].VB_MemberFlags = "41"
	Property Get SourceName() As String
	Property Let SourceName(ByVal RHS As String)
	Sub [_Dummy36]()
	Attribute [_Dummy36].VB_MemberFlags = "41"
	Sub [_Dummy37]()
	Attribute [_Dummy37].VB_MemberFlags = "41"
	Sub [_Dummy38]()
	Attribute [_Dummy38].VB_MemberFlags = "41"
	Sub [_Dummy39]()
	Attribute [_Dummy39].VB_MemberFlags = "41"
	Sub [_Dummy40]()
	Attribute [_Dummy40].VB_MemberFlags = "41"
	Sub [_Dummy41]()
	Attribute [_Dummy41].VB_MemberFlags = "41"
	Function Add(Optional ByVal ClassType As Variant, Optional ByVal Filename As Variant, Optional ByVal Link As Variant, Optional ByVal DisplayAsIcon As Variant, Optional ByVal IconFileName As Variant, Optional ByVal IconIndex As Variant, Optional ByVal IconLabel As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As OLEObject
	Property Get Count() As Long
	Function Group() As GroupObject
	Attribute Group.VB_MemberFlags = "40"
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class TextBox
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
End Class

Class TextBoxes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As TextBox
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class Picture
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
End Class

Class Pictures
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As Picture
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Insert(ByVal Filename As String, Optional ByVal Converter As Variant) As Picture
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
	Function Paste(Optional ByVal Link As Variant) As Picture
End Class

Class Drawing
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function AddVertex(ByVal Left As Double, ByVal Top As Double) As Variant
	Function Reshape(ByVal Vertex As Long, ByVal Insert As Boolean, Optional ByVal Left As Variant, Optional ByVal Top As Variant) As Variant
	Property Get Vertices(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant) As Variant
End Class

Class Drawings
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get AddIndent() As Boolean
	Property Let AddIndent(ByVal RHS As Boolean)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Function CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant) As Variant
	Property Get Font() As Font
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Sub [_Dummy44]()
	Attribute [_Dummy44].VB_MemberFlags = "41"
	Function Reshape(ByVal Vertex As Long, ByVal Insert As Boolean, Optional ByVal Left As Variant, Optional ByVal Top As Variant) As Variant
	Sub [_Dummy46]()
	Attribute [_Dummy46].VB_MemberFlags = "41"
	Function Add(ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double, ByVal Closed As Boolean) As Drawing
	Property Get Count() As Long
	Function Group() As GroupObject
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
End Class

Class RoutingSlip
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Delivery() As XlRoutingSlipDelivery
	Property Let Delivery(ByVal RHS As XlRoutingSlipDelivery)
	Property Get Message() As Variant
	Property Let Message(ByVal RHS As Variant)
	Property Get Recipients(Optional ByVal Index As Variant) As Variant
	Property Let Recipients(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Function Reset() As Variant
	Property Get ReturnWhenDone() As Boolean
	Property Let ReturnWhenDone(ByVal RHS As Boolean)
	Property Get Status() As XlRoutingSlipStatus
	Property Get Subject() As Variant
	Property Let Subject(ByVal RHS As Variant)
	Property Get TrackStatus() As Boolean
	Property Let TrackStatus(ByVal RHS As Boolean)
End Class

Class Outline
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get AutomaticStyles() As Boolean
	Property Let AutomaticStyles(ByVal RHS As Boolean)
	Function ShowLevels(Optional ByVal RowLevels As Variant, Optional ByVal ColumnLevels As Variant) As Variant
	Property Get SummaryColumn() As XlSummaryColumn
	Property Let SummaryColumn(ByVal RHS As XlSummaryColumn)
	Property Get SummaryRow() As XlSummaryRow
	Property Let SummaryRow(ByVal RHS As XlSummaryRow)
End Class

Class Module
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Activate()
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Sub Delete()
	Property Get CodeName() As String
	Property Get [_CodeName]() As String
	Property Let [_CodeName](ByVal RHS As String)
	Property Get Index() As Long
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Next() As Object
	Property Get OnDoubleClick() As String
	Property Let OnDoubleClick(ByVal RHS As String)
	Attribute OnDoubleClick.VB_MemberFlags = "40"
	Property Get OnSheetActivate() As String
	Property Let OnSheetActivate(ByVal RHS As String)
	Attribute OnSheetActivate.VB_MemberFlags = "40"
	Property Get OnSheetDeactivate() As String
	Property Let OnSheetDeactivate(ByVal RHS As String)
	Attribute OnSheetDeactivate.VB_MemberFlags = "40"
	Property Get PageSetup() As PageSetup
	Property Get Previous() As Object
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub [_Dummy18]()
	Attribute [_Dummy18].VB_MemberFlags = "41"
	Sub [_Protect](Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant)
	Attribute [_Protect].VB_MemberFlags = "40"
	Property Get ProtectContents() As Boolean
	Sub [_Dummy21]()
	Attribute [_Dummy21].VB_MemberFlags = "41"
	Property Get ProtectionMode() As Boolean
	Sub [_Dummy23]()
	Attribute [_Dummy23].VB_MemberFlags = "41"
	Sub [__SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant)
	Attribute [__SaveAs].VB_MemberFlags = "40"
	Sub Select(Optional ByVal Replace As Variant)
	Sub Unprotect(Optional ByVal Password As Variant)
	Property Get Visible() As XlSheetVisibility
	Property Let Visible(ByVal RHS As XlSheetVisibility)
	Property Get Shapes() As Shapes
	Function InsertFile(ByVal Filename As Variant, Optional ByVal Merge As Variant) As Variant
	Sub [_SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant)
	Attribute [_SaveAs].VB_MemberFlags = "40"
	Sub Protect(Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant)
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Sub SaveAs(ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant)
End Class

Class Modules
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant) As Module
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Count() As Long
	Sub Delete()
	Sub [_Dummy7]()
	Attribute [_Dummy7].VB_MemberFlags = "41"
	Property Get Item(ByVal Index As Variant) As Object
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get [_NewEnum]() As Any
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Sub Select(Optional ByVal Replace As Variant)
	Property Get HPageBreaks() As HPageBreaks
	Property Get VPageBreaks() As VPageBreaks
	Property Get Visible() As Variant
	Property Let Visible(ByVal RHS As Variant)
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant, Optional ByVal IgnorePrintAreas As Variant)
	Function Add2(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant, Optional ByVal NewLayout As Variant) As Object
End Class

Class DialogSheet
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Activate()
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Sub Delete()
	Property Get CodeName() As String
	Property Get [_CodeName]() As String
	Property Let [_CodeName](ByVal RHS As String)
	Property Get Index() As Long
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Next() As Object
	Property Get OnDoubleClick() As String
	Property Let OnDoubleClick(ByVal RHS As String)
	Attribute OnDoubleClick.VB_MemberFlags = "40"
	Property Get OnSheetActivate() As String
	Property Let OnSheetActivate(ByVal RHS As String)
	Attribute OnSheetActivate.VB_MemberFlags = "40"
	Property Get OnSheetDeactivate() As String
	Property Let OnSheetDeactivate(ByVal RHS As String)
	Attribute OnSheetDeactivate.VB_MemberFlags = "40"
	Property Get PageSetup() As PageSetup
	Property Get Previous() As Object
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub [_Protect](Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant)
	Attribute [_Protect].VB_MemberFlags = "40"
	Property Get ProtectContents() As Boolean
	Property Get ProtectDrawingObjects() As Boolean
	Property Get ProtectionMode() As Boolean
	Property Get ProtectScenarios() As Boolean
	Sub [__SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant)
	Attribute [__SaveAs].VB_MemberFlags = "40"
	Sub Select(Optional ByVal Replace As Variant)
	Sub Unprotect(Optional ByVal Password As Variant)
	Property Get Visible() As XlSheetVisibility
	Property Let Visible(ByVal RHS As XlSheetVisibility)
	Property Get Shapes() As Shapes
	Sub [_Dummy29]()
	Attribute [_Dummy29].VB_MemberFlags = "41"
	Function Arcs(Optional ByVal Index As Variant) As Object
	Attribute Arcs.VB_MemberFlags = "40"
	Sub [_Dummy31]()
	Attribute [_Dummy31].VB_MemberFlags = "41"
	Sub [_Dummy32]()
	Attribute [_Dummy32].VB_MemberFlags = "41"
	Function Buttons(Optional ByVal Index As Variant) As Object
	Attribute Buttons.VB_MemberFlags = "40"
	Sub [_Dummy34]()
	Attribute [_Dummy34].VB_MemberFlags = "41"
	Property Get EnableCalculation() As Boolean
	Property Let EnableCalculation(ByVal RHS As Boolean)
	Sub [_Dummy36]()
	Attribute [_Dummy36].VB_MemberFlags = "41"
	Function ChartObjects(Optional ByVal Index As Variant) As Object
	Function CheckBoxes(Optional ByVal Index As Variant) As Object
	Attribute CheckBoxes.VB_MemberFlags = "40"
	Sub CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant)
	Sub [_Dummy40]()
	Attribute [_Dummy40].VB_MemberFlags = "41"
	Sub [_Dummy41]()
	Attribute [_Dummy41].VB_MemberFlags = "41"
	Sub [_Dummy42]()
	Attribute [_Dummy42].VB_MemberFlags = "41"
	Sub [_Dummy43]()
	Attribute [_Dummy43].VB_MemberFlags = "41"
	Sub [_Dummy44]()
	Attribute [_Dummy44].VB_MemberFlags = "41"
	Sub [_Dummy45]()
	Attribute [_Dummy45].VB_MemberFlags = "41"
	Property Get DisplayAutomaticPageBreaks() As Boolean
	Property Let DisplayAutomaticPageBreaks(ByVal RHS As Boolean)
	Attribute DisplayAutomaticPageBreaks.VB_MemberFlags = "40"
	Function Drawings(Optional ByVal Index As Variant) As Object
	Attribute Drawings.VB_MemberFlags = "40"
	Function DrawingObjects(Optional ByVal Index As Variant) As Object
	Attribute DrawingObjects.VB_MemberFlags = "40"
	Function DropDowns(Optional ByVal Index As Variant) As Object
	Attribute DropDowns.VB_MemberFlags = "40"
	Property Get EnableAutoFilter() As Boolean
	Property Let EnableAutoFilter(ByVal RHS As Boolean)
	Property Get EnableSelection() As XlEnableSelection
	Property Let EnableSelection(ByVal RHS As XlEnableSelection)
	Property Get EnableOutlining() As Boolean
	Property Let EnableOutlining(ByVal RHS As Boolean)
	Property Get EnablePivotTable() As Boolean
	Property Let EnablePivotTable(ByVal RHS As Boolean)
	Function Evaluate(ByVal Name As Variant) As Variant
	Function [_Evaluate](ByVal Name As Variant) As Variant
	Sub [_Dummy56]()
	Attribute [_Dummy56].VB_MemberFlags = "41"
	Sub ResetAllPageBreaks()
	Function GroupBoxes(Optional ByVal Index As Variant) As Object
	Attribute GroupBoxes.VB_MemberFlags = "40"
	Function GroupObjects(Optional ByVal Index As Variant) As Object
	Attribute GroupObjects.VB_MemberFlags = "40"
	Function Labels(Optional ByVal Index As Variant) As Object
	Attribute Labels.VB_MemberFlags = "40"
	Function Lines(Optional ByVal Index As Variant) As Object
	Attribute Lines.VB_MemberFlags = "40"
	Function ListBoxes(Optional ByVal Index As Variant) As Object
	Attribute ListBoxes.VB_MemberFlags = "40"
	Property Get Names() As Names
	Function OLEObjects(Optional ByVal Index As Variant) As Object
	Sub [_Dummy65]()
	Attribute [_Dummy65].VB_MemberFlags = "41"
	Sub [_Dummy66]()
	Attribute [_Dummy66].VB_MemberFlags = "41"
	Sub [_Dummy67]()
	Attribute [_Dummy67].VB_MemberFlags = "41"
	Function OptionButtons(Optional ByVal Index As Variant) As Object
	Attribute OptionButtons.VB_MemberFlags = "40"
	Sub [_Dummy69]()
	Attribute [_Dummy69].VB_MemberFlags = "41"
	Function Ovals(Optional ByVal Index As Variant) As Object
	Attribute Ovals.VB_MemberFlags = "40"
	Sub Paste(Optional ByVal Destination As Variant, Optional ByVal Link As Variant)
	Sub [_PasteSpecial](Optional ByVal Format As Variant, Optional ByVal Link As Variant, Optional ByVal DisplayAsIcon As Variant, Optional ByVal IconFileName As Variant, Optional ByVal IconIndex As Variant, Optional ByVal IconLabel As Variant)
	Attribute [_PasteSpecial].VB_MemberFlags = "40"
	Function Pictures(Optional ByVal Index As Variant) As Object
	Attribute Pictures.VB_MemberFlags = "40"
	Sub [_Dummy74]()
	Attribute [_Dummy74].VB_MemberFlags = "41"
	Sub [_Dummy75]()
	Attribute [_Dummy75].VB_MemberFlags = "41"
	Sub [_Dummy76]()
	Attribute [_Dummy76].VB_MemberFlags = "41"
	Function Rectangles(Optional ByVal Index As Variant) As Object
	Attribute Rectangles.VB_MemberFlags = "40"
	Sub [_Dummy78]()
	Attribute [_Dummy78].VB_MemberFlags = "41"
	Sub [_Dummy79]()
	Attribute [_Dummy79].VB_MemberFlags = "41"
	Property Get ScrollArea() As String
	Property Let ScrollArea(ByVal RHS As String)
	Function ScrollBars(Optional ByVal Index As Variant) As Object
	Attribute ScrollBars.VB_MemberFlags = "40"
	Sub [_Dummy82]()
	Attribute [_Dummy82].VB_MemberFlags = "41"
	Sub [_Dummy83]()
	Attribute [_Dummy83].VB_MemberFlags = "41"
	Function Spinners(Optional ByVal Index As Variant) As Object
	Attribute Spinners.VB_MemberFlags = "40"
	Sub [_Dummy85]()
	Attribute [_Dummy85].VB_MemberFlags = "41"
	Sub [_Dummy86]()
	Attribute [_Dummy86].VB_MemberFlags = "41"
	Function TextBoxes(Optional ByVal Index As Variant) As Object
	Attribute TextBoxes.VB_MemberFlags = "40"
	Sub [_Dummy88]()
	Attribute [_Dummy88].VB_MemberFlags = "41"
	Sub [_Dummy89]()
	Attribute [_Dummy89].VB_MemberFlags = "41"
	Sub [_Dummy90]()
	Attribute [_Dummy90].VB_MemberFlags = "41"
	Property Get HPageBreaks() As HPageBreaks
	Property Get VPageBreaks() As VPageBreaks
	Property Get QueryTables() As QueryTables
	Property Get DisplayPageBreaks() As Boolean
	Property Let DisplayPageBreaks(ByVal RHS As Boolean)
	Property Get Comments() As Comments
	Property Get Hyperlinks() As Hyperlinks
	Sub ClearCircles()
	Sub CircleInvalid()
	Property Get [_DisplayRightToLeft]() As Long
	Property Let [_DisplayRightToLeft](ByVal RHS As Long)
	Attribute [_DisplayRightToLeft].VB_MemberFlags = "40"
	Property Get [_AutoFilter]() As AutoFilter
	Attribute [_AutoFilter].VB_MemberFlags = "40"
	Property Get DisplayRightToLeft() As Boolean
	Property Let DisplayRightToLeft(ByVal RHS As Boolean)
	Property Get Scripts() As Office.Scripts
	Attribute Scripts.VB_MemberFlags = "40"
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub [_CheckSpelling](Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant, Optional ByVal IgnoreFinalYaa As Variant, Optional ByVal SpellScript As Variant)
	Attribute [_CheckSpelling].VB_MemberFlags = "40"
	Property Get Tab() As [Tab]
	Property Get MailEnvelope() As Office.MsoEnvelope
	Sub [_SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant)
	Attribute [_SaveAs].VB_MemberFlags = "40"
	Property Get CustomProperties() As CustomProperties
	Property Get SmartTags() As SmartTags
	Attribute SmartTags.VB_MemberFlags = "40"
	Property Get Protection() As Protection
	Sub PasteSpecial(Optional ByVal Format As Variant, Optional ByVal Link As Variant, Optional ByVal DisplayAsIcon As Variant, Optional ByVal IconFileName As Variant, Optional ByVal IconIndex As Variant, Optional ByVal IconLabel As Variant, Optional ByVal NoHTMLFormatting As Variant)
	Sub Protect(Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant, Optional ByVal AllowFormattingCells As Variant, Optional ByVal AllowFormattingColumns As Variant, Optional ByVal AllowFormattingRows As Variant, Optional ByVal AllowInsertingColumns As Variant, Optional ByVal AllowInsertingRows As Variant, Optional ByVal AllowInsertingHyperlinks As Variant, Optional ByVal AllowDeletingColumns As Variant, Optional ByVal AllowDeletingRows As Variant, Optional ByVal AllowSorting As Variant, Optional ByVal AllowFiltering As Variant, Optional ByVal AllowUsingPivotTables As Variant)
	Sub [_Dummy113]()
	Attribute [_Dummy113].VB_MemberFlags = "41"
	Sub [_Dummy114]()
	Attribute [_Dummy114].VB_MemberFlags = "41"
	Sub [_Dummy115]()
	Attribute [_Dummy115].VB_MemberFlags = "41"
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Property Get EnableFormatConditionsCalculation() As Boolean
	Property Let EnableFormatConditionsCalculation(ByVal RHS As Boolean)
	Property Get [_Sort]() As Sort
	Attribute [_Sort].VB_MemberFlags = "40"
	Sub [_ExportAsFixedFormat](ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant)
	Attribute [_ExportAsFixedFormat].VB_MemberFlags = "40"
	Property Get PrintedCommentPages() As Long
	Sub ExportAsFixedFormat(ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant, Optional ByVal WorkIdentity As Variant)
	Sub SaveAs(ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant)
	Property Get CommentsThreaded() As CommentsThreaded
	Property Get AutoFilter() As AutoFilter
	Property Get Sort() As Sort
	Property Get NamedSheetViews() As NamedSheetViewCollection
	Property Get DefaultButton() As Variant
	Property Let DefaultButton(ByVal RHS As Variant)
	Property Get DialogFrame() As DialogFrame
	Attribute DialogFrame.VB_MemberFlags = "40"
	Function EditBoxes(Optional ByVal Index As Variant) As Object
	Attribute EditBoxes.VB_MemberFlags = "40"
	Property Get Focus() As Variant
	Property Let Focus(ByVal RHS As Variant)
	Function Hide(Optional ByVal Cancel As Variant) As Boolean
	Function Show() As Boolean
End Class

Class DialogSheets
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant) As DialogSheet
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Count() As Long
	Sub Delete()
	Sub [_Dummy7]()
	Attribute [_Dummy7].VB_MemberFlags = "41"
	Property Get Item(ByVal Index As Variant) As Object
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get [_NewEnum]() As Any
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub Select(Optional ByVal Replace As Variant)
	Property Get HPageBreaks() As HPageBreaks
	Property Get VPageBreaks() As VPageBreaks
	Property Get Visible() As Variant
	Property Let Visible(ByVal RHS As Variant)
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Function Add2(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant, Optional ByVal NewLayout As Variant) As Object
End Class

Class Worksheets
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant, Optional ByVal Type As Variant) As Object
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Count() As Long
	Sub Delete()
	Sub FillAcrossSheets(ByVal Range As Range, Optional ByVal Type As XlFillWith)
	Property Get Item(ByVal Index As Variant) As Object
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get [_NewEnum]() As Any
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub Select(Optional ByVal Replace As Variant)
	Property Get HPageBreaks() As HPageBreaks
	Property Get VPageBreaks() As VPageBreaks
	Property Get Visible() As Variant
	Property Let Visible(ByVal RHS As Variant)
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant, Optional ByVal IgnorePrintAreas As Variant)
	Function Add2(Optional ByVal Before As Variant, Optional ByVal After As Variant, Optional ByVal Count As Variant, Optional ByVal NewLayout As Variant) As Object
End Class

Class PageSetup
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BlackAndWhite() As Boolean
	Property Let BlackAndWhite(ByVal RHS As Boolean)
	Property Get BottomMargin() As Double
	Property Let BottomMargin(ByVal RHS As Double)
	Property Get CenterFooter() As String
	Property Let CenterFooter(ByVal RHS As String)
	Property Get CenterHeader() As String
	Property Let CenterHeader(ByVal RHS As String)
	Property Get CenterHorizontally() As Boolean
	Property Let CenterHorizontally(ByVal RHS As Boolean)
	Property Get CenterVertically() As Boolean
	Property Let CenterVertically(ByVal RHS As Boolean)
	Property Get ChartSize() As XlObjectSize
	Property Let ChartSize(ByVal RHS As XlObjectSize)
	Attribute ChartSize.VB_MemberFlags = "40"
	Property Get Draft() As Boolean
	Property Let Draft(ByVal RHS As Boolean)
	Property Get FirstPageNumber() As Long
	Property Let FirstPageNumber(ByVal RHS As Long)
	Property Get FitToPagesTall() As Variant
	Property Let FitToPagesTall(ByVal RHS As Variant)
	Property Get FitToPagesWide() As Variant
	Property Let FitToPagesWide(ByVal RHS As Variant)
	Property Get FooterMargin() As Double
	Property Let FooterMargin(ByVal RHS As Double)
	Property Get HeaderMargin() As Double
	Property Let HeaderMargin(ByVal RHS As Double)
	Property Get LeftFooter() As String
	Property Let LeftFooter(ByVal RHS As String)
	Property Get LeftHeader() As String
	Property Let LeftHeader(ByVal RHS As String)
	Property Get LeftMargin() As Double
	Property Let LeftMargin(ByVal RHS As Double)
	Property Get Order() As XlOrder
	Property Let Order(ByVal RHS As XlOrder)
	Property Get Orientation() As XlPageOrientation
	Property Let Orientation(ByVal RHS As XlPageOrientation)
	Property Get PaperSize() As XlPaperSize
	Property Let PaperSize(ByVal RHS As XlPaperSize)
	Property Get PrintArea() As String
	Property Let PrintArea(ByVal RHS As String)
	Property Get PrintGridlines() As Boolean
	Property Let PrintGridlines(ByVal RHS As Boolean)
	Property Get PrintHeadings() As Boolean
	Property Let PrintHeadings(ByVal RHS As Boolean)
	Property Get PrintNotes() As Boolean
	Property Let PrintNotes(ByVal RHS As Boolean)
	Property Get PrintQuality(Optional ByVal Index As Variant) As Variant
	Property Let PrintQuality(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get PrintTitleColumns() As String
	Property Let PrintTitleColumns(ByVal RHS As String)
	Property Get PrintTitleRows() As String
	Property Let PrintTitleRows(ByVal RHS As String)
	Property Get RightFooter() As String
	Property Let RightFooter(ByVal RHS As String)
	Property Get RightHeader() As String
	Property Let RightHeader(ByVal RHS As String)
	Property Get RightMargin() As Double
	Property Let RightMargin(ByVal RHS As Double)
	Property Get TopMargin() As Double
	Property Let TopMargin(ByVal RHS As Double)
	Property Get Zoom() As Variant
	Property Let Zoom(ByVal RHS As Variant)
	Property Get PrintComments() As XlPrintLocation
	Property Let PrintComments(ByVal RHS As XlPrintLocation)
	Property Get PrintErrors() As XlPrintErrors
	Property Let PrintErrors(ByVal RHS As XlPrintErrors)
	Property Get CenterHeaderPicture() As Graphic
	Property Get CenterFooterPicture() As Graphic
	Property Get LeftHeaderPicture() As Graphic
	Property Get LeftFooterPicture() As Graphic
	Property Get RightHeaderPicture() As Graphic
	Property Get RightFooterPicture() As Graphic
	Property Get OddAndEvenPagesHeaderFooter() As Boolean
	Property Let OddAndEvenPagesHeaderFooter(ByVal RHS As Boolean)
	Property Get DifferentFirstPageHeaderFooter() As Boolean
	Property Let DifferentFirstPageHeaderFooter(ByVal RHS As Boolean)
	Property Get ScaleWithDocHeaderFooter() As Boolean
	Property Let ScaleWithDocHeaderFooter(ByVal RHS As Boolean)
	Property Get AlignMarginsHeaderFooter() As Boolean
	Property Let AlignMarginsHeaderFooter(ByVal RHS As Boolean)
	Property Get Pages() As Pages
	Property Get EvenPage() As Page
	Property Get FirstPage() As Page
End Class

Class Names
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Name As Variant, Optional ByVal RefersTo As Variant, Optional ByVal Visible As Variant, Optional ByVal MacroType As Variant, Optional ByVal ShortcutKey As Variant, Optional ByVal Category As Variant, Optional ByVal NameLocal As Variant, Optional ByVal RefersToLocal As Variant, Optional ByVal CategoryLocal As Variant, Optional ByVal RefersToR1C1 As Variant, Optional ByVal RefersToR1C1Local As Variant) As Name
	Function Item(Optional ByVal Index As Variant, Optional ByVal IndexLocal As Variant, Optional ByVal RefersTo As Variant) As Name
	Function [_Default](Optional ByVal Index As Variant, Optional ByVal IndexLocal As Variant, Optional ByVal RefersTo As Variant) As Name
	Attribute [_Default].VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class Name
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Index() As Long
	Property Get Category() As String
	Property Let Category(ByVal RHS As String)
	Property Get CategoryLocal() As String
	Property Let CategoryLocal(ByVal RHS As String)
	Sub Delete()
	Property Get MacroType() As XlXLMMacroType
	Property Let MacroType(ByVal RHS As XlXLMMacroType)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get RefersTo() As Variant
	Property Let RefersTo(ByVal RHS As Variant)
	Property Get ShortcutKey() As String
	Property Let ShortcutKey(ByVal RHS As String)
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get NameLocal() As String
	Property Let NameLocal(ByVal RHS As String)
	Property Get RefersToLocal() As Variant
	Property Let RefersToLocal(ByVal RHS As Variant)
	Property Get RefersToR1C1() As Variant
	Property Let RefersToR1C1(ByVal RHS As Variant)
	Property Get RefersToR1C1Local() As Variant
	Property Let RefersToR1C1Local(ByVal RHS As Variant)
	Property Get RefersToRange() As Range
	Property Get Comment() As String
	Property Let Comment(ByVal RHS As String)
	Property Get WorkbookParameter() As Boolean
	Property Let WorkbookParameter(ByVal RHS As Boolean)
	Property Get ValidWorkbookParameter() As Boolean
End Class

Class ChartObject
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function [_Copy]() As Variant
	Attribute [_Copy].VB_MemberFlags = "40"
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Attribute Enabled.VB_MemberFlags = "40"
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Function Activate() As Variant
	Property Get Chart() As Chart
	Property Get ProtectChartObject() As Boolean
	Property Let ProtectChartObject(ByVal RHS As Boolean)
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function Copy() As Variant
End Class

Class ChartObjects
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Dummy3]()
	Attribute [_Dummy3].VB_MemberFlags = "41"
	Function BringToFront() As Variant
	Attribute BringToFront.VB_MemberFlags = "40"
	Function [_Copy]() As Variant
	Attribute [_Copy].VB_MemberFlags = "40"
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Attribute Enabled.VB_MemberFlags = "40"
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub [_Dummy12]()
	Attribute [_Dummy12].VB_MemberFlags = "41"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub [_Dummy15]()
	Attribute [_Dummy15].VB_MemberFlags = "41"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Attribute SendToBack.VB_MemberFlags = "40"
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Sub [_Dummy22]()
	Attribute [_Dummy22].VB_MemberFlags = "41"
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Sub [_Dummy25]()
	Attribute [_Dummy25].VB_MemberFlags = "41"
	Property Get ShapeRange() As ShapeRange
	Sub [_Dummy27]()
	Attribute [_Dummy27].VB_MemberFlags = "41"
	Sub [_Dummy28]()
	Attribute [_Dummy28].VB_MemberFlags = "41"
	Property Get ProtectChartObject() As Boolean
	Property Let ProtectChartObject(ByVal RHS As Boolean)
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Attribute RoundedCorners.VB_MemberFlags = "40"
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Attribute Shadow.VB_MemberFlags = "40"
	Function Copy() As Variant
	Function Add(ByVal Left As Double, ByVal Top As Double, ByVal Width As Double, ByVal Height As Double) As ChartObject
	Property Get Count() As Long
	Function Group() As GroupObject
	Attribute Group.VB_MemberFlags = "40"
	Function Item(ByVal Index As Variant) As Object
	Function [_NewEnum]() As Any
	Function [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Mailer
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BCCRecipients() As Variant
	Property Let BCCRecipients(ByVal RHS As Variant)
	Property Get CCRecipients() As Variant
	Property Let CCRecipients(ByVal RHS As Variant)
	Property Get Enclosures() As Variant
	Property Let Enclosures(ByVal RHS As Variant)
	Property Get Received() As Boolean
	Property Get SendDateTime() As Date
	Property Get Sender() As String
	Property Get Subject() As String
	Property Let Subject(ByVal RHS As String)
	Property Get ToRecipients() As Variant
	Property Let ToRecipients(ByVal RHS As Variant)
	Property Get WhichAddress() As Variant
	Property Let WhichAddress(ByVal RHS As Variant)
End Class

Class CustomViews
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal ViewName As Variant) As CustomView
	Function Add(ByVal ViewName As String, Optional ByVal PrintSettings As Variant, Optional ByVal RowColSettings As Variant) As CustomView
	Property Get [_Default](ByVal ViewName As Variant) As CustomView
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class CustomView
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get PrintSettings() As Boolean
	Property Get RowColSettings() As Boolean
	Sub Show()
	Sub Delete()
End Class

Class FormatConditions
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Object
	Function Add(ByVal Type As XlFormatConditionType, Optional ByVal Operator As Variant, Optional ByVal Formula1 As Variant, Optional ByVal Formula2 As Variant, Optional ByVal String As Variant, Optional ByVal TextOperator As Variant, Optional ByVal DateOperator As Variant, Optional ByVal ScopeType As Variant) As Object
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Delete()
	Function AddColorScale(ByVal ColorScaleType As Long) As Object
	Function AddDatabar() As Object
	Function AddIconSetCondition() As Object
	Function AddTop10() As Object
	Function AddAboveAverage() As Object
	Function AddUniqueValues() As Object
End Class

Class FormatCondition
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub [_Modify](ByVal Type As XlFormatConditionType, Optional ByVal Operator As Variant, Optional ByVal Formula1 As Variant, Optional ByVal Formula2 As Variant)
	Attribute [_Modify].VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Get Operator() As Long
	Property Get Formula1() As String
	Property Get Formula2() As String
	Property Get Interior() As Interior
	Property Get Borders() As Borders
	Property Get Font() As Font
	Sub Delete()
	Sub Modify(ByVal Type As XlFormatConditionType, Optional ByVal Operator As Variant, Optional ByVal Formula1 As Variant, Optional ByVal Formula2 As Variant, Optional ByVal String As Variant, Optional ByVal Operator2 As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get TextOperator() As XlContainsOperator
	Property Let TextOperator(ByVal RHS As XlContainsOperator)
	Property Get DateOperator() As XlTimePeriods
	Property Let DateOperator(ByVal RHS As XlTimePeriods)
	Property Get NumberFormat() As Variant
	Property Let NumberFormat(ByVal RHS As Variant)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get StopIfTrue() As Boolean
	Property Let StopIfTrue(ByVal RHS As Boolean)
	Property Get AppliesTo() As Range
	Sub ModifyAppliesToRange(ByVal Range As Range)
	Sub SetFirstPriority()
	Sub SetLastPriority()
	Property Get PTCondition() As Boolean
	Property Get ScopeType() As XlPivotConditionScope
	Property Let ScopeType(ByVal RHS As XlPivotConditionScope)
End Class

Class Comments
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As Comment
	Property Get [_Default](ByVal Index As Long) As Comment
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class Comment
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Author() As String
	Property Get Shape() As Shape
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Function Text(Optional ByVal Text As Variant, Optional ByVal Start As Variant, Optional ByVal Overwrite As Variant) As String
	Sub Delete()
	Function Next() As Comment
	Function Previous() As Comment
End Class

Class RefreshEvents
	Sub BeforeRefresh(ByRef Cancel As Boolean)
	Sub AfterRefresh(ByVal Success As Boolean)
End Class

Alias [_QueryTable] As QueryTable

Class QueryTables
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Add(ByVal Connection As Variant, ByVal Destination As Range, Optional ByVal Sql As Variant) As QueryTable
	Function Item(ByVal Index As Variant) As QueryTable
	Property Get [_Default](ByVal Index As Variant) As QueryTable
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
End Class

Class Parameter
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get DataType() As XlParameterDataType
	Property Let DataType(ByVal RHS As XlParameterDataType)
	Property Get Type() As XlParameterType
	Property Get PromptString() As String
	Property Get Value() As Variant
	Property Get SourceRange() As Range
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub SetParam(ByVal Type As XlParameterType, ByVal Value As Variant)
	Property Get RefreshOnChange() As Boolean
	Property Let RefreshOnChange(ByVal RHS As Boolean)
End Class

Class Parameters
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Name As String, Optional ByVal iDataType As Variant) As Parameter
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Parameter
	Property Get [_Default](ByVal Index As Variant) As Parameter
	Attribute [_Default].VB_UserMemId = 0
	Sub Delete()
	Function [_NewEnum]() As Any
End Class

Class ODBCError
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get SqlState() As String
	Property Get ErrorString() As String
End Class

Class ODBCErrors
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As ODBCError
	Property Get [_Default](ByVal Index As Long) As ODBCError
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
End Class

Class Validation
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Add(ByVal Type As XlDVType, Optional ByVal AlertStyle As Variant, Optional ByVal Operator As Variant, Optional ByVal Formula1 As Variant, Optional ByVal Formula2 As Variant)
	Property Get AlertStyle() As Long
	Property Get IgnoreBlank() As Boolean
	Property Let IgnoreBlank(ByVal RHS As Boolean)
	Property Get IMEMode() As Long
	Property Let IMEMode(ByVal RHS As Long)
	Property Get InCellDropdown() As Boolean
	Property Let InCellDropdown(ByVal RHS As Boolean)
	Sub Delete()
	Property Get ErrorMessage() As String
	Property Let ErrorMessage(ByVal RHS As String)
	Property Get ErrorTitle() As String
	Property Let ErrorTitle(ByVal RHS As String)
	Property Get InputMessage() As String
	Property Let InputMessage(ByVal RHS As String)
	Property Get InputTitle() As String
	Property Let InputTitle(ByVal RHS As String)
	Property Get Formula1() As String
	Property Get Formula2() As String
	Sub Modify(Optional ByVal Type As Variant, Optional ByVal AlertStyle As Variant, Optional ByVal Operator As Variant, Optional ByVal Formula1 As Variant, Optional ByVal Formula2 As Variant)
	Property Get Operator() As Long
	Property Get ShowError() As Boolean
	Property Let ShowError(ByVal RHS As Boolean)
	Property Get ShowInput() As Boolean
	Property Let ShowInput(ByVal RHS As Boolean)
	Property Get Type() As Long
	Property Get Value() As Boolean
End Class

Class Hyperlinks
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Anchor As Object, ByVal Address As String, Optional ByVal SubAddress As Variant, Optional ByVal ScreenTip As Variant, Optional ByVal TextToDisplay As Variant) As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As Hyperlink
	Property Get [_Default](ByVal Index As Variant) As Hyperlink
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Delete()
End Class

Class Hyperlink
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Range() As Range
	Property Get Shape() As Shape
	Property Get SubAddress() As String
	Property Let SubAddress(ByVal RHS As String)
	Property Get Address() As String
	Property Let Address(ByVal RHS As String)
	Property Get Type() As Long
	Sub AddToFavorites()
	Sub Delete()
	Sub Follow(Optional ByVal NewWindow As Variant, Optional ByVal AddHistory As Variant, Optional ByVal ExtraInfo As Variant, Optional ByVal Method As Variant, Optional ByVal HeaderInfo As Variant)
	Property Get EmailSubject() As String
	Property Let EmailSubject(ByVal RHS As String)
	Property Get ScreenTip() As String
	Property Let ScreenTip(ByVal RHS As String)
	Property Get TextToDisplay() As String
	Property Let TextToDisplay(ByVal RHS As String)
	Sub CreateNewDocument(ByVal Filename As String, ByVal EditNow As Boolean, ByVal Overwrite As Boolean)
End Class

Class AutoFilter
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Filters() As Filters
	Property Get FilterMode() As Boolean
	Property Get [_Sort]() As Sort
	Attribute [_Sort].VB_MemberFlags = "40"
	Sub ApplyFilter()
	Sub ShowAllData()
	Property Get Sort() As Sort
End Class

Class Filters
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Long) As Filter
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Long) As Filter
	Property Get [_NewEnum]() As Any
End Class

Class Filter
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get On() As Boolean
	Property Get Criteria1() As Variant
	Property Get [_Operator]() As XlAutoFilterOperator
	Attribute [_Operator].VB_MemberFlags = "40"
	Property Get Criteria2() As Variant
	Property Get Operator() As XlAutoFilterOperator
	Property Let Operator(ByVal RHS As XlAutoFilterOperator)
	Property Get Count() As Long
End Class

Class AutoCorrect
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function AddReplacement(ByVal What As String, ByVal Replacement As String) As Variant
	Property Get CapitalizeNamesOfDays() As Boolean
	Property Let CapitalizeNamesOfDays(ByVal RHS As Boolean)
	Function DeleteReplacement(ByVal What As String) As Variant
	Property Get ReplacementList(Optional ByVal Index As Variant) As Variant
	Property Let ReplacementList(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get ReplaceText() As Boolean
	Property Let ReplaceText(ByVal RHS As Boolean)
	Property Get TwoInitialCapitals() As Boolean
	Property Let TwoInitialCapitals(ByVal RHS As Boolean)
	Property Get CorrectSentenceCap() As Boolean
	Property Let CorrectSentenceCap(ByVal RHS As Boolean)
	Property Get CorrectCapsLock() As Boolean
	Property Let CorrectCapsLock(ByVal RHS As Boolean)
	Property Get DisplayAutoCorrectOptions() As Boolean
	Property Let DisplayAutoCorrectOptions(ByVal RHS As Boolean)
	Property Get AutoExpandListRange() As Boolean
	Property Let AutoExpandListRange(ByVal RHS As Boolean)
	Property Get AutoFillFormulasInLists() As Boolean
	Property Let AutoFillFormulasInLists(ByVal RHS As Boolean)
	Property Get TruncateLeadingZeros() As Boolean
	Property Let TruncateLeadingZeros(ByVal RHS As Boolean)
	Attribute TruncateLeadingZeros.VB_MemberFlags = "40"
	Property Get TruncateLargeNumbers() As Boolean
	Property Let TruncateLargeNumbers(ByVal RHS As Boolean)
	Attribute TruncateLargeNumbers.VB_MemberFlags = "40"
	Property Get ConvertNumbersWithECharacter() As Boolean
	Property Let ConvertNumbersWithECharacter(ByVal RHS As Boolean)
	Attribute ConvertNumbersWithECharacter.VB_MemberFlags = "40"
End Class

Class Border
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get LineStyle() As Variant
	Property Let LineStyle(ByVal RHS As Variant)
	Property Get Weight() As Variant
	Property Let Weight(ByVal RHS As Variant)
	Property Get ThemeColor() As Variant
	Property Let ThemeColor(ByVal RHS As Variant)
	Property Get TintAndShade() As Variant
	Property Let TintAndShade(ByVal RHS As Variant)
End Class

Class Interior
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get InvertIfNegative() As Variant
	Property Let InvertIfNegative(ByVal RHS As Variant)
	Property Get Pattern() As Variant
	Property Let Pattern(ByVal RHS As Variant)
	Property Get PatternColor() As Variant
	Property Let PatternColor(ByVal RHS As Variant)
	Property Get PatternColorIndex() As Variant
	Property Let PatternColorIndex(ByVal RHS As Variant)
	Property Get ThemeColor() As Variant
	Property Let ThemeColor(ByVal RHS As Variant)
	Property Get TintAndShade() As Variant
	Property Let TintAndShade(ByVal RHS As Variant)
	Property Get PatternThemeColor() As Variant
	Property Let PatternThemeColor(ByVal RHS As Variant)
	Property Get PatternTintAndShade() As Variant
	Property Let PatternTintAndShade(ByVal RHS As Variant)
	Property Get Gradient() As Object
End Class

Class ChartFillFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub OneColorGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long, ByVal Degree As Single)
	Sub TwoColorGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long)
	Sub PresetTextured(ByVal PresetTexture As Office.MsoPresetTexture)
	Sub Solid()
	Sub Patterned(ByVal Pattern As Office.MsoPatternType)
	Sub UserPicture(Optional ByVal PictureFile As Variant, Optional ByVal PictureFormat As Variant, Optional ByVal PictureStackUnit As Variant, Optional ByVal PicturePlacement As Variant)
	Sub UserTextured(ByVal TextureFile As String)
	Sub PresetGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long, ByVal PresetGradientType As Office.MsoPresetGradientType)
	Property Get BackColor() As ChartColorFormat
	Property Get ForeColor() As ChartColorFormat
	Property Get GradientColorType() As Office.MsoGradientColorType
	Property Get GradientDegree() As Single
	Property Get GradientStyle() As Office.MsoGradientStyle
	Property Get GradientVariant() As Long
	Property Get Pattern() As Office.MsoPatternType
	Property Get PresetGradientType() As Office.MsoPresetGradientType
	Property Get PresetTexture() As Office.MsoPresetTexture
	Property Get TextureName() As String
	Property Get TextureType() As Office.MsoTextureType
	Property Get Type() As Office.MsoFillType
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
End Class

Class ChartColorFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get SchemeColor() As Long
	Property Let SchemeColor(ByVal RHS As Long)
	Property Get RGB() As Long
	Property Get [_Default]() As Long
	Attribute [_Default].VB_UserMemId = 0
	Property Get Type() As Long
End Class

Class Axis
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get AxisBetweenCategories() As Boolean
	Property Let AxisBetweenCategories(ByVal RHS As Boolean)
	Property Get AxisGroup() As XlAxisGroup
	Property Get AxisTitle() As AxisTitle
	Property Get Border() As Border
	Property Get CategoryNames() As Variant
	Property Let CategoryNames(ByVal RHS As Variant)
	Property Get Crosses() As XlAxisCrosses
	Property Let Crosses(ByVal RHS As XlAxisCrosses)
	Property Get CrossesAt() As Double
	Property Let CrossesAt(ByVal RHS As Double)
	Function Delete() As Variant
	Property Get HasMajorGridlines() As Boolean
	Property Let HasMajorGridlines(ByVal RHS As Boolean)
	Property Get HasMinorGridlines() As Boolean
	Property Let HasMinorGridlines(ByVal RHS As Boolean)
	Property Get HasTitle() As Boolean
	Property Let HasTitle(ByVal RHS As Boolean)
	Property Get MajorGridlines() As Gridlines
	Property Get MajorTickMark() As XlTickMark
	Property Let MajorTickMark(ByVal RHS As XlTickMark)
	Property Get MajorUnit() As Double
	Property Let MajorUnit(ByVal RHS As Double)
	Property Get MajorUnitIsAuto() As Boolean
	Property Let MajorUnitIsAuto(ByVal RHS As Boolean)
	Property Get MaximumScale() As Double
	Property Let MaximumScale(ByVal RHS As Double)
	Property Get MaximumScaleIsAuto() As Boolean
	Property Let MaximumScaleIsAuto(ByVal RHS As Boolean)
	Property Get MinimumScale() As Double
	Property Let MinimumScale(ByVal RHS As Double)
	Property Get MinimumScaleIsAuto() As Boolean
	Property Let MinimumScaleIsAuto(ByVal RHS As Boolean)
	Property Get MinorGridlines() As Gridlines
	Property Get MinorTickMark() As XlTickMark
	Property Let MinorTickMark(ByVal RHS As XlTickMark)
	Property Get MinorUnit() As Double
	Property Let MinorUnit(ByVal RHS As Double)
	Property Get MinorUnitIsAuto() As Boolean
	Property Let MinorUnitIsAuto(ByVal RHS As Boolean)
	Property Get ReversePlotOrder() As Boolean
	Property Let ReversePlotOrder(ByVal RHS As Boolean)
	Property Get ScaleType() As XlScaleType
	Property Let ScaleType(ByVal RHS As XlScaleType)
	Function Select() As Variant
	Property Get TickLabelPosition() As XlTickLabelPosition
	Property Let TickLabelPosition(ByVal RHS As XlTickLabelPosition)
	Property Get TickLabels() As TickLabels
	Property Get TickLabelSpacing() As Long
	Property Let TickLabelSpacing(ByVal RHS As Long)
	Property Get TickMarkSpacing() As Long
	Property Let TickMarkSpacing(ByVal RHS As Long)
	Property Get Type() As XlAxisType
	Property Let Type(ByVal RHS As XlAxisType)
	Property Get BaseUnit() As XlTimeUnit
	Property Let BaseUnit(ByVal RHS As XlTimeUnit)
	Property Get BaseUnitIsAuto() As Boolean
	Property Let BaseUnitIsAuto(ByVal RHS As Boolean)
	Property Get MajorUnitScale() As XlTimeUnit
	Property Let MajorUnitScale(ByVal RHS As XlTimeUnit)
	Property Get MinorUnitScale() As XlTimeUnit
	Property Let MinorUnitScale(ByVal RHS As XlTimeUnit)
	Property Get CategoryType() As XlCategoryType
	Property Let CategoryType(ByVal RHS As XlCategoryType)
	Property Get Left() As Double
	Property Get Top() As Double
	Property Get Width() As Double
	Property Get Height() As Double
	Property Get DisplayUnit() As XlDisplayUnit
	Property Let DisplayUnit(ByVal RHS As XlDisplayUnit)
	Property Get DisplayUnitCustom() As Double
	Property Let DisplayUnitCustom(ByVal RHS As Double)
	Property Get HasDisplayUnitLabel() As Boolean
	Property Let HasDisplayUnitLabel(ByVal RHS As Boolean)
	Property Get DisplayUnitLabel() As DisplayUnitLabel
	Property Get LogBase() As Double
	Property Let LogBase(ByVal RHS As Double)
	Property Get TickLabelSpacingIsAuto() As Boolean
	Property Let TickLabelSpacingIsAuto(ByVal RHS As Boolean)
	Property Get Format() As ChartFormat
	Property Get CategorySortOrder() As XlCategorySortOrder
	Property Let CategorySortOrder(ByVal RHS As XlCategorySortOrder)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class ChartTitle
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get Font() As Font
	Attribute Font.VB_MemberFlags = "40"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As ChartFormat
	Property Get Height() As Double
	Property Get Width() As Double
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class AxisTitle
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get Font() As Font
	Attribute Font.VB_MemberFlags = "40"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As ChartFormat
	Property Get Height() As Double
	Property Get Width() As Double
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class ChartGroup
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get AxisGroup() As XlAxisGroup
	Property Let AxisGroup(ByVal RHS As XlAxisGroup)
	Property Get DoughnutHoleSize() As Long
	Property Let DoughnutHoleSize(ByVal RHS As Long)
	Property Get DownBars() As DownBars
	Property Get DropLines() As DropLines
	Property Get FirstSliceAngle() As Long
	Property Let FirstSliceAngle(ByVal RHS As Long)
	Property Get GapWidth() As Long
	Property Let GapWidth(ByVal RHS As Long)
	Property Get HasDropLines() As Boolean
	Property Let HasDropLines(ByVal RHS As Boolean)
	Property Get HasHiLoLines() As Boolean
	Property Let HasHiLoLines(ByVal RHS As Boolean)
	Property Get HasRadarAxisLabels() As Boolean
	Property Let HasRadarAxisLabels(ByVal RHS As Boolean)
	Property Get HasSeriesLines() As Boolean
	Property Let HasSeriesLines(ByVal RHS As Boolean)
	Property Get HasUpDownBars() As Boolean
	Property Let HasUpDownBars(ByVal RHS As Boolean)
	Property Get HiLoLines() As HiLoLines
	Property Get Index() As Long
	Property Get Overlap() As Long
	Property Let Overlap(ByVal RHS As Long)
	Property Get RadarAxisLabels() As TickLabels
	Function SeriesCollection(Optional ByVal Index As Variant) As Object
	Property Get SeriesLines() As SeriesLines
	Property Get SubType() As Long
	Property Let SubType(ByVal RHS As Long)
	Attribute SubType.VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Attribute Type.VB_MemberFlags = "40"
	Property Get UpBars() As UpBars
	Property Get VaryByCategories() As Boolean
	Property Let VaryByCategories(ByVal RHS As Boolean)
	Property Get SizeRepresents() As XlSizeRepresents
	Property Let SizeRepresents(ByVal RHS As XlSizeRepresents)
	Property Get BubbleScale() As Long
	Property Let BubbleScale(ByVal RHS As Long)
	Property Get ShowNegativeBubbles() As Boolean
	Property Let ShowNegativeBubbles(ByVal RHS As Boolean)
	Property Get SplitType() As XlChartSplitType
	Property Let SplitType(ByVal RHS As XlChartSplitType)
	Property Get SplitValue() As Variant
	Property Let SplitValue(ByVal RHS As Variant)
	Property Get SecondPlotSize() As Long
	Property Let SecondPlotSize(ByVal RHS As Long)
	Property Get Has3DShading() As Boolean
	Property Let Has3DShading(ByVal RHS As Boolean)
	Function FullCategoryCollection(Optional ByVal Index As Variant) As Object
	Function CategoryCollection(Optional ByVal Index As Variant) As Object
	Property Get BinsType() As XlBinsType
	Property Let BinsType(ByVal RHS As XlBinsType)
	Property Get BinWidthValue() As Double
	Property Let BinWidthValue(ByVal RHS As Double)
	Property Get BinsCountValue() As Long
	Property Let BinsCountValue(ByVal RHS As Long)
	Property Get BinsOverflowEnabled() As Boolean
	Property Let BinsOverflowEnabled(ByVal RHS As Boolean)
	Property Get BinsOverflowValue() As Double
	Property Let BinsOverflowValue(ByVal RHS As Double)
	Property Get BinsUnderflowEnabled() As Boolean
	Property Let BinsUnderflowEnabled(ByVal RHS As Boolean)
	Property Get BinsUnderflowValue() As Double
	Property Let BinsUnderflowValue(ByVal RHS As Double)
End Class

Class ChartGroups
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ChartGroup
	Function [_NewEnum]() As Any
End Class

Class Axes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As Axis
	Function [_NewEnum]() As Any
	Function [_Default](ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As Axis
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Points
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As Point
	Function [_NewEnum]() As Any
	Function [_Default](ByVal Index As Long) As Point
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Point
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant) As Variant
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function ClearFormats() As Variant
	Function Copy() As Variant
	Property Get DataLabel() As DataLabel
	Function Delete() As Variant
	Property Get Explosion() As Long
	Property Let Explosion(ByVal RHS As Long)
	Property Get HasDataLabel() As Boolean
	Property Let HasDataLabel(ByVal RHS As Boolean)
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get InvertIfNegative() As Boolean
	Property Let InvertIfNegative(ByVal RHS As Boolean)
	Property Get MarkerBackgroundColor() As Long
	Property Let MarkerBackgroundColor(ByVal RHS As Long)
	Property Get MarkerBackgroundColorIndex() As XlColorIndex
	Property Let MarkerBackgroundColorIndex(ByVal RHS As XlColorIndex)
	Property Get MarkerForegroundColor() As Long
	Property Let MarkerForegroundColor(ByVal RHS As Long)
	Property Get MarkerForegroundColorIndex() As XlColorIndex
	Property Let MarkerForegroundColorIndex(ByVal RHS As XlColorIndex)
	Property Get MarkerSize() As Long
	Property Let MarkerSize(ByVal RHS As Long)
	Property Get MarkerStyle() As XlMarkerStyle
	Property Let MarkerStyle(ByVal RHS As XlMarkerStyle)
	Function Paste() As Variant
	Property Get PictureType() As XlChartPictureType
	Property Let PictureType(ByVal RHS As XlChartPictureType)
	Property Get PictureUnit() As Long
	Property Let PictureUnit(ByVal RHS As Long)
	Attribute PictureUnit.VB_MemberFlags = "40"
	Function Select() As Variant
	Property Get ApplyPictToSides() As Boolean
	Property Let ApplyPictToSides(ByVal RHS As Boolean)
	Property Get ApplyPictToFront() As Boolean
	Property Let ApplyPictToFront(ByVal RHS As Boolean)
	Property Get ApplyPictToEnd() As Boolean
	Property Let ApplyPictToEnd(ByVal RHS As Boolean)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get SecondaryPlot() As Boolean
	Property Let SecondaryPlot(ByVal RHS As Boolean)
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Function ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant) As Variant
	Property Get Has3DEffect() As Boolean
	Property Let Has3DEffect(ByVal RHS As Boolean)
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
	Property Get Format() As ChartFormat
	Property Get Height() As Double
	Property Get Width() As Double
	Property Get Top() As Double
	Property Get Left() As Double
	Property Get Name() As String
	Function PieSliceLocation(ByVal loc As XlPieSliceLocation, Optional ByVal Index As XlPieSliceIndex) As Double
	Property Get IsTotal() As Boolean
	Property Let IsTotal(ByVal RHS As Boolean)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class Series
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant) As Variant
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Property Get AxisGroup() As XlAxisGroup
	Property Let AxisGroup(ByVal RHS As XlAxisGroup)
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function ClearFormats() As Variant
	Function Copy() As Variant
	Function DataLabels(Optional ByVal Index As Variant) As Object
	Function Delete() As Variant
	Function ErrorBar(ByVal Direction As XlErrorBarDirection, ByVal Include As XlErrorBarInclude, ByVal Type As XlErrorBarType, Optional ByVal Amount As Variant, Optional ByVal MinusValues As Variant) As Variant
	Property Get ErrorBars() As ErrorBars
	Property Get Explosion() As Long
	Property Let Explosion(ByVal RHS As Long)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get HasDataLabels() As Boolean
	Property Let HasDataLabels(ByVal RHS As Boolean)
	Property Get HasErrorBars() As Boolean
	Property Let HasErrorBars(ByVal RHS As Boolean)
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get InvertIfNegative() As Boolean
	Property Let InvertIfNegative(ByVal RHS As Boolean)
	Property Get MarkerBackgroundColor() As Long
	Property Let MarkerBackgroundColor(ByVal RHS As Long)
	Property Get MarkerBackgroundColorIndex() As XlColorIndex
	Property Let MarkerBackgroundColorIndex(ByVal RHS As XlColorIndex)
	Property Get MarkerForegroundColor() As Long
	Property Let MarkerForegroundColor(ByVal RHS As Long)
	Property Get MarkerForegroundColorIndex() As XlColorIndex
	Property Let MarkerForegroundColorIndex(ByVal RHS As XlColorIndex)
	Property Get MarkerSize() As Long
	Property Let MarkerSize(ByVal RHS As Long)
	Property Get MarkerStyle() As XlMarkerStyle
	Property Let MarkerStyle(ByVal RHS As XlMarkerStyle)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Function Paste() As Variant
	Property Get PictureType() As XlChartPictureType
	Property Let PictureType(ByVal RHS As XlChartPictureType)
	Property Get PictureUnit() As Long
	Property Let PictureUnit(ByVal RHS As Long)
	Attribute PictureUnit.VB_MemberFlags = "40"
	Property Get PlotOrder() As Long
	Property Let PlotOrder(ByVal RHS As Long)
	Function Points(Optional ByVal Index As Variant) As Object
	Function Select() As Variant
	Property Get Smooth() As Boolean
	Property Let Smooth(ByVal RHS As Boolean)
	Function Trendlines(Optional ByVal Index As Variant) As Object
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Property Get ChartType() As XlChartType
	Property Let ChartType(ByVal RHS As XlChartType)
	Sub ApplyCustomType(ByVal ChartType As XlChartType)
	Attribute ApplyCustomType.VB_MemberFlags = "40"
	Property Get Values() As Variant
	Property Let Values(ByVal RHS As Variant)
	Property Get XValues() As Variant
	Property Let XValues(ByVal RHS As Variant)
	Property Get BubbleSizes() As Variant
	Property Let BubbleSizes(ByVal RHS As Variant)
	Property Get BarShape() As XlBarShape
	Property Let BarShape(ByVal RHS As XlBarShape)
	Property Get ApplyPictToSides() As Boolean
	Property Let ApplyPictToSides(ByVal RHS As Boolean)
	Property Get ApplyPictToFront() As Boolean
	Property Let ApplyPictToFront(ByVal RHS As Boolean)
	Property Get ApplyPictToEnd() As Boolean
	Property Let ApplyPictToEnd(ByVal RHS As Boolean)
	Property Get Has3DEffect() As Boolean
	Property Let Has3DEffect(ByVal RHS As Boolean)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get HasLeaderLines() As Boolean
	Property Let HasLeaderLines(ByVal RHS As Boolean)
	Property Get LeaderLines() As LeaderLines
	Function ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant) As Variant
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
	Property Get Format() As ChartFormat
	Property Get PlotColorIndex() As Long
	Property Get InvertColor() As Long
	Property Let InvertColor(ByVal RHS As Long)
	Property Get InvertColorIndex() As Long
	Property Let InvertColorIndex(ByVal RHS As Long)
	Property Get IsFiltered() As Boolean
	Property Let IsFiltered(ByVal RHS As Boolean)
	Property Get ParentDataLabelOption() As XlParentDataLabelOptions
	Property Let ParentDataLabelOption(ByVal RHS As XlParentDataLabelOptions)
	Property Get QuartileCalculationInclusiveMedian() As Boolean
	Property Let QuartileCalculationInclusiveMedian(ByVal RHS As Boolean)
	Property Get ValueSortOrder() As XlValueSortOrder
	Property Let ValueSortOrder(ByVal RHS As XlValueSortOrder)
	Property Get GeoProjectionType() As XlGeoProjectionType
	Property Let GeoProjectionType(ByVal RHS As XlGeoProjectionType)
	Property Get GeoMappingLevel() As XlGeoMappingLevel
	Property Let GeoMappingLevel(ByVal RHS As XlGeoMappingLevel)
	Property Get RegionLabelOption() As XlRegionLabelOptions
	Property Let RegionLabelOption(ByVal RHS As XlRegionLabelOptions)
	Property Get SeriesColorGradientStyle() As XlSeriesColorGradientStyle
	Property Let SeriesColorGradientStyle(ByVal RHS As XlSeriesColorGradientStyle)
	Property Get SeriesColorMinGradientStop() As ChartSeriesGradientStopData
	Property Get SeriesColorMidGradientStop() As ChartSeriesGradientStopData
	Property Get SeriesColorMaxGradientStop() As ChartSeriesGradientStopData
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class SeriesCollection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Source As Variant, Optional ByVal Rowcol As XlRowCol, Optional ByVal SeriesLabels As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal Replace As Variant) As Series
	Property Get Count() As Long
	Function Extend(ByVal Source As Variant, Optional ByVal Rowcol As Variant, Optional ByVal CategoryLabels As Variant) As Variant
	Function Item(ByVal Index As Variant) As Series
	Function [_NewEnum]() As Any
	Function Paste(Optional ByVal Rowcol As XlRowCol, Optional ByVal SeriesLabels As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal Replace As Variant, Optional ByVal NewSeries As Variant) As Variant
	Function NewSeries() As Series
	Function [_Default](ByVal Index As Variant) As Series
	Attribute [_Default].VB_UserMemId = 0
End Class

Class DataLabel
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get Font() As Font
	Attribute Font.VB_MemberFlags = "40"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get AutoText() As Boolean
	Property Let AutoText(ByVal RHS As Boolean)
	Property Get NumberFormat() As String
	Property Let NumberFormat(ByVal RHS As String)
	Property Get NumberFormatLinked() As Boolean
	Property Let NumberFormatLinked(ByVal RHS As Boolean)
	Property Get NumberFormatLocal() As Variant
	Property Let NumberFormatLocal(ByVal RHS As Variant)
	Property Get ShowLegendKey() As Boolean
	Property Let ShowLegendKey(ByVal RHS As Boolean)
	Property Get Type() As Variant
	Property Let Type(ByVal RHS As Variant)
	Attribute Type.VB_MemberFlags = "40"
	Property Get Position() As XlDataLabelPosition
	Property Let Position(ByVal RHS As XlDataLabelPosition)
	Property Get ShowSeriesName() As Boolean
	Property Let ShowSeriesName(ByVal RHS As Boolean)
	Property Get ShowCategoryName() As Boolean
	Property Let ShowCategoryName(ByVal RHS As Boolean)
	Property Get ShowValue() As Boolean
	Property Let ShowValue(ByVal RHS As Boolean)
	Property Get ShowPercentage() As Boolean
	Property Let ShowPercentage(ByVal RHS As Boolean)
	Property Get ShowBubbleSize() As Boolean
	Property Let ShowBubbleSize(ByVal RHS As Boolean)
	Property Get Separator() As Variant
	Property Let Separator(ByVal RHS As Variant)
	Property Get Format() As ChartFormat
	Property Get [_Height]() As Double
	Attribute [_Height].VB_MemberFlags = "40"
	Property Get [_Width]() As Double
	Attribute [_Width].VB_MemberFlags = "40"
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get ShowRange() As Boolean
	Property Let ShowRange(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class DataLabels
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Sub [_Dummy9]()
	Attribute [_Dummy9].VB_MemberFlags = "41"
	Sub [_Dummy10]()
	Attribute [_Dummy10].VB_MemberFlags = "41"
	Property Get Font() As Font
	Attribute Font.VB_MemberFlags = "40"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Sub [_Dummy13]()
	Attribute [_Dummy13].VB_MemberFlags = "41"
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Sub [_Dummy16]()
	Attribute [_Dummy16].VB_MemberFlags = "41"
	Sub [_Dummy17]()
	Attribute [_Dummy17].VB_MemberFlags = "41"
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get AutoText() As Boolean
	Property Let AutoText(ByVal RHS As Boolean)
	Property Get NumberFormat() As String
	Property Let NumberFormat(ByVal RHS As String)
	Property Get NumberFormatLinked() As Boolean
	Property Let NumberFormatLinked(ByVal RHS As Boolean)
	Property Get NumberFormatLocal() As Variant
	Property Let NumberFormatLocal(ByVal RHS As Variant)
	Property Get ShowLegendKey() As Boolean
	Property Let ShowLegendKey(ByVal RHS As Boolean)
	Property Get Type() As Variant
	Property Let Type(ByVal RHS As Variant)
	Attribute Type.VB_MemberFlags = "40"
	Property Get Position() As XlDataLabelPosition
	Property Let Position(ByVal RHS As XlDataLabelPosition)
	Property Get ShowSeriesName() As Boolean
	Property Let ShowSeriesName(ByVal RHS As Boolean)
	Property Get ShowCategoryName() As Boolean
	Property Let ShowCategoryName(ByVal RHS As Boolean)
	Property Get ShowValue() As Boolean
	Property Let ShowValue(ByVal RHS As Boolean)
	Property Get ShowPercentage() As Boolean
	Property Let ShowPercentage(ByVal RHS As Boolean)
	Property Get ShowBubbleSize() As Boolean
	Property Let ShowBubbleSize(ByVal RHS As Boolean)
	Property Get Separator() As Variant
	Property Let Separator(ByVal RHS As Variant)
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As DataLabel
	Function [_NewEnum]() As Any
	Function [_Default](ByVal Index As Variant) As DataLabel
	Attribute [_Default].VB_UserMemId = 0
	Property Get Format() As ChartFormat
	Sub Propagate(ByVal Index As Variant)
	Property Get ShowRange() As Boolean
	Property Let ShowRange(ByVal RHS As Boolean)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class LegendEntry
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Delete() As Variant
	Property Get Font() As Font
	Property Get Index() As Long
	Property Get LegendKey() As LegendKey
	Function Select() As Variant
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Left() As Double
	Property Get Top() As Double
	Property Get Width() As Double
	Property Get Height() As Double
	Property Get Format() As ChartFormat
End Class

Class LegendEntries
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As LegendEntry
	Function [_NewEnum]() As Any
	Function [_Default](ByVal Index As Variant) As LegendEntry
	Attribute [_Default].VB_UserMemId = 0
End Class

Class LegendKey
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function ClearFormats() As Variant
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get InvertIfNegative() As Boolean
	Property Let InvertIfNegative(ByVal RHS As Boolean)
	Property Get MarkerBackgroundColor() As Long
	Property Let MarkerBackgroundColor(ByVal RHS As Long)
	Property Get MarkerBackgroundColorIndex() As XlColorIndex
	Property Let MarkerBackgroundColorIndex(ByVal RHS As XlColorIndex)
	Property Get MarkerForegroundColor() As Long
	Property Let MarkerForegroundColor(ByVal RHS As Long)
	Property Get MarkerForegroundColorIndex() As XlColorIndex
	Property Let MarkerForegroundColorIndex(ByVal RHS As XlColorIndex)
	Property Get MarkerSize() As Long
	Property Let MarkerSize(ByVal RHS As Long)
	Property Get MarkerStyle() As XlMarkerStyle
	Property Let MarkerStyle(ByVal RHS As XlMarkerStyle)
	Property Get PictureType() As Long
	Property Let PictureType(ByVal RHS As Long)
	Property Get PictureUnit() As Long
	Property Let PictureUnit(ByVal RHS As Long)
	Attribute PictureUnit.VB_MemberFlags = "40"
	Function Select() As Variant
	Attribute Select.VB_MemberFlags = "40"
	Property Get Smooth() As Boolean
	Property Let Smooth(ByVal RHS As Boolean)
	Property Get Left() As Double
	Property Get Top() As Double
	Property Get Width() As Double
	Property Get Height() As Double
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
	Property Get Format() As ChartFormat
End Class

Class Trendlines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Type As XlTrendlineType, Optional ByVal Order As Variant, Optional ByVal Period As Variant, Optional ByVal Forward As Variant, Optional ByVal Backward As Variant, Optional ByVal Intercept As Variant, Optional ByVal DisplayEquation As Variant, Optional ByVal DisplayRSquared As Variant, Optional ByVal Name As Variant) As Trendline
	Property Get Count() As Long
	Function Item(Optional ByVal Index As Variant) As Trendline
	Function [_NewEnum]() As Any
	Function [_Default](Optional ByVal Index As Variant) As Trendline
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Trendline
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Backward() As Long
	Property Let Backward(ByVal RHS As Long)
	Attribute Backward.VB_MemberFlags = "40"
	Property Get Border() As Border
	Function ClearFormats() As Variant
	Property Get DataLabel() As DataLabel
	Function Delete() As Variant
	Property Get DisplayEquation() As Boolean
	Property Let DisplayEquation(ByVal RHS As Boolean)
	Property Get DisplayRSquared() As Boolean
	Property Let DisplayRSquared(ByVal RHS As Boolean)
	Property Get Forward() As Long
	Property Let Forward(ByVal RHS As Long)
	Attribute Forward.VB_MemberFlags = "40"
	Property Get Index() As Long
	Property Get Intercept() As Double
	Property Let Intercept(ByVal RHS As Double)
	Property Get InterceptIsAuto() As Boolean
	Property Let InterceptIsAuto(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get NameIsAuto() As Boolean
	Property Let NameIsAuto(ByVal RHS As Boolean)
	Property Get Order() As Long
	Property Let Order(ByVal RHS As Long)
	Property Get Period() As Long
	Property Let Period(ByVal RHS As Long)
	Function Select() As Variant
	Property Get Type() As XlTrendlineType
	Property Let Type(ByVal RHS As XlTrendlineType)
	Property Get Backward2() As Double
	Property Let Backward2(ByVal RHS As Double)
	Property Get Forward2() As Double
	Property Let Forward2(ByVal RHS As Double)
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class Corners
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get Name() As String
	Attribute Name.VB_MemberFlags = "40"
	Function Select() As Variant
	Attribute Select.VB_MemberFlags = "40"
End Class

Class SeriesLines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Function Delete() As Variant
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class HiLoLines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Function Delete() As Variant
	Property Get Format() As ChartFormat
End Class

Class Gridlines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Function Delete() As Variant
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class DropLines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Function Delete() As Variant
	Property Get Format() As ChartFormat
End Class

Class LeaderLines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Border() As Border
	Sub Delete()
	Sub Select()
	Property Get Format() As ChartFormat
End Class

Class UpBars
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class DownBars
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class Floor
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function ClearFormats() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get PictureType() As Variant
	Property Let PictureType(ByVal RHS As Variant)
	Sub Paste()
	Property Get Thickness() As Long
	Property Let Thickness(ByVal RHS As Long)
	Property Get Format() As ChartFormat
End Class

Class Walls
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function ClearFormats() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get PictureType() As Variant
	Property Let PictureType(ByVal RHS As Variant)
	Sub Paste()
	Property Get PictureUnit() As Variant
	Property Let PictureUnit(ByVal RHS As Variant)
	Property Get Thickness() As Long
	Property Let Thickness(ByVal RHS As Long)
	Property Get Format() As ChartFormat
End Class

Class TickLabels
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Delete() As Variant
	Property Get Font() As Font
	Property Get Name() As String
	Property Get NumberFormat() As String
	Property Let NumberFormat(ByVal RHS As String)
	Property Get NumberFormatLinked() As Boolean
	Property Let NumberFormatLinked(ByVal RHS As Boolean)
	Property Get NumberFormatLocal() As Variant
	Property Let NumberFormatLocal(ByVal RHS As Variant)
	Property Get Orientation() As XlTickLabelOrientation
	Property Let Orientation(ByVal RHS As XlTickLabelOrientation)
	Function Select() As Variant
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Depth() As Long
	Property Get Offset() As Long
	Property Let Offset(ByVal RHS As Long)
	Property Get Alignment() As Long
	Property Let Alignment(ByVal RHS As Long)
	Property Get MultiLevel() As Boolean
	Property Let MultiLevel(ByVal RHS As Boolean)
	Property Get Format() As ChartFormat
End Class

Class PlotArea
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function ClearFormats() As Variant
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get [_InsideLeft]() As Double
	Attribute [_InsideLeft].VB_MemberFlags = "40"
	Property Get [_InsideTop]() As Double
	Attribute [_InsideTop].VB_MemberFlags = "40"
	Property Get [_InsideWidth]() As Double
	Attribute [_InsideWidth].VB_MemberFlags = "40"
	Property Get [_InsideHeight]() As Double
	Attribute [_InsideHeight].VB_MemberFlags = "40"
	Property Get InsideLeft() As Double
	Property Let InsideLeft(ByVal RHS As Double)
	Property Get InsideTop() As Double
	Property Let InsideTop(ByVal RHS As Double)
	Property Get InsideWidth() As Double
	Property Let InsideWidth(ByVal RHS As Double)
	Property Get InsideHeight() As Double
	Property Let InsideHeight(ByVal RHS As Double)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class ChartArea
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Clear() As Variant
	Function [_ClearContents]() As Variant
	Attribute [_ClearContents].VB_MemberFlags = "40"
	Function Copy() As Variant
	Property Get Font() As Font
	Attribute Font.VB_MemberFlags = "40"
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function ClearFormats() As Variant
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Format() As ChartFormat
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Function ClearContents() As Variant
End Class

Class Legend
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Font() As Font
	Attribute Font.VB_MemberFlags = "40"
	Function LegendEntries(Optional ByVal Index As Variant) As Object
	Property Get Position() As XlLegendPosition
	Property Let Position(ByVal RHS As XlLegendPosition)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function Clear() As Variant
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class ErrorBars
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Function Delete() As Variant
	Function ClearFormats() As Variant
	Property Get EndStyle() As XlEndStyleCap
	Property Let EndStyle(ByVal RHS As XlEndStyleCap)
	Property Get Format() As ChartFormat
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class DataTable
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ShowLegendKey() As Boolean
	Property Let ShowLegendKey(ByVal RHS As Boolean)
	Property Get HasBorderHorizontal() As Boolean
	Property Let HasBorderHorizontal(ByVal RHS As Boolean)
	Property Get HasBorderVertical() As Boolean
	Property Let HasBorderVertical(ByVal RHS As Boolean)
	Property Get HasBorderOutline() As Boolean
	Property Let HasBorderOutline(ByVal RHS As Boolean)
	Property Get Border() As Border
	Property Get Font() As Font
	Sub Select()
	Sub Delete()
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Format() As ChartFormat
End Class

Class Phonetic
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get CharacterType() As Long
	Property Let CharacterType(ByVal RHS As Long)
	Property Get Alignment() As Long
	Property Let Alignment(ByVal RHS As Long)
	Property Get Font() As Font
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
End Class

Class Shape
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Apply()
	Sub Delete()
	Function Duplicate() As Shape
	Sub Flip(ByVal FlipCmd As Office.MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Sub PickUp()
	Sub RerouteConnections()
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Variant)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Variant)
	Sub Select(Optional ByVal Replace As Variant)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As Office.MsoZOrderCmd)
	Property Get Adjustments() As Adjustments
	Property Get TextFrame() As TextFrame
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
	Property Get Callout() As CalloutFormat
	Property Get ConnectionSiteCount() As Long
	Property Get Connector() As Office.MsoTriState
	Property Get ConnectorFormat() As ConnectorFormat
	Property Get Fill() As FillFormat
	Property Get GroupItems() As GroupShapes
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HorizontalFlip() As Office.MsoTriState
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Line() As LineFormat
	Property Get LockAspectRatio() As Office.MsoTriState
	Property Let LockAspectRatio(ByVal RHS As Office.MsoTriState)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Nodes() As ShapeNodes
	Property Get Rotation() As Single
	Property Let Rotation(ByVal RHS As Single)
	Property Get PictureFormat() As PictureFormat
	Property Get Shadow() As ShadowFormat
	Property Get TextEffect() As TextEffectFormat
	Property Get ThreeD() As ThreeDFormat
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Type() As Office.MsoShapeType
	Property Get VerticalFlip() As Office.MsoTriState
	Property Get Vertices() As Variant
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get ZOrderPosition() As Long
	Property Get Hyperlink() As Hyperlink
	Property Get BlackWhiteMode() As Office.MsoBlackWhiteMode
	Property Let BlackWhiteMode(ByVal RHS As Office.MsoBlackWhiteMode)
	Property Get DrawingObject() As Object
	Attribute DrawingObject.VB_MemberFlags = "40"
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get TopLeftCell() As Range
	Property Get BottomRightCell() As Range
	Property Get Placement() As XlPlacement
	Property Let Placement(ByVal RHS As XlPlacement)
	Sub Copy()
	Sub Cut()
	Sub CopyPicture(Optional ByVal Appearance As Variant, Optional ByVal Format As Variant)
	Property Get ControlFormat() As ControlFormat
	Property Get LinkFormat() As LinkFormat
	Property Get OLEFormat() As OLEFormat
	Property Get FormControlType() As XlFormControl
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get Script() As Office.Script
	Attribute Script.VB_MemberFlags = "40"
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As Office.MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get Diagram() As Diagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagram() As Office.MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Child() As Office.MsoTriState
	Property Get ParentGroup() As Shape
	Property Get CanvasItems() As Office.CanvasShapes
	Attribute CanvasItems.VB_MemberFlags = "40"
	Property Get ID() As Long
	Sub CanvasCropLeft(ByVal Increment As Single)
	Attribute CanvasCropLeft.VB_MemberFlags = "40"
	Sub CanvasCropTop(ByVal Increment As Single)
	Attribute CanvasCropTop.VB_MemberFlags = "40"
	Sub CanvasCropRight(ByVal Increment As Single)
	Attribute CanvasCropRight.VB_MemberFlags = "40"
	Sub CanvasCropBottom(ByVal Increment As Single)
	Attribute CanvasCropBottom.VB_MemberFlags = "40"
	Property Get Chart() As Chart
	Property Get HasChart() As Office.MsoTriState
	Property Get TextFrame2() As TextFrame2
	Property Get ShapeStyle() As Office.MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As Office.MsoShapeStyleIndex)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get SoftEdge() As Office.SoftEdgeFormat
	Property Get Glow() As Office.GlowFormat
	Property Get Reflection() As Office.ReflectionFormat
	Property Get HasSmartArt() As Office.MsoTriState
	Property Get SmartArt() As Office.SmartArt
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get GraphicStyle() As Office.MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As Office.MsoGraphicStyleIndex)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As Office.MsoTriState
	Property Let Decorative(ByVal RHS As Office.MsoTriState)
	Sub PlacePictureInCell()
End Class

Class Shapes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Function [_Default](ByVal Index As Variant) As Shape
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function AddCallout(ByVal Type As Office.MsoCalloutType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddConnector(ByVal Type As Office.MsoConnectorType, ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddCurve(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddLabel(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddPicture(ByVal Filename As String, ByVal LinkToFile As Office.MsoTriState, ByVal SaveWithDocument As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddPolyline(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddShape(ByVal Type As Office.MsoAutoShapeType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddTextEffect(ByVal PresetTextEffect As Office.MsoPresetTextEffect, ByVal Text As String, ByVal FontName As String, ByVal FontSize As Single, ByVal FontBold As Office.MsoTriState, ByVal FontItalic As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single) As Shape
	Function AddTextbox(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function BuildFreeform(ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single) As FreeformBuilder
	Property Get Range(ByVal Index As Variant) As ShapeRange
	Sub SelectAll()
	Function AddFormControl(ByVal Type As XlFormControl, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long) As Shape
	Function AddOLEObject(Optional ByVal ClassType As Variant, Optional ByVal Filename As Variant, Optional ByVal Link As Variant, Optional ByVal DisplayAsIcon As Variant, Optional ByVal IconFileName As Variant, Optional ByVal IconIndex As Variant, Optional ByVal IconLabel As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Shape
	Function AddDiagram(ByVal Type As Office.MsoDiagramType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Attribute AddDiagram.VB_MemberFlags = "40"
	Function AddCanvas(ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Attribute AddCanvas.VB_MemberFlags = "40"
	Function AddChart(Optional ByVal XlChartType As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Shape
	Attribute AddChart.VB_MemberFlags = "40"
	Function AddSmartArt(ByVal Layout As Office.SmartArtLayout, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Shape
	Function AddChart2(Optional ByVal Style As Variant, Optional ByVal XlChartType As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant, Optional ByVal NewLayout As Variant) As Shape
	Function AddPicture2(ByVal Filename As String, ByVal LinkToFile As Office.MsoTriState, ByVal SaveWithDocument As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, ByVal Compress As Office.MsoPictureCompress) As Shape
	Function Add3DModel(ByVal Filename As String, Optional ByVal LinkToFile As Variant, Optional ByVal SaveWithDocument As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Shape
End Class

Class ShapeRange
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Function [_Default](ByVal Index As Variant) As Shape
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Align(ByVal AlignCmd As Office.MsoAlignCmd, ByVal RelativeTo As Office.MsoTriState)
	Sub Apply()
	Sub Delete()
	Sub Distribute(ByVal DistributeCmd As Office.MsoDistributeCmd, ByVal RelativeTo As Office.MsoTriState)
	Function Duplicate() As ShapeRange
	Sub Flip(ByVal FlipCmd As Office.MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Function Group() As Shape
	Sub PickUp()
	Sub RerouteConnections()
	Function Regroup() As Shape
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Variant)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Variant)
	Sub Select(Optional ByVal Replace As Variant)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As Office.MsoZOrderCmd)
	Property Get Adjustments() As Adjustments
	Property Get TextFrame() As TextFrame
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
	Property Get Callout() As CalloutFormat
	Property Get ConnectionSiteCount() As Long
	Property Get Connector() As Office.MsoTriState
	Property Get ConnectorFormat() As ConnectorFormat
	Property Get Fill() As FillFormat
	Property Get GroupItems() As GroupShapes
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HorizontalFlip() As Office.MsoTriState
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Line() As LineFormat
	Property Get LockAspectRatio() As Office.MsoTriState
	Property Let LockAspectRatio(ByVal RHS As Office.MsoTriState)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Nodes() As ShapeNodes
	Property Get Rotation() As Single
	Property Let Rotation(ByVal RHS As Single)
	Property Get PictureFormat() As PictureFormat
	Property Get Shadow() As ShadowFormat
	Property Get TextEffect() As TextEffectFormat
	Property Get ThreeD() As ThreeDFormat
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Type() As Office.MsoShapeType
	Property Get VerticalFlip() As Office.MsoTriState
	Property Get Vertices() As Variant
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get ZOrderPosition() As Long
	Property Get BlackWhiteMode() As Office.MsoBlackWhiteMode
	Property Let BlackWhiteMode(ByVal RHS As Office.MsoBlackWhiteMode)
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As Office.MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get Diagram() As Diagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagram() As Office.MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Child() As Office.MsoTriState
	Property Get ParentGroup() As Shape
	Property Get CanvasItems() As Office.CanvasShapes
	Attribute CanvasItems.VB_MemberFlags = "40"
	Property Get ID() As Long
	Sub CanvasCropLeft(ByVal Increment As Single)
	Attribute CanvasCropLeft.VB_MemberFlags = "40"
	Sub CanvasCropTop(ByVal Increment As Single)
	Attribute CanvasCropTop.VB_MemberFlags = "40"
	Sub CanvasCropRight(ByVal Increment As Single)
	Attribute CanvasCropRight.VB_MemberFlags = "40"
	Sub CanvasCropBottom(ByVal Increment As Single)
	Attribute CanvasCropBottom.VB_MemberFlags = "40"
	Property Get Chart() As Chart
	Property Get HasChart() As Office.MsoTriState
	Property Get TextFrame2() As TextFrame2
	Property Get ShapeStyle() As Office.MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As Office.MsoShapeStyleIndex)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get SoftEdge() As Office.SoftEdgeFormat
	Property Get Glow() As Office.GlowFormat
	Property Get Reflection() As Office.ReflectionFormat
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get GraphicStyle() As Office.MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As Office.MsoGraphicStyleIndex)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As Office.MsoTriState
	Property Let Decorative(ByVal RHS As Office.MsoTriState)
End Class

Class GroupShapes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Function [_Default](ByVal Index As Variant) As Shape
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Range(ByVal Index As Variant) As ShapeRange
End Class

Class TextFrame
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get MarginBottom() As Single
	Property Let MarginBottom(ByVal RHS As Single)
	Property Get MarginLeft() As Single
	Property Let MarginLeft(ByVal RHS As Single)
	Property Get MarginRight() As Single
	Property Let MarginRight(ByVal RHS As Single)
	Property Get MarginTop() As Single
	Property Let MarginTop(ByVal RHS As Single)
	Property Get Orientation() As Office.MsoTextOrientation
	Property Let Orientation(ByVal RHS As Office.MsoTextOrientation)
	Function Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get HorizontalAlignment() As XlHAlign
	Property Let HorizontalAlignment(ByVal RHS As XlHAlign)
	Property Get VerticalAlignment() As XlVAlign
	Property Let VerticalAlignment(ByVal RHS As XlVAlign)
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoMargins() As Boolean
	Property Let AutoMargins(ByVal RHS As Boolean)
	Property Get VerticalOverflow() As XlOartVerticalOverflow
	Property Let VerticalOverflow(ByVal RHS As XlOartVerticalOverflow)
	Property Get HorizontalOverflow() As XlOartHorizontalOverflow
	Property Let HorizontalOverflow(ByVal RHS As XlOartHorizontalOverflow)
End Class

Class ConnectorFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub BeginConnect(ByVal ConnectedShape As Shape, ByVal ConnectionSite As Long)
	Sub BeginDisconnect()
	Sub EndConnect(ByVal ConnectedShape As Shape, ByVal ConnectionSite As Long)
	Sub EndDisconnect()
	Property Get BeginConnected() As Office.MsoTriState
	Property Get BeginConnectedShape() As Shape
	Property Get BeginConnectionSite() As Long
	Property Get EndConnected() As Office.MsoTriState
	Property Get EndConnectedShape() As Shape
	Property Get EndConnectionSite() As Long
	Property Get Type() As Office.MsoConnectorType
	Property Let Type(ByVal RHS As Office.MsoConnectorType)
End Class

Class FreeformBuilder
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub AddNodes(ByVal SegmentType As Office.MsoSegmentType, ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single, Optional ByVal X2 As Variant, Optional ByVal Y2 As Variant, Optional ByVal X3 As Variant, Optional ByVal Y3 As Variant)
	Function ConvertToShape() As Shape
End Class

Class ControlFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub AddItem(ByVal Text As String, Optional ByVal Index As Variant)
	Sub RemoveAllItems()
	Sub RemoveItem(ByVal Index As Long, Optional ByVal Count As Variant)
	Property Get DropDownLines() As Long
	Property Let DropDownLines(ByVal RHS As Long)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get LargeChange() As Long
	Property Let LargeChange(ByVal RHS As Long)
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Function List(Optional ByVal Index As Variant) As Variant
	Property Get ListCount() As Long
	Property Let ListCount(ByVal RHS As Long)
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Property Get LockedText() As Boolean
	Property Let LockedText(ByVal RHS As Boolean)
	Property Get Max() As Long
	Property Let Max(ByVal RHS As Long)
	Property Get Min() As Long
	Property Let Min(ByVal RHS As Long)
	Property Get MultiSelect() As Long
	Property Let MultiSelect(ByVal RHS As Long)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Property Get SmallChange() As Long
	Property Let SmallChange(ByVal RHS As Long)
	Property Get [_Default]() As Long
	Property Let [_Default](ByVal RHS As Long)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
End Class

Class OLEFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Activate()
	Property Get Object() As Object
	Property Get progID() As String
	Sub Verb(Optional ByVal Verb As Variant)
End Class

Class LinkFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get AutoUpdate() As Boolean
	Property Let AutoUpdate(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Sub Update()
End Class

Class PublishObjects
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal SourceType As XlSourceType, ByVal Filename As String, Optional ByVal Sheet As Variant, Optional ByVal Source As Variant, Optional ByVal HtmlType As Variant, Optional ByVal DivID As Variant, Optional ByVal Title As Variant) As PublishObject
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As PublishObject
	Property Get [_Default](ByVal Index As Variant) As PublishObject
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Delete()
	Sub Publish()
End Class

Class OLEDBError
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get SqlState() As String
	Property Get ErrorString() As String
	Property Get Native() As Long
	Property Get Number() As Long
	Property Get Stage() As Long
End Class

Class OLEDBErrors
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As OLEDBError
	Property Get [_Default](ByVal Index As Long) As OLEDBError
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
End Class

Class Phonetics
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Start() As Long
	Property Get Length() As Long
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get CharacterType() As Long
	Property Let CharacterType(ByVal RHS As Long)
	Property Get Alignment() As Long
	Property Let Alignment(ByVal RHS As Long)
	Property Get Font() As Font
	Property Get Item(ByVal Index As Long) As Object
	Sub Delete()
	Sub Add(ByVal Start As Long, ByVal Length As Long, ByVal Text As String)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get [_Default](ByVal Index As Long) As Object
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class PivotLayout
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ColumnFields(Optional ByVal Index As Variant) As Object
	Attribute ColumnFields.VB_MemberFlags = "40"
	Property Get DataFields(Optional ByVal Index As Variant) As Object
	Attribute DataFields.VB_MemberFlags = "40"
	Property Get PageFields(Optional ByVal Index As Variant) As Object
	Attribute PageFields.VB_MemberFlags = "40"
	Property Get RowFields(Optional ByVal Index As Variant) As Object
	Attribute RowFields.VB_MemberFlags = "40"
	Property Get HiddenFields(Optional ByVal Index As Variant) As Object
	Attribute HiddenFields.VB_MemberFlags = "40"
	Property Get VisibleFields(Optional ByVal Index As Variant) As Object
	Attribute VisibleFields.VB_MemberFlags = "40"
	Property Get PivotFields(Optional ByVal Index As Variant) As Object
	Attribute PivotFields.VB_MemberFlags = "40"
	Property Get CubeFields() As CubeFields
	Attribute CubeFields.VB_MemberFlags = "40"
	Property Get PivotCache() As PivotCache
	Attribute PivotCache.VB_MemberFlags = "40"
	Property Get PivotTable() As PivotTable
	Property Get InnerDetail() As String
	Property Let InnerDetail(ByVal RHS As String)
	Attribute InnerDetail.VB_MemberFlags = "40"
	Sub AddFields(Optional ByVal RowFields As Variant, Optional ByVal ColumnFields As Variant, Optional ByVal PageFields As Variant, Optional ByVal AppendField As Variant)
	Attribute AddFields.VB_MemberFlags = "40"
End Class

Class DisplayUnitLabel
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As Border
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get Font() As Font
	Attribute Font.VB_MemberFlags = "40"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Sub [_Dummy21]()
	Attribute [_Dummy21].VB_MemberFlags = "41"
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As ChartFormat
	Property Get Height() As Double
	Property Get Width() As Double
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class CellFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Borders() As Borders
	Property Set Borders(ByVal RHS As Borders)
	Property Get Font() As Font
	Property Set Font(ByVal RHS As Font)
	Property Get Interior() As Interior
	Property Set Interior(ByVal RHS As Interior)
	Property Get NumberFormat() As Variant
	Property Let NumberFormat(ByVal RHS As Variant)
	Property Get NumberFormatLocal() As Variant
	Property Let NumberFormatLocal(ByVal RHS As Variant)
	Property Get AddIndent() As Variant
	Property Let AddIndent(ByVal RHS As Variant)
	Property Get IndentLevel() As Variant
	Property Let IndentLevel(ByVal RHS As Variant)
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get VerticalAlignment() As Variant
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get ShrinkToFit() As Variant
	Property Let ShrinkToFit(ByVal RHS As Variant)
	Property Get WrapText() As Variant
	Property Let WrapText(ByVal RHS As Variant)
	Property Get Locked() As Variant
	Property Let Locked(ByVal RHS As Variant)
	Property Get FormulaHidden() As Variant
	Property Let FormulaHidden(ByVal RHS As Variant)
	Property Get MergeCells() As Variant
	Property Let MergeCells(ByVal RHS As Variant)
	Sub Clear()
End Class

Class UsedObjects
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As Object
End Class

Class CustomProperties
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Name As String, ByVal Value As Variant) As CustomProperty
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As CustomProperty
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As CustomProperty
	Property Get [_NewEnum]() As Any
End Class

Class CustomProperty
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Property Get [_Default]() As Variant
	Attribute [_Default].VB_UserMemId = 0
	Sub Delete()
End Class

Class CalculatedMembers
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As CalculatedMember
	Property Get [_Default](ByVal Index As Variant) As CalculatedMember
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function [_Add](ByVal Name As String, ByVal Formula As String, Optional ByVal SolveOrder As Variant, Optional ByVal Type As Variant) As CalculatedMember
	Attribute [_Add].VB_MemberFlags = "40"
	Function Add(ByVal Name As String, ByVal Formula As Variant, Optional ByVal SolveOrder As Variant, Optional ByVal Type As Variant, Optional ByVal Dynamic As Variant, Optional ByVal DisplayFolder As Variant, Optional ByVal HierarchizeDistinct As Variant) As CalculatedMember
	Function AddCalculatedMember(ByVal Name As String, ByVal Formula As Variant, Optional ByVal SolveOrder As Variant, Optional ByVal Type As Variant, Optional ByVal DisplayFolder As Variant, Optional ByVal MeasureGroup As Variant, Optional ByVal ParentHierarchy As Variant, Optional ByVal ParentMember As Variant, Optional ByVal NumberFormat As Variant) As CalculatedMember
End Class

Class CalculatedMember
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Formula() As String
	Property Get SourceName() As String
	Property Get SolveOrder() As Long
	Property Get IsValid() As Boolean
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Sub Delete()
	Property Get Type() As XlCalculatedMemberType
	Property Get Dynamic() As Boolean
	Property Get DisplayFolder() As String
	Property Get HierarchizeDistinct() As Boolean
	Property Let HierarchizeDistinct(ByVal RHS As Boolean)
	Property Get FlattenHierarchies() As Boolean
	Property Let FlattenHierarchies(ByVal RHS As Boolean)
	Property Get MeasureGroup() As String
	Property Get ParentHierarchy() As String
	Property Get ParentMember() As String
	Property Get NumberFormat() As XlCalcMemNumberFormatType
End Class

Class Watches
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Source As Variant) As Watch
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As Watch
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As Watch
	Property Get [_NewEnum]() As Any
	Sub Delete()
End Class

Class Watch
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Delete()
	Property Get Source() As Variant
End Class

Class PivotCell
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get PivotCellType() As XlPivotCellType
	Property Get PivotTable() As PivotTable
	Property Get DataField() As PivotField
	Property Get PivotField() As PivotField
	Property Get PivotItem() As PivotItem
	Property Get RowItems() As PivotItemList
	Property Get ColumnItems() As PivotItemList
	Property Get Range() As Range
	Property Get Dummy18() As String
	Attribute Dummy18.VB_MemberFlags = "40"
	Property Get CustomSubtotalFunction() As XlConsolidationFunction
	Property Get PivotRowLine() As PivotLine
	Property Get PivotColumnLine() As PivotLine
	Sub AllocateChange()
	Sub DiscardChange()
	Property Get DataSourceValue() As Variant
	Property Get CellChanged() As XlCellChangedState
	Property Get MDX() As String
	Property Get ServerActions() As Actions
End Class

Class Graphic
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Brightness() As Single
	Property Let Brightness(ByVal RHS As Single)
	Property Get ColorType() As Office.MsoPictureColorType
	Property Let ColorType(ByVal RHS As Office.MsoPictureColorType)
	Property Get Contrast() As Single
	Property Let Contrast(ByVal RHS As Single)
	Property Get CropBottom() As Single
	Property Let CropBottom(ByVal RHS As Single)
	Property Get CropLeft() As Single
	Property Let CropLeft(ByVal RHS As Single)
	Property Get CropRight() As Single
	Property Let CropRight(ByVal RHS As Single)
	Property Get CropTop() As Single
	Property Let CropTop(ByVal RHS As Single)
	Property Get Filename() As String
	Property Let Filename(ByVal RHS As String)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get LockAspectRatio() As Office.MsoTriState
	Property Let LockAspectRatio(ByVal RHS As Office.MsoTriState)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
End Class

Class AutoRecover
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Time() As Long
	Property Let Time(ByVal RHS As Long)
	Property Get Path() As String
	Property Let Path(ByVal RHS As String)
End Class

Class ErrorCheckingOptions
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BackgroundChecking() As Boolean
	Property Let BackgroundChecking(ByVal RHS As Boolean)
	Property Get IndicatorColorIndex() As XlColorIndex
	Property Let IndicatorColorIndex(ByVal RHS As XlColorIndex)
	Property Get EvaluateToError() As Boolean
	Property Let EvaluateToError(ByVal RHS As Boolean)
	Property Get TextDate() As Boolean
	Property Let TextDate(ByVal RHS As Boolean)
	Property Get NumberAsText() As Boolean
	Property Let NumberAsText(ByVal RHS As Boolean)
	Property Get InconsistentFormula() As Boolean
	Property Let InconsistentFormula(ByVal RHS As Boolean)
	Property Get OmittedCells() As Boolean
	Property Let OmittedCells(ByVal RHS As Boolean)
	Property Get UnlockedFormulaCells() As Boolean
	Property Let UnlockedFormulaCells(ByVal RHS As Boolean)
	Property Get EmptyCellReferences() As Boolean
	Property Let EmptyCellReferences(ByVal RHS As Boolean)
	Property Get ListDataValidation() As Boolean
	Property Let ListDataValidation(ByVal RHS As Boolean)
	Property Get InconsistentTableFormula() As Boolean
	Property Let InconsistentTableFormula(ByVal RHS As Boolean)
	Property Get MisleadingNumberFormats() As Boolean
	Property Let MisleadingNumberFormats(ByVal RHS As Boolean)
	Property Get OutdatedLinkedDataType() As Boolean
	Property Let OutdatedLinkedDataType(ByVal RHS As Boolean)
	Attribute OutdatedLinkedDataType.VB_MemberFlags = "40"
End Class

Class Errors
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As Error
	Property Get [_Default](ByVal Index As Variant) As Error
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Error
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Value() As Boolean
	Property Get Ignore() As Boolean
	Property Let Ignore(ByVal RHS As Boolean)
End Class

Class SmartTagAction
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Sub Execute()
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Type() As XlSmartTagControlType
	Property Get PresentInPane() As Boolean
	Property Get ExpandHelp() As Boolean
	Property Let ExpandHelp(ByVal RHS As Boolean)
	Property Get CheckboxState() As Boolean
	Property Let CheckboxState(ByVal RHS As Boolean)
	Property Get TextboxText() As String
	Property Let TextboxText(ByVal RHS As String)
	Property Get ListSelection() As Long
	Property Let ListSelection(ByVal RHS As Long)
	Property Get RadioGroupSelection() As Long
	Property Let RadioGroupSelection(ByVal RHS As Long)
	Property Get ActiveXControl() As Object
End Class

Class SmartTagActions
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As SmartTagAction
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As SmartTagAction
	Property Get [_NewEnum]() As Any
End Class

Class SmartTag
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get DownloadURL() As String
	Property Get Name() As String
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get XML() As String
	Property Get Range() As Range
	Sub Delete()
	Property Get SmartTagActions() As SmartTagActions
	Property Get Properties() As CustomProperties
End Class

Class SmartTags
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal SmartTagType As String) As SmartTag
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As SmartTag
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class SmartTagRecognizer
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get progID() As String
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get FullName() As String
End Class

Class SmartTagRecognizers
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As SmartTagRecognizer
	Property Get [_Default](ByVal Index As Variant) As SmartTagRecognizer
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Recognize() As Boolean
	Property Let Recognize(ByVal RHS As Boolean)
End Class

Class SmartTagOptions
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get DisplaySmartTags() As XlSmartTagDisplayMode
	Property Let DisplaySmartTags(ByVal RHS As XlSmartTagDisplayMode)
	Property Get EmbedSmartTags() As Boolean
	Property Let EmbedSmartTags(ByVal RHS As Boolean)
End Class

Class SpellingOptions
	Property Get DictLang() As Long
	Property Let DictLang(ByVal RHS As Long)
	Property Get UserDict() As String
	Property Let UserDict(ByVal RHS As String)
	Property Get IgnoreCaps() As Boolean
	Property Let IgnoreCaps(ByVal RHS As Boolean)
	Property Get SuggestMainOnly() As Boolean
	Property Let SuggestMainOnly(ByVal RHS As Boolean)
	Property Get IgnoreMixedDigits() As Boolean
	Property Let IgnoreMixedDigits(ByVal RHS As Boolean)
	Property Get IgnoreFileNames() As Boolean
	Property Let IgnoreFileNames(ByVal RHS As Boolean)
	Property Get GermanPostReform() As Boolean
	Property Let GermanPostReform(ByVal RHS As Boolean)
	Property Get KoreanCombineAux() As Boolean
	Property Let KoreanCombineAux(ByVal RHS As Boolean)
	Property Get KoreanUseAutoChangeList() As Boolean
	Property Let KoreanUseAutoChangeList(ByVal RHS As Boolean)
	Property Get KoreanProcessCompound() As Boolean
	Property Let KoreanProcessCompound(ByVal RHS As Boolean)
	Property Get HebrewModes() As XlHebrewModes
	Property Let HebrewModes(ByVal RHS As XlHebrewModes)
	Property Get ArabicModes() As XlArabicModes
	Property Let ArabicModes(ByVal RHS As XlArabicModes)
	Property Get ArabicStrictAlefHamza() As Boolean
	Property Let ArabicStrictAlefHamza(ByVal RHS As Boolean)
	Property Get ArabicStrictFinalYaa() As Boolean
	Property Let ArabicStrictFinalYaa(ByVal RHS As Boolean)
	Property Get ArabicStrictTaaMarboota() As Boolean
	Property Let ArabicStrictTaaMarboota(ByVal RHS As Boolean)
	Property Get RussianStrictE() As Boolean
	Property Let RussianStrictE(ByVal RHS As Boolean)
	Property Get SpanishModes() As XlSpanishModes
	Property Let SpanishModes(ByVal RHS As XlSpanishModes)
	Property Get PortugalReform() As XlPortugueseReform
	Property Let PortugalReform(ByVal RHS As XlPortugueseReform)
	Property Get BrazilReform() As XlPortugueseReform
	Property Let BrazilReform(ByVal RHS As XlPortugueseReform)
End Class

Class Speech
	Sub Speak(ByVal Text As String, Optional ByVal SpeakAsync As Variant, Optional ByVal SpeakXML As Variant, Optional ByVal Purge As Variant)
	Property Get Direction() As XlSpeakDirection
	Property Let Direction(ByVal RHS As XlSpeakDirection)
	Property Get SpeakCellOnEnter() As Boolean
	Property Let SpeakCellOnEnter(ByVal RHS As Boolean)
End Class

Class Protection
	Property Get AllowFormattingCells() As Boolean
	Property Get AllowFormattingColumns() As Boolean
	Property Get AllowFormattingRows() As Boolean
	Property Get AllowInsertingColumns() As Boolean
	Property Get AllowInsertingRows() As Boolean
	Property Get AllowInsertingHyperlinks() As Boolean
	Property Get AllowDeletingColumns() As Boolean
	Property Get AllowDeletingRows() As Boolean
	Property Get AllowSorting() As Boolean
	Property Get AllowFiltering() As Boolean
	Property Get AllowUsingPivotTables() As Boolean
	Property Get AllowEditRanges() As AllowEditRanges
End Class

Class PivotItemList
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As PivotItem
	Property Get [_Default](ByVal Field As Variant) As PivotItem
	Attribute [_Default].VB_UserMemId = 0
	Function [_NewEnum]() As Any
End Class

Class Tab
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ColorIndex() As XlColorIndex
	Property Let ColorIndex(ByVal RHS As XlColorIndex)
	Property Get ThemeColor() As XlThemeColor
	Property Let ThemeColor(ByVal RHS As XlThemeColor)
	Property Get TintAndShade() As Variant
	Property Let TintAndShade(ByVal RHS As Variant)
End Class

Class AllowEditRanges
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As AllowEditRange
	Function Add(ByVal Title As String, ByVal Range As Range, Optional ByVal Password As Variant) As AllowEditRange
	Property Get [_Default](ByVal Index As Variant) As AllowEditRange
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class AllowEditRange
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get Range() As Range
	Property Set Range(ByVal RHS As Range)
	Sub ChangePassword(ByVal Password As String)
	Sub Delete()
	Sub Unprotect(Optional ByVal Password As Variant)
	Property Get Users() As UserAccessList
End Class

Class UserAccessList
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As UserAccess
	Function Add(ByVal Name As String, ByVal AllowEdit As Boolean) As UserAccess
	Sub DeleteAll()
	Property Get [_Default](ByVal Index As Variant) As UserAccess
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class UserAccess
	Property Get Name() As String
	Property Get AllowEdit() As Boolean
	Property Let AllowEdit(ByVal RHS As Boolean)
	Sub Delete()
End Class

Class RTD
	Property Get ThrottleInterval() As Long
	Property Let ThrottleInterval(ByVal RHS As Long)
	Sub RefreshData()
	Sub RestartServers()
End Class

Class Diagram
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Nodes() As DiagramNodes
	Property Get Type() As Office.MsoDiagramType
	Property Get AutoLayout() As Office.MsoTriState
	Property Let AutoLayout(ByVal RHS As Office.MsoTriState)
	Property Get Reverse() As Office.MsoTriState
	Property Let Reverse(ByVal RHS As Office.MsoTriState)
	Property Get AutoFormat() As Office.MsoTriState
	Property Let AutoFormat(ByVal RHS As Office.MsoTriState)
	Sub Convert(ByVal Type As Office.MsoDiagramType)
	Sub FitText()
End Class

Class ListObjects
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function [_Add](Optional ByVal SourceType As XlListObjectSourceType, Optional ByVal Source As Variant, Optional ByVal LinkSource As Variant, Optional ByVal XlListObjectHasHeaders As XlYesNoGuess, Optional ByVal Destination As Variant) As ListObject
	Attribute [_Add].VB_MemberFlags = "40"
	Property Get [_Default](ByVal Index As Variant) As ListObject
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As ListObject
	Property Get Count() As Long
	Function Add(Optional ByVal SourceType As XlListObjectSourceType, Optional ByVal Source As Variant, Optional ByVal LinkSource As Variant, Optional ByVal XlListObjectHasHeaders As XlYesNoGuess, Optional ByVal Destination As Variant, Optional ByVal TableStyleName As Variant) As ListObject
End Class

Class ListObject
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Delete()
	Function Publish(ByVal Target As Variant, ByVal LinkSource As Boolean) As String
	Sub Refresh()
	Sub Unlink()
	Sub Unlist()
	Sub UpdateChanges(Optional ByVal iConflictType As XlListConflict)
	Attribute UpdateChanges.VB_MemberFlags = "40"
	Sub Resize(ByVal Range As Range)
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Active() As Boolean
	Property Get DataBodyRange() As Range
	Property Get DisplayRightToLeft() As Boolean
	Property Get HeaderRowRange() As Range
	Property Get InsertRowRange() As Range
	Property Get ListColumns() As ListColumns
	Property Get ListRows() As ListRows
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get QueryTable() As QueryTable
	Property Get Range() As Range
	Property Get ShowAutoFilter() As Boolean
	Property Let ShowAutoFilter(ByVal RHS As Boolean)
	Property Get ShowTotals() As Boolean
	Property Let ShowTotals(ByVal RHS As Boolean)
	Property Get SourceType() As XlListObjectSourceType
	Property Get TotalsRowRange() As Range
	Property Get SharePointURL() As String
	Property Get XmlMap() As XmlMap
	Property Get DisplayName() As String
	Property Let DisplayName(ByVal RHS As String)
	Property Get ShowHeaders() As Boolean
	Property Let ShowHeaders(ByVal RHS As Boolean)
	Property Get [_AutoFilter]() As AutoFilter
	Attribute [_AutoFilter].VB_MemberFlags = "40"
	Property Get TableStyle() As Variant
	Property Let TableStyle(ByVal RHS As Variant)
	Property Get ShowTableStyleFirstColumn() As Boolean
	Property Let ShowTableStyleFirstColumn(ByVal RHS As Boolean)
	Property Get ShowTableStyleLastColumn() As Boolean
	Property Let ShowTableStyleLastColumn(ByVal RHS As Boolean)
	Property Get ShowTableStyleRowStripes() As Boolean
	Property Let ShowTableStyleRowStripes(ByVal RHS As Boolean)
	Property Get ShowTableStyleColumnStripes() As Boolean
	Property Let ShowTableStyleColumnStripes(ByVal RHS As Boolean)
	Property Get [_Sort]() As Sort
	Attribute [_Sort].VB_MemberFlags = "40"
	Property Get Comment() As String
	Property Let Comment(ByVal RHS As String)
	Sub ExportToVisio()
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get Summary() As String
	Property Let Summary(ByVal RHS As String)
	Property Get TableObject() As TableObject
	Property Get Slicers() As Slicers
	Property Get ShowAutoFilterDropDown() As Boolean
	Property Let ShowAutoFilterDropDown(ByVal RHS As Boolean)
	Property Get AutoFilter() As AutoFilter
	Property Get Sort() As Sort
End Class

Class ListColumns
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(Optional ByVal Position As Variant) As ListColumn
	Property Get [_Default](ByVal Index As Variant) As ListColumn
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As ListColumn
	Property Get Count() As Long
End Class

Class ListColumn
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Delete()
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get ListDataFormat() As ListDataFormat
	Attribute ListDataFormat.VB_MemberFlags = "40"
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Range() As Range
	Property Get TotalsCalculation() As XlTotalsCalculation
	Property Let TotalsCalculation(ByVal RHS As XlTotalsCalculation)
	Property Get XPath() As XPath
	Property Get SharePointFormula() As String
	Attribute SharePointFormula.VB_MemberFlags = "40"
	Property Get DataBodyRange() As Range
	Property Get Total() As Range
End Class

Class ListRows
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function [_Add](Optional ByVal Position As Variant) As ListRow
	Attribute [_Add].VB_MemberFlags = "40"
	Property Get [_Default](ByVal Index As Variant) As ListRow
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As ListRow
	Property Get Count() As Long
	Function Add(Optional ByVal Position As Variant, Optional ByVal AlwaysInsert As Variant) As ListRow
End Class

Class ListRow
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Delete()
	Property Get Index() As Long
	Property Get InvalidData() As Boolean
	Attribute InvalidData.VB_MemberFlags = "40"
	Property Get Range() As Range
End Class

Class XmlNamespace
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Uri() As String
	Property Get Prefix() As String
End Class

Class XmlNamespaces
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As XmlNamespace
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As XmlNamespace
	Property Get Count() As Long
	Property Get Value() As String
	Property Get [_NewEnum]() As Any
	Sub InstallManifest(ByVal Path As String, Optional ByVal InstallForAllUsers As Variant)
End Class

Class XmlDataBinding
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Function Refresh() As XlXmlImportResult
	Sub LoadSettings(ByVal Url As String)
	Sub ClearSettings()
	Property Get SourceUrl() As String
End Class

Class XmlSchema
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Namespace() As XmlNamespace
	Property Get XML() As String
	Property Get Name() As String
End Class

Class XmlSchemas
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As XmlSchema
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As XmlSchema
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class XmlMap
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get IsExportable() As Boolean
	Property Get ShowImportExportValidationErrors() As Boolean
	Property Let ShowImportExportValidationErrors(ByVal RHS As Boolean)
	Property Get SaveDataSourceDefinition() As Boolean
	Property Let SaveDataSourceDefinition(ByVal RHS As Boolean)
	Property Get AdjustColumnWidth() As Boolean
	Property Let AdjustColumnWidth(ByVal RHS As Boolean)
	Property Get PreserveColumnFilter() As Boolean
	Property Let PreserveColumnFilter(ByVal RHS As Boolean)
	Property Get PreserveNumberFormatting() As Boolean
	Property Let PreserveNumberFormatting(ByVal RHS As Boolean)
	Property Get AppendOnImport() As Boolean
	Property Let AppendOnImport(ByVal RHS As Boolean)
	Property Get RootElementName() As String
	Property Get RootElementNamespace() As XmlNamespace
	Property Get Schemas() As XmlSchemas
	Property Get DataBinding() As XmlDataBinding
	Sub Delete()
	Function Import(ByVal Url As String, Optional ByVal Overwrite As Variant) As XlXmlImportResult
	Function ImportXml(ByVal XmlData As String, Optional ByVal Overwrite As Variant) As XlXmlImportResult
	Function Export(ByVal Url As String, Optional ByVal Overwrite As Variant) As XlXmlExportResult
	Function ExportXml(ByRef Data As String) As XlXmlExportResult
	Property Get WorkbookConnection() As WorkbookConnection
End Class

Class XmlMaps
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Schema As String, Optional ByVal RootElementName As Variant) As XmlMap
	Property Get [_Default](ByVal Index As Variant) As XmlMap
	Attribute [_Default].VB_UserMemId = 0
	Property Get Item(ByVal Index As Variant) As XmlMap
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class ListDataFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default]() As XlListDataType
	Attribute [_Default].VB_UserMemId = 0
	Property Get Choices() As Variant
	Property Get DecimalPlaces() As Long
	Property Get DefaultValue() As Variant
	Property Get IsPercent() As Boolean
	Property Get lcid() As Long
	Property Get MaxCharacters() As Long
	Property Get MaxNumber() As Variant
	Property Get MinNumber() As Variant
	Property Get Required() As Boolean
	Property Get Type() As XlListDataType
	Property Get ReadOnly() As Boolean
	Property Get AllowFillIn() As Boolean
End Class

Class XPath
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Value() As String
	Property Get Map() As XmlMap
	Sub SetValue(ByVal Map As XmlMap, ByVal XPath As String, Optional ByVal SelectionNamespace As Variant, Optional ByVal Repeating As Variant)
	Sub Clear()
	Property Get Repeating() As Boolean
End Class

Class PivotLineCells
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As PivotCell
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As PivotCell
	Property Get Count() As Long
	Property Get Full() As Boolean
End Class

Class PivotLine
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get LineType() As XlPivotLineType
	Property Get Position() As Long
	Property Get PivotLineCells() As PivotLineCells
	Property Get PivotLineCellsFull() As PivotLineCells
End Class

Class PivotLines
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As PivotLine
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As PivotLine
	Property Get Count() As Long
End Class

Class PivotAxis
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get PivotLines() As PivotLines
End Class

Class PivotFilter
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Order() As Long
	Property Let Order(ByVal RHS As Long)
	Property Get FilterType() As XlPivotFilterType
	Property Get Name() As String
	Property Get Description() As String
	Sub Delete()
	Property Get Active() As Boolean
	Property Get PivotField() As PivotField
	Property Get DataField() As PivotField
	Property Get DataCubeField() As CubeField
	Property Get Value1() As Variant
	Property Get Value2() As Variant
	Property Get MemberPropertyField() As PivotField
	Property Get IsMemberPropertyFilter() As Boolean
	Property Get WholeDayFilter() As Boolean
	Property Let WholeDayFilter(ByVal RHS As Boolean)
End Class

Class PivotFilters
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As PivotFilter
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As PivotFilter
	Property Get Count() As Long
	Function Add(ByVal Type As XlPivotFilterType, Optional ByVal DataField As Variant, Optional ByVal Value1 As Variant, Optional ByVal Value2 As Variant, Optional ByVal Order As Variant, Optional ByVal Name As Variant, Optional ByVal Description As Variant, Optional ByVal MemberPropertyField As Variant) As PivotFilter
	Attribute Add.VB_MemberFlags = "40"
	Function Add2(ByVal Type As XlPivotFilterType, Optional ByVal DataField As Variant, Optional ByVal Value1 As Variant, Optional ByVal Value2 As Variant, Optional ByVal Order As Variant, Optional ByVal Name As Variant, Optional ByVal Description As Variant, Optional ByVal MemberPropertyField As Variant, Optional ByVal WholeDayFilter As Variant) As PivotFilter
End Class

Class WorkbookConnection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Property Get [_Default]() As String
	Property Let [_Default](ByVal RHS As String)
	Attribute [_Default].VB_UserMemId = 0
	Property Get Type() As XlConnectionType
	Property Get OLEDBConnection() As OLEDBConnection
	Property Get ODBCConnection() As ODBCConnection
	Property Get Ranges() As Ranges
	Sub Delete()
	Sub Refresh()
	Property Get ModelConnection() As ModelConnection
	Property Get WorksheetDataConnection() As WorksheetDataConnection
	Property Get RefreshWithRefreshAll() As Boolean
	Property Let RefreshWithRefreshAll(ByVal RHS As Boolean)
	Property Get TextConnection() As TextConnection
	Property Get DataFeedConnection() As DataFeedConnection
	Property Get InModel() As Boolean
	Property Get ModelTables() As ModelTables
End Class

Class Connections
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function [_AddFromFile](ByVal Filename As String) As WorkbookConnection
	Attribute [_AddFromFile].VB_MemberFlags = "40"
	Function Add(ByVal Name As String, ByVal Description As String, ByVal ConnectionString As Variant, ByVal CommandText As Variant, Optional ByVal lCmdtype As Variant) As WorkbookConnection
	Attribute Add.VB_MemberFlags = "40"
	Function Item(ByVal Index As Variant) As WorkbookConnection
	Property Get [_Default](ByVal Index As Variant) As WorkbookConnection
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add2(ByVal Name As String, ByVal Description As String, ByVal ConnectionString As Variant, ByVal CommandText As Variant, Optional ByVal lCmdtype As Variant, Optional ByVal CreateModelConnection As Variant, Optional ByVal ImportRelationships As Variant) As WorkbookConnection
	Function AddFromFile(ByVal Filename As String, Optional ByVal CreateModelConnection As Variant, Optional ByVal ImportRelationships As Variant) As WorkbookConnection
End Class

Class WorksheetView
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Sheet() As Object
	Property Get DisplayGridlines() As Boolean
	Property Let DisplayGridlines(ByVal RHS As Boolean)
	Property Get DisplayFormulas() As Boolean
	Property Let DisplayFormulas(ByVal RHS As Boolean)
	Property Get DisplayHeadings() As Boolean
	Property Let DisplayHeadings(ByVal RHS As Boolean)
	Property Get DisplayOutline() As Boolean
	Property Let DisplayOutline(ByVal RHS As Boolean)
	Property Get DisplayZeros() As Boolean
	Property Let DisplayZeros(ByVal RHS As Boolean)
	Property Get DisplayDataTypeIcons() As Boolean
	Property Let DisplayDataTypeIcons(ByVal RHS As Boolean)
End Class

Class ChartView
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Sheet() As Object
End Class

Class ModuleView
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Sheet() As Object
End Class

Class DialogSheetView
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Sheet() As Object
End Class

Class SheetViews
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As Object
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
End Class

Class OLEDBConnection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ADOConnection() As Object
	Property Get BackgroundQuery() As Boolean
	Property Let BackgroundQuery(ByVal RHS As Boolean)
	Sub CancelRefresh()
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
	Property Get Connection() As Variant
	Property Let Connection(ByVal RHS As Variant)
	Property Get EnableRefresh() As Boolean
	Property Let EnableRefresh(ByVal RHS As Boolean)
	Property Get LocalConnection() As Variant
	Property Let LocalConnection(ByVal RHS As Variant)
	Property Get MaintainConnection() As Boolean
	Property Let MaintainConnection(ByVal RHS As Boolean)
	Sub MakeConnection()
	Sub Refresh()
	Property Get RefreshDate() As Date
	Property Get Refreshing() As Boolean
	Property Get RefreshOnFileOpen() As Boolean
	Property Let RefreshOnFileOpen(ByVal RHS As Boolean)
	Property Get RefreshPeriod() As Long
	Property Let RefreshPeriod(ByVal RHS As Long)
	Property Get RobustConnect() As XlRobustConnect
	Property Let RobustConnect(ByVal RHS As XlRobustConnect)
	Sub SaveAsODC(ByVal ODCFileName As String, Optional ByVal Description As Variant, Optional ByVal Keywords As Variant)
	Property Get SavePassword() As Boolean
	Property Let SavePassword(ByVal RHS As Boolean)
	Property Get SourceConnectionFile() As String
	Property Let SourceConnectionFile(ByVal RHS As String)
	Property Get SourceDataFile() As String
	Property Let SourceDataFile(ByVal RHS As String)
	Property Get OLAP() As Boolean
	Property Get UseLocalConnection() As Boolean
	Property Let UseLocalConnection(ByVal RHS As Boolean)
	Property Get MaxDrillthroughRecords() As Long
	Property Let MaxDrillthroughRecords(ByVal RHS As Long)
	Property Get IsConnected() As Boolean
	Property Get ServerCredentialsMethod() As XlCredentialsMethod
	Property Let ServerCredentialsMethod(ByVal RHS As XlCredentialsMethod)
	Property Get ServerSSOApplicationID() As String
	Property Let ServerSSOApplicationID(ByVal RHS As String)
	Property Get AlwaysUseConnectionFile() As Boolean
	Property Let AlwaysUseConnectionFile(ByVal RHS As Boolean)
	Property Get ServerFillColor() As Boolean
	Property Let ServerFillColor(ByVal RHS As Boolean)
	Property Get ServerFontStyle() As Boolean
	Property Let ServerFontStyle(ByVal RHS As Boolean)
	Property Get ServerNumberFormat() As Boolean
	Property Let ServerNumberFormat(ByVal RHS As Boolean)
	Property Get ServerTextColor() As Boolean
	Property Let ServerTextColor(ByVal RHS As Boolean)
	Property Get RetrieveInOfficeUILang() As Boolean
	Property Let RetrieveInOfficeUILang(ByVal RHS As Boolean)
	Sub Reconnect()
	Property Get CalculatedMembers() As CalculatedMembers
	Property Get LocaleID() As Long
	Property Let LocaleID(ByVal RHS As Long)
End Class

Class ODBCConnection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BackgroundQuery() As Boolean
	Property Let BackgroundQuery(ByVal RHS As Boolean)
	Sub CancelRefresh()
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
	Property Get Connection() As Variant
	Property Let Connection(ByVal RHS As Variant)
	Property Get EnableRefresh() As Boolean
	Property Let EnableRefresh(ByVal RHS As Boolean)
	Sub Refresh()
	Property Get RefreshDate() As Date
	Property Get Refreshing() As Boolean
	Property Get RefreshOnFileOpen() As Boolean
	Property Let RefreshOnFileOpen(ByVal RHS As Boolean)
	Property Get RefreshPeriod() As Long
	Property Let RefreshPeriod(ByVal RHS As Long)
	Property Get RobustConnect() As XlRobustConnect
	Property Let RobustConnect(ByVal RHS As XlRobustConnect)
	Sub SaveAsODC(ByVal ODCFileName As String, Optional ByVal Description As Variant, Optional ByVal Keywords As Variant)
	Property Get SavePassword() As Boolean
	Property Let SavePassword(ByVal RHS As Boolean)
	Property Get SourceConnectionFile() As String
	Property Let SourceConnectionFile(ByVal RHS As String)
	Property Get SourceData() As Variant
	Property Let SourceData(ByVal RHS As Variant)
	Property Get SourceDataFile() As String
	Property Let SourceDataFile(ByVal RHS As String)
	Property Get ServerCredentialsMethod() As XlCredentialsMethod
	Property Let ServerCredentialsMethod(ByVal RHS As XlCredentialsMethod)
	Property Get ServerSSOApplicationID() As String
	Property Let ServerSSOApplicationID(ByVal RHS As String)
	Property Get AlwaysUseConnectionFile() As Boolean
	Property Let AlwaysUseConnectionFile(ByVal RHS As Boolean)
End Class

Class Action
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Caption() As String
	Property Get Type() As XlActionType
	Property Get Coordinate() As String
	Property Get Content() As String
	Sub Execute()
End Class

Class Actions
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As Action
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As Action
	Property Get Count() As Long
End Class

Class FormatColor
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ColorIndex() As XlColorIndex
	Property Let ColorIndex(ByVal RHS As XlColorIndex)
	Property Get ThemeColor() As Variant
	Property Let ThemeColor(ByVal RHS As Variant)
	Property Get TintAndShade() As Variant
	Property Let TintAndShade(ByVal RHS As Variant)
End Class

Class ConditionValue
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Modify(ByVal newtype As XlConditionValueTypes, Optional ByVal newvalue As Variant)
	Property Get Type() As XlConditionValueTypes
	Property Get Value() As Variant
End Class

Class ColorScale
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get StopIfTrue() As Boolean
	Property Get AppliesTo() As Range
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get Type() As Long
	Sub SetFirstPriority()
	Sub SetLastPriority()
	Sub Delete()
	Sub ModifyAppliesToRange(ByVal Range As Range)
	Property Get PTCondition() As Boolean
	Property Get ScopeType() As XlPivotConditionScope
	Property Let ScopeType(ByVal RHS As XlPivotConditionScope)
	Property Get ColorScaleCriteria() As ColorScaleCriteria
End Class

Class ColorScaleCriteria
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As ColorScaleCriterion
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As ColorScaleCriterion
End Class

Class ColorScaleCriterion
	Property Get Index() As Long
	Property Get Type() As XlConditionValueTypes
	Property Let Type(ByVal RHS As XlConditionValueTypes)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Property Get FormatColor() As FormatColor
End Class

Class Databar
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get StopIfTrue() As Boolean
	Property Get AppliesTo() As Range
	Property Get MinPoint() As ConditionValue
	Property Get MaxPoint() As ConditionValue
	Property Get PercentMin() As Long
	Property Let PercentMin(ByVal RHS As Long)
	Property Get PercentMax() As Long
	Property Let PercentMax(ByVal RHS As Long)
	Property Get BarColor() As Object
	Property Get ShowValue() As Boolean
	Property Let ShowValue(ByVal RHS As Boolean)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get Type() As Long
	Sub SetFirstPriority()
	Sub SetLastPriority()
	Sub Delete()
	Sub ModifyAppliesToRange(ByVal Range As Range)
	Property Get PTCondition() As Boolean
	Property Get ScopeType() As XlPivotConditionScope
	Property Let ScopeType(ByVal RHS As XlPivotConditionScope)
	Property Get Direction() As Long
	Property Let Direction(ByVal RHS As Long)
	Property Get BarFillType() As XlDataBarFillType
	Property Let BarFillType(ByVal RHS As XlDataBarFillType)
	Property Get AxisPosition() As XlDataBarAxisPosition
	Property Let AxisPosition(ByVal RHS As XlDataBarAxisPosition)
	Property Get AxisColor() As Object
	Property Get BarBorder() As DataBarBorder
	Property Get NegativeBarFormat() As NegativeBarFormat
End Class

Class IconSetCondition
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get StopIfTrue() As Boolean
	Property Get AppliesTo() As Range
	Property Get Type() As Long
	Sub ModifyAppliesToRange(ByVal Range As Range)
	Property Get PTCondition() As Boolean
	Property Get ScopeType() As XlPivotConditionScope
	Property Let ScopeType(ByVal RHS As XlPivotConditionScope)
	Sub SetFirstPriority()
	Sub SetLastPriority()
	Sub Delete()
	Property Get ReverseOrder() As Boolean
	Property Let ReverseOrder(ByVal RHS As Boolean)
	Property Get PercentileValues() As Boolean
	Property Let PercentileValues(ByVal RHS As Boolean)
	Property Get ShowIconOnly() As Boolean
	Property Let ShowIconOnly(ByVal RHS As Boolean)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get IconSet() As Variant
	Property Let IconSet(ByVal RHS As Variant)
	Property Get IconCriteria() As IconCriteria
End Class

Class IconCriteria
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As IconCriterion
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As IconCriterion
End Class

Class IconCriterion
	Property Get Index() As Long
	Property Get Type() As XlConditionValueTypes
	Property Let Type(ByVal RHS As XlConditionValueTypes)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Property Get Operator() As Long
	Property Let Operator(ByVal RHS As Long)
	Property Get Icon() As XlIcon
	Property Let Icon(ByVal RHS As XlIcon)
End Class

Class Icon
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As IconSet
	Property Get Index() As Long
End Class

Class IconSet
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ID() As XlIconSet
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As Icon
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As Icon
End Class

Class IconSets
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As Object
End Class

Class Top10
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get StopIfTrue() As Boolean
	Property Let StopIfTrue(ByVal RHS As Boolean)
	Property Get AppliesTo() As Range
	Property Get TopBottom() As XlTopBottom
	Property Let TopBottom(ByVal RHS As XlTopBottom)
	Property Get Rank() As Long
	Property Let Rank(ByVal RHS As Long)
	Property Get Percent() As Boolean
	Property Let Percent(ByVal RHS As Boolean)
	Property Get Interior() As Interior
	Property Get Borders() As Borders
	Property Get Font() As Font
	Property Get Type() As Long
	Property Get NumberFormat() As Variant
	Property Let NumberFormat(ByVal RHS As Variant)
	Sub SetFirstPriority()
	Sub SetLastPriority()
	Sub Delete()
	Sub ModifyAppliesToRange(ByVal Range As Range)
	Property Get PTCondition() As Boolean
	Property Get ScopeType() As XlPivotConditionScope
	Property Let ScopeType(ByVal RHS As XlPivotConditionScope)
	Property Get CalcFor() As XlCalcFor
	Property Let CalcFor(ByVal RHS As XlCalcFor)
End Class

Class AboveAverage
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get StopIfTrue() As Boolean
	Property Let StopIfTrue(ByVal RHS As Boolean)
	Property Get AppliesTo() As Range
	Property Get AboveBelow() As XlAboveBelow
	Property Let AboveBelow(ByVal RHS As XlAboveBelow)
	Property Get Interior() As Interior
	Property Get Borders() As Borders
	Property Get Font() As Font
	Property Get Type() As Long
	Property Get NumberFormat() As Variant
	Property Let NumberFormat(ByVal RHS As Variant)
	Sub SetFirstPriority()
	Sub SetLastPriority()
	Sub Delete()
	Sub ModifyAppliesToRange(ByVal Range As Range)
	Property Get PTCondition() As Boolean
	Property Get ScopeType() As XlPivotConditionScope
	Property Let ScopeType(ByVal RHS As XlPivotConditionScope)
	Property Get CalcFor() As XlCalcFor
	Property Let CalcFor(ByVal RHS As XlCalcFor)
	Property Get NumStdDev() As Long
	Property Let NumStdDev(ByVal RHS As Long)
End Class

Class UniqueValues
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get StopIfTrue() As Boolean
	Property Let StopIfTrue(ByVal RHS As Boolean)
	Property Get AppliesTo() As Range
	Property Get DupeUnique() As XlDupeUnique
	Property Let DupeUnique(ByVal RHS As XlDupeUnique)
	Property Get Interior() As Interior
	Property Get Borders() As Borders
	Property Get Font() As Font
	Property Get Type() As Long
	Property Get NumberFormat() As Variant
	Property Let NumberFormat(ByVal RHS As Variant)
	Sub SetFirstPriority()
	Sub SetLastPriority()
	Sub Delete()
	Sub ModifyAppliesToRange(ByVal Range As Range)
	Property Get PTCondition() As Boolean
	Property Get ScopeType() As XlPivotConditionScope
	Property Let ScopeType(ByVal RHS As XlPivotConditionScope)
End Class

Class Ranges
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As Range
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As Range
	Property Get Count() As Long
End Class

Class HeaderFooter
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Picture() As Graphic
End Class

Class Page
	Property Get LeftHeader() As HeaderFooter
	Property Get CenterHeader() As HeaderFooter
	Property Get RightHeader() As HeaderFooter
	Property Get LeftFooter() As HeaderFooter
	Property Get CenterFooter() As HeaderFooter
	Property Get RightFooter() As HeaderFooter
End Class

Class Pages
	Property Get Item(ByVal Index As Variant) As Page
	Property Get [_Default](ByVal Index As Variant) As Page
	Attribute [_Default].VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class ServerViewableItems
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Add(ByVal Obj As Variant) As Object
	Sub Delete(ByVal Index As Variant)
	Sub DeleteAll()
	Function Item(ByVal Index As Variant) As Object
	Property Get [_Default](ByVal Index As Variant) As Object
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class TableStyleElement
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get HasFormat() As Boolean
	Property Get Interior() As Interior
	Property Get Borders() As Borders
	Property Get Font() As Font
	Property Get StripeSize() As Long
	Property Let StripeSize(ByVal RHS As Long)
	Sub Clear()
End Class

Class TableStyleElements
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As XlTableStyleElementType) As TableStyleElement
	Property Get [_Default](ByVal Index As XlTableStyleElementType) As TableStyleElement
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class TableStyle
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Name() As String
	Property Get NameLocal() As String
	Property Get BuiltIn() As Boolean
	Property Get TableStyleElements() As TableStyleElements
	Property Get ShowAsAvailableTableStyle() As Boolean
	Property Let ShowAsAvailableTableStyle(ByVal RHS As Boolean)
	Property Get ShowAsAvailablePivotTableStyle() As Boolean
	Property Let ShowAsAvailablePivotTableStyle(ByVal RHS As Boolean)
	Sub Delete()
	Function Duplicate(Optional ByVal NewTableStyleName As Variant) As TableStyle
	Property Get ShowAsAvailableSlicerStyle() As Boolean
	Property Let ShowAsAvailableSlicerStyle(ByVal RHS As Boolean)
	Property Get ShowAsAvailableTimelineStyle() As Boolean
	Property Let ShowAsAvailableTimelineStyle(ByVal RHS As Boolean)
End Class

Class TableStyles
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Add(ByVal TableStyleName As String) As TableStyle
	Function Item(ByVal Index As Variant) As TableStyle
	Property Get [_Default](ByVal Index As Variant) As TableStyle
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class SortField
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get SortOn() As XlSortOn
	Property Let SortOn(ByVal RHS As XlSortOn)
	Property Get SortOnValue() As Object
	Property Get Key() As Range
	Property Get Order() As XlSortOrder
	Property Let Order(ByVal RHS As XlSortOrder)
	Property Get CustomOrder() As Variant
	Property Let CustomOrder(ByVal RHS As Variant)
	Property Get DataOption() As XlSortDataOption
	Property Let DataOption(ByVal RHS As XlSortDataOption)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Sub Delete()
	Sub ModifyKey(ByVal Key As Range)
	Sub SetIcon(ByVal Icon As Icon)
	Property Get SubField() As Variant
	Property Let SubField(ByVal RHS As Variant)
End Class

Class SortFields
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Key As Range, Optional ByVal SortOn As Variant, Optional ByVal Order As Variant, Optional ByVal CustomOrder As Variant, Optional ByVal DataOption As Variant) As SortField
	Property Get Item(ByVal Index As Variant) As SortField
	Property Get Count() As Long
	Sub Clear()
	Property Get [_Default](ByVal Index As Variant) As SortField
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add2(ByVal Key As Range, Optional ByVal SortOn As Variant, Optional ByVal Order As Variant, Optional ByVal CustomOrder As Variant, Optional ByVal DataOption As Variant, Optional ByVal SubField As Variant) As SortField
End Class

Class Sort
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Rng() As Range
	Property Get Header() As XlYesNoGuess
	Property Let Header(ByVal RHS As XlYesNoGuess)
	Property Get MatchCase() As Boolean
	Property Let MatchCase(ByVal RHS As Boolean)
	Property Get Orientation() As XlSortOrientation
	Property Let Orientation(ByVal RHS As XlSortOrientation)
	Property Get SortMethod() As XlSortMethod
	Property Let SortMethod(ByVal RHS As XlSortMethod)
	Property Get SortFields() As SortFields
	Sub SetRange(ByVal Rng As Range)
	Sub Apply()
End Class

Class Research
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Query(ByVal ServiceID As String, Optional ByVal QueryString As Variant, Optional ByVal QueryLanguage As Variant, Optional ByVal UseSelection As Variant, Optional ByVal LaunchQuery As Variant) As Variant
	Function IsResearchService(ByVal ServiceID As String) As Boolean
	Function SetLanguagePair(ByVal LanguageFrom As Long, ByVal LanguageTo As Long) As Variant
End Class

Class ColorStop
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Delete()
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ThemeColor() As Long
	Property Let ThemeColor(ByVal RHS As Long)
	Property Get TintAndShade() As Variant
	Property Let TintAndShade(ByVal RHS As Variant)
	Property Get Position() As Double
	Property Let Position(ByVal RHS As Double)
End Class

Class ColorStops
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Add(ByVal Position As Double) As ColorStop
	Function Item(ByVal Index As Variant) As ColorStop
	Property Get [_Default](ByVal Index As Variant) As ColorStop
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Clear()
End Class

Class LinearGradient
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ColorStops() As ColorStops
	Property Get Degree() As Double
	Property Let Degree(ByVal RHS As Double)
End Class

Class RectangularGradient
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ColorStops() As ColorStops
	Property Get RectangleTop() As Double
	Property Let RectangleTop(ByVal RHS As Double)
	Property Get RectangleBottom() As Double
	Property Let RectangleBottom(ByVal RHS As Double)
	Property Get RectangleLeft() As Double
	Property Let RectangleLeft(ByVal RHS As Double)
	Property Get RectangleRight() As Double
	Property Let RectangleRight(ByVal RHS As Double)
End Class

Class MultiThreadedCalculation
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get ThreadMode() As XlThreadMode
	Property Let ThreadMode(ByVal RHS As XlThreadMode)
	Property Get ThreadCount() As Long
	Property Let ThreadCount(ByVal RHS As Long)
End Class

Class ChartFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Fill() As FillFormat
	Property Get Glow() As Office.GlowFormat
	Property Get Line() As LineFormat
	Property Get PictureFormat() As PictureFormat
	Property Get Shadow() As ShadowFormat
	Property Get SoftEdge() As Office.SoftEdgeFormat
	Property Get TextFrame2() As TextFrame2
	Property Get ThreeD() As ThreeDFormat
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
End Class

Class FileExportConverter
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Extensions() As String
	Property Get Description() As String
	Property Get FileFormat() As Long
End Class

Class FileExportConverters
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_Default](ByVal Index As Variant) As FileExportConverter
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As FileExportConverter
End Class

Class AddIns2
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Filename As String, Optional ByVal CopyFile As Variant) As AddIn
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As AddIn
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Variant) As AddIn
	Attribute [_Default].VB_UserMemId = 0
End Class

Class SparklineGroups
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function Add(ByVal Type As XlSparkType, ByVal SourceData As String) As SparklineGroup
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As SparklineGroup
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Variant) As SparklineGroup
	Attribute [_Default].VB_UserMemId = 0
	Sub Clear()
	Sub ClearGroups()
	Sub Group(ByVal Location As Range)
	Sub Ungroup()
End Class

Class SparklineGroup
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As Sparkline
	Property Get [_NewEnum]() As Any
	Property Get Location() As Range
	Property Set Location(ByVal RHS As Range)
	Property Get SourceData() As String
	Property Let SourceData(ByVal RHS As String)
	Property Get DateRange() As String
	Property Let DateRange(ByVal RHS As String)
	Sub ModifyLocation(ByVal Location As Range)
	Sub ModifySourceData(ByVal SourceData As String)
	Sub Modify(ByVal Location As Range, ByVal SourceData As String)
	Sub ModifyDateRange(ByVal DateRange As String)
	Sub Delete()
	Property Get Type() As XlSparkType
	Property Let Type(ByVal RHS As XlSparkType)
	Property Get SeriesColor() As FormatColor
	Property Get Points() As SparkPoints
	Property Get Axes() As SparkAxes
	Property Get DisplayBlanksAs() As XlDisplayBlanksAs
	Property Let DisplayBlanksAs(ByVal RHS As XlDisplayBlanksAs)
	Property Get DisplayHidden() As Boolean
	Property Let DisplayHidden(ByVal RHS As Boolean)
	Property Get LineWeight() As Variant
	Property Let LineWeight(ByVal RHS As Variant)
	Property Get PlotBy() As XlSparklineRowCol
	Property Let PlotBy(ByVal RHS As XlSparklineRowCol)
End Class

Class SparkPoints
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Negative() As SparkColor
	Property Get Markers() As SparkColor
	Property Get Highpoint() As SparkColor
	Property Get Lowpoint() As SparkColor
	Property Get Firstpoint() As SparkColor
	Property Get Lastpoint() As SparkColor
End Class

Class Sparkline
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Location() As Range
	Property Set Location(ByVal RHS As Range)
	Property Get SourceData() As String
	Property Let SourceData(ByVal RHS As String)
	Sub ModifyLocation(ByVal Range As Range)
	Sub ModifySourceData(ByVal Formula As String)
End Class

Class SparkAxes
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Vertical() As SparkVerticalAxis
	Property Get Horizontal() As SparkHorizontalAxis
End Class

Class SparkHorizontalAxis
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Axis() As SparkColor
	Property Get IsDateAxis() As Boolean
	Property Get RightToLeftPlotOrder() As Boolean
	Property Let RightToLeftPlotOrder(ByVal RHS As Boolean)
End Class

Class SparkVerticalAxis
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get MinScaleType() As XlSparkScale
	Property Let MinScaleType(ByVal RHS As XlSparkScale)
	Property Get CustomMinScaleValue() As Variant
	Property Let CustomMinScaleValue(ByVal RHS As Variant)
	Property Get MaxScaleType() As XlSparkScale
	Property Let MaxScaleType(ByVal RHS As XlSparkScale)
	Property Get CustomMaxScaleValue() As Variant
	Property Let CustomMaxScaleValue(ByVal RHS As Variant)
End Class

Class SparkColor
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Color() As FormatColor
End Class

Class DataBarBorder
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Type() As XlDataBarBorderType
	Property Let Type(ByVal RHS As XlDataBarBorderType)
	Property Get Color() As Object
End Class

Class NegativeBarFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ColorType() As XlDataBarNegativeColorType
	Property Let ColorType(ByVal RHS As XlDataBarNegativeColorType)
	Property Get BorderColorType() As XlDataBarNegativeColorType
	Property Let BorderColorType(ByVal RHS As XlDataBarNegativeColorType)
	Property Get Color() As Object
	Property Get BorderColor() As Object
End Class

Class ValueChange
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Order() As Long
	Property Get VisibleInPivotTable() As Boolean
	Property Get PivotCell() As PivotCell
	Property Get Tuple() As String
	Property Get Value() As Double
	Property Get AllocationValue() As XlAllocationValue
	Property Get AllocationMethod() As XlAllocationMethod
	Property Get AllocationWeightExpression() As String
	Sub Delete()
End Class

Class PivotTableChangeList
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get [_Default](ByVal Index As Variant) As ValueChange
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Variant) As ValueChange
	Property Get Count() As Long
	Function Add(ByVal Tuple As String, ByVal Value As Double, Optional ByVal AllocationValue As Variant, Optional ByVal AllocationMethod As Variant, Optional ByVal AllocationWeightExpression As Variant) As ValueChange
End Class

Class DisplayFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Borders() As Borders
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As Characters
	Property Get Font() As Font
	Property Get Style() As Variant
	Property Get AddIndent() As Variant
	Property Get FormulaHidden() As Variant
	Property Get HorizontalAlignment() As Variant
	Property Get IndentLevel() As Variant
	Property Get Interior() As Interior
	Property Get Locked() As Variant
	Property Get MergeCells() As Variant
	Property Get NumberFormat() As Variant
	Property Get NumberFormatLocal() As Variant
	Property Get Orientation() As Variant
	Property Get ReadingOrder() As Long
	Property Get ShrinkToFit() As Variant
	Property Get VerticalAlignment() As Variant
	Property Get WrapText() As Variant
End Class

Class SlicerCaches
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As SlicerCache
	Property Get [_Default](ByVal Index As Variant) As SlicerCache
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add(ByVal Source As Variant, ByVal SourceField As Variant, Optional ByVal Name As Variant) As SlicerCache
	Attribute Add.VB_MemberFlags = "40"
	Function Add2(ByVal Source As Variant, ByVal SourceField As Variant, Optional ByVal Name As Variant, Optional ByVal SlicerCacheType As Variant) As SlicerCache
End Class

Class SlicerCache
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get OLAP() As Boolean
	Property Get SourceType() As XlPivotTableSourceType
	Property Get WorkbookConnection() As WorkbookConnection
	Property Get Slicers() As Slicers
	Property Get PivotTables() As SlicerPivotTables
	Property Get SlicerCacheLevels() As SlicerCacheLevels
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get VisibleSlicerItems() As SlicerItems
	Property Get VisibleSlicerItemsList() As Variant
	Property Let VisibleSlicerItemsList(ByVal RHS As Variant)
	Property Get SlicerItems() As SlicerItems
	Property Get CrossFilterType() As XlSlicerCrossFilterType
	Property Let CrossFilterType(ByVal RHS As XlSlicerCrossFilterType)
	Property Get SortItems() As XlSlicerSort
	Property Let SortItems(ByVal RHS As XlSlicerSort)
	Property Get SourceName() As String
	Property Get SortUsingCustomLists() As Boolean
	Property Let SortUsingCustomLists(ByVal RHS As Boolean)
	Property Get ShowAllItems() As Boolean
	Property Let ShowAllItems(ByVal RHS As Boolean)
	Sub ClearManualFilter()
	Sub Delete()
	Property Get TimelineState() As TimelineState
	Sub ClearAllFilters()
	Property Get SlicerCacheType() As XlSlicerCacheType
	Property Get FilterCleared() As Boolean
	Property Get List() As Boolean
	Property Get RequireManualUpdate() As Boolean
	Property Let RequireManualUpdate(ByVal RHS As Boolean)
	Property Get ListObject() As ListObject
	Sub ClearDateFilter()
End Class

Class SlicerCacheLevels
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(Optional ByVal Level As Variant) As SlicerCacheLevel
	Property Get [_Default](Optional ByVal Level As Variant) As SlicerCacheLevel
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class SlicerCacheLevel
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get SlicerItems() As SlicerItems
	Property Get Count() As Long
	Property Get Ordinal() As Long
	Property Get Name() As String
	Property Get CrossFilterType() As XlSlicerCrossFilterType
	Property Let CrossFilterType(ByVal RHS As XlSlicerCrossFilterType)
	Property Get SortItems() As XlSlicerSort
	Property Let SortItems(ByVal RHS As XlSlicerSort)
	Property Get VisibleSlicerItemsList() As Variant
End Class

Class Slicers
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As Slicer
	Property Get [_Default](ByVal Index As Variant) As Slicer
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add(ByVal SlicerDestination As Variant, Optional ByVal Level As Variant, Optional ByVal Name As Variant, Optional ByVal Caption As Variant, Optional ByVal Top As Variant, Optional ByVal Left As Variant, Optional ByVal Width As Variant, Optional ByVal Height As Variant) As Slicer
End Class

Class Slicer
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get DisableMoveResizeUI() As Boolean
	Property Let DisableMoveResizeUI(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get RowHeight() As Double
	Property Let RowHeight(ByVal RHS As Double)
	Property Get ColumnWidth() As Double
	Property Let ColumnWidth(ByVal RHS As Double)
	Property Get NumberOfColumns() As Long
	Property Let NumberOfColumns(ByVal RHS As Long)
	Property Get DisplayHeader() As Boolean
	Property Let DisplayHeader(ByVal RHS As Boolean)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get SlicerCache() As SlicerCache
	Property Get SlicerCacheLevel() As SlicerCacheLevel
	Property Get Shape() As Shape
	Property Get Style() As Variant
	Property Let Style(ByVal RHS As Variant)
	Sub Delete()
	Sub Cut()
	Sub Copy()
	Property Get ActiveItem() As SlicerItem
	Property Get TimelineViewState() As TimelineViewState
	Property Get SlicerCacheType() As XlSlicerCacheType
End Class

Class SlicerItem
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As SlicerCache
	Property Get Caption() As String
	Property Get Name() As String
	Property Get SourceName() As Variant
	Property Get SourceNameStandard() As String
	Property Get Value() As String
	Property Get Selected() As Boolean
	Property Let Selected(ByVal RHS As Boolean)
	Property Get HasData() As Boolean
End Class

Class SlicerItems
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As SlicerItem
	Property Get [_Default](ByVal Index As Variant) As SlicerItem
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class SlicerPivotTables
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As PivotTable
	Property Get [_Default](ByVal Index As Variant) As PivotTable
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub AddPivotTable(ByVal PivotTable As PivotTable)
	Sub RemovePivotTable(ByVal PivotTable As Variant)
End Class

Class ProtectedViewWindows
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As ProtectedViewWindow
	Property Get [_NewEnum]() As Any
	Property Get [_Default](ByVal Index As Variant) As ProtectedViewWindow
	Attribute [_Default].VB_UserMemId = 0
	Function Open(ByVal Filename As String, Optional ByVal Password As Variant, Optional ByVal AddToMru As Variant, Optional ByVal RepairMode As Variant) As ProtectedViewWindow
End Class

Class ProtectedViewWindow
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get EnableResize() As Boolean
	Property Let EnableResize(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get SourceName() As String
	Property Get SourcePath() As String
	Property Get WindowState() As XlProtectedViewWindowState
	Property Let WindowState(ByVal RHS As XlProtectedViewWindowState)
	Property Get Workbook() As Workbook
	Sub Activate()
	Function Close() As Boolean
	Function Edit(Optional ByVal WriteResPassword As Variant, Optional ByVal UpdateLinks As Variant) As Workbook
End Class

Class TableObject
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get RowNumbers() As Boolean
	Property Let RowNumbers(ByVal RHS As Boolean)
	Property Get FetchedRowOverflow() As Boolean
	Property Get RefreshStyle() As XlCellInsertionMode
	Property Let RefreshStyle(ByVal RHS As XlCellInsertionMode)
	Property Get EnableRefresh() As Boolean
	Property Let EnableRefresh(ByVal RHS As Boolean)
	Property Get Destination() As Range
	Property Get ResultRange() As Range
	Sub Delete()
	Function Refresh() As Boolean
	Property Get EnableEditing() As Boolean
	Property Let EnableEditing(ByVal RHS As Boolean)
	Property Get PreserveColumnInfo() As Boolean
	Property Let PreserveColumnInfo(ByVal RHS As Boolean)
	Property Get PreserveFormatting() As Boolean
	Property Let PreserveFormatting(ByVal RHS As Boolean)
	Property Get AdjustColumnWidth() As Boolean
	Property Let AdjustColumnWidth(ByVal RHS As Boolean)
	Property Get ListObject() As ListObject
	Property Get WorkbookConnection() As WorkbookConnection
End Class

Class PivotValueCell
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get PivotCell() As PivotCell
	Property Get Value() As Variant
	Sub ShowDetail()
	Property Get ServerActions() As Actions
End Class

Class QuickAnalysis
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Show(Optional ByVal XlQuickAnalysisMode As XlQuickAnalysisMode)
	Sub Hide(Optional ByVal XlQuickAnalysisMode As XlQuickAnalysisMode)
End Class

Class ModelConnection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
	Property Get ADOConnection() As Object
	Property Get CalculatedMembers() As CalculatedMembers
End Class

Class WorksheetDataConnection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Connection() As Variant
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
End Class

Class TextConnection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Connection() As Variant
	Property Let Connection(ByVal RHS As Variant)
	Property Get TextFileHeaderRow() As Boolean
	Property Let TextFileHeaderRow(ByVal RHS As Boolean)
	Property Get TextFileColumnDataTypes() As Variant
	Property Let TextFileColumnDataTypes(ByVal RHS As Variant)
	Property Get TextFileCommaDelimiter() As Boolean
	Property Let TextFileCommaDelimiter(ByVal RHS As Boolean)
	Property Get TextFileConsecutiveDelimiter() As Boolean
	Property Let TextFileConsecutiveDelimiter(ByVal RHS As Boolean)
	Property Get TextFileDecimalSeparator() As String
	Property Let TextFileDecimalSeparator(ByVal RHS As String)
	Property Get TextFileFixedColumnWidths() As Variant
	Property Let TextFileFixedColumnWidths(ByVal RHS As Variant)
	Property Get TextFileOtherDelimiter() As String
	Property Let TextFileOtherDelimiter(ByVal RHS As String)
	Property Get TextFileParseType() As XlTextParsingType
	Property Let TextFileParseType(ByVal RHS As XlTextParsingType)
	Property Get TextFilePlatform() As XlPlatform
	Property Let TextFilePlatform(ByVal RHS As XlPlatform)
	Property Get TextFilePromptOnRefresh() As Boolean
	Property Let TextFilePromptOnRefresh(ByVal RHS As Boolean)
	Property Get TextFileSemicolonDelimiter() As Boolean
	Property Let TextFileSemicolonDelimiter(ByVal RHS As Boolean)
	Property Get TextFileSpaceDelimiter() As Boolean
	Property Let TextFileSpaceDelimiter(ByVal RHS As Boolean)
	Property Get TextFileStartRow() As Long
	Property Let TextFileStartRow(ByVal RHS As Long)
	Property Get TextFileTabDelimiter() As Boolean
	Property Let TextFileTabDelimiter(ByVal RHS As Boolean)
	Property Get TextFileTextQualifier() As XlTextQualifier
	Property Let TextFileTextQualifier(ByVal RHS As XlTextQualifier)
	Property Get TextFileThousandsSeparator() As String
	Property Let TextFileThousandsSeparator(ByVal RHS As String)
	Property Get TextFileTrailingMinusNumbers() As Boolean
	Property Let TextFileTrailingMinusNumbers(ByVal RHS As Boolean)
	Property Get TextFileVisualLayout() As XlTextVisualLayoutType
	Property Let TextFileVisualLayout(ByVal RHS As XlTextVisualLayoutType)
End Class

Class DataFeedConnection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get AlwaysUseConnectionFile() As Boolean
	Property Let AlwaysUseConnectionFile(ByVal RHS As Boolean)
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
	Property Get Connection() As Variant
	Property Let Connection(ByVal RHS As Variant)
	Property Get EnableRefresh() As Boolean
	Property Let EnableRefresh(ByVal RHS As Boolean)
	Property Get RefreshDate() As Date
	Property Get Refreshing() As Boolean
	Property Get RefreshOnFileOpen() As Boolean
	Property Let RefreshOnFileOpen(ByVal RHS As Boolean)
	Property Get RefreshPeriod() As Long
	Property Let RefreshPeriod(ByVal RHS As Long)
	Property Get SavePassword() As Boolean
	Property Let SavePassword(ByVal RHS As Boolean)
	Property Get ServerCredentialsMethod() As XlCredentialsMethod
	Property Let ServerCredentialsMethod(ByVal RHS As XlCredentialsMethod)
	Property Get SourceConnectionFile() As String
	Property Let SourceConnectionFile(ByVal RHS As String)
	Property Get SourceDataFile() As String
	Property Let SourceDataFile(ByVal RHS As String)
	Sub CancelRefresh()
	Sub Refresh()
	Sub SaveAsODC(ByVal ODCFileName As String, Optional ByVal Description As Variant, Optional ByVal Keywords As Variant)
End Class

Class ModelTableColumn
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get DataType() As Long
	Sub Dummy1(ByVal NewName As String)
	Attribute Dummy1.VB_MemberFlags = "40"
End Class

Class ModelTableColumns
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelTableColumn
	Property Get [_Default](ByVal Index As Variant) As ModelTableColumn
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class ModelTable
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get SourceName() As String
	Property Get ModelTableColumns() As ModelTableColumns
	Property Get SourceWorkbookConnection() As WorkbookConnection
	Sub [_Dummy7]()
	Attribute [_Dummy7].VB_MemberFlags = "41"
	Sub Refresh()
	Property Get RecordCount() As Long
	Sub Dummy1(ByVal NewName As String)
	Attribute Dummy1.VB_MemberFlags = "40"
End Class

Class ModelTables
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelTable
	Property Get [_Default](ByVal Index As Variant) As ModelTable
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class ModelRelationship
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ForeignKeyTable() As ModelTable
	Property Get ForeignKeyColumn() As ModelTableColumn
	Property Get PrimaryKeyTable() As ModelTable
	Property Get PrimaryKeyColumn() As ModelTableColumn
	Property Get Active() As Boolean
	Property Let Active(ByVal RHS As Boolean)
	Sub Delete()
End Class

Class ModelRelationships
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelRelationship
	Property Get [_Default](ByVal Index As Variant) As ModelRelationship
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add(ByVal ForeignKeyColumn As ModelTableColumn, ByVal PrimaryKeyColumn As ModelTableColumn) As ModelRelationship
	Sub DetectRelationships(ByVal PivotTable As PivotTable)
End Class

Class Model
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ModelTables() As ModelTables
	Property Get ModelRelationships() As ModelRelationships
	Sub Refresh()
	Function AddConnection(ByVal ConnectionToDataSource As WorkbookConnection) As WorkbookConnection
	Function CreateModelWorkbookConnection(ByVal ModelTable As Variant) As WorkbookConnection
	Property Get DataModelConnection() As WorkbookConnection
	Property Get Name() As String
	Sub Initialize()
	Property Get ModelMeasures() As ModelMeasures
	Property Get ModelFormatGeneral() As ModelFormatGeneral
	Property Get ModelFormatDate(Optional ByVal FormatString As Variant) As ModelFormatDate
	Property Get ModelFormatDecimalNumber(Optional ByVal UseThousandSeparator As Variant, Optional ByVal DecimalPlaces As Variant) As ModelFormatDecimalNumber
	Property Get ModelFormatWholeNumber(Optional ByVal UseThousandSeparator As Variant) As ModelFormatWholeNumber
	Property Get ModelFormatPercentageNumber(Optional ByVal UseThousandSeparator As Variant, Optional ByVal DecimalPlaces As Variant) As ModelFormatPercentageNumber
	Property Get ModelFormatScientificNumber(Optional ByVal DecimalPlaces As Variant) As ModelFormatScientificNumber
	Property Get ModelFormatCurrency(Optional ByVal Symbol As Variant, Optional ByVal DecimalPlaces As Variant) As ModelFormatCurrency
	Property Get ModelFormatBoolean() As ModelFormatBoolean
End Class

Class FullSeriesCollection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Series
	Function [_NewEnum]() As Any
	Function [_Default](ByVal Index As Variant) As Series
	Attribute [_Default].VB_UserMemId = 0
End Class

Class ChartCategory
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get IsFiltered() As Boolean
	Property Let IsFiltered(ByVal RHS As Boolean)
End Class

Class CategoryCollection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ChartCategory
	Function [_Default](ByVal Index As Variant) As ChartCategory
	Attribute [_Default].VB_UserMemId = 0
End Class

Class TimelineState
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get StartDate() As Variant
	Property Get EndDate() As Variant
	Property Get FilterType() As XlPivotFilterType
	Property Get FilterValue1() As Variant
	Property Get FilterValue2() As Variant
	Property Get SingleRangeFilterState() As Boolean
	Function SetFilterDateRange(ByVal StartDate As Variant, ByVal EndDate As Variant) As XlFilterStatus
End Class

Class TimelineViewState
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get ShowHeader() As Boolean
	Property Let ShowHeader(ByVal RHS As Boolean)
	Property Get ShowSelectionLabel() As Boolean
	Property Let ShowSelectionLabel(ByVal RHS As Boolean)
	Property Get ShowTimeLevel() As Boolean
	Property Let ShowTimeLevel(ByVal RHS As Boolean)
	Property Get ShowHorizontalScrollbar() As Boolean
	Property Let ShowHorizontalScrollbar(ByVal RHS As Boolean)
	Property Get Level() As XlTimelineLevel
	Property Let Level(ByVal RHS As XlTimelineLevel)
End Class

Class ModelTableNames
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As String
	Property Get [_Default](ByVal Index As Variant) As String
	Attribute [_Default].VB_UserMemId = 0
End Class

Class ModelTableNameChange
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get TableNameOld() As String
	Property Get TableNameNew() As String
End Class

Class ModelTableNameChanges
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelTableNameChange
	Property Get [_Default](ByVal Index As Variant) As ModelTableNameChange
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class ModelChanges
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get TablesAdded() As ModelTableNames
	Property Get TablesDeleted() As ModelTableNames
	Property Get TablesModified() As ModelTableNames
	Property Get TableNamesChanged() As ModelTableNameChanges
	Property Get RelationshipChange() As Boolean
	Property Get ColumnsAdded() As ModelColumnNames
	Property Get ColumnsDeleted() As ModelColumnNames
	Property Get ColumnsChanged() As ModelColumnChanges
	Property Get MeasuresAdded() As ModelMeasureNames
	Property Get UnknownChange() As Boolean
	Property Get Source() As XlModelChangeSource
End Class

Class ModelColumnName
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get TableName() As String
	Property Get ColumnName() As String
End Class

Class ModelColumnNames
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelColumnName
	Property Get [_Default](ByVal Index As Variant) As ModelColumnName
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class ModelColumnChange
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get TableName() As String
	Property Get ColumnName() As String
End Class

Class ModelColumnChanges
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelColumnChange
	Property Get [_Default](ByVal Index As Variant) As ModelColumnChange
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class ModelMeasureName
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get TableName() As String
	Property Get MeasureName() As String
End Class

Class ModelMeasureNames
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelMeasureName
	Property Get [_Default](ByVal Index As Variant) As ModelMeasureName
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class WorkbookQuery
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Property Get [_Default]() As String
	Property Let [_Default](ByVal RHS As String)
	Attribute [_Default].VB_UserMemId = 0
	Sub Delete(Optional ByVal DeleteConnection As Variant)
	Sub Refresh()
End Class

Class Queries
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Add(ByVal Name As String, ByVal Formula As String, Optional ByVal Description As Variant) As WorkbookQuery
	Function Item(ByVal NameOrIndex As Variant) As WorkbookQuery
	Property Get [_Default](ByVal NameOrIndex As Variant) As WorkbookQuery
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get FastCombine() As Boolean
	Property Let FastCombine(ByVal RHS As Boolean)
End Class

Class ModelMeasure
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get AssociatedTable() As ModelTable
	Property Set AssociatedTable(ByVal RHS As ModelTable)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
	Property Get FormatInformation() As Variant
	Property Let FormatInformation(ByVal RHS As Variant)
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Sub Delete()
End Class

Class ModelMeasures
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ModelMeasure
	Property Get [_Default](ByVal Index As Variant) As ModelMeasure
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Add(ByVal MeasureName As String, ByVal AssociatedTable As ModelTable, ByVal Formula As String, ByVal FormatInformation As Variant, Optional ByVal Description As Variant) As ModelMeasure
End Class

Class ModelFormatGeneral
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
End Class

Class ModelFormatDate
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get FormatString() As String
	Property Let FormatString(ByVal RHS As String)
End Class

Class ModelFormatDecimalNumber
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get UseThousandSeparator() As Boolean
	Property Let UseThousandSeparator(ByVal RHS As Boolean)
	Property Get DecimalPlaces() As Long
	Property Let DecimalPlaces(ByVal RHS As Long)
End Class

Class ModelFormatWholeNumber
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get UseThousandSeparator() As Boolean
	Property Let UseThousandSeparator(ByVal RHS As Boolean)
End Class

Class ModelFormatPercentageNumber
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get UseThousandSeparator() As Boolean
	Property Let UseThousandSeparator(ByVal RHS As Boolean)
	Property Get DecimalPlaces() As Long
	Property Let DecimalPlaces(ByVal RHS As Long)
End Class

Class ModelFormatScientificNumber
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get DecimalPlaces() As Long
	Property Let DecimalPlaces(ByVal RHS As Long)
End Class

Class ModelFormatCurrency
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Symbol() As String
	Property Let Symbol(ByVal RHS As String)
	Property Get DecimalPlaces() As Long
	Property Let DecimalPlaces(ByVal RHS As Long)
End Class

Class ModelFormatBoolean
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
End Class

Class PublishedDocs
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As PublishedDoc
	Property Get [_NewEnum]() As Any
	Function [_Default](ByVal Index As Long) As PublishedDoc
	Attribute [_Default].VB_UserMemId = 0
End Class

Class PublishedDoc
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Title() As String
	Property Get DisclosureScope() As Long
	Property Get Url() As String
	Property Get PublishedDate() As Date
End Class

Class SeriesGradientStopColorFormat
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get TintAndShade() As Single
	Property Let TintAndShade(ByVal RHS As Single)
	Property Get ObjectThemeColor() As Office.MsoThemeColorIndex
	Property Let ObjectThemeColor(ByVal RHS As Office.MsoThemeColorIndex)
	Property Get RGB() As Long
	Property Let RGB(ByVal RHS As Long)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Type() As Office.MsoColorType
End Class

Class ChartSeriesGradientStopData
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get StopColor() As SeriesGradientStopColorFormat
	Property Get StopPositionType() As XlGradientStopPositionType
	Property Let StopPositionType(ByVal RHS As XlGradientStopPositionType)
	Property Get StopValue() As String
	Property Let StopValue(ByVal RHS As String)
End Class

Class DefaultPivotTableLayoutOptions
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get InGridDropZones() As Boolean
	Property Let InGridDropZones(ByVal RHS As Boolean)
	Property Get DisplayFieldCaptions() As Boolean
	Property Let DisplayFieldCaptions(ByVal RHS As Boolean)
	Property Get FieldListSortAscending() As Boolean
	Property Let FieldListSortAscending(ByVal RHS As Boolean)
	Property Get ViewCalculatedMembers() As Boolean
	Property Let ViewCalculatedMembers(ByVal RHS As Boolean)
	Property Get DisplayContextTooltips() As Boolean
	Property Let DisplayContextTooltips(ByVal RHS As Boolean)
	Property Get ShowDrillIndicators() As Boolean
	Property Let ShowDrillIndicators(ByVal RHS As Boolean)
	Property Get DisplayEmptyColumn() As Boolean
	Property Let DisplayEmptyColumn(ByVal RHS As Boolean)
	Property Get DisplayEmptyRow() As Boolean
	Property Let DisplayEmptyRow(ByVal RHS As Boolean)
	Property Get DisplayMemberPropertyTooltips() As Boolean
	Property Let DisplayMemberPropertyTooltips(ByVal RHS As Boolean)
	Property Get ShowValuesRow() As Boolean
	Property Let ShowValuesRow(ByVal RHS As Boolean)
	Property Get DisplayNullString() As Boolean
	Property Let DisplayNullString(ByVal RHS As Boolean)
	Property Get NullString() As String
	Property Let NullString(ByVal RHS As String)
	Property Get DisplayErrorString() As Boolean
	Property Let DisplayErrorString(ByVal RHS As Boolean)
	Property Get ErrorString() As String
	Property Let ErrorString(ByVal RHS As String)
	Property Get HasAutoFormat() As Boolean
	Property Let HasAutoFormat(ByVal RHS As Boolean)
	Property Get PageFieldOrder() As Boolean
	Property Let PageFieldOrder(ByVal RHS As Boolean)
	Property Get MergeLabels() As Boolean
	Property Let MergeLabels(ByVal RHS As Boolean)
	Property Get PreserveFormatting() As Boolean
	Property Let PreserveFormatting(ByVal RHS As Boolean)
	Property Get PageFieldWrapCount() As Long
	Property Let PageFieldWrapCount(ByVal RHS As Long)
	Property Get CompactRowIndent() As Long
	Property Let CompactRowIndent(ByVal RHS As Long)
	Property Get PrintDrillIndicators() As Boolean
	Property Let PrintDrillIndicators(ByVal RHS As Boolean)
	Property Get RepeatItemsOnEachPrintedPage() As Boolean
	Property Let RepeatItemsOnEachPrintedPage(ByVal RHS As Boolean)
	Property Get PrintTitles() As Boolean
	Property Let PrintTitles(ByVal RHS As Boolean)
	Property Get AllowMultipleFilters() As Boolean
	Property Let AllowMultipleFilters(ByVal RHS As Boolean)
	Property Get CalculatedMembersInFilters() As Boolean
	Property Let CalculatedMembersInFilters(ByVal RHS As Boolean)
	Property Get VisualTotalsForSets() As Boolean
	Property Let VisualTotalsForSets(ByVal RHS As Boolean)
	Property Get VisualTotals() As Boolean
	Property Let VisualTotals(ByVal RHS As Boolean)
	Property Get TotalsAnnotation() As Boolean
	Property Let TotalsAnnotation(ByVal RHS As Boolean)
	Property Get RowGrand() As Boolean
	Property Let RowGrand(ByVal RHS As Boolean)
	Property Get ColumnGrand() As Boolean
	Property Let ColumnGrand(ByVal RHS As Boolean)
	Property Get SubtotalHiddenPageItems() As Boolean
	Property Let SubtotalHiddenPageItems(ByVal RHS As Boolean)
	Property Get SortUsingCustomLists() As Boolean
	Property Let SortUsingCustomLists(ByVal RHS As Boolean)
	Property Get SaveData() As Boolean
	Property Let SaveData(ByVal RHS As Boolean)
	Property Get EnableDrilldown() As Boolean
	Property Let EnableDrilldown(ByVal RHS As Boolean)
	Property Get RefreshOnFileOpen() As Boolean
	Property Let RefreshOnFileOpen(ByVal RHS As Boolean)
	Property Get xlMissingItemsNone() As Long
	Property Let xlMissingItemsNone(ByVal RHS As Long)
	Property Get Subtotals() As Boolean
	Property Let Subtotals(ByVal RHS As Boolean)
	Property Get SubtotalLocation() As Boolean
	Property Let SubtotalLocation(ByVal RHS As Boolean)
	Property Get LayoutBlankLine() As Boolean
	Property Let LayoutBlankLine(ByVal RHS As Boolean)
	Property Get RowAxisLayout() As XlLayoutRowType
	Property Let RowAxisLayout(ByVal RHS As XlLayoutRowType)
	Property Get RepeatAllLabels() As XlPivotFieldRepeatLabels
	Property Let RepeatAllLabels(ByVal RHS As XlPivotFieldRepeatLabels)
	Property Get DisplayImmediateItems() As Boolean
	Property Let DisplayImmediateItems(ByVal RHS As Boolean)
	Property Get EnableWriteback() As Boolean
	Property Let EnableWriteback(ByVal RHS As Boolean)
End Class

Class CommentsThreaded
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As CommentThreaded
	Property Get [_Default](ByVal Index As Long) As CommentThreaded
	Attribute [_Default].VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class CommentThreaded
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Function AddReply(Optional ByVal Text As Variant) As CommentThreaded
	Sub Delete()
	Function Text(Optional ByVal Text As Variant, Optional ByVal Start As Variant, Optional ByVal Overwrite As Variant) As String
	Property Get Replies() As CommentsThreaded
	Property Get Author() As Author
	Property Get Date() As Variant
	Function Next() As CommentThreaded
	Function Previous() As CommentThreaded
	Property Get Resolved() As Boolean
	Property Let Resolved(ByVal RHS As Boolean)
End Class

Class Author
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get ProviderID() As String
	Property Get UserID() As String
End Class

Class NamedSheetViewCollection
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Add(ByVal Name As String) As NamedSheetView
	Function EnterTemporary() As NamedSheetView
	Sub Exit()
	Function GetActive() As NamedSheetView
	Function GetItem(ByVal Name As String) As NamedSheetView
	Function GetItemAt(ByVal Index As Long) As NamedSheetView
	Property Get [_NewEnum]() As Any
End Class

Class NamedSheetView
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Function Duplicate(Optional ByVal Name As Variant) As NamedSheetView
	Sub Activate()
	Sub Delete()
End Class

Class CellControl
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Type() As Variant
	Sub SetCheckbox()
	Sub [_Dummy5]()
	Attribute [_Dummy5].VB_MemberFlags = "41"
End Class

Class IDummy
	Sub [_ActiveSheetOrChart]()
	Sub RGB()
	Sub ChDir()
	Sub DoScript()
	Sub DirectObject()
	Sub RefreshDocument()
	Function AddSignatureLine(ByVal SigProv As Variant) As Office.Signature
	Function AddNonVisibleSignature(ByVal SigProv As Variant) As Office.Signature
	Property Get ShowSignaturesPane() As Boolean
	Property Let ShowSignaturesPane(ByVal RHS As Boolean)
	Sub ThemeFontScheme()
	Sub ThemeColorScheme()
	Sub ThemeEffectScheme()
	Sub Load()
End Class

Class ICanvasShapes
End Class

Class QueryTable
	Attribute VB_Creatable = True
	Event BeforeRefresh(ByRef Cancel As Boolean)
	Event AfterRefresh(ByVal Success As Boolean)
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get FieldNames() As Boolean
	Property Let FieldNames(ByVal RHS As Boolean)
	Property Get RowNumbers() As Boolean
	Property Let RowNumbers(ByVal RHS As Boolean)
	Property Get FillAdjacentFormulas() As Boolean
	Property Let FillAdjacentFormulas(ByVal RHS As Boolean)
	Property Get HasAutoFormat() As Boolean
	Property Let HasAutoFormat(ByVal RHS As Boolean)
	Attribute HasAutoFormat.VB_MemberFlags = "40"
	Property Get RefreshOnFileOpen() As Boolean
	Property Let RefreshOnFileOpen(ByVal RHS As Boolean)
	Property Get Refreshing() As Boolean
	Property Get FetchedRowOverflow() As Boolean
	Property Get BackgroundQuery() As Boolean
	Property Let BackgroundQuery(ByVal RHS As Boolean)
	Sub CancelRefresh()
	Property Get RefreshStyle() As XlCellInsertionMode
	Property Let RefreshStyle(ByVal RHS As XlCellInsertionMode)
	Property Get EnableRefresh() As Boolean
	Property Let EnableRefresh(ByVal RHS As Boolean)
	Property Get SavePassword() As Boolean
	Property Let SavePassword(ByVal RHS As Boolean)
	Property Get Destination() As Range
	Property Get Connection() As Variant
	Property Let Connection(ByVal RHS As Variant)
	Property Get Sql() As Variant
	Property Let Sql(ByVal RHS As Variant)
	Attribute Sql.VB_MemberFlags = "40"
	Property Get PostText() As String
	Property Let PostText(ByVal RHS As String)
	Property Get ResultRange() As Range
	Sub Delete()
	Function Refresh(Optional ByVal BackgroundQuery As Variant) As Boolean
	Property Get Parameters() As Parameters
	Property Get Recordset() As Object
	Property Set Recordset(ByVal RHS As Object)
	Property Get SaveData() As Boolean
	Property Let SaveData(ByVal RHS As Boolean)
	Property Get TablesOnlyFromHTML() As Boolean
	Property Let TablesOnlyFromHTML(ByVal RHS As Boolean)
	Attribute TablesOnlyFromHTML.VB_MemberFlags = "40"
	Property Get EnableEditing() As Boolean
	Property Let EnableEditing(ByVal RHS As Boolean)
	Property Get TextFilePlatform() As Long
	Property Let TextFilePlatform(ByVal RHS As Long)
	Property Get TextFileStartRow() As Long
	Property Let TextFileStartRow(ByVal RHS As Long)
	Property Get TextFileParseType() As XlTextParsingType
	Property Let TextFileParseType(ByVal RHS As XlTextParsingType)
	Property Get TextFileTextQualifier() As XlTextQualifier
	Property Let TextFileTextQualifier(ByVal RHS As XlTextQualifier)
	Property Get TextFileConsecutiveDelimiter() As Boolean
	Property Let TextFileConsecutiveDelimiter(ByVal RHS As Boolean)
	Property Get TextFileTabDelimiter() As Boolean
	Property Let TextFileTabDelimiter(ByVal RHS As Boolean)
	Property Get TextFileSemicolonDelimiter() As Boolean
	Property Let TextFileSemicolonDelimiter(ByVal RHS As Boolean)
	Property Get TextFileCommaDelimiter() As Boolean
	Property Let TextFileCommaDelimiter(ByVal RHS As Boolean)
	Property Get TextFileSpaceDelimiter() As Boolean
	Property Let TextFileSpaceDelimiter(ByVal RHS As Boolean)
	Property Get TextFileOtherDelimiter() As String
	Property Let TextFileOtherDelimiter(ByVal RHS As String)
	Property Get TextFileColumnDataTypes() As Variant
	Property Let TextFileColumnDataTypes(ByVal RHS As Variant)
	Property Get TextFileFixedColumnWidths() As Variant
	Property Let TextFileFixedColumnWidths(ByVal RHS As Variant)
	Property Get PreserveColumnInfo() As Boolean
	Property Let PreserveColumnInfo(ByVal RHS As Boolean)
	Property Get PreserveFormatting() As Boolean
	Property Let PreserveFormatting(ByVal RHS As Boolean)
	Property Get AdjustColumnWidth() As Boolean
	Property Let AdjustColumnWidth(ByVal RHS As Boolean)
	Property Get CommandText() As Variant
	Property Let CommandText(ByVal RHS As Variant)
	Property Get CommandType() As XlCmdType
	Property Let CommandType(ByVal RHS As XlCmdType)
	Property Get TextFilePromptOnRefresh() As Boolean
	Property Let TextFilePromptOnRefresh(ByVal RHS As Boolean)
	Property Get QueryType() As XlQueryType
	Property Get MaintainConnection() As Boolean
	Property Let MaintainConnection(ByVal RHS As Boolean)
	Property Get TextFileDecimalSeparator() As String
	Property Let TextFileDecimalSeparator(ByVal RHS As String)
	Property Get TextFileThousandsSeparator() As String
	Property Let TextFileThousandsSeparator(ByVal RHS As String)
	Property Get RefreshPeriod() As Long
	Property Let RefreshPeriod(ByVal RHS As Long)
	Sub ResetTimer()
	Property Get WebSelectionType() As XlWebSelectionType
	Property Let WebSelectionType(ByVal RHS As XlWebSelectionType)
	Property Get WebFormatting() As XlWebFormatting
	Property Let WebFormatting(ByVal RHS As XlWebFormatting)
	Property Get WebTables() As String
	Property Let WebTables(ByVal RHS As String)
	Property Get WebPreFormattedTextToColumns() As Boolean
	Property Let WebPreFormattedTextToColumns(ByVal RHS As Boolean)
	Property Get WebSingleBlockTextImport() As Boolean
	Property Let WebSingleBlockTextImport(ByVal RHS As Boolean)
	Property Get WebDisableDateRecognition() As Boolean
	Property Let WebDisableDateRecognition(ByVal RHS As Boolean)
	Property Get WebConsecutiveDelimitersAsOne() As Boolean
	Property Let WebConsecutiveDelimitersAsOne(ByVal RHS As Boolean)
	Property Get WebDisableRedirections() As Boolean
	Property Let WebDisableRedirections(ByVal RHS As Boolean)
	Property Get EditWebPage() As Variant
	Property Let EditWebPage(ByVal RHS As Variant)
	Property Get SourceConnectionFile() As String
	Property Let SourceConnectionFile(ByVal RHS As String)
	Property Get SourceDataFile() As String
	Property Let SourceDataFile(ByVal RHS As String)
	Property Get RobustConnect() As XlRobustConnect
	Property Let RobustConnect(ByVal RHS As XlRobustConnect)
	Property Get TextFileTrailingMinusNumbers() As Boolean
	Property Let TextFileTrailingMinusNumbers(ByVal RHS As Boolean)
	Sub SaveAsODC(ByVal ODCFileName As String, Optional ByVal Description As Variant, Optional ByVal Keywords As Variant)
	Property Get ListObject() As ListObject
	Property Get TextFileVisualLayout() As XlTextVisualLayoutType
	Property Let TextFileVisualLayout(ByVal RHS As XlTextVisualLayoutType)
	Property Get WorkbookConnection() As WorkbookConnection
	Property Get [_Sort]() As Sort
	Attribute [_Sort].VB_MemberFlags = "40"
	Property Get Sort() As Sort
End Class

Class Application
	Attribute VB_Creatable = True
	Event NewWorkbook(ByVal Wb As Workbook)
	Event SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
	Event SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Event SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Event SheetActivate(ByVal Sh As Object)
	Event SheetDeactivate(ByVal Sh As Object)
	Event SheetCalculate(ByVal Sh As Object)
	Event SheetChange(ByVal Sh As Object, ByVal Target As Range)
	Event WorkbookOpen(ByVal Wb As Workbook)
	Event WorkbookActivate(ByVal Wb As Workbook)
	Event WorkbookDeactivate(ByVal Wb As Workbook)
	Event WorkbookBeforeClose(ByVal Wb As Workbook, ByRef Cancel As Boolean)
	Event WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Event WorkbookBeforePrint(ByVal Wb As Workbook, ByRef Cancel As Boolean)
	Event WorkbookNewSheet(ByVal Wb As Workbook, ByVal Sh As Object)
	Event WorkbookAddinInstall(ByVal Wb As Workbook)
	Event WorkbookAddinUninstall(ByVal Wb As Workbook)
	Event WindowResize(ByVal Wb As Workbook, ByVal Wn As Window)
	Event WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
	Event WindowDeactivate(ByVal Wb As Workbook, ByVal Wn As Window)
	Event SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
	Event SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Event WorkbookPivotTableCloseConnection(ByVal Wb As Workbook, ByVal Target As PivotTable)
	Event WorkbookPivotTableOpenConnection(ByVal Wb As Workbook, ByVal Target As PivotTable)
	Event WorkbookSync(ByVal Wb As Workbook, ByVal SyncEventType As Office.MsoSyncEventType)
	Event WorkbookBeforeXmlImport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByVal IsRefresh As Boolean, ByRef Cancel As Boolean)
	Event WorkbookAfterXmlImport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal IsRefresh As Boolean, ByVal Result As XlXmlImportResult)
	Event WorkbookBeforeXmlExport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByRef Cancel As Boolean)
	Event WorkbookAfterXmlExport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByVal Result As XlXmlExportResult)
	Event WorkbookRowsetComplete(ByVal Wb As Workbook, ByVal Description As String, ByVal Sheet As String, ByVal Success As Boolean)
	Event AfterCalculate()
	Event SheetPivotTableAfterValueChange(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal TargetRange As Range)
	Event SheetPivotTableBeforeAllocateChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Event SheetPivotTableBeforeCommitChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Event SheetPivotTableBeforeDiscardChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long)
	Event ProtectedViewWindowOpen(ByVal Pvw As ProtectedViewWindow)
	Event ProtectedViewWindowBeforeEdit(ByVal Pvw As ProtectedViewWindow, ByRef Cancel As Boolean)
	Event ProtectedViewWindowBeforeClose(ByVal Pvw As ProtectedViewWindow, ByVal Reason As XlProtectedViewCloseReason, ByRef Cancel As Boolean)
	Event ProtectedViewWindowResize(ByVal Pvw As ProtectedViewWindow)
	Event ProtectedViewWindowActivate(ByVal Pvw As ProtectedViewWindow)
	Event ProtectedViewWindowDeactivate(ByVal Pvw As ProtectedViewWindow)
	Event WorkbookAfterSave(ByVal Wb As Workbook, ByVal Success As Boolean)
	Event WorkbookNewChart(ByVal Wb As Workbook, ByVal Ch As Chart)
	Event SheetLensGalleryRenderComplete(ByVal Sh As Object)
	Event SheetTableUpdate(ByVal Sh As Object, ByVal Target As TableObject)
	Event WorkbookModelChange(ByVal Wb As Workbook, ByVal Changes As ModelChanges)
	Event SheetBeforeDelete(ByVal Sh As Object)
	Event WorkbookBeforeRemoteChange(ByVal Wb As Workbook)
	Event WorkbookAfterRemoteChange(ByVal Wb As Workbook)
	Event RemoteSheetChange(ByVal Sh As Object, ByVal Target As Range)
	Attribute RemoteSheetChange.VB_MemberFlags = "40"
	Event RemoteWorkbookNewSheet(ByVal Wb As Workbook, ByVal Sh As Object)
	Attribute RemoteWorkbookNewSheet.VB_MemberFlags = "40"
	Event RemoteWorkbookNewChart(ByVal Wb As Workbook, ByVal Ch As Chart)
	Attribute RemoteWorkbookNewChart.VB_MemberFlags = "40"
	Event RemoteSheetBeforeDelete(ByVal Sh As Object)
	Attribute RemoteSheetBeforeDelete.VB_MemberFlags = "40"
	Event RemoteSheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Attribute RemoteSheetPivotTableUpdate.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Application
	Property Get ActiveCell() As Range
	Property Get ActiveChart() As Chart
	Property Get ActiveDialog() As DialogSheet
	Attribute ActiveDialog.VB_MemberFlags = "40"
	Property Get ActiveMenuBar() As MenuBar
	Attribute ActiveMenuBar.VB_MemberFlags = "40"
	Property Get ActivePrinter() As String
	Property Let ActivePrinter(ByVal RHS As String)
	Property Get ActiveSheet() As Object
	Property Get ActiveWindow() As Window
	Property Get ActiveWorkbook() As Workbook
	Property Get AddIns() As AddIns
	Property Get Assistant() As Office.Assistant
	Attribute Assistant.VB_MemberFlags = "40"
	Sub Calculate()
	Property Get Cells() As Range
	Property Get Charts() As Sheets
	Property Get Columns() As Range
	Property Get CommandBars() As Office.CommandBars
	Property Get DDEAppReturnCode() As Long
	Sub DDEExecute(ByVal Channel As Long, ByVal String As String)
	Function DDEInitiate(ByVal App As String, ByVal Topic As String) As Long
	Sub DDEPoke(ByVal Channel As Long, ByVal Item As Variant, ByVal Data As Variant)
	Function DDERequest(ByVal Channel As Long, ByVal Item As String) As Variant
	Sub DDETerminate(ByVal Channel As Long)
	Property Get DialogSheets() As Sheets
	Attribute DialogSheets.VB_MemberFlags = "40"
	Function Evaluate(ByVal Name As Variant) As Variant
	Function [_Evaluate](ByVal Name As Variant) As Variant
	Function ExecuteExcel4Macro(ByVal String As String) As Variant
	Function Intersect(ByVal Arg1 As Range, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Range
	Property Get MenuBars() As MenuBars
	Attribute MenuBars.VB_MemberFlags = "40"
	Property Get Modules() As Modules
	Attribute Modules.VB_MemberFlags = "40"
	Property Get Names() As Names
	Property Get Range(ByVal Cell1 As Variant, Optional ByVal Cell2 As Variant) As Range
	Property Get Rows() As Range
	Function Run(Optional ByVal Macro As Variant, Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Function [_Run2](Optional ByVal Macro As Variant, Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Property Get Selection() As Object
	Sub SendKeys(ByVal Keys As Variant, Optional ByVal Wait As Variant)
	Property Get Sheets() As Sheets
	Property Get ShortcutMenus(ByVal Index As Long) As Menu
	Attribute ShortcutMenus.VB_MemberFlags = "40"
	Property Get ThisWorkbook() As Workbook
	Property Get Toolbars() As Toolbars
	Attribute Toolbars.VB_MemberFlags = "40"
	Function Union(ByVal Arg1 As Range, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Range
	Property Get Windows() As Windows
	Property Get Workbooks() As Workbooks
	Property Get WorksheetFunction() As WorksheetFunction
	Property Get Worksheets() As Sheets
	Property Get Excel4IntlMacroSheets() As Sheets
	Property Get Excel4MacroSheets() As Sheets
	Sub ActivateMicrosoftApp(ByVal Index As XlMSApplication)
	Sub AddChartAutoFormat(ByVal Chart As Variant, ByVal Name As String, Optional ByVal Description As Variant)
	Attribute AddChartAutoFormat.VB_MemberFlags = "40"
	Sub AddCustomList(ByVal ListArray As Variant, Optional ByVal ByRow As Variant)
	Property Get AlertBeforeOverwriting() As Boolean
	Property Let AlertBeforeOverwriting(ByVal RHS As Boolean)
	Property Get AltStartupPath() As String
	Property Let AltStartupPath(ByVal RHS As String)
	Property Get AskToUpdateLinks() As Boolean
	Property Let AskToUpdateLinks(ByVal RHS As Boolean)
	Property Get EnableAnimations() As Boolean
	Property Let EnableAnimations(ByVal RHS As Boolean)
	Property Get AutoCorrect() As AutoCorrect
	Property Get Build() As Long
	Property Get CalculateBeforeSave() As Boolean
	Property Let CalculateBeforeSave(ByVal RHS As Boolean)
	Property Get Calculation() As XlCalculation
	Property Let Calculation(ByVal RHS As XlCalculation)
	Property Get Caller(Optional ByVal Index As Variant) As Variant
	Property Get CanPlaySounds() As Boolean
	Property Get CanRecordSounds() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get CellDragAndDrop() As Boolean
	Property Let CellDragAndDrop(ByVal RHS As Boolean)
	Function CentimetersToPoints(ByVal Centimeters As Double) As Double
	Function CheckSpelling(ByVal Word As String, Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant) As Boolean
	Property Get ClipboardFormats(Optional ByVal Index As Variant) As Variant
	Property Get DisplayClipboardWindow() As Boolean
	Property Let DisplayClipboardWindow(ByVal RHS As Boolean)
	Property Get ColorButtons() As Boolean
	Property Let ColorButtons(ByVal RHS As Boolean)
	Attribute ColorButtons.VB_MemberFlags = "40"
	Property Get CommandUnderlines() As XlCommandUnderlines
	Property Let CommandUnderlines(ByVal RHS As XlCommandUnderlines)
	Property Get ConstrainNumeric() As Boolean
	Property Let ConstrainNumeric(ByVal RHS As Boolean)
	Function ConvertFormula(ByVal Formula As Variant, ByVal FromReferenceStyle As XlReferenceStyle, Optional ByVal ToReferenceStyle As Variant, Optional ByVal ToAbsolute As Variant, Optional ByVal RelativeTo As Variant) As Variant
	Property Get CopyObjectsWithCells() As Boolean
	Property Let CopyObjectsWithCells(ByVal RHS As Boolean)
	Property Get Cursor() As XlMousePointer
	Property Let Cursor(ByVal RHS As XlMousePointer)
	Property Get CustomListCount() As Long
	Property Get CutCopyMode() As XlCutCopyMode
	Property Let CutCopyMode(ByVal RHS As XlCutCopyMode)
	Property Get DataEntryMode() As Long
	Property Let DataEntryMode(ByVal RHS As Long)
	Function Dummy1(Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant) As Variant
	Attribute Dummy1.VB_MemberFlags = "40"
	Function Dummy2(Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant) As Variant
	Attribute Dummy2.VB_MemberFlags = "40"
	Function Dummy3() As Variant
	Attribute Dummy3.VB_MemberFlags = "40"
	Function Dummy4(Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant) As Variant
	Attribute Dummy4.VB_MemberFlags = "40"
	Function Dummy5(Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant) As Variant
	Attribute Dummy5.VB_MemberFlags = "40"
	Function Dummy6() As Variant
	Attribute Dummy6.VB_MemberFlags = "40"
	Function Dummy7() As Variant
	Attribute Dummy7.VB_MemberFlags = "40"
	Function Dummy8(Optional ByVal Arg1 As Variant) As Variant
	Attribute Dummy8.VB_MemberFlags = "40"
	Function Dummy9() As Variant
	Attribute Dummy9.VB_MemberFlags = "40"
	Function Dummy10(Optional ByVal arg As Variant) As Boolean
	Attribute Dummy10.VB_MemberFlags = "40"
	Sub Dummy11()
	Attribute Dummy11.VB_MemberFlags = "40"
	Property Get [_Default]() As String
	Attribute [_Default].VB_UserMemId = 0
	Property Get DefaultFilePath() As String
	Property Let DefaultFilePath(ByVal RHS As String)
	Sub DeleteChartAutoFormat(ByVal Name As String)
	Attribute DeleteChartAutoFormat.VB_MemberFlags = "40"
	Sub DeleteCustomList(ByVal ListNum As Long)
	Property Get Dialogs() As Dialogs
	Property Get DisplayAlerts() As Boolean
	Property Let DisplayAlerts(ByVal RHS As Boolean)
	Property Get DisplayFormulaBar() As Boolean
	Property Let DisplayFormulaBar(ByVal RHS As Boolean)
	Property Get DisplayFullScreen() As Boolean
	Property Let DisplayFullScreen(ByVal RHS As Boolean)
	Property Get DisplayNoteIndicator() As Boolean
	Property Let DisplayNoteIndicator(ByVal RHS As Boolean)
	Property Get DisplayCommentIndicator() As XlCommentDisplayMode
	Property Let DisplayCommentIndicator(ByVal RHS As XlCommentDisplayMode)
	Property Get DisplayExcel4Menus() As Boolean
	Property Let DisplayExcel4Menus(ByVal RHS As Boolean)
	Property Get DisplayRecentFiles() As Boolean
	Property Let DisplayRecentFiles(ByVal RHS As Boolean)
	Property Get DisplayScrollBars() As Boolean
	Property Let DisplayScrollBars(ByVal RHS As Boolean)
	Property Get DisplayStatusBar() As Boolean
	Property Let DisplayStatusBar(ByVal RHS As Boolean)
	Sub DoubleClick()
	Property Get EditDirectlyInCell() As Boolean
	Property Let EditDirectlyInCell(ByVal RHS As Boolean)
	Property Get EnableAutoComplete() As Boolean
	Property Let EnableAutoComplete(ByVal RHS As Boolean)
	Property Get EnableCancelKey() As XlEnableCancelKey
	Property Let EnableCancelKey(ByVal RHS As XlEnableCancelKey)
	Property Get EnableSound() As Boolean
	Property Let EnableSound(ByVal RHS As Boolean)
	Property Get EnableTipWizard() As Boolean
	Property Let EnableTipWizard(ByVal RHS As Boolean)
	Attribute EnableTipWizard.VB_MemberFlags = "40"
	Property Get FileConverters(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant) As Variant
	Property Get FileSearch() As Office.FileSearch
	Attribute FileSearch.VB_MemberFlags = "40"
	Property Get FileFind() As Office.IFind
	Attribute FileFind.VB_MemberFlags = "40"
	Sub [_FindFile]()
	Attribute [_FindFile].VB_MemberFlags = "40"
	Property Get FixedDecimal() As Boolean
	Property Let FixedDecimal(ByVal RHS As Boolean)
	Property Get FixedDecimalPlaces() As Long
	Property Let FixedDecimalPlaces(ByVal RHS As Long)
	Function GetCustomListContents(ByVal ListNum As Long) As Variant
	Function GetCustomListNum(ByVal ListArray As Variant) As Long
	Function GetOpenFilename(Optional ByVal FileFilter As Variant, Optional ByVal FilterIndex As Variant, Optional ByVal Title As Variant, Optional ByVal ButtonText As Variant, Optional ByVal MultiSelect As Variant) As Variant
	Function GetSaveAsFilename(Optional ByVal InitialFilename As Variant, Optional ByVal FileFilter As Variant, Optional ByVal FilterIndex As Variant, Optional ByVal Title As Variant, Optional ByVal ButtonText As Variant) As Variant
	Sub Goto(Optional ByVal Reference As Variant, Optional ByVal Scroll As Variant)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Sub Help(Optional ByVal HelpFile As Variant, Optional ByVal HelpContextID As Variant)
	Property Get IgnoreRemoteRequests() As Boolean
	Property Let IgnoreRemoteRequests(ByVal RHS As Boolean)
	Function InchesToPoints(ByVal Inches As Double) As Double
	Function InputBox(ByVal Prompt As String, Optional ByVal Title As Variant, Optional ByVal Default As Variant, Optional ByVal Left As Variant, Optional ByVal Top As Variant, Optional ByVal HelpFile As Variant, Optional ByVal HelpContextID As Variant, Optional ByVal Type As Variant) As Variant
	Property Get Interactive() As Boolean
	Property Let Interactive(ByVal RHS As Boolean)
	Property Get International(Optional ByVal Index As Variant) As Variant
	Property Get Iteration() As Boolean
	Property Let Iteration(ByVal RHS As Boolean)
	Property Get LargeButtons() As Boolean
	Property Let LargeButtons(ByVal RHS As Boolean)
	Attribute LargeButtons.VB_MemberFlags = "40"
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get LibraryPath() As String
	Sub [_MacroOptions](Optional ByVal Macro As Variant, Optional ByVal Description As Variant, Optional ByVal HasMenu As Variant, Optional ByVal MenuText As Variant, Optional ByVal HasShortcutKey As Variant, Optional ByVal ShortcutKey As Variant, Optional ByVal Category As Variant, Optional ByVal StatusBar As Variant, Optional ByVal HelpContextID As Variant, Optional ByVal HelpFile As Variant)
	Attribute [_MacroOptions].VB_MemberFlags = "40"
	Sub MailLogoff()
	Sub MailLogon(Optional ByVal Name As Variant, Optional ByVal Password As Variant, Optional ByVal DownloadNewMail As Variant)
	Property Get MailSession() As Variant
	Property Get MailSystem() As XlMailSystem
	Property Get MathCoprocessorAvailable() As Boolean
	Property Get MaxChange() As Double
	Property Let MaxChange(ByVal RHS As Double)
	Property Get MaxIterations() As Long
	Property Let MaxIterations(ByVal RHS As Long)
	Property Get MemoryFree() As Long
	Attribute MemoryFree.VB_MemberFlags = "40"
	Property Get MemoryTotal() As Long
	Attribute MemoryTotal.VB_MemberFlags = "40"
	Property Get MemoryUsed() As Long
	Attribute MemoryUsed.VB_MemberFlags = "40"
	Property Get MouseAvailable() As Boolean
	Property Get MoveAfterReturn() As Boolean
	Property Let MoveAfterReturn(ByVal RHS As Boolean)
	Property Get MoveAfterReturnDirection() As XlDirection
	Property Let MoveAfterReturnDirection(ByVal RHS As XlDirection)
	Property Get RecentFiles() As RecentFiles
	Property Get Name() As String
	Function NextLetter() As Workbook
	Property Get NetworkTemplatesPath() As String
	Property Get ODBCErrors() As ODBCErrors
	Property Get ODBCTimeout() As Long
	Property Let ODBCTimeout(ByVal RHS As Long)
	Property Get OnCalculate() As String
	Property Let OnCalculate(ByVal RHS As String)
	Attribute OnCalculate.VB_MemberFlags = "40"
	Property Get OnData() As String
	Property Let OnData(ByVal RHS As String)
	Attribute OnData.VB_MemberFlags = "40"
	Property Get OnDoubleClick() As String
	Property Let OnDoubleClick(ByVal RHS As String)
	Attribute OnDoubleClick.VB_MemberFlags = "40"
	Property Get OnEntry() As String
	Property Let OnEntry(ByVal RHS As String)
	Attribute OnEntry.VB_MemberFlags = "40"
	Sub OnKey(ByVal Key As String, Optional ByVal Procedure As Variant)
	Sub OnRepeat(ByVal Text As String, ByVal Procedure As String)
	Property Get OnSheetActivate() As String
	Property Let OnSheetActivate(ByVal RHS As String)
	Attribute OnSheetActivate.VB_MemberFlags = "40"
	Property Get OnSheetDeactivate() As String
	Property Let OnSheetDeactivate(ByVal RHS As String)
	Attribute OnSheetDeactivate.VB_MemberFlags = "40"
	Sub OnTime(ByVal EarliestTime As Variant, ByVal Procedure As String, Optional ByVal LatestTime As Variant, Optional ByVal Schedule As Variant)
	Sub OnUndo(ByVal Text As String, ByVal Procedure As String)
	Property Get OnWindow() As String
	Property Let OnWindow(ByVal RHS As String)
	Property Get OperatingSystem() As String
	Property Get OrganizationName() As String
	Property Get Path() As String
	Property Get PathSeparator() As String
	Property Get PreviousSelections(Optional ByVal Index As Variant) As Variant
	Property Get PivotTableSelection() As Boolean
	Property Let PivotTableSelection(ByVal RHS As Boolean)
	Property Get PromptForSummaryInfo() As Boolean
	Property Let PromptForSummaryInfo(ByVal RHS As Boolean)
	Sub Quit()
	Sub RecordMacro(Optional ByVal BasicCode As Variant, Optional ByVal XlmCode As Variant)
	Property Get RecordRelative() As Boolean
	Property Get ReferenceStyle() As XlReferenceStyle
	Property Let ReferenceStyle(ByVal RHS As XlReferenceStyle)
	Property Get RegisteredFunctions(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant) As Variant
	Function RegisterXLL(ByVal Filename As String) As Boolean
	Sub Repeat()
	Sub ResetTipWizard()
	Attribute ResetTipWizard.VB_MemberFlags = "40"
	Property Get RollZoom() As Boolean
	Property Let RollZoom(ByVal RHS As Boolean)
	Sub Save(Optional ByVal Filename As Variant)
	Attribute Save.VB_MemberFlags = "40"
	Sub SaveWorkspace(Optional ByVal Filename As Variant)
	Attribute SaveWorkspace.VB_MemberFlags = "40"
	Property Get ScreenUpdating() As Boolean
	Property Let ScreenUpdating(ByVal RHS As Boolean)
	Sub SetDefaultChart(Optional ByVal FormatName As Variant, Optional ByVal Gallery As Variant)
	Attribute SetDefaultChart.VB_MemberFlags = "40"
	Property Get SheetsInNewWorkbook() As Long
	Property Let SheetsInNewWorkbook(ByVal RHS As Long)
	Property Get ShowChartTipNames() As Boolean
	Property Let ShowChartTipNames(ByVal RHS As Boolean)
	Property Get ShowChartTipValues() As Boolean
	Property Let ShowChartTipValues(ByVal RHS As Boolean)
	Property Get StandardFont() As String
	Property Let StandardFont(ByVal RHS As String)
	Property Get StandardFontSize() As Double
	Property Let StandardFontSize(ByVal RHS As Double)
	Property Get StartupPath() As String
	Property Get StatusBar() As Variant
	Property Let StatusBar(ByVal RHS As Variant)
	Property Get TemplatesPath() As String
	Property Get ShowToolTips() As Boolean
	Property Let ShowToolTips(ByVal RHS As Boolean)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get DefaultSaveFormat() As XlFileFormat
	Property Let DefaultSaveFormat(ByVal RHS As XlFileFormat)
	Property Get TransitionMenuKey() As String
	Property Let TransitionMenuKey(ByVal RHS As String)
	Property Get TransitionMenuKeyAction() As Long
	Property Let TransitionMenuKeyAction(ByVal RHS As Long)
	Property Get TransitionNavigKeys() As Boolean
	Property Let TransitionNavigKeys(ByVal RHS As Boolean)
	Sub Undo()
	Property Get UsableHeight() As Double
	Property Get UsableWidth() As Double
	Property Get UserControl() As Boolean
	Property Let UserControl(ByVal RHS As Boolean)
	Property Get UserName() As String
	Property Let UserName(ByVal RHS As String)
	Property Get Value() As String
	Property Get VBE() As VBIDE.VBE
	Property Get Version() As String
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Sub Volatile(Optional ByVal Volatile As Variant)
	Sub [_Wait](ByVal Time As Variant)
	Attribute [_Wait].VB_MemberFlags = "40"
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get WindowsForPens() As Boolean
	Property Get WindowState() As XlWindowState
	Property Let WindowState(ByVal RHS As XlWindowState)
	Property Get UILanguage() As Long
	Property Let UILanguage(ByVal RHS As Long)
	Attribute UILanguage.VB_MemberFlags = "40"
	Property Get DefaultSheetDirection() As Long
	Property Let DefaultSheetDirection(ByVal RHS As Long)
	Property Get CursorMovement() As Long
	Property Let CursorMovement(ByVal RHS As Long)
	Property Get ControlCharacters() As Boolean
	Property Let ControlCharacters(ByVal RHS As Boolean)
	Function [_WSFunction](Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Attribute [_WSFunction].VB_MemberFlags = "40"
	Property Get EnableEvents() As Boolean
	Property Let EnableEvents(ByVal RHS As Boolean)
	Property Get DisplayInfoWindow() As Boolean
	Property Let DisplayInfoWindow(ByVal RHS As Boolean)
	Attribute DisplayInfoWindow.VB_MemberFlags = "40"
	Function Wait(ByVal Time As Variant) As Boolean
	Property Get ExtendList() As Boolean
	Property Let ExtendList(ByVal RHS As Boolean)
	Property Get OLEDBErrors() As OLEDBErrors
	Function GetPhonetic(Optional ByVal Text As Variant) As String
	Property Get COMAddIns() As Office.COMAddIns
	Property Get DefaultWebOptions() As DefaultWebOptions
	Property Get ProductCode() As String
	Property Get UserLibraryPath() As String
	Property Get AutoPercentEntry() As Boolean
	Property Let AutoPercentEntry(ByVal RHS As Boolean)
	Property Get LanguageSettings() As Office.LanguageSettings
	Property Get Dummy101() As Object
	Attribute Dummy101.VB_MemberFlags = "40"
	Sub Dummy12(ByVal p1 As PivotTable, ByVal p2 As PivotTable)
	Attribute Dummy12.VB_MemberFlags = "40"
	Property Get AnswerWizard() As Office.AnswerWizard
	Attribute AnswerWizard.VB_MemberFlags = "40"
	Sub CalculateFull()
	Function FindFile() As Boolean
	Property Get CalculationVersion() As Long
	Property Get ShowWindowsInTaskbar() As Boolean
	Property Let ShowWindowsInTaskbar(ByVal RHS As Boolean)
	Attribute ShowWindowsInTaskbar.VB_MemberFlags = "40"
	Property Get FeatureInstall() As Office.MsoFeatureInstall
	Property Let FeatureInstall(ByVal RHS As Office.MsoFeatureInstall)
	Property Get Ready() As Boolean
	Function Dummy13(ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Attribute Dummy13.VB_MemberFlags = "40"
	Property Get FindFormat() As CellFormat
	Property Set FindFormat(ByVal RHS As CellFormat)
	Property Get ReplaceFormat() As CellFormat
	Property Set ReplaceFormat(ByVal RHS As CellFormat)
	Property Get UsedObjects() As UsedObjects
	Property Get CalculationState() As XlCalculationState
	Property Get CalculationInterruptKey() As XlCalculationInterruptKey
	Property Let CalculationInterruptKey(ByVal RHS As XlCalculationInterruptKey)
	Property Get Watches() As Watches
	Property Get DisplayFunctionToolTips() As Boolean
	Property Let DisplayFunctionToolTips(ByVal RHS As Boolean)
	Property Get AutomationSecurity() As Office.MsoAutomationSecurity
	Property Let AutomationSecurity(ByVal RHS As Office.MsoAutomationSecurity)
	Property Get FileDialog(ByVal fileDialogType As Office.MsoFileDialogType) As Office.FileDialog
	Sub Dummy14()
	Attribute Dummy14.VB_MemberFlags = "40"
	Sub CalculateFullRebuild()
	Property Get DisplayPasteOptions() As Boolean
	Property Let DisplayPasteOptions(ByVal RHS As Boolean)
	Property Get DisplayInsertOptions() As Boolean
	Property Let DisplayInsertOptions(ByVal RHS As Boolean)
	Property Get GenerateGetPivotData() As Boolean
	Property Let GenerateGetPivotData(ByVal RHS As Boolean)
	Property Get AutoRecover() As AutoRecover
	Property Get Hwnd() As Long
	Property Get Hinstance() As Long
	Sub CheckAbort(Optional ByVal KeepAbort As Variant)
	Property Get ErrorCheckingOptions() As ErrorCheckingOptions
	Property Get AutoFormatAsYouTypeReplaceHyperlinks() As Boolean
	Property Let AutoFormatAsYouTypeReplaceHyperlinks(ByVal RHS As Boolean)
	Property Get SmartTagRecognizers() As SmartTagRecognizers
	Attribute SmartTagRecognizers.VB_MemberFlags = "40"
	Property Get NewWorkbook() As Office.NewFile
	Property Get SpellingOptions() As SpellingOptions
	Property Get Speech() As Speech
	Property Get MapPaperSize() As Boolean
	Property Let MapPaperSize(ByVal RHS As Boolean)
	Property Get ShowStartupDialog() As Boolean
	Property Let ShowStartupDialog(ByVal RHS As Boolean)
	Property Get DecimalSeparator() As String
	Property Let DecimalSeparator(ByVal RHS As String)
	Property Get ThousandsSeparator() As String
	Property Let ThousandsSeparator(ByVal RHS As String)
	Property Get UseSystemSeparators() As Boolean
	Property Let UseSystemSeparators(ByVal RHS As Boolean)
	Property Get ThisCell() As Range
	Property Get RTD() As RTD
	Property Get DisplayDocumentActionTaskPane() As Boolean
	Property Let DisplayDocumentActionTaskPane(ByVal RHS As Boolean)
	Sub DisplayXMLSourcePane(Optional ByVal XmlMap As Variant)
	Property Get ArbitraryXMLSupportAvailable() As Boolean
	Function Support(ByVal Object As Object, ByVal ID As Long, Optional ByVal arg As Variant) As Variant
	Attribute Support.VB_MemberFlags = "40"
	Function Dummy20(ByVal grfCompareFunctions As Long) As Variant
	Attribute Dummy20.VB_MemberFlags = "40"
	Property Get MeasurementUnit() As Long
	Property Let MeasurementUnit(ByVal RHS As Long)
	Property Get ShowSelectionFloaties() As Boolean
	Property Let ShowSelectionFloaties(ByVal RHS As Boolean)
	Property Get ShowMenuFloaties() As Boolean
	Property Let ShowMenuFloaties(ByVal RHS As Boolean)
	Property Get ShowDevTools() As Boolean
	Property Let ShowDevTools(ByVal RHS As Boolean)
	Property Get EnableLivePreview() As Boolean
	Property Let EnableLivePreview(ByVal RHS As Boolean)
	Property Get DisplayDocumentInformationPanel() As Boolean
	Property Let DisplayDocumentInformationPanel(ByVal RHS As Boolean)
	Property Get AlwaysUseClearType() As Boolean
	Property Let AlwaysUseClearType(ByVal RHS As Boolean)
	Property Get WarnOnFunctionNameConflict() As Boolean
	Property Let WarnOnFunctionNameConflict(ByVal RHS As Boolean)
	Property Get FormulaBarHeight() As Long
	Property Let FormulaBarHeight(ByVal RHS As Long)
	Property Get DisplayFormulaAutoComplete() As Boolean
	Property Let DisplayFormulaAutoComplete(ByVal RHS As Boolean)
	Property Get GenerateTableRefs() As XlGenerateTableRefs
	Property Let GenerateTableRefs(ByVal RHS As XlGenerateTableRefs)
	Property Get Assistance() As Office.IAssistance
	Sub CalculateUntilAsyncQueriesDone()
	Property Get EnableLargeOperationAlert() As Boolean
	Property Let EnableLargeOperationAlert(ByVal RHS As Boolean)
	Property Get LargeOperationCellThousandCount() As Long
	Property Let LargeOperationCellThousandCount(ByVal RHS As Long)
	Property Get DeferAsyncQueries() As Boolean
	Property Let DeferAsyncQueries(ByVal RHS As Boolean)
	Property Get MultiThreadedCalculation() As MultiThreadedCalculation
	Function SharePointVersion(ByVal bstrUrl As String) As Long
	Property Get ActiveEncryptionSession() As Long
	Property Get HighQualityModeForGraphics() As Boolean
	Property Let HighQualityModeForGraphics(ByVal RHS As Boolean)
	Property Get FileExportConverters() As FileExportConverters
	Property Get SmartArtLayouts() As Office.SmartArtLayouts
	Property Get SmartArtQuickStyles() As Office.SmartArtQuickStyles
	Property Get SmartArtColors() As Office.SmartArtColors
	Property Get AddIns2() As AddIns2
	Property Get PrintCommunication() As Boolean
	Property Let PrintCommunication(ByVal RHS As Boolean)
	Sub MacroOptions(Optional ByVal Macro As Variant, Optional ByVal Description As Variant, Optional ByVal HasMenu As Variant, Optional ByVal MenuText As Variant, Optional ByVal HasShortcutKey As Variant, Optional ByVal ShortcutKey As Variant, Optional ByVal Category As Variant, Optional ByVal StatusBar As Variant, Optional ByVal HelpContextID As Variant, Optional ByVal HelpFile As Variant, Optional ByVal ArgumentDescriptions As Variant)
	Property Get UseClusterConnector() As Boolean
	Property Let UseClusterConnector(ByVal RHS As Boolean)
	Property Get ClusterConnector() As String
	Property Let ClusterConnector(ByVal RHS As String)
	Property Get Quitting() As Boolean
	Attribute Quitting.VB_MemberFlags = "40"
	Property Get Dummy22() As Boolean
	Property Let Dummy22(ByVal RHS As Boolean)
	Attribute Dummy22.VB_MemberFlags = "40"
	Property Get Dummy23() As Boolean
	Property Let Dummy23(ByVal RHS As Boolean)
	Attribute Dummy23.VB_MemberFlags = "40"
	Property Get ProtectedViewWindows() As ProtectedViewWindows
	Property Get ActiveProtectedViewWindow() As ProtectedViewWindow
	Property Get IsSandboxed() As Boolean
	Property Get SaveISO8601Dates() As Boolean
	Property Let SaveISO8601Dates(ByVal RHS As Boolean)
	Attribute SaveISO8601Dates.VB_MemberFlags = "40"
	Property Get HinstancePtr() As Variant
	Property Get FileValidation() As Office.MsoFileValidationMode
	Property Let FileValidation(ByVal RHS As Office.MsoFileValidationMode)
	Property Get FileValidationPivot() As XlFileValidationPivotMode
	Property Let FileValidationPivot(ByVal RHS As XlFileValidationPivotMode)
	Property Get ShowQuickAnalysis() As Boolean
	Property Let ShowQuickAnalysis(ByVal RHS As Boolean)
	Property Get QuickAnalysis() As QuickAnalysis
	Property Get FlashFill() As Boolean
	Property Let FlashFill(ByVal RHS As Boolean)
	Property Get EnableMacroAnimations() As Boolean
	Property Let EnableMacroAnimations(ByVal RHS As Boolean)
	Property Get ChartDataPointTrack() As Boolean
	Property Let ChartDataPointTrack(ByVal RHS As Boolean)
	Property Get FlashFillMode() As Boolean
	Property Let FlashFillMode(ByVal RHS As Boolean)
	Property Get MergeInstances() As Boolean
	Property Let MergeInstances(ByVal RHS As Boolean)
	Property Get EnableCheckFileExtensions() As Boolean
	Property Let EnableCheckFileExtensions(ByVal RHS As Boolean)
	Property Get DefaultPivotTableLayoutOptions() As DefaultPivotTableLayoutOptions
	Property Get TruncateLeadingZeros() As Boolean
	Property Let TruncateLeadingZeros(ByVal RHS As Boolean)
	Attribute TruncateLeadingZeros.VB_MemberFlags = "40"
	Property Get TruncateLargeNumbers() As Boolean
	Property Let TruncateLargeNumbers(ByVal RHS As Boolean)
	Attribute TruncateLargeNumbers.VB_MemberFlags = "40"
	Property Get ConvertNumbersWithECharacter() As Boolean
	Property Let ConvertNumbersWithECharacter(ByVal RHS As Boolean)
	Attribute ConvertNumbersWithECharacter.VB_MemberFlags = "40"
	Property Get CSVDisplayNumberConversionWarning() As Boolean
	Property Let CSVDisplayNumberConversionWarning(ByVal RHS As Boolean)
	Attribute CSVDisplayNumberConversionWarning.VB_MemberFlags = "40"
	Property Get CSVKeepColumnAsTextIfMultipleEntriesAreText() As Boolean
	Property Let CSVKeepColumnAsTextIfMultipleEntriesAreText(ByVal RHS As Boolean)
	Attribute CSVKeepColumnAsTextIfMultipleEntriesAreText.VB_MemberFlags = "40"
	Property Get DataPrivacyOptions() As Office.DataPrivacyOptions
	Attribute DataPrivacyOptions.VB_MemberFlags = "40"
	Property Get ShowConvertToDataType() As Boolean
	Property Let ShowConvertToDataType(ByVal RHS As Boolean)
	Property Get SensitivityLabelPolicy() As Office.SensitivityLabelPolicy
	Property Get FormatStaleValues() As Boolean
	Property Let FormatStaleValues(ByVal RHS As Boolean)
	Property Get MaxSupportedCompatibilityVersion() As Long
End Class

Class Chart
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Activate()
	Event Deactivate()
	Event Resize()
	Event MouseDown(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
	Event MouseUp(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
	Event MouseMove(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
	Event BeforeRightClick(ByRef Cancel As Boolean)
	Event DragPlot()
	Attribute DragPlot.VB_MemberFlags = "40"
	Event DragOver()
	Attribute DragOver.VB_MemberFlags = "40"
	Event BeforeDoubleClick(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long, ByRef Cancel As Boolean)
	Event Select(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long)
	Event SeriesChange(ByVal SeriesIndex As Long, ByVal PointIndex As Long)
	Event Calculate()
	Event RemoteResize()
	Attribute RemoteResize.VB_MemberFlags = "40"
	Event RemoteSeriesChange(ByVal SeriesIndex As Long, ByVal PointIndex As Long)
	Attribute RemoteSeriesChange.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Activate()
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Sub Delete()
	Property Get CodeName() As String
	Property Get [_CodeName]() As String
	Property Let [_CodeName](ByVal RHS As String)
	Property Get Index() As Long
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Next() As Object
	Property Get OnDoubleClick() As String
	Property Let OnDoubleClick(ByVal RHS As String)
	Attribute OnDoubleClick.VB_MemberFlags = "40"
	Property Get OnSheetActivate() As String
	Property Let OnSheetActivate(ByVal RHS As String)
	Attribute OnSheetActivate.VB_MemberFlags = "40"
	Property Get OnSheetDeactivate() As String
	Property Let OnSheetDeactivate(ByVal RHS As String)
	Attribute OnSheetDeactivate.VB_MemberFlags = "40"
	Property Get PageSetup() As PageSetup
	Property Get Previous() As Object
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub [_Protect](Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant)
	Attribute [_Protect].VB_MemberFlags = "40"
	Property Get ProtectContents() As Boolean
	Property Get ProtectDrawingObjects() As Boolean
	Property Get ProtectionMode() As Boolean
	Sub [_Dummy23]()
	Attribute [_Dummy23].VB_MemberFlags = "41"
	Sub [__SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant)
	Attribute [__SaveAs].VB_MemberFlags = "40"
	Sub Select(Optional ByVal Replace As Variant)
	Sub Unprotect(Optional ByVal Password As Variant)
	Property Get Visible() As XlSheetVisibility
	Property Let Visible(ByVal RHS As XlSheetVisibility)
	Property Get Shapes() As Shapes
	Sub [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant)
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Function Arcs(Optional ByVal Index As Variant) As Object
	Attribute Arcs.VB_MemberFlags = "40"
	Property Get Area3DGroup() As ChartGroup
	Attribute Area3DGroup.VB_MemberFlags = "40"
	Function AreaGroups(Optional ByVal Index As Variant) As Object
	Attribute AreaGroups.VB_MemberFlags = "40"
	Sub AutoFormat(ByVal Gallery As Long, Optional ByVal Format As Variant)
	Attribute AutoFormat.VB_MemberFlags = "40"
	Property Get AutoScaling() As Boolean
	Property Let AutoScaling(ByVal RHS As Boolean)
	Function Axes(Optional ByVal Type As Variant, Optional ByVal AxisGroup As XlAxisGroup) As Object
	Sub SetBackgroundPicture(ByVal Filename As String)
	Property Get Bar3DGroup() As ChartGroup
	Attribute Bar3DGroup.VB_MemberFlags = "40"
	Function BarGroups(Optional ByVal Index As Variant) As Object
	Attribute BarGroups.VB_MemberFlags = "40"
	Function Buttons(Optional ByVal Index As Variant) As Object
	Attribute Buttons.VB_MemberFlags = "40"
	Property Get ChartArea() As ChartArea
	Function ChartGroups(Optional ByVal Index As Variant) As Object
	Function ChartObjects(Optional ByVal Index As Variant) As Object
	Property Get ChartTitle() As ChartTitle
	Sub ChartWizard(Optional ByVal Source As Variant, Optional ByVal Gallery As Variant, Optional ByVal Format As Variant, Optional ByVal PlotBy As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal SeriesLabels As Variant, Optional ByVal HasLegend As Variant, Optional ByVal Title As Variant, Optional ByVal CategoryTitle As Variant, Optional ByVal ValueTitle As Variant, Optional ByVal ExtraTitle As Variant)
	Function CheckBoxes(Optional ByVal Index As Variant) As Object
	Attribute CheckBoxes.VB_MemberFlags = "40"
	Sub CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant)
	Property Get Column3DGroup() As ChartGroup
	Attribute Column3DGroup.VB_MemberFlags = "40"
	Function ColumnGroups(Optional ByVal Index As Variant) As Object
	Attribute ColumnGroups.VB_MemberFlags = "40"
	Sub CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat, Optional ByVal Size As XlPictureAppearance)
	Property Get Corners() As Corners
	Attribute Corners.VB_MemberFlags = "40"
	Sub CreatePublisher(Optional ByVal Edition As Variant, Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Size As XlPictureAppearance, Optional ByVal ContainsPICT As Variant, Optional ByVal ContainsBIFF As Variant, Optional ByVal ContainsRTF As Variant, Optional ByVal ContainsVALU As Variant)
	Attribute CreatePublisher.VB_MemberFlags = "40"
	Property Get DataTable() As DataTable
	Property Get DepthPercent() As Long
	Property Let DepthPercent(ByVal RHS As Long)
	Sub Deselect()
	Attribute Deselect.VB_MemberFlags = "40"
	Property Get DisplayBlanksAs() As XlDisplayBlanksAs
	Property Let DisplayBlanksAs(ByVal RHS As XlDisplayBlanksAs)
	Function DoughnutGroups(Optional ByVal Index As Variant) As Object
	Attribute DoughnutGroups.VB_MemberFlags = "40"
	Function Drawings(Optional ByVal Index As Variant) As Object
	Attribute Drawings.VB_MemberFlags = "40"
	Function DrawingObjects(Optional ByVal Index As Variant) As Object
	Attribute DrawingObjects.VB_MemberFlags = "40"
	Function DropDowns(Optional ByVal Index As Variant) As Object
	Attribute DropDowns.VB_MemberFlags = "40"
	Property Get Elevation() As Long
	Property Let Elevation(ByVal RHS As Long)
	Function Evaluate(ByVal Name As Variant) As Variant
	Function [_Evaluate](ByVal Name As Variant) As Variant
	Property Get Floor() As Floor
	Property Get GapDepth() As Long
	Property Let GapDepth(ByVal RHS As Long)
	Function GroupBoxes(Optional ByVal Index As Variant) As Object
	Attribute GroupBoxes.VB_MemberFlags = "40"
	Function GroupObjects(Optional ByVal Index As Variant) As Object
	Attribute GroupObjects.VB_MemberFlags = "40"
	Property Get HasAxis(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant) As Variant
	Property Let HasAxis(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant, Optional ByVal RHS As Variant)
	Property Get HasDataTable() As Boolean
	Property Let HasDataTable(ByVal RHS As Boolean)
	Property Get HasLegend() As Boolean
	Property Let HasLegend(ByVal RHS As Boolean)
	Property Get HasTitle() As Boolean
	Property Let HasTitle(ByVal RHS As Boolean)
	Property Get HeightPercent() As Long
	Property Let HeightPercent(ByVal RHS As Long)
	Property Get Hyperlinks() As Hyperlinks
	Function Labels(Optional ByVal Index As Variant) As Object
	Attribute Labels.VB_MemberFlags = "40"
	Property Get Legend() As Legend
	Property Get Line3DGroup() As ChartGroup
	Attribute Line3DGroup.VB_MemberFlags = "40"
	Function LineGroups(Optional ByVal Index As Variant) As Object
	Attribute LineGroups.VB_MemberFlags = "40"
	Function Lines(Optional ByVal Index As Variant) As Object
	Attribute Lines.VB_MemberFlags = "40"
	Function ListBoxes(Optional ByVal Index As Variant) As Object
	Attribute ListBoxes.VB_MemberFlags = "40"
	Function Location(ByVal Where As XlChartLocation, Optional ByVal Name As Variant) As Chart
	Function OLEObjects(Optional ByVal Index As Variant) As Object
	Function OptionButtons(Optional ByVal Index As Variant) As Object
	Attribute OptionButtons.VB_MemberFlags = "40"
	Function Ovals(Optional ByVal Index As Variant) As Object
	Attribute Ovals.VB_MemberFlags = "40"
	Sub Paste(Optional ByVal Type As Variant)
	Property Get Perspective() As Long
	Property Let Perspective(ByVal RHS As Long)
	Function Pictures(Optional ByVal Index As Variant) As Object
	Attribute Pictures.VB_MemberFlags = "40"
	Property Get Pie3DGroup() As ChartGroup
	Attribute Pie3DGroup.VB_MemberFlags = "40"
	Function PieGroups(Optional ByVal Index As Variant) As Object
	Attribute PieGroups.VB_MemberFlags = "40"
	Property Get PlotArea() As PlotArea
	Property Get PlotVisibleOnly() As Boolean
	Property Let PlotVisibleOnly(ByVal RHS As Boolean)
	Function RadarGroups(Optional ByVal Index As Variant) As Object
	Attribute RadarGroups.VB_MemberFlags = "40"
	Function Rectangles(Optional ByVal Index As Variant) As Object
	Attribute Rectangles.VB_MemberFlags = "40"
	Property Get RightAngleAxes() As Variant
	Property Let RightAngleAxes(ByVal RHS As Variant)
	Property Get Rotation() As Variant
	Property Let Rotation(ByVal RHS As Variant)
	Function ScrollBars(Optional ByVal Index As Variant) As Object
	Attribute ScrollBars.VB_MemberFlags = "40"
	Function SeriesCollection(Optional ByVal Index As Variant) As Object
	Property Get SizeWithWindow() As Boolean
	Property Let SizeWithWindow(ByVal RHS As Boolean)
	Attribute SizeWithWindow.VB_MemberFlags = "40"
	Property Get ShowWindow() As Boolean
	Property Let ShowWindow(ByVal RHS As Boolean)
	Attribute ShowWindow.VB_MemberFlags = "40"
	Function Spinners(Optional ByVal Index As Variant) As Object
	Attribute Spinners.VB_MemberFlags = "40"
	Property Get SubType() As Long
	Property Let SubType(ByVal RHS As Long)
	Attribute SubType.VB_MemberFlags = "40"
	Property Get SurfaceGroup() As ChartGroup
	Attribute SurfaceGroup.VB_MemberFlags = "40"
	Function TextBoxes(Optional ByVal Index As Variant) As Object
	Attribute TextBoxes.VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Attribute Type.VB_MemberFlags = "40"
	Property Get ChartType() As XlChartType
	Property Let ChartType(ByVal RHS As XlChartType)
	Sub ApplyCustomType(ByVal ChartType As XlChartType, Optional ByVal TypeName As Variant)
	Attribute ApplyCustomType.VB_MemberFlags = "40"
	Property Get Walls() As Walls
	Property Get WallsAndGridlines2D() As Boolean
	Property Let WallsAndGridlines2D(ByVal RHS As Boolean)
	Attribute WallsAndGridlines2D.VB_MemberFlags = "40"
	Function XYGroups(Optional ByVal Index As Variant) As Object
	Attribute XYGroups.VB_MemberFlags = "40"
	Property Get BarShape() As XlBarShape
	Property Let BarShape(ByVal RHS As XlBarShape)
	Property Get PlotBy() As XlRowCol
	Property Let PlotBy(ByVal RHS As XlRowCol)
	Sub CopyChartBuild()
	Attribute CopyChartBuild.VB_MemberFlags = "40"
	Property Get ProtectFormatting() As Boolean
	Property Let ProtectFormatting(ByVal RHS As Boolean)
	Property Get ProtectData() As Boolean
	Property Let ProtectData(ByVal RHS As Boolean)
	Property Get ProtectGoalSeek() As Boolean
	Property Let ProtectGoalSeek(ByVal RHS As Boolean)
	Attribute ProtectGoalSeek.VB_MemberFlags = "40"
	Property Get ProtectSelection() As Boolean
	Property Let ProtectSelection(ByVal RHS As Boolean)
	Sub GetChartElement(ByVal x As Long, ByVal y As Long, ByRef ElementID As Long, ByRef Arg1 As Long, ByRef Arg2 As Long)
	Sub SetSourceData(ByVal Source As Range, Optional ByVal PlotBy As Variant)
	Function Export(ByVal Filename As String, Optional ByVal FilterName As Variant, Optional ByVal Interactive As Variant) As Boolean
	Sub Refresh()
	Property Get PivotLayout() As PivotLayout
	Property Get HasPivotFields() As Boolean
	Property Let HasPivotFields(ByVal RHS As Boolean)
	Attribute HasPivotFields.VB_MemberFlags = "40"
	Property Get Scripts() As Office.Scripts
	Attribute Scripts.VB_MemberFlags = "40"
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Property Get Tab() As [Tab]
	Property Get MailEnvelope() As Office.MsoEnvelope
	Sub ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant)
	Sub [_SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant)
	Attribute [_SaveAs].VB_MemberFlags = "40"
	Sub Protect(Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant)
	Sub ApplyLayout(ByVal Layout As Long, Optional ByVal ChartType As Variant)
	Sub SetElement(ByVal Element As Office.MsoChartElementType)
	Property Get ShowDataLabelsOverMaximum() As Boolean
	Property Let ShowDataLabelsOverMaximum(ByVal RHS As Boolean)
	Property Get SideWall() As Walls
	Property Get BackWall() As Walls
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Sub ApplyChartTemplate(ByVal Filename As String)
	Sub SaveChartTemplate(ByVal Filename As String)
	Sub SetDefaultChart(ByVal Name As Variant)
	Sub [_ExportAsFixedFormat](ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant)
	Attribute [_ExportAsFixedFormat].VB_MemberFlags = "40"
	Property Get ChartStyle() As Variant
	Property Let ChartStyle(ByVal RHS As Variant)
	Sub ClearToMatchStyle()
	Property Get PrintedCommentPages() As Long
	Property Get Dummy24() As Boolean
	Property Let Dummy24(ByVal RHS As Boolean)
	Attribute Dummy24.VB_MemberFlags = "40"
	Property Get Dummy25() As Boolean
	Property Let Dummy25(ByVal RHS As Boolean)
	Attribute Dummy25.VB_MemberFlags = "40"
	Property Get ShowReportFilterFieldButtons() As Boolean
	Property Let ShowReportFilterFieldButtons(ByVal RHS As Boolean)
	Property Get ShowLegendFieldButtons() As Boolean
	Property Let ShowLegendFieldButtons(ByVal RHS As Boolean)
	Property Get ShowAxisFieldButtons() As Boolean
	Property Let ShowAxisFieldButtons(ByVal RHS As Boolean)
	Property Get ShowValueFieldButtons() As Boolean
	Property Let ShowValueFieldButtons(ByVal RHS As Boolean)
	Property Get ShowAllFieldButtons() As Boolean
	Property Let ShowAllFieldButtons(ByVal RHS As Boolean)
	Function FullSeriesCollection(Optional ByVal Index As Variant) As Object
	Property Get CategoryLabelLevel() As XlCategoryLabelLevel
	Property Let CategoryLabelLevel(ByVal RHS As XlCategoryLabelLevel)
	Property Get SeriesNameLevel() As XlSeriesNameLevel
	Property Let SeriesNameLevel(ByVal RHS As XlSeriesNameLevel)
	Property Get HasHiddenContent() As Boolean
	Attribute HasHiddenContent.VB_MemberFlags = "40"
	Sub DeleteHiddenContent()
	Attribute DeleteHiddenContent.VB_MemberFlags = "40"
	Property Get ChartColor() As Variant
	Property Let ChartColor(ByVal RHS As Variant)
	Sub ClearToMatchColorStyle()
	Property Get ShowExpandCollapseEntireFieldButtons() As Boolean
	Property Let ShowExpandCollapseEntireFieldButtons(ByVal RHS As Boolean)
	Sub ExportAsFixedFormat(ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant, Optional ByVal WorkIdentity As Variant)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
	Property Get DisplayValueNotAvailableAsBlank() As Boolean
	Property Let DisplayValueNotAvailableAsBlank(ByVal RHS As Boolean)
	Sub SaveAs(ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant)
End Class

Class Worksheet
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event SelectionChange(ByVal Target As Range)
	Event BeforeDoubleClick(ByVal Target As Range, ByRef Cancel As Boolean)
	Event BeforeRightClick(ByVal Target As Range, ByRef Cancel As Boolean)
	Event Activate()
	Event Deactivate()
	Event Calculate()
	Event Change(ByVal Target As Range)
	Event FollowHyperlink(ByVal Target As Hyperlink)
	Event PivotTableUpdate(ByVal Target As PivotTable)
	Event PivotTableAfterValueChange(ByVal TargetPivotTable As PivotTable, ByVal TargetRange As Range)
	Event PivotTableBeforeAllocateChanges(ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Event PivotTableBeforeCommitChanges(ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Event PivotTableBeforeDiscardChanges(ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long)
	Event PivotTableChangeSync(ByVal Target As PivotTable)
	Event LensGalleryRenderComplete()
	Event TableUpdate(ByVal Target As TableObject)
	Event BeforeDelete()
	Event RemoteChange(ByVal Target As Range)
	Attribute RemoteChange.VB_MemberFlags = "40"
	Event RemoteBeforeDelete()
	Attribute RemoteBeforeDelete.VB_MemberFlags = "40"
	Event RemotePivotTableUpdate(ByVal Target As PivotTable)
	Attribute RemotePivotTableUpdate.VB_MemberFlags = "40"
	Event RemotePivotTableChangeSync(ByVal Target As PivotTable)
	Attribute RemotePivotTableChangeSync.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Sub Activate()
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Sub Delete()
	Property Get CodeName() As String
	Property Get [_CodeName]() As String
	Property Let [_CodeName](ByVal RHS As String)
	Property Get Index() As Long
	Sub Move(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Next() As Object
	Property Get OnDoubleClick() As String
	Property Let OnDoubleClick(ByVal RHS As String)
	Attribute OnDoubleClick.VB_MemberFlags = "40"
	Property Get OnSheetActivate() As String
	Property Let OnSheetActivate(ByVal RHS As String)
	Attribute OnSheetActivate.VB_MemberFlags = "40"
	Property Get OnSheetDeactivate() As String
	Property Let OnSheetDeactivate(ByVal RHS As String)
	Attribute OnSheetDeactivate.VB_MemberFlags = "40"
	Property Get PageSetup() As PageSetup
	Property Get Previous() As Object
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub [_Protect](Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant)
	Attribute [_Protect].VB_MemberFlags = "40"
	Property Get ProtectContents() As Boolean
	Property Get ProtectDrawingObjects() As Boolean
	Property Get ProtectionMode() As Boolean
	Property Get ProtectScenarios() As Boolean
	Sub [__SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant)
	Attribute [__SaveAs].VB_MemberFlags = "40"
	Sub Select(Optional ByVal Replace As Variant)
	Sub Unprotect(Optional ByVal Password As Variant)
	Property Get Visible() As XlSheetVisibility
	Property Let Visible(ByVal RHS As XlSheetVisibility)
	Property Get Shapes() As Shapes
	Property Get TransitionExpEval() As Boolean
	Property Let TransitionExpEval(ByVal RHS As Boolean)
	Function Arcs(Optional ByVal Index As Variant) As Object
	Attribute Arcs.VB_MemberFlags = "40"
	Property Get AutoFilterMode() As Boolean
	Property Let AutoFilterMode(ByVal RHS As Boolean)
	Sub SetBackgroundPicture(ByVal Filename As String)
	Function Buttons(Optional ByVal Index As Variant) As Object
	Attribute Buttons.VB_MemberFlags = "40"
	Sub Calculate()
	Property Get EnableCalculation() As Boolean
	Property Let EnableCalculation(ByVal RHS As Boolean)
	Property Get Cells() As Range
	Function ChartObjects(Optional ByVal Index As Variant) As Object
	Function CheckBoxes(Optional ByVal Index As Variant) As Object
	Attribute CheckBoxes.VB_MemberFlags = "40"
	Sub CheckSpelling(Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant)
	Property Get CircularReference() As Range
	Sub ClearArrows()
	Property Get Columns() As Range
	Property Get ConsolidationFunction() As XlConsolidationFunction
	Property Get ConsolidationOptions() As Variant
	Property Get ConsolidationSources() As Variant
	Property Get DisplayAutomaticPageBreaks() As Boolean
	Property Let DisplayAutomaticPageBreaks(ByVal RHS As Boolean)
	Attribute DisplayAutomaticPageBreaks.VB_MemberFlags = "40"
	Function Drawings(Optional ByVal Index As Variant) As Object
	Attribute Drawings.VB_MemberFlags = "40"
	Function DrawingObjects(Optional ByVal Index As Variant) As Object
	Attribute DrawingObjects.VB_MemberFlags = "40"
	Function DropDowns(Optional ByVal Index As Variant) As Object
	Attribute DropDowns.VB_MemberFlags = "40"
	Property Get EnableAutoFilter() As Boolean
	Property Let EnableAutoFilter(ByVal RHS As Boolean)
	Property Get EnableSelection() As XlEnableSelection
	Property Let EnableSelection(ByVal RHS As XlEnableSelection)
	Property Get EnableOutlining() As Boolean
	Property Let EnableOutlining(ByVal RHS As Boolean)
	Property Get EnablePivotTable() As Boolean
	Property Let EnablePivotTable(ByVal RHS As Boolean)
	Function Evaluate(ByVal Name As Variant) As Variant
	Function [_Evaluate](ByVal Name As Variant) As Variant
	Property Get FilterMode() As Boolean
	Sub ResetAllPageBreaks()
	Function GroupBoxes(Optional ByVal Index As Variant) As Object
	Attribute GroupBoxes.VB_MemberFlags = "40"
	Function GroupObjects(Optional ByVal Index As Variant) As Object
	Attribute GroupObjects.VB_MemberFlags = "40"
	Function Labels(Optional ByVal Index As Variant) As Object
	Attribute Labels.VB_MemberFlags = "40"
	Function Lines(Optional ByVal Index As Variant) As Object
	Attribute Lines.VB_MemberFlags = "40"
	Function ListBoxes(Optional ByVal Index As Variant) As Object
	Attribute ListBoxes.VB_MemberFlags = "40"
	Property Get Names() As Names
	Function OLEObjects(Optional ByVal Index As Variant) As Object
	Property Get OnCalculate() As String
	Property Let OnCalculate(ByVal RHS As String)
	Attribute OnCalculate.VB_MemberFlags = "40"
	Property Get OnData() As String
	Property Let OnData(ByVal RHS As String)
	Attribute OnData.VB_MemberFlags = "40"
	Property Get OnEntry() As String
	Property Let OnEntry(ByVal RHS As String)
	Attribute OnEntry.VB_MemberFlags = "40"
	Function OptionButtons(Optional ByVal Index As Variant) As Object
	Attribute OptionButtons.VB_MemberFlags = "40"
	Property Get Outline() As Outline
	Function Ovals(Optional ByVal Index As Variant) As Object
	Attribute Ovals.VB_MemberFlags = "40"
	Sub Paste(Optional ByVal Destination As Variant, Optional ByVal Link As Variant)
	Sub [_PasteSpecial](Optional ByVal Format As Variant, Optional ByVal Link As Variant, Optional ByVal DisplayAsIcon As Variant, Optional ByVal IconFileName As Variant, Optional ByVal IconIndex As Variant, Optional ByVal IconLabel As Variant)
	Attribute [_PasteSpecial].VB_MemberFlags = "40"
	Function Pictures(Optional ByVal Index As Variant) As Object
	Attribute Pictures.VB_MemberFlags = "40"
	Function PivotTables(Optional ByVal Index As Variant) As Object
	Function PivotTableWizard(Optional ByVal SourceType As Variant, Optional ByVal SourceData As Variant, Optional ByVal TableDestination As Variant, Optional ByVal TableName As Variant, Optional ByVal RowGrand As Variant, Optional ByVal ColumnGrand As Variant, Optional ByVal SaveData As Variant, Optional ByVal HasAutoFormat As Variant, Optional ByVal AutoPage As Variant, Optional ByVal Reserved As Variant, Optional ByVal BackgroundQuery As Variant, Optional ByVal OptimizeCache As Variant, Optional ByVal PageFieldOrder As Variant, Optional ByVal PageFieldWrapCount As Variant, Optional ByVal ReadData As Variant, Optional ByVal Connection As Variant) As PivotTable
	Property Get Range(ByVal Cell1 As Variant, Optional ByVal Cell2 As Variant) As Range
	Function Rectangles(Optional ByVal Index As Variant) As Object
	Attribute Rectangles.VB_MemberFlags = "40"
	Property Get Rows() As Range
	Function Scenarios(Optional ByVal Index As Variant) As Object
	Property Get ScrollArea() As String
	Property Let ScrollArea(ByVal RHS As String)
	Function ScrollBars(Optional ByVal Index As Variant) As Object
	Attribute ScrollBars.VB_MemberFlags = "40"
	Sub ShowAllData()
	Sub ShowDataForm()
	Function Spinners(Optional ByVal Index As Variant) As Object
	Attribute Spinners.VB_MemberFlags = "40"
	Property Get StandardHeight() As Double
	Property Get StandardWidth() As Double
	Property Let StandardWidth(ByVal RHS As Double)
	Function TextBoxes(Optional ByVal Index As Variant) As Object
	Attribute TextBoxes.VB_MemberFlags = "40"
	Property Get TransitionFormEntry() As Boolean
	Property Let TransitionFormEntry(ByVal RHS As Boolean)
	Property Get Type() As XlSheetType
	Property Get UsedRange() As Range
	Property Get HPageBreaks() As HPageBreaks
	Property Get VPageBreaks() As VPageBreaks
	Property Get QueryTables() As QueryTables
	Property Get DisplayPageBreaks() As Boolean
	Property Let DisplayPageBreaks(ByVal RHS As Boolean)
	Property Get Comments() As Comments
	Property Get Hyperlinks() As Hyperlinks
	Sub ClearCircles()
	Sub CircleInvalid()
	Property Get [_DisplayRightToLeft]() As Long
	Property Let [_DisplayRightToLeft](ByVal RHS As Long)
	Attribute [_DisplayRightToLeft].VB_MemberFlags = "40"
	Property Get [_AutoFilter]() As AutoFilter
	Attribute [_AutoFilter].VB_MemberFlags = "40"
	Property Get DisplayRightToLeft() As Boolean
	Property Let DisplayRightToLeft(ByVal RHS As Boolean)
	Property Get Scripts() As Office.Scripts
	Attribute Scripts.VB_MemberFlags = "40"
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub [_CheckSpelling](Optional ByVal CustomDictionary As Variant, Optional ByVal IgnoreUppercase As Variant, Optional ByVal AlwaysSuggest As Variant, Optional ByVal SpellLang As Variant, Optional ByVal IgnoreFinalYaa As Variant, Optional ByVal SpellScript As Variant)
	Attribute [_CheckSpelling].VB_MemberFlags = "40"
	Property Get Tab() As [Tab]
	Property Get MailEnvelope() As Office.MsoEnvelope
	Sub [_SaveAs](ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant)
	Attribute [_SaveAs].VB_MemberFlags = "40"
	Property Get CustomProperties() As CustomProperties
	Property Get SmartTags() As SmartTags
	Attribute SmartTags.VB_MemberFlags = "40"
	Property Get Protection() As Protection
	Sub PasteSpecial(Optional ByVal Format As Variant, Optional ByVal Link As Variant, Optional ByVal DisplayAsIcon As Variant, Optional ByVal IconFileName As Variant, Optional ByVal IconIndex As Variant, Optional ByVal IconLabel As Variant, Optional ByVal NoHTMLFormatting As Variant)
	Sub Protect(Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant, Optional ByVal AllowFormattingCells As Variant, Optional ByVal AllowFormattingColumns As Variant, Optional ByVal AllowFormattingRows As Variant, Optional ByVal AllowInsertingColumns As Variant, Optional ByVal AllowInsertingRows As Variant, Optional ByVal AllowInsertingHyperlinks As Variant, Optional ByVal AllowDeletingColumns As Variant, Optional ByVal AllowDeletingRows As Variant, Optional ByVal AllowSorting As Variant, Optional ByVal AllowFiltering As Variant, Optional ByVal AllowUsingPivotTables As Variant)
	Property Get ListObjects() As ListObjects
	Function XmlDataQuery(ByVal XPath As String, Optional ByVal SelectionNamespaces As Variant, Optional ByVal Map As Variant) As Range
	Function XmlMapQuery(ByVal XPath As String, Optional ByVal SelectionNamespaces As Variant, Optional ByVal Map As Variant) As Range
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant, Optional ByVal IgnorePrintAreas As Variant)
	Property Get EnableFormatConditionsCalculation() As Boolean
	Property Let EnableFormatConditionsCalculation(ByVal RHS As Boolean)
	Property Get [_Sort]() As Sort
	Attribute [_Sort].VB_MemberFlags = "40"
	Sub [_ExportAsFixedFormat](ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant)
	Attribute [_ExportAsFixedFormat].VB_MemberFlags = "40"
	Property Get PrintedCommentPages() As Long
	Sub ExportAsFixedFormat(ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant, Optional ByVal WorkIdentity As Variant)
	Sub SaveAs(ByVal Filename As String, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant)
	Property Get CommentsThreaded() As CommentsThreaded
	Property Get AutoFilter() As AutoFilter
	Property Get Sort() As Sort
	Property Get NamedSheetViews() As NamedSheetViewCollection
End Class

Class Global
	Attribute VB_Creatable = True
	Attribute VB_PredeclaredId = True
	Attribute VB_GlobalNameSpace = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Application
	Property Get ActiveCell() As Range
	Property Get ActiveChart() As Chart
	Property Get ActiveDialog() As DialogSheet
	Attribute ActiveDialog.VB_MemberFlags = "40"
	Property Get ActiveMenuBar() As MenuBar
	Attribute ActiveMenuBar.VB_MemberFlags = "40"
	Property Get ActivePrinter() As String
	Property Let ActivePrinter(ByVal RHS As String)
	Property Get ActiveSheet() As Object
	Property Get ActiveWindow() As Window
	Property Get ActiveWorkbook() As Workbook
	Property Get AddIns() As AddIns
	Property Get Assistant() As Office.Assistant
	Attribute Assistant.VB_MemberFlags = "40"
	Sub Calculate()
	Property Get Cells() As Range
	Property Get Charts() As Sheets
	Property Get Columns() As Range
	Property Get CommandBars() As Office.CommandBars
	Property Get DDEAppReturnCode() As Long
	Sub DDEExecute(ByVal Channel As Long, ByVal String As String)
	Function DDEInitiate(ByVal App As String, ByVal Topic As String) As Long
	Sub DDEPoke(ByVal Channel As Long, ByVal Item As Variant, ByVal Data As Variant)
	Function DDERequest(ByVal Channel As Long, ByVal Item As String) As Variant
	Sub DDETerminate(ByVal Channel As Long)
	Property Get DialogSheets() As Sheets
	Attribute DialogSheets.VB_MemberFlags = "40"
	Function Evaluate(ByVal Name As Variant) As Variant
	Function [_Evaluate](ByVal Name As Variant) As Variant
	Function ExecuteExcel4Macro(ByVal String As String) As Variant
	Function Intersect(ByVal Arg1 As Range, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Range
	Property Get MenuBars() As MenuBars
	Attribute MenuBars.VB_MemberFlags = "40"
	Property Get Modules() As Modules
	Attribute Modules.VB_MemberFlags = "40"
	Property Get Names() As Names
	Property Get Range(ByVal Cell1 As Variant, Optional ByVal Cell2 As Variant) As Range
	Property Get Rows() As Range
	Function Run(Optional ByVal Macro As Variant, Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Function [_Run2](Optional ByVal Macro As Variant, Optional ByVal Arg1 As Variant, Optional ByVal Arg2 As Variant, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Variant
	Property Get Selection() As Object
	Sub SendKeys(ByVal Keys As Variant, Optional ByVal Wait As Variant)
	Property Get Sheets() As Sheets
	Property Get ShortcutMenus(ByVal Index As Long) As Menu
	Attribute ShortcutMenus.VB_MemberFlags = "40"
	Property Get ThisWorkbook() As Workbook
	Property Get Toolbars() As Toolbars
	Attribute Toolbars.VB_MemberFlags = "40"
	Function Union(ByVal Arg1 As Range, ByVal Arg2 As Range, Optional ByVal Arg3 As Variant, Optional ByVal Arg4 As Variant, Optional ByVal Arg5 As Variant, Optional ByVal Arg6 As Variant, Optional ByVal Arg7 As Variant, Optional ByVal Arg8 As Variant, Optional ByVal Arg9 As Variant, Optional ByVal Arg10 As Variant, Optional ByVal Arg11 As Variant, Optional ByVal Arg12 As Variant, Optional ByVal Arg13 As Variant, Optional ByVal Arg14 As Variant, Optional ByVal Arg15 As Variant, Optional ByVal Arg16 As Variant, Optional ByVal Arg17 As Variant, Optional ByVal Arg18 As Variant, Optional ByVal Arg19 As Variant, Optional ByVal Arg20 As Variant, Optional ByVal Arg21 As Variant, Optional ByVal Arg22 As Variant, Optional ByVal Arg23 As Variant, Optional ByVal Arg24 As Variant, Optional ByVal Arg25 As Variant, Optional ByVal Arg26 As Variant, Optional ByVal Arg27 As Variant, Optional ByVal Arg28 As Variant, Optional ByVal Arg29 As Variant, Optional ByVal Arg30 As Variant) As Range
	Property Get Windows() As Windows
	Property Get Workbooks() As Workbooks
	Property Get WorksheetFunction() As WorksheetFunction
	Property Get Worksheets() As Sheets
	Property Get Excel4IntlMacroSheets() As Sheets
	Property Get Excel4MacroSheets() As Sheets
End Class

Class Workbook
	Attribute VB_Creatable = True
	Event Open()
	Event Activate()
	Event Deactivate()
	Event BeforeClose(ByRef Cancel As Boolean)
	Event BeforeSave(ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Event BeforePrint(ByRef Cancel As Boolean)
	Event NewSheet(ByVal Sh As Object)
	Event AddinInstall()
	Event AddinUninstall()
	Event WindowResize(ByVal Wn As Window)
	Event WindowActivate(ByVal Wn As Window)
	Event WindowDeactivate(ByVal Wn As Window)
	Event SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
	Event SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Event SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, ByRef Cancel As Boolean)
	Event SheetActivate(ByVal Sh As Object)
	Event SheetDeactivate(ByVal Sh As Object)
	Event SheetCalculate(ByVal Sh As Object)
	Event SheetChange(ByVal Sh As Object, ByVal Target As Range)
	Event SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
	Event SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Event PivotTableCloseConnection(ByVal Target As PivotTable)
	Event PivotTableOpenConnection(ByVal Target As PivotTable)
	Event Sync(ByVal SyncEventType As Office.MsoSyncEventType)
	Event BeforeXmlImport(ByVal Map As XmlMap, ByVal Url As String, ByVal IsRefresh As Boolean, ByRef Cancel As Boolean)
	Event AfterXmlImport(ByVal Map As XmlMap, ByVal IsRefresh As Boolean, ByVal Result As XlXmlImportResult)
	Event BeforeXmlExport(ByVal Map As XmlMap, ByVal Url As String, ByRef Cancel As Boolean)
	Event AfterXmlExport(ByVal Map As XmlMap, ByVal Url As String, ByVal Result As XlXmlExportResult)
	Event RowsetComplete(ByVal Description As String, ByVal Sheet As String, ByVal Success As Boolean)
	Event SheetPivotTableAfterValueChange(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal TargetRange As Range)
	Event SheetPivotTableBeforeAllocateChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Event SheetPivotTableBeforeCommitChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long, ByRef Cancel As Boolean)
	Event SheetPivotTableBeforeDiscardChanges(ByVal Sh As Object, ByVal TargetPivotTable As PivotTable, ByVal ValueChangeStart As Long, ByVal ValueChangeEnd As Long)
	Event SheetPivotTableChangeSync(ByVal Sh As Object, ByVal Target As PivotTable)
	Event AfterSave(ByVal Success As Boolean)
	Event NewChart(ByVal Ch As Chart)
	Event SheetLensGalleryRenderComplete(ByVal Sh As Object)
	Event SheetTableUpdate(ByVal Sh As Object, ByVal Target As TableObject)
	Event ModelChange(ByVal Changes As ModelChanges)
	Event SheetBeforeDelete(ByVal Sh As Object)
	Event BeforeRemoteChange()
	Event AfterRemoteChange()
	Event RemoteSheetChange(ByVal Sh As Object, ByVal Target As Range)
	Attribute RemoteSheetChange.VB_MemberFlags = "40"
	Event RemoteNewSheet(ByVal Sh As Object)
	Attribute RemoteNewSheet.VB_MemberFlags = "40"
	Event RemoteNewChart(ByVal Ch As Chart)
	Attribute RemoteNewChart.VB_MemberFlags = "40"
	Event RemoteSheetBeforeDelete(ByVal Sh As Object)
	Attribute RemoteSheetBeforeDelete.VB_MemberFlags = "40"
	Event RemoteSheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
	Attribute RemoteSheetPivotTableUpdate.VB_MemberFlags = "40"
	Event RemoteSheetPivotTableChangeSync(ByVal Sh As Object, ByVal Target As PivotTable)
	Attribute RemoteSheetPivotTableChangeSync.VB_MemberFlags = "40"
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get AcceptLabelsInFormulas() As Boolean
	Property Let AcceptLabelsInFormulas(ByVal RHS As Boolean)
	Attribute AcceptLabelsInFormulas.VB_MemberFlags = "40"
	Sub Activate()
	Property Get ActiveChart() As Chart
	Property Get ActiveSheet() As Object
	Property Get Author() As String
	Property Let Author(ByVal RHS As String)
	Attribute Author.VB_MemberFlags = "40"
	Property Get AutoUpdateFrequency() As Long
	Property Let AutoUpdateFrequency(ByVal RHS As Long)
	Property Get AutoUpdateSaveChanges() As Boolean
	Property Let AutoUpdateSaveChanges(ByVal RHS As Boolean)
	Property Get ChangeHistoryDuration() As Long
	Property Let ChangeHistoryDuration(ByVal RHS As Long)
	Property Get BuiltinDocumentProperties() As Object
	Sub ChangeFileAccess(ByVal Mode As XlFileAccess, Optional ByVal WritePassword As Variant, Optional ByVal Notify As Variant)
	Sub ChangeLink(ByVal Name As String, ByVal NewName As String, Optional ByVal Type As XlLinkType)
	Property Get Charts() As Sheets
	Sub Close(Optional ByVal SaveChanges As Variant, Optional ByVal Filename As Variant, Optional ByVal RouteWorkbook As Variant)
	Property Get CodeName() As String
	Property Get [_CodeName]() As String
	Property Let [_CodeName](ByVal RHS As String)
	Property Get Colors(Optional ByVal Index As Variant) As Variant
	Property Let Colors(Optional ByVal Index As Variant, Optional ByVal RHS As Variant)
	Property Get CommandBars() As Office.CommandBars
	Property Get Comments() As String
	Property Let Comments(ByVal RHS As String)
	Attribute Comments.VB_MemberFlags = "40"
	Property Get ConflictResolution() As XlSaveConflictResolution
	Property Let ConflictResolution(ByVal RHS As XlSaveConflictResolution)
	Property Get Container() As Object
	Property Get CreateBackup() As Boolean
	Property Get CustomDocumentProperties() As Object
	Property Get Date1904() As Boolean
	Property Let Date1904(ByVal RHS As Boolean)
	Sub DeleteNumberFormat(ByVal NumberFormat As String)
	Property Get DialogSheets() As Sheets
	Attribute DialogSheets.VB_MemberFlags = "40"
	Property Get DisplayDrawingObjects() As XlDisplayDrawingObjects
	Property Let DisplayDrawingObjects(ByVal RHS As XlDisplayDrawingObjects)
	Function ExclusiveAccess() As Boolean
	Property Get FileFormat() As XlFileFormat
	Sub ForwardMailer()
	Property Get FullName() As String
	Property Get HasMailer() As Boolean
	Property Let HasMailer(ByVal RHS As Boolean)
	Attribute HasMailer.VB_MemberFlags = "40"
	Property Get HasPassword() As Boolean
	Property Get HasRoutingSlip() As Boolean
	Property Let HasRoutingSlip(ByVal RHS As Boolean)
	Attribute HasRoutingSlip.VB_MemberFlags = "40"
	Property Get IsAddin() As Boolean
	Property Let IsAddin(ByVal RHS As Boolean)
	Property Get Keywords() As String
	Property Let Keywords(ByVal RHS As String)
	Attribute Keywords.VB_MemberFlags = "40"
	Function LinkInfo(ByVal Name As String, ByVal LinkInfo As XlLinkInfo, Optional ByVal Type As Variant, Optional ByVal EditionRef As Variant) As Variant
	Function LinkSources(Optional ByVal Type As Variant) As Variant
	Property Get Mailer() As Mailer
	Sub MergeWorkbook(ByVal Filename As Variant)
	Property Get Modules() As Sheets
	Attribute Modules.VB_MemberFlags = "40"
	Property Get MultiUserEditing() As Boolean
	Property Get Name() As String
	Property Get Names() As Names
	Function NewWindow() As Window
	Property Get OnSave() As String
	Property Let OnSave(ByVal RHS As String)
	Attribute OnSave.VB_MemberFlags = "40"
	Property Get OnSheetActivate() As String
	Property Let OnSheetActivate(ByVal RHS As String)
	Attribute OnSheetActivate.VB_MemberFlags = "40"
	Property Get OnSheetDeactivate() As String
	Property Let OnSheetDeactivate(ByVal RHS As String)
	Attribute OnSheetDeactivate.VB_MemberFlags = "40"
	Sub OpenLinks(ByVal Name As String, Optional ByVal ReadOnly As Variant, Optional ByVal Type As Variant)
	Property Get Path() As String
	Property Get PersonalViewListSettings() As Boolean
	Property Let PersonalViewListSettings(ByVal RHS As Boolean)
	Property Get PersonalViewPrintSettings() As Boolean
	Property Let PersonalViewPrintSettings(ByVal RHS As Boolean)
	Function PivotCaches() As PivotCaches
	Sub Post(Optional ByVal DestName As Variant)
	Property Get PrecisionAsDisplayed() As Boolean
	Property Let PrecisionAsDisplayed(ByVal RHS As Boolean)
	Sub [__PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant)
	Attribute [__PrintOut].VB_MemberFlags = "40"
	Sub PrintPreview(Optional ByVal EnableChanges As Variant)
	Sub [_Protect](Optional ByVal Password As Variant, Optional ByVal Structure As Variant, Optional ByVal Windows As Variant)
	Attribute [_Protect].VB_MemberFlags = "40"
	Sub [_ProtectSharing](Optional ByVal Filename As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal SharingPassword As Variant)
	Attribute [_ProtectSharing].VB_MemberFlags = "40"
	Property Get ProtectStructure() As Boolean
	Property Get ProtectWindows() As Boolean
	Property Get ReadOnly() As Boolean
	Property Get [_ReadOnlyRecommended]() As Boolean
	Attribute [_ReadOnlyRecommended].VB_MemberFlags = "40"
	Sub RefreshAll()
	Sub Reply()
	Sub ReplyAll()
	Sub RemoveUser(ByVal Index As Long)
	Property Get RevisionNumber() As Long
	Sub Route()
	Attribute Route.VB_MemberFlags = "40"
	Property Get Routed() As Boolean
	Attribute Routed.VB_MemberFlags = "40"
	Property Get RoutingSlip() As RoutingSlip
	Attribute RoutingSlip.VB_MemberFlags = "40"
	Sub RunAutoMacros(ByVal Which As XlRunAutoMacro)
	Sub Save()
	Sub [__SaveAs](Optional ByVal Filename As Variant, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AccessMode As XlSaveAsAccessMode, Optional ByVal ConflictResolution As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant)
	Attribute [__SaveAs].VB_MemberFlags = "40"
	Sub SaveCopyAs(Optional ByVal Filename As Variant)
	Property Get Saved() As Boolean
	Property Let Saved(ByVal RHS As Boolean)
	Property Get SaveLinkValues() As Boolean
	Property Let SaveLinkValues(ByVal RHS As Boolean)
	Sub SendMail(ByVal Recipients As Variant, Optional ByVal Subject As Variant, Optional ByVal ReturnReceipt As Variant)
	Sub SendMailer(Optional ByVal FileFormat As Variant, Optional ByVal Priority As XlPriority)
	Sub SetLinkOnData(ByVal Name As String, Optional ByVal Procedure As Variant)
	Property Get Sheets() As Sheets
	Property Get ShowConflictHistory() As Boolean
	Property Let ShowConflictHistory(ByVal RHS As Boolean)
	Property Get Styles() As Styles
	Property Get Subject() As String
	Property Let Subject(ByVal RHS As String)
	Attribute Subject.VB_MemberFlags = "40"
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Attribute Title.VB_MemberFlags = "40"
	Sub Unprotect(Optional ByVal Password As Variant)
	Sub UnprotectSharing(Optional ByVal SharingPassword As Variant)
	Sub UpdateFromFile()
	Sub UpdateLink(Optional ByVal Name As Variant, Optional ByVal Type As Variant)
	Property Get UpdateRemoteReferences() As Boolean
	Property Let UpdateRemoteReferences(ByVal RHS As Boolean)
	Property Get UserControl() As Boolean
	Property Let UserControl(ByVal RHS As Boolean)
	Attribute UserControl.VB_MemberFlags = "40"
	Property Get UserStatus() As Variant
	Property Get CustomViews() As CustomViews
	Property Get Windows() As Windows
	Property Get Worksheets() As Sheets
	Property Get WriteReserved() As Boolean
	Property Get WriteReservedBy() As String
	Property Get Excel4IntlMacroSheets() As Sheets
	Property Get Excel4MacroSheets() As Sheets
	Property Get TemplateRemoveExtData() As Boolean
	Property Let TemplateRemoveExtData(ByVal RHS As Boolean)
	Sub HighlightChangesOptions(Optional ByVal When As Variant, Optional ByVal Who As Variant, Optional ByVal Where As Variant)
	Property Get HighlightChangesOnScreen() As Boolean
	Property Let HighlightChangesOnScreen(ByVal RHS As Boolean)
	Property Get KeepChangeHistory() As Boolean
	Property Let KeepChangeHistory(ByVal RHS As Boolean)
	Property Get ListChangesOnNewSheet() As Boolean
	Property Let ListChangesOnNewSheet(ByVal RHS As Boolean)
	Sub PurgeChangeHistoryNow(ByVal Days As Long, Optional ByVal SharingPassword As Variant)
	Sub AcceptAllChanges(Optional ByVal When As Variant, Optional ByVal Who As Variant, Optional ByVal Where As Variant)
	Sub RejectAllChanges(Optional ByVal When As Variant, Optional ByVal Who As Variant, Optional ByVal Where As Variant)
	Sub PivotTableWizard(Optional ByVal SourceType As Variant, Optional ByVal SourceData As Variant, Optional ByVal TableDestination As Variant, Optional ByVal TableName As Variant, Optional ByVal RowGrand As Variant, Optional ByVal ColumnGrand As Variant, Optional ByVal SaveData As Variant, Optional ByVal HasAutoFormat As Variant, Optional ByVal AutoPage As Variant, Optional ByVal Reserved As Variant, Optional ByVal BackgroundQuery As Variant, Optional ByVal OptimizeCache As Variant, Optional ByVal PageFieldOrder As Variant, Optional ByVal PageFieldWrapCount As Variant, Optional ByVal ReadData As Variant, Optional ByVal Connection As Variant)
	Attribute PivotTableWizard.VB_MemberFlags = "40"
	Sub ResetColors()
	Property Get VBProject() As VBIDE.VBProject
	Sub FollowHyperlink(ByVal Address As String, Optional ByVal SubAddress As Variant, Optional ByVal NewWindow As Variant, Optional ByVal AddHistory As Variant, Optional ByVal ExtraInfo As Variant, Optional ByVal Method As Variant, Optional ByVal HeaderInfo As Variant)
	Sub AddToFavorites()
	Property Get IsInplace() As Boolean
	Sub [_PrintOut](Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant)
	Attribute [_PrintOut].VB_MemberFlags = "40"
	Sub WebPagePreview()
	Property Get PublishObjects() As PublishObjects
	Property Get WebOptions() As WebOptions
	Sub ReloadAs(ByVal Encoding As Office.MsoEncoding)
	Property Get HTMLProject() As Office.HTMLProject
	Attribute HTMLProject.VB_MemberFlags = "40"
	Property Get EnvelopeVisible() As Boolean
	Property Let EnvelopeVisible(ByVal RHS As Boolean)
	Property Get CalculationVersion() As Long
	Sub Dummy17(ByVal calcid As Long)
	Attribute Dummy17.VB_MemberFlags = "40"
	Sub sblt(ByVal s As String)
	Attribute sblt.VB_MemberFlags = "40"
	Property Get VBASigned() As Boolean
	Property Get ShowPivotTableFieldList() As Boolean
	Property Let ShowPivotTableFieldList(ByVal RHS As Boolean)
	Property Get UpdateLinks() As XlUpdateLinks
	Property Let UpdateLinks(ByVal RHS As XlUpdateLinks)
	Sub BreakLink(ByVal Name As String, ByVal Type As XlLinkType)
	Sub Dummy16()
	Attribute Dummy16.VB_MemberFlags = "40"
	Sub [_SaveAs](Optional ByVal Filename As Variant, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AccessMode As XlSaveAsAccessMode, Optional ByVal ConflictResolution As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant)
	Attribute [_SaveAs].VB_MemberFlags = "40"
	Property Get EnableAutoRecover() As Boolean
	Property Let EnableAutoRecover(ByVal RHS As Boolean)
	Property Get RemovePersonalInformation() As Boolean
	Property Let RemovePersonalInformation(ByVal RHS As Boolean)
	Property Get FullNameURLEncoded() As String
	Sub CheckIn(Optional ByVal SaveChanges As Variant, Optional ByVal Comments As Variant, Optional ByVal MakePublic As Variant)
	Function CanCheckIn() As Boolean
	Sub SendForReview(Optional ByVal Recipients As Variant, Optional ByVal Subject As Variant, Optional ByVal ShowMessage As Variant, Optional ByVal IncludeAttachment As Variant)
	Sub ReplyWithChanges(Optional ByVal ShowMessage As Variant)
	Sub EndReview()
	Property Get Password() As String
	Property Let Password(ByVal RHS As String)
	Property Get WritePassword() As String
	Property Let WritePassword(ByVal RHS As String)
	Property Get PasswordEncryptionProvider() As String
	Property Get PasswordEncryptionAlgorithm() As String
	Property Get PasswordEncryptionKeyLength() As Long
	Sub SetPasswordEncryptionOptions(Optional ByVal PasswordEncryptionProvider As Variant, Optional ByVal PasswordEncryptionAlgorithm As Variant, Optional ByVal PasswordEncryptionKeyLength As Variant, Optional ByVal PasswordEncryptionFileProperties As Variant)
	Property Get PasswordEncryptionFileProperties() As Boolean
	Property Get ReadOnlyRecommended() As Boolean
	Property Let ReadOnlyRecommended(ByVal RHS As Boolean)
	Sub Protect(Optional ByVal Password As Variant, Optional ByVal Structure As Variant, Optional ByVal Windows As Variant)
	Property Get SmartTagOptions() As SmartTagOptions
	Attribute SmartTagOptions.VB_MemberFlags = "40"
	Sub RecheckSmartTags()
	Attribute RecheckSmartTags.VB_MemberFlags = "40"
	Property Get Permission() As Office.Permission
	Property Get SharedWorkspace() As Office.SharedWorkspace
	Property Get Sync() As Office.Sync
	Sub SendFaxOverInternet(Optional ByVal Recipients As Variant, Optional ByVal Subject As Variant, Optional ByVal ShowMessage As Variant)
	Property Get XmlNamespaces() As XmlNamespaces
	Property Get XmlMaps() As XmlMaps
	Function XmlImport(ByVal Url As String, ByRef ImportMap As XmlMap, Optional ByVal Overwrite As Variant, Optional ByVal Destination As Variant) As XlXmlImportResult
	Property Get SmartDocument() As Office.SmartDocument
	Property Get DocumentLibraryVersions() As Office.DocumentLibraryVersions
	Property Get InactiveListBorderVisible() As Boolean
	Property Let InactiveListBorderVisible(ByVal RHS As Boolean)
	Property Get DisplayInkComments() As Boolean
	Property Let DisplayInkComments(ByVal RHS As Boolean)
	Function XmlImportXml(ByVal Data As String, ByRef ImportMap As XmlMap, Optional ByVal Overwrite As Variant, Optional ByVal Destination As Variant) As XlXmlImportResult
	Sub SaveAsXMLData(ByVal Filename As String, ByVal Map As XmlMap)
	Sub ToggleFormsDesign()
	Property Get ContentTypeProperties() As Office.MetaProperties
	Property Get Connections() As Connections
	Sub RemoveDocumentInformation(ByVal RemoveDocInfoType As XlRemoveDocInfoType)
	Property Get Signatures() As Office.SignatureSet
	Sub CheckInWithVersion(Optional ByVal SaveChanges As Variant, Optional ByVal Comments As Variant, Optional ByVal MakePublic As Variant, Optional ByVal VersionType As Variant)
	Property Get ServerPolicy() As Office.ServerPolicy
	Sub LockServerFile()
	Property Get DocumentInspectors() As Office.DocumentInspectors
	Function GetWorkflowTasks() As Office.WorkflowTasks
	Function GetWorkflowTemplates() As Office.WorkflowTemplates
	Sub PrintOut(Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal Copies As Variant, Optional ByVal Preview As Variant, Optional ByVal ActivePrinter As Variant, Optional ByVal PrintToFile As Variant, Optional ByVal Collate As Variant, Optional ByVal PrToFileName As Variant, Optional ByVal IgnorePrintAreas As Variant)
	Property Get ServerViewableItems() As ServerViewableItems
	Property Get TableStyles() As TableStyles
	Property Get DefaultTableStyle() As Variant
	Property Let DefaultTableStyle(ByVal RHS As Variant)
	Property Get DefaultPivotTableStyle() As Variant
	Property Let DefaultPivotTableStyle(ByVal RHS As Variant)
	Property Get CheckCompatibility() As Boolean
	Property Let CheckCompatibility(ByVal RHS As Boolean)
	Property Get HasVBProject() As Boolean
	Property Get CustomXMLParts() As Office.CustomXMLParts
	Property Get Final() As Boolean
	Property Let Final(ByVal RHS As Boolean)
	Property Get Research() As Research
	Property Get Theme() As Office.OfficeTheme
	Sub ApplyTheme(ByVal Filename As String)
	Property Get Excel8CompatibilityMode() As Boolean
	Property Get ConnectionsDisabled() As Boolean
	Sub EnableConnections()
	Property Get ShowPivotChartActiveFields() As Boolean
	Property Let ShowPivotChartActiveFields(ByVal RHS As Boolean)
	Sub [_ExportAsFixedFormat](ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant)
	Attribute [_ExportAsFixedFormat].VB_MemberFlags = "40"
	Property Get IconSets() As IconSets
	Property Get EncryptionProvider() As String
	Property Let EncryptionProvider(ByVal RHS As String)
	Property Get DoNotPromptForConvert() As Boolean
	Property Let DoNotPromptForConvert(ByVal RHS As Boolean)
	Property Get ForceFullCalculation() As Boolean
	Property Let ForceFullCalculation(ByVal RHS As Boolean)
	Sub ProtectSharing(Optional ByVal Filename As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal SharingPassword As Variant, Optional ByVal FileFormat As Variant)
	Property Get SlicerCaches() As SlicerCaches
	Property Get ActiveSlicer() As Slicer
	Property Get DefaultSlicerStyle() As Variant
	Property Let DefaultSlicerStyle(ByVal RHS As Variant)
	Sub Dummy26()
	Attribute Dummy26.VB_MemberFlags = "40"
	Sub Dummy27()
	Attribute Dummy27.VB_MemberFlags = "40"
	Property Get AccuracyVersion() As Long
	Property Let AccuracyVersion(ByVal RHS As Long)
	Property Get CaseSensitive() As Boolean
	Property Get UseWholeCellCriteria() As Boolean
	Property Get UseWildcards() As Boolean
	Property Get PivotTables() As Object
	Property Get Model() As Model
	Property Get ChartDataPointTrack() As Boolean
	Property Let ChartDataPointTrack(ByVal RHS As Boolean)
	Property Get DefaultTimelineStyle() As Variant
	Property Let DefaultTimelineStyle(ByVal RHS As Variant)
	Property Get Queries() As Queries
	Sub CreateForecastSheet(ByVal Timeline As Range, ByVal Values As Range, Optional ByVal ForecastStart As Variant, Optional ByVal ForecastEnd As Variant, Optional ByVal ConfInt As Variant, Optional ByVal Seasonality As Variant, Optional ByVal DataCompletion As Variant, Optional ByVal Aggregation As Variant, Optional ByVal ChartType As Variant, Optional ByVal ShowStatsTable As Variant)
	Property Get WorkIdentity() As String
	Property Let WorkIdentity(ByVal RHS As String)
	Sub SaveAs(Optional ByVal Filename As Variant, Optional ByVal FileFormat As Variant, Optional ByVal Password As Variant, Optional ByVal WriteResPassword As Variant, Optional ByVal ReadOnlyRecommended As Variant, Optional ByVal CreateBackup As Variant, Optional ByVal AccessMode As XlSaveAsAccessMode, Optional ByVal ConflictResolution As Variant, Optional ByVal AddToMru As Variant, Optional ByVal TextCodepage As Variant, Optional ByVal TextVisualLayout As Variant, Optional ByVal Local As Variant, Optional ByVal WorkIdentity As Variant)
	Sub ExportAsFixedFormat(ByVal Type As XlFixedFormatType, Optional ByVal Filename As Variant, Optional ByVal Quality As Variant, Optional ByVal IncludeDocProperties As Variant, Optional ByVal IgnorePrintAreas As Variant, Optional ByVal From As Variant, Optional ByVal To As Variant, Optional ByVal OpenAfterPublish As Variant, Optional ByVal FixedFormatExtClassPtr As Variant, Optional ByVal WorkIdentity As Variant)
	Function PublishToDocs(ByVal Title As String, ByVal DisclosureScope As XlPublishToDocsDisclosureScope, Optional ByVal OverwriteUrl As Variant) As String
	Attribute PublishToDocs.VB_MemberFlags = "40"
	Function LookUpInDocs(Optional ByVal Filename As Variant) As PublishedDocs
	Attribute LookUpInDocs.VB_MemberFlags = "40"
	Function PublishToPBI(Optional ByVal PublishType As Variant, Optional ByVal nameConflict As Variant, Optional ByVal bstrGroupName As Variant) As String
	Property Get AutoSaveOn() As Boolean
	Property Let AutoSaveOn(ByVal RHS As Boolean)
	Sub ConvertComments()
	Property Get SensitivityLabel() As Office.ISensitivityLabel
	Property Get ExternalCodeServiceTimeout() As Long
	Property Let ExternalCodeServiceTimeout(ByVal RHS As Long)
	Property Get CompatibilityVersion() As Long
	Property Let CompatibilityVersion(ByVal RHS As Long)
	Property Get PythonRuntime() As XlPythonRuntime
	Property Let PythonRuntime(ByVal RHS As XlPythonRuntime)
End Class

Class OLEObject
	Attribute VB_Creatable = True
	Event GotFocus()
	Event LostFocus()
	Property Get Application() As Application
	Property Get Creator() As XlCreator
	Property Get Parent() As Object
	Property Get BottomRightCell() As Range
	Function BringToFront() As Variant
	Function Copy() As Variant
	Function CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat) As Variant
	Function Cut() As Variant
	Function Delete() As Variant
	Function Duplicate() As Object
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Index() As Long
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Attribute OnAction.VB_MemberFlags = "40"
	Property Get Placement() As Variant
	Property Let Placement(ByVal RHS As Variant)
	Property Get PrintObject() As Boolean
	Property Let PrintObject(ByVal RHS As Boolean)
	Function Select(Optional ByVal Replace As Variant) As Variant
	Function SendToBack() As Variant
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get TopLeftCell() As Range
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get ZOrder() As Long
	Property Get ShapeRange() As ShapeRange
	Property Get Border() As Border
	Property Get Interior() As Interior
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function Activate() As Variant
	Property Get AutoLoad() As Boolean
	Property Let AutoLoad(ByVal RHS As Boolean)
	Property Get AutoUpdate() As Boolean
	Property Let AutoUpdate(ByVal RHS As Boolean)
	Property Get Object() As Object
	Property Get OLEType() As Variant
	Property Get SourceName() As String
	Property Let SourceName(ByVal RHS As String)
	Function Update() As Variant
	Function Verb(Optional ByVal Verb As XlOLEVerb) As Variant
	Property Get LinkedCell() As String
	Property Let LinkedCell(ByVal RHS As String)
	Property Get ListFillRange() As String
	Property Let ListFillRange(ByVal RHS As String)
	Property Get progID() As String
	Property Get AltHTML() As String
	Property Let AltHTML(ByVal RHS As String)
	Attribute AltHTML.VB_MemberFlags = "40"
End Class
