' Written by `vba declare`
Attribute VB_Name = "PowerPoint"
Attribute Lib_Guid = "{91493440-5A91-11CF-8700-00AA0060263B}"
Attribute Lib_Version = "2.12"
Attribute Lib_Closed = True

Enum PpWindowState
	ppWindowNormal = 1
	ppWindowMinimized = 2
	ppWindowMaximized = 3
End Enum

Enum PpArrangeStyle
	ppArrangeTiled = 1
	ppArrangeCascade = 2
End Enum

Enum PpViewType
	ppViewSlide = 1
	ppViewSlideMaster = 2
	ppViewNotesPage = 3
	ppViewHandoutMaster = 4
	ppViewNotesMaster = 5
	ppViewOutline = 6
	ppViewSlideSorter = 7
	ppViewTitleMaster = 8
	ppViewNormal = 9
	ppViewPrintPreview = 10
	ppViewThumbnails = 11
	ppViewMasterThumbnails = 12
End Enum

Enum PpColorSchemeIndex
	ppSchemeColorMixed = -2
	ppNotSchemeColor = 0
	ppBackground = 1
	ppForeground = 2
	ppShadow = 3
	ppTitle = 4
	ppFill = 5
	ppAccent1 = 6
	ppAccent2 = 7
	ppAccent3 = 8
End Enum

Enum PpSlideSizeType
	ppSlideSizeOnScreen = 1
	ppSlideSizeLetterPaper = 2
	ppSlideSizeA4Paper = 3
	ppSlideSize35MM = 4
	ppSlideSizeOverhead = 5
	ppSlideSizeBanner = 6
	ppSlideSizeCustom = 7
	ppSlideSizeLedgerPaper = 8
	ppSlideSizeA3Paper = 9
	ppSlideSizeB4ISOPaper = 10
	ppSlideSizeB5ISOPaper = 11
	ppSlideSizeB4JISPaper = 12
	ppSlideSizeB5JISPaper = 13
	ppSlideSizeHagakiCard = 14
	ppSlideSizeOnScreen16x9 = 15
	ppSlideSizeOnScreen16x10 = 16
End Enum

Enum PpSaveAsFileType
	ppSaveAsPresentation = 1
	ppSaveAsPowerPoint7 = 2
	ppSaveAsPowerPoint4 = 3
	ppSaveAsPowerPoint3 = 4
	ppSaveAsTemplate = 5
	ppSaveAsRTF = 6
	ppSaveAsShow = 7
	ppSaveAsAddIn = 8
	ppSaveAsPowerPoint4FarEast = 10
	ppSaveAsDefault = 11
	ppSaveAsHTML = 12
	ppSaveAsHTMLv3 = 13
	ppSaveAsHTMLDual = 14
	ppSaveAsMetaFile = 15
	ppSaveAsGIF = 16
	ppSaveAsJPG = 17
	ppSaveAsPNG = 18
	ppSaveAsBMP = 19
	ppSaveAsWebArchive = 20
	ppSaveAsTIF = 21
	ppSaveAsPresForReview = 22
	ppSaveAsEMF = 23
	ppSaveAsOpenXMLPresentation = 24
	ppSaveAsOpenXMLPresentationMacroEnabled = 25
	ppSaveAsOpenXMLTemplate = 26
	ppSaveAsOpenXMLTemplateMacroEnabled = 27
	ppSaveAsOpenXMLShow = 28
	ppSaveAsOpenXMLShowMacroEnabled = 29
	ppSaveAsOpenXMLAddin = 30
	ppSaveAsOpenXMLTheme = 31
	ppSaveAsPDF = 32
	ppSaveAsXPS = 33
	ppSaveAsXMLPresentation = 34
	ppSaveAsOpenDocumentPresentation = 35
	ppSaveAsOpenXMLPicturePresentation = 36
	ppSaveAsWMV = 37
	ppSaveAsStrictOpenXMLPresentation = 38
	ppSaveAsMP4 = 39
	ppSaveAsAnimatedGIF = 40
	ppSaveAsExternalConverter = 64000
End Enum

Enum PpTextStyleType
	ppDefaultStyle = 1
	ppTitleStyle = 2
	ppBodyStyle = 3
End Enum

Enum PpSlideLayout
	ppLayoutMixed = -2
	ppLayoutTitle = 1
	ppLayoutText = 2
	ppLayoutTwoColumnText = 3
	ppLayoutTable = 4
	ppLayoutTextAndChart = 5
	ppLayoutChartAndText = 6
	ppLayoutOrgchart = 7
	ppLayoutChart = 8
	ppLayoutTextAndClipart = 9
	ppLayoutClipartAndText = 10
	ppLayoutTitleOnly = 11
	ppLayoutBlank = 12
	ppLayoutTextAndObject = 13
	ppLayoutObjectAndText = 14
	ppLayoutLargeObject = 15
	ppLayoutObject = 16
	ppLayoutTextAndMediaClip = 17
	ppLayoutMediaClipAndText = 18
	ppLayoutObjectOverText = 19
	ppLayoutTextOverObject = 20
	ppLayoutTextAndTwoObjects = 21
	ppLayoutTwoObjectsAndText = 22
	ppLayoutTwoObjectsOverText = 23
	ppLayoutFourObjects = 24
	ppLayoutVerticalText = 25
	ppLayoutClipArtAndVerticalText = 26
	ppLayoutVerticalTitleAndText = 27
	ppLayoutVerticalTitleAndTextOverChart = 28
	ppLayoutTwoObjects = 29
	ppLayoutObjectAndTwoObjects = 30
	ppLayoutTwoObjectsAndObject = 31
	ppLayoutCustom = 32
	ppLayoutSectionHeader = 33
	ppLayoutComparison = 34
	ppLayoutContentWithCaption = 35
	ppLayoutPictureWithCaption = 36
End Enum

Enum PpEntryEffect
	ppEffectMixed = -2
	ppEffectNone = 0
	ppEffectCut = 257
	ppEffectCutThroughBlack = 258
	ppEffectRandom = 513
	ppEffectBlindsHorizontal = 769
	ppEffectBlindsVertical = 770
	ppEffectCheckerboardAcross = 1025
	ppEffectCheckerboardDown = 1026
	ppEffectCoverLeft = 1281
	ppEffectCoverUp = 1282
	ppEffectCoverRight = 1283
	ppEffectCoverDown = 1284
	ppEffectCoverLeftUp = 1285
	ppEffectCoverRightUp = 1286
	ppEffectCoverLeftDown = 1287
	ppEffectCoverRightDown = 1288
	ppEffectDissolve = 1537
	ppEffectFade = 1793
	ppEffectUncoverLeft = 2049
	ppEffectUncoverUp = 2050
	ppEffectUncoverRight = 2051
	ppEffectUncoverDown = 2052
	ppEffectUncoverLeftUp = 2053
	ppEffectUncoverRightUp = 2054
	ppEffectUncoverLeftDown = 2055
	ppEffectUncoverRightDown = 2056
	ppEffectRandomBarsHorizontal = 2305
	ppEffectRandomBarsVertical = 2306
	ppEffectStripsUpLeft = 2561
	ppEffectStripsUpRight = 2562
	ppEffectStripsDownLeft = 2563
	ppEffectStripsDownRight = 2564
	ppEffectStripsLeftUp = 2565
	ppEffectStripsRightUp = 2566
	ppEffectStripsLeftDown = 2567
	ppEffectStripsRightDown = 2568
	ppEffectWipeLeft = 2817
	ppEffectWipeUp = 2818
	ppEffectWipeRight = 2819
	ppEffectWipeDown = 2820
	ppEffectBoxOut = 3073
	ppEffectBoxIn = 3074
	ppEffectFlyFromLeft = 3329
	ppEffectFlyFromTop = 3330
	ppEffectFlyFromRight = 3331
	ppEffectFlyFromBottom = 3332
	ppEffectFlyFromTopLeft = 3333
	ppEffectFlyFromTopRight = 3334
	ppEffectFlyFromBottomLeft = 3335
	ppEffectFlyFromBottomRight = 3336
	ppEffectPeekFromLeft = 3337
	ppEffectPeekFromDown = 3338
	ppEffectPeekFromRight = 3339
	ppEffectPeekFromUp = 3340
	ppEffectCrawlFromLeft = 3341
	ppEffectCrawlFromUp = 3342
	ppEffectCrawlFromRight = 3343
	ppEffectCrawlFromDown = 3344
	ppEffectZoomIn = 3345
	ppEffectZoomInSlightly = 3346
	ppEffectZoomOut = 3347
	ppEffectZoomOutSlightly = 3348
	ppEffectZoomCenter = 3349
	ppEffectZoomBottom = 3350
	ppEffectStretchAcross = 3351
	ppEffectStretchLeft = 3352
	ppEffectStretchUp = 3353
	ppEffectStretchRight = 3354
	ppEffectStretchDown = 3355
	ppEffectSwivel = 3356
	ppEffectSpiral = 3357
	ppEffectSplitHorizontalOut = 3585
	ppEffectSplitHorizontalIn = 3586
	ppEffectSplitVerticalOut = 3587
	ppEffectSplitVerticalIn = 3588
	ppEffectFlashOnceFast = 3841
	ppEffectFlashOnceMedium = 3842
	ppEffectFlashOnceSlow = 3843
	ppEffectAppear = 3844
	ppEffectCircleOut = 3845
	ppEffectDiamondOut = 3846
	ppEffectCombHorizontal = 3847
	ppEffectCombVertical = 3848
	ppEffectFadeSmoothly = 3849
	ppEffectNewsflash = 3850
	ppEffectPlusOut = 3851
	ppEffectPushDown = 3852
	ppEffectPushLeft = 3853
	ppEffectPushRight = 3854
	ppEffectPushUp = 3855
	ppEffectWedge = 3856
	ppEffectWheel1Spoke = 3857
	ppEffectWheel2Spokes = 3858
	ppEffectWheel3Spokes = 3859
	ppEffectWheel4Spokes = 3860
	ppEffectWheel8Spokes = 3861
	ppEffectWheelReverse1Spoke = 3862
	ppEffectVortexLeft = 3863
	ppEffectVortexUp = 3864
	ppEffectVortexRight = 3865
	ppEffectVortexDown = 3866
	ppEffectRippleCenter = 3867
	ppEffectRippleRightUp = 3868
	ppEffectRippleLeftUp = 3869
	ppEffectRippleLeftDown = 3870
	ppEffectRippleRightDown = 3871
	ppEffectGlitterDiamondLeft = 3872
	ppEffectGlitterDiamondUp = 3873
	ppEffectGlitterDiamondRight = 3874
	ppEffectGlitterDiamondDown = 3875
	ppEffectGlitterHexagonLeft = 3876
	ppEffectGlitterHexagonUp = 3877
	ppEffectGlitterHexagonRight = 3878
	ppEffectGlitterHexagonDown = 3879
	ppEffectGalleryLeft = 3880
	ppEffectGalleryRight = 3881
	ppEffectConveyorLeft = 3882
	ppEffectConveyorRight = 3883
	ppEffectDoorsVertical = 3884
	ppEffectDoorsHorizontal = 3885
	ppEffectWindowVertical = 3886
	ppEffectWindowHorizontal = 3887
	ppEffectWarpIn = 3888
	ppEffectWarpOut = 3889
	ppEffectFlyThroughIn = 3890
	ppEffectFlyThroughOut = 3891
	ppEffectFlyThroughInBounce = 3892
	ppEffectFlyThroughOutBounce = 3893
	ppEffectRevealSmoothLeft = 3894
	ppEffectRevealSmoothRight = 3895
	ppEffectRevealBlackLeft = 3896
	ppEffectRevealBlackRight = 3897
	ppEffectHoneycomb = 3898
	ppEffectFerrisWheelLeft = 3899
	ppEffectFerrisWheelRight = 3900
	ppEffectSwitchLeft = 3901
	ppEffectSwitchUp = 3902
	ppEffectSwitchRight = 3903
	ppEffectSwitchDown = 3904
	ppEffectFlipLeft = 3905
	ppEffectFlipUp = 3906
	ppEffectFlipRight = 3907
	ppEffectFlipDown = 3908
	ppEffectFlashbulb = 3909
	ppEffectShredStripsIn = 3910
	ppEffectShredStripsOut = 3911
	ppEffectShredRectangleIn = 3912
	ppEffectShredRectangleOut = 3913
	ppEffectCubeLeft = 3914
	ppEffectCubeUp = 3915
	ppEffectCubeRight = 3916
	ppEffectCubeDown = 3917
	ppEffectRotateLeft = 3918
	ppEffectRotateUp = 3919
	ppEffectRotateRight = 3920
	ppEffectRotateDown = 3921
	ppEffectBoxLeft = 3922
	ppEffectBoxUp = 3923
	ppEffectBoxRight = 3924
	ppEffectBoxDown = 3925
	ppEffectOrbitLeft = 3926
	ppEffectOrbitUp = 3927
	ppEffectOrbitRight = 3928
	ppEffectOrbitDown = 3929
	ppEffectPanLeft = 3930
	ppEffectPanUp = 3931
	ppEffectPanRight = 3932
	ppEffectPanDown = 3933
	ppEffectFallOverLeft = 3934
	ppEffectFallOverRight = 3935
	ppEffectDrapeLeft = 3936
	ppEffectDrapeRight = 3937
	ppEffectCurtains = 3938
	ppEffectWindLeft = 3939
	ppEffectWindRight = 3940
	ppEffectPrestige = 3941
	ppEffectFracture = 3942
	ppEffectCrush = 3943
	ppEffectPeelOffLeft = 3944
	ppEffectPeelOffRight = 3945
	ppEffectPageCurlSingleLeft = 3946
	ppEffectPageCurlSingleRight = 3947
	ppEffectPageCurlDoubleLeft = 3948
	ppEffectPageCurlDoubleRight = 3949
	ppEffectAirplaneLeft = 3950
	ppEffectAirplaneRight = 3951
	ppEffectOrigamiLeft = 3952
	ppEffectOrigamiRight = 3953
	ppEffectMorphByObject = 3954
	ppEffectMorphByWord = 3955
	ppEffectMorphByChar = 3956
End Enum

Enum PpTextLevelEffect
	ppAnimateLevelMixed = -2
	ppAnimateLevelNone = 0
	ppAnimateByFirstLevel = 1
	ppAnimateBySecondLevel = 2
	ppAnimateByThirdLevel = 3
	ppAnimateByFourthLevel = 4
	ppAnimateByFifthLevel = 5
	ppAnimateByAllLevels = 16
End Enum

Enum PpTextUnitEffect
	ppAnimateUnitMixed = -2
	ppAnimateByParagraph = 0
	ppAnimateByWord = 1
	ppAnimateByCharacter = 2
End Enum

Enum PpChartUnitEffect
	ppAnimateChartMixed = -2
	ppAnimateBySeries = 1
	ppAnimateByCategory = 2
	ppAnimateBySeriesElements = 3
	ppAnimateByCategoryElements = 4
	ppAnimateChartAllAtOnce = 5
End Enum

Enum PpAfterEffect
	ppAfterEffectMixed = -2
	ppAfterEffectNothing = 0
	ppAfterEffectHide = 1
	ppAfterEffectDim = 2
	ppAfterEffectHideOnClick = 3
End Enum

Enum PpAdvanceMode
	ppAdvanceModeMixed = -2
	ppAdvanceOnClick = 1
	ppAdvanceOnTime = 2
End Enum

Enum PpSoundEffectType
	ppSoundEffectsMixed = -2
	ppSoundNone = 0
	ppSoundStopPrevious = 1
	ppSoundFile = 2
End Enum

Enum PpFollowColors
	ppFollowColorsMixed = -2
	ppFollowColorsNone = 0
	ppFollowColorsScheme = 1
	ppFollowColorsTextAndBackground = 2
End Enum

Enum PpUpdateOption
	ppUpdateOptionMixed = -2
	ppUpdateOptionManual = 1
	ppUpdateOptionAutomatic = 2
End Enum

Enum PpParagraphAlignment
	ppAlignmentMixed = -2
	ppAlignLeft = 1
	ppAlignCenter = 2
	ppAlignRight = 3
	ppAlignJustify = 4
	ppAlignDistribute = 5
	ppAlignThaiDistribute = 6
	ppAlignJustifyLow = 7
End Enum

Enum PpBaselineAlignment
	ppBaselineAlignMixed = -2
	ppBaselineAlignBaseline = 1
	ppBaselineAlignTop = 2
	ppBaselineAlignCenter = 3
	ppBaselineAlignFarEast50 = 4
	ppBaselineAlignAuto = 5
End Enum

Enum PpTabStopType
	ppTabStopMixed = -2
	ppTabStopLeft = 1
	ppTabStopCenter = 2
	ppTabStopRight = 3
	ppTabStopDecimal = 4
End Enum

Enum PpIndentControl
	ppIndentControlMixed = -2
	ppIndentReplaceAttr = 1
	ppIndentKeepAttr = 2
End Enum

Enum PpChangeCase
	ppCaseSentence = 1
	ppCaseLower = 2
	ppCaseUpper = 3
	ppCaseTitle = 4
	ppCaseToggle = 5
End Enum

Enum PpSlideShowPointerType
	ppSlideShowPointerNone = 0
	ppSlideShowPointerArrow = 1
	ppSlideShowPointerPen = 2
	ppSlideShowPointerAlwaysHidden = 3
	ppSlideShowPointerAutoArrow = 4
	ppSlideShowPointerEraser = 5
End Enum

Enum PpSlideShowState
	ppSlideShowRunning = 1
	ppSlideShowPaused = 2
	ppSlideShowBlackScreen = 3
	ppSlideShowWhiteScreen = 4
	ppSlideShowDone = 5
End Enum

Enum PpSlideShowAdvanceMode
	ppSlideShowManualAdvance = 1
	ppSlideShowUseSlideTimings = 2
	ppSlideShowRehearseNewTimings = 3
End Enum

Enum PpFileDialogType
	ppFileDialogOpen = 1
	ppFileDialogSave = 2
End Enum

Enum PpPrintOutputType
	ppPrintOutputSlides = 1
	ppPrintOutputTwoSlideHandouts = 2
	ppPrintOutputThreeSlideHandouts = 3
	ppPrintOutputSixSlideHandouts = 4
	ppPrintOutputNotesPages = 5
	ppPrintOutputOutline = 6
	ppPrintOutputBuildSlides = 7
	ppPrintOutputFourSlideHandouts = 8
	ppPrintOutputNineSlideHandouts = 9
	ppPrintOutputOneSlideHandouts = 10
End Enum

Enum PpPrintHandoutOrder
	ppPrintHandoutVerticalFirst = 1
	ppPrintHandoutHorizontalFirst = 2
End Enum

Enum PpPrintColorType
	ppPrintColor = 1
	ppPrintBlackAndWhite = 2
	ppPrintPureBlackAndWhite = 3
End Enum

Enum PpSelectionType
	ppSelectionNone = 0
	ppSelectionSlides = 1
	ppSelectionShapes = 2
	ppSelectionText = 3
End Enum

Enum PpDirection
	ppDirectionMixed = -2
	ppDirectionLeftToRight = 1
	ppDirectionRightToLeft = 2
End Enum

Enum PpDateTimeFormat
	ppDateTimeFormatMixed = -2
	ppDateTimeMdyy = 1
	ppDateTimeddddMMMMddyyyy = 2
	ppDateTimedMMMMyyyy = 3
	ppDateTimeMMMMdyyyy = 4
	ppDateTimedMMMyy = 5
	ppDateTimeMMMMyy = 6
	ppDateTimeMMyy = 7
	ppDateTimeMMddyyHmm = 8
	ppDateTimeMMddyyhmmAMPM = 9
	ppDateTimeHmm = 10
	ppDateTimeHmmss = 11
	ppDateTimehmmAMPM = 12
	ppDateTimehmmssAMPM = 13
	ppDateTimeFigureOut = 14
	ppDateTimeUAQ1 = 15
	ppDateTimeUAQ2 = 16
	ppDateTimeUAQ3 = 17
	ppDateTimeUAQ4 = 18
	ppDateTimeUAQ5 = 19
	ppDateTimeUAQ6 = 20
	ppDateTimeUAQ7 = 21
	ppDateTimeFullYear = 22
End Enum

Enum PpTransitionSpeed
	ppTransitionSpeedMixed = -2
	ppTransitionSpeedSlow = 1
	ppTransitionSpeedMedium = 2
	ppTransitionSpeedFast = 3
End Enum

Enum PpMouseActivation
	ppMouseClick = 1
	ppMouseOver = 2
End Enum

Enum PpActionType
	ppActionMixed = -2
	ppActionNone = 0
	ppActionNextSlide = 1
	ppActionPreviousSlide = 2
	ppActionFirstSlide = 3
	ppActionLastSlide = 4
	ppActionLastSlideViewed = 5
	ppActionEndShow = 6
	ppActionHyperlink = 7
	ppActionRunMacro = 8
	ppActionRunProgram = 9
	ppActionNamedSlideShow = 10
	ppActionOLEVerb = 11
	ppActionPlay = 12
End Enum

Enum PpPlaceholderType
	ppPlaceholderMixed = -2
	ppPlaceholderTitle = 1
	ppPlaceholderBody = 2
	ppPlaceholderCenterTitle = 3
	ppPlaceholderSubtitle = 4
	ppPlaceholderVerticalTitle = 5
	ppPlaceholderVerticalBody = 6
	ppPlaceholderObject = 7
	ppPlaceholderChart = 8
	ppPlaceholderBitmap = 9
	ppPlaceholderMediaClip = 10
	ppPlaceholderOrgChart = 11
	ppPlaceholderTable = 12
	ppPlaceholderSlideNumber = 13
	ppPlaceholderHeader = 14
	ppPlaceholderFooter = 15
	ppPlaceholderDate = 16
	ppPlaceholderVerticalObject = 17
	ppPlaceholderPicture = 18
	ppPlaceholderCameo = 19
End Enum

Enum PpSlideShowType
	ppShowTypeSpeaker = 1
	ppShowTypeWindow = 2
	ppShowTypeKiosk = 3
	ppShowTypeWindow2 = 4
End Enum

Enum PpPrintRangeType
	ppPrintAll = 1
	ppPrintSelection = 2
	ppPrintCurrent = 3
	ppPrintSlideRange = 4
	ppPrintNamedSlideShow = 5
	ppPrintSection = 6
End Enum

Enum PpAutoSize
	ppAutoSizeMixed = -2
	ppAutoSizeNone = 0
	ppAutoSizeShapeToFitText = 1
End Enum

Enum PpMediaType
	ppMediaTypeMixed = -2
	ppMediaTypeOther = 1
	ppMediaTypeSound = 2
	ppMediaTypeMovie = 3
End Enum

Enum PpSoundFormatType
	ppSoundFormatMixed = -2
	ppSoundFormatNone = 0
	ppSoundFormatWAV = 1
	ppSoundFormatMIDI = 2
	ppSoundFormatCDAudio = 3
End Enum

Enum PpFarEastLineBreakLevel
	ppFarEastLineBreakLevelNormal = 1
	ppFarEastLineBreakLevelStrict = 2
	ppFarEastLineBreakLevelCustom = 3
End Enum

Enum PpSlideShowRangeType
	ppShowAll = 1
	ppShowSlideRange = 2
	ppShowNamedSlideShow = 3
End Enum

Enum PpFrameColors
	ppFrameColorsBrowserColors = 1
	ppFrameColorsPresentationSchemeTextColor = 2
	ppFrameColorsPresentationSchemeAccentColor = 3
	ppFrameColorsWhiteTextOnBlack = 4
	ppFrameColorsBlackTextOnWhite = 5
End Enum

Class Collection
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
End Class

Alias [_Application] As Application
Alias [_Global] As [Global]

Class Application
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event WindowSelectionChange(ByVal Sel As Selection)
	Event WindowBeforeRightClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Event WindowBeforeDoubleClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Event PresentationClose(ByVal Pres As Presentation)
	Event PresentationSave(ByVal Pres As Presentation)
	Event PresentationOpen(ByVal Pres As Presentation)
	Event NewPresentation(ByVal Pres As Presentation)
	Event PresentationNewSlide(ByVal Sld As Slide)
	Event WindowActivate(ByVal Pres As Presentation, ByVal Wn As DocumentWindow)
	Event WindowDeactivate(ByVal Pres As Presentation, ByVal Wn As DocumentWindow)
	Event SlideShowBegin(ByVal Wn As SlideShowWindow)
	Event SlideShowNextBuild(ByVal Wn As SlideShowWindow)
	Event SlideShowNextSlide(ByVal Wn As SlideShowWindow)
	Event SlideShowEnd(ByVal Pres As Presentation)
	Event PresentationPrint(ByVal Pres As Presentation)
	Event SlideSelectionChanged(ByVal SldRange As SlideRange)
	Event ColorSchemeChanged(ByVal SldRange As SlideRange)
	Event PresentationBeforeSave(ByVal Pres As Presentation, ByRef Cancel As Boolean)
	Event SlideShowNextClick(ByVal Wn As SlideShowWindow, ByVal nEffect As Effect)
	Event AfterNewPresentation(ByVal Pres As Presentation)
	Event AfterPresentationOpen(ByVal Pres As Presentation)
	Event PresentationSync(ByVal Pres As Presentation, ByVal SyncEventType As Office.MsoSyncEventType)
	Event SlideShowOnNext(ByVal Wn As SlideShowWindow)
	Event SlideShowOnPrevious(ByVal Wn As SlideShowWindow)
	Event PresentationBeforeClose(ByVal Pres As Presentation, ByRef Cancel As Boolean)
	Event ProtectedViewWindowOpen(ByVal ProtViewWindow As ProtectedViewWindow)
	Event ProtectedViewWindowBeforeEdit(ByVal ProtViewWindow As ProtectedViewWindow, ByRef Cancel As Boolean)
	Event ProtectedViewWindowBeforeClose(ByVal ProtViewWindow As ProtectedViewWindow, ByVal ProtectedViewCloseReason As PpProtectedViewCloseReason, ByRef Cancel As Boolean)
	Event ProtectedViewWindowActivate(ByVal ProtViewWindow As ProtectedViewWindow)
	Event ProtectedViewWindowDeactivate(ByVal ProtViewWindow As ProtectedViewWindow)
	Event PresentationCloseFinal(ByVal Pres As Presentation)
	Event AfterDragDropOnSlide(ByVal Sld As Slide, ByVal X As Single, ByVal Y As Single)
	Event AfterShapeSizeChange(ByVal shp As Shape)
	Property Get Presentations() As Presentations
	Property Get Windows() As DocumentWindows
	Property Get Dialogs() As Any
	Attribute Dialogs.VB_MemberFlags = "40"
	Property Get ActiveWindow() As DocumentWindow
	Property Get ActivePresentation() As Presentation
	Property Get SlideShowWindows() As SlideShowWindows
	Property Get CommandBars() As Office.CommandBars
	Property Get Path() As String
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Assistant() As Office.Assistant
	Attribute Assistant.VB_MemberFlags = "40"
	Property Get FileSearch() As Office.FileSearch
	Attribute FileSearch.VB_MemberFlags = "40"
	Property Get FileFind() As Office.IFind
	Attribute FileFind.VB_MemberFlags = "40"
	Property Get Build() As String
	Property Get Version() As String
	Property Get OperatingSystem() As String
	Property Get ActivePrinter() As String
	Property Get Creator() As Long
	Property Get AddIns() As AddIns
	Property Get VBE() As VBIDE.VBE
	Sub Help(Optional ByVal HelpFile As String, Optional ByVal ContextID As Long)
	Sub Quit()
	Function Run(ByVal MacroName As String, ParamArray safeArrayOfParams() As Variant) As Variant
	Function PPFileDialog(ByVal Type As PpFileDialogType) As Any
	Attribute PPFileDialog.VB_MemberFlags = "40"
	Sub LaunchSpelling(ByVal pWindow As DocumentWindow)
	Attribute LaunchSpelling.VB_MemberFlags = "1"
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get WindowState() As PpWindowState
	Property Let WindowState(ByVal RHS As PpWindowState)
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Property Get HWND() As Long
	Attribute HWND.VB_MemberFlags = "1"
	Property Get Active() As Office.MsoTriState
	Sub Activate()
	Property Get AnswerWizard() As Office.AnswerWizard
	Attribute AnswerWizard.VB_MemberFlags = "40"
	Property Get COMAddIns() As Office.COMAddIns
	Property Get ProductCode() As String
	Property Get DefaultWebOptions() As DefaultWebOptions
	Attribute DefaultWebOptions.VB_MemberFlags = "40"
	Property Get LanguageSettings() As Office.LanguageSettings
	Property Get MsoDebugOptions() As Office.MsoDebugOptions
	Attribute MsoDebugOptions.VB_MemberFlags = "40"
	Property Get ShowWindowsInTaskbar() As Office.MsoTriState
	Property Let ShowWindowsInTaskbar(ByVal RHS As Office.MsoTriState)
	Property Get Marker() As Any
	Attribute Marker.VB_MemberFlags = "40"
	Property Get FeatureInstall() As Office.MsoFeatureInstall
	Property Let FeatureInstall(ByVal RHS As Office.MsoFeatureInstall)
	Function GetOptionFlag(ByVal Option As Long, Optional ByVal Persist As Boolean) As Boolean
	Attribute GetOptionFlag.VB_MemberFlags = "40"
	Sub SetOptionFlag(ByVal Option As Long, ByVal State As Boolean, Optional ByVal Persist As Boolean)
	Attribute SetOptionFlag.VB_MemberFlags = "40"
	Property Get FileDialog(ByVal Type As Office.MsoFileDialogType) As Office.FileDialog
	Property Get DisplayGridLines() As Office.MsoTriState
	Property Let DisplayGridLines(ByVal RHS As Office.MsoTriState)
	Property Get AutomationSecurity() As Office.MsoAutomationSecurity
	Property Let AutomationSecurity(ByVal RHS As Office.MsoAutomationSecurity)
	Property Get NewPresentation() As Office.NewFile
	Property Get DisplayAlerts() As PpAlertLevel
	Property Let DisplayAlerts(ByVal RHS As PpAlertLevel)
	Property Get ShowStartupDialog() As Office.MsoTriState
	Property Let ShowStartupDialog(ByVal RHS As Office.MsoTriState)
	Sub SetPerfMarker(ByVal Marker As Long)
	Attribute SetPerfMarker.VB_MemberFlags = "40"
	Property Get AutoCorrect() As AutoCorrect
	Property Get Options() As Options
	Sub LaunchPublishSlidesDialog(ByVal SlideLibraryUrl As String)
	Attribute LaunchPublishSlidesDialog.VB_MemberFlags = "40"
	Sub LaunchSendToPPTDialog(ByRef SlideUrls As Variant)
	Attribute LaunchSendToPPTDialog.VB_MemberFlags = "40"
	Property Get DisplayDocumentInformationPanel() As Boolean
	Property Let DisplayDocumentInformationPanel(ByVal RHS As Boolean)
	Property Get Assistance() As Office.IAssistance
	Property Get ActiveEncryptionSession() As Long
	Property Get FileConverters() As FileConverters
	Property Get SmartArtLayouts() As Office.SmartArtLayouts
	Property Get SmartArtQuickStyles() As Office.SmartArtQuickStyles
	Property Get SmartArtColors() As Office.SmartArtColors
	Property Get ProtectedViewWindows() As ProtectedViewWindows
	Property Get ActiveProtectedViewWindow() As ProtectedViewWindow
	Property Get IsSandboxed() As Boolean
	Property Get ResampleMediaTasks() As ResampleMediaTasks
	Attribute ResampleMediaTasks.VB_MemberFlags = "40"
	Sub StartNewUndoEntry()
	Property Get FileValidation() As Office.MsoFileValidationMode
	Property Let FileValidation(ByVal RHS As Office.MsoFileValidationMode)
	Function OpenThemeFile(ByVal themeFileName As String) As Theme
	Property Get ChartDataPointTrack() As Boolean
	Property Let ChartDataPointTrack(ByVal RHS As Boolean)
	Property Get DisplayGuides() As Office.MsoTriState
	Property Let DisplayGuides(ByVal RHS As Office.MsoTriState)
	Property Get DataPrivacyOptions() As Office.DataPrivacyOptions
	Attribute DataPrivacyOptions.VB_MemberFlags = "40"
	Property Get SensitivityLabelPolicy() As Office.SensitivityLabelPolicy
End Class

Class Global
	Attribute VB_Creatable = True
	Attribute VB_PredeclaredId = True
	Attribute VB_GlobalNameSpace = True
	Attribute Lib_Closed = True
	Property Get ActivePresentation() As Presentation
	Property Get ActiveWindow() As DocumentWindow
	Property Get AddIns() As AddIns
	Property Get Application() As Application
	Property Get Assistant() As Office.Assistant
	Attribute Assistant.VB_MemberFlags = "40"
	Property Get Dialogs() As Any
	Attribute Dialogs.VB_MemberFlags = "40"
	Property Get Presentations() As Presentations
	Property Get SlideShowWindows() As SlideShowWindows
	Property Get Windows() As DocumentWindows
	Property Get CommandBars() As Office.CommandBars
	Property Get AnswerWizard() As Office.AnswerWizard
	Attribute AnswerWizard.VB_MemberFlags = "40"
	Property Get FileConverters() As FileConverters
	Property Get ProtectedViewWindows() As ProtectedViewWindows
	Property Get ActiveProtectedViewWindow() As ProtectedViewWindow
	Property Get IsSandboxed() As Boolean
End Class

Class ColorFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get RGB() As Office.MsoRGBType
	Property Let RGB(ByVal RHS As Office.MsoRGBType)
	Attribute RGB.VB_UserMemId = 0
	Property Get Type() As Office.MsoColorType
	Property Get SchemeColor() As PpColorSchemeIndex
	Property Let SchemeColor(ByVal RHS As PpColorSchemeIndex)
	Property Get TintAndShade() As Single
	Property Let TintAndShade(ByVal RHS As Single)
	Property Get ObjectThemeColor() As Office.MsoThemeColorIndex
	Property Let ObjectThemeColor(ByVal RHS As Office.MsoThemeColorIndex)
	Property Get Brightness() As Single
	Property Let Brightness(ByVal RHS As Single)
End Class

Class SlideShowWindow
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get View() As SlideShowView
	Property Get Presentation() As Presentation
	Property Get IsFullScreen() As Office.MsoTriState
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HWND() As Long
	Attribute HWND.VB_MemberFlags = "1"
	Property Get Active() As Office.MsoTriState
	Sub Activate()
	Property Get SlideNavigation() As SlideNavigation
End Class

Class Selection
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Cut()
	Sub Copy()
	Sub Delete()
	Sub Unselect()
	Property Get Type() As PpSelectionType
	Property Get SlideRange() As SlideRange
	Property Get ShapeRange() As ShapeRange
	Property Get TextRange() As TextRange
	Property Get ChildShapeRange() As ShapeRange
	Property Get HasChildShapeRange() As Boolean
	Property Get TextRange2() As Office.TextRange2
End Class

Class DocumentWindows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As DocumentWindow
	Attribute Item.VB_UserMemId = 0
	Sub Arrange(Optional ByVal arrangeStyle As PpArrangeStyle)
End Class

Class SlideShowWindows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As SlideShowWindow
	Attribute Item.VB_UserMemId = 0
End Class

Class DocumentWindow
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Selection() As Selection
	Property Get View() As View
	Property Get Presentation() As Presentation
	Property Get ViewType() As PpViewType
	Property Let ViewType(ByVal RHS As PpViewType)
	Property Get BlackAndWhite() As Office.MsoTriState
	Property Let BlackAndWhite(ByVal RHS As Office.MsoTriState)
	Property Get Active() As Office.MsoTriState
	Property Get WindowState() As PpWindowState
	Property Let WindowState(ByVal RHS As PpWindowState)
	Property Get Caption() As String
	Attribute Caption.VB_UserMemId = 0
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Sub FitToPage()
	Sub Activate()
	Sub LargeScroll(Optional ByVal Down As Long, Optional ByVal Up As Long, Optional ByVal ToRight As Long, Optional ByVal ToLeft As Long)
	Sub SmallScroll(Optional ByVal Down As Long, Optional ByVal Up As Long, Optional ByVal ToRight As Long, Optional ByVal ToLeft As Long)
	Function NewWindow() As DocumentWindow
	Sub Close()
	Property Get HWND() As Long
	Attribute HWND.VB_MemberFlags = "1"
	Property Get ActivePane() As Pane
	Property Get Panes() As Panes
	Property Get SplitVertical() As Long
	Property Let SplitVertical(ByVal RHS As Long)
	Property Get SplitHorizontal() As Long
	Property Let SplitHorizontal(ByVal RHS As Long)
	Function RangeFromPoint(ByVal X As Long, ByVal Y As Long) As Object
	Function PointsToScreenPixelsX(ByVal Points As Single) As Long
	Function PointsToScreenPixelsY(ByVal Points As Single) As Long
	Sub ScrollIntoView(ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Optional ByVal Start As Office.MsoTriState)
	Function IsSectionExpanded(ByVal sectionIndex As Long) As Boolean
	Sub ExpandSection(ByVal sectionIndex As Long, ByVal Expand As Boolean)
	Sub ShowInsertAppDialog(ByVal Filter As Long)
End Class

Class View
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Type() As PpViewType
	Property Get Zoom() As Long
	Property Let Zoom(ByVal RHS As Long)
	Sub Paste()
	Property Get Slide() As Object
	Property Let Slide(ByVal RHS As Object)
	Sub GotoSlide(ByVal Index As Long)
	Property Get DisplaySlideMiniature() As Office.MsoTriState
	Property Let DisplaySlideMiniature(ByVal RHS As Office.MsoTriState)
	Property Get ZoomToFit() As Office.MsoTriState
	Property Let ZoomToFit(ByVal RHS As Office.MsoTriState)
	Sub PasteSpecial(Optional ByVal DataType As PpPasteDataType, Optional ByVal DisplayAsIcon As Office.MsoTriState, Optional ByVal IconFileName As String, Optional ByVal IconIndex As Long, Optional ByVal IconLabel As String, Optional ByVal Link As Office.MsoTriState)
	Property Get PrintOptions() As PrintOptions
	Sub PrintOut(Optional ByVal From As Long, Optional ByVal To As Long, Optional ByVal PrintToFile As String, Optional ByVal Copies As Long, Optional ByVal Collate As Office.MsoTriState)
	Function Player(ByVal ShapeId As Variant) As Player
	Property Get MediaControlsVisible() As Office.MsoTriState
	Property Get MediaControlsLeft() As Single
	Property Get MediaControlsTop() As Single
	Property Get MediaControlsWidth() As Single
	Property Get MediaControlsHeight() As Single
End Class

Class SlideShowView
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Zoom() As Long
	Property Get Slide() As Slide
	Property Get PointerType() As PpSlideShowPointerType
	Property Let PointerType(ByVal RHS As PpSlideShowPointerType)
	Property Get State() As PpSlideShowState
	Property Let State(ByVal RHS As PpSlideShowState)
	Property Get AcceleratorsEnabled() As Office.MsoTriState
	Property Let AcceleratorsEnabled(ByVal RHS As Office.MsoTriState)
	Property Get PresentationElapsedTime() As Single
	Property Get SlideElapsedTime() As Single
	Property Let SlideElapsedTime(ByVal RHS As Single)
	Property Get LastSlideViewed() As Slide
	Property Get AdvanceMode() As PpSlideShowAdvanceMode
	Property Get PointerColor() As ColorFormat
	Property Get IsNamedShow() As Office.MsoTriState
	Property Get SlideShowName() As String
	Sub DrawLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single)
	Sub EraseDrawing()
	Sub First()
	Sub Last()
	Sub Next()
	Sub Previous()
	Sub GotoSlide(ByVal Index As Long, Optional ByVal ResetSlide As Office.MsoTriState)
	Sub GotoNamedShow(ByVal SlideShowName As String)
	Sub EndNamedShow()
	Sub ResetSlideTime()
	Sub Exit()
	Sub InstallTracker(ByVal pTracker As MouseTracker, ByVal Presenter As Office.MsoTriState)
	Attribute InstallTracker.VB_MemberFlags = "40"
	Property Get CurrentShowPosition() As Long
	Sub GotoClick(ByVal Index As Long)
	Function GetClickIndex() As Long
	Function GetClickCount() As Long
	Function FirstAnimationIsAutomatic() As Boolean
	Function Player(ByVal ShapeId As Variant) As Player
	Property Get MediaControlsVisible() As Office.MsoTriState
	Property Get MediaControlsLeft() As Single
	Property Get MediaControlsTop() As Single
	Property Get MediaControlsWidth() As Single
	Property Get MediaControlsHeight() As Single
	Property Get LaserPointerEnabled() As Boolean
	Property Let LaserPointerEnabled(ByVal RHS As Boolean)
End Class

Class SlideShowSettings
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get PointerColor() As ColorFormat
	Property Get NamedSlideShows() As NamedSlideShows
	Property Get StartingSlide() As Long
	Property Let StartingSlide(ByVal RHS As Long)
	Property Get EndingSlide() As Long
	Property Let EndingSlide(ByVal RHS As Long)
	Property Get AdvanceMode() As PpSlideShowAdvanceMode
	Property Let AdvanceMode(ByVal RHS As PpSlideShowAdvanceMode)
	Function Run() As SlideShowWindow
	Property Get LoopUntilStopped() As Office.MsoTriState
	Property Let LoopUntilStopped(ByVal RHS As Office.MsoTriState)
	Property Get ShowType() As PpSlideShowType
	Property Let ShowType(ByVal RHS As PpSlideShowType)
	Property Get ShowWithNarration() As Office.MsoTriState
	Property Let ShowWithNarration(ByVal RHS As Office.MsoTriState)
	Property Get ShowWithAnimation() As Office.MsoTriState
	Property Let ShowWithAnimation(ByVal RHS As Office.MsoTriState)
	Property Get SlideShowName() As String
	Property Let SlideShowName(ByVal RHS As String)
	Property Get RangeType() As PpSlideShowRangeType
	Property Let RangeType(ByVal RHS As PpSlideShowRangeType)
	Property Get ShowScrollbar() As Office.MsoTriState
	Property Let ShowScrollbar(ByVal RHS As Office.MsoTriState)
	Property Get ShowPresenterView() As Office.MsoTriState
	Property Let ShowPresenterView(ByVal RHS As Office.MsoTriState)
	Property Get ShowMediaControls() As Office.MsoTriState
	Property Let ShowMediaControls(ByVal RHS As Office.MsoTriState)
End Class

Class NamedSlideShows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Variant) As NamedSlideShow
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal safeArrayOfSlideIDs As Variant) As NamedSlideShow
End Class

Class NamedSlideShow
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Name() As String
	Sub Delete()
	Property Get SlideIDs() As Variant
	Property Get Count() As Long
End Class

Class PrintOptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get PrintColorType() As PpPrintColorType
	Property Let PrintColorType(ByVal RHS As PpPrintColorType)
	Property Get Collate() As Office.MsoTriState
	Property Let Collate(ByVal RHS As Office.MsoTriState)
	Property Get FitToPage() As Office.MsoTriState
	Property Let FitToPage(ByVal RHS As Office.MsoTriState)
	Property Get FrameSlides() As Office.MsoTriState
	Property Let FrameSlides(ByVal RHS As Office.MsoTriState)
	Property Get NumberOfCopies() As Long
	Property Let NumberOfCopies(ByVal RHS As Long)
	Property Get OutputType() As PpPrintOutputType
	Property Let OutputType(ByVal RHS As PpPrintOutputType)
	Property Get Parent() As Object
	Property Get PrintHiddenSlides() As Office.MsoTriState
	Property Let PrintHiddenSlides(ByVal RHS As Office.MsoTriState)
	Property Get PrintInBackground() As Office.MsoTriState
	Property Let PrintInBackground(ByVal RHS As Office.MsoTriState)
	Property Get RangeType() As PpPrintRangeType
	Property Let RangeType(ByVal RHS As PpPrintRangeType)
	Property Get Ranges() As PrintRanges
	Property Get PrintFontsAsGraphics() As Office.MsoTriState
	Property Let PrintFontsAsGraphics(ByVal RHS As Office.MsoTriState)
	Property Get SlideShowName() As String
	Property Let SlideShowName(ByVal RHS As String)
	Property Get ActivePrinter() As String
	Property Let ActivePrinter(ByVal RHS As String)
	Property Get HandoutOrder() As PpPrintHandoutOrder
	Property Let HandoutOrder(ByVal RHS As PpPrintHandoutOrder)
	Property Get PrintComments() As Office.MsoTriState
	Property Let PrintComments(ByVal RHS As Office.MsoTriState)
	Property Get sectionIndex() As Long
	Property Let sectionIndex(ByVal RHS As Long)
	Property Get HighQuality() As Office.MsoTriState
	Property Let HighQuality(ByVal RHS As Office.MsoTriState)
End Class

Class PrintRanges
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Function Add(ByVal Start As Long, ByVal End As Long) As PrintRange
	Property Get Application() As Application
	Sub ClearAll()
	Function Item(ByVal Index As Long) As PrintRange
	Attribute Item.VB_UserMemId = 0
	Property Get Parent() As Object
End Class

Class PrintRange
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Start() As Long
	Property Get End() As Long
	Sub Delete()
End Class

Class AddIns
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As AddIn
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal FileName As String) As AddIn
	Sub Remove(ByRef Index As Variant)
End Class

Class AddIn
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get FullName() As String
	Property Get Name() As String
	Property Get Path() As String
	Property Get Registered() As Office.MsoTriState
	Property Let Registered(ByVal RHS As Office.MsoTriState)
	Property Get AutoLoad() As Office.MsoTriState
	Property Let AutoLoad(ByVal RHS As Office.MsoTriState)
	Property Get Loaded() As Office.MsoTriState
	Property Let Loaded(ByVal RHS As Office.MsoTriState)
	Property Get DisplayAlerts() As Office.MsoTriState
	Property Let DisplayAlerts(ByVal RHS As Office.MsoTriState)
	Attribute DisplayAlerts.VB_MemberFlags = "40"
	Property Get RegisteredInHKLM() As Office.MsoTriState
	Attribute RegisteredInHKLM.VB_MemberFlags = "40"
End Class

Class Presentations
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Variant) As Presentation
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal WithWindow As Office.MsoTriState) As Presentation
	Function OpenOld(ByVal FileName As String, Optional ByVal ReadOnly As Office.MsoTriState, Optional ByVal Untitled As Office.MsoTriState, Optional ByVal WithWindow As Office.MsoTriState) As Presentation
	Attribute OpenOld.VB_MemberFlags = "40"
	Function Open(ByVal FileName As String, Optional ByVal ReadOnly As Office.MsoTriState, Optional ByVal Untitled As Office.MsoTriState, Optional ByVal WithWindow As Office.MsoTriState) As Presentation
	Sub CheckOut(ByVal FileName As String)
	Function CanCheckOut(ByVal FileName As String) As Boolean
	Function Open2007(ByVal FileName As String, Optional ByVal ReadOnly As Office.MsoTriState, Optional ByVal Untitled As Office.MsoTriState, Optional ByVal WithWindow As Office.MsoTriState, Optional ByVal OpenAndRepair As Office.MsoTriState) As Presentation
End Class

Class PresEvents
End Class

Class Presentation
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get SlideMaster() As [_Master]
	Property Get TitleMaster() As [_Master]
	Property Get HasTitleMaster() As Office.MsoTriState
	Function AddTitleMaster() As [_Master]
	Sub ApplyTemplate(ByVal FileName As String)
	Property Get TemplateName() As String
	Property Get NotesMaster() As [_Master]
	Property Get HandoutMaster() As [_Master]
	Property Get Slides() As Slides
	Property Get PageSetup() As PageSetup
	Property Get ColorSchemes() As ColorSchemes
	Property Get ExtraColors() As ExtraColors
	Property Get SlideShowSettings() As SlideShowSettings
	Property Get Fonts() As Fonts
	Property Get Windows() As DocumentWindows
	Property Get Tags() As Tags
	Property Get DefaultShape() As Shape
	Property Get BuiltInDocumentProperties() As Object
	Property Get CustomDocumentProperties() As Object
	Property Get VBProject() As VBIDE.VBProject
	Property Get ReadOnly() As Office.MsoTriState
	Property Get FullName() As String
	Property Get Name() As String
	Property Get Path() As String
	Property Get Saved() As Office.MsoTriState
	Property Let Saved(ByVal RHS As Office.MsoTriState)
	Property Get LayoutDirection() As PpDirection
	Property Let LayoutDirection(ByVal RHS As PpDirection)
	Function NewWindow() As DocumentWindow
	Sub FollowHyperlink(ByVal Address As String, Optional ByVal SubAddress As String, Optional ByVal NewWindow As Boolean, Optional ByVal AddHistory As Boolean, Optional ByVal ExtraInfo As String, Optional ByVal Method As Office.MsoExtraInfoMethod, Optional ByVal HeaderInfo As String)
	Sub AddToFavorites()
	Sub Unused()
	Attribute Unused.VB_MemberFlags = "1"
	Property Get PrintOptions() As PrintOptions
	Sub PrintOut(Optional ByVal From As Long, Optional ByVal To As Long, Optional ByVal PrintToFile As String, Optional ByVal Copies As Long, Optional ByVal Collate As Office.MsoTriState)
	Sub Save()
	Sub SaveAs(ByVal FileName As String, Optional ByVal FileFormat As PpSaveAsFileType, Optional ByVal EmbedTrueTypeFonts As Office.MsoTriState)
	Sub SaveCopyAs(ByVal FileName As String, Optional ByVal FileFormat As PpSaveAsFileType, Optional ByVal EmbedTrueTypeFonts As Office.MsoTriState)
	Sub Export(ByVal Path As String, ByVal FilterName As String, Optional ByVal ScaleWidth As Long, Optional ByVal ScaleHeight As Long)
	Sub Close()
	Sub SetUndoText(ByVal Text As String)
	Attribute SetUndoText.VB_MemberFlags = "40"
	Property Get Container() As Object
	Property Get DisplayComments() As Office.MsoTriState
	Property Let DisplayComments(ByVal RHS As Office.MsoTriState)
	Property Get FarEastLineBreakLevel() As PpFarEastLineBreakLevel
	Property Let FarEastLineBreakLevel(ByVal RHS As PpFarEastLineBreakLevel)
	Property Get NoLineBreakBefore() As String
	Property Let NoLineBreakBefore(ByVal RHS As String)
	Property Get NoLineBreakAfter() As String
	Property Let NoLineBreakAfter(ByVal RHS As String)
	Sub UpdateLinks()
	Property Get SlideShowWindow() As SlideShowWindow
	Property Get FarEastLineBreakLanguage() As Office.MsoFarEastLineBreakLanguageID
	Property Let FarEastLineBreakLanguage(ByVal RHS As Office.MsoFarEastLineBreakLanguageID)
	Sub WebPagePreview()
	Attribute WebPagePreview.VB_MemberFlags = "40"
	Property Get DefaultLanguageID() As Office.MsoLanguageID
	Property Let DefaultLanguageID(ByVal RHS As Office.MsoLanguageID)
	Property Get CommandBars() As Office.CommandBars
	Property Get PublishObjects() As PublishObjects
	Attribute PublishObjects.VB_MemberFlags = "40"
	Property Get WebOptions() As WebOptions
	Attribute WebOptions.VB_MemberFlags = "40"
	Property Get HTMLProject() As Office.HTMLProject
	Attribute HTMLProject.VB_MemberFlags = "40"
	Sub ReloadAs(ByVal cp As Office.MsoEncoding)
	Attribute ReloadAs.VB_MemberFlags = "40"
	Sub MakeIntoTemplate(ByVal IsDesignTemplate As Office.MsoTriState)
	Attribute MakeIntoTemplate.VB_MemberFlags = "40"
	Property Get EnvelopeVisible() As Office.MsoTriState
	Property Let EnvelopeVisible(ByVal RHS As Office.MsoTriState)
	Sub sblt(ByVal s As String)
	Attribute sblt.VB_MemberFlags = "40"
	Property Get VBASigned() As Office.MsoTriState
	Property Get SnapToGrid() As Office.MsoTriState
	Property Let SnapToGrid(ByVal RHS As Office.MsoTriState)
	Property Get GridDistance() As Single
	Property Let GridDistance(ByVal RHS As Single)
	Property Get Designs() As Designs
	Sub Merge(ByVal Path As String)
	Attribute Merge.VB_MemberFlags = "40"
	Sub CheckIn(Optional ByVal SaveChanges As Boolean, Optional ByVal Comments As Variant, Optional ByVal MakePublic As Variant)
	Function CanCheckIn() As Boolean
	Property Get Signatures() As Office.SignatureSet
	Property Get RemovePersonalInformation() As Office.MsoTriState
	Property Let RemovePersonalInformation(ByVal RHS As Office.MsoTriState)
	Sub SendForReview(Optional ByVal Recipients As String, Optional ByVal Subject As String, Optional ByVal ShowMessage As Boolean, Optional ByVal IncludeAttachment As Variant)
	Attribute SendForReview.VB_MemberFlags = "40"
	Sub ReplyWithChanges(Optional ByVal ShowMessage As Boolean)
	Attribute ReplyWithChanges.VB_MemberFlags = "40"
	Sub EndReview()
	Attribute EndReview.VB_MemberFlags = "40"
	Property Get HasRevisionInfo() As PpRevisionInfo
	Attribute HasRevisionInfo.VB_MemberFlags = "40"
	Sub AddBaseline(Optional ByVal FileName As String)
	Attribute AddBaseline.VB_MemberFlags = "40"
	Sub RemoveBaseline()
	Attribute RemoveBaseline.VB_MemberFlags = "40"
	Property Get PasswordEncryptionProvider() As String
	Property Get PasswordEncryptionAlgorithm() As String
	Property Get PasswordEncryptionKeyLength() As Long
	Property Get PasswordEncryptionFileProperties() As Boolean
	Sub SetPasswordEncryptionOptions(ByVal PasswordEncryptionProvider As String, ByVal PasswordEncryptionAlgorithm As String, ByVal PasswordEncryptionKeyLength As Long, ByVal PasswordEncryptionFileProperties As Boolean)
	Property Get Password() As String
	Property Let Password(ByVal RHS As String)
	Property Get WritePassword() As String
	Property Let WritePassword(ByVal RHS As String)
	Property Get Permission() As Office.Permission
	Property Get SharedWorkspace() As Office.SharedWorkspace
	Property Get Sync() As Office.Sync
	Sub SendFaxOverInternet(Optional ByVal Recipients As String, Optional ByVal Subject As String, Optional ByVal ShowMessage As Boolean)
	Property Get DocumentLibraryVersions() As Office.DocumentLibraryVersions
	Property Get ContentTypeProperties() As Office.MetaProperties
	Property Get SectionCount() As Long
	Attribute SectionCount.VB_MemberFlags = "40"
	Property Get HasSections() As Boolean
	Attribute HasSections.VB_MemberFlags = "40"
	Sub NewSectionAfter(ByVal Index As Long, ByVal AfterSlide As Boolean, ByVal sectionTitle As String, ByRef newSectionIndex As Long)
	Attribute NewSectionAfter.VB_MemberFlags = "40"
	Sub DeleteSection(ByVal Index As Long)
	Attribute DeleteSection.VB_MemberFlags = "40"
	Sub DisableSections()
	Attribute DisableSections.VB_MemberFlags = "40"
	Function sectionTitle(ByVal Index As Long) As String
	Attribute sectionTitle.VB_MemberFlags = "40"
	Sub RemoveDocumentInformation(ByVal Type As PpRemoveDocInfoType)
	Sub CheckInWithVersion(Optional ByVal SaveChanges As Boolean, Optional ByVal Comments As Variant, Optional ByVal MakePublic As Variant, Optional ByVal VersionType As Variant)
	Sub ExportAsFixedFormat(ByVal Path As String, ByVal FixedFormatType As PpFixedFormatType, Optional ByVal Intent As PpFixedFormatIntent, Optional ByVal FrameSlides As Office.MsoTriState, Optional ByVal HandoutOrder As PpPrintHandoutOrder, Optional ByVal OutputType As PpPrintOutputType, Optional ByVal PrintHiddenSlides As Office.MsoTriState, Optional ByVal PrintRange As PrintRange, Optional ByVal RangeType As PpPrintRangeType, Optional ByVal SlideShowName As String, Optional ByVal IncludeDocProperties As Boolean, Optional ByVal KeepIRMSettings As Boolean, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal ExternalExporter As Variant)
	Property Get ServerPolicy() As Office.ServerPolicy
	Function GetWorkflowTasks() As Office.WorkflowTasks
	Function GetWorkflowTemplates() As Office.WorkflowTemplates
	Sub LockServerFile()
	Property Get DocumentInspectors() As Office.DocumentInspectors
	Property Get HasVBProject() As Boolean
	Property Get CustomXMLParts() As Office.CustomXMLParts
	Property Get Final() As Boolean
	Property Let Final(ByVal RHS As Boolean)
	Sub ApplyTheme(ByVal themeName As String)
	Property Get CustomerData() As CustomerData
	Property Get Research() As Research
	Sub PublishSlides(ByVal SlideLibraryUrl As String, Optional ByVal Overwrite As Boolean, Optional ByVal UseSlideOrder As Boolean)
	Attribute PublishSlides.VB_MemberFlags = "40"
	Property Get EncryptionProvider() As String
	Property Let EncryptionProvider(ByVal RHS As String)
	Sub Convert()
	Attribute Convert.VB_MemberFlags = "40"
	Property Get SectionProperties() As SectionProperties
	Property Get Coauthoring() As Coauthoring
	Sub MergeWithBaseline(ByVal withPresentation As String, ByVal baselinePresentation As String)
	Attribute MergeWithBaseline.VB_MemberFlags = "40"
	Property Get InMergeMode() As Boolean
	Attribute InMergeMode.VB_MemberFlags = "40"
	Sub AcceptAll()
	Attribute AcceptAll.VB_MemberFlags = "40"
	Sub RejectAll()
	Attribute RejectAll.VB_MemberFlags = "40"
	Sub EnsureAllMediaUpgraded()
	Property Get Broadcast() As Broadcast
	Property Get HasNotesMaster() As Boolean
	Property Get HasHandoutMaster() As Boolean
	Sub Convert2(ByVal FileName As String)
	Property Get CreateVideoStatus() As PpMediaTaskStatus
	Sub CreateVideo(ByVal FileName As String, Optional ByVal UseTimingsAndNarrations As Boolean, Optional ByVal DefaultSlideDuration As Long, Optional ByVal VertResolution As Long, Optional ByVal FramesPerSecond As Long, Optional ByVal Quality As Long)
	Sub ApplyTemplate2(ByVal FileName As String, ByVal VariantGUID As String)
	Property Get ChartDataPointTrack() As Boolean
	Property Let ChartDataPointTrack(ByVal RHS As Boolean)
	Sub ExportAsFixedFormat2(ByVal Path As String, ByVal FixedFormatType As PpFixedFormatType, Optional ByVal Intent As PpFixedFormatIntent, Optional ByVal FrameSlides As Office.MsoTriState, Optional ByVal HandoutOrder As PpPrintHandoutOrder, Optional ByVal OutputType As PpPrintOutputType, Optional ByVal PrintHiddenSlides As Office.MsoTriState, Optional ByVal PrintRange As PrintRange, Optional ByVal RangeType As PpPrintRangeType, Optional ByVal SlideShowName As String, Optional ByVal IncludeDocProperties As Boolean, Optional ByVal KeepIRMSettings As Boolean, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal IncludeMarkup As Boolean, Optional ByVal ExternalExporter As Variant)
	Property Get Guides() As Guides
	Property Get WorkIdentity() As String
	Property Let WorkIdentity(ByVal RHS As String)
	Property Get AutoSaveOn() As Boolean
	Property Let AutoSaveOn(ByVal RHS As Boolean)
	Sub SaveCopyAs2(ByVal FileName As String, Optional ByVal FileFormat As PpSaveAsFileType, Optional ByVal EmbedTrueTypeFonts As Office.MsoTriState, Optional ByVal ReadOnlyRecommended As Office.MsoTriState)
	Property Get ReadOnlyRecommended() As Boolean
	Property Get SensitivityLabel() As Office.ISensitivityLabel
	Property Get IsFullyDownloaded() As Boolean
	Sub ExportAsFixedFormat3(ByVal Path As String, ByVal FixedFormatType As PpFixedFormatType, Optional ByVal Intent As PpFixedFormatIntent, Optional ByVal FrameSlides As Office.MsoTriState, Optional ByVal HandoutOrder As PpPrintHandoutOrder, Optional ByVal OutputType As PpPrintOutputType, Optional ByVal PrintHiddenSlides As Office.MsoTriState, Optional ByVal PrintRange As PrintRange, Optional ByVal RangeType As PpPrintRangeType, Optional ByVal SlideShowName As String, Optional ByVal IncludeDocProperties As Boolean, Optional ByVal KeepIRMSettings As Boolean, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal IncludeMarkup As Boolean, Optional ByVal Bookmarks As Boolean, Optional ByVal DocumentMarkup As Boolean, Optional ByVal PromotedHyperlinkShape As Boolean, Optional ByVal ExternalExporter As Variant)
End Class

Class Hyperlinks
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Hyperlink
	Attribute Item.VB_UserMemId = 0
End Class

Class Hyperlink
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Type() As Office.MsoHyperlinkType
	Property Get Address() As String
	Property Let Address(ByVal RHS As String)
	Property Get SubAddress() As String
	Property Let SubAddress(ByVal RHS As String)
	Sub AddToFavorites()
	Property Get EmailSubject() As String
	Property Let EmailSubject(ByVal RHS As String)
	Property Get ScreenTip() As String
	Property Let ScreenTip(ByVal RHS As String)
	Property Get TextToDisplay() As String
	Property Let TextToDisplay(ByVal RHS As String)
	Property Get ShowAndReturn() As Office.MsoTriState
	Property Let ShowAndReturn(ByVal RHS As Office.MsoTriState)
	Sub Follow()
	Sub CreateNewDocument(ByVal FileName As String, ByVal EditNow As Office.MsoTriState, ByVal Overwrite As Office.MsoTriState)
	Sub Delete()
End Class

Class PageSetup
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get FirstSlideNumber() As Long
	Property Let FirstSlideNumber(ByVal RHS As Long)
	Property Get SlideHeight() As Single
	Property Let SlideHeight(ByVal RHS As Single)
	Property Get SlideWidth() As Single
	Property Let SlideWidth(ByVal RHS As Single)
	Property Get SlideSize() As PpSlideSizeType
	Property Let SlideSize(ByVal RHS As PpSlideSizeType)
	Property Get NotesOrientation() As Office.MsoOrientation
	Property Let NotesOrientation(ByVal RHS As Office.MsoOrientation)
	Property Get SlideOrientation() As Office.MsoOrientation
	Property Let SlideOrientation(ByVal RHS As Office.MsoOrientation)
End Class

Class Fonts
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Variant) As Font
	Attribute Item.VB_UserMemId = 0
	Sub Replace(ByVal Original As String, ByVal Replacement As String)
End Class

Class ExtraColors
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Office.MsoRGBType
	Attribute Item.VB_UserMemId = 0
	Sub Add(ByVal Type As Office.MsoRGBType)
	Sub Clear()
End Class

Class Slides
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Variant) As Slide
	Attribute Item.VB_UserMemId = 0
	Function FindBySlideID(ByVal SlideID As Long) As Slide
	Function Add(ByVal Index As Long, ByVal Layout As PpSlideLayout) As Slide
	Attribute Add.VB_MemberFlags = "40"
	Function InsertFromFile(ByVal FileName As String, ByVal Index As Long, Optional ByVal SlideStart As Long, Optional ByVal SlideEnd As Long) As Long
	Function Range(Optional ByVal Index As Variant) As SlideRange
	Function Paste(Optional ByVal Index As Long) As SlideRange
	Function AddSlide(ByVal Index As Long, ByVal pCustomLayout As CustomLayout) As Slide
End Class

Alias [_Slide] As Slide

Class SlideRange
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Shapes() As Shapes
	Property Get HeadersFooters() As HeadersFooters
	Property Get SlideShowTransition() As SlideShowTransition
	Property Get ColorScheme() As ColorScheme
	Property Let ColorScheme(ByVal RHS As ColorScheme)
	Property Get Background() As ShapeRange
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get SlideID() As Long
	Property Get PrintSteps() As Long
	Sub Select()
	Sub Cut()
	Sub Copy()
	Property Get Layout() As PpSlideLayout
	Property Let Layout(ByVal RHS As PpSlideLayout)
	Function Duplicate() As SlideRange
	Sub Delete()
	Property Get Tags() As Tags
	Property Get SlideIndex() As Long
	Property Get SlideNumber() As Long
	Property Get DisplayMasterShapes() As Office.MsoTriState
	Property Let DisplayMasterShapes(ByVal RHS As Office.MsoTriState)
	Property Get FollowMasterBackground() As Office.MsoTriState
	Property Let FollowMasterBackground(ByVal RHS As Office.MsoTriState)
	Property Get NotesPage() As SlideRange
	Property Get Master() As [_Master]
	Property Get Hyperlinks() As Hyperlinks
	Sub Export(ByVal FileName As String, ByVal FilterName As String, Optional ByVal ScaleWidth As Long, Optional ByVal ScaleHeight As Long)
	Function Item(ByVal Index As Variant) As Slide
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Scripts() As Office.Scripts
	Attribute Scripts.VB_MemberFlags = "40"
	Property Get Comments() As Comments
	Property Get Design() As Design
	Property Let Design(ByVal RHS As Design)
	Sub MoveTo(ByVal toPos As Long)
	Property Get TimeLine() As TimeLine
	Sub ApplyTemplate(ByVal FileName As String)
	Property Get SectionNumber() As Long
	Attribute SectionNumber.VB_MemberFlags = "40"
	Property Get CustomLayout() As CustomLayout
	Property Let CustomLayout(ByVal RHS As CustomLayout)
	Sub ApplyTheme(ByVal themeName As String)
	Property Get ThemeColorScheme() As Office.ThemeColorScheme
	Sub ApplyThemeColorScheme(ByVal themeColorSchemeName As String)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get CustomerData() As CustomerData
	Sub PublishSlides(ByVal SlideLibraryUrl As String, Optional ByVal Overwrite As Boolean, Optional ByVal UseSlideOrder As Boolean)
	Attribute PublishSlides.VB_MemberFlags = "40"
	Sub MoveToSectionStart(ByVal toSection As Long)
	Property Get sectionIndex() As Long
	Property Get HasNotesPage() As Office.MsoTriState
	Sub ApplyTemplate2(ByVal FileName As String, ByVal VariantGUID As String)
End Class

Alias [_Master] As Master

Class SldEvents
End Class

Class Slide
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Shapes() As Shapes
	Property Get HeadersFooters() As HeadersFooters
	Property Get SlideShowTransition() As SlideShowTransition
	Property Get ColorScheme() As ColorScheme
	Property Let ColorScheme(ByVal RHS As ColorScheme)
	Property Get Background() As ShapeRange
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get SlideID() As Long
	Property Get PrintSteps() As Long
	Sub Select()
	Sub Cut()
	Sub Copy()
	Property Get Layout() As PpSlideLayout
	Property Let Layout(ByVal RHS As PpSlideLayout)
	Function Duplicate() As SlideRange
	Sub Delete()
	Property Get Tags() As Tags
	Property Get SlideIndex() As Long
	Property Get SlideNumber() As Long
	Property Get DisplayMasterShapes() As Office.MsoTriState
	Property Let DisplayMasterShapes(ByVal RHS As Office.MsoTriState)
	Property Get FollowMasterBackground() As Office.MsoTriState
	Property Let FollowMasterBackground(ByVal RHS As Office.MsoTriState)
	Property Get NotesPage() As SlideRange
	Property Get Master() As [_Master]
	Property Get Hyperlinks() As Hyperlinks
	Sub Export(ByVal FileName As String, ByVal FilterName As String, Optional ByVal ScaleWidth As Long, Optional ByVal ScaleHeight As Long)
	Property Get Scripts() As Office.Scripts
	Attribute Scripts.VB_MemberFlags = "40"
	Property Get Comments() As Comments
	Property Get Design() As Design
	Property Let Design(ByVal RHS As Design)
	Sub MoveTo(ByVal toPos As Long)
	Property Get TimeLine() As TimeLine
	Sub ApplyTemplate(ByVal FileName As String)
	Property Get SectionNumber() As Long
	Attribute SectionNumber.VB_MemberFlags = "40"
	Property Get CustomLayout() As CustomLayout
	Property Let CustomLayout(ByVal RHS As CustomLayout)
	Sub ApplyTheme(ByVal themeName As String)
	Property Get ThemeColorScheme() As Office.ThemeColorScheme
	Sub ApplyThemeColorScheme(ByVal themeColorSchemeName As String)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get CustomerData() As CustomerData
	Sub PublishSlides(ByVal SlideLibraryUrl As String, Optional ByVal Overwrite As Boolean, Optional ByVal UseSlideOrder As Boolean)
	Attribute PublishSlides.VB_MemberFlags = "40"
	Sub MoveToSectionStart(ByVal toSection As Long)
	Property Get sectionIndex() As Long
	Property Get HasNotesPage() As Office.MsoTriState
	Sub ApplyTemplate2(ByVal FileName As String, ByVal VariantGUID As String)
End Class

Class ColorSchemes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As ColorScheme
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal Scheme As ColorScheme) As ColorScheme
End Class

Class ColorScheme
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Colors(ByVal SchemeColor As PpColorSchemeIndex) As RGBColor
	Attribute Colors.VB_UserMemId = 0
	Sub Delete()
End Class

Class RGBColor
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get RGB() As Office.MsoRGBType
	Property Let RGB(ByVal RHS As Office.MsoRGBType)
	Attribute RGB.VB_UserMemId = 0
End Class

Class SlideShowTransition
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get AdvanceOnClick() As Office.MsoTriState
	Property Let AdvanceOnClick(ByVal RHS As Office.MsoTriState)
	Property Get AdvanceOnTime() As Office.MsoTriState
	Property Let AdvanceOnTime(ByVal RHS As Office.MsoTriState)
	Property Get AdvanceTime() As Single
	Property Let AdvanceTime(ByVal RHS As Single)
	Property Get EntryEffect() As PpEntryEffect
	Property Let EntryEffect(ByVal RHS As PpEntryEffect)
	Property Get Hidden() As Office.MsoTriState
	Property Let Hidden(ByVal RHS As Office.MsoTriState)
	Property Get LoopSoundUntilNext() As Office.MsoTriState
	Property Let LoopSoundUntilNext(ByVal RHS As Office.MsoTriState)
	Property Get SoundEffect() As SoundEffect
	Property Get Speed() As PpTransitionSpeed
	Property Let Speed(ByVal RHS As PpTransitionSpeed)
	Property Get Duration() As Single
	Property Let Duration(ByVal RHS As Single)
End Class

Class SoundEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Type() As PpSoundEffectType
	Property Let Type(ByVal RHS As PpSoundEffectType)
	Sub ImportFromFile(ByVal FileName As String)
	Sub Play()
End Class

Class SoundFormat
	Attribute Lib_Closed = True
	Sub Play()
	Sub Import(ByVal FileName As String)
	Function Export(ByVal FileName As String) As PpSoundFormatType
	Property Get Type() As PpSoundFormatType
	Property Get SourceFullName() As String
End Class

Class HeadersFooters
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get DateAndTime() As HeaderFooter
	Property Get SlideNumber() As HeaderFooter
	Property Get Header() As HeaderFooter
	Property Get Footer() As HeaderFooter
	Property Get DisplayOnTitleSlide() As Office.MsoTriState
	Property Let DisplayOnTitleSlide(ByVal RHS As Office.MsoTriState)
	Sub Clear()
End Class

Class Shapes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function AddCallout(ByVal Type As Office.MsoCalloutType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddConnector(ByVal Type As Office.MsoConnectorType, ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddCurve(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddLabel(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddPicture(ByVal FileName As String, ByVal LinkToFile As Office.MsoTriState, ByVal SaveWithDocument As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddPolyline(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddShape(ByVal Type As Office.MsoAutoShapeType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddTextEffect(ByVal PresetTextEffect As Office.MsoPresetTextEffect, ByVal Text As String, ByVal FontName As String, ByVal FontSize As Single, ByVal FontBold As Office.MsoTriState, ByVal FontItalic As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single) As Shape
	Function AddTextbox(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function BuildFreeform(ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single) As FreeformBuilder
	Sub SelectAll()
	Function Range(Optional ByVal Index As Variant) As ShapeRange
	Property Get HasTitle() As Office.MsoTriState
	Function AddTitle() As Shape
	Property Get Title() As Shape
	Property Get Placeholders() As Placeholders
	Function AddOLEObject(Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single, Optional ByVal ClassName As String, Optional ByVal FileName As String, Optional ByVal DisplayAsIcon As Office.MsoTriState, Optional ByVal IconFileName As String, Optional ByVal IconIndex As Long, Optional ByVal IconLabel As String, Optional ByVal Link As Office.MsoTriState) As Shape
	Function AddComment(Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Attribute AddComment.VB_MemberFlags = "40"
	Function AddPlaceholder(ByVal Type As PpPlaceholderType, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddMediaObject(ByVal FileName As String, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Attribute AddMediaObject.VB_MemberFlags = "40"
	Function Paste() As ShapeRange
	Function AddTable(ByVal NumRows As Long, ByVal NumColumns As Long, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function PasteSpecial(Optional ByVal DataType As PpPasteDataType, Optional ByVal DisplayAsIcon As Office.MsoTriState, Optional ByVal IconFileName As String, Optional ByVal IconIndex As Long, Optional ByVal IconLabel As String, Optional ByVal Link As Office.MsoTriState) As ShapeRange
	Function AddDiagram(ByVal Type As Office.MsoDiagramType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Attribute AddDiagram.VB_MemberFlags = "40"
	Function AddCanvas(ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Attribute AddCanvas.VB_MemberFlags = "40"
	Function AddChart(Optional ByVal Type As Office.XlChartType, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Attribute AddChart.VB_MemberFlags = "40"
	Function AddMediaObject2(ByVal FileName As String, Optional ByVal LinkToFile As Office.MsoTriState, Optional ByVal SaveWithDocument As Office.MsoTriState, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddMediaObjectFromEmbedTag(ByVal EmbedTag As String, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddSmartArt(ByVal Layout As Office.SmartArtLayout, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddChart2(Optional ByVal Style As Long, Optional ByVal Type As Office.XlChartType, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single, Optional ByVal NewLayout As Boolean) As Shape
	Function AddPicture2(ByVal FileName As String, ByVal LinkToFile As Office.MsoTriState, ByVal SaveWithDocument As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single, Optional ByVal compress As Office.MsoPictureCompress) As Shape
	Function AddInkShapeFromXML(ByVal InkXML As String, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function Add3DModel(ByVal FileName As String, ByVal LinkToFile As Office.MsoTriState, ByVal SaveWithDocument As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
End Class

Class Placeholders
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Shape
	Attribute Item.VB_UserMemId = 0
	Function FindByName(ByVal Index As Variant) As Shape
End Class

Class PlaceholderFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Type() As PpPlaceholderType
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get ContainedType() As Office.MsoShapeType
	Property Get Position() As Long
End Class

Class FreeformBuilder
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub AddNodes(ByVal SegmentType As Office.MsoSegmentType, ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single, Optional ByVal X2 As Single, Optional ByVal Y2 As Single, Optional ByVal X3 As Single, Optional ByVal Y3 As Single)
	Function ConvertToShape() As Shape
End Class

Class Shape
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Apply()
	Sub Delete()
	Sub Flip(ByVal FlipCmd As Office.MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Sub PickUp()
	Sub RerouteConnections()
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal fScale As Office.MsoScaleFrom)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal fScale As Office.MsoScaleFrom)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As Office.MsoZOrderCmd)
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
	Property Get BlackWhiteMode() As Office.MsoBlackWhiteMode
	Property Let BlackWhiteMode(ByVal RHS As Office.MsoBlackWhiteMode)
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
	Property Get TextFrame() As TextFrame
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
	Property Get OLEFormat() As OLEFormat
	Property Get LinkFormat() As LinkFormat
	Property Get PlaceholderFormat() As PlaceholderFormat
	Property Get AnimationSettings() As AnimationSettings
	Property Get ActionSettings() As ActionSettings
	Property Get Tags() As Tags
	Sub Cut()
	Sub Copy()
	Sub Select(Optional ByVal Replace As Office.MsoTriState)
	Function Duplicate() As ShapeRange
	Property Get MediaType() As PpMediaType
	Property Get HasTextFrame() As Office.MsoTriState
	Property Get SoundFormat() As SoundFormat
	Attribute SoundFormat.VB_MemberFlags = "40"
	Property Get Script() As Office.Script
	Attribute Script.VB_MemberFlags = "40"
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get HasTable() As Office.MsoTriState
	Property Get Table() As Table
	Sub Export(ByVal PathName As String, ByVal Filter As PpShapeFormat, Optional ByVal ScaleWidth As Long, Optional ByVal ScaleHeight As Long, Optional ByVal ExportMode As PpExportMode)
	Attribute Export.VB_MemberFlags = "40"
	Property Get HasDiagram() As Office.MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Diagram() As Diagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As Office.MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get Child() As Office.MsoTriState
	Property Get ParentGroup() As Shape
	Property Get CanvasItems() As CanvasShapes
	Attribute CanvasItems.VB_MemberFlags = "40"
	Property Get Id() As Long
	Sub CanvasCropLeft(ByVal Increment As Single)
	Attribute CanvasCropLeft.VB_MemberFlags = "40"
	Sub CanvasCropTop(ByVal Increment As Single)
	Attribute CanvasCropTop.VB_MemberFlags = "40"
	Sub CanvasCropRight(ByVal Increment As Single)
	Attribute CanvasCropRight.VB_MemberFlags = "40"
	Sub CanvasCropBottom(ByVal Increment As Single)
	Attribute CanvasCropBottom.VB_MemberFlags = "40"
	Property Let RTF(ByVal RHS As String)
	Attribute RTF.VB_MemberFlags = "40"
	Property Get CustomerData() As CustomerData
	Property Get TextFrame2() As TextFrame2
	Property Get HasChart() As Office.MsoTriState
	Property Get ShapeStyle() As Office.MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As Office.MsoShapeStyleIndex)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get SoftEdge() As Office.SoftEdgeFormat
	Property Get Glow() As Office.GlowFormat
	Property Get Reflection() As Office.ReflectionFormat
	Property Get Chart() As Chart
	Property Get HasSmartArt() As Office.MsoTriState
	Property Get SmartArt() As Office.SmartArt
	Sub ConvertTextToSmartArt(ByVal Layout As Office.SmartArtLayout)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get MediaFormat() As MediaFormat
	Sub PickupAnimation()
	Sub ApplyAnimation()
	Sub UpgradeMedia()
	Property Get IsNarration() As Office.MsoTriState
	Property Let IsNarration(ByVal RHS As Office.MsoTriState)
	Property Get InkXML() As String
	Property Get HasInkXML() As Office.MsoTriState
	Property Get HasSectionZoom() As Office.MsoTriState
	Property Get GraphicStyle() As Office.MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As Office.MsoGraphicStyleIndex)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As Office.MsoTriState
	Property Let Decorative(ByVal RHS As Office.MsoTriState)
	Function ConvertInkToText() As String
	Property Get Locked() As Office.MsoTriState
	Property Let Locked(ByVal RHS As Office.MsoTriState)
End Class

Class ShapeRange
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Apply()
	Sub Delete()
	Sub Flip(ByVal FlipCmd As Office.MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Sub PickUp()
	Sub RerouteConnections()
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal fScale As Office.MsoScaleFrom)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal fScale As Office.MsoScaleFrom)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As Office.MsoZOrderCmd)
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
	Property Get BlackWhiteMode() As Office.MsoBlackWhiteMode
	Property Let BlackWhiteMode(ByVal RHS As Office.MsoBlackWhiteMode)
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
	Property Get TextFrame() As TextFrame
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
	Property Get OLEFormat() As OLEFormat
	Property Get LinkFormat() As LinkFormat
	Property Get PlaceholderFormat() As PlaceholderFormat
	Property Get AnimationSettings() As AnimationSettings
	Property Get ActionSettings() As ActionSettings
	Property Get Tags() As Tags
	Sub Cut()
	Sub Copy()
	Sub Select(Optional ByVal Replace As Office.MsoTriState)
	Function Duplicate() As ShapeRange
	Property Get MediaType() As PpMediaType
	Property Get HasTextFrame() As Office.MsoTriState
	Property Get SoundFormat() As SoundFormat
	Attribute SoundFormat.VB_MemberFlags = "40"
	Function Item(ByVal Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Function Group() As Shape
	Function Regroup() As Shape
	Sub Align(ByVal AlignCmd As Office.MsoAlignCmd, ByVal RelativeTo As Office.MsoTriState)
	Sub Distribute(ByVal DistributeCmd As Office.MsoDistributeCmd, ByVal RelativeTo As Office.MsoTriState)
	Sub GetPolygonalRepresentation(ByVal maxPointsInBuffer As Any, ByRef pPoints As Single, ByRef numPointsInPolygon As Any, ByRef IsOpen As Office.MsoTriState)
	Attribute GetPolygonalRepresentation.VB_MemberFlags = "1"
	Property Get Script() As Office.Script
	Attribute Script.VB_MemberFlags = "40"
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get HasTable() As Office.MsoTriState
	Property Get Table() As Table
	Sub Export(ByVal PathName As String, ByVal Filter As PpShapeFormat, Optional ByVal ScaleWidth As Long, Optional ByVal ScaleHeight As Long, Optional ByVal ExportMode As PpExportMode)
	Attribute Export.VB_MemberFlags = "40"
	Property Get HasDiagram() As Office.MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Diagram() As Diagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As Office.MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get Child() As Office.MsoTriState
	Property Get ParentGroup() As Shape
	Property Get CanvasItems() As CanvasShapes
	Attribute CanvasItems.VB_MemberFlags = "40"
	Property Get Id() As Long
	Sub CanvasCropLeft(ByVal Increment As Single)
	Attribute CanvasCropLeft.VB_MemberFlags = "40"
	Sub CanvasCropTop(ByVal Increment As Single)
	Attribute CanvasCropTop.VB_MemberFlags = "40"
	Sub CanvasCropRight(ByVal Increment As Single)
	Attribute CanvasCropRight.VB_MemberFlags = "40"
	Sub CanvasCropBottom(ByVal Increment As Single)
	Attribute CanvasCropBottom.VB_MemberFlags = "40"
	Property Let RTF(ByVal RHS As String)
	Attribute RTF.VB_MemberFlags = "40"
	Property Get CustomerData() As CustomerData
	Property Get TextFrame2() As TextFrame2
	Property Get HasChart() As Office.MsoTriState
	Property Get ShapeStyle() As Office.MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As Office.MsoShapeStyleIndex)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get SoftEdge() As Office.SoftEdgeFormat
	Property Get Glow() As Office.GlowFormat
	Property Get Reflection() As Office.ReflectionFormat
	Property Get Chart() As Chart
	Property Get HasSmartArt() As Office.MsoTriState
	Property Get SmartArt() As Office.SmartArt
	Sub ConvertTextToSmartArt(ByVal Layout As Office.SmartArtLayout)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get MediaFormat() As MediaFormat
	Sub PickupAnimation()
	Sub ApplyAnimation()
	Sub UpgradeMedia()
	Sub MergeShapes(ByVal MergeCmd As Office.MsoMergeCmd, Optional ByVal PrimaryShape As Shape)
	Property Get IsNarration() As Office.MsoTriState
	Property Let IsNarration(ByVal RHS As Office.MsoTriState)
	Property Get InkXML() As String
	Property Get HasInkXML() As Office.MsoTriState
	Property Get HasSectionZoom() As Office.MsoTriState
	Property Get GraphicStyle() As Office.MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As Office.MsoGraphicStyleIndex)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As Office.MsoTriState
	Property Let Decorative(ByVal RHS As Office.MsoTriState)
	Function ConvertInkToText() As String
	Property Get Locked() As Office.MsoTriState
	Property Let Locked(ByVal RHS As Office.MsoTriState)
End Class

Class GroupShapes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function Range(ByVal Index As Variant) As ShapeRange
End Class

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

Class FillFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Background()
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

Class ConnectorFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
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

Class TextFrame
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
	Property Get HasText() As Office.MsoTriState
	Property Get TextRange() As TextRange
	Property Get Ruler() As Ruler
	Property Get HorizontalAnchor() As Office.MsoHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As Office.MsoHorizontalAnchor)
	Property Get VerticalAnchor() As Office.MsoVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As Office.MsoVerticalAnchor)
	Property Get AutoSize() As PpAutoSize
	Property Let AutoSize(ByVal RHS As PpAutoSize)
	Property Get WordWrap() As Office.MsoTriState
	Property Let WordWrap(ByVal RHS As Office.MsoTriState)
	Sub DeleteText()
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

Class ShapeNode
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get EditingType() As Office.MsoEditingType
	Property Get Points() As Variant
	Property Get SegmentType() As Office.MsoSegmentType
End Class

Class OLEFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ObjectVerbs() As ObjectVerbs
	Property Get Object() As Object
	Property Get ProgID() As String
	Property Get FollowColors() As PpFollowColors
	Property Let FollowColors(ByVal RHS As PpFollowColors)
	Sub DoVerb(Optional ByVal Index As Long)
	Sub Activate()
End Class

Class LinkFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get SourceFullName() As String
	Property Let SourceFullName(ByVal RHS As String)
	Property Get AutoUpdate() As PpUpdateOption
	Property Let AutoUpdate(ByVal RHS As PpUpdateOption)
	Sub Update()
	Sub BreakLink()
End Class

Class ObjectVerbs
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As String
	Attribute Item.VB_UserMemId = 0
End Class

Class AnimationSettings
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get DimColor() As ColorFormat
	Property Get SoundEffect() As SoundEffect
	Property Get EntryEffect() As PpEntryEffect
	Property Let EntryEffect(ByVal RHS As PpEntryEffect)
	Property Get AfterEffect() As PpAfterEffect
	Property Let AfterEffect(ByVal RHS As PpAfterEffect)
	Property Get AnimationOrder() As Long
	Property Let AnimationOrder(ByVal RHS As Long)
	Property Get AdvanceMode() As PpAdvanceMode
	Property Let AdvanceMode(ByVal RHS As PpAdvanceMode)
	Property Get AdvanceTime() As Single
	Property Let AdvanceTime(ByVal RHS As Single)
	Property Get PlaySettings() As PlaySettings
	Property Get TextLevelEffect() As PpTextLevelEffect
	Property Let TextLevelEffect(ByVal RHS As PpTextLevelEffect)
	Property Get TextUnitEffect() As PpTextUnitEffect
	Property Let TextUnitEffect(ByVal RHS As PpTextUnitEffect)
	Property Get Animate() As Office.MsoTriState
	Property Let Animate(ByVal RHS As Office.MsoTriState)
	Property Get AnimateBackground() As Office.MsoTriState
	Property Let AnimateBackground(ByVal RHS As Office.MsoTriState)
	Property Get AnimateTextInReverse() As Office.MsoTriState
	Property Let AnimateTextInReverse(ByVal RHS As Office.MsoTriState)
	Property Get ChartUnitEffect() As PpChartUnitEffect
	Property Let ChartUnitEffect(ByVal RHS As PpChartUnitEffect)
End Class

Class ActionSettings
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As PpMouseActivation) As ActionSetting
	Attribute Item.VB_UserMemId = 0
End Class

Class ActionSetting
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Action() As PpActionType
	Property Let Action(ByVal RHS As PpActionType)
	Property Get ActionVerb() As String
	Property Let ActionVerb(ByVal RHS As String)
	Property Get AnimateAction() As Office.MsoTriState
	Property Let AnimateAction(ByVal RHS As Office.MsoTriState)
	Property Get Run() As String
	Property Let Run(ByVal RHS As String)
	Property Get SlideShowName() As String
	Property Let SlideShowName(ByVal RHS As String)
	Property Get Hyperlink() As Hyperlink
	Property Get SoundEffect() As SoundEffect
	Property Get ShowAndReturn() As Office.MsoTriState
	Property Let ShowAndReturn(ByVal RHS As Office.MsoTriState)
End Class

Class PlaySettings
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ActionVerb() As String
	Property Let ActionVerb(ByVal RHS As String)
	Property Get HideWhileNotPlaying() As Office.MsoTriState
	Property Let HideWhileNotPlaying(ByVal RHS As Office.MsoTriState)
	Property Get LoopUntilStopped() As Office.MsoTriState
	Property Let LoopUntilStopped(ByVal RHS As Office.MsoTriState)
	Property Get PlayOnEntry() As Office.MsoTriState
	Property Let PlayOnEntry(ByVal RHS As Office.MsoTriState)
	Property Get RewindMovie() As Office.MsoTriState
	Property Let RewindMovie(ByVal RHS As Office.MsoTriState)
	Property Get PauseAnimation() As Office.MsoTriState
	Property Let PauseAnimation(ByVal RHS As Office.MsoTriState)
	Property Get StopAfterSlides() As Long
	Property Let StopAfterSlides(ByVal RHS As Long)
End Class

Class TextRange
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ActionSettings() As ActionSettings
	Property Get Start() As Long
	Property Get Length() As Long
	Property Get BoundLeft() As Single
	Property Get BoundTop() As Single
	Property Get BoundWidth() As Single
	Property Get BoundHeight() As Single
	Function Paragraphs(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange
	Function Sentences(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange
	Function Words(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange
	Function Characters(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange
	Function Lines(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange
	Function Runs(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange
	Function TrimText() As TextRange
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Attribute Text.VB_UserMemId = 0
	Function InsertAfter(Optional ByVal NewText As String) As TextRange
	Function InsertBefore(Optional ByVal NewText As String) As TextRange
	Function InsertDateTime(ByVal DateTimeFormat As PpDateTimeFormat, Optional ByVal InsertAsField As Office.MsoTriState) As TextRange
	Function InsertSlideNumber() As TextRange
	Function InsertSymbol(ByVal FontName As String, ByVal CharNumber As Long, Optional ByVal Unicode As Office.MsoTriState) As TextRange
	Property Get Font() As Font
	Property Get ParagraphFormat() As ParagraphFormat
	Property Get IndentLevel() As Long
	Property Let IndentLevel(ByVal RHS As Long)
	Sub Select()
	Sub Cut()
	Sub Copy()
	Sub Delete()
	Function Paste() As TextRange
	Sub ChangeCase(ByVal Type As PpChangeCase)
	Sub AddPeriods()
	Sub RemovePeriods()
	Function Find(ByVal FindWhat As String, Optional ByVal After As Long, Optional ByVal MatchCase As Office.MsoTriState, Optional ByVal WholeWords As Office.MsoTriState) As TextRange
	Function Replace(ByVal FindWhat As String, ByVal ReplaceWhat As String, Optional ByVal After As Long, Optional ByVal MatchCase As Office.MsoTriState, Optional ByVal WholeWords As Office.MsoTriState) As TextRange
	Sub RotatedBounds(ByRef X1 As Single, ByRef Y1 As Single, ByRef X2 As Single, ByRef Y2 As Single, ByRef X3 As Single, ByRef Y3 As Single, ByRef x4 As Single, ByRef y4 As Single)
	Property Get LanguageID() As Office.MsoLanguageID
	Property Let LanguageID(ByVal RHS As Office.MsoLanguageID)
	Sub RtlRun()
	Sub LtrRun()
	Function PasteSpecial(Optional ByVal DataType As PpPasteDataType, Optional ByVal DisplayAsIcon As Office.MsoTriState, Optional ByVal IconFileName As String, Optional ByVal IconIndex As Long, Optional ByVal IconLabel As String, Optional ByVal Link As Office.MsoTriState) As TextRange
End Class

Class Ruler
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get TabStops() As TabStops
	Property Get Levels() As RulerLevels
End Class

Class RulerLevels
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As RulerLevel
	Attribute Item.VB_UserMemId = 0
End Class

Class RulerLevel
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get FirstMargin() As Single
	Property Let FirstMargin(ByVal RHS As Single)
	Property Get LeftMargin() As Single
	Property Let LeftMargin(ByVal RHS As Single)
End Class

Class TabStops
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As TabStop
	Attribute Item.VB_UserMemId = 0
	Property Get DefaultSpacing() As Single
	Property Let DefaultSpacing(ByVal RHS As Single)
	Function Add(ByVal Type As PpTabStopType, ByVal Position As Single) As TabStop
End Class

Class TabStop
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Type() As PpTabStopType
	Property Let Type(ByVal RHS As PpTabStopType)
	Property Get Position() As Single
	Property Let Position(ByVal RHS As Single)
	Sub Clear()
End Class

Class Font
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Color() As ColorFormat
	Property Get Bold() As Office.MsoTriState
	Property Let Bold(ByVal RHS As Office.MsoTriState)
	Property Get Italic() As Office.MsoTriState
	Property Let Italic(ByVal RHS As Office.MsoTriState)
	Property Get Shadow() As Office.MsoTriState
	Property Let Shadow(ByVal RHS As Office.MsoTriState)
	Property Get Emboss() As Office.MsoTriState
	Property Let Emboss(ByVal RHS As Office.MsoTriState)
	Property Get Underline() As Office.MsoTriState
	Property Let Underline(ByVal RHS As Office.MsoTriState)
	Property Get Subscript() As Office.MsoTriState
	Property Let Subscript(ByVal RHS As Office.MsoTriState)
	Property Get Superscript() As Office.MsoTriState
	Property Let Superscript(ByVal RHS As Office.MsoTriState)
	Property Get BaselineOffset() As Single
	Property Let BaselineOffset(ByVal RHS As Single)
	Property Get Embedded() As Office.MsoTriState
	Property Get Embeddable() As Office.MsoTriState
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get NameFarEast() As String
	Property Let NameFarEast(ByVal RHS As String)
	Property Get NameAscii() As String
	Property Let NameAscii(ByVal RHS As String)
	Property Get AutoRotateNumbers() As Office.MsoTriState
	Property Let AutoRotateNumbers(ByVal RHS As Office.MsoTriState)
	Property Get NameOther() As String
	Property Let NameOther(ByVal RHS As String)
	Property Get NameComplexScript() As String
	Property Let NameComplexScript(ByVal RHS As String)
End Class

Class ParagraphFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Alignment() As PpParagraphAlignment
	Property Let Alignment(ByVal RHS As PpParagraphAlignment)
	Property Get Bullet() As BulletFormat
	Property Get LineRuleBefore() As Office.MsoTriState
	Property Let LineRuleBefore(ByVal RHS As Office.MsoTriState)
	Property Get LineRuleAfter() As Office.MsoTriState
	Property Let LineRuleAfter(ByVal RHS As Office.MsoTriState)
	Property Get LineRuleWithin() As Office.MsoTriState
	Property Let LineRuleWithin(ByVal RHS As Office.MsoTriState)
	Property Get SpaceBefore() As Single
	Property Let SpaceBefore(ByVal RHS As Single)
	Property Get SpaceAfter() As Single
	Property Let SpaceAfter(ByVal RHS As Single)
	Property Get SpaceWithin() As Single
	Property Let SpaceWithin(ByVal RHS As Single)
	Property Get BaseLineAlignment() As PpBaselineAlignment
	Property Let BaseLineAlignment(ByVal RHS As PpBaselineAlignment)
	Property Get FarEastLineBreakControl() As Office.MsoTriState
	Property Let FarEastLineBreakControl(ByVal RHS As Office.MsoTriState)
	Property Get WordWrap() As Office.MsoTriState
	Property Let WordWrap(ByVal RHS As Office.MsoTriState)
	Property Get HangingPunctuation() As Office.MsoTriState
	Property Let HangingPunctuation(ByVal RHS As Office.MsoTriState)
	Property Get TextDirection() As PpDirection
	Property Let TextDirection(ByVal RHS As PpDirection)
End Class

Class BulletFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Attribute Visible.VB_UserMemId = 0
	Attribute Visible.VB_MemberFlags = "40"
	Property Get Character() As Long
	Property Let Character(ByVal RHS As Long)
	Property Get RelativeSize() As Single
	Property Let RelativeSize(ByVal RHS As Single)
	Property Get UseTextColor() As Office.MsoTriState
	Property Let UseTextColor(ByVal RHS As Office.MsoTriState)
	Property Get UseTextFont() As Office.MsoTriState
	Property Let UseTextFont(ByVal RHS As Office.MsoTriState)
	Property Get Font() As Font
	Property Get Type() As PpBulletType
	Property Let Type(ByVal RHS As PpBulletType)
	Property Get Style() As PpNumberedBulletStyle
	Property Let Style(ByVal RHS As PpNumberedBulletStyle)
	Property Get StartValue() As Long
	Property Let StartValue(ByVal RHS As Long)
	Sub Picture(ByVal Picture As String)
	Property Get Number() As Long
End Class

Class TextStyles
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Type As PpTextStyleType) As TextStyle
	Attribute Item.VB_UserMemId = 0
End Class

Class TextStyle
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Ruler() As Ruler
	Property Get TextFrame() As TextFrame
	Property Get Levels() As TextStyleLevels
End Class

Class TextStyleLevels
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Level As Long) As TextStyleLevel
	Attribute Item.VB_UserMemId = 0
End Class

Class TextStyleLevel
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ParagraphFormat() As ParagraphFormat
	Property Get Font() As Font
End Class

Class HeaderFooter
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get UseFormat() As Office.MsoTriState
	Property Let UseFormat(ByVal RHS As Office.MsoTriState)
	Property Get Format() As PpDateTimeFormat
	Property Let Format(ByVal RHS As PpDateTimeFormat)
End Class

Alias [_Presentation] As Presentation

Class Tags
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Name As String) As String
	Attribute Item.VB_UserMemId = 0
	Sub Add(ByVal Name As String, ByVal Value As String)
	Sub Delete(ByVal Name As String)
	Sub AddBinary(ByVal Name As String, ByVal FilePath As String)
	Attribute AddBinary.VB_MemberFlags = "40"
	Function BinaryValue(ByVal Name As String) As Long
	Attribute BinaryValue.VB_MemberFlags = "40"
	Function Name(ByVal Index As Long) As String
	Function Value(ByVal Index As Long) As String
End Class

Class MouseTracker
	Sub OnTrack(ByVal X As Single, ByVal Y As Single)
	Sub EndTrack(ByVal X As Single, ByVal Y As Single)
End Class

Class MouseDownHandler
	Sub OnMouseDown(ByVal activeWin As Any)
End Class

Alias OCXExtender As OLEControl

Class OCXExtenderEvents
	Sub GotFocus()
	Sub LostFocus()
End Class

Class OLEControl
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event GotFocus()
	Event LostFocus()
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get ZOrderPosition() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get AltHTML() As String
	Property Let AltHTML(ByVal RHS As String)
	Attribute AltHTML.VB_MemberFlags = "40"
End Class

Enum PpBorderType
	ppBorderTop = 1
	ppBorderLeft = 2
	ppBorderBottom = 3
	ppBorderRight = 4
	ppBorderDiagonalDown = 5
	ppBorderDiagonalUp = 6
End Enum

Enum PpHTMLVersion
	ppHTMLv3 = 1
	ppHTMLv4 = 2
	ppHTMLDual = 3
	ppHTMLAutodetect = 4
End Enum

Enum PpPublishSourceType
	ppPublishAll = 1
	ppPublishSlideRange = 2
	ppPublishNamedSlideShow = 3
End Enum

Enum PpBulletType
	ppBulletMixed = -2
	ppBulletNone = 0
	ppBulletUnnumbered = 1
	ppBulletNumbered = 2
	ppBulletPicture = 3
End Enum

Enum PpNumberedBulletStyle
	ppBulletStyleMixed = -2
	ppBulletAlphaLCPeriod = 0
	ppBulletAlphaUCPeriod = 1
	ppBulletArabicParenRight = 2
	ppBulletArabicPeriod = 3
	ppBulletRomanLCParenBoth = 4
	ppBulletRomanLCParenRight = 5
	ppBulletRomanLCPeriod = 6
	ppBulletRomanUCPeriod = 7
	ppBulletAlphaLCParenBoth = 8
	ppBulletAlphaLCParenRight = 9
	ppBulletAlphaUCParenBoth = 10
	ppBulletAlphaUCParenRight = 11
	ppBulletArabicParenBoth = 12
	ppBulletArabicPlain = 13
	ppBulletRomanUCParenBoth = 14
	ppBulletRomanUCParenRight = 15
	ppBulletSimpChinPlain = 16
	ppBulletSimpChinPeriod = 17
	ppBulletCircleNumDBPlain = 18
	ppBulletCircleNumWDWhitePlain = 19
	ppBulletCircleNumWDBlackPlain = 20
	ppBulletTradChinPlain = 21
	ppBulletTradChinPeriod = 22
	ppBulletArabicAlphaDash = 23
	ppBulletArabicAbjadDash = 24
	ppBulletHebrewAlphaDash = 25
	ppBulletKanjiKoreanPlain = 26
	ppBulletKanjiKoreanPeriod = 27
	ppBulletArabicDBPlain = 28
	ppBulletArabicDBPeriod = 29
	ppBulletThaiAlphaPeriod = 30
	ppBulletThaiAlphaParenRight = 31
	ppBulletThaiAlphaParenBoth = 32
	ppBulletThaiNumPeriod = 33
	ppBulletThaiNumParenRight = 34
	ppBulletThaiNumParenBoth = 35
	ppBulletHindiAlphaPeriod = 36
	ppBulletHindiNumPeriod = 37
	ppBulletKanjiSimpChinDBPeriod = 38
	ppBulletHindiNumParenRight = 39
	ppBulletHindiAlpha1Period = 40
End Enum

Enum PpShapeFormat
	ppShapeFormatGIF = 0
	ppShapeFormatJPG = 1
	ppShapeFormatPNG = 2
	ppShapeFormatBMP = 3
	ppShapeFormatWMF = 4
	ppShapeFormatEMF = 5
	ppShapeFormatSVG = 6
End Enum

Enum PpExportMode
	ppRelativeToSlide = 1
	ppClipRelativeToSlide = 2
	ppScaleToFit = 3
	ppScaleXY = 4
End Enum

Class EApplication
	Sub WindowSelectionChange(ByVal Sel As Selection)
	Sub WindowBeforeRightClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Sub WindowBeforeDoubleClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Sub PresentationClose(ByVal Pres As Presentation)
	Sub PresentationSave(ByVal Pres As Presentation)
	Sub PresentationOpen(ByVal Pres As Presentation)
	Sub NewPresentation(ByVal Pres As Presentation)
	Sub PresentationNewSlide(ByVal Sld As Slide)
	Sub WindowActivate(ByVal Pres As Presentation, ByVal Wn As DocumentWindow)
	Sub WindowDeactivate(ByVal Pres As Presentation, ByVal Wn As DocumentWindow)
	Sub SlideShowBegin(ByVal Wn As SlideShowWindow)
	Sub SlideShowNextBuild(ByVal Wn As SlideShowWindow)
	Sub SlideShowNextSlide(ByVal Wn As SlideShowWindow)
	Sub SlideShowEnd(ByVal Pres As Presentation)
	Sub PresentationPrint(ByVal Pres As Presentation)
	Sub SlideSelectionChanged(ByVal SldRange As SlideRange)
	Sub ColorSchemeChanged(ByVal SldRange As SlideRange)
	Sub PresentationBeforeSave(ByVal Pres As Presentation, ByRef Cancel As Boolean)
	Sub SlideShowNextClick(ByVal Wn As SlideShowWindow, ByVal nEffect As Effect)
	Sub AfterNewPresentation(ByVal Pres As Presentation)
	Sub AfterPresentationOpen(ByVal Pres As Presentation)
	Sub PresentationSync(ByVal Pres As Presentation, ByVal SyncEventType As Office.MsoSyncEventType)
	Sub SlideShowOnNext(ByVal Wn As SlideShowWindow)
	Sub SlideShowOnPrevious(ByVal Wn As SlideShowWindow)
	Sub PresentationBeforeClose(ByVal Pres As Presentation, ByRef Cancel As Boolean)
	Sub ProtectedViewWindowOpen(ByVal ProtViewWindow As ProtectedViewWindow)
	Sub ProtectedViewWindowBeforeEdit(ByVal ProtViewWindow As ProtectedViewWindow, ByRef Cancel As Boolean)
	Sub ProtectedViewWindowBeforeClose(ByVal ProtViewWindow As ProtectedViewWindow, ByVal ProtectedViewCloseReason As PpProtectedViewCloseReason, ByRef Cancel As Boolean)
	Sub ProtectedViewWindowActivate(ByVal ProtViewWindow As ProtectedViewWindow)
	Sub ProtectedViewWindowDeactivate(ByVal ProtViewWindow As ProtectedViewWindow)
	Sub PresentationCloseFinal(ByVal Pres As Presentation)
	Sub AfterDragDropOnSlide(ByVal Sld As Slide, ByVal X As Single, ByVal Y As Single)
	Sub AfterShapeSizeChange(ByVal shp As Shape)
End Class

Class Table
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Columns() As Columns
	Property Get Rows() As Rows
	Function Cell(ByVal Row As Long, ByVal Column As Long) As Cell
	Property Get TableDirection() As PpDirection
	Property Let TableDirection(ByVal RHS As PpDirection)
	Sub MergeBorders()
	Attribute MergeBorders.VB_MemberFlags = "40"
	Property Get FirstRow() As Boolean
	Property Let FirstRow(ByVal RHS As Boolean)
	Property Get LastRow() As Boolean
	Property Let LastRow(ByVal RHS As Boolean)
	Property Get FirstCol() As Boolean
	Property Let FirstCol(ByVal RHS As Boolean)
	Property Get LastCol() As Boolean
	Property Let LastCol(ByVal RHS As Boolean)
	Property Get HorizBanding() As Boolean
	Property Let HorizBanding(ByVal RHS As Boolean)
	Property Get VertBanding() As Boolean
	Property Let VertBanding(ByVal RHS As Boolean)
	Property Get Style() As TableStyle
	Property Get Background() As TableBackground
	Sub ScaleProportionally(ByVal scale As Single)
	Sub ApplyStyle(Optional ByVal StyleID As String, Optional ByVal SaveFormatting As Boolean)
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
End Class

Class Columns
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Column
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal BeforeColumn As Long) As Column
End Class

Class Column
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Cells() As CellRange
	Sub Select()
	Sub Delete()
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
End Class

Class Rows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Row
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal BeforeRow As Long) As Row
End Class

Class Row
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Cells() As CellRange
	Sub Select()
	Sub Delete()
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
End Class

Class CellRange
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Cell
	Attribute Item.VB_UserMemId = 0
	Property Get Borders() As Borders
End Class

Class Cell
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Shape() As Shape
	Property Get Borders() As Borders
	Sub Merge(ByVal MergeTo As Cell)
	Sub Split(ByVal NumRows As Long, ByVal NumColumns As Long)
	Sub Select()
	Property Get Selected() As Boolean
End Class

Class Borders
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal BorderType As PpBorderType) As LineFormat
	Attribute Item.VB_UserMemId = 0
End Class

Class Panes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Function Item(ByVal Index As Long) As Pane
	Attribute Item.VB_UserMemId = 0
	Property Get Parent() As Object
End Class

Class Pane
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Sub Activate()
	Property Get Active() As Office.MsoTriState
	Property Get Application() As Application
	Property Get ViewType() As PpViewType
End Class

Class DefaultWebOptions
	Attribute Lib_Closed = True
	Property Get IncludeNavigation() As Office.MsoTriState
	Property Let IncludeNavigation(ByVal RHS As Office.MsoTriState)
	Property Get FrameColors() As PpFrameColors
	Property Let FrameColors(ByVal RHS As PpFrameColors)
	Property Get ResizeGraphics() As Office.MsoTriState
	Property Let ResizeGraphics(ByVal RHS As Office.MsoTriState)
	Property Get ShowSlideAnimation() As Office.MsoTriState
	Property Let ShowSlideAnimation(ByVal RHS As Office.MsoTriState)
	Property Get OrganizeInFolder() As Office.MsoTriState
	Property Let OrganizeInFolder(ByVal RHS As Office.MsoTriState)
	Property Get UseLongFileNames() As Office.MsoTriState
	Property Let UseLongFileNames(ByVal RHS As Office.MsoTriState)
	Property Get RelyOnVML() As Office.MsoTriState
	Property Let RelyOnVML(ByVal RHS As Office.MsoTriState)
	Property Get AllowPNG() As Office.MsoTriState
	Property Let AllowPNG(ByVal RHS As Office.MsoTriState)
	Property Get ScreenSize() As Office.MsoScreenSize
	Property Let ScreenSize(ByVal RHS As Office.MsoScreenSize)
	Property Get Encoding() As Office.MsoEncoding
	Property Let Encoding(ByVal RHS As Office.MsoEncoding)
	Property Get UpdateLinksOnSave() As Office.MsoTriState
	Property Let UpdateLinksOnSave(ByVal RHS As Office.MsoTriState)
	Property Get CheckIfOfficeIsHTMLEditor() As Office.MsoTriState
	Property Let CheckIfOfficeIsHTMLEditor(ByVal RHS As Office.MsoTriState)
	Property Get AlwaysSaveInDefaultEncoding() As Office.MsoTriState
	Property Let AlwaysSaveInDefaultEncoding(ByVal RHS As Office.MsoTriState)
	Property Get Fonts() As Office.WebPageFonts
	Property Get FolderSuffix() As String
	Property Get TargetBrowser() As Office.MsoTargetBrowser
	Property Let TargetBrowser(ByVal RHS As Office.MsoTargetBrowser)
	Property Get SaveNewWebPagesAsWebArchives() As Office.MsoTriState
	Property Let SaveNewWebPagesAsWebArchives(ByVal RHS As Office.MsoTriState)
	Property Get HTMLVersion() As PpHTMLVersion
	Property Let HTMLVersion(ByVal RHS As PpHTMLVersion)
End Class

Class WebOptions
	Attribute Lib_Closed = True
	Property Get IncludeNavigation() As Office.MsoTriState
	Property Let IncludeNavigation(ByVal RHS As Office.MsoTriState)
	Property Get FrameColors() As PpFrameColors
	Property Let FrameColors(ByVal RHS As PpFrameColors)
	Property Get ResizeGraphics() As Office.MsoTriState
	Property Let ResizeGraphics(ByVal RHS As Office.MsoTriState)
	Property Get ShowSlideAnimation() As Office.MsoTriState
	Property Let ShowSlideAnimation(ByVal RHS As Office.MsoTriState)
	Property Get OrganizeInFolder() As Office.MsoTriState
	Property Let OrganizeInFolder(ByVal RHS As Office.MsoTriState)
	Property Get UseLongFileNames() As Office.MsoTriState
	Property Let UseLongFileNames(ByVal RHS As Office.MsoTriState)
	Property Get RelyOnVML() As Office.MsoTriState
	Property Let RelyOnVML(ByVal RHS As Office.MsoTriState)
	Property Get AllowPNG() As Office.MsoTriState
	Property Let AllowPNG(ByVal RHS As Office.MsoTriState)
	Property Get ScreenSize() As Office.MsoScreenSize
	Property Let ScreenSize(ByVal RHS As Office.MsoScreenSize)
	Property Get Encoding() As Office.MsoEncoding
	Property Let Encoding(ByVal RHS As Office.MsoEncoding)
	Property Get FolderSuffix() As String
	Sub UseDefaultFolderSuffix()
	Property Get TargetBrowser() As Office.MsoTargetBrowser
	Property Let TargetBrowser(ByVal RHS As Office.MsoTargetBrowser)
	Property Get HTMLVersion() As PpHTMLVersion
	Property Let HTMLVersion(ByVal RHS As PpHTMLVersion)
End Class

Class PublishObjects
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As PublishObject
	Attribute Item.VB_UserMemId = 0
End Class

Class PublishObject
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get HTMLVersion() As PpHTMLVersion
	Property Let HTMLVersion(ByVal RHS As PpHTMLVersion)
	Property Get SourceType() As PpPublishSourceType
	Property Let SourceType(ByVal RHS As PpPublishSourceType)
	Property Get RangeStart() As Long
	Property Let RangeStart(ByVal RHS As Long)
	Property Get RangeEnd() As Long
	Property Let RangeEnd(ByVal RHS As Long)
	Property Get SlideShowName() As String
	Property Let SlideShowName(ByVal RHS As String)
	Property Get SpeakerNotes() As Office.MsoTriState
	Property Let SpeakerNotes(ByVal RHS As Office.MsoTriState)
	Property Get FileName() As String
	Property Let FileName(ByVal RHS As String)
	Sub Publish()
End Class

Class MasterEvents
End Class

Class Master
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Shapes() As Shapes
	Property Get HeadersFooters() As HeadersFooters
	Property Get ColorScheme() As ColorScheme
	Property Let ColorScheme(ByVal RHS As ColorScheme)
	Property Get Background() As ShapeRange
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Delete()
	Property Get Height() As Single
	Property Get Width() As Single
	Property Get TextStyles() As TextStyles
	Property Get Hyperlinks() As Hyperlinks
	Property Get Scripts() As Office.Scripts
	Attribute Scripts.VB_MemberFlags = "40"
	Property Get Design() As Design
	Property Get TimeLine() As TimeLine
	Property Get SlideShowTransition() As SlideShowTransition
	Property Get CustomLayouts() As CustomLayouts
	Property Get Theme() As Office.OfficeTheme
	Sub ApplyTheme(ByVal themeName As String)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get CustomerData() As CustomerData
	Property Get Guides() As Guides
End Class

Enum PpPasteDataType
	ppPasteDefault = 0
	ppPasteBitmap = 1
	ppPasteEnhancedMetafile = 2
	ppPasteMetafilePicture = 3
	ppPasteGIF = 4
	ppPasteJPG = 5
	ppPastePNG = 6
	ppPasteText = 7
	ppPasteHTML = 8
	ppPasteRTF = 9
	ppPasteOLEObject = 10
	ppPasteShape = 11
	ppPasteSVG = 12
End Enum

Alias [_PowerRex] As PowerRex

Class PowerRex
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Sub OnAsfEncoderEvent(ByVal erorCode As Variant, ByVal bstrErrorDesc As Variant)
	Attribute OnAsfEncoderEvent.VB_MemberFlags = "40"
End Class

Class Comments
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Comment
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Left As Single, ByVal Top As Single, ByVal Author As String, ByVal AuthorInitials As String, ByVal Text As String) As Comment
	Attribute Add.VB_MemberFlags = "40"
	Function Add2(ByVal Left As Single, ByVal Top As Single, ByVal Author As String, ByVal AuthorInitials As String, ByVal Text As String, ByVal ProviderID As String, ByVal UserID As String) As Comment
End Class

Class Comment
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Author() As String
	Property Get AuthorInitials() As String
	Property Get Text() As String
	Property Get DateTime() As Date
	Property Get AuthorIndex() As Long
	Property Get Left() As Single
	Property Get Top() As Single
	Sub Delete()
	Property Get ProviderID() As String
	Property Get UserID() As String
	Property Get TimeZoneBias() As Long
	Property Get Replies() As Comments
	Property Get Collapsed() As Boolean
End Class

Class Designs
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Variant) As Design
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal designName As String, Optional ByVal Index As Long) As Design
	Function Load(ByVal TemplateName As String, Optional ByVal Index As Long) As Design
	Function Clone(ByVal pOriginal As Design, Optional ByVal Index As Long) As Design
End Class

Class Design
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get SlideMaster() As [_Master]
	Property Get TitleMaster() As [_Master]
	Attribute TitleMaster.VB_MemberFlags = "40"
	Property Get HasTitleMaster() As Office.MsoTriState
	Attribute HasTitleMaster.VB_MemberFlags = "40"
	Function AddTitleMaster() As [_Master]
	Attribute AddTitleMaster.VB_MemberFlags = "40"
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Preserved() As Office.MsoTriState
	Property Let Preserved(ByVal RHS As Office.MsoTriState)
	Sub MoveTo(ByVal toPos As Long)
	Sub Delete()
End Class

Class DiagramNode
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function AddNode(Optional ByVal Pos As Office.MsoRelativeNodePosition, Optional ByVal NodeType As Office.MsoDiagramNodeType) As DiagramNode
	Sub Delete()
	Sub MoveNode(ByVal TargetNode As DiagramNode, ByVal Pos As Office.MsoRelativeNodePosition)
	Sub ReplaceNode(ByVal TargetNode As DiagramNode)
	Sub SwapNode(ByVal TargetNode As DiagramNode, Optional ByVal SwapChildren As Boolean)
	Function CloneNode(ByVal CopyChildren As Boolean, ByVal TargetNode As DiagramNode, Optional ByVal Pos As Office.MsoRelativeNodePosition) As DiagramNode
	Sub TransferChildren(ByVal ReceivingNode As DiagramNode)
	Function NextNode() As DiagramNode
	Function PrevNode() As DiagramNode
	Property Get Parent() As Object
	Property Get Children() As DiagramNodeChildren
	Property Get Shape() As Shape
	Property Get Root() As DiagramNode
	Property Get Diagram() As Diagram
	Property Get Layout() As Office.MsoOrgChartLayoutType
	Property Let Layout(ByVal RHS As Office.MsoOrgChartLayoutType)
	Property Get TextShape() As Shape
End Class

Class DiagramNodeChildren
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As DiagramNode
	Attribute Item.VB_UserMemId = 0
	Function AddNode(Optional ByVal Index As Variant, Optional ByVal NodeType As Office.MsoDiagramNodeType) As DiagramNode
	Sub SelectAll()
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get FirstChild() As DiagramNode
	Property Get LastChild() As DiagramNode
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

Class Diagram
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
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

Class TimeLine
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get MainSequence() As Sequence
	Property Get InteractiveSequences() As Sequences
End Class

Class Sequences
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Sequence
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal Index As Long) As Sequence
End Class

Enum MsoAnimEffect
	msoAnimEffectCustom = 0
	msoAnimEffectAppear = 1
	msoAnimEffectFly = 2
	msoAnimEffectBlinds = 3
	msoAnimEffectBox = 4
	msoAnimEffectCheckerboard = 5
	msoAnimEffectCircle = 6
	msoAnimEffectCrawl = 7
	msoAnimEffectDiamond = 8
	msoAnimEffectDissolve = 9
	msoAnimEffectFade = 10
	msoAnimEffectFlashOnce = 11
	msoAnimEffectPeek = 12
	msoAnimEffectPlus = 13
	msoAnimEffectRandomBars = 14
	msoAnimEffectSpiral = 15
	msoAnimEffectSplit = 16
	msoAnimEffectStretch = 17
	msoAnimEffectStrips = 18
	msoAnimEffectSwivel = 19
	msoAnimEffectWedge = 20
	msoAnimEffectWheel = 21
	msoAnimEffectWipe = 22
	msoAnimEffectZoom = 23
	msoAnimEffectRandomEffects = 24
	msoAnimEffectBoomerang = 25
	msoAnimEffectBounce = 26
	msoAnimEffectColorReveal = 27
	msoAnimEffectCredits = 28
	msoAnimEffectEaseIn = 29
	msoAnimEffectFloat = 30
	msoAnimEffectGrowAndTurn = 31
	msoAnimEffectLightSpeed = 32
	msoAnimEffectPinwheel = 33
	msoAnimEffectRiseUp = 34
	msoAnimEffectSwish = 35
	msoAnimEffectThinLine = 36
	msoAnimEffectUnfold = 37
	msoAnimEffectWhip = 38
	msoAnimEffectAscend = 39
	msoAnimEffectCenterRevolve = 40
	msoAnimEffectFadedSwivel = 41
	msoAnimEffectDescend = 42
	msoAnimEffectSling = 43
	msoAnimEffectSpinner = 44
	msoAnimEffectStretchy = 45
	msoAnimEffectZip = 46
	msoAnimEffectArcUp = 47
	msoAnimEffectFadedZoom = 48
	msoAnimEffectGlide = 49
	msoAnimEffectExpand = 50
	msoAnimEffectFlip = 51
	msoAnimEffectShimmer = 52
	msoAnimEffectFold = 53
	msoAnimEffectChangeFillColor = 54
	msoAnimEffectChangeFont = 55
	msoAnimEffectChangeFontColor = 56
	msoAnimEffectChangeFontSize = 57
	msoAnimEffectChangeFontStyle = 58
	msoAnimEffectGrowShrink = 59
	msoAnimEffectChangeLineColor = 60
	msoAnimEffectSpin = 61
	msoAnimEffectTransparency = 62
	msoAnimEffectBoldFlash = 63
	msoAnimEffectBlast = 64
	msoAnimEffectBoldReveal = 65
	msoAnimEffectBrushOnColor = 66
	msoAnimEffectBrushOnUnderline = 67
	msoAnimEffectColorBlend = 68
	msoAnimEffectColorWave = 69
	msoAnimEffectComplementaryColor = 70
	msoAnimEffectComplementaryColor2 = 71
	msoAnimEffectContrastingColor = 72
	msoAnimEffectDarken = 73
	msoAnimEffectDesaturate = 74
	msoAnimEffectFlashBulb = 75
	msoAnimEffectFlicker = 76
	msoAnimEffectGrowWithColor = 77
	msoAnimEffectLighten = 78
	msoAnimEffectStyleEmphasis = 79
	msoAnimEffectTeeter = 80
	msoAnimEffectVerticalGrow = 81
	msoAnimEffectWave = 82
	msoAnimEffectMediaPlay = 83
	msoAnimEffectMediaPause = 84
	msoAnimEffectMediaStop = 85
	msoAnimEffectPathCircle = 86
	msoAnimEffectPathRightTriangle = 87
	msoAnimEffectPathDiamond = 88
	msoAnimEffectPathHexagon = 89
	msoAnimEffectPath5PointStar = 90
	msoAnimEffectPathCrescentMoon = 91
	msoAnimEffectPathSquare = 92
	msoAnimEffectPathTrapezoid = 93
	msoAnimEffectPathHeart = 94
	msoAnimEffectPathOctagon = 95
	msoAnimEffectPath6PointStar = 96
	msoAnimEffectPathFootball = 97
	msoAnimEffectPathEqualTriangle = 98
	msoAnimEffectPathParallelogram = 99
	msoAnimEffectPathPentagon = 100
	msoAnimEffectPath4PointStar = 101
	msoAnimEffectPath8PointStar = 102
	msoAnimEffectPathTeardrop = 103
	msoAnimEffectPathPointyStar = 104
	msoAnimEffectPathCurvedSquare = 105
	msoAnimEffectPathCurvedX = 106
	msoAnimEffectPathVerticalFigure8 = 107
	msoAnimEffectPathCurvyStar = 108
	msoAnimEffectPathLoopdeLoop = 109
	msoAnimEffectPathBuzzsaw = 110
	msoAnimEffectPathHorizontalFigure8 = 111
	msoAnimEffectPathPeanut = 112
	msoAnimEffectPathFigure8Four = 113
	msoAnimEffectPathNeutron = 114
	msoAnimEffectPathSwoosh = 115
	msoAnimEffectPathBean = 116
	msoAnimEffectPathPlus = 117
	msoAnimEffectPathInvertedTriangle = 118
	msoAnimEffectPathInvertedSquare = 119
	msoAnimEffectPathLeft = 120
	msoAnimEffectPathTurnRight = 121
	msoAnimEffectPathArcDown = 122
	msoAnimEffectPathZigzag = 123
	msoAnimEffectPathSCurve2 = 124
	msoAnimEffectPathSineWave = 125
	msoAnimEffectPathBounceLeft = 126
	msoAnimEffectPathDown = 127
	msoAnimEffectPathTurnUp = 128
	msoAnimEffectPathArcUp = 129
	msoAnimEffectPathHeartbeat = 130
	msoAnimEffectPathSpiralRight = 131
	msoAnimEffectPathWave = 132
	msoAnimEffectPathCurvyLeft = 133
	msoAnimEffectPathDiagonalDownRight = 134
	msoAnimEffectPathTurnDown = 135
	msoAnimEffectPathArcLeft = 136
	msoAnimEffectPathFunnel = 137
	msoAnimEffectPathSpring = 138
	msoAnimEffectPathBounceRight = 139
	msoAnimEffectPathSpiralLeft = 140
	msoAnimEffectPathDiagonalUpRight = 141
	msoAnimEffectPathTurnUpRight = 142
	msoAnimEffectPathArcRight = 143
	msoAnimEffectPathSCurve1 = 144
	msoAnimEffectPathDecayingWave = 145
	msoAnimEffectPathCurvyRight = 146
	msoAnimEffectPathStairsDown = 147
	msoAnimEffectPathUp = 148
	msoAnimEffectPathRight = 149
	msoAnimEffectMediaPlayFromBookmark = 150
	msoAnimEffect3DArrive = 151
	msoAnimEffect3DTurntable = 152
	msoAnimEffect3DSwing = 153
	msoAnimEffect3DJumpAndTurn = 154
End Enum

Enum MsoAnimateByLevel
	msoAnimateLevelMixed = -1
	msoAnimateLevelNone = 0
	msoAnimateTextByAllLevels = 1
	msoAnimateTextByFirstLevel = 2
	msoAnimateTextBySecondLevel = 3
	msoAnimateTextByThirdLevel = 4
	msoAnimateTextByFourthLevel = 5
	msoAnimateTextByFifthLevel = 6
	msoAnimateChartAllAtOnce = 7
	msoAnimateChartByCategory = 8
	msoAnimateChartByCategoryElements = 9
	msoAnimateChartBySeries = 10
	msoAnimateChartBySeriesElements = 11
	msoAnimateDiagramAllAtOnce = 12
	msoAnimateDiagramDepthByNode = 13
	msoAnimateDiagramDepthByBranch = 14
	msoAnimateDiagramBreadthByNode = 15
	msoAnimateDiagramBreadthByLevel = 16
	msoAnimateDiagramClockwise = 17
	msoAnimateDiagramClockwiseIn = 18
	msoAnimateDiagramClockwiseOut = 19
	msoAnimateDiagramCounterClockwise = 20
	msoAnimateDiagramCounterClockwiseIn = 21
	msoAnimateDiagramCounterClockwiseOut = 22
	msoAnimateDiagramInByRing = 23
	msoAnimateDiagramOutByRing = 24
	msoAnimateDiagramUp = 25
	msoAnimateDiagramDown = 26
End Enum

Enum MsoAnimTriggerType
	msoAnimTriggerMixed = -1
	msoAnimTriggerNone = 0
	msoAnimTriggerOnPageClick = 1
	msoAnimTriggerWithPrevious = 2
	msoAnimTriggerAfterPrevious = 3
	msoAnimTriggerOnShapeClick = 4
	msoAnimTriggerOnMediaBookmark = 5
End Enum

Enum MsoAnimAfterEffect
	msoAnimAfterEffectMixed = -1
	msoAnimAfterEffectNone = 0
	msoAnimAfterEffectDim = 1
	msoAnimAfterEffectHide = 2
	msoAnimAfterEffectHideOnNextClick = 3
End Enum

Enum MsoAnimTextUnitEffect
	msoAnimTextUnitEffectMixed = -1
	msoAnimTextUnitEffectByParagraph = 0
	msoAnimTextUnitEffectByCharacter = 1
	msoAnimTextUnitEffectByWord = 2
End Enum

Class Sequence
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Effect
	Attribute Item.VB_UserMemId = 0
	Function AddEffect(ByVal Shape As Shape, ByVal effectId As MsoAnimEffect, Optional ByVal Level As MsoAnimateByLevel, Optional ByVal trigger As MsoAnimTriggerType, Optional ByVal Index As Long) As Effect
	Function Clone(ByVal Effect As Effect, Optional ByVal Index As Long) As Effect
	Function FindFirstAnimationFor(ByVal Shape As Shape) As Effect
	Function FindFirstAnimationForClick(ByVal click As Long) As Effect
	Function ConvertToBuildLevel(ByVal Effect As Effect, ByVal Level As MsoAnimateByLevel) As Effect
	Function ConvertToAfterEffect(ByVal Effect As Effect, ByVal After As MsoAnimAfterEffect, Optional ByVal DimColor As Office.MsoRGBType, Optional ByVal DimSchemeColor As PpColorSchemeIndex) As Effect
	Function ConvertToAnimateBackground(ByVal Effect As Effect, ByVal AnimateBackground As Office.MsoTriState) As Effect
	Function ConvertToAnimateInReverse(ByVal Effect As Effect, ByVal animateInReverse As Office.MsoTriState) As Effect
	Function ConvertToTextUnitEffect(ByVal Effect As Effect, ByVal unitEffect As MsoAnimTextUnitEffect) As Effect
	Function AddTriggerEffect(ByVal pShape As Shape, ByVal effectId As MsoAnimEffect, ByVal trigger As MsoAnimTriggerType, ByVal pTriggerShape As Shape, Optional ByVal bookmark As String, Optional ByVal Level As MsoAnimateByLevel) As Effect
End Class

Enum MsoAnimEffectRestart
	msoAnimEffectRestartAlways = 1
	msoAnimEffectRestartWhenOff = 2
	msoAnimEffectRestartNever = 3
End Enum

Enum MsoAnimEffectAfter
	msoAnimEffectAfterFreeze = 1
	msoAnimEffectAfterRemove = 2
	msoAnimEffectAfterHold = 3
	msoAnimEffectAfterTransition = 4
End Enum

Class Effect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Shape() As Shape
	Property Let Shape(ByVal RHS As Shape)
	Sub MoveTo(ByVal toPos As Long)
	Sub MoveBefore(ByVal Effect As Effect)
	Sub MoveAfter(ByVal Effect As Effect)
	Sub Delete()
	Property Get Index() As Long
	Property Get Timing() As Timing
	Property Get EffectType() As MsoAnimEffect
	Property Let EffectType(ByVal RHS As MsoAnimEffect)
	Property Get EffectParameters() As EffectParameters
	Property Get TextRangeStart() As Long
	Property Get TextRangeLength() As Long
	Property Get Paragraph() As Long
	Property Let Paragraph(ByVal RHS As Long)
	Property Get DisplayName() As String
	Property Get Exit() As Office.MsoTriState
	Property Let Exit(ByVal RHS As Office.MsoTriState)
	Property Get Behaviors() As AnimationBehaviors
	Property Get EffectInformation() As EffectInformation
End Class

Class Timing
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Duration() As Single
	Property Let Duration(ByVal RHS As Single)
	Property Get TriggerType() As MsoAnimTriggerType
	Property Let TriggerType(ByVal RHS As MsoAnimTriggerType)
	Property Get TriggerDelayTime() As Single
	Property Let TriggerDelayTime(ByVal RHS As Single)
	Property Get TriggerShape() As Shape
	Property Let TriggerShape(ByVal RHS As Shape)
	Property Get RepeatCount() As Long
	Property Let RepeatCount(ByVal RHS As Long)
	Property Get RepeatDuration() As Single
	Property Let RepeatDuration(ByVal RHS As Single)
	Property Get Speed() As Single
	Property Let Speed(ByVal RHS As Single)
	Property Get Accelerate() As Single
	Property Let Accelerate(ByVal RHS As Single)
	Property Get Decelerate() As Single
	Property Let Decelerate(ByVal RHS As Single)
	Property Get AutoReverse() As Office.MsoTriState
	Property Let AutoReverse(ByVal RHS As Office.MsoTriState)
	Property Get SmoothStart() As Office.MsoTriState
	Property Let SmoothStart(ByVal RHS As Office.MsoTriState)
	Property Get SmoothEnd() As Office.MsoTriState
	Property Let SmoothEnd(ByVal RHS As Office.MsoTriState)
	Property Get RewindAtEnd() As Office.MsoTriState
	Property Let RewindAtEnd(ByVal RHS As Office.MsoTriState)
	Property Get Restart() As MsoAnimEffectRestart
	Property Let Restart(ByVal RHS As MsoAnimEffectRestart)
	Property Get BounceEnd() As Office.MsoTriState
	Property Let BounceEnd(ByVal RHS As Office.MsoTriState)
	Property Get BounceEndIntensity() As Single
	Property Let BounceEndIntensity(ByVal RHS As Single)
	Property Get TriggerBookmark() As String
	Property Let TriggerBookmark(ByVal RHS As String)
End Class

Enum MsoAnimDirection
	msoAnimDirectionNone = 0
	msoAnimDirectionUp = 1
	msoAnimDirectionRight = 2
	msoAnimDirectionDown = 3
	msoAnimDirectionLeft = 4
	msoAnimDirectionOrdinalMask = 5
	msoAnimDirectionUpLeft = 6
	msoAnimDirectionUpRight = 7
	msoAnimDirectionDownRight = 8
	msoAnimDirectionDownLeft = 9
	msoAnimDirectionTop = 10
	msoAnimDirectionBottom = 11
	msoAnimDirectionTopLeft = 12
	msoAnimDirectionTopRight = 13
	msoAnimDirectionBottomRight = 14
	msoAnimDirectionBottomLeft = 15
	msoAnimDirectionHorizontal = 16
	msoAnimDirectionVertical = 17
	msoAnimDirectionAcross = 18
	msoAnimDirectionIn = 19
	msoAnimDirectionOut = 20
	msoAnimDirectionClockwise = 21
	msoAnimDirectionCounterclockwise = 22
	msoAnimDirectionHorizontalIn = 23
	msoAnimDirectionHorizontalOut = 24
	msoAnimDirectionVerticalIn = 25
	msoAnimDirectionVerticalOut = 26
	msoAnimDirectionSlightly = 27
	msoAnimDirectionCenter = 28
	msoAnimDirectionInSlightly = 29
	msoAnimDirectionInCenter = 30
	msoAnimDirectionInBottom = 31
	msoAnimDirectionOutSlightly = 32
	msoAnimDirectionOutCenter = 33
	msoAnimDirectionOutBottom = 34
	msoAnimDirectionFontBold = 35
	msoAnimDirectionFontItalic = 36
	msoAnimDirectionFontUnderline = 37
	msoAnimDirectionFontStrikethrough = 38
	msoAnimDirectionFontShadow = 39
	msoAnimDirectionFontAllCaps = 40
	msoAnimDirectionInstant = 41
	msoAnimDirectionGradual = 42
	msoAnimDirectionCycleClockwise = 43
	msoAnimDirectionCycleCounterclockwise = 44
End Enum

Class EffectParameters
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Direction() As MsoAnimDirection
	Property Let Direction(ByVal RHS As MsoAnimDirection)
	Property Get Amount() As Single
	Property Let Amount(ByVal RHS As Single)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get Color2() As ColorFormat
	Property Get Relative() As Office.MsoTriState
	Property Let Relative(ByVal RHS As Office.MsoTriState)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
End Class

Class EffectInformation
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get AfterEffect() As MsoAnimAfterEffect
	Property Get AnimateBackground() As Office.MsoTriState
	Property Get AnimateTextInReverse() As Office.MsoTriState
	Property Get BuildByLevelEffect() As MsoAnimateByLevel
	Property Get Dim() As ColorFormat
	Property Get PlaySettings() As PlaySettings
	Property Get SoundEffect() As SoundEffect
	Property Get TextUnitEffect() As MsoAnimTextUnitEffect
End Class

Enum MsoAnimType
	msoAnimTypeMixed = -2
	msoAnimTypeNone = 0
	msoAnimTypeMotion = 1
	msoAnimTypeColor = 2
	msoAnimTypeScale = 3
	msoAnimTypeRotation = 4
	msoAnimTypeProperty = 5
	msoAnimTypeCommand = 6
	msoAnimTypeFilter = 7
	msoAnimTypeSet = 8
End Enum

Class AnimationBehaviors
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As AnimationBehavior
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Type As MsoAnimType, Optional ByVal Index As Long) As AnimationBehavior
End Class

Enum MsoAnimAdditive
	msoAnimAdditiveAddBase = 1
	msoAnimAdditiveAddSum = 2
End Enum

Enum MsoAnimAccumulate
	msoAnimAccumulateNone = 1
	msoAnimAccumulateAlways = 2
End Enum

Class AnimationBehavior
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Additive() As MsoAnimAdditive
	Property Let Additive(ByVal RHS As MsoAnimAdditive)
	Property Get Accumulate() As MsoAnimAccumulate
	Property Let Accumulate(ByVal RHS As MsoAnimAccumulate)
	Property Get Type() As MsoAnimType
	Property Let Type(ByVal RHS As MsoAnimType)
	Property Get MotionEffect() As MotionEffect
	Property Get ColorEffect() As ColorEffect
	Property Get ScaleEffect() As ScaleEffect
	Property Get RotationEffect() As RotationEffect
	Property Get PropertyEffect() As PropertyEffect
	Property Get Timing() As Timing
	Sub Delete()
	Property Get CommandEffect() As CommandEffect
	Property Get FilterEffect() As FilterEffect
	Property Get SetEffect() As SetEffect
End Class

Class MotionEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ByX() As Single
	Property Let ByX(ByVal RHS As Single)
	Property Get ByY() As Single
	Property Let ByY(ByVal RHS As Single)
	Property Get FromX() As Single
	Property Let FromX(ByVal RHS As Single)
	Property Get FromY() As Single
	Property Let FromY(ByVal RHS As Single)
	Property Get ToX() As Single
	Property Let ToX(ByVal RHS As Single)
	Property Get ToY() As Single
	Property Let ToY(ByVal RHS As Single)
	Property Get Path() As String
	Property Let Path(ByVal RHS As String)
End Class

Class ColorEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get By() As ColorFormat
	Property Get From() As ColorFormat
	Property Get To() As ColorFormat
End Class

Class ScaleEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ByX() As Single
	Property Let ByX(ByVal RHS As Single)
	Property Get ByY() As Single
	Property Let ByY(ByVal RHS As Single)
	Property Get FromX() As Single
	Property Let FromX(ByVal RHS As Single)
	Property Get FromY() As Single
	Property Let FromY(ByVal RHS As Single)
	Property Get ToX() As Single
	Property Let ToX(ByVal RHS As Single)
	Property Get ToY() As Single
	Property Let ToY(ByVal RHS As Single)
End Class

Class RotationEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get By() As Single
	Property Let By(ByVal RHS As Single)
	Property Get From() As Single
	Property Let From(ByVal RHS As Single)
	Property Get To() As Single
	Property Let To(ByVal RHS As Single)
End Class

Enum MsoAnimProperty
	msoAnimNone = 0
	msoAnimX = 1
	msoAnimY = 2
	msoAnimWidth = 3
	msoAnimHeight = 4
	msoAnimOpacity = 5
	msoAnimRotation = 6
	msoAnimColor = 7
	msoAnimVisibility = 8
	msoAnimTextFontBold = 100
	msoAnimTextFontColor = 101
	msoAnimTextFontEmboss = 102
	msoAnimTextFontItalic = 103
	msoAnimTextFontName = 104
	msoAnimTextFontShadow = 105
	msoAnimTextFontSize = 106
	msoAnimTextFontSubscript = 107
	msoAnimTextFontSuperscript = 108
	msoAnimTextFontUnderline = 109
	msoAnimTextFontStrikeThrough = 110
	msoAnimTextBulletCharacter = 111
	msoAnimTextBulletFontName = 112
	msoAnimTextBulletNumber = 113
	msoAnimTextBulletColor = 114
	msoAnimTextBulletRelativeSize = 115
	msoAnimTextBulletStyle = 116
	msoAnimTextBulletType = 117
	msoAnimShapePictureContrast = 1000
	msoAnimShapePictureBrightness = 1001
	msoAnimShapePictureGamma = 1002
	msoAnimShapePictureGrayscale = 1003
	msoAnimShapeFillOn = 1004
	msoAnimShapeFillColor = 1005
	msoAnimShapeFillOpacity = 1006
	msoAnimShapeFillBackColor = 1007
	msoAnimShapeLineOn = 1008
	msoAnimShapeLineColor = 1009
	msoAnimShapeShadowOn = 1010
	msoAnimShapeShadowType = 1011
	msoAnimShapeShadowColor = 1012
	msoAnimShapeShadowOpacity = 1013
	msoAnimShapeShadowOffsetX = 1014
	msoAnimShapeShadowOffsetY = 1015
End Enum

Class PropertyEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Property() As MsoAnimProperty
	Property Let Property(ByVal RHS As MsoAnimProperty)
	Property Get Points() As AnimationPoints
	Property Get From() As Variant
	Property Let From(ByVal RHS As Variant)
	Property Get To() As Variant
	Property Let To(ByVal RHS As Variant)
End Class

Class AnimationPoints
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As AnimationPoint
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal Index As Long) As AnimationPoint
	Property Get Smooth() As Office.MsoTriState
	Property Let Smooth(ByVal RHS As Office.MsoTriState)
End Class

Class AnimationPoint
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Delete()
	Property Get Time() As Single
	Property Let Time(ByVal RHS As Single)
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Property Get Formula() As String
	Property Let Formula(ByVal RHS As String)
End Class

Enum PpAlertLevel
	ppAlertsNone = 1
	ppAlertsAll = 2
End Enum

Class CanvasShapes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function AddCallout(ByVal Type As Office.MsoCalloutType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddConnector(ByVal Type As Office.MsoConnectorType, ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddCurve(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddLabel(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddPicture(ByVal FileName As String, ByVal LinkToFile As Office.MsoTriState, ByVal SaveWithDocument As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddPolyline(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddShape(ByVal Type As Office.MsoAutoShapeType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddTextEffect(ByVal PresetTextEffect As Office.MsoPresetTextEffect, ByVal Text As String, ByVal FontName As String, ByVal FontSize As Single, ByVal FontBold As Office.MsoTriState, ByVal FontItalic As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single) As Shape
	Function AddTextbox(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function BuildFreeform(ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single) As FreeformBuilder
	Function Range(ByVal Index As Variant) As ShapeRange
	Sub SelectAll()
	Property Get Background() As Shape
End Class

Enum PpRevisionInfo
	ppRevisionInfoNone = 0
	ppRevisionInfoBaseline = 1
	ppRevisionInfoMerged = 2
End Enum

Class AutoCorrect
	Attribute Lib_Closed = True
	Property Get DisplayAutoCorrectOptions() As Boolean
	Property Let DisplayAutoCorrectOptions(ByVal RHS As Boolean)
	Property Get DisplayAutoLayoutOptions() As Boolean
	Property Let DisplayAutoLayoutOptions(ByVal RHS As Boolean)
End Class

Class Options
	Attribute Lib_Closed = True
	Property Get DisplayPasteOptions() As Office.MsoTriState
	Property Let DisplayPasteOptions(ByVal RHS As Office.MsoTriState)
	Property Get DoNotPromptForConvert() As Office.MsoTriState
	Property Let DoNotPromptForConvert(ByVal RHS As Office.MsoTriState)
	Attribute DoNotPromptForConvert.VB_MemberFlags = "40"
	Property Get ShowCoauthoringMergeChanges() As Boolean
	Property Let ShowCoauthoringMergeChanges(ByVal RHS As Boolean)
	Attribute ShowCoauthoringMergeChanges.VB_MemberFlags = "40"
End Class

Enum MsoAnimCommandType
	msoAnimCommandTypeEvent = 0
	msoAnimCommandTypeCall = 1
	msoAnimCommandTypeVerb = 2
End Enum

Class CommandEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Type() As MsoAnimCommandType
	Property Let Type(ByVal RHS As MsoAnimCommandType)
	Property Get Command() As String
	Property Let Command(ByVal RHS As String)
	Property Get bookmark() As String
	Property Let bookmark(ByVal RHS As String)
End Class

Enum MsoAnimFilterEffectType
	msoAnimFilterEffectTypeNone = 0
	msoAnimFilterEffectTypeBarn = 1
	msoAnimFilterEffectTypeBlinds = 2
	msoAnimFilterEffectTypeBox = 3
	msoAnimFilterEffectTypeCheckerboard = 4
	msoAnimFilterEffectTypeCircle = 5
	msoAnimFilterEffectTypeDiamond = 6
	msoAnimFilterEffectTypeDissolve = 7
	msoAnimFilterEffectTypeFade = 8
	msoAnimFilterEffectTypeImage = 9
	msoAnimFilterEffectTypePixelate = 10
	msoAnimFilterEffectTypePlus = 11
	msoAnimFilterEffectTypeRandomBar = 12
	msoAnimFilterEffectTypeSlide = 13
	msoAnimFilterEffectTypeStretch = 14
	msoAnimFilterEffectTypeStrips = 15
	msoAnimFilterEffectTypeWedge = 16
	msoAnimFilterEffectTypeWheel = 17
	msoAnimFilterEffectTypeWipe = 18
End Enum

Enum MsoAnimFilterEffectSubtype
	msoAnimFilterEffectSubtypeNone = 0
	msoAnimFilterEffectSubtypeInVertical = 1
	msoAnimFilterEffectSubtypeOutVertical = 2
	msoAnimFilterEffectSubtypeInHorizontal = 3
	msoAnimFilterEffectSubtypeOutHorizontal = 4
	msoAnimFilterEffectSubtypeHorizontal = 5
	msoAnimFilterEffectSubtypeVertical = 6
	msoAnimFilterEffectSubtypeIn = 7
	msoAnimFilterEffectSubtypeOut = 8
	msoAnimFilterEffectSubtypeAcross = 9
	msoAnimFilterEffectSubtypeFromLeft = 10
	msoAnimFilterEffectSubtypeFromRight = 11
	msoAnimFilterEffectSubtypeFromTop = 12
	msoAnimFilterEffectSubtypeFromBottom = 13
	msoAnimFilterEffectSubtypeDownLeft = 14
	msoAnimFilterEffectSubtypeUpLeft = 15
	msoAnimFilterEffectSubtypeDownRight = 16
	msoAnimFilterEffectSubtypeUpRight = 17
	msoAnimFilterEffectSubtypeSpokes1 = 18
	msoAnimFilterEffectSubtypeSpokes2 = 19
	msoAnimFilterEffectSubtypeSpokes3 = 20
	msoAnimFilterEffectSubtypeSpokes4 = 21
	msoAnimFilterEffectSubtypeSpokes8 = 22
	msoAnimFilterEffectSubtypeLeft = 23
	msoAnimFilterEffectSubtypeRight = 24
	msoAnimFilterEffectSubtypeDown = 25
	msoAnimFilterEffectSubtypeUp = 26
End Enum

Class FilterEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Type() As MsoAnimFilterEffectType
	Property Let Type(ByVal RHS As MsoAnimFilterEffectType)
	Property Get Subtype() As MsoAnimFilterEffectSubtype
	Property Let Subtype(ByVal RHS As MsoAnimFilterEffectSubtype)
	Property Get Reveal() As Office.MsoTriState
	Property Let Reveal(ByVal RHS As Office.MsoTriState)
End Class

Class SetEffect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Property() As MsoAnimProperty
	Property Let Property(ByVal RHS As MsoAnimProperty)
	Property Get To() As Variant
	Property Let To(ByVal RHS As Variant)
End Class

Class CustomLayouts
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Variant) As CustomLayout
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Index As Long) As CustomLayout
	Function Paste(Optional ByVal Index As Long) As CustomLayout
End Class

Class CustomLayout
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Shapes() As Shapes
	Property Get HeadersFooters() As HeadersFooters
	Property Get Background() As ShapeRange
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Delete()
	Property Get Height() As Single
	Property Get Width() As Single
	Property Get Hyperlinks() As Hyperlinks
	Property Get Design() As Design
	Property Get TimeLine() As TimeLine
	Property Get SlideShowTransition() As SlideShowTransition
	Property Get MatchingName() As String
	Property Let MatchingName(ByVal RHS As String)
	Property Get Preserved() As Office.MsoTriState
	Property Let Preserved(ByVal RHS As Office.MsoTriState)
	Property Get Index() As Long
	Sub Select()
	Sub Cut()
	Sub Copy()
	Function Duplicate() As CustomLayout
	Sub MoveTo(ByVal toPos As Long)
	Property Get DisplayMasterShapes() As Office.MsoTriState
	Property Let DisplayMasterShapes(ByVal RHS As Office.MsoTriState)
	Property Get FollowMasterBackground() As Office.MsoTriState
	Property Let FollowMasterBackground(ByVal RHS As Office.MsoTriState)
	Property Get ThemeColorScheme() As Office.ThemeColorScheme
	Property Get CustomerData() As CustomerData
	Property Get Guides() As Guides
End Class

Enum PpRemoveDocInfoType
	ppRDIComments = 1
	ppRDIRemovePersonalInformation = 4
	ppRDIDocumentProperties = 8
	ppRDIDocumentWorkspace = 10
	ppRDIInkAnnotations = 11
	ppRDIPublishPath = 13
	ppRDIDocumentServerProperties = 14
	ppRDIDocumentManagementPolicy = 15
	ppRDIContentType = 16
	ppRDISlideUpdateInformation = 17
	ppRDIAtMentions = 18
	ppRDIAll = 99
End Enum

Enum PpCheckInVersionType
	ppCheckInMinorVersion = 0
	ppCheckInMajorVersion = 1
	ppCheckInOverwriteVersion = 2
End Enum

Enum MsoClickState
	msoClickStateAfterAllAnimations = -2
	msoClickStateBeforeAutomaticAnimations = -1
End Enum

Enum PpFixedFormatType
	ppFixedFormatTypeXPS = 1
	ppFixedFormatTypePDF = 2
End Enum

Enum PpFixedFormatIntent
	ppFixedFormatIntentScreen = 1
	ppFixedFormatIntentPrint = 2
End Enum

Class TableStyle
	Attribute Lib_Closed = True
	Property Get Name() As String
	Property Get Id() As String
End Class

Class CustomerData
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Id As String) As Office.CustomXMLPart
	Attribute Item.VB_UserMemId = 0
	Function Add() As Office.CustomXMLPart
	Sub Delete(ByVal Id As String)
End Class

Class Research
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Query(ByVal ServiceID As String, Optional ByRef QueryString As Variant, Optional ByRef QueryLanguage As Variant, Optional ByVal UseSelection As Boolean, Optional ByVal LaunchQuery As Boolean)
	Sub SetLanguagePair(ByRef Language1 As Variant, ByRef Language2 As Variant)
	Function IsResearchService(ByVal ServiceID As String) As Boolean
End Class

Class TableBackground
	Attribute Lib_Closed = True
	Property Get Fill() As FillFormat
	Property Get Picture() As PictureFormat
	Property Get Reflection() As Office.ReflectionFormat
	Property Get Shadow() As ShadowFormat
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
	Property Get WordArtFormat() As Office.MsoPresetTextEffect
	Property Let WordArtFormat(ByVal RHS As Office.MsoPresetTextEffect)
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

Class FileConverters
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As FileConverter
	Attribute Item.VB_UserMemId = 0
End Class

Class FileConverter
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get CanOpen() As Boolean
	Property Get CanSave() As Boolean
	Property Get ClassName() As String
	Property Get Creator() As FileConverters
	Property Get Extensions() As String
	Property Get FormatName() As String
	Property Get Name() As String
	Property Get Parent() As FileConverters
	Property Get Path() As String
	Property Get OpenFormat() As Long
	Property Get SaveFormat() As Long
End Class

Enum XlBackground
	xlBackgroundAutomatic = -4105
	xlBackgroundOpaque = 3
	xlBackgroundTransparent = 2
End Enum

Enum XlChartGallery
	xlBuiltIn = 21
	xlUserDefined = 22
	xlAnyGallery = 23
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

Enum XlDataLabelSeparator
	xlDataLabelSeparatorDefault = 1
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

Enum XlPictureAppearance
	xlPrinter = 2
	xlScreen = 1
End Enum

Enum XlCopyPictureFormat
	xlBitmap = 2
	xlPicture = -4147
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

Enum XlAxisType
	xlCategory = 1
	xlSeriesAxis = 3
	xlValue = 2
End Enum

Enum XlBarShape
	xlBox = 0
	xlPyramidToPoint = 1
	xlPyramidToMax = 2
	xlCylinder = 3
	xlConeToPoint = 4
	xlConeToMax = 5
End Enum

Enum XlBorderWeight
	xlHairline = 1
	xlMedium = -4138
	xlThick = 4
	xlThin = 2
End Enum

Enum XlCategoryType
	xlCategoryScale = 2
	xlTimeScale = 3
	xlAutomaticScale = -4105
End Enum

Enum XlChartElementPosition
	xlChartElementPositionAutomatic = -4105
	xlChartElementPositionCustom = -4114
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
End Enum

Enum XlOrientation
	xlDownward = -4170
	xlHorizontal = -4128
	xlUpward = -4171
	xlVertical = -4166
End Enum

Enum XlChartPictureType
	xlStackScale = 3
	xlStack = 2
	xlStretch = 1
End Enum

Enum XlChartSplitType
	xlSplitByPosition = 1
	xlSplitByPercentValue = 3
	xlSplitByCustomSplit = 4
	xlSplitByValue = 2
End Enum

Enum XlColorIndex
	xlColorIndexAutomatic = -4105
	xlColorIndexNone = -4142
End Enum

Enum XlConstants
	xlAutomatic = -4105
	xlCombination = -4111
	xlCustom = -4114
	xlBar = 2
	xlColumn = 3
	xl3DBar = -4099
	xl3DSurface = -4103
	xlDefaultAutoFormat = -1
	xlNone = -4142
	xlAbove = 0
	xlBelow = 1
	xlBoth = 1
	xlBottom = -4107
	xlCenter = -4108
	xlChecker = 9
	xlCircle = 8
	xlCorner = 2
	xlCrissCross = 16
	xlCross = 4
	xlDiamond = 2
	xlDistributed = -4117
	xlFill = 5
	xlFixedValue = 1
	xlGeneral = 1
	xlGray16 = 17
	xlGray25 = -4124
	xlGray50 = -4125
	xlGray75 = -4126
	xlGray8 = 18
	xlGrid = 15
	xlHigh = -4127
	xlInside = 2
	xlJustify = -4130
	xlLeft = -4131
	xlLightDown = 13
	xlLightHorizontal = 11
	xlLightUp = 14
	xlLightVertical = 12
	xlLow = -4134
	xlMaximum = 2
	xlMinimum = 4
	xlMinusValues = 3
	xlNextToAxis = 4
	xlOpaque = 3
	xlOutside = 3
	xlPercent = 2
	xlPlus = 9
	xlPlusValues = 2
	xlRight = -4152
	xlScale = 3
	xlSemiGray75 = 10
	xlShowLabel = 4
	xlShowLabelAndPercent = 5
	xlShowPercent = 3
	xlShowValue = 2
	xlSingle = 2
	xlSolid = 1
	xlSquare = 1
	xlStar = 5
	xlStError = 4
	xlTop = -4160
	xlTransparent = 2
	xlTriangle = 3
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

Enum XlDataLabelsType
	xlDataLabelsShowNone = -4142
	xlDataLabelsShowValue = 2
	xlDataLabelsShowPercent = 3
	xlDataLabelsShowLabel = 4
	xlDataLabelsShowLabelAndPercent = 5
	xlDataLabelsShowBubbleSizes = 6
End Enum

Enum XlDisplayBlanksAs
	xlInterpolated = 3
	xlNotPlotted = 1
	xlZero = 2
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

Enum XlEndStyleCap
	xlCap = 1
	xlNoCap = 2
End Enum

Enum XlErrorBarDirection
	xlChartX = -4168
	xlChartY = 1
End Enum

Enum XlErrorBarInclude
	xlErrorBarIncludeBoth = 1
	xlErrorBarIncludeMinusValues = 3
	xlErrorBarIncludeNone = -4142
	xlErrorBarIncludePlusValues = 2
End Enum

Enum XlErrorBarType
	xlErrorBarTypeCustom = -4114
	xlErrorBarTypeFixedValue = 1
	xlErrorBarTypePercent = 2
	xlErrorBarTypeStDev = -4155
	xlErrorBarTypeStError = 4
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

Enum XlLegendPosition
	xlLegendPositionBottom = -4107
	xlLegendPositionCorner = 2
	xlLegendPositionLeft = -4131
	xlLegendPositionRight = -4152
	xlLegendPositionTop = -4160
	xlLegendPositionCustom = -4161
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

Enum XlPivotFieldOrientation
	xlColumnField = 2
	xlDataField = 4
	xlHidden = 0
	xlPageField = 3
	xlRowField = 1
End Enum

Enum XlReadingOrder
	xlContext = -5002
	xlLTR = -5003
	xlRTL = -5004
End Enum

Enum XlRowCol
	xlColumns = 2
	xlRows = 1
End Enum

Enum XlScaleType
	xlScaleLinear = -4132
	xlScaleLogarithmic = -4133
End Enum

Enum XlSizeRepresents
	xlSizeIsWidth = 2
	xlSizeIsArea = 1
End Enum

Enum XlTickLabelOrientation
	xlTickLabelOrientationAutomatic = -4105
	xlTickLabelOrientationDownward = -4170
	xlTickLabelOrientationHorizontal = -4128
	xlTickLabelOrientationUpward = -4171
	xlTickLabelOrientationVertical = -4166
End Enum

Enum XlTickLabelPosition
	xlTickLabelPositionHigh = -4127
	xlTickLabelPositionLow = -4134
	xlTickLabelPositionNextToAxis = 4
	xlTickLabelPositionNone = -4142
End Enum

Enum XlTickMark
	xlTickMarkCross = 4
	xlTickMarkInside = 2
	xlTickMarkNone = -4142
	xlTickMarkOutside = 3
End Enum

Enum XlTimeUnit
	xlDays = 0
	xlMonths = 1
	xlYears = 2
End Enum

Enum XlTrendlineType
	xlExponential = 5
	xlLinear = -4132
	xlLogarithmic = -4133
	xlMovingAvg = 6
	xlPolynomial = 3
	xlPower = 4
End Enum

Enum XlUnderlineStyle
	xlUnderlineStyleDouble = -4119
	xlUnderlineStyleDoubleAccounting = 5
	xlUnderlineStyleNone = -4142
	xlUnderlineStyleSingle = 2
	xlUnderlineStyleSingleAccounting = 4
End Enum

Enum XlVAlign
	xlVAlignBottom = -4107
	xlVAlignCenter = -4108
	xlVAlignDistributed = -4117
	xlVAlignJustify = -4130
	xlVAlignTop = -4160
End Enum

Class Axes
	Attribute Lib_Closed = True
	Property Get Count() As Long
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
	Function Item(ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As Axis
	Function [_NewEnum]() As Any
	Function [_Default](ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As Axis
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Axis
	Attribute Lib_Closed = True
	Property Get AxisBetweenCategories() As Boolean
	Property Let AxisBetweenCategories(ByVal RHS As Boolean)
	Property Get AxisGroup() As XlAxisGroup
	Property Get AxisTitle() As AxisTitle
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
	Property Get LogBase() As Double
	Property Let LogBase(ByVal RHS As Double)
	Property Get TickLabelSpacingIsAuto() As Boolean
	Property Let TickLabelSpacingIsAuto(ByVal RHS As Boolean)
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
	Property Get Border() As ChartBorder
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
	Property Get CategorySortOrder() As XlCategorySortOrder
	Property Let CategorySortOrder(ByVal RHS As XlCategorySortOrder)
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class AxisTitle
	Attribute Lib_Closed = True
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As ChartCharacters
	Property Get Font() As ChartFont
	Attribute Font.VB_MemberFlags = "40"
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get HorizontalAlignment() As Variant
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Orientation() As Variant
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get VerticalAlignment() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoScaleFont() As Variant
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Parent() As Object
	Function Select() As Variant
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Height() As Double
	Property Get Width() As Double
	Property Let Formula(ByVal RHS As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class Chart
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Sub ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant)
	Property Get ChartType() As Office.XlChartType
	Property Let ChartType(ByVal RHS As Office.XlChartType)
	Property Get HasDataTable() As Boolean
	Property Let HasDataTable(ByVal RHS As Boolean)
	Sub ApplyCustomType(ByVal ChartType As Office.XlChartType, Optional ByVal TypeName As Variant)
	Attribute ApplyCustomType.VB_MemberFlags = "40"
	Sub GetChartElement(ByVal X As Long, ByVal Y As Long, ByRef ElementID As Long, ByRef Arg1 As Long, ByRef Arg2 As Long)
	Sub SetSourceData(ByVal Source As String, Optional ByVal PlotBy As Variant)
	Property Get PlotBy() As XlRowCol
	Property Let PlotBy(ByVal RHS As XlRowCol)
	Sub AutoFormat(ByVal Gallery As Long, Optional ByVal Format As Variant)
	Attribute AutoFormat.VB_MemberFlags = "40"
	Sub SetBackgroundPicture(ByVal FileName As String)
	Property Get DataTable() As DataTable
	Sub Paste(Optional ByVal Type As Variant)
	Property Get BarShape() As XlBarShape
	Property Let BarShape(ByVal RHS As XlBarShape)
	Sub SetDefaultChart(ByVal Name As Variant)
	Sub ApplyChartTemplate(ByVal FileName As String)
	Sub SaveChartTemplate(ByVal FileName As String)
	Property Get SideWall() As Walls
	Property Get BackWall() As Walls
	Property Get ChartStyle() As Variant
	Property Let ChartStyle(ByVal RHS As Variant)
	Sub ClearToMatchStyle()
	Property Get HasPivotFields() As Boolean
	Property Let HasPivotFields(ByVal RHS As Boolean)
	Attribute HasPivotFields.VB_MemberFlags = "40"
	Property Let ShowDataLabelsOverMaximum(ByVal RHS As Boolean)
	Property Get ShowDataLabelsOverMaximum() As Boolean
	Sub ApplyLayout(ByVal Layout As Long, Optional ByVal ChartType As Variant)
	Sub Refresh()
	Property Get ChartData() As ChartData
	Property Get Shapes() As Shapes
	Property Get Creator() As Long
	Property Get Area3DGroup() As ChartGroup
	Attribute Area3DGroup.VB_MemberFlags = "40"
	Function AreaGroups(Optional ByVal Index As Variant) As Object
	Attribute AreaGroups.VB_MemberFlags = "40"
	Property Get Bar3DGroup() As ChartGroup
	Attribute Bar3DGroup.VB_MemberFlags = "40"
	Function BarGroups(Optional ByVal Index As Variant) As Object
	Attribute BarGroups.VB_MemberFlags = "40"
	Property Get Column3DGroup() As ChartGroup
	Attribute Column3DGroup.VB_MemberFlags = "40"
	Function ColumnGroups(Optional ByVal Index As Variant) As Object
	Attribute ColumnGroups.VB_MemberFlags = "40"
	Property Get Line3DGroup() As ChartGroup
	Attribute Line3DGroup.VB_MemberFlags = "40"
	Function LineGroups(Optional ByVal Index As Variant) As Object
	Attribute LineGroups.VB_MemberFlags = "40"
	Property Get Pie3DGroup() As ChartGroup
	Attribute Pie3DGroup.VB_MemberFlags = "40"
	Function PieGroups(Optional ByVal Index As Variant) As Object
	Attribute PieGroups.VB_MemberFlags = "40"
	Function DoughnutGroups(Optional ByVal Index As Variant) As Object
	Attribute DoughnutGroups.VB_MemberFlags = "40"
	Function RadarGroups(Optional ByVal Index As Variant) As Object
	Attribute RadarGroups.VB_MemberFlags = "40"
	Property Get SurfaceGroup() As ChartGroup
	Attribute SurfaceGroup.VB_MemberFlags = "40"
	Function XYGroups(Optional ByVal Index As Variant) As Object
	Attribute XYGroups.VB_MemberFlags = "40"
	Property Get Application() As Application
	Sub [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant)
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Property Let AutoScaling(ByVal RHS As Boolean)
	Property Get AutoScaling() As Boolean
	Function Axes(Optional ByVal Type As Variant, Optional ByVal AxisGroup As XlAxisGroup) As Object
	Property Get ChartArea() As ChartArea
	Function ChartGroups(Optional ByVal Index As Variant) As Object
	Property Get ChartTitle() As ChartTitle
	Sub ChartWizard(Optional ByVal Source As Variant, Optional ByVal Gallery As Variant, Optional ByVal Format As Variant, Optional ByVal PlotBy As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal SeriesLabels As Variant, Optional ByVal HasLegend As Variant, Optional ByVal Title As Variant, Optional ByVal CategoryTitle As Variant, Optional ByVal ValueTitle As Variant, Optional ByVal ExtraTitle As Variant)
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
	Sub CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat, Optional ByVal Size As XlPictureAppearance)
	Property Get Corners() As Corners
	Attribute Corners.VB_MemberFlags = "40"
	Sub Delete()
	Property Get DepthPercent() As Long
	Property Let DepthPercent(ByVal RHS As Long)
	Property Get DisplayBlanksAs() As XlDisplayBlanksAs
	Property Let DisplayBlanksAs(ByVal RHS As XlDisplayBlanksAs)
	Property Get Elevation() As Long
	Property Let Elevation(ByVal RHS As Long)
	Function Export(ByVal FileName As String, Optional ByVal FilterName As Variant, Optional ByVal Interactive As Variant) As Boolean
	Property Get Floor() As Floor
	Property Get GapDepth() As Long
	Property Let GapDepth(ByVal RHS As Long)
	Property Get HasAxis(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant) As Variant
	Property Let HasAxis(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant, Optional ByVal RHS As Variant)
	Property Get HasLegend() As Boolean
	Property Let HasLegend(ByVal RHS As Boolean)
	Property Get HasTitle() As Boolean
	Property Let HasTitle(ByVal RHS As Boolean)
	Property Get HeightPercent() As Long
	Property Let HeightPercent(ByVal RHS As Long)
	Property Get Legend() As Legend
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Perspective() As Long
	Property Let Perspective(ByVal RHS As Long)
	Property Get PlotArea() As PlotArea
	Property Get PlotVisibleOnly() As Boolean
	Property Let PlotVisibleOnly(ByVal RHS As Boolean)
	Property Get RightAngleAxes() As Variant
	Property Let RightAngleAxes(ByVal RHS As Variant)
	Property Get Rotation() As Variant
	Property Let Rotation(ByVal RHS As Variant)
	Sub Select(Optional ByVal Replace As Variant)
	Function SeriesCollection(Optional ByVal Index As Variant) As Object
	Sub SetElement(ByVal Element As Office.MsoChartElementType)
	Property Get Subtype() As Long
	Property Let Subtype(ByVal RHS As Long)
	Attribute Subtype.VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Attribute Type.VB_MemberFlags = "40"
	Property Get Walls() As Walls
	Property Get Format() As ChartFormat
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
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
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
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class ChartBorder
	Attribute Lib_Closed = True
	Property Let Color(ByVal RHS As Variant)
	Property Get Color() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let LineStyle(ByVal RHS As Variant)
	Property Get LineStyle() As Variant
	Property Let Weight(ByVal RHS As Variant)
	Property Get Weight() As Variant
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
End Class

Class ChartCharacters
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Count() As Long
	Function Delete() As Variant
	Property Get Font() As ChartFont
	Function Insert(ByVal String As String) As Variant
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get PhoneticCharacters() As String
	Property Let PhoneticCharacters(ByVal RHS As String)
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Class ChartArea
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Function Clear() As Variant
	Function ClearContents() As Variant
	Function Copy() As Variant
	Property Get Font() As ChartFont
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
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Class ChartColorFormat
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get SchemeColor() As Long
	Property Let SchemeColor(ByVal RHS As Long)
	Property Get [_Default]() As Long
	Attribute [_Default].VB_UserMemId = 0
	Property Get Type() As Long
	Property Get Creator() As Long
	Property Get Application() As Application
	Property Get RGB() As Long
End Class

Class ChartData
	Attribute Lib_Closed = True
	Property Get Workbook() As Object
	Sub Activate()
	Property Get IsLinked() As Boolean
	Sub BreakLink()
	Sub ActivateChartDataWindow()
End Class

Class ChartFillFormat
	Attribute Lib_Closed = True
	Sub Solid()
	Sub UserTextured(ByVal TextureFile As String)
	Property Get BackColor() As ChartColorFormat
	Property Get ForeColor() As ChartColorFormat
	Property Get GradientDegree() As Single
	Property Get TextureName() As String
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
	Sub OneColorGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long, ByVal Degree As Single)
	Property Get GradientColorType() As Office.MsoGradientColorType
	Property Get GradientStyle() As Office.MsoGradientStyle
	Property Get GradientVariant() As Long
	Property Get Pattern() As Office.MsoPatternType
	Sub Patterned(ByVal Pattern As Office.MsoPatternType)
	Sub PresetGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long, ByVal PresetGradientType As Office.MsoPresetGradientType)
	Property Get PresetGradientType() As Office.MsoPresetGradientType
	Property Get PresetTexture() As Office.MsoPresetTexture
	Sub PresetTextured(ByVal PresetTexture As Office.MsoPresetTexture)
	Property Get TextureType() As Office.MsoTextureType
	Sub TwoColorGradient(ByVal Style As Office.MsoGradientStyle, ByVal Variant As Long)
	Property Get Type() As Office.MsoFillType
	Sub UserPicture(Optional ByVal PictureFile As Variant, Optional ByVal PictureFormat As Variant, Optional ByVal PictureStackUnit As Variant, Optional ByVal PicturePlacement As Variant)
	Property Get Visible() As Office.MsoTriState
	Property Let Visible(ByVal RHS As Office.MsoTriState)
End Class

Class ChartFormat
	Attribute Lib_Closed = True
	Property Get Fill() As FillFormat
	Property Get Glow() As Office.GlowFormat
	Property Get Line() As LineFormat
	Property Get Parent() As Object
	Property Get PictureFormat() As PictureFormat
	Property Get Shadow() As ShadowFormat
	Property Get SoftEdge() As Office.SoftEdgeFormat
	Property Get TextFrame2() As TextFrame2
	Property Get ThreeD() As ThreeDFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
End Class

Class ChartGroup
	Attribute Lib_Closed = True
	Property Get DownBars() As DownBars
	Property Get DropLines() As DropLines
	Property Let HasDropLines(ByVal RHS As Boolean)
	Property Get HasDropLines() As Boolean
	Property Let HasHiLoLines(ByVal RHS As Boolean)
	Property Get HasHiLoLines() As Boolean
	Property Let HasRadarAxisLabels(ByVal RHS As Boolean)
	Property Get HasRadarAxisLabels() As Boolean
	Property Let HasSeriesLines(ByVal RHS As Boolean)
	Property Get HasSeriesLines() As Boolean
	Property Let HasUpDownBars(ByVal RHS As Boolean)
	Property Get HasUpDownBars() As Boolean
	Property Get HiLoLines() As HiLoLines
	Function SeriesCollection(Optional ByVal Index As Variant) As Object
	Property Get SeriesLines() As SeriesLines
	Property Get UpBars() As UpBars
	Property Let VaryByCategories(ByVal RHS As Boolean)
	Property Get VaryByCategories() As Boolean
	Property Get SizeRepresents() As XlSizeRepresents
	Property Let SizeRepresents(ByVal RHS As XlSizeRepresents)
	Property Let ShowNegativeBubbles(ByVal RHS As Boolean)
	Property Get ShowNegativeBubbles() As Boolean
	Property Let SplitType(ByVal RHS As XlChartSplitType)
	Property Get SplitType() As XlChartSplitType
	Property Get SplitValue() As Variant
	Property Let SplitValue(ByVal RHS As Variant)
	Property Get Has3DShading() As Boolean
	Property Let Has3DShading(ByVal RHS As Boolean)
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
	Property Get AxisGroup() As XlAxisGroup
	Property Let AxisGroup(ByVal RHS As XlAxisGroup)
	Property Get BubbleScale() As Long
	Property Let BubbleScale(ByVal RHS As Long)
	Property Get DoughnutHoleSize() As Long
	Property Let DoughnutHoleSize(ByVal RHS As Long)
	Property Get FirstSliceAngle() As Long
	Property Let FirstSliceAngle(ByVal RHS As Long)
	Property Get GapWidth() As Long
	Property Let GapWidth(ByVal RHS As Long)
	Property Get Index() As Long
	Property Get Overlap() As Long
	Property Let Overlap(ByVal RHS As Long)
	Property Get RadarAxisLabels() As TickLabels
	Property Get Subtype() As Long
	Property Let Subtype(ByVal RHS As Long)
	Attribute Subtype.VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Attribute Type.VB_MemberFlags = "40"
	Property Get SecondPlotSize() As Long
	Property Let SecondPlotSize(ByVal RHS As Long)
	Function CategoryCollection(Optional ByVal Index As Variant) As Object
	Function FullCategoryCollection(Optional ByVal Index As Variant) As Object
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
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ChartGroup
	Function [_NewEnum]() As Any
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Class ChartTitle
	Attribute Lib_Closed = True
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As ChartCharacters
	Property Get Font() As ChartFont
	Attribute Font.VB_MemberFlags = "40"
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get HorizontalAlignment() As Variant
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Orientation() As Variant
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get VerticalAlignment() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoScaleFont() As Variant
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Parent() As Object
	Function Select() As Variant
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Height() As Double
	Property Get Width() As Double
	Property Let Formula(ByVal RHS As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class Corners
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get Name() As String
	Attribute Name.VB_MemberFlags = "40"
	Function Select() As Variant
	Attribute Select.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Class DataLabel
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As ChartCharacters
	Property Get Font() As ChartFont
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
	Property Get Creator() As Long
	Property Get Application() As Application
	Property Get [_Height]() As Double
	Attribute [_Height].VB_MemberFlags = "40"
	Property Get [_Width]() As Double
	Attribute [_Width].VB_MemberFlags = "40"
	Property Let Formula(ByVal RHS As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Property Get ShowRange() As Boolean
	Property Let ShowRange(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class DataLabels
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Font() As ChartFont
	Attribute Font.VB_MemberFlags = "40"
	Property Get HorizontalAlignment() As Variant
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get Orientation() As Variant
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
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
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function [_Default](ByVal Index As Variant) As DataLabel
	Attribute [_Default].VB_UserMemId = 0
	Sub Propagate(ByVal Index As Variant)
	Property Get ShowRange() As Boolean
	Property Let ShowRange(ByVal RHS As Boolean)
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class DataTable
	Attribute Lib_Closed = True
	Property Let ShowLegendKey(ByVal RHS As Boolean)
	Property Get ShowLegendKey() As Boolean
	Property Let HasBorderHorizontal(ByVal RHS As Boolean)
	Property Get HasBorderHorizontal() As Boolean
	Property Let HasBorderVertical(ByVal RHS As Boolean)
	Property Get HasBorderVertical() As Boolean
	Property Let HasBorderOutline(ByVal RHS As Boolean)
	Property Get HasBorderOutline() As Boolean
	Property Get Border() As ChartBorder
	Property Get Font() As ChartFont
	Sub Select()
	Sub Delete()
	Property Get Parent() As Object
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Class DisplayUnitLabel
	Attribute Lib_Closed = True
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As ChartCharacters
	Property Get Font() As ChartFont
	Attribute Font.VB_MemberFlags = "40"
	Property Let HorizontalAlignment(ByVal RHS As Variant)
	Property Get HorizontalAlignment() As Variant
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Let Orientation(ByVal RHS As Variant)
	Property Get Orientation() As Variant
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Let VerticalAlignment(ByVal RHS As Variant)
	Property Get VerticalAlignment() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoScaleFont() As Variant
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Parent() As Object
	Function Select() As Variant
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get Height() As Double
	Property Get Width() As Double
	Property Let Formula(ByVal RHS As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class DownBars
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Attribute Fill.VB_MemberFlags = "40"
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class DropLines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function Delete() As Variant
	Function Select() As Variant
End Class

Class ErrorBars
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As ChartBorder
	Function Delete() As Variant
	Function ClearFormats() As Variant
	Property Get EndStyle() As XlEndStyleCap
	Property Let EndStyle(ByVal RHS As XlEndStyleCap)
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class Floor
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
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
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Class ChartFont
	Attribute Lib_Closed = True
	Property Let Background(ByVal RHS As Variant)
	Property Get Background() As Variant
	Property Let Bold(ByVal RHS As Variant)
	Property Get Bold() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get Color() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let FontStyle(ByVal RHS As Variant)
	Property Get FontStyle() As Variant
	Property Let Italic(ByVal RHS As Variant)
	Property Get Italic() As Variant
	Property Let Name(ByVal RHS As Variant)
	Property Get Name() As Variant
	Property Let OutlineFont(ByVal RHS As Variant)
	Property Get OutlineFont() As Variant
	Attribute OutlineFont.VB_MemberFlags = "40"
	Property Let Shadow(ByVal RHS As Variant)
	Property Get Shadow() As Variant
	Attribute Shadow.VB_MemberFlags = "40"
	Property Let Size(ByVal RHS As Variant)
	Property Get Size() As Variant
	Property Let Strikethrough(ByVal RHS As Variant)
	Property Get Strikethrough() As Variant
	Property Let Subscript(ByVal RHS As Variant)
	Property Get Subscript() As Variant
	Property Let Superscript(ByVal RHS As Variant)
	Property Get Superscript() As Variant
	Property Let Underline(ByVal RHS As Variant)
	Property Get Underline() As Variant
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
End Class

Class Gridlines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Function Delete() As Variant
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class HiLoLines
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Border() As ChartBorder
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function Delete() As Variant
	Function Select() As Variant
End Class

Class Interior
	Attribute Lib_Closed = True
	Property Let Color(ByVal RHS As Variant)
	Property Get Color() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let InvertIfNegative(ByVal RHS As Variant)
	Property Get InvertIfNegative() As Variant
	Property Let Pattern(ByVal RHS As Variant)
	Property Get Pattern() As Variant
	Property Let PatternColor(ByVal RHS As Variant)
	Property Get PatternColor() As Variant
	Property Let PatternColorIndex(ByVal RHS As Variant)
	Property Get PatternColorIndex() As Variant
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
End Class

Class LeaderLines
	Attribute Lib_Closed = True
	Sub Select()
	Property Get Border() As ChartBorder
	Sub Delete()
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Application() As Application
End Class

Class Legend
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Font() As ChartFont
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
	Property Get Creator() As Long
	Property Get Application() As Application
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class LegendEntries
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As LegendEntry
	Function [_NewEnum]() As Any
	Property Get Creator() As Long
	Property Get Application() As Application
	Function [_Default](ByVal Index As Variant) As LegendEntry
	Attribute [_Default].VB_UserMemId = 0
End Class

Class LegendEntry
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Function Delete() As Variant
	Property Get Font() As ChartFont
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
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Class LegendKey
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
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
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
	Property Get Application() As Application
	Property Get PictureUnit() As Long
	Property Let PictureUnit(ByVal RHS As Long)
	Attribute PictureUnit.VB_MemberFlags = "40"
End Class

Class PlotArea
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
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
	Property Get Creator() As Long
	Property Get Application() As Application
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class Point
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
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
	Property Get Has3DEffect() As Boolean
	Property Let Has3DEffect(ByVal RHS As Boolean)
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
	Property Get Application() As Application
	Function [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant) As Variant
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Function ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant) As Variant
	Property Get PictureUnit() As Long
	Property Let PictureUnit(ByVal RHS As Long)
	Attribute PictureUnit.VB_MemberFlags = "40"
	Property Get Name() As String
	Property Get Height() As Double
	Property Get Width() As Double
	Property Get Left() As Double
	Property Get Top() As Double
	Function PieSliceLocation(ByVal loc As XlPieSliceLocation, Optional ByVal Index As XlPieSliceIndex) As Double
	Property Get IsTotal() As Boolean
	Property Let IsTotal(ByVal RHS As Boolean)
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class Points
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As Point
	Function [_NewEnum]() As Any
	Property Get Creator() As Long
	Property Get Application() As Application
	Function [_Default](ByVal Index As Long) As Point
	Attribute [_Default].VB_UserMemId = 0
End Class

Class Series
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get AxisGroup() As XlAxisGroup
	Property Let AxisGroup(ByVal RHS As XlAxisGroup)
	Property Get Border() As ChartBorder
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
	Property Get PlotOrder() As Long
	Property Let PlotOrder(ByVal RHS As Long)
	Function Points(Optional ByVal Index As Variant) As Object
	Function Select() As Variant
	Property Get Smooth() As Boolean
	Property Let Smooth(ByVal RHS As Boolean)
	Function Trendlines(Optional ByVal Index As Variant) As Object
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Property Get ChartType() As Office.XlChartType
	Property Let ChartType(ByVal RHS As Office.XlChartType)
	Sub ApplyCustomType(ByVal ChartType As Office.XlChartType)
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
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
	Property Get Application() As Application
	Function [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant) As Variant
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Function ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant) As Variant
	Property Get PictureUnit() As Long
	Property Let PictureUnit(ByVal RHS As Long)
	Attribute PictureUnit.VB_MemberFlags = "40"
	Property Get PlotColorIndex() As Long
	Property Get InvertColor() As Long
	Property Let InvertColor(ByVal RHS As Long)
	Property Get InvertColorIndex() As XlColorIndex
	Property Let InvertColorIndex(ByVal RHS As XlColorIndex)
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
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class SeriesCollection
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Extend(ByVal Source As Variant, Optional ByVal Rowcol As Variant, Optional ByVal CategoryLabels As Variant) As Variant
	Function Item(ByVal Index As Variant) As Series
	Function [_NewEnum]() As Any
	Function NewSeries() As Series
	Property Get Creator() As Long
	Property Get Application() As Application
	Function Add(ByVal Source As Variant, Optional ByVal Rowcol As XlRowCol, Optional ByVal SeriesLabels As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal Replace As Variant) As Series
	Function [_Default](ByVal Index As Variant) As Series
	Attribute [_Default].VB_UserMemId = 0
End Class

Class SeriesLines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Function Delete() As Variant
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class TickLabels
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Function Delete() As Variant
	Property Get Font() As ChartFont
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
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Depth() As Long
	Property Get Offset() As Long
	Property Let Offset(ByVal RHS As Long)
	Property Get MultiLevel() As Boolean
	Property Let MultiLevel(ByVal RHS As Boolean)
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Property Get Alignment() As Long
	Property Let Alignment(ByVal RHS As Long)
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
End Class

Class Trendline
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Function ClearFormats() As Variant
	Property Get DataLabel() As DataLabel
	Function Delete() As Variant
	Property Get DisplayEquation() As Boolean
	Property Let DisplayEquation(ByVal RHS As Boolean)
	Property Get DisplayRSquared() As Boolean
	Property Let DisplayRSquared(ByVal RHS As Boolean)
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
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Backward2() As Double
	Property Let Backward2(ByVal RHS As Double)
	Property Get Forward2() As Double
	Property Let Forward2(ByVal RHS As Double)
	Property Get Application() As Application
	Property Get Backward() As Long
	Property Let Backward(ByVal RHS As Long)
	Attribute Backward.VB_MemberFlags = "40"
	Property Get Forward() As Long
	Property Let Forward(ByVal RHS As Long)
	Attribute Forward.VB_MemberFlags = "40"
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class Trendlines
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Function Add(Optional ByVal Type As XlTrendlineType, Optional ByVal Order As Variant, Optional ByVal Period As Variant, Optional ByVal Forward As Variant, Optional ByVal Backward As Variant, Optional ByVal Intercept As Variant, Optional ByVal DisplayEquation As Variant, Optional ByVal DisplayRSquared As Variant, Optional ByVal Name As Variant) As Trendline
	Property Get Count() As Long
	Function Item(Optional ByVal Index As Variant) As Trendline
	Function [_NewEnum]() As Any
	Property Get Creator() As Long
	Property Get Application() As Application
	Function [_Default](Optional ByVal Index As Variant) As Trendline
	Attribute [_Default].VB_UserMemId = 0
End Class

Class UpBars
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Attribute Border.VB_MemberFlags = "40"
	Function Delete() As Variant
	Property Get Interior() As Interior
	Attribute Interior.VB_MemberFlags = "40"
	Property Get Fill() As ChartFillFormat
	Property Get Format() As ChartFormat
	Property Get Creator() As Long
	Property Get Application() As Application
	Function GetProperty(ByVal Id As String) As Variant
	Sub SetProperty(ByVal Id As String, ByVal Value As Variant)
End Class

Class Walls
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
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
	Property Get Creator() As Long
	Property Get Application() As Application
End Class

Enum PpResampleMediaProfile
	ppResampleMediaProfileCustom = 1
	ppResampleMediaProfileSmall = 2
	ppResampleMediaProfileSmaller = 3
	ppResampleMediaProfileSmallest = 4
End Enum

Enum PpMediaTaskStatus
	ppMediaTaskStatusNone = 0
	ppMediaTaskStatusInProgress = 1
	ppMediaTaskStatusQueued = 2
	ppMediaTaskStatusDone = 3
	ppMediaTaskStatusFailed = 4
End Enum

Class MediaFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Volume() As Single
	Property Let Volume(ByVal RHS As Single)
	Property Get Muted() As Boolean
	Property Let Muted(ByVal RHS As Boolean)
	Property Get Length() As Long
	Property Get StartPoint() As Long
	Property Let StartPoint(ByVal RHS As Long)
	Property Get EndPoint() As Long
	Property Let EndPoint(ByVal RHS As Long)
	Property Get FadeInDuration() As Long
	Property Let FadeInDuration(ByVal RHS As Long)
	Property Get FadeOutDuration() As Long
	Property Let FadeOutDuration(ByVal RHS As Long)
	Property Get MediaBookmarks() As MediaBookmarks
	Sub SetDisplayPicture(ByVal Position As Long)
	Sub SetDisplayPictureFromFile(ByVal FilePath As String)
	Sub Resample(Optional ByVal Trim As Boolean, Optional ByVal SampleHeight As Long, Optional ByVal SampleWidth As Long, Optional ByVal VideoFrameRate As Long, Optional ByVal AudioSamplingRate As Long, Optional ByVal VideoBitRate As Long)
	Sub ResampleFromProfile(Optional ByVal profile As PpResampleMediaProfile)
	Property Get ResamplingStatus() As PpMediaTaskStatus
	Property Get IsLinked() As Boolean
	Property Get IsEmbedded() As Boolean
	Property Get AudioSamplingRate() As Long
	Property Get VideoFrameRate() As Long
	Property Get SampleHeight() As Long
	Property Get SampleWidth() As Long
	Property Get VideoCompressionType() As String
	Property Get AudioCompressionType() As String
End Class

Class SectionProperties
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Name(ByVal sectionIndex As Long) As String
	Sub Rename(ByVal sectionIndex As Long, ByVal sectionName As String)
	Function SlidesCount(ByVal sectionIndex As Long) As Long
	Function FirstSlide(ByVal sectionIndex As Long) As Long
	Function AddBeforeSlide(ByVal SlideIndex As Long, ByVal sectionName As String) As Long
	Function AddSection(ByVal sectionIndex As Long, Optional ByVal sectionName As Variant) As Long
	Sub Move(ByVal sectionIndex As Long, ByVal toPos As Long)
	Sub Delete(ByVal sectionIndex As Long, ByVal deleteSlides As Boolean)
	Function SectionID(ByVal sectionIndex As Long) As String
End Class

Enum PpPlayerState
	ppPlaying = 0
	ppPaused = 1
	ppStopped = 2
	ppNotReady = 3
End Enum

Class Player
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Play()
	Sub Pause()
	Sub Stop()
	Sub GoToNextBookmark()
	Sub GoToPreviousBookmark()
	Property Get CurrentPosition() As Long
	Property Let CurrentPosition(ByVal RHS As Long)
	Property Get State() As PpPlayerState
End Class

Class ResampleMediaTask
	Attribute Lib_Closed = True
	Property Get profile() As PpResampleMediaProfile
	Property Get IsLinked() As Boolean
	Property Get IsEmbedded() As Boolean
	Property Get AudioSamplingRate() As Long
	Property Get VideoFrameRate() As Long
	Property Get SampleHeight() As Long
	Property Get SampleWidth() As Long
	Property Get ContainerType() As String
	Property Get VideoCompressionType() As String
	Property Get AudioCompressionType() As String
	Property Get Shape() As Shape
End Class

Class ResampleMediaTasks
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As ResampleMediaTask
	Attribute Item.VB_UserMemId = 0
	Sub Pause()
	Sub Cancel()
	Sub Resume()
	Property Get PercentComplete() As Long
End Class

Class MediaBookmark
	Attribute Lib_Closed = True
	Property Get Index() As Long
	Property Get Name() As String
	Property Get Position() As Long
	Sub Delete()
End Class

Class MediaBookmarks
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As MediaBookmark
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Position As Long, ByVal Name As String) As MediaBookmark
End Class

Class Coauthoring
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get MergeMode() As Boolean
	Property Get FavorServerEditsDuringMerge() As Boolean
	Property Let FavorServerEditsDuringMerge(ByVal RHS As Boolean)
	Sub EndReview()
	Property Get PendingUpdates() As Boolean
	Property Get CoauthorCount() As Long
	Attribute CoauthorCount.VB_MemberFlags = "40"
End Class

Class Broadcast
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Start(ByVal serverUrl As String)
	Sub End()
	Property Get AttendeeUrl() As String
	Property Get IsBroadcasting() As Boolean
	Sub Pause()
	Sub Resume()
	Sub AddMeetingNotes(ByVal notesUrl As String, ByVal notesWacUrl As String)
	Property Get State() As Office.MsoBroadcastState
	Property Get Capabilities() As Long
	Property Get SessionID() As String
	Property Get PresenterServiceUrl() As String
End Class

Enum XlPieSliceLocation
	xlHorizontalCoordinate = 1
	xlVerticalCoordinate = 2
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

Enum PpProtectedViewCloseReason
	ppProtectedViewCloseNormal = 0
	ppProtectedViewCloseEdit = 1
	ppProtectedViewCloseForced = 2
End Enum

Class ProtectedViewWindows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As ProtectedViewWindow
	Attribute Item.VB_UserMemId = 0
	Function Open(ByVal FileName As String, Optional ByVal ReadPassword As String, Optional ByVal OpenAndRepair As Office.MsoTriState) As ProtectedViewWindow
End Class

Class ProtectedViewWindow
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Presentation() As Presentation
	Property Get Active() As Office.MsoTriState
	Property Get WindowState() As PpWindowState
	Property Let WindowState(ByVal RHS As PpWindowState)
	Property Get Caption() As String
	Attribute Caption.VB_UserMemId = 0
	Property Get SourcePath() As String
	Property Get SourceName() As String
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Sub Activate()
	Sub Close()
	Function Edit(Optional ByVal ModifyPassword As String) As Presentation
	Property Get HWND() As Long
	Attribute HWND.VB_MemberFlags = "1"
End Class

Class FullSeriesCollection
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Series
	Function [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Variant) As Series
	Attribute [_Default].VB_UserMemId = 0
End Class

Class ChartCategory
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get IsFiltered() As Boolean
	Property Let IsFiltered(ByVal RHS As Boolean)
End Class

Class CategoryCollection
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As ChartCategory
	Property Get Application() As Application
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Variant) As ChartCategory
	Attribute [_Default].VB_UserMemId = 0
End Class

Class ThemeVariant
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Width() As Long
	Property Get Height() As Long
	Property Get Id() As String
End Class

Class ThemeVariants
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As ThemeVariant
	Attribute Item.VB_UserMemId = 0
End Class

Class Theme
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get ThemeVariants() As ThemeVariants
End Class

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

Class SlideNavigation
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
End Class

Enum PpGuideOrientation
	ppHorizontalGuide = 1
	ppVerticalGuide = 2
End Enum

Class Guides
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Function [_Index](ByVal Index As Long) As Variant
	Attribute [_Index].VB_MemberFlags = "1"
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Guide
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Orientation As PpGuideOrientation, ByVal Position As Single) As Guide
End Class

Class Guide
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Sub Delete()
	Property Get Orientation() As PpGuideOrientation
	Property Get Position() As Single
	Property Let Position(ByVal RHS As Single)
	Property Get Color() As ColorFormat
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

Enum XlSeriesColorGradientStyle
	xlSeriesColorGradientStyleSequential = 0
	xlSeriesColorGradientStyleDiverging = 1
End Enum

Enum XlGradientStopPositionType
	xlGradientStopPositionTypeExtremeValue = 0
	xlGradientStopPositionTypeNumber = 1
	xlGradientStopPositionTypePercent = 2
End Enum
