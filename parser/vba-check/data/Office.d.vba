' Written by parser/vba-check/data/read-libraries.ps1
Attribute VB_Name = "Office"
Attribute Lib_Guid = "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}"
Attribute Lib_Version = "2.8"
Attribute Lib_Closed = True

Enum MsoLineDashStyle
	msoLineDashStyleMixed = -2
	msoLineSolid = 1
	msoLineSquareDot = 2
	msoLineRoundDot = 3
	msoLineDash = 4
	msoLineDashDot = 5
	msoLineDashDotDot = 6
	msoLineLongDash = 7
	msoLineLongDashDot = 8
	msoLineLongDashDotDot = 9
	msoLineSysDash = 10
	msoLineSysDot = 11
	msoLineSysDashDot = 12
End Enum

Enum MsoLineStyle
	msoLineStyleMixed = -2
	msoLineSingle = 1
	msoLineThinThin = 2
	msoLineThinThick = 3
	msoLineThickThin = 4
	msoLineThickBetweenThin = 5
End Enum

Enum MsoArrowheadStyle
	msoArrowheadStyleMixed = -2
	msoArrowheadNone = 1
	msoArrowheadTriangle = 2
	msoArrowheadOpen = 3
	msoArrowheadStealth = 4
	msoArrowheadDiamond = 5
	msoArrowheadOval = 6
End Enum

Enum MsoArrowheadWidth
	msoArrowheadWidthMixed = -2
	msoArrowheadNarrow = 1
	msoArrowheadWidthMedium = 2
	msoArrowheadWide = 3
End Enum

Enum MsoArrowheadLength
	msoArrowheadLengthMixed = -2
	msoArrowheadShort = 1
	msoArrowheadLengthMedium = 2
	msoArrowheadLong = 3
End Enum

Enum MsoFillType
	msoFillMixed = -2
	msoFillSolid = 1
	msoFillPatterned = 2
	msoFillGradient = 3
	msoFillTextured = 4
	msoFillBackground = 5
	msoFillPicture = 6
End Enum

Enum MsoGradientStyle
	msoGradientMixed = -2
	msoGradientHorizontal = 1
	msoGradientVertical = 2
	msoGradientDiagonalUp = 3
	msoGradientDiagonalDown = 4
	msoGradientFromCorner = 5
	msoGradientFromTitle = 6
	msoGradientFromCenter = 7
End Enum

Enum MsoGradientColorType
	msoGradientColorMixed = -2
	msoGradientOneColor = 1
	msoGradientTwoColors = 2
	msoGradientPresetColors = 3
	msoGradientMultiColor = 4
End Enum

Enum MsoTextureType
	msoTextureTypeMixed = -2
	msoTexturePreset = 1
	msoTextureUserDefined = 2
End Enum

Enum MsoPresetTexture
	msoPresetTextureMixed = -2
	msoTexturePapyrus = 1
	msoTextureCanvas = 2
	msoTextureDenim = 3
	msoTextureWovenMat = 4
	msoTextureWaterDroplets = 5
	msoTexturePaperBag = 6
	msoTextureFishFossil = 7
	msoTextureSand = 8
	msoTextureGreenMarble = 9
	msoTextureWhiteMarble = 10
	msoTextureBrownMarble = 11
	msoTextureGranite = 12
	msoTextureNewsprint = 13
	msoTextureRecycledPaper = 14
	msoTextureParchment = 15
	msoTextureStationery = 16
	msoTextureBlueTissuePaper = 17
	msoTexturePinkTissuePaper = 18
	msoTexturePurpleMesh = 19
	msoTextureBouquet = 20
	msoTextureCork = 21
	msoTextureWalnut = 22
	msoTextureOak = 23
	msoTextureMediumWood = 24
End Enum

Enum MsoPatternType
	msoPatternMixed = -2
	msoPattern5Percent = 1
	msoPattern10Percent = 2
	msoPattern20Percent = 3
	msoPattern25Percent = 4
	msoPattern30Percent = 5
	msoPattern40Percent = 6
	msoPattern50Percent = 7
	msoPattern60Percent = 8
	msoPattern70Percent = 9
	msoPattern75Percent = 10
	msoPattern80Percent = 11
	msoPattern90Percent = 12
	msoPatternDarkHorizontal = 13
	msoPatternDarkVertical = 14
	msoPatternDarkDownwardDiagonal = 15
	msoPatternDarkUpwardDiagonal = 16
	msoPatternSmallCheckerBoard = 17
	msoPatternTrellis = 18
	msoPatternLightHorizontal = 19
	msoPatternLightVertical = 20
	msoPatternLightDownwardDiagonal = 21
	msoPatternLightUpwardDiagonal = 22
	msoPatternSmallGrid = 23
	msoPatternDottedDiamond = 24
	msoPatternWideDownwardDiagonal = 25
	msoPatternWideUpwardDiagonal = 26
	msoPatternDashedUpwardDiagonal = 27
	msoPatternDashedDownwardDiagonal = 28
	msoPatternNarrowVertical = 29
	msoPatternNarrowHorizontal = 30
	msoPatternDashedVertical = 31
	msoPatternDashedHorizontal = 32
	msoPatternLargeConfetti = 33
	msoPatternLargeGrid = 34
	msoPatternHorizontalBrick = 35
	msoPatternLargeCheckerBoard = 36
	msoPatternSmallConfetti = 37
	msoPatternZigZag = 38
	msoPatternSolidDiamond = 39
	msoPatternDiagonalBrick = 40
	msoPatternOutlinedDiamond = 41
	msoPatternPlaid = 42
	msoPatternSphere = 43
	msoPatternWeave = 44
	msoPatternDottedGrid = 45
	msoPatternDivot = 46
	msoPatternShingle = 47
	msoPatternWave = 48
	msoPatternHorizontal = 49
	msoPatternVertical = 50
	msoPatternCross = 51
	msoPatternDownwardDiagonal = 52
	msoPatternUpwardDiagonal = 53
	msoPatternDiagonalCross = 54
End Enum

Enum MsoPresetGradientType
	msoPresetGradientMixed = -2
	msoGradientEarlySunset = 1
	msoGradientLateSunset = 2
	msoGradientNightfall = 3
	msoGradientDaybreak = 4
	msoGradientHorizon = 5
	msoGradientDesert = 6
	msoGradientOcean = 7
	msoGradientCalmWater = 8
	msoGradientFire = 9
	msoGradientFog = 10
	msoGradientMoss = 11
	msoGradientPeacock = 12
	msoGradientWheat = 13
	msoGradientParchment = 14
	msoGradientMahogany = 15
	msoGradientRainbow = 16
	msoGradientRainbowII = 17
	msoGradientGold = 18
	msoGradientGoldII = 19
	msoGradientBrass = 20
	msoGradientChrome = 21
	msoGradientChromeII = 22
	msoGradientSilver = 23
	msoGradientSapphire = 24
End Enum

Enum MsoShadowType
	msoShadowMixed = -2
	msoShadow1 = 1
	msoShadow2 = 2
	msoShadow3 = 3
	msoShadow4 = 4
	msoShadow5 = 5
	msoShadow6 = 6
	msoShadow7 = 7
	msoShadow8 = 8
	msoShadow9 = 9
	msoShadow10 = 10
	msoShadow11 = 11
	msoShadow12 = 12
	msoShadow13 = 13
	msoShadow14 = 14
	msoShadow15 = 15
	msoShadow16 = 16
	msoShadow17 = 17
	msoShadow18 = 18
	msoShadow19 = 19
	msoShadow20 = 20
	msoShadow21 = 21
	msoShadow22 = 22
	msoShadow23 = 23
	msoShadow24 = 24
	msoShadow25 = 25
	msoShadow26 = 26
	msoShadow27 = 27
	msoShadow28 = 28
	msoShadow29 = 29
	msoShadow30 = 30
	msoShadow31 = 31
	msoShadow32 = 32
	msoShadow33 = 33
	msoShadow34 = 34
	msoShadow35 = 35
	msoShadow36 = 36
	msoShadow37 = 37
	msoShadow38 = 38
	msoShadow39 = 39
	msoShadow40 = 40
	msoShadow41 = 41
	msoShadow42 = 42
	msoShadow43 = 43
End Enum

Enum MsoPresetTextEffect
	msoTextEffectMixed = -2
	msoTextEffect1 = 0
	msoTextEffect2 = 1
	msoTextEffect3 = 2
	msoTextEffect4 = 3
	msoTextEffect5 = 4
	msoTextEffect6 = 5
	msoTextEffect7 = 6
	msoTextEffect8 = 7
	msoTextEffect9 = 8
	msoTextEffect10 = 9
	msoTextEffect11 = 10
	msoTextEffect12 = 11
	msoTextEffect13 = 12
	msoTextEffect14 = 13
	msoTextEffect15 = 14
	msoTextEffect16 = 15
	msoTextEffect17 = 16
	msoTextEffect18 = 17
	msoTextEffect19 = 18
	msoTextEffect20 = 19
	msoTextEffect21 = 20
	msoTextEffect22 = 21
	msoTextEffect23 = 22
	msoTextEffect24 = 23
	msoTextEffect25 = 24
	msoTextEffect26 = 25
	msoTextEffect27 = 26
	msoTextEffect28 = 27
	msoTextEffect29 = 28
	msoTextEffect30 = 29
	msoTextEffect31 = 30
	msoTextEffect32 = 31
	msoTextEffect33 = 32
	msoTextEffect34 = 33
	msoTextEffect35 = 34
	msoTextEffect36 = 35
	msoTextEffect37 = 36
	msoTextEffect38 = 37
	msoTextEffect39 = 38
	msoTextEffect40 = 39
	msoTextEffect41 = 40
	msoTextEffect42 = 41
	msoTextEffect43 = 42
	msoTextEffect44 = 43
	msoTextEffect45 = 44
	msoTextEffect46 = 45
	msoTextEffect47 = 46
	msoTextEffect48 = 47
	msoTextEffect49 = 48
	msoTextEffect50 = 49
End Enum

Enum MsoPresetTextEffectShape
	msoTextEffectShapeMixed = -2
	msoTextEffectShapePlainText = 1
	msoTextEffectShapeStop = 2
	msoTextEffectShapeTriangleUp = 3
	msoTextEffectShapeTriangleDown = 4
	msoTextEffectShapeChevronUp = 5
	msoTextEffectShapeChevronDown = 6
	msoTextEffectShapeRingInside = 7
	msoTextEffectShapeRingOutside = 8
	msoTextEffectShapeArchUpCurve = 9
	msoTextEffectShapeArchDownCurve = 10
	msoTextEffectShapeCircleCurve = 11
	msoTextEffectShapeButtonCurve = 12
	msoTextEffectShapeArchUpPour = 13
	msoTextEffectShapeArchDownPour = 14
	msoTextEffectShapeCirclePour = 15
	msoTextEffectShapeButtonPour = 16
	msoTextEffectShapeCurveUp = 17
	msoTextEffectShapeCurveDown = 18
	msoTextEffectShapeCanUp = 19
	msoTextEffectShapeCanDown = 20
	msoTextEffectShapeWave1 = 21
	msoTextEffectShapeWave2 = 22
	msoTextEffectShapeDoubleWave1 = 23
	msoTextEffectShapeDoubleWave2 = 24
	msoTextEffectShapeInflate = 25
	msoTextEffectShapeDeflate = 26
	msoTextEffectShapeInflateBottom = 27
	msoTextEffectShapeDeflateBottom = 28
	msoTextEffectShapeInflateTop = 29
	msoTextEffectShapeDeflateTop = 30
	msoTextEffectShapeDeflateInflate = 31
	msoTextEffectShapeDeflateInflateDeflate = 32
	msoTextEffectShapeFadeRight = 33
	msoTextEffectShapeFadeLeft = 34
	msoTextEffectShapeFadeUp = 35
	msoTextEffectShapeFadeDown = 36
	msoTextEffectShapeSlantUp = 37
	msoTextEffectShapeSlantDown = 38
	msoTextEffectShapeCascadeUp = 39
	msoTextEffectShapeCascadeDown = 40
End Enum

Enum MsoTextEffectAlignment
	msoTextEffectAlignmentMixed = -2
	msoTextEffectAlignmentLeft = 1
	msoTextEffectAlignmentCentered = 2
	msoTextEffectAlignmentRight = 3
	msoTextEffectAlignmentLetterJustify = 4
	msoTextEffectAlignmentWordJustify = 5
	msoTextEffectAlignmentStretchJustify = 6
End Enum

Enum MsoPresetLightingDirection
	msoPresetLightingDirectionMixed = -2
	msoLightingTopLeft = 1
	msoLightingTop = 2
	msoLightingTopRight = 3
	msoLightingLeft = 4
	msoLightingNone = 5
	msoLightingRight = 6
	msoLightingBottomLeft = 7
	msoLightingBottom = 8
	msoLightingBottomRight = 9
End Enum

Enum MsoPresetLightingSoftness
	msoPresetLightingSoftnessMixed = -2
	msoLightingDim = 1
	msoLightingNormal = 2
	msoLightingBright = 3
End Enum

Enum MsoPresetMaterial
	msoPresetMaterialMixed = -2
	msoMaterialMatte = 1
	msoMaterialPlastic = 2
	msoMaterialMetal = 3
	msoMaterialWireFrame = 4
	msoMaterialMatte2 = 5
	msoMaterialPlastic2 = 6
	msoMaterialMetal2 = 7
	msoMaterialWarmMatte = 8
	msoMaterialTranslucentPowder = 9
	msoMaterialPowder = 10
	msoMaterialDarkEdge = 11
	msoMaterialSoftEdge = 12
	msoMaterialClear = 13
	msoMaterialFlat = 14
	msoMaterialSoftMetal = 15
End Enum

Enum MsoPresetExtrusionDirection
	msoPresetExtrusionDirectionMixed = -2
	msoExtrusionBottomRight = 1
	msoExtrusionBottom = 2
	msoExtrusionBottomLeft = 3
	msoExtrusionRight = 4
	msoExtrusionNone = 5
	msoExtrusionLeft = 6
	msoExtrusionTopRight = 7
	msoExtrusionTop = 8
	msoExtrusionTopLeft = 9
End Enum

Enum MsoPresetThreeDFormat
	msoPresetThreeDFormatMixed = -2
	msoThreeD1 = 1
	msoThreeD2 = 2
	msoThreeD3 = 3
	msoThreeD4 = 4
	msoThreeD5 = 5
	msoThreeD6 = 6
	msoThreeD7 = 7
	msoThreeD8 = 8
	msoThreeD9 = 9
	msoThreeD10 = 10
	msoThreeD11 = 11
	msoThreeD12 = 12
	msoThreeD13 = 13
	msoThreeD14 = 14
	msoThreeD15 = 15
	msoThreeD16 = 16
	msoThreeD17 = 17
	msoThreeD18 = 18
	msoThreeD19 = 19
	msoThreeD20 = 20
End Enum

Enum MsoExtrusionColorType
	msoExtrusionColorTypeMixed = -2
	msoExtrusionColorAutomatic = 1
	msoExtrusionColorCustom = 2
End Enum

Enum MsoAlignCmd
	msoAlignLefts = 0
	msoAlignCenters = 1
	msoAlignRights = 2
	msoAlignTops = 3
	msoAlignMiddles = 4
	msoAlignBottoms = 5
End Enum

Enum MsoDistributeCmd
	msoDistributeHorizontally = 0
	msoDistributeVertically = 1
End Enum

Enum MsoConnectorType
	msoConnectorTypeMixed = -2
	msoConnectorStraight = 1
	msoConnectorElbow = 2
	msoConnectorCurve = 3
End Enum

Enum MsoHorizontalAnchor
	msoHorizontalAnchorMixed = -2
	msoAnchorNone = 1
	msoAnchorCenter = 2
End Enum

Enum MsoVerticalAnchor
	msoVerticalAnchorMixed = -2
	msoAnchorTop = 1
	msoAnchorTopBaseline = 2
	msoAnchorMiddle = 3
	msoAnchorBottom = 4
	msoAnchorBottomBaseLine = 5
End Enum

Enum MsoOrientation
	msoOrientationMixed = -2
	msoOrientationHorizontal = 1
	msoOrientationVertical = 2
End Enum

Enum MsoZOrderCmd
	msoBringToFront = 0
	msoSendToBack = 1
	msoBringForward = 2
	msoSendBackward = 3
	msoBringInFrontOfText = 4
	msoSendBehindText = 5
End Enum

Enum MsoSegmentType
	msoSegmentLine = 0
	msoSegmentCurve = 1
End Enum

Enum MsoEditingType
	msoEditingAuto = 0
	msoEditingCorner = 1
	msoEditingSmooth = 2
	msoEditingSymmetric = 3
End Enum

Enum MsoAutoShapeType
	msoShapeMixed = -2
	msoShapeRectangle = 1
	msoShapeParallelogram = 2
	msoShapeTrapezoid = 3
	msoShapeDiamond = 4
	msoShapeRoundedRectangle = 5
	msoShapeOctagon = 6
	msoShapeIsoscelesTriangle = 7
	msoShapeRightTriangle = 8
	msoShapeOval = 9
	msoShapeHexagon = 10
	msoShapeCross = 11
	msoShapeRegularPentagon = 12
	msoShapeCan = 13
	msoShapeCube = 14
	msoShapeBevel = 15
	msoShapeFoldedCorner = 16
	msoShapeSmileyFace = 17
	msoShapeDonut = 18
	msoShapeNoSymbol = 19
	msoShapeBlockArc = 20
	msoShapeHeart = 21
	msoShapeLightningBolt = 22
	msoShapeSun = 23
	msoShapeMoon = 24
	msoShapeArc = 25
	msoShapeDoubleBracket = 26
	msoShapeDoubleBrace = 27
	msoShapePlaque = 28
	msoShapeLeftBracket = 29
	msoShapeRightBracket = 30
	msoShapeLeftBrace = 31
	msoShapeRightBrace = 32
	msoShapeRightArrow = 33
	msoShapeLeftArrow = 34
	msoShapeUpArrow = 35
	msoShapeDownArrow = 36
	msoShapeLeftRightArrow = 37
	msoShapeUpDownArrow = 38
	msoShapeQuadArrow = 39
	msoShapeLeftRightUpArrow = 40
	msoShapeBentArrow = 41
	msoShapeUTurnArrow = 42
	msoShapeLeftUpArrow = 43
	msoShapeBentUpArrow = 44
	msoShapeCurvedRightArrow = 45
	msoShapeCurvedLeftArrow = 46
	msoShapeCurvedUpArrow = 47
	msoShapeCurvedDownArrow = 48
	msoShapeStripedRightArrow = 49
	msoShapeNotchedRightArrow = 50
	msoShapePentagon = 51
	msoShapeChevron = 52
	msoShapeRightArrowCallout = 53
	msoShapeLeftArrowCallout = 54
	msoShapeUpArrowCallout = 55
	msoShapeDownArrowCallout = 56
	msoShapeLeftRightArrowCallout = 57
	msoShapeUpDownArrowCallout = 58
	msoShapeQuadArrowCallout = 59
	msoShapeCircularArrow = 60
	msoShapeFlowchartProcess = 61
	msoShapeFlowchartAlternateProcess = 62
	msoShapeFlowchartDecision = 63
	msoShapeFlowchartData = 64
	msoShapeFlowchartPredefinedProcess = 65
	msoShapeFlowchartInternalStorage = 66
	msoShapeFlowchartDocument = 67
	msoShapeFlowchartMultidocument = 68
	msoShapeFlowchartTerminator = 69
	msoShapeFlowchartPreparation = 70
	msoShapeFlowchartManualInput = 71
	msoShapeFlowchartManualOperation = 72
	msoShapeFlowchartConnector = 73
	msoShapeFlowchartOffpageConnector = 74
	msoShapeFlowchartCard = 75
	msoShapeFlowchartPunchedTape = 76
	msoShapeFlowchartSummingJunction = 77
	msoShapeFlowchartOr = 78
	msoShapeFlowchartCollate = 79
	msoShapeFlowchartSort = 80
	msoShapeFlowchartExtract = 81
	msoShapeFlowchartMerge = 82
	msoShapeFlowchartStoredData = 83
	msoShapeFlowchartDelay = 84
	msoShapeFlowchartSequentialAccessStorage = 85
	msoShapeFlowchartMagneticDisk = 86
	msoShapeFlowchartDirectAccessStorage = 87
	msoShapeFlowchartDisplay = 88
	msoShapeExplosion1 = 89
	msoShapeExplosion2 = 90
	msoShape4pointStar = 91
	msoShape5pointStar = 92
	msoShape8pointStar = 93
	msoShape16pointStar = 94
	msoShape24pointStar = 95
	msoShape32pointStar = 96
	msoShapeUpRibbon = 97
	msoShapeDownRibbon = 98
	msoShapeCurvedUpRibbon = 99
	msoShapeCurvedDownRibbon = 100
	msoShapeVerticalScroll = 101
	msoShapeHorizontalScroll = 102
	msoShapeWave = 103
	msoShapeDoubleWave = 104
	msoShapeRectangularCallout = 105
	msoShapeRoundedRectangularCallout = 106
	msoShapeOvalCallout = 107
	msoShapeCloudCallout = 108
	msoShapeLineCallout1 = 109
	msoShapeLineCallout2 = 110
	msoShapeLineCallout3 = 111
	msoShapeLineCallout4 = 112
	msoShapeLineCallout1AccentBar = 113
	msoShapeLineCallout2AccentBar = 114
	msoShapeLineCallout3AccentBar = 115
	msoShapeLineCallout4AccentBar = 116
	msoShapeLineCallout1NoBorder = 117
	msoShapeLineCallout2NoBorder = 118
	msoShapeLineCallout3NoBorder = 119
	msoShapeLineCallout4NoBorder = 120
	msoShapeLineCallout1BorderandAccentBar = 121
	msoShapeLineCallout2BorderandAccentBar = 122
	msoShapeLineCallout3BorderandAccentBar = 123
	msoShapeLineCallout4BorderandAccentBar = 124
	msoShapeActionButtonCustom = 125
	msoShapeActionButtonHome = 126
	msoShapeActionButtonHelp = 127
	msoShapeActionButtonInformation = 128
	msoShapeActionButtonBackorPrevious = 129
	msoShapeActionButtonForwardorNext = 130
	msoShapeActionButtonBeginning = 131
	msoShapeActionButtonEnd = 132
	msoShapeActionButtonReturn = 133
	msoShapeActionButtonDocument = 134
	msoShapeActionButtonSound = 135
	msoShapeActionButtonMovie = 136
	msoShapeBalloon = 137
	msoShapeNotPrimitive = 138
	msoShapeFlowchartOfflineStorage = 139
	msoShapeLeftRightRibbon = 140
	msoShapeDiagonalStripe = 141
	msoShapePie = 142
	msoShapeNonIsoscelesTrapezoid = 143
	msoShapeDecagon = 144
	msoShapeHeptagon = 145
	msoShapeDodecagon = 146
	msoShape6pointStar = 147
	msoShape7pointStar = 148
	msoShape10pointStar = 149
	msoShape12pointStar = 150
	msoShapeRound1Rectangle = 151
	msoShapeRound2SameRectangle = 152
	msoShapeRound2DiagRectangle = 153
	msoShapeSnipRoundRectangle = 154
	msoShapeSnip1Rectangle = 155
	msoShapeSnip2SameRectangle = 156
	msoShapeSnip2DiagRectangle = 157
	msoShapeFrame = 158
	msoShapeHalfFrame = 159
	msoShapeTear = 160
	msoShapeChord = 161
	msoShapeCorner = 162
	msoShapeMathPlus = 163
	msoShapeMathMinus = 164
	msoShapeMathMultiply = 165
	msoShapeMathDivide = 166
	msoShapeMathEqual = 167
	msoShapeMathNotEqual = 168
	msoShapeCornerTabs = 169
	msoShapeSquareTabs = 170
	msoShapePlaqueTabs = 171
	msoShapeGear6 = 172
	msoShapeGear9 = 173
	msoShapeFunnel = 174
	msoShapePieWedge = 175
	msoShapeLeftCircularArrow = 176
	msoShapeLeftRightCircularArrow = 177
	msoShapeSwooshArrow = 178
	msoShapeCloud = 179
	msoShapeChartX = 180
	msoShapeChartStar = 181
	msoShapeChartPlus = 182
	msoShapeLineInverse = 183
End Enum

Enum MsoShapeType
	msoShapeTypeMixed = -2
	msoAutoShape = 1
	msoCallout = 2
	msoChart = 3
	msoComment = 4
	msoFreeform = 5
	msoGroup = 6
	msoEmbeddedOLEObject = 7
	msoFormControl = 8
	msoLine = 9
	msoLinkedOLEObject = 10
	msoLinkedPicture = 11
	msoOLEControlObject = 12
	msoPicture = 13
	msoPlaceholder = 14
	msoTextEffect = 15
	msoMedia = 16
	msoTextBox = 17
	msoScriptAnchor = 18
	msoTable = 19
	msoCanvas = 20
	msoDiagram = 21
	msoInk = 22
	msoInkComment = 23
	msoSmartArt = 24
	msoSlicer = 25
	msoWebVideo = 26
	msoContentApp = 27
	msoGraphic = 28
	msoLinkedGraphic = 29
	mso3DModel = 30
	msoLinked3DModel = 31
End Enum

Enum MsoFlipCmd
	msoFlipHorizontal = 0
	msoFlipVertical = 1
End Enum

Enum MsoTriState
	msoTrue = -1
	msoFalse = 0
	msoCTrue = 1
	msoTriStateToggle = -3
	msoTriStateMixed = -2
End Enum

Enum MsoColorType
	msoColorTypeMixed = -2
	msoColorTypeRGB = 1
	msoColorTypeScheme = 2
	msoColorTypeCMYK = 3
	msoColorTypeCMS = 4
	msoColorTypeInk = 5
End Enum

Enum MsoPictureColorType
	msoPictureMixed = -2
	msoPictureAutomatic = 1
	msoPictureGrayscale = 2
	msoPictureBlackAndWhite = 3
	msoPictureWatermark = 4
End Enum

Enum MsoCalloutAngleType
	msoCalloutAngleMixed = -2
	msoCalloutAngleAutomatic = 1
	msoCalloutAngle30 = 2
	msoCalloutAngle45 = 3
	msoCalloutAngle60 = 4
	msoCalloutAngle90 = 5
End Enum

Enum MsoCalloutDropType
	msoCalloutDropMixed = -2
	msoCalloutDropCustom = 1
	msoCalloutDropTop = 2
	msoCalloutDropCenter = 3
	msoCalloutDropBottom = 4
End Enum

Enum MsoCalloutType
	msoCalloutMixed = -2
	msoCalloutOne = 1
	msoCalloutTwo = 2
	msoCalloutThree = 3
	msoCalloutFour = 4
End Enum

Enum MsoBlackWhiteMode
	msoBlackWhiteMixed = -2
	msoBlackWhiteAutomatic = 1
	msoBlackWhiteGrayScale = 2
	msoBlackWhiteLightGrayScale = 3
	msoBlackWhiteInverseGrayScale = 4
	msoBlackWhiteGrayOutline = 5
	msoBlackWhiteBlackTextAndLine = 6
	msoBlackWhiteHighContrast = 7
	msoBlackWhiteBlack = 8
	msoBlackWhiteWhite = 9
	msoBlackWhiteDontShow = 10
End Enum

Enum MsoMixedType
	msoIntegerMixed = 32768
	msoSingleMixed = -2147483648
End Enum

Enum MsoTextOrientation
	msoTextOrientationMixed = -2
	msoTextOrientationHorizontal = 1
	msoTextOrientationUpward = 2
	msoTextOrientationDownward = 3
	msoTextOrientationVerticalFarEast = 4
	msoTextOrientationVertical = 5
	msoTextOrientationHorizontalRotatedFarEast = 6
End Enum

Enum MsoScaleFrom
	msoScaleFromTopLeft = 0
	msoScaleFromMiddle = 1
	msoScaleFromBottomRight = 2
End Enum

Alias MsoRGBType As Long

Enum MsoBarPosition
	msoBarLeft = 0
	msoBarTop = 1
	msoBarRight = 2
	msoBarBottom = 3
	msoBarFloating = 4
	msoBarPopup = 5
	msoBarMenuBar = 6
End Enum

Enum MsoBarProtection
	msoBarNoProtection = 0
	msoBarNoCustomize = 1
	msoBarNoResize = 2
	msoBarNoMove = 4
	msoBarNoChangeVisible = 8
	msoBarNoChangeDock = 16
	msoBarNoVerticalDock = 32
	msoBarNoHorizontalDock = 64
End Enum

Enum MsoBarType
	msoBarTypeNormal = 0
	msoBarTypeMenuBar = 1
	msoBarTypePopup = 2
End Enum

Enum MsoControlType
	msoControlCustom = 0
	msoControlButton = 1
	msoControlEdit = 2
	msoControlDropdown = 3
	msoControlComboBox = 4
	msoControlButtonDropdown = 5
	msoControlSplitDropdown = 6
	msoControlOCXDropdown = 7
	msoControlGenericDropdown = 8
	msoControlGraphicDropdown = 9
	msoControlPopup = 10
	msoControlGraphicPopup = 11
	msoControlButtonPopup = 12
	msoControlSplitButtonPopup = 13
	msoControlSplitButtonMRUPopup = 14
	msoControlLabel = 15
	msoControlExpandingGrid = 16
	msoControlSplitExpandingGrid = 17
	msoControlGrid = 18
	msoControlGauge = 19
	msoControlGraphicCombo = 20
	msoControlPane = 21
	msoControlActiveX = 22
	msoControlSpinner = 23
	msoControlLabelEx = 24
	msoControlWorkPane = 25
	msoControlAutoCompleteCombo = 26
End Enum

Enum MsoButtonState
	msoButtonUp = 0
	msoButtonDown = -1
	msoButtonMixed = 2
End Enum

Enum MsoControlOLEUsage
	msoControlOLEUsageNeither = 0
	msoControlOLEUsageServer = 1
	msoControlOLEUsageClient = 2
	msoControlOLEUsageBoth = 3
End Enum

Enum MsoButtonStyleHidden
	msoButtonWrapText = 4
	msoButtonTextBelow = 8
End Enum

Enum MsoButtonStyle
	msoButtonAutomatic = 0
	msoButtonIcon = 1
	msoButtonCaption = 2
	msoButtonIconAndCaption = 3
	msoButtonIconAndWrapCaption = 7
	msoButtonIconAndCaptionBelow = 11
	msoButtonWrapCaption = 14
	msoButtonIconAndWrapCaptionBelow = 15
End Enum

Enum MsoComboStyle
	msoComboNormal = 0
	msoComboLabel = 1
End Enum

Enum MsoOLEMenuGroup
	msoOLEMenuGroupNone = -1
	msoOLEMenuGroupFile = 0
	msoOLEMenuGroupEdit = 1
	msoOLEMenuGroupContainer = 2
	msoOLEMenuGroupObject = 3
	msoOLEMenuGroupWindow = 4
	msoOLEMenuGroupHelp = 5
End Enum

Enum MsoMenuAnimation
	msoMenuAnimationNone = 0
	msoMenuAnimationRandom = 1
	msoMenuAnimationUnfold = 2
	msoMenuAnimationSlide = 3
End Enum

Enum MsoBarRow
	msoBarRowFirst = 0
	msoBarRowLast = -1
End Enum

Enum MsoCommandBarButtonHyperlinkType
	msoCommandBarButtonHyperlinkNone = 0
	msoCommandBarButtonHyperlinkOpen = 1
	msoCommandBarButtonHyperlinkInsertPicture = 2
End Enum

Enum MsoHyperlinkType
	msoHyperlinkRange = 0
	msoHyperlinkShape = 1
	msoHyperlinkInlineShape = 2
End Enum

Enum MsoExtraInfoMethod
	msoMethodGet = 0
	msoMethodPost = 1
End Enum

Enum MsoAnimationType
	msoAnimationIdle = 1
	msoAnimationGreeting = 2
	msoAnimationGoodbye = 3
	msoAnimationBeginSpeaking = 4
	msoAnimationRestPose = 5
	msoAnimationCharacterSuccessMajor = 6
	msoAnimationGetAttentionMajor = 11
	msoAnimationGetAttentionMinor = 12
	msoAnimationSearching = 13
	msoAnimationPrinting = 18
	msoAnimationGestureRight = 19
	msoAnimationWritingNotingSomething = 22
	msoAnimationWorkingAtSomething = 23
	msoAnimationThinking = 24
	msoAnimationSendingMail = 25
	msoAnimationListensToComputer = 26
	msoAnimationDisappear = 31
	msoAnimationAppear = 32
	msoAnimationGetArtsy = 100
	msoAnimationGetTechy = 101
	msoAnimationGetWizardy = 102
	msoAnimationCheckingSomething = 103
	msoAnimationLookDown = 104
	msoAnimationLookDownLeft = 105
	msoAnimationLookDownRight = 106
	msoAnimationLookLeft = 107
	msoAnimationLookRight = 108
	msoAnimationLookUp = 109
	msoAnimationLookUpLeft = 110
	msoAnimationLookUpRight = 111
	msoAnimationSaving = 112
	msoAnimationGestureDown = 113
	msoAnimationGestureLeft = 114
	msoAnimationGestureUp = 115
	msoAnimationEmptyTrash = 116
End Enum

Enum MsoButtonSetType
	msoButtonSetNone = 0
	msoButtonSetOK = 1
	msoButtonSetCancel = 2
	msoButtonSetOkCancel = 3
	msoButtonSetYesNo = 4
	msoButtonSetYesNoCancel = 5
	msoButtonSetBackClose = 6
	msoButtonSetNextClose = 7
	msoButtonSetBackNextClose = 8
	msoButtonSetRetryCancel = 9
	msoButtonSetAbortRetryIgnore = 10
	msoButtonSetSearchClose = 11
	msoButtonSetBackNextSnooze = 12
	msoButtonSetTipsOptionsClose = 13
	msoButtonSetYesAllNoCancel = 14
End Enum

Enum MsoIconType
	msoIconNone = 0
	msoIconAlert = 2
	msoIconTip = 3
	msoIconAlertInfo = 4
	msoIconAlertWarning = 5
	msoIconAlertQuery = 6
	msoIconAlertCritical = 7
End Enum

Enum MsoBalloonType
	msoBalloonTypeButtons = 0
	msoBalloonTypeBullets = 1
	msoBalloonTypeNumbers = 2
End Enum

Enum MsoModeType
	msoModeModal = 0
	msoModeAutoDown = 1
	msoModeModeless = 2
End Enum

Enum MsoBalloonErrorType
	msoBalloonErrorNone = 0
	msoBalloonErrorOther = 1
	msoBalloonErrorTooBig = 2
	msoBalloonErrorOutOfMemory = 3
	msoBalloonErrorBadPictureRef = 4
	msoBalloonErrorBadReference = 5
	msoBalloonErrorButtonlessModal = 6
	msoBalloonErrorButtonModeless = 7
	msoBalloonErrorBadCharacter = 8
	msoBalloonErrorCOMFailure = 9
	msoBalloonErrorCharNotTopmostForModal = 10
	msoBalloonErrorTooManyControls = 11
End Enum

Enum MsoWizardActType
	msoWizardActInactive = 0
	msoWizardActActive = 1
	msoWizardActSuspend = 2
	msoWizardActResume = 3
End Enum

Enum MsoWizardMsgType
	msoWizardMsgLocalStateOn = 1
	msoWizardMsgLocalStateOff = 2
	msoWizardMsgShowHelp = 3
	msoWizardMsgSuspending = 4
	msoWizardMsgResuming = 5
End Enum

Enum MsoBalloonButtonType
	msoBalloonButtonYesToAll = -15
	msoBalloonButtonOptions = -14
	msoBalloonButtonTips = -13
	msoBalloonButtonClose = -12
	msoBalloonButtonSnooze = -11
	msoBalloonButtonSearch = -10
	msoBalloonButtonIgnore = -9
	msoBalloonButtonAbort = -8
	msoBalloonButtonRetry = -7
	msoBalloonButtonNext = -6
	msoBalloonButtonBack = -5
	msoBalloonButtonNo = -4
	msoBalloonButtonYes = -3
	msoBalloonButtonCancel = -2
	msoBalloonButtonOK = -1
	msoBalloonButtonNull = 0
End Enum

Enum DocProperties
	offPropertyTypeNumber = 1
	offPropertyTypeBoolean = 2
	offPropertyTypeDate = 3
	offPropertyTypeString = 4
	offPropertyTypeFloat = 5
End Enum

Enum MsoDocProperties
	msoPropertyTypeNumber = 1
	msoPropertyTypeBoolean = 2
	msoPropertyTypeDate = 3
	msoPropertyTypeString = 4
	msoPropertyTypeFloat = 5
End Enum

Enum MsoAppLanguageID
	msoLanguageIDInstall = 1
	msoLanguageIDUI = 2
	msoLanguageIDHelp = 3
	msoLanguageIDExeMode = 4
	msoLanguageIDUIPrevious = 5
End Enum

Enum MsoFarEastLineBreakLanguageID
	MsoFarEastLineBreakLanguageJapanese = 1041
	MsoFarEastLineBreakLanguageKorean = 1042
	MsoFarEastLineBreakLanguageSimplifiedChinese = 2052
	MsoFarEastLineBreakLanguageTraditionalChinese = 1028
End Enum

Enum MsoFeatureInstall
	msoFeatureInstallNone = 0
	msoFeatureInstallOnDemand = 1
	msoFeatureInstallOnDemandWithUI = 2
End Enum

Class IAccessible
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
End Class

Class [_IMsoDispObj]
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class [_IMsoOleAccDispObj]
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
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Alias [_CommandBars] As CommandBars

Class CommandBar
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get BuiltIn() As Boolean
	Property Get Context() As String
	Property Let Context(ByVal RHS As String)
	Property Get Controls() As CommandBarControls
	Sub Delete()
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Function FindControl(Optional ByVal Type As Variant, Optional ByVal Id As Variant, Optional ByVal Tag As Variant, Optional ByVal Visible As Variant, Optional ByVal Recursive As Variant) As CommandBarControl
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get Index() As Long
	Property Get InstanceId() As Long
	Attribute InstanceId.VB_MemberFlags = "40"
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get NameLocal() As String
	Property Let NameLocal(ByVal RHS As String)
	Property Get Parent() As Object
	Property Get Position() As MsoBarPosition
	Property Let Position(ByVal RHS As MsoBarPosition)
	Property Get RowIndex() As Long
	Property Let RowIndex(ByVal RHS As Long)
	Property Get Protection() As MsoBarProtection
	Property Let Protection(ByVal RHS As MsoBarProtection)
	Sub Reset()
	Sub ShowPopup(Optional ByVal x As Variant, Optional ByVal y As Variant)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Type() As MsoBarType
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get AdaptiveMenu() As Boolean
	Property Let AdaptiveMenu(ByVal RHS As Boolean)
	Property Get Id() As Long
	Attribute Id.VB_MemberFlags = "40"
	Property Get InstanceIdPtr() As Variant
	Attribute InstanceIdPtr.VB_MemberFlags = "40"
End Class

Class CommandBarControls
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function Add(Optional ByVal Type As Variant, Optional ByVal Id As Variant, Optional ByVal Parameter As Variant, Optional ByVal Before As Variant, Optional ByVal Temporary As Variant) As CommandBarControl
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As CommandBarControl
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Property Get Parent() As CommandBar
End Class

Class CommandBarControl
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get BeginGroup() As Boolean
	Property Let BeginGroup(ByVal RHS As Boolean)
	Property Get BuiltIn() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Control() As Object
	Attribute Control.VB_MemberFlags = "40"
	Function Copy(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Sub Delete(Optional ByVal Temporary As Variant)
	Property Get DescriptionText() As String
	Property Let DescriptionText(ByVal RHS As String)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Sub Execute()
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get Id() As Long
	Property Get Index() As Long
	Property Get InstanceId() As Long
	Attribute InstanceId.VB_MemberFlags = "40"
	Function Move(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Property Get Left() As Long
	Property Get OLEUsage() As MsoControlOLEUsage
	Property Let OLEUsage(ByVal RHS As MsoControlOLEUsage)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Property Get Parent() As CommandBar
	Property Get Parameter() As String
	Property Let Parameter(ByVal RHS As String)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Sub Reset()
	Sub SetFocus()
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get TooltipText() As String
	Property Let TooltipText(ByVal RHS As String)
	Property Get Top() As Long
	Property Get Type() As MsoControlType
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get IsPriorityDropped() As Boolean
	Sub Reserved1()
	Attribute Reserved1.VB_MemberFlags = "40"
	Sub Reserved2()
	Attribute Reserved2.VB_MemberFlags = "40"
	Sub Reserved3()
	Attribute Reserved3.VB_MemberFlags = "40"
	Sub Reserved4()
	Attribute Reserved4.VB_MemberFlags = "40"
	Sub Reserved5()
	Attribute Reserved5.VB_MemberFlags = "40"
	Sub Reserved6()
	Attribute Reserved6.VB_MemberFlags = "40"
	Sub Reserved7()
	Attribute Reserved7.VB_MemberFlags = "40"
End Class

Alias [_CommandBarButton] As CommandBarButton

Class CommandBarPopup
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get BeginGroup() As Boolean
	Property Let BeginGroup(ByVal RHS As Boolean)
	Property Get BuiltIn() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Control() As Object
	Attribute Control.VB_MemberFlags = "40"
	Function Copy(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Sub Delete(Optional ByVal Temporary As Variant)
	Property Get DescriptionText() As String
	Property Let DescriptionText(ByVal RHS As String)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Sub Execute()
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get Id() As Long
	Property Get Index() As Long
	Property Get InstanceId() As Long
	Attribute InstanceId.VB_MemberFlags = "40"
	Function Move(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Property Get Left() As Long
	Property Get OLEUsage() As MsoControlOLEUsage
	Property Let OLEUsage(ByVal RHS As MsoControlOLEUsage)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Property Get Parent() As CommandBar
	Property Get Parameter() As String
	Property Let Parameter(ByVal RHS As String)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Sub Reset()
	Sub SetFocus()
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get TooltipText() As String
	Property Let TooltipText(ByVal RHS As String)
	Property Get Top() As Long
	Property Get Type() As MsoControlType
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get IsPriorityDropped() As Boolean
	Sub Reserved1()
	Attribute Reserved1.VB_MemberFlags = "40"
	Sub Reserved2()
	Attribute Reserved2.VB_MemberFlags = "40"
	Sub Reserved3()
	Attribute Reserved3.VB_MemberFlags = "40"
	Sub Reserved4()
	Attribute Reserved4.VB_MemberFlags = "40"
	Sub Reserved5()
	Attribute Reserved5.VB_MemberFlags = "40"
	Sub Reserved6()
	Attribute Reserved6.VB_MemberFlags = "40"
	Sub Reserved7()
	Attribute Reserved7.VB_MemberFlags = "40"
	Property Get CommandBar() As CommandBar
	Property Get Controls() As CommandBarControls
	Property Get OLEMenuGroup() As MsoOLEMenuGroup
	Property Let OLEMenuGroup(ByVal RHS As MsoOLEMenuGroup)
	Property Get InstanceIdPtr() As Variant
	Attribute InstanceIdPtr.VB_MemberFlags = "40"
End Class

Alias [_CommandBarComboBox] As CommandBarComboBox

Class [_CommandBarActiveX]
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get BeginGroup() As Boolean
	Property Let BeginGroup(ByVal RHS As Boolean)
	Property Get BuiltIn() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Control() As Object
	Attribute Control.VB_MemberFlags = "40"
	Function Copy(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Sub Delete(Optional ByVal Temporary As Variant)
	Property Get DescriptionText() As String
	Property Let DescriptionText(ByVal RHS As String)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Sub Execute()
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get Id() As Long
	Property Get Index() As Long
	Property Get InstanceId() As Long
	Attribute InstanceId.VB_MemberFlags = "40"
	Function Move(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Property Get Left() As Long
	Property Get OLEUsage() As MsoControlOLEUsage
	Property Let OLEUsage(ByVal RHS As MsoControlOLEUsage)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Property Get Parent() As CommandBar
	Property Get Parameter() As String
	Property Let Parameter(ByVal RHS As String)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Sub Reset()
	Sub SetFocus()
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get TooltipText() As String
	Property Let TooltipText(ByVal RHS As String)
	Property Get Top() As Long
	Property Get Type() As MsoControlType
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get IsPriorityDropped() As Boolean
	Sub Reserved1()
	Attribute Reserved1.VB_MemberFlags = "40"
	Sub Reserved2()
	Attribute Reserved2.VB_MemberFlags = "40"
	Sub Reserved3()
	Attribute Reserved3.VB_MemberFlags = "40"
	Sub Reserved4()
	Attribute Reserved4.VB_MemberFlags = "40"
	Sub Reserved5()
	Attribute Reserved5.VB_MemberFlags = "40"
	Sub Reserved6()
	Attribute Reserved6.VB_MemberFlags = "40"
	Sub Reserved7()
	Attribute Reserved7.VB_MemberFlags = "40"
	Property Get ControlCLSID() As String
	Property Let ControlCLSID(ByVal RHS As String)
	Property Get QueryControlInterface(ByVal bstrIid As String) As Any
	Sub SetInnerObjectFactory(ByVal pUnk As Any)
	Sub EnsureControl()
	Property Let InitWith(ByVal RHS As Any)
	Property Get InstanceIdPtr() As Variant
	Attribute InstanceIdPtr.VB_MemberFlags = "40"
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

Class CalloutFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub AutomaticLength()
	Sub CustomDrop(ByVal Drop As Single)
	Sub CustomLength(ByVal Length As Single)
	Sub PresetDrop(ByVal DropType As MsoCalloutDropType)
	Property Get Accent() As MsoTriState
	Property Let Accent(ByVal RHS As MsoTriState)
	Property Get Angle() As MsoCalloutAngleType
	Property Let Angle(ByVal RHS As MsoCalloutAngleType)
	Property Get AutoAttach() As MsoTriState
	Property Let AutoAttach(ByVal RHS As MsoTriState)
	Property Get AutoLength() As MsoTriState
	Property Get Border() As MsoTriState
	Property Let Border(ByVal RHS As MsoTriState)
	Property Get Drop() As Single
	Property Get DropType() As MsoCalloutDropType
	Property Get Gap() As Single
	Property Let Gap(ByVal RHS As Single)
	Property Get Length() As Single
	Property Get Type() As MsoCalloutType
	Property Let Type(ByVal RHS As MsoCalloutType)
End Class

Class ColorFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get RGB() As MsoRGBType
	Property Let RGB(ByVal RHS As MsoRGBType)
	Attribute RGB.VB_UserMemId = 0
	Property Get SchemeColor() As Long
	Property Let SchemeColor(ByVal RHS As Long)
	Property Get Type() As MsoColorType
	Property Get TintAndShade() As Single
	Property Let TintAndShade(ByVal RHS As Single)
	Property Get ObjectThemeColor() As MsoThemeColorIndex
	Property Let ObjectThemeColor(ByVal RHS As MsoThemeColorIndex)
	Property Get Brightness() As Single
	Property Let Brightness(ByVal RHS As Single)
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
	Property Get BeginConnected() As MsoTriState
	Property Get BeginConnectedShape() As Shape
	Property Get BeginConnectionSite() As Long
	Property Get EndConnected() As MsoTriState
	Property Get EndConnectedShape() As Shape
	Property Get EndConnectionSite() As Long
	Property Get Type() As MsoConnectorType
	Property Let Type(ByVal RHS As MsoConnectorType)
End Class

Class FillFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Background()
	Sub OneColorGradient(ByVal Style As MsoGradientStyle, ByVal Variant As Long, ByVal Degree As Single)
	Sub Patterned(ByVal Pattern As MsoPatternType)
	Sub PresetGradient(ByVal Style As MsoGradientStyle, ByVal Variant As Long, ByVal PresetGradientType As MsoPresetGradientType)
	Sub PresetTextured(ByVal PresetTexture As MsoPresetTexture)
	Sub Solid()
	Sub TwoColorGradient(ByVal Style As MsoGradientStyle, ByVal Variant As Long)
	Sub UserPicture(ByVal PictureFile As String)
	Sub UserTextured(ByVal TextureFile As String)
	Property Get BackColor() As ColorFormat
	Property Let BackColor(ByVal RHS As ColorFormat)
	Property Get ForeColor() As ColorFormat
	Property Let ForeColor(ByVal RHS As ColorFormat)
	Property Get GradientColorType() As MsoGradientColorType
	Property Get GradientDegree() As Single
	Property Get GradientStyle() As MsoGradientStyle
	Property Get GradientVariant() As Long
	Property Get Pattern() As MsoPatternType
	Property Get PresetGradientType() As MsoPresetGradientType
	Property Get PresetTexture() As MsoPresetTexture
	Property Get TextureName() As String
	Property Get TextureType() As MsoTextureType
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Type() As MsoFillType
	Property Get Visible() As MsoTriState
	Property Let Visible(ByVal RHS As MsoTriState)
	Property Get GradientStops() As GradientStops
	Property Get TextureOffsetX() As Single
	Property Let TextureOffsetX(ByVal RHS As Single)
	Property Get TextureOffsetY() As Single
	Property Let TextureOffsetY(ByVal RHS As Single)
	Property Get TextureAlignment() As MsoTextureAlignment
	Property Let TextureAlignment(ByVal RHS As MsoTextureAlignment)
	Property Get TextureHorizontalScale() As Single
	Property Let TextureHorizontalScale(ByVal RHS As Single)
	Property Get TextureVerticalScale() As Single
	Property Let TextureVerticalScale(ByVal RHS As Single)
	Property Get TextureTile() As MsoTriState
	Property Let TextureTile(ByVal RHS As MsoTriState)
	Property Get RotateWithObject() As MsoTriState
	Property Let RotateWithObject(ByVal RHS As MsoTriState)
	Property Get PictureEffects() As PictureEffects
	Property Get GradientAngle() As Single
	Property Let GradientAngle(ByVal RHS As Single)
End Class

Class FreeformBuilder
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub AddNodes(ByVal SegmentType As MsoSegmentType, ByVal EditingType As MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single, Optional ByVal X2 As Single, Optional ByVal Y2 As Single, Optional ByVal X3 As Single, Optional ByVal Y3 As Single)
	Function ConvertToShape() As Shape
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

Class LineFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get BackColor() As ColorFormat
	Property Let BackColor(ByVal RHS As ColorFormat)
	Property Get BeginArrowheadLength() As MsoArrowheadLength
	Property Let BeginArrowheadLength(ByVal RHS As MsoArrowheadLength)
	Property Get BeginArrowheadStyle() As MsoArrowheadStyle
	Property Let BeginArrowheadStyle(ByVal RHS As MsoArrowheadStyle)
	Property Get BeginArrowheadWidth() As MsoArrowheadWidth
	Property Let BeginArrowheadWidth(ByVal RHS As MsoArrowheadWidth)
	Property Get DashStyle() As MsoLineDashStyle
	Property Let DashStyle(ByVal RHS As MsoLineDashStyle)
	Property Get EndArrowheadLength() As MsoArrowheadLength
	Property Let EndArrowheadLength(ByVal RHS As MsoArrowheadLength)
	Property Get EndArrowheadStyle() As MsoArrowheadStyle
	Property Let EndArrowheadStyle(ByVal RHS As MsoArrowheadStyle)
	Property Get EndArrowheadWidth() As MsoArrowheadWidth
	Property Let EndArrowheadWidth(ByVal RHS As MsoArrowheadWidth)
	Property Get ForeColor() As ColorFormat
	Property Let ForeColor(ByVal RHS As ColorFormat)
	Property Get Pattern() As MsoPatternType
	Property Let Pattern(ByVal RHS As MsoPatternType)
	Property Get Style() As MsoLineStyle
	Property Let Style(ByVal RHS As MsoLineStyle)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Visible() As MsoTriState
	Property Let Visible(ByVal RHS As MsoTriState)
	Property Get Weight() As Single
	Property Let Weight(ByVal RHS As Single)
	Property Get InsetPen() As MsoTriState
	Property Let InsetPen(ByVal RHS As MsoTriState)
End Class

Class ShapeNode
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get EditingType() As MsoEditingType
	Property Get Points() As Variant
	Property Get SegmentType() As MsoSegmentType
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
	Sub Insert(ByVal Index As Long, ByVal SegmentType As MsoSegmentType, ByVal EditingType As MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single, Optional ByVal X2 As Single, Optional ByVal Y2 As Single, Optional ByVal X3 As Single, Optional ByVal Y3 As Single)
	Sub SetEditingType(ByVal Index As Long, ByVal EditingType As MsoEditingType)
	Sub SetPosition(ByVal Index As Long, ByVal X1 As Single, ByVal Y1 As Single)
	Sub SetSegmentType(ByVal Index As Long, ByVal SegmentType As MsoSegmentType)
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
	Property Get ColorType() As MsoPictureColorType
	Property Let ColorType(ByVal RHS As MsoPictureColorType)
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
	Property Get TransparencyColor() As MsoRGBType
	Property Let TransparencyColor(ByVal RHS As MsoRGBType)
	Property Get TransparentBackground() As MsoTriState
	Property Let TransparentBackground(ByVal RHS As MsoTriState)
	Property Get Crop() As Crop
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
	Property Get Obscured() As MsoTriState
	Property Let Obscured(ByVal RHS As MsoTriState)
	Property Get OffsetX() As Single
	Property Let OffsetX(ByVal RHS As Single)
	Property Get OffsetY() As Single
	Property Let OffsetY(ByVal RHS As Single)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Type() As MsoShadowType
	Property Let Type(ByVal RHS As MsoShadowType)
	Property Get Visible() As MsoTriState
	Property Let Visible(ByVal RHS As MsoTriState)
	Property Get Style() As MsoShadowStyle
	Property Let Style(ByVal RHS As MsoShadowStyle)
	Property Get Blur() As Single
	Property Let Blur(ByVal RHS As Single)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get RotateWithShape() As MsoTriState
	Property Let RotateWithShape(ByVal RHS As MsoTriState)
End Class

Enum MsoScriptLanguage
	msoScriptLanguageJava = 1
	msoScriptLanguageVisualBasic = 2
	msoScriptLanguageASP = 3
	msoScriptLanguageOther = 4
End Enum

Enum MsoScriptLocation
	msoScriptLocationInHead = 1
	msoScriptLocationInBody = 2
End Enum

Class Script
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Extended() As String
	Property Let Extended(ByVal RHS As String)
	Property Get Id() As String
	Property Let Id(ByVal RHS As String)
	Property Get Language() As MsoScriptLanguage
	Property Let Language(ByVal RHS As MsoScriptLanguage)
	Property Get Location() As MsoScriptLocation
	Sub Delete()
	Property Get Shape() As Object
	Property Get ScriptText() As String
	Property Let ScriptText(ByVal RHS As String)
	Attribute ScriptText.VB_UserMemId = 0
End Class

Class Scripts
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As Script
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal Anchor As Object, Optional ByVal Location As MsoScriptLocation, Optional ByVal Language As MsoScriptLanguage, Optional ByVal Id As String, Optional ByVal Extended As String, Optional ByVal ScriptText As String) As Script
	Sub Delete()
End Class

Class Shape
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Apply()
	Sub Delete()
	Function Duplicate() As Shape
	Sub Flip(ByVal FlipCmd As MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Sub PickUp()
	Sub RerouteConnections()
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As MsoTriState, Optional ByVal fScale As MsoScaleFrom)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As MsoTriState, Optional ByVal fScale As MsoScaleFrom)
	Sub Select(Optional ByVal Replace As Variant)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As MsoZOrderCmd)
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As MsoAutoShapeType)
	Property Get BlackWhiteMode() As MsoBlackWhiteMode
	Property Let BlackWhiteMode(ByVal RHS As MsoBlackWhiteMode)
	Property Get Callout() As CalloutFormat
	Property Get ConnectionSiteCount() As Long
	Property Get Connector() As MsoTriState
	Property Get ConnectorFormat() As ConnectorFormat
	Property Get Fill() As FillFormat
	Property Get GroupItems() As GroupShapes
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HorizontalFlip() As MsoTriState
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Line() As LineFormat
	Property Get LockAspectRatio() As MsoTriState
	Property Let LockAspectRatio(ByVal RHS As MsoTriState)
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
	Property Get Type() As MsoShapeType
	Property Get VerticalFlip() As MsoTriState
	Property Get Vertices() As Variant
	Property Get Visible() As MsoTriState
	Property Let Visible(ByVal RHS As MsoTriState)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get ZOrderPosition() As Long
	Property Get Script() As Script
	Attribute Script.VB_MemberFlags = "40"
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get HasDiagram() As MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Diagram() As IMsoDiagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get Child() As MsoTriState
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
	Property Get TextFrame2() As TextFrame2
	Sub Cut()
	Sub Copy()
	Property Get HasChart() As MsoTriState
	Property Get Chart() As IMsoChart
	Property Get ShapeStyle() As MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As MsoShapeStyleIndex)
	Property Get BackgroundStyle() As MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As MsoBackgroundStyleIndex)
	Property Get SoftEdge() As SoftEdgeFormat
	Property Get Glow() As GlowFormat
	Property Get Reflection() As ReflectionFormat
	Property Get HasSmartArt() As MsoTriState
	Property Get SmartArt() As SmartArt
	Sub ConvertTextToSmartArt(ByVal Layout As SmartArtLayout)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get GraphicStyle() As MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As MsoGraphicStyleIndex)
	Sub SaveAsPicture(ByVal PictureType As MsoPictureType, ByVal FileName As String, ByVal FSaveShapesIndividually As Boolean)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As MsoTriState
	Property Let Decorative(ByVal RHS As MsoTriState)
	Property Get Locked() As MsoTriState
	Property Let Locked(ByVal RHS As MsoTriState)
End Class

Class ShapeRange
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Align(ByVal AlignCmd As MsoAlignCmd, ByVal RelativeTo As MsoTriState)
	Sub Apply()
	Sub Delete()
	Sub Distribute(ByVal DistributeCmd As MsoDistributeCmd, ByVal RelativeTo As MsoTriState)
	Function Duplicate() As ShapeRange
	Sub Flip(ByVal FlipCmd As MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Function Group() As Shape
	Sub PickUp()
	Function Regroup() As Shape
	Sub RerouteConnections()
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As MsoTriState, Optional ByVal fScale As MsoScaleFrom)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As MsoTriState, Optional ByVal fScale As MsoScaleFrom)
	Sub Select(Optional ByVal Replace As Variant)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As MsoZOrderCmd)
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As MsoAutoShapeType)
	Property Get BlackWhiteMode() As MsoBlackWhiteMode
	Property Let BlackWhiteMode(ByVal RHS As MsoBlackWhiteMode)
	Property Get Callout() As CalloutFormat
	Property Get ConnectionSiteCount() As Long
	Property Get Connector() As MsoTriState
	Property Get ConnectorFormat() As ConnectorFormat
	Property Get Fill() As FillFormat
	Property Get GroupItems() As GroupShapes
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HorizontalFlip() As MsoTriState
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Line() As LineFormat
	Property Get LockAspectRatio() As MsoTriState
	Property Let LockAspectRatio(ByVal RHS As MsoTriState)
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
	Property Get Type() As MsoShapeType
	Property Get VerticalFlip() As MsoTriState
	Property Get Vertices() As Variant
	Property Get Visible() As MsoTriState
	Property Let Visible(ByVal RHS As MsoTriState)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get ZOrderPosition() As Long
	Property Get Script() As Script
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get HasDiagram() As MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Diagram() As IMsoDiagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get Child() As MsoTriState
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
	Property Get TextFrame2() As TextFrame2
	Sub Cut()
	Sub Copy()
	Property Get HasChart() As MsoTriState
	Property Get Chart() As IMsoChart
	Property Get ShapeStyle() As MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As MsoShapeStyleIndex)
	Property Get BackgroundStyle() As MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As MsoBackgroundStyleIndex)
	Property Get SoftEdge() As SoftEdgeFormat
	Property Get Glow() As GlowFormat
	Property Get Reflection() As ReflectionFormat
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Sub MergeShapes(ByVal MergeCmd As MsoMergeCmd, Optional ByVal PrimaryShape As Shape)
	Property Get GraphicStyle() As MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As MsoGraphicStyleIndex)
	Sub SaveAsPicture(ByVal PictureType As MsoPictureType, ByVal FileName As String, ByVal FSaveShapesIndividually As Boolean)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As MsoTriState
	Property Let Decorative(ByVal RHS As MsoTriState)
	Property Get Locked() As MsoTriState
	Property Let Locked(ByVal RHS As MsoTriState)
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
	Function AddCallout(ByVal Type As MsoCalloutType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddConnector(ByVal Type As MsoConnectorType, ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddCurve(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddLabel(ByVal Orientation As MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddPicture(ByVal FileName As String, ByVal LinkToFile As MsoTriState, ByVal SaveWithDocument As MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddPolyline(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddShape(ByVal Type As MsoAutoShapeType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddTextEffect(ByVal PresetTextEffect As MsoPresetTextEffect, ByVal Text As String, ByVal FontName As String, ByVal FontSize As Single, ByVal FontBold As MsoTriState, ByVal FontItalic As MsoTriState, ByVal Left As Single, ByVal Top As Single) As Shape
	Function AddTextbox(ByVal Orientation As MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function BuildFreeform(ByVal EditingType As MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single) As FreeformBuilder
	Function Range(ByVal Index As Variant) As ShapeRange
	Sub SelectAll()
	Property Get Background() As Shape
	Property Get Default() As Shape
	Function AddDiagram(ByVal Type As MsoDiagramType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Attribute AddDiagram.VB_MemberFlags = "40"
	Function AddCanvas(ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Attribute AddCanvas.VB_MemberFlags = "40"
	Function AddChart(Optional ByVal Type As XlChartType, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Attribute AddChart.VB_MemberFlags = "40"
	Function AddTable(ByVal NumRows As Long, ByVal NumColumns As Long, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Attribute AddTable.VB_MemberFlags = "40"
	Function AddSmartArt(ByVal Layout As SmartArtLayout, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddChart2(Optional ByVal Style As Long, Optional ByVal Type As XlChartType, Optional ByVal Left As Single, Optional ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single, Optional ByVal NewLayout As Boolean) As Shape
	Function AddPicture2(ByVal FileName As String, ByVal LinkToFile As MsoTriState, ByVal SaveWithDocument As MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single, Optional ByVal Compress As MsoPictureCompress) As Shape
	Function Add3DModel(ByVal FileName As String, ByVal LinkToFile As MsoTriState, ByVal SaveWithDocument As MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
End Class

Class TextEffectFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub ToggleVerticalText()
	Property Get Alignment() As MsoTextEffectAlignment
	Property Let Alignment(ByVal RHS As MsoTextEffectAlignment)
	Property Get FontBold() As MsoTriState
	Property Let FontBold(ByVal RHS As MsoTriState)
	Property Get FontItalic() As MsoTriState
	Property Let FontItalic(ByVal RHS As MsoTriState)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get FontSize() As Single
	Property Let FontSize(ByVal RHS As Single)
	Property Get KernedPairs() As MsoTriState
	Property Let KernedPairs(ByVal RHS As MsoTriState)
	Property Get NormalizedHeight() As MsoTriState
	Property Let NormalizedHeight(ByVal RHS As MsoTriState)
	Property Get PresetShape() As MsoPresetTextEffectShape
	Property Let PresetShape(ByVal RHS As MsoPresetTextEffectShape)
	Property Get PresetTextEffect() As MsoPresetTextEffect
	Property Let PresetTextEffect(ByVal RHS As MsoPresetTextEffect)
	Property Get RotatedChars() As MsoTriState
	Property Let RotatedChars(ByVal RHS As MsoTriState)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Tracking() As Single
	Property Let Tracking(ByVal RHS As Single)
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
	Property Get Orientation() As MsoTextOrientation
	Property Let Orientation(ByVal RHS As MsoTextOrientation)
End Class

Class ThreeDFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub IncrementRotationX(ByVal Increment As Single)
	Sub IncrementRotationY(ByVal Increment As Single)
	Sub ResetRotation()
	Sub SetThreeDFormat(ByVal PresetThreeDFormat As MsoPresetThreeDFormat)
	Sub SetExtrusionDirection(ByVal PresetExtrusionDirection As MsoPresetExtrusionDirection)
	Property Get Depth() As Single
	Property Let Depth(ByVal RHS As Single)
	Property Get ExtrusionColor() As ColorFormat
	Property Get ExtrusionColorType() As MsoExtrusionColorType
	Property Let ExtrusionColorType(ByVal RHS As MsoExtrusionColorType)
	Property Get Perspective() As MsoTriState
	Property Let Perspective(ByVal RHS As MsoTriState)
	Property Get PresetExtrusionDirection() As MsoPresetExtrusionDirection
	Property Get PresetLightingDirection() As MsoPresetLightingDirection
	Property Let PresetLightingDirection(ByVal RHS As MsoPresetLightingDirection)
	Property Get PresetLightingSoftness() As MsoPresetLightingSoftness
	Property Let PresetLightingSoftness(ByVal RHS As MsoPresetLightingSoftness)
	Property Get PresetMaterial() As MsoPresetMaterial
	Property Let PresetMaterial(ByVal RHS As MsoPresetMaterial)
	Property Get PresetThreeDFormat() As MsoPresetThreeDFormat
	Property Get RotationX() As Single
	Property Let RotationX(ByVal RHS As Single)
	Property Get RotationY() As Single
	Property Let RotationY(ByVal RHS As Single)
	Property Get Visible() As MsoTriState
	Property Let Visible(ByVal RHS As MsoTriState)
	Sub SetPresetCamera(ByVal PresetCamera As MsoPresetCamera)
	Sub IncrementRotationZ(ByVal Increment As Single)
	Sub IncrementRotationHorizontal(ByVal Increment As Single)
	Sub IncrementRotationVertical(ByVal Increment As Single)
	Property Get PresetLighting() As MsoLightRigType
	Property Let PresetLighting(ByVal RHS As MsoLightRigType)
	Property Get Z() As Single
	Property Let Z(ByVal RHS As Single)
	Property Get BevelTopType() As MsoBevelType
	Property Let BevelTopType(ByVal RHS As MsoBevelType)
	Property Get BevelTopInset() As Single
	Property Let BevelTopInset(ByVal RHS As Single)
	Property Get BevelTopDepth() As Single
	Property Let BevelTopDepth(ByVal RHS As Single)
	Property Get BevelBottomType() As MsoBevelType
	Property Let BevelBottomType(ByVal RHS As MsoBevelType)
	Property Get BevelBottomInset() As Single
	Property Let BevelBottomInset(ByVal RHS As Single)
	Property Get BevelBottomDepth() As Single
	Property Let BevelBottomDepth(ByVal RHS As Single)
	Property Get PresetCamera() As MsoPresetCamera
	Property Get RotationZ() As Single
	Property Let RotationZ(ByVal RHS As Single)
	Property Get ContourWidth() As Single
	Property Let ContourWidth(ByVal RHS As Single)
	Property Get ContourColor() As ColorFormat
	Property Get FieldOfView() As Single
	Property Let FieldOfView(ByVal RHS As Single)
	Property Get ProjectText() As MsoTriState
	Property Let ProjectText(ByVal RHS As MsoTriState)
	Property Get LightAngle() As Single
	Property Let LightAngle(ByVal RHS As Single)
End Class

Class IMsoDispCagNotifySink
	Attribute Lib_Closed = True
	Sub InsertClip(ByVal pClipMoniker As Any, ByVal pItemMoniker As Any)
	Sub WindowIsClosing()
End Class

Class Balloon
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Checkboxes() As Object
	Property Get Labels() As Object
	Property Let BalloonType(ByVal RHS As MsoBalloonType)
	Property Get BalloonType() As MsoBalloonType
	Property Let Icon(ByVal RHS As MsoIconType)
	Property Get Icon() As MsoIconType
	Property Let Heading(ByVal RHS As String)
	Property Get Heading() As String
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
	Property Let Mode(ByVal RHS As MsoModeType)
	Property Get Mode() As MsoModeType
	Property Let Animation(ByVal RHS As MsoAnimationType)
	Property Get Animation() As MsoAnimationType
	Property Let Button(ByVal RHS As MsoButtonSetType)
	Property Get Button() As MsoButtonSetType
	Property Let Callback(ByVal RHS As String)
	Property Get Callback() As String
	Property Let Private(ByVal RHS As Long)
	Property Get Private() As Long
	Sub SetAvoidRectangle(ByVal Left As Long, ByVal Top As Long, ByVal Right As Long, ByVal Bottom As Long)
	Property Get Name() As String
	Function Show() As MsoBalloonButtonType
	Sub Close()
End Class

Class BalloonCheckboxes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Long) As Object
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Let Count(ByVal RHS As Long)
	Property Get [_NewEnum]() As Any
End Class

Class BalloonCheckbox
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item() As String
	Attribute Item.VB_UserMemId = 0
	Property Get Name() As String
	Property Get Parent() As Object
	Property Let Checked(ByVal RHS As Boolean)
	Property Get Checked() As Boolean
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
End Class

Class BalloonLabels
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Long) As Object
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Let Count(ByVal RHS As Long)
	Property Get [_NewEnum]() As Any
End Class

Class BalloonLabel
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item() As String
	Attribute Item.VB_UserMemId = 0
	Property Get Name() As String
	Property Get Parent() As Object
	Property Let Text(ByVal RHS As String)
	Property Get Text() As String
End Class

Class AnswerWizardFiles
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Long) As String
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Sub Add(ByVal FileName As String)
	Sub Delete(ByVal FileName As String)
End Class

Class AnswerWizard
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Files() As AnswerWizardFiles
	Sub ClearFileList()
	Sub ResetFileList()
End Class

Class Assistant
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Move(ByVal xLeft As Long, ByVal yTop As Long)
	Property Let Top(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Left() As Long
	Sub Help()
	Function StartWizard(ByVal On As Boolean, ByVal Callback As String, ByVal PrivateX As Long, Optional ByVal Animation As Variant, Optional ByVal CustomTeaser As Variant, Optional ByVal Top As Variant, Optional ByVal Left As Variant, Optional ByVal Bottom As Variant, Optional ByVal Right As Variant) As Long
	Sub EndWizard(ByVal WizardID As Long, ByVal varfSuccess As Boolean, Optional ByVal Animation As Variant)
	Sub ActivateWizard(ByVal WizardID As Long, ByVal act As MsoWizardActType, Optional ByVal Animation As Variant)
	Sub ResetTips()
	Property Get NewBalloon() As Balloon
	Property Get BalloonError() As MsoBalloonErrorType
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Animation() As MsoAnimationType
	Property Let Animation(ByVal RHS As MsoAnimationType)
	Property Get Reduced() As Boolean
	Property Let Reduced(ByVal RHS As Boolean)
	Property Let AssistWithHelp(ByVal RHS As Boolean)
	Property Get AssistWithHelp() As Boolean
	Property Let AssistWithWizards(ByVal RHS As Boolean)
	Property Get AssistWithWizards() As Boolean
	Property Let AssistWithAlerts(ByVal RHS As Boolean)
	Property Get AssistWithAlerts() As Boolean
	Property Let MoveWhenInTheWay(ByVal RHS As Boolean)
	Property Get MoveWhenInTheWay() As Boolean
	Property Let Sounds(ByVal RHS As Boolean)
	Property Get Sounds() As Boolean
	Property Let FeatureTips(ByVal RHS As Boolean)
	Property Get FeatureTips() As Boolean
	Property Let MouseTips(ByVal RHS As Boolean)
	Property Get MouseTips() As Boolean
	Property Let KeyboardShortcutTips(ByVal RHS As Boolean)
	Property Get KeyboardShortcutTips() As Boolean
	Property Let HighPriorityTips(ByVal RHS As Boolean)
	Property Get HighPriorityTips() As Boolean
	Property Let TipOfDay(ByVal RHS As Boolean)
	Property Get TipOfDay() As Boolean
	Property Let GuessHelp(ByVal RHS As Boolean)
	Property Get GuessHelp() As Boolean
	Property Let SearchWhenProgramming(ByVal RHS As Boolean)
	Property Get SearchWhenProgramming() As Boolean
	Property Get Item() As String
	Attribute Item.VB_UserMemId = 0
	Property Get FileName() As String
	Property Let FileName(ByVal RHS As String)
	Property Get Name() As String
	Property Get On() As Boolean
	Property Let On(ByVal RHS As Boolean)
	Function DoAlert(ByVal bstrAlertTitle As String, ByVal bstrAlertText As String, ByVal alb As MsoAlertButtonType, ByVal alc As MsoAlertIconType, ByVal ald As MsoAlertDefaultType, ByVal alq As MsoAlertCancelType, ByVal varfSysAlert As Boolean) As Long
End Class

Class DocumentProperty
	Property Get Parent() As Object
	Sub Delete()
	Property Get Name() As String
	Property Let Name(ByVal pbstrRetVal As String)
	Property Get Value() As Variant
	Property Let Value(ByVal pvargRetVal As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Type() As MsoDocProperties
	Property Let Type(ByVal ptypeRetVal As MsoDocProperties)
	Property Get LinkToContent() As Boolean
	Property Let LinkToContent(ByVal pfLinkRetVal As Boolean)
	Property Get LinkSource() As String
	Property Let LinkSource(ByVal pbstrSourceRetVal As String)
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class DocumentProperties
	Property Get Parent() As Object
	Property Get Item(ByVal Index As Variant) As DocumentProperty
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal Name As String, ByVal LinkToContent As Boolean, Optional ByVal Type As Variant, Optional ByVal Value As Variant, Optional ByVal LinkSource As Variant) As DocumentProperty
	Property Get [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Enum MsoFileFindOptions
	msoOptionsNew = 1
	msoOptionsAdd = 2
	msoOptionsWithin = 3
End Enum

Enum MsoFileFindView
	msoViewFileInfo = 1
	msoViewPreview = 2
	msoViewSummaryInfo = 3
End Enum

Enum MsoFileFindSortBy
	msoFileFindSortbyAuthor = 1
	msoFileFindSortbyDateCreated = 2
	msoFileFindSortbyLastSavedBy = 3
	msoFileFindSortbyDateSaved = 4
	msoFileFindSortbyFileName = 5
	msoFileFindSortbySize = 6
	msoFileFindSortbyTitle = 7
End Enum

Enum MsoFileFindListBy
	msoListbyName = 1
	msoListbyTitle = 2
End Enum

Class IFoundFiles
End Class

Class IFind
	Attribute Lib_Closed = True
	Property Get SearchPath() As String
	Attribute SearchPath.VB_UserMemId = 0
	Property Get Name() As String
	Property Get SubDir() As Boolean
	Property Get Title() As String
	Property Get Author() As String
	Property Get Keywords() As String
	Property Get Subject() As String
	Property Get Options() As MsoFileFindOptions
	Property Get MatchCase() As Boolean
	Property Get Text() As String
	Property Get PatternMatch() As Boolean
	Property Get DateSavedFrom() As Variant
	Property Get DateSavedTo() As Variant
	Property Get SavedBy() As String
	Property Get DateCreatedFrom() As Variant
	Property Get DateCreatedTo() As Variant
	Property Get View() As MsoFileFindView
	Property Get SortBy() As MsoFileFindSortBy
	Property Get ListBy() As MsoFileFindListBy
	Property Get SelectedFile() As Long
	Property Get Results() As IFoundFiles
	Function Show() As Long
	Property Let SearchPath(ByVal RHS As String)
	Attribute SearchPath.VB_UserMemId = 0
	Property Let Name(ByVal RHS As String)
	Property Let SubDir(ByVal RHS As Boolean)
	Property Let Title(ByVal RHS As String)
	Property Let Author(ByVal RHS As String)
	Property Let Keywords(ByVal RHS As String)
	Property Let Subject(ByVal RHS As String)
	Property Let Options(ByVal RHS As MsoFileFindOptions)
	Property Let MatchCase(ByVal RHS As Boolean)
	Property Let Text(ByVal RHS As String)
	Property Let PatternMatch(ByVal RHS As Boolean)
	Property Let DateSavedFrom(ByVal RHS As Variant)
	Property Let DateSavedTo(ByVal RHS As Variant)
	Property Let SavedBy(ByVal RHS As String)
	Property Let DateCreatedFrom(ByVal RHS As Variant)
	Property Let DateCreatedTo(ByVal RHS As Variant)
	Property Let View(ByVal RHS As MsoFileFindView)
	Property Let SortBy(ByVal RHS As MsoFileFindSortBy)
	Property Let ListBy(ByVal RHS As MsoFileFindListBy)
	Property Let SelectedFile(ByVal RHS As Long)
	Sub Execute()
	Sub Load(ByVal bstrQueryName As String)
	Sub Save(ByVal bstrQueryName As String)
	Sub Delete(ByVal bstrQueryName As String)
	Property Get FileType() As Long
	Property Let FileType(ByVal RHS As Long)
End Class

Enum MsoLastModified
	msoLastModifiedYesterday = 1
	msoLastModifiedToday = 2
	msoLastModifiedLastWeek = 3
	msoLastModifiedThisWeek = 4
	msoLastModifiedLastMonth = 5
	msoLastModifiedThisMonth = 6
	msoLastModifiedAnyTime = 7
End Enum

Enum MsoSortBy
	msoSortByFileName = 1
	msoSortBySize = 2
	msoSortByFileType = 3
	msoSortByLastModified = 4
	msoSortByNone = 5
End Enum

Enum MsoSortOrder
	msoSortOrderAscending = 1
	msoSortOrderDescending = 2
End Enum

Enum MsoConnector
	msoConnectorAnd = 1
	msoConnectorOr = 2
End Enum

Enum MsoCondition
	msoConditionFileTypeAllFiles = 1
	msoConditionFileTypeOfficeFiles = 2
	msoConditionFileTypeWordDocuments = 3
	msoConditionFileTypeExcelWorkbooks = 4
	msoConditionFileTypePowerPointPresentations = 5
	msoConditionFileTypeBinders = 6
	msoConditionFileTypeDatabases = 7
	msoConditionFileTypeTemplates = 8
	msoConditionIncludes = 9
	msoConditionIncludesPhrase = 10
	msoConditionBeginsWith = 11
	msoConditionEndsWith = 12
	msoConditionIncludesNearEachOther = 13
	msoConditionIsExactly = 14
	msoConditionIsNot = 15
	msoConditionYesterday = 16
	msoConditionToday = 17
	msoConditionTomorrow = 18
	msoConditionLastWeek = 19
	msoConditionThisWeek = 20
	msoConditionNextWeek = 21
	msoConditionLastMonth = 22
	msoConditionThisMonth = 23
	msoConditionNextMonth = 24
	msoConditionAnytime = 25
	msoConditionAnytimeBetween = 26
	msoConditionOn = 27
	msoConditionOnOrAfter = 28
	msoConditionOnOrBefore = 29
	msoConditionInTheNext = 30
	msoConditionInTheLast = 31
	msoConditionEquals = 32
	msoConditionDoesNotEqual = 33
	msoConditionAnyNumberBetween = 34
	msoConditionAtMost = 35
	msoConditionAtLeast = 36
	msoConditionMoreThan = 37
	msoConditionLessThan = 38
	msoConditionIsYes = 39
	msoConditionIsNo = 40
	msoConditionIncludesFormsOf = 41
	msoConditionFreeText = 42
	msoConditionFileTypeOutlookItems = 43
	msoConditionFileTypeMailItem = 44
	msoConditionFileTypeCalendarItem = 45
	msoConditionFileTypeContactItem = 46
	msoConditionFileTypeNoteItem = 47
	msoConditionFileTypeJournalItem = 48
	msoConditionFileTypeTaskItem = 49
	msoConditionFileTypePhotoDrawFiles = 50
	msoConditionFileTypeDataConnectionFiles = 51
	msoConditionFileTypePublisherFiles = 52
	msoConditionFileTypeProjectFiles = 53
	msoConditionFileTypeDocumentImagingFiles = 54
	msoConditionFileTypeVisioFiles = 55
	msoConditionFileTypeDesignerFiles = 56
	msoConditionFileTypeWebPages = 57
	msoConditionEqualsLow = 58
	msoConditionEqualsNormal = 59
	msoConditionEqualsHigh = 60
	msoConditionNotEqualToLow = 61
	msoConditionNotEqualToNormal = 62
	msoConditionNotEqualToHigh = 63
	msoConditionEqualsNotStarted = 64
	msoConditionEqualsInProgress = 65
	msoConditionEqualsCompleted = 66
	msoConditionEqualsWaitingForSomeoneElse = 67
	msoConditionEqualsDeferred = 68
	msoConditionNotEqualToNotStarted = 69
	msoConditionNotEqualToInProgress = 70
	msoConditionNotEqualToCompleted = 71
	msoConditionNotEqualToWaitingForSomeoneElse = 72
	msoConditionNotEqualToDeferred = 73
End Enum

Enum MsoFileType
	msoFileTypeAllFiles = 1
	msoFileTypeOfficeFiles = 2
	msoFileTypeWordDocuments = 3
	msoFileTypeExcelWorkbooks = 4
	msoFileTypePowerPointPresentations = 5
	msoFileTypeBinders = 6
	msoFileTypeDatabases = 7
	msoFileTypeTemplates = 8
	msoFileTypeOutlookItems = 9
	msoFileTypeMailItem = 10
	msoFileTypeCalendarItem = 11
	msoFileTypeContactItem = 12
	msoFileTypeNoteItem = 13
	msoFileTypeJournalItem = 14
	msoFileTypeTaskItem = 15
	msoFileTypePhotoDrawFiles = 16
	msoFileTypeDataConnectionFiles = 17
	msoFileTypePublisherFiles = 18
	msoFileTypeProjectFiles = 19
	msoFileTypeDocumentImagingFiles = 20
	msoFileTypeVisioFiles = 21
	msoFileTypeDesignerFiles = 22
	msoFileTypeWebPages = 23
End Enum

Class FoundFiles
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As String
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class PropertyTest
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Condition() As MsoCondition
	Property Get Value() As Variant
	Property Get SecondValue() As Variant
	Property Get Connector() As MsoConnector
End Class

Class PropertyTests
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As PropertyTest
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Sub Add(ByVal Name As String, ByVal Condition As MsoCondition, Optional ByVal Value As Variant, Optional ByVal SecondValue As Variant, Optional ByVal Connector As MsoConnector)
	Sub Remove(ByVal Index As Long)
	Property Get [_NewEnum]() As Any
End Class

Class FileSearch
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get SearchSubFolders() As Boolean
	Property Let SearchSubFolders(ByVal RHS As Boolean)
	Property Get MatchTextExactly() As Boolean
	Property Let MatchTextExactly(ByVal RHS As Boolean)
	Property Get MatchAllWordForms() As Boolean
	Property Let MatchAllWordForms(ByVal RHS As Boolean)
	Property Get FileName() As String
	Property Let FileName(ByVal RHS As String)
	Property Get FileType() As MsoFileType
	Property Let FileType(ByVal RHS As MsoFileType)
	Property Get LastModified() As MsoLastModified
	Property Let LastModified(ByVal RHS As MsoLastModified)
	Property Get TextOrProperty() As String
	Property Let TextOrProperty(ByVal RHS As String)
	Property Get LookIn() As String
	Property Let LookIn(ByVal RHS As String)
	Function Execute(Optional ByVal SortBy As MsoSortBy, Optional ByVal SortOrder As MsoSortOrder, Optional ByVal AlwaysAccurate As Boolean) As Long
	Sub NewSearch()
	Property Get FoundFiles() As FoundFiles
	Property Get PropertyTests() As PropertyTests
	Property Get SearchScopes() As SearchScopes
	Property Get SearchFolders() As SearchFolders
	Property Get FileTypes() As FileTypes
	Sub RefreshScopes()
End Class

Class COMAddIn
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Attribute Description.VB_UserMemId = 0
	Property Get ProgId() As String
	Property Get Guid() As String
	Property Get Connect() As Boolean
	Property Let Connect(ByVal RHS As Boolean)
	Property Get Object() As Object
	Property Let Object(ByVal RHS As Object)
	Property Get Parent() As Object
End Class

Class COMAddIns
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function Item(ByRef Index As Variant) As COMAddIn
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Sub Update()
	Property Get Parent() As Object
	Sub SetAppModal(ByVal varfModal As Boolean)
	Attribute SetAppModal.VB_MemberFlags = "40"
End Class

Enum MsoLanguageID
	msoLanguageIDMixed = -2
	msoLanguageIDNone = 0
	msoLanguageIDNoProofing = 1024
	msoLanguageIDAfrikaans = 1078
	msoLanguageIDAlbanian = 1052
	msoLanguageIDAmharic = 1118
	msoLanguageIDArabicAlgeria = 5121
	msoLanguageIDArabicBahrain = 15361
	msoLanguageIDArabicEgypt = 3073
	msoLanguageIDArabicIraq = 2049
	msoLanguageIDArabicJordan = 11265
	msoLanguageIDArabicKuwait = 13313
	msoLanguageIDArabicLebanon = 12289
	msoLanguageIDArabicLibya = 4097
	msoLanguageIDArabicMorocco = 6145
	msoLanguageIDArabicOman = 8193
	msoLanguageIDArabicQatar = 16385
	msoLanguageIDArabic = 1025
	msoLanguageIDArabicSyria = 10241
	msoLanguageIDArabicTunisia = 7169
	msoLanguageIDArabicUAE = 14337
	msoLanguageIDArabicYemen = 9217
	msoLanguageIDArmenian = 1067
	msoLanguageIDAssamese = 1101
	msoLanguageIDAzeriCyrillic = 2092
	msoLanguageIDAzeriLatin = 1068
	msoLanguageIDBasque = 1069
	msoLanguageIDByelorussian = 1059
	msoLanguageIDBengali = 1093
	msoLanguageIDBosnian = 4122
	msoLanguageIDBosnianBosniaHerzegovinaCyrillic = 8218
	msoLanguageIDBosnianBosniaHerzegovinaLatin = 5146
	msoLanguageIDBulgarian = 1026
	msoLanguageIDBurmese = 1109
	msoLanguageIDCatalan = 1027
	msoLanguageIDChineseHongKongSAR = 3076
	msoLanguageIDChineseMacaoSAR = 5124
	msoLanguageIDSimplifiedChinese = 2052
	msoLanguageIDChineseSingapore = 4100
	msoLanguageIDTraditionalChinese = 1028
	msoLanguageIDCherokee = 1116
	msoLanguageIDCroatian = 1050
	msoLanguageIDCzech = 1029
	msoLanguageIDDanish = 1030
	msoLanguageIDDivehi = 1125
	msoLanguageIDBelgianDutch = 2067
	msoLanguageIDDutch = 1043
	msoLanguageIDDzongkhaBhutan = 2129
	msoLanguageIDEdo = 1126
	msoLanguageIDEnglishAUS = 3081
	msoLanguageIDEnglishBelize = 10249
	msoLanguageIDEnglishCanadian = 4105
	msoLanguageIDEnglishCaribbean = 9225
	msoLanguageIDEnglishIndonesia = 14345
	msoLanguageIDEnglishIreland = 6153
	msoLanguageIDEnglishJamaica = 8201
	msoLanguageIDEnglishNewZealand = 5129
	msoLanguageIDEnglishPhilippines = 13321
	msoLanguageIDEnglishSouthAfrica = 7177
	msoLanguageIDEnglishTrinidadTobago = 11273
	msoLanguageIDEnglishUK = 2057
	msoLanguageIDEnglishUS = 1033
	msoLanguageIDEnglishZimbabwe = 12297
	msoLanguageIDEstonian = 1061
	msoLanguageIDFaeroese = 1080
	msoLanguageIDFarsi = 1065
	msoLanguageIDFilipino = 1124
	msoLanguageIDFinnish = 1035
	msoLanguageIDBelgianFrench = 2060
	msoLanguageIDFrenchCameroon = 11276
	msoLanguageIDFrenchCanadian = 3084
	msoLanguageIDFrenchCotedIvoire = 12300
	msoLanguageIDFrench = 1036
	msoLanguageIDFrenchHaiti = 15372
	msoLanguageIDFrenchLuxembourg = 5132
	msoLanguageIDFrenchMali = 13324
	msoLanguageIDFrenchMonaco = 6156
	msoLanguageIDFrenchMorocco = 14348
	msoLanguageIDFrenchReunion = 8204
	msoLanguageIDFrenchSenegal = 10252
	msoLanguageIDSwissFrench = 4108
	msoLanguageIDFrenchWestIndies = 7180
	msoLanguageIDFrenchZaire = 9228
	msoLanguageIDFrenchCongoDRC = 9228
	msoLanguageIDFrisianNetherlands = 1122
	msoLanguageIDFulfulde = 1127
	msoLanguageIDGaelicIreland = 2108
	msoLanguageIDGaelicScotland = 1084
	msoLanguageIDGalician = 1110
	msoLanguageIDGeorgian = 1079
	msoLanguageIDGermanAustria = 3079
	msoLanguageIDGerman = 1031
	msoLanguageIDGermanLiechtenstein = 5127
	msoLanguageIDGermanLuxembourg = 4103
	msoLanguageIDSwissGerman = 2055
	msoLanguageIDGreek = 1032
	msoLanguageIDGuarani = 1140
	msoLanguageIDGujarati = 1095
	msoLanguageIDHausa = 1128
	msoLanguageIDHawaiian = 1141
	msoLanguageIDHebrew = 1037
	msoLanguageIDHindi = 1081
	msoLanguageIDHungarian = 1038
	msoLanguageIDIbibio = 1129
	msoLanguageIDIcelandic = 1039
	msoLanguageIDIgbo = 1136
	msoLanguageIDIndonesian = 1057
	msoLanguageIDInuktitut = 1117
	msoLanguageIDItalian = 1040
	msoLanguageIDSwissItalian = 2064
	msoLanguageIDJapanese = 1041
	msoLanguageIDKannada = 1099
	msoLanguageIDKanuri = 1137
	msoLanguageIDKashmiri = 1120
	msoLanguageIDKashmiriDevanagari = 2144
	msoLanguageIDKazakh = 1087
	msoLanguageIDKhmer = 1107
	msoLanguageIDKirghiz = 1088
	msoLanguageIDKonkani = 1111
	msoLanguageIDKorean = 1042
	msoLanguageIDKyrgyz = 1088
	msoLanguageIDLatin = 1142
	msoLanguageIDLao = 1108
	msoLanguageIDLatvian = 1062
	msoLanguageIDLithuanian = 1063
	msoLanguageIDMacedonian = 1071
	msoLanguageIDMacedonianFYROM = 1071
	msoLanguageIDMalaysian = 1086
	msoLanguageIDMalayBruneiDarussalam = 2110
	msoLanguageIDMalayalam = 1100
	msoLanguageIDMaltese = 1082
	msoLanguageIDManipuri = 1112
	msoLanguageIDMaori = 1153
	msoLanguageIDMarathi = 1102
	msoLanguageIDMongolian = 1104
	msoLanguageIDNepali = 1121
	msoLanguageIDNorwegianBokmol = 1044
	msoLanguageIDNorwegianNynorsk = 2068
	msoLanguageIDOriya = 1096
	msoLanguageIDOromo = 1138
	msoLanguageIDPashto = 1123
	msoLanguageIDPolish = 1045
	msoLanguageIDBrazilianPortuguese = 1046
	msoLanguageIDPortuguese = 2070
	msoLanguageIDPunjabi = 1094
	msoLanguageIDQuechuaBolivia = 1131
	msoLanguageIDQuechuaEcuador = 2155
	msoLanguageIDQuechuaPeru = 3179
	msoLanguageIDRhaetoRomanic = 1047
	msoLanguageIDRomanianMoldova = 2072
	msoLanguageIDRomanian = 1048
	msoLanguageIDRussianMoldova = 2073
	msoLanguageIDRussian = 1049
	msoLanguageIDSamiLappish = 1083
	msoLanguageIDSanskrit = 1103
	msoLanguageIDSepedi = 1132
	msoLanguageIDSerbianBosniaHerzegovinaCyrillic = 7194
	msoLanguageIDSerbianBosniaHerzegovinaLatin = 6170
	msoLanguageIDSerbianCyrillic = 3098
	msoLanguageIDSerbianLatin = 2074
	msoLanguageIDSesotho = 1072
	msoLanguageIDSindhi = 1113
	msoLanguageIDSindhiPakistan = 2137
	msoLanguageIDSinhalese = 1115
	msoLanguageIDSlovak = 1051
	msoLanguageIDSlovenian = 1060
	msoLanguageIDSomali = 1143
	msoLanguageIDSorbian = 1070
	msoLanguageIDSpanishArgentina = 11274
	msoLanguageIDSpanishBolivia = 16394
	msoLanguageIDSpanishChile = 13322
	msoLanguageIDSpanishColombia = 9226
	msoLanguageIDSpanishCostaRica = 5130
	msoLanguageIDSpanishDominicanRepublic = 7178
	msoLanguageIDSpanishEcuador = 12298
	msoLanguageIDSpanishElSalvador = 17418
	msoLanguageIDSpanishGuatemala = 4106
	msoLanguageIDSpanishHonduras = 18442
	msoLanguageIDMexicanSpanish = 2058
	msoLanguageIDSpanishNicaragua = 19466
	msoLanguageIDSpanishPanama = 6154
	msoLanguageIDSpanishParaguay = 15370
	msoLanguageIDSpanishPeru = 10250
	msoLanguageIDSpanishPuertoRico = 20490
	msoLanguageIDSpanishModernSort = 3082
	msoLanguageIDSpanish = 1034
	msoLanguageIDSpanishUruguay = 14346
	msoLanguageIDSpanishVenezuela = 8202
	msoLanguageIDSutu = 1072
	msoLanguageIDSwahili = 1089
	msoLanguageIDSwedishFinland = 2077
	msoLanguageIDSwedish = 1053
	msoLanguageIDSyriac = 1114
	msoLanguageIDTajik = 1064
	msoLanguageIDTamil = 1097
	msoLanguageIDTamazight = 1119
	msoLanguageIDTamazightLatin = 2143
	msoLanguageIDTatar = 1092
	msoLanguageIDTelugu = 1098
	msoLanguageIDThai = 1054
	msoLanguageIDTibetan = 1105
	msoLanguageIDTigrignaEthiopic = 1139
	msoLanguageIDTigrignaEritrea = 2163
	msoLanguageIDTsonga = 1073
	msoLanguageIDTswana = 1074
	msoLanguageIDTurkish = 1055
	msoLanguageIDTurkmen = 1090
	msoLanguageIDUkrainian = 1058
	msoLanguageIDUrdu = 1056
	msoLanguageIDUzbekCyrillic = 2115
	msoLanguageIDUzbekLatin = 1091
	msoLanguageIDVenda = 1075
	msoLanguageIDVietnamese = 1066
	msoLanguageIDWelsh = 1106
	msoLanguageIDXhosa = 1076
	msoLanguageIDYi = 1144
	msoLanguageIDYiddish = 1085
	msoLanguageIDYoruba = 1130
	msoLanguageIDZulu = 1077
End Enum

Class LanguageSettings
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get LanguageID(ByVal Id As MsoAppLanguageID) As Long
	Property Get LanguagePreferredForEditing(ByVal lid As MsoLanguageID) As Boolean
	Property Get Parent() As Object
End Class

Class ICommandBarsEvents
End Class

Class [_CommandBarsEvents]
	Sub OnUpdate()
End Class

Class CommandBars
	Attribute Lib_Closed = True
	Event OnUpdate()
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get ActionControl() As CommandBarControl
	Property Get ActiveMenuBar() As CommandBar
	Function Add(Optional ByVal Name As Variant, Optional ByVal Position As Variant, Optional ByVal MenuBar As Variant, Optional ByVal Temporary As Variant) As CommandBar
	Property Get Count() As Long
	Property Get DisplayTooltips() As Boolean
	Property Let DisplayTooltips(ByVal RHS As Boolean)
	Property Get DisplayKeysInTooltips() As Boolean
	Property Let DisplayKeysInTooltips(ByVal RHS As Boolean)
	Function FindControl(Optional ByVal Type As Variant, Optional ByVal Id As Variant, Optional ByVal Tag As Variant, Optional ByVal Visible As Variant) As CommandBarControl
	Property Get Item(ByVal Index As Variant) As CommandBar
	Attribute Item.VB_UserMemId = 0
	Property Get LargeButtons() As Boolean
	Property Let LargeButtons(ByVal RHS As Boolean)
	Property Get MenuAnimationStyle() As MsoMenuAnimation
	Property Let MenuAnimationStyle(ByVal RHS As MsoMenuAnimation)
	Property Get [_NewEnum]() As Any
	Property Get Parent() As Object
	Sub ReleaseFocus()
	Property Get IdsString(ByVal ids As Long, ByRef pbstrName As String) As Long
	Attribute IdsString.VB_MemberFlags = "40"
	Property Get TmcGetName(ByVal tmc As Long, ByRef pbstrName As String) As Long
	Attribute TmcGetName.VB_MemberFlags = "40"
	Property Get AdaptiveMenus() As Boolean
	Property Let AdaptiveMenus(ByVal RHS As Boolean)
	Function FindControls(Optional ByVal Type As Variant, Optional ByVal Id As Variant, Optional ByVal Tag As Variant, Optional ByVal Visible As Variant) As CommandBarControls
	Function AddEx(Optional ByVal TbidOrName As Variant, Optional ByVal Position As Variant, Optional ByVal MenuBar As Variant, Optional ByVal Temporary As Variant, Optional ByVal TbtrProtection As Variant) As CommandBar
	Attribute AddEx.VB_MemberFlags = "40"
	Property Get DisplayFonts() As Boolean
	Property Let DisplayFonts(ByVal RHS As Boolean)
	Property Get DisableCustomize() As Boolean
	Property Let DisableCustomize(ByVal RHS As Boolean)
	Property Get DisableAskAQuestionDropdown() As Boolean
	Property Let DisableAskAQuestionDropdown(ByVal RHS As Boolean)
	Sub ExecuteMso(ByVal idMso As String)
	Function GetEnabledMso(ByVal idMso As String) As Boolean
	Function GetVisibleMso(ByVal idMso As String) As Boolean
	Function GetPressedMso(ByVal idMso As String) As Boolean
	Function GetLabelMso(ByVal idMso As String) As String
	Function GetScreentipMso(ByVal idMso As String) As String
	Function GetSupertipMso(ByVal idMso As String) As String
	Function GetImageMso(ByVal idMso As String, ByVal Width As Long, ByVal Height As Long) As stdole.IPictureDisp
	Sub CommitRenderingTransaction(ByVal hwnd As Long)
End Class

Class ICommandBarComboBoxEvents
End Class

Class [_CommandBarComboBoxEvents]
	Sub Change(ByVal Ctrl As CommandBarComboBox)
End Class

Class CommandBarComboBox
	Attribute Lib_Closed = True
	Event Change(ByVal Ctrl As CommandBarComboBox)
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get BeginGroup() As Boolean
	Property Let BeginGroup(ByVal RHS As Boolean)
	Property Get BuiltIn() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Control() As Object
	Attribute Control.VB_MemberFlags = "40"
	Function Copy(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Sub Delete(Optional ByVal Temporary As Variant)
	Property Get DescriptionText() As String
	Property Let DescriptionText(ByVal RHS As String)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Sub Execute()
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get Id() As Long
	Property Get Index() As Long
	Property Get InstanceId() As Long
	Attribute InstanceId.VB_MemberFlags = "40"
	Function Move(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Property Get Left() As Long
	Property Get OLEUsage() As MsoControlOLEUsage
	Property Let OLEUsage(ByVal RHS As MsoControlOLEUsage)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Property Get Parent() As CommandBar
	Property Get Parameter() As String
	Property Let Parameter(ByVal RHS As String)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Sub Reset()
	Sub SetFocus()
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get TooltipText() As String
	Property Let TooltipText(ByVal RHS As String)
	Property Get Top() As Long
	Property Get Type() As MsoControlType
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get IsPriorityDropped() As Boolean
	Sub Reserved1()
	Attribute Reserved1.VB_MemberFlags = "40"
	Sub Reserved2()
	Attribute Reserved2.VB_MemberFlags = "40"
	Sub Reserved3()
	Attribute Reserved3.VB_MemberFlags = "40"
	Sub Reserved4()
	Attribute Reserved4.VB_MemberFlags = "40"
	Sub Reserved5()
	Attribute Reserved5.VB_MemberFlags = "40"
	Sub Reserved6()
	Attribute Reserved6.VB_MemberFlags = "40"
	Sub Reserved7()
	Attribute Reserved7.VB_MemberFlags = "40"
	Sub AddItem(ByVal Text As String, Optional ByVal Index As Variant)
	Sub Clear()
	Property Get DropDownLines() As Long
	Property Let DropDownLines(ByVal RHS As Long)
	Property Get DropDownWidth() As Long
	Property Let DropDownWidth(ByVal RHS As Long)
	Property Get List(ByVal Index As Long) As String
	Property Let List(ByVal Index As Long, ByVal RHS As String)
	Property Get ListCount() As Long
	Property Get ListHeaderCount() As Long
	Property Let ListHeaderCount(ByVal RHS As Long)
	Property Get ListIndex() As Long
	Property Let ListIndex(ByVal RHS As Long)
	Sub RemoveItem(ByVal Index As Long)
	Property Get Style() As MsoComboStyle
	Property Let Style(ByVal RHS As MsoComboStyle)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get InstanceIdPtr() As Variant
	Attribute InstanceIdPtr.VB_MemberFlags = "40"
End Class

Class ICommandBarButtonEvents
End Class

Class [_CommandBarButtonEvents]
	Sub Click(ByVal Ctrl As CommandBarButton, ByRef CancelDefault As Boolean)
End Class

Class CommandBarButton
	Attribute Lib_Closed = True
	Event Click(ByVal Ctrl As CommandBarButton, ByRef CancelDefault As Boolean)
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get BeginGroup() As Boolean
	Property Let BeginGroup(ByVal RHS As Boolean)
	Property Get BuiltIn() As Boolean
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Control() As Object
	Attribute Control.VB_MemberFlags = "40"
	Function Copy(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Sub Delete(Optional ByVal Temporary As Variant)
	Property Get DescriptionText() As String
	Property Let DescriptionText(ByVal RHS As String)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Sub Execute()
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get HelpContextId() As Long
	Property Let HelpContextId(ByVal RHS As Long)
	Property Get HelpFile() As String
	Property Let HelpFile(ByVal RHS As String)
	Property Get Id() As Long
	Property Get Index() As Long
	Property Get InstanceId() As Long
	Attribute InstanceId.VB_MemberFlags = "40"
	Function Move(Optional ByVal Bar As Variant, Optional ByVal Before As Variant) As CommandBarControl
	Property Get Left() As Long
	Property Get OLEUsage() As MsoControlOLEUsage
	Property Let OLEUsage(ByVal RHS As MsoControlOLEUsage)
	Property Get OnAction() As String
	Property Let OnAction(ByVal RHS As String)
	Property Get Parent() As CommandBar
	Property Get Parameter() As String
	Property Let Parameter(ByVal RHS As String)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Sub Reset()
	Sub SetFocus()
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get TooltipText() As String
	Property Let TooltipText(ByVal RHS As String)
	Property Get Top() As Long
	Property Get Type() As MsoControlType
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get IsPriorityDropped() As Boolean
	Sub Reserved1()
	Attribute Reserved1.VB_MemberFlags = "40"
	Sub Reserved2()
	Attribute Reserved2.VB_MemberFlags = "40"
	Sub Reserved3()
	Attribute Reserved3.VB_MemberFlags = "40"
	Sub Reserved4()
	Attribute Reserved4.VB_MemberFlags = "40"
	Sub Reserved5()
	Attribute Reserved5.VB_MemberFlags = "40"
	Sub Reserved6()
	Attribute Reserved6.VB_MemberFlags = "40"
	Sub Reserved7()
	Attribute Reserved7.VB_MemberFlags = "40"
	Property Get BuiltInFace() As Boolean
	Property Let BuiltInFace(ByVal RHS As Boolean)
	Sub CopyFace()
	Property Get FaceId() As Long
	Property Let FaceId(ByVal RHS As Long)
	Sub PasteFace()
	Property Get ShortcutText() As String
	Property Let ShortcutText(ByVal RHS As String)
	Property Get State() As MsoButtonState
	Property Let State(ByVal RHS As MsoButtonState)
	Property Get Style() As MsoButtonStyle
	Property Let Style(ByVal RHS As MsoButtonStyle)
	Property Get HyperlinkType() As MsoCommandBarButtonHyperlinkType
	Property Let HyperlinkType(ByVal RHS As MsoCommandBarButtonHyperlinkType)
	Property Get Picture() As stdole.IPictureDisp
	Property Let Picture(ByVal RHS As stdole.IPictureDisp)
	Property Get Mask() As stdole.IPictureDisp
	Property Let Mask(ByVal RHS As stdole.IPictureDisp)
	Property Get InstanceIdPtr() As Variant
	Attribute InstanceIdPtr.VB_MemberFlags = "40"
End Class

Enum MsoScreenSize
	msoScreenSize544x376 = 0
	msoScreenSize640x480 = 1
	msoScreenSize720x512 = 2
	msoScreenSize800x600 = 3
	msoScreenSize1024x768 = 4
	msoScreenSize1152x882 = 5
	msoScreenSize1152x900 = 6
	msoScreenSize1280x1024 = 7
	msoScreenSize1600x1200 = 8
	msoScreenSize1800x1440 = 9
	msoScreenSize1920x1200 = 10
End Enum

Enum MsoCharacterSet
	msoCharacterSetArabic = 1
	msoCharacterSetCyrillic = 2
	msoCharacterSetEnglishWesternEuropeanOtherLatinScript = 3
	msoCharacterSetGreek = 4
	msoCharacterSetHebrew = 5
	msoCharacterSetJapanese = 6
	msoCharacterSetKorean = 7
	msoCharacterSetMultilingualUnicode = 8
	msoCharacterSetSimplifiedChinese = 9
	msoCharacterSetThai = 10
	msoCharacterSetTraditionalChinese = 11
	msoCharacterSetVietnamese = 12
End Enum

Enum MsoEncoding
	msoEncodingThai = 874
	msoEncodingJapaneseShiftJIS = 932
	msoEncodingSimplifiedChineseGBK = 936
	msoEncodingKorean = 949
	msoEncodingTraditionalChineseBig5 = 950
	msoEncodingUnicodeLittleEndian = 1200
	msoEncodingUnicodeBigEndian = 1201
	msoEncodingCentralEuropean = 1250
	msoEncodingCyrillic = 1251
	msoEncodingWestern = 1252
	msoEncodingGreek = 1253
	msoEncodingTurkish = 1254
	msoEncodingHebrew = 1255
	msoEncodingArabic = 1256
	msoEncodingBaltic = 1257
	msoEncodingVietnamese = 1258
	msoEncodingAutoDetect = 50001
	msoEncodingJapaneseAutoDetect = 50932
	msoEncodingSimplifiedChineseAutoDetect = 50936
	msoEncodingKoreanAutoDetect = 50949
	msoEncodingTraditionalChineseAutoDetect = 50950
	msoEncodingCyrillicAutoDetect = 51251
	msoEncodingGreekAutoDetect = 51253
	msoEncodingArabicAutoDetect = 51256
	msoEncodingISO88591Latin1 = 28591
	msoEncodingISO88592CentralEurope = 28592
	msoEncodingISO88593Latin3 = 28593
	msoEncodingISO88594Baltic = 28594
	msoEncodingISO88595Cyrillic = 28595
	msoEncodingISO88596Arabic = 28596
	msoEncodingISO88597Greek = 28597
	msoEncodingISO88598Hebrew = 28598
	msoEncodingISO88599Turkish = 28599
	msoEncodingISO885915Latin9 = 28605
	msoEncodingISO88598HebrewLogical = 38598
	msoEncodingISO2022JPNoHalfwidthKatakana = 50220
	msoEncodingISO2022JPJISX02021984 = 50221
	msoEncodingISO2022JPJISX02011989 = 50222
	msoEncodingISO2022KR = 50225
	msoEncodingISO2022CNTraditionalChinese = 50227
	msoEncodingISO2022CNSimplifiedChinese = 50229
	msoEncodingMacRoman = 10000
	msoEncodingMacJapanese = 10001
	msoEncodingMacTraditionalChineseBig5 = 10002
	msoEncodingMacKorean = 10003
	msoEncodingMacArabic = 10004
	msoEncodingMacHebrew = 10005
	msoEncodingMacGreek1 = 10006
	msoEncodingMacCyrillic = 10007
	msoEncodingMacSimplifiedChineseGB2312 = 10008
	msoEncodingMacRomania = 10010
	msoEncodingMacUkraine = 10017
	msoEncodingMacLatin2 = 10029
	msoEncodingMacIcelandic = 10079
	msoEncodingMacTurkish = 10081
	msoEncodingMacCroatia = 10082
	msoEncodingEBCDICUSCanada = 37
	msoEncodingEBCDICInternational = 500
	msoEncodingEBCDICMultilingualROECELatin2 = 870
	msoEncodingEBCDICGreekModern = 875
	msoEncodingEBCDICTurkishLatin5 = 1026
	msoEncodingEBCDICGermany = 20273
	msoEncodingEBCDICDenmarkNorway = 20277
	msoEncodingEBCDICFinlandSweden = 20278
	msoEncodingEBCDICItaly = 20280
	msoEncodingEBCDICLatinAmericaSpain = 20284
	msoEncodingEBCDICUnitedKingdom = 20285
	msoEncodingEBCDICJapaneseKatakanaExtended = 20290
	msoEncodingEBCDICFrance = 20297
	msoEncodingEBCDICArabic = 20420
	msoEncodingEBCDICGreek = 20423
	msoEncodingEBCDICHebrew = 20424
	msoEncodingEBCDICKoreanExtended = 20833
	msoEncodingEBCDICThai = 20838
	msoEncodingEBCDICIcelandic = 20871
	msoEncodingEBCDICTurkish = 20905
	msoEncodingEBCDICRussian = 20880
	msoEncodingEBCDICSerbianBulgarian = 21025
	msoEncodingEBCDICJapaneseKatakanaExtendedAndJapanese = 50930
	msoEncodingEBCDICUSCanadaAndJapanese = 50931
	msoEncodingEBCDICKoreanExtendedAndKorean = 50933
	msoEncodingEBCDICSimplifiedChineseExtendedAndSimplifiedChinese = 50935
	msoEncodingEBCDICUSCanadaAndTraditionalChinese = 50937
	msoEncodingEBCDICJapaneseLatinExtendedAndJapanese = 50939
	msoEncodingOEMUnitedStates = 437
	msoEncodingOEMGreek437G = 737
	msoEncodingOEMBaltic = 775
	msoEncodingOEMMultilingualLatinI = 850
	msoEncodingOEMMultilingualLatinII = 852
	msoEncodingOEMCyrillic = 855
	msoEncodingOEMTurkish = 857
	msoEncodingOEMPortuguese = 860
	msoEncodingOEMIcelandic = 861
	msoEncodingOEMHebrew = 862
	msoEncodingOEMCanadianFrench = 863
	msoEncodingOEMArabic = 864
	msoEncodingOEMNordic = 865
	msoEncodingOEMCyrillicII = 866
	msoEncodingOEMModernGreek = 869
	msoEncodingEUCJapanese = 51932
	msoEncodingEUCChineseSimplifiedChinese = 51936
	msoEncodingEUCKorean = 51949
	msoEncodingEUCTaiwaneseTraditionalChinese = 51950
	msoEncodingISCIIDevanagari = 57002
	msoEncodingISCIIBengali = 57003
	msoEncodingISCIITamil = 57004
	msoEncodingISCIITelugu = 57005
	msoEncodingISCIIAssamese = 57006
	msoEncodingISCIIOriya = 57007
	msoEncodingISCIIKannada = 57008
	msoEncodingISCIIMalayalam = 57009
	msoEncodingISCIIGujarati = 57010
	msoEncodingISCIIPunjabi = 57011
	msoEncodingArabicASMO = 708
	msoEncodingArabicTransparentASMO = 720
	msoEncodingKoreanJohab = 1361
	msoEncodingTaiwanCNS = 20000
	msoEncodingTaiwanTCA = 20001
	msoEncodingTaiwanEten = 20002
	msoEncodingTaiwanIBM5550 = 20003
	msoEncodingTaiwanTeleText = 20004
	msoEncodingTaiwanWang = 20005
	msoEncodingIA5IRV = 20105
	msoEncodingIA5German = 20106
	msoEncodingIA5Swedish = 20107
	msoEncodingIA5Norwegian = 20108
	msoEncodingUSASCII = 20127
	msoEncodingT61 = 20261
	msoEncodingISO6937NonSpacingAccent = 20269
	msoEncodingKOI8R = 20866
	msoEncodingExtAlphaLowercase = 21027
	msoEncodingKOI8U = 21866
	msoEncodingEuropa3 = 29001
	msoEncodingHZGBSimplifiedChinese = 52936
	msoEncodingSimplifiedChineseGB18030 = 54936
	msoEncodingUTF7 = 65000
	msoEncodingUTF8 = 65001
End Enum

Class WebPageFont
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get ProportionalFont() As String
	Property Let ProportionalFont(ByVal RHS As String)
	Property Get ProportionalFontSize() As Single
	Property Let ProportionalFontSize(ByVal RHS As Single)
	Property Get FixedWidthFont() As String
	Property Let FixedWidthFont(ByVal RHS As String)
	Property Get FixedWidthFontSize() As Single
	Property Let FixedWidthFontSize(ByVal RHS As Single)
End Class

Class WebPageFonts
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Count() As Long
	Property Get Item(ByVal Index As MsoCharacterSet) As WebPageFont
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Enum MsoHTMLProjectOpen
	msoHTMLProjectOpenSourceView = 1
	msoHTMLProjectOpenTextView = 2
End Enum

Enum MsoHTMLProjectState
	msoHTMLProjectStateDocumentLocked = 1
	msoHTMLProjectStateProjectLocked = 2
	msoHTMLProjectStateDocumentProjectUnlocked = 3
End Enum

Class HTMLProjectItem
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get IsOpen() As Boolean
	Sub LoadFromFile(ByVal FileName As String)
	Sub Open(Optional ByVal OpenKind As MsoHTMLProjectOpen)
	Sub SaveCopyAs(ByVal FileName As String)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get Parent() As Object
End Class

Class HTMLProjectItems
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function Item(ByRef Index As Variant) As HTMLProjectItem
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "1"
	Property Get Parent() As Object
End Class

Class HTMLProject
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get State() As MsoHTMLProjectState
	Attribute State.VB_UserMemId = 0
	Sub RefreshProject(Optional ByVal Refresh As Boolean)
	Sub RefreshDocument(Optional ByVal Refresh As Boolean)
	Property Get HTMLProjectItems() As HTMLProjectItems
	Property Get Parent() As Object
	Sub Open(Optional ByVal OpenKind As MsoHTMLProjectOpen)
End Class

Class MsoDebugOptions
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get FeatureReports() As Long
	Property Let FeatureReports(ByVal RHS As Long)
	Attribute FeatureReports.VB_MemberFlags = "40"
	Property Get OutputToDebugger() As Boolean
	Property Let OutputToDebugger(ByVal RHS As Boolean)
	Property Get OutputToFile() As Boolean
	Property Let OutputToFile(ByVal RHS As Boolean)
	Property Get OutputToMessageBox() As Boolean
	Property Let OutputToMessageBox(ByVal RHS As Boolean)
	Property Get UnitTestManager() As Any
	Sub AddIgnoredAssertTag(ByVal bstrTagToIgnore As String)
	Sub RemoveIgnoredAssertTag(ByVal bstrTagToIgnore As String)
End Class

Enum MsoFileDialogType
	msoFileDialogOpen = 1
	msoFileDialogSaveAs = 2
	msoFileDialogFilePicker = 3
	msoFileDialogFolderPicker = 4
End Enum

Enum MsoFileDialogView
	msoFileDialogViewList = 1
	msoFileDialogViewDetails = 2
	msoFileDialogViewProperties = 3
	msoFileDialogViewPreview = 4
	msoFileDialogViewThumbnail = 5
	msoFileDialogViewLargeIcons = 6
	msoFileDialogViewSmallIcons = 7
	msoFileDialogViewWebView = 8
	msoFileDialogViewTiles = 9
End Enum

Class FileDialogSelectedItems
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As String
	Attribute Item.VB_UserMemId = 0
End Class

Class FileDialogFilter
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Extensions() As String
	Property Get Description() As String
End Class

Class FileDialogFilters
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As FileDialogFilter
	Attribute Item.VB_UserMemId = 0
	Sub Delete(Optional ByVal filter As Variant)
	Sub Clear()
	Function Add(ByVal Description As String, ByVal Extensions As String, Optional ByVal Position As Variant) As FileDialogFilter
End Class

Class FileDialog
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Filters() As FileDialogFilters
	Property Get FilterIndex() As Long
	Property Let FilterIndex(ByVal RHS As Long)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get ButtonName() As String
	Property Let ButtonName(ByVal RHS As String)
	Property Get AllowMultiSelect() As Boolean
	Property Let AllowMultiSelect(ByVal RHS As Boolean)
	Property Get InitialView() As MsoFileDialogView
	Property Let InitialView(ByVal RHS As MsoFileDialogView)
	Property Get InitialFileName() As String
	Property Let InitialFileName(ByVal RHS As String)
	Property Get SelectedItems() As FileDialogSelectedItems
	Property Get DialogType() As MsoFileDialogType
	Property Get Item() As String
	Attribute Item.VB_UserMemId = 0
	Function Show() As Long
	Sub Execute()
End Class

Enum MsoAutomationSecurity
	msoAutomationSecurityLow = 1
	msoAutomationSecurityByUI = 2
	msoAutomationSecurityForceDisable = 3
End Enum

Class SignatureSet
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Item(ByVal iSig As Long) As Signature
	Attribute Item.VB_UserMemId = 0
	Function Add() As Signature
	Attribute Add.VB_MemberFlags = "40"
	Sub Commit()
	Attribute Commit.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Function AddNonVisibleSignature(Optional ByVal varSigProv As Variant) As Signature
	Property Get CanAddSignatureLine() As Boolean
	Function AddSignatureLine(Optional ByVal varSigProv As Variant) As Signature
	Property Get Subset() As MsoSignatureSubset
	Property Let Subset(ByVal RHS As MsoSignatureSubset)
	Property Let ShowSignaturesPane(ByVal RHS As Boolean)
End Class

Class Signature
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Signer() As String
	Attribute Signer.VB_MemberFlags = "40"
	Property Get Issuer() As String
	Attribute Issuer.VB_MemberFlags = "40"
	Property Get ExpireDate() As Variant
	Attribute ExpireDate.VB_MemberFlags = "40"
	Property Get IsValid() As Boolean
	Attribute IsValid.VB_MemberFlags = "40"
	Property Get AttachCertificate() As Boolean
	Property Let AttachCertificate(ByVal RHS As Boolean)
	Attribute AttachCertificate.VB_MemberFlags = "40"
	Sub Delete()
	Property Get Parent() As Object
	Property Get IsCertificateExpired() As Boolean
	Attribute IsCertificateExpired.VB_MemberFlags = "40"
	Property Get IsCertificateRevoked() As Boolean
	Attribute IsCertificateRevoked.VB_MemberFlags = "40"
	Property Get SignDate() As Variant
	Attribute SignDate.VB_MemberFlags = "40"
	Property Get IsSigned() As Boolean
	Sub Sign(Optional ByVal varSigImg As Variant, Optional ByVal varDelSuggSigner As Variant, Optional ByVal varDelSuggSignerLine2 As Variant, Optional ByVal varDelSuggSignerEmail As Variant)
	Property Get Details() As SignatureInfo
	Sub ShowDetails()
	Property Get CanSetup() As Boolean
	Property Get Setup() As SignatureSetup
	Property Get IsSignatureLine() As Boolean
	Property Get SignatureLineShape() As Object
	Property Get SortHint() As Long
End Class

Enum MailFormat
	mfPlainText = 1
	mfHTML = 2
	mfRTF = 3
End Enum

Alias IMsoEnvelopeVB As MsoEnvelope

Class IMsoEnvelopeVBEvents
	Sub EnvelopeShow()
	Sub EnvelopeHide()
End Class

Class MsoEnvelope
	Attribute Lib_Closed = True
	Event EnvelopeShow()
	Event EnvelopeHide()
	Property Get Introduction() As String
	Property Let Introduction(ByVal RHS As String)
	Property Get Item() As Object
	Property Get Parent() As Object
	Property Get CommandBars() As Object
End Class

Enum MsoAlertButtonType
	msoAlertButtonOK = 0
	msoAlertButtonOKCancel = 1
	msoAlertButtonAbortRetryIgnore = 2
	msoAlertButtonYesNoCancel = 3
	msoAlertButtonYesNo = 4
	msoAlertButtonRetryCancel = 5
	msoAlertButtonYesAllNoCancel = 6
End Enum

Enum MsoAlertIconType
	msoAlertIconNoIcon = 0
	msoAlertIconCritical = 1
	msoAlertIconQuery = 2
	msoAlertIconWarning = 3
	msoAlertIconInfo = 4
End Enum

Enum MsoAlertDefaultType
	msoAlertDefaultFirst = 0
	msoAlertDefaultSecond = 1
	msoAlertDefaultThird = 2
	msoAlertDefaultFourth = 3
	msoAlertDefaultFifth = 4
End Enum

Enum MsoAlertCancelType
	msoAlertCancelDefault = -1
	msoAlertCancelFirst = 0
	msoAlertCancelSecond = 1
	msoAlertCancelThird = 2
	msoAlertCancelFourth = 3
	msoAlertCancelFifth = 4
End Enum

Enum MsoSearchIn
	msoSearchInMyComputer = 0
	msoSearchInOutlook = 1
	msoSearchInMyNetworkPlaces = 2
	msoSearchInCustom = 3
End Enum

Enum MsoTargetBrowser
	msoTargetBrowserV3 = 0
	msoTargetBrowserV4 = 1
	msoTargetBrowserIE4 = 2
	msoTargetBrowserIE5 = 3
	msoTargetBrowserIE6 = 4
End Enum

Class FileTypes
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As MsoFileType
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Sub Add(ByVal FileType As MsoFileType)
	Sub Remove(ByVal Index As Long)
	Property Get [_NewEnum]() As Any
End Class

Class SearchFolders
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As ScopeFolder
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Sub Add(ByVal ScopeFolder As ScopeFolder)
	Sub Remove(ByVal Index As Long)
	Property Get [_NewEnum]() As Any
End Class

Class ScopeFolders
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As ScopeFolder
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class ScopeFolder
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Path() As String
	Property Get ScopeFolders() As ScopeFolders
	Sub AddToSearchFolders()
End Class

Class SearchScope
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Type() As MsoSearchIn
	Attribute Type.VB_UserMemId = 0
	Property Get ScopeFolder() As ScopeFolder
End Class

Class SearchScopes
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As SearchScope
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Enum MsoOrgChartOrientation
	msoOrgChartOrientationMixed = -2
	msoOrgChartOrientationVertical = 1
End Enum

Enum MsoOrgChartLayoutType
	msoOrgChartLayoutMixed = -2
	msoOrgChartLayoutStandard = 1
	msoOrgChartLayoutBothHanging = 2
	msoOrgChartLayoutLeftHanging = 3
	msoOrgChartLayoutRightHanging = 4
	msoOrgChartLayoutDefault = 5
End Enum

Enum MsoRelativeNodePosition
	msoBeforeNode = 1
	msoAfterNode = 2
	msoBeforeFirstSibling = 3
	msoAfterLastSibling = 4
End Enum

Enum MsoDiagramType
	msoDiagramMixed = -2
	msoDiagramOrgChart = 1
	msoDiagramCycle = 2
	msoDiagramRadial = 3
	msoDiagramPyramid = 4
	msoDiagramVenn = 5
	msoDiagramTarget = 6
End Enum

Enum MsoDiagramNodeType
	msoDiagramNode = 1
	msoDiagramAssistant = 2
End Enum

Class IMsoDiagram
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Nodes() As DiagramNodes
	Property Get Type() As MsoDiagramType
	Property Get AutoLayout() As MsoTriState
	Property Let AutoLayout(ByVal RHS As MsoTriState)
	Property Get Reverse() As MsoTriState
	Property Let Reverse(ByVal RHS As MsoTriState)
	Property Get AutoFormat() As MsoTriState
	Property Let AutoFormat(ByVal RHS As MsoTriState)
	Sub Convert(ByVal Type As MsoDiagramType)
	Sub FitText()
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
	Function AddNode(Optional ByVal Index As Variant, Optional ByVal NodeType As MsoDiagramNodeType) As DiagramNode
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
	Function AddNode(Optional ByVal Pos As MsoRelativeNodePosition, Optional ByVal NodeType As MsoDiagramNodeType) As DiagramNode
	Sub Delete()
	Sub MoveNode(ByVal TargetNode As DiagramNode, ByVal Pos As MsoRelativeNodePosition)
	Sub ReplaceNode(ByVal TargetNode As DiagramNode)
	Sub SwapNode(ByVal TargetNode As DiagramNode, Optional ByVal SwapChildren As Boolean)
	Function CloneNode(ByVal CopyChildren As Boolean, ByVal TargetNode As DiagramNode, Optional ByVal Pos As MsoRelativeNodePosition) As DiagramNode
	Sub TransferChildren(ByVal ReceivingNode As DiagramNode)
	Function NextNode() As DiagramNode
	Function PrevNode() As DiagramNode
	Property Get Parent() As Object
	Property Get Children() As DiagramNodeChildren
	Property Get Shape() As Shape
	Property Get Root() As DiagramNode
	Property Get Diagram() As IMsoDiagram
	Property Get Layout() As MsoOrgChartLayoutType
	Property Let Layout(ByVal RHS As MsoOrgChartLayoutType)
	Property Get TextShape() As Shape
End Class

Class CanvasShapes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Function AddCallout(ByVal Type As MsoCalloutType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddConnector(ByVal Type As MsoConnectorType, ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddCurve(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddLabel(ByVal Orientation As MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddPicture(ByVal FileName As String, ByVal LinkToFile As MsoTriState, ByVal SaveWithDocument As MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByVal Width As Single, Optional ByVal Height As Single) As Shape
	Function AddPolyline(ByVal SafeArrayOfPoints As Variant) As Shape
	Function AddShape(ByVal Type As MsoAutoShapeType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddTextEffect(ByVal PresetTextEffect As MsoPresetTextEffect, ByVal Text As String, ByVal FontName As String, ByVal FontSize As Single, ByVal FontBold As MsoTriState, ByVal FontItalic As MsoTriState, ByVal Left As Single, ByVal Top As Single) As Shape
	Function AddTextbox(ByVal Orientation As MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function BuildFreeform(ByVal EditingType As MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single) As FreeformBuilder
	Function Range(ByVal Index As Variant) As ShapeRange
	Sub SelectAll()
	Property Get Background() As Shape
End Class

Enum MsoMoveRow
	msoMoveRowFirst = -4
	msoMoveRowPrev = -3
	msoMoveRowNext = -2
	msoMoveRowNbr = -1
End Enum

Class OfficeDataSourceObject
	Attribute Lib_Closed = True
	Property Get ConnectString() As String
	Property Let ConnectString(ByVal RHS As String)
	Property Get Table() As String
	Property Let Table(ByVal RHS As String)
	Property Get DataSource() As String
	Property Let DataSource(ByVal RHS As String)
	Property Get Columns() As Object
	Property Get RowCount() As Long
	Property Get Filters() As Object
	Function Move(ByVal MsoMoveRow As MsoMoveRow, Optional ByVal RowNbr As Long) As Long
	Sub Open(Optional ByVal bstrSrc As String, Optional ByVal bstrConnect As String, Optional ByVal bstrTable As String, Optional ByVal fOpenExclusive As Long, Optional ByVal fNeverPrompt As Long)
	Sub SetSortOrder(ByVal SortField1 As String, Optional ByVal SortAscending1 As Boolean, Optional ByVal SortField2 As String, Optional ByVal SortAscending2 As Boolean, Optional ByVal SortField3 As String, Optional ByVal SortAscending3 As Boolean)
	Sub ApplyFilter()
End Class

Class ODSOColumn
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Index() As Long
	Property Get Name() As String
	Property Get Parent() As Object
	Property Get Value() As String
End Class

Class ODSOColumns
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Count() As Long
	Property Get Parent() As Object
	Function Item(ByVal varIndex As Variant) As Object
End Class

Enum MsoFilterComparison
	msoFilterComparisonEqual = 0
	msoFilterComparisonNotEqual = 1
	msoFilterComparisonLessThan = 2
	msoFilterComparisonGreaterThan = 3
	msoFilterComparisonLessThanEqual = 4
	msoFilterComparisonGreaterThanEqual = 5
	msoFilterComparisonIsBlank = 6
	msoFilterComparisonIsNotBlank = 7
	msoFilterComparisonContains = 8
	msoFilterComparisonNotContains = 9
End Enum

Enum MsoFilterConjunction
	msoFilterConjunctionAnd = 0
	msoFilterConjunctionOr = 1
End Enum

Class ODSOFilter
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Index() As Long
	Property Get Parent() As Object
	Property Get Column() As String
	Property Let Column(ByVal RHS As String)
	Property Get Comparison() As MsoFilterComparison
	Property Let Comparison(ByVal RHS As MsoFilterComparison)
	Property Get CompareTo() As String
	Property Let CompareTo(ByVal RHS As String)
	Property Get Conjunction() As MsoFilterConjunction
	Property Let Conjunction(ByVal RHS As MsoFilterConjunction)
End Class

Class ODSOFilters
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Count() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Object
	Sub Add(ByVal Column As String, ByVal Comparison As MsoFilterComparison, ByVal Conjunction As MsoFilterConjunction, Optional ByVal bstrCompareTo As String, Optional ByVal DeferUpdate As Boolean)
	Sub Delete(ByVal Index As Long, Optional ByVal DeferUpdate As Boolean)
End Class

Enum MsoFileNewSection
	msoOpenDocument = 0
	msoNew = 1
	msoNewfromExistingFile = 2
	msoNewfromTemplate = 3
	msoBottomSection = 4
End Enum

Enum MsoFileNewAction
	msoEditFile = 0
	msoCreateNewFile = 1
	msoOpenFile = 2
End Enum

Class NewFile
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function Add(ByVal FileName As String, Optional ByVal Section As Variant, Optional ByVal DisplayName As Variant, Optional ByVal Action As Variant) As Boolean
	Function Remove(ByVal FileName As String, Optional ByVal Section As Variant, Optional ByVal DisplayName As Variant, Optional ByVal Action As Variant) As Boolean
End Class

Class WebComponent
	Attribute Lib_Closed = True
	Property Get Shape() As Object
	Property Get URL() As String
	Property Let URL(ByVal RHS As String)
	Property Get HTML() As String
	Property Let HTML(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Sub SetPlaceHolderGraphic(ByVal PlaceHolderGraphic As String)
	Sub Commit()
	Sub Revert()
End Class

Class WebComponentWindowExternal
	Attribute Lib_Closed = True
	Property Get InterfaceVersion() As Long
	Property Get ApplicationName() As String
	Property Get ApplicationVersion() As Long
	Property Get Application() As Object
	Sub CloseWindow()
	Property Get WebComponent() As WebComponent
End Class

Class WebComponentFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Parent() As Object
	Property Get URL() As String
	Property Let URL(ByVal RHS As String)
	Property Get HTML() As String
	Property Let HTML(ByVal RHS As String)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get PreviewGraphic() As String
	Property Let PreviewGraphic(ByVal RHS As String)
	Sub LaunchPropertiesWindow()
End Class

Enum MsoLanguageIDHidden
	msoLanguageIDChineseHongKong = 3076
	msoLanguageIDChineseMacao = 5124
	msoLanguageIDEnglishTrinidad = 11273
End Enum

Class ILicWizExternal
	Attribute Lib_Closed = True
	Sub PrintHtmlDocument(ByVal punkHtmlDoc As Any)
	Sub InvokeDateTimeApplet()
	Function FormatDate(ByVal date As Date, Optional ByVal pFormat As String) As String
	Sub ShowHelp(Optional ByRef pvarId As Variant)
	Sub Terminate()
	Sub DisableVORWReminder(ByVal BPC As Long)
	Function SaveReceipt(ByVal bstrReceipt As String) As String
	Sub OpenInDefaultBrowser(ByVal bstrUrl As String)
	Function MsoAlert(ByVal bstrText As String, ByVal bstrButtons As String, ByVal bstrIcon As String) As Long
	Function DepositPidKey(ByVal bstrKey As String, ByVal fMORW As Long) As Long
	Sub WriteLog(ByVal bstrMessage As String)
	Sub ResignDpc(ByVal bstrProductCode As String)
	Sub ResetPID()
	Sub SetDialogSize(ByVal dx As Long, ByVal dy As Long)
	Function VerifyClock(ByVal lMode As Long) As Long
	Sub SortSelectOptions(ByVal pdispSelect As Object)
	Sub InternetDisconnect()
	Function GetConnectedState() As Long
	Property Get Context() As Long
	Property Get Validator() As Object
	Property Get LicAgent() As Object
	Property Get CountryInfo() As String
	Property Let WizardVisible(ByVal RHS As Long)
	Property Let WizardTitle(ByVal RHS As String)
	Property Get AnimationEnabled() As Long
	Property Let CurrentHelpId(ByVal RHS As Long)
	Property Get OfficeOnTheWebUrl() As String
End Class

Class ILicValidator
	Attribute Lib_Closed = True
	Property Get Products() As Variant
	Property Get Selection() As Long
	Property Let Selection(ByVal RHS As Long)
End Class

Class ILicAgent
	Attribute Lib_Closed = True
	Function Initialize(ByVal dwBPC As Any, ByVal dwMode As Any, ByVal bstrLicSource As String) As Any
	Function GetFirstName() As String
	Sub SetFirstName(ByVal bstrNewVal As String)
	Function GetLastName() As String
	Sub SetLastName(ByVal bstrNewVal As String)
	Function GetOrgName() As String
	Sub SetOrgName(ByVal bstrNewVal As String)
	Function GetEmail() As String
	Sub SetEmail(ByVal bstrNewVal As String)
	Function GetPhone() As String
	Sub SetPhone(ByVal bstrNewVal As String)
	Function GetAddress1() As String
	Sub SetAddress1(ByVal bstrNewVal As String)
	Function GetCity() As String
	Sub SetCity(ByVal bstrNewVal As String)
	Function GetState() As String
	Sub SetState(ByVal bstrNewVal As String)
	Function GetCountryCode() As String
	Sub SetCountryCode(ByVal bstrNewVal As String)
	Function GetCountryDesc() As String
	Sub SetCountryDesc(ByVal bstrNewVal As String)
	Function GetZip() As String
	Sub SetZip(ByVal bstrNewVal As String)
	Function GetIsoLanguage() As Any
	Sub SetIsoLanguage(ByVal dwNewVal As Any)
	Function GetMSUpdate() As String
	Sub SetMSUpdate(ByVal bstrNewVal As String)
	Function GetMSOffer() As String
	Sub SetMSOffer(ByVal bstrNewVal As String)
	Function GetOtherOffer() As String
	Sub SetOtherOffer(ByVal bstrNewVal As String)
	Function GetAddress2() As String
	Sub SetAddress2(ByVal bstrNewVal As String)
	Function CheckSystemClock() As Any
	Function GetExistingExpiryDate() As Date
	Function GetNewExpiryDate() As Date
	Function GetBillingFirstName() As String
	Sub SetBillingFirstName(ByVal bstrNewVal As String)
	Function GetBillingLastName() As String
	Sub SetBillingLastName(ByVal bstrNewVal As String)
	Function GetBillingPhone() As String
	Sub SetBillingPhone(ByVal bstrNewVal As String)
	Function GetBillingAddress1() As String
	Sub SetBillingAddress1(ByVal bstrNewVal As String)
	Function GetBillingAddress2() As String
	Sub SetBillingAddress2(ByVal bstrNewVal As String)
	Function GetBillingCity() As String
	Sub SetBillingCity(ByVal bstrNewVal As String)
	Function GetBillingState() As String
	Sub SetBillingState(ByVal bstrNewVal As String)
	Function GetBillingCountryCode() As String
	Sub SetBillingCountryCode(ByVal bstrNewVal As String)
	Function GetBillingZip() As String
	Sub SetBillingZip(ByVal bstrNewVal As String)
	Function SaveBillingInfo(ByVal bSave As Long) As Any
	Function IsCCRenewalCountry(ByVal bstrCountryCode As String) As Long
	Function GetVATLabel(ByVal bstrCountryCode As String) As String
	Function GetCCRenewalExpiryDate() As Date
	Sub SetVATNumber(ByVal bstrVATNumber As String)
	Sub SetCreditCardType(ByVal bstrCCCode As String)
	Sub SetCreditCardNumber(ByVal bstrCCNumber As String)
	Sub SetCreditCardExpiryYear(ByVal dwCCYear As Any)
	Sub SetCreditCardExpiryMonth(ByVal dwCCMonth As Any)
	Function GetCreditCardCount() As Any
	Function GetCreditCardCode(ByVal dwIndex As Any) As String
	Function GetCreditCardName(ByVal dwIndex As Any) As String
	Function GetVATNumber() As String
	Function GetCreditCardType() As String
	Function GetCreditCardNumber() As String
	Function GetCreditCardExpiryYear() As Any
	Function GetCreditCardExpiryMonth() As Any
	Function GetDisconnectOption() As Long
	Sub SetDisconnectOption(ByVal bNewVal As Long)
	Sub AsyncProcessHandshakeRequest(ByVal bReviseCustInfo As Long)
	Sub AsyncProcessNewLicenseRequest()
	Sub AsyncProcessReissueLicenseRequest()
	Sub AsyncProcessRetailRenewalLicenseRequest()
	Sub AsyncProcessReviseCustInfoRequest()
	Sub AsyncProcessCCRenewalPriceRequest()
	Sub AsyncProcessCCRenewalLicenseRequest()
	Function GetAsyncProcessReturnCode() As Any
	Function IsUpgradeAvailable() As Long
	Sub WantUpgrade(ByVal bWantUpgrade As Long)
	Sub AsyncProcessDroppedLicenseRequest()
	Function GenerateInstallationId() As String
	Function DepositConfirmationId(ByVal bstrVal As String) As Any
	Function VerifyCheckDigits(ByVal bstrCIDIID As String) As Long
	Function GetCurrentExpiryDate() As Date
	Sub CancelAsyncProcessRequest(ByVal bIsLicenseRequest As Long)
	Function GetCurrencyDescription(ByVal dwCurrencyIndex As Any) As String
	Function GetPriceItemCount() As Any
	Function GetPriceItemLabel(ByVal dwIndex As Any) As String
	Function GetPriceItemValue(ByVal dwCurrencyIndex As Any, ByVal dwIndex As Any) As String
	Function GetInvoiceText() As String
	Function GetBackendErrorMsg() As String
	Function GetCurrencyOption() As Any
	Sub SetCurrencyOption(ByVal dwCurrencyOption As Any)
	Function GetEndOfLifeHtmlText() As String
	Function DisplaySSLCert() As Any
End Class

Class IMsoEServicesDialog
	Attribute Lib_Closed = True
	Sub Close(Optional ByVal ApplyWebComponentChanges As Boolean)
	Sub AddTrustedDomain(ByVal Domain As String)
	Property Get ApplicationName() As String
	Property Get Application() As Object
	Property Get WebComponent() As Object
	Property Get ClipArt() As Object
End Class

Class WebComponentProperties
	Attribute Lib_Closed = True
	Property Get Shape() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get URL() As String
	Property Let URL(ByVal RHS As String)
	Property Get HTML() As String
	Property Let HTML(ByVal RHS As String)
	Property Get PreviewGraphic() As String
	Property Let PreviewGraphic(ByVal RHS As String)
	Property Get PreviewHTML() As String
	Property Let PreviewHTML(ByVal RHS As String)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
End Class

Class SmartDocument
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get SolutionID() As String
	Property Let SolutionID(ByVal RHS As String)
	Property Get SolutionURL() As String
	Property Let SolutionURL(ByVal RHS As String)
	Sub PickSolution(Optional ByVal ConsiderAllSchemas As Boolean)
	Sub RefreshPane()
End Class

Class SharedWorkspaceMember
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get DomainName() As String
	Attribute DomainName.VB_UserMemId = 0
	Property Get Name() As String
	Property Get Email() As String
	Sub Delete()
	Property Get Id() As String
	Attribute Id.VB_MemberFlags = "40"
	Property Get Parent() As Object
End Class

Class SharedWorkspaceMembers
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Long) As SharedWorkspaceMember
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal Email As String, ByVal DomainName As String, ByVal DisplayName As String, Optional ByVal Role As Variant) As SharedWorkspaceMember
	Property Get Parent() As Object
	Property Get ItemCountExceeded() As Boolean
End Class

Enum MsoSharedWorkspaceTaskStatus
	msoSharedWorkspaceTaskStatusNotStarted = 1
	msoSharedWorkspaceTaskStatusInProgress = 2
	msoSharedWorkspaceTaskStatusCompleted = 3
	msoSharedWorkspaceTaskStatusDeferred = 4
	msoSharedWorkspaceTaskStatusWaiting = 5
End Enum

Enum MsoSharedWorkspaceTaskPriority
	msoSharedWorkspaceTaskPriorityHigh = 1
	msoSharedWorkspaceTaskPriorityNormal = 2
	msoSharedWorkspaceTaskPriorityLow = 3
End Enum

Class SharedWorkspaceTask
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Attribute Title.VB_UserMemId = 0
	Property Get AssignedTo() As String
	Property Let AssignedTo(ByVal RHS As String)
	Property Get Status() As MsoSharedWorkspaceTaskStatus
	Property Let Status(ByVal RHS As MsoSharedWorkspaceTaskStatus)
	Property Get Priority() As MsoSharedWorkspaceTaskPriority
	Property Let Priority(ByVal RHS As MsoSharedWorkspaceTaskPriority)
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Property Get DueDate() As Variant
	Property Let DueDate(ByVal RHS As Variant)
	Property Get CreatedBy() As String
	Property Get CreatedDate() As Variant
	Property Get ModifiedBy() As String
	Property Get ModifiedDate() As Variant
	Sub Save()
	Sub Delete()
	Property Get Parent() As Object
End Class

Class SharedWorkspaceTasks
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As SharedWorkspaceTask
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal Title As String, Optional ByVal Status As Variant, Optional ByVal Priority As Variant, Optional ByVal Assignee As Variant, Optional ByVal Description As Variant, Optional ByVal DueDate As Variant) As SharedWorkspaceTask
	Property Get Parent() As Object
	Property Get ItemCountExceeded() As Boolean
	Property Get [_NewEnum]() As Any
End Class

Class SharedWorkspaceFile
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get URL() As String
	Attribute URL.VB_UserMemId = 0
	Property Get CreatedBy() As String
	Property Get CreatedDate() As Variant
	Property Get ModifiedBy() As String
	Property Get ModifiedDate() As Variant
	Sub Delete()
	Property Get Parent() As Object
End Class

Class SharedWorkspaceFiles
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Long) As SharedWorkspaceFile
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal FileName As String, Optional ByVal ParentFolder As Variant, Optional ByVal OverwriteIfFileAlreadyExists As Variant, Optional ByVal KeepInSync As Variant) As SharedWorkspaceFile
	Property Get Parent() As Object
	Property Get ItemCountExceeded() As Boolean
End Class

Class SharedWorkspaceFolder
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get FolderName() As String
	Attribute FolderName.VB_UserMemId = 0
	Sub Delete(Optional ByVal DeleteEventIfFolderContainsFiles As Variant)
	Property Get Parent() As Object
End Class

Class SharedWorkspaceFolders
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Long) As SharedWorkspaceFolder
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal FolderName As String, Optional ByVal ParentFolder As Variant) As SharedWorkspaceFolder
	Property Get Parent() As Object
	Property Get ItemCountExceeded() As Boolean
End Class

Class SharedWorkspaceLink
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get URL() As String
	Property Let URL(ByVal RHS As String)
	Attribute URL.VB_UserMemId = 0
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Property Get Notes() As String
	Property Let Notes(ByVal RHS As String)
	Property Get CreatedBy() As String
	Property Get CreatedDate() As Variant
	Property Get ModifiedBy() As String
	Property Get ModifiedDate() As Variant
	Sub Save()
	Sub Delete()
	Property Get Parent() As Object
End Class

Class SharedWorkspaceLinks
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Long) As SharedWorkspaceLink
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal URL As String, Optional ByVal Description As Variant, Optional ByVal Notes As Variant) As SharedWorkspaceLink
	Property Get Parent() As Object
	Property Get ItemCountExceeded() As Boolean
End Class

Class SharedWorkspace
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Attribute Name.VB_UserMemId = 0
	Property Get Members() As SharedWorkspaceMembers
	Property Get Tasks() As SharedWorkspaceTasks
	Property Get Files() As SharedWorkspaceFiles
	Property Get Folders() As SharedWorkspaceFolders
	Property Get Links() As SharedWorkspaceLinks
	Sub Refresh()
	Sub CreateNew(Optional ByVal URL As Variant, Optional ByVal Name As Variant)
	Sub Delete()
	Property Get Parent() As Object
	Property Get URL() As String
	Property Get Connected() As Boolean
	Property Get LastRefreshed() As Variant
	Property Get SourceURL() As String
	Property Let SourceURL(ByVal RHS As String)
	Sub RemoveDocument()
	Sub Disconnect()
End Class

Enum MsoSyncVersionType
	msoSyncVersionLastViewed = 0
	msoSyncVersionServer = 1
End Enum

Enum MsoSyncConflictResolutionType
	msoSyncConflictClientWins = 0
	msoSyncConflictServerWins = 1
	msoSyncConflictMerge = 2
End Enum

Enum MsoSyncCompareType
	msoSyncCompareAndMerge = 0
	msoSyncCompareSideBySide = 1
End Enum

Enum MsoSyncAvailableType
	msoSyncAvailableNone = 0
	msoSyncAvailableOffline = 1
	msoSyncAvailableAnywhere = 2
End Enum

Enum MsoSyncEventType
	msoSyncEventDownloadInitiated = 0
	msoSyncEventDownloadSucceeded = 1
	msoSyncEventDownloadFailed = 2
	msoSyncEventUploadInitiated = 3
	msoSyncEventUploadSucceeded = 4
	msoSyncEventUploadFailed = 5
	msoSyncEventDownloadNoChange = 6
	msoSyncEventOffline = 7
End Enum

Enum MsoSyncErrorType
	msoSyncErrorNone = 0
	msoSyncErrorUnauthorizedUser = 1
	msoSyncErrorCouldNotConnect = 2
	msoSyncErrorOutOfSpace = 3
	msoSyncErrorFileNotFound = 4
	msoSyncErrorFileTooLarge = 5
	msoSyncErrorFileInUse = 6
	msoSyncErrorVirusUpload = 7
	msoSyncErrorVirusDownload = 8
	msoSyncErrorUnknownUpload = 9
	msoSyncErrorUnknownDownload = 10
	msoSyncErrorCouldNotOpen = 11
	msoSyncErrorCouldNotUpdate = 12
	msoSyncErrorCouldNotCompare = 13
	msoSyncErrorCouldNotResolve = 14
	msoSyncErrorNoNetwork = 15
	msoSyncErrorUnknown = 16
End Enum

Enum MsoSyncStatusType
	msoSyncStatusNoSharedWorkspace = 0
	msoSyncStatusNotRoaming = 0
	msoSyncStatusLatest = 1
	msoSyncStatusNewerAvailable = 2
	msoSyncStatusLocalChanges = 3
	msoSyncStatusConflict = 4
	msoSyncStatusSuspended = 5
	msoSyncStatusError = 6
End Enum

Class Sync
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Status() As MsoSyncStatusType
	Attribute Status.VB_UserMemId = 0
	Property Get WorkspaceLastChangedBy() As String
	Property Get LastSyncTime() As Variant
	Property Get ErrorType() As MsoSyncErrorType
	Sub GetUpdate()
	Sub PutUpdate()
	Sub OpenVersion(ByVal SyncVersionType As MsoSyncVersionType)
	Sub ResolveConflict(ByVal SyncConflictResolution As MsoSyncConflictResolutionType)
	Sub Unsuspend()
	Property Get Parent() As Object
End Class

Class DocumentLibraryVersion
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Modified() As Variant
	Attribute Modified.VB_UserMemId = 0
	Property Get Index() As Long
	Property Get Parent() As Object
	Property Get ModifiedBy() As String
	Property Get Comments() As String
	Sub Delete()
	Function Open() As Object
	Function Restore() As Object
End Class

Class DocumentLibraryVersions
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal lIndex As Long) As DocumentLibraryVersion
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get Parent() As Object
	Property Get IsVersioningEnabled() As Boolean
	Property Get [_NewEnum]() As Any
End Class

Enum MsoPermission
	msoPermissionView = 1
	msoPermissionRead = 1
	msoPermissionEdit = 2
	msoPermissionSave = 4
	msoPermissionExtract = 8
	msoPermissionChange = 15
	msoPermissionPrint = 16
	msoPermissionObjModel = 32
	msoPermissionFullControl = 64
	msoPermissionAllCommon = 127
End Enum

Class UserPermission
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get UserId() As String
	Attribute UserId.VB_UserMemId = 0
	Property Get Permission() As Long
	Property Let Permission(ByVal RHS As Long)
	Property Get ExpirationDate() As Variant
	Property Let ExpirationDate(ByVal RHS As Variant)
	Property Get Parent() As Object
	Sub Remove()
End Class

Class Permission
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Variant) As UserPermission
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get EnableTrustedBrowser() As Boolean
	Property Let EnableTrustedBrowser(ByVal RHS As Boolean)
	Function Add(ByVal UserId As String, Optional ByVal Permission As Variant, Optional ByVal ExpirationDate As Variant) As UserPermission
	Sub ApplyPolicy(ByVal FileName As String)
	Property Get Parent() As Object
	Sub RemoveAll()
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get RequestPermissionURL() As String
	Property Let RequestPermissionURL(ByVal RHS As String)
	Property Get PolicyName() As String
	Property Get PolicyDescription() As String
	Property Get StoreLicenses() As Boolean
	Property Let StoreLicenses(ByVal RHS As Boolean)
	Property Get DocumentAuthor() As String
	Property Let DocumentAuthor(ByVal RHS As String)
	Property Get PermissionFromPolicy() As Boolean
	Property Get [_NewEnum]() As Any
	Property Get DoubleKeyEncryptionUrl() As String
	Property Let DoubleKeyEncryptionUrl(ByVal RHS As String)
	Property Get SensitivityLabelId() As String
	Property Let SensitivityLabelId(ByVal RHS As String)
End Class

Class MsoDebugOptions_UTRunResult
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Passed() As Boolean
	Attribute Passed.VB_UserMemId = 0
	Property Get ErrorString() As String
End Class

Class MsoDebugOptions_UT
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get CollectionName() As String
	Function Run() As MsoDebugOptions_UTRunResult
End Class

Class MsoDebugOptions_UTs
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As MsoDebugOptions_UT
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function GetUnitTestsInCollection(ByVal bstrCollectionName As String) As MsoDebugOptions_UTs
	Function GetUnitTest(ByVal bstrCollectionName As String, ByVal bstrUnitTestName As String) As MsoDebugOptions_UT
	Function GetMatchingUnitTestsInCollection(ByVal bstrCollectionName As String, ByVal bstrUnitTestNameFilter As String) As MsoDebugOptions_UTs
End Class

Class MsoDebugOptions_UTManager
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get UnitTests() As MsoDebugOptions_UTs
	Attribute UnitTests.VB_UserMemId = 0
	Sub NotifyStartOfTestSuiteRun()
	Sub NotifyEndOfTestSuiteRun()
	Property Get ReportErrors() As Boolean
	Property Let ReportErrors(ByVal RHS As Boolean)
End Class

Enum MsoMetaPropertyType
	msoMetaPropertyTypeUnknown = 0
	msoMetaPropertyTypeBoolean = 1
	msoMetaPropertyTypeChoice = 2
	msoMetaPropertyTypeCalculated = 3
	msoMetaPropertyTypeComputed = 4
	msoMetaPropertyTypeCurrency = 5
	msoMetaPropertyTypeDateTime = 6
	msoMetaPropertyTypeFillInChoice = 7
	msoMetaPropertyTypeGuid = 8
	msoMetaPropertyTypeInteger = 9
	msoMetaPropertyTypeLookup = 10
	msoMetaPropertyTypeMultiChoiceLookup = 11
	msoMetaPropertyTypeMultiChoice = 12
	msoMetaPropertyTypeMultiChoiceFillIn = 13
	msoMetaPropertyTypeNote = 14
	msoMetaPropertyTypeNumber = 15
	msoMetaPropertyTypeText = 16
	msoMetaPropertyTypeUrl = 17
	msoMetaPropertyTypeUser = 18
	msoMetaPropertyTypeUserMulti = 19
	msoMetaPropertyTypeBusinessData = 20
	msoMetaPropertyTypeBusinessDataSecondary = 21
	msoMetaPropertyTypeMax = 22
End Enum

Class MetaProperty
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
	Attribute Value.VB_UserMemId = 0
	Property Get Name() As String
	Property Get Id() As String
	Property Get IsReadOnly() As Boolean
	Property Get IsRequired() As Boolean
	Property Get Type() As MsoMetaPropertyType
	Function Validate() As String
	Property Get ValidationError() As String
	Attribute ValidationError.VB_MemberFlags = "40"
	Property Get Parent() As Object
End Class

Class MetaProperties
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Variant) As MetaProperty
	Attribute Item.VB_UserMemId = 0
	Function GetItemByInternalName(ByVal InternalName As String) As MetaProperty
	Property Get Count() As Long
	Function Validate() As String
	Property Get ValidationError() As String
	Attribute ValidationError.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Property Get SchemaXml() As String
	Property Get [_NewEnum]() As Any
End Class

Enum MsoSignatureSubset
	msoSignatureSubsetSignaturesAllSigs = 0
	msoSignatureSubsetSignaturesNonVisible = 1
	msoSignatureSubsetSignatureLines = 2
	msoSignatureSubsetSignatureLinesSigned = 3
	msoSignatureSubsetSignatureLinesUnsigned = 4
	msoSignatureSubsetAll = 5
End Enum

Class PolicyItem
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Id() As String
	Attribute Id.VB_UserMemId = 0
	Property Get Name() As String
	Property Get Description() As String
	Property Get Data() As String
	Property Get Parent() As Object
End Class

Class ServerPolicy
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Variant) As PolicyItem
	Attribute Item.VB_UserMemId = 0
	Property Get Id() As String
	Property Get Name() As String
	Property Get Description() As String
	Property Get Statement() As String
	Property Get Count() As Long
	Property Get BlockPreview() As Boolean
	Property Get Parent() As Object
End Class

Enum MsoDocInspectorStatus
	msoDocInspectorStatusDocOk = 0
	msoDocInspectorStatusIssueFound = 1
	msoDocInspectorStatusError = 2
End Enum

Class DocumentInspector
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Description() As String
	Sub Inspect(ByRef Status As MsoDocInspectorStatus, ByRef Results As String)
	Sub Fix(ByRef Status As MsoDocInspectorStatus, ByRef Results As String)
	Property Get Parent() As Object
End Class

Class DocumentInspectors
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Item(ByVal Index As Long) As DocumentInspector
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get Parent() As Object
End Class

Class WorkflowTask
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Id() As String
	Property Get ListID() As String
	Property Get WorkflowID() As String
	Property Get Name() As String
	Property Get Description() As String
	Property Get AssignedTo() As String
	Property Get CreatedBy() As String
	Property Get DueDate() As Date
	Property Get CreatedDate() As Date
	Function Show() As Long
End Class

Class WorkflowTasks
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As WorkflowTask
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class WorkflowTemplate
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Id() As String
	Property Get Name() As String
	Property Get Description() As String
	Property Get DocumentLibraryName() As String
	Property Get DocumentLibraryURL() As String
	Function Show() As Long
End Class

Class WorkflowTemplates
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As WorkflowTemplate
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class IDocumentInspector
End Class

Enum SignatureDetail
	sigdetLocalSigningTime = 0
	sigdetApplicationName = 1
	sigdetApplicationVersion = 2
	sigdetOfficeVersion = 3
	sigdetWindowsVersion = 4
	sigdetNumberOfMonitors = 5
	sigdetHorizResolution = 6
	sigdetVertResolution = 7
	sigdetColorDepth = 8
	sigdetSignedData = 9
	sigdetDocPreviewImg = 10
	sigdetIPFormHash = 11
	sigdetIPCurrentView = 12
	sigdetSignatureType = 13
	sigdetHashAlgorithm = 14
	sigdetShouldShowViewWarning = 15
	sigdetDelSuggSigner = 16
	sigdetDelSuggSignerSet = 17
	sigdetDelSuggSignerLine2 = 18
	sigdetDelSuggSignerLine2Set = 19
	sigdetDelSuggSignerEmail = 20
	sigdetDelSuggSignerEmailSet = 21
End Enum

Enum CertificateDetail
	certdetAvailable = 0
	certdetSubject = 1
	certdetIssuer = 2
	certdetExpirationDate = 3
	certdetThumbprint = 4
End Enum

Enum ContentVerificationResults
	contverresError = 0
	contverresVerifying = 1
	contverresUnverified = 2
	contverresValid = 3
	contverresModified = 4
End Enum

Enum CertificateVerificationResults
	certverresError = 0
	certverresVerifying = 1
	certverresUnverified = 2
	certverresValid = 3
	certverresInvalid = 4
	certverresExpired = 5
	certverresRevoked = 6
	certverresUntrusted = 7
End Enum

Enum SignatureLineImage
	siglnimgSoftwareRequired = 0
	siglnimgUnsigned = 1
	siglnimgSignedValid = 2
	siglnimgSignedInvalid = 3
	siglnimgSigned = 4
End Enum

Enum SignatureProviderDetail
	sigprovdetUrl = 0
	sigprovdetHashAlgorithm = 1
	sigprovdetUIOnly = 2
	sigprovdetUseOfficeUI = 3
	sigprovdetUseOfficeStampUI = 4
End Enum

Enum SignatureType
	sigtypeUnknown = 0
	sigtypeNonVisible = 1
	sigtypeSignatureLine = 2
	sigtypeMax = 3
End Enum

Class SignatureSetup
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get ReadOnly() As Boolean
	Property Get Id() As String
	Property Get SignatureProvider() As String
	Property Get SuggestedSigner() As String
	Property Let SuggestedSigner(ByVal RHS As String)
	Property Get SuggestedSignerLine2() As String
	Property Let SuggestedSignerLine2(ByVal RHS As String)
	Property Get SuggestedSignerEmail() As String
	Property Let SuggestedSignerEmail(ByVal RHS As String)
	Property Get SigningInstructions() As String
	Property Let SigningInstructions(ByVal RHS As String)
	Property Get AllowComments() As Boolean
	Property Let AllowComments(ByVal RHS As Boolean)
	Property Get ShowSignDate() As Boolean
	Property Let ShowSignDate(ByVal RHS As Boolean)
	Property Get AdditionalXml() As String
	Property Let AdditionalXml(ByVal RHS As String)
End Class

Class SignatureInfo
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get ReadOnly() As Boolean
	Property Get SignatureProvider() As String
	Property Get SignatureText() As String
	Property Let SignatureText(ByVal RHS As String)
	Property Get SignatureImage() As stdole.IPictureDisp
	Property Let SignatureImage(ByVal RHS As stdole.IPictureDisp)
	Property Get SignatureComment() As String
	Property Let SignatureComment(ByVal RHS As String)
	Function GetSignatureDetail(ByVal sigdet As SignatureDetail) As Variant
	Function GetCertificateDetail(ByVal certdet As CertificateDetail) As Variant
	Property Get ContentVerificationResults() As ContentVerificationResults
	Property Get CertificateVerificationResults() As CertificateVerificationResults
	Property Get IsValid() As Boolean
	Property Get IsCertificateExpired() As Boolean
	Property Get IsCertificateRevoked() As Boolean
	Property Get IsCertificateUntrusted() As Boolean
	Sub ShowSignatureCertificate(ByVal ParentWindow As Any)
	Sub SelectSignatureCertificate(ByVal ParentWindow As Any)
	Sub SelectCertificateDetailByThumbprint(ByVal bstrThumbprint As String)
End Class

Class SignatureProvider
	Function GenerateSignatureLineImage(ByVal siglnimg As SignatureLineImage, ByVal psigsetup As SignatureSetup, ByVal psiginfo As SignatureInfo, ByVal XmlDsigStream As Any) As stdole.IPictureDisp
	Sub ShowSignatureSetup(ByVal ParentWindow As Any, ByVal psigsetup As SignatureSetup)
	Sub ShowSigningCeremony(ByVal ParentWindow As Any, ByVal psigsetup As SignatureSetup, ByVal psiginfo As SignatureInfo)
	Sub SignXmlDsig(ByVal QueryContinue As Any, ByVal psigsetup As SignatureSetup, ByVal psiginfo As SignatureInfo, ByVal XmlDsigStream As Any)
	Sub NotifySignatureAdded(ByVal ParentWindow As Any, ByVal psigsetup As SignatureSetup, ByVal psiginfo As SignatureInfo)
	Sub VerifyXmlDsig(ByVal QueryContinue As Any, ByVal psigsetup As SignatureSetup, ByVal psiginfo As SignatureInfo, ByVal XmlDsigStream As Any, ByRef pcontverres As ContentVerificationResults, ByRef pcertverres As CertificateVerificationResults)
	Sub ShowSignatureDetails(ByVal ParentWindow As Any, ByVal psigsetup As SignatureSetup, ByVal psiginfo As SignatureInfo, ByVal XmlDsigStream As Any, ByRef pcontverres As ContentVerificationResults, ByRef pcertverres As CertificateVerificationResults)
	Function GetProviderDetail(ByVal sigprovdet As SignatureProviderDetail) As Variant
	Function HashStream(ByVal QueryContinue As Any, ByVal Stream As Any) As Byte()
End Class

Enum MsoCustomXMLNodeType
	msoCustomXMLNodeElement = 1
	msoCustomXMLNodeAttribute = 2
	msoCustomXMLNodeText = 3
	msoCustomXMLNodeCData = 4
	msoCustomXMLNodeProcessingInstruction = 7
	msoCustomXMLNodeComment = 8
	msoCustomXMLNodeDocument = 9
End Enum

Enum MsoCustomXMLValidationErrorType
	msoCustomXMLValidationErrorSchemaGenerated = 0
	msoCustomXMLValidationErrorAutomaticallyCleared = 1
	msoCustomXMLValidationErrorManual = 2
End Enum

Class CustomXMLPrefixMapping
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Prefix() As String
	Property Get NamespaceURI() As String
End Class

Class CustomXMLPrefixMappings
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As CustomXMLPrefixMapping
	Attribute Item.VB_UserMemId = 0
	Sub AddNamespace(ByVal Prefix As String, ByVal NamespaceURI As String)
	Function LookupNamespace(ByVal Prefix As String) As String
	Function LookupPrefix(ByVal NamespaceURI As String) As String
	Property Get [_NewEnum]() As Any
End Class

Class CustomXMLSchema
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Location() As String
	Property Get NamespaceURI() As String
	Sub Delete()
	Sub Reload()
End Class

Alias [_CustomXMLSchemaCollection] As CustomXMLSchemaCollection

Class CustomXMLSchemaCollection
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As CustomXMLSchema
	Attribute Item.VB_UserMemId = 0
	Property Get NamespaceURI(ByVal Index As Long) As String
	Function Add(Optional ByVal NamespaceURI As String, Optional ByVal Alias As String, Optional ByVal FileName As String, Optional ByVal InstallForAllUsers As Boolean) As CustomXMLSchema
	Sub AddCollection(ByVal SchemaCollection As CustomXMLSchemaCollection)
	Function Validate() As Boolean
	Property Get [_NewEnum]() As Any
End Class

Class CustomXMLNodes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As CustomXMLNode
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class CustomXMLNode
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Attributes() As CustomXMLNodes
	Property Get BaseName() As String
	Property Get ChildNodes() As CustomXMLNodes
	Property Get FirstChild() As CustomXMLNode
	Property Get LastChild() As CustomXMLNode
	Property Get NamespaceURI() As String
	Property Get NextSibling() As CustomXMLNode
	Property Get NodeType() As MsoCustomXMLNodeType
	Property Get NodeValue() As String
	Property Let NodeValue(ByVal RHS As String)
	Property Get OwnerDocument() As Object
	Property Get OwnerPart() As CustomXMLPart
	Property Get PreviousSibling() As CustomXMLNode
	Property Get ParentNode() As CustomXMLNode
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get XPath() As String
	Property Get XML() As String
	Sub AppendChildNode(Optional ByVal Name As String, Optional ByVal NamespaceURI As String, Optional ByVal NodeType As MsoCustomXMLNodeType, Optional ByVal NodeValue As String)
	Sub AppendChildSubtree(ByVal XML As String)
	Sub Delete()
	Function HasChildNodes() As Boolean
	Sub InsertNodeBefore(Optional ByVal Name As String, Optional ByVal NamespaceURI As String, Optional ByVal NodeType As MsoCustomXMLNodeType, Optional ByVal NodeValue As String, Optional ByVal NextSibling As CustomXMLNode)
	Sub InsertSubtreeBefore(ByVal XML As String, Optional ByVal NextSibling As CustomXMLNode)
	Sub RemoveChild(ByVal Child As CustomXMLNode)
	Sub ReplaceChildNode(ByVal OldNode As CustomXMLNode, Optional ByVal Name As String, Optional ByVal NamespaceURI As String, Optional ByVal NodeType As MsoCustomXMLNodeType, Optional ByVal NodeValue As String)
	Sub ReplaceChildSubtree(ByVal XML As String, ByVal OldNode As CustomXMLNode)
	Function SelectNodes(ByVal XPath As String) As CustomXMLNodes
	Function SelectSingleNode(ByVal XPath As String) As CustomXMLNode
End Class

Class CustomXMLValidationError
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Node() As CustomXMLNode
	Property Get Text() As String
	Property Get Type() As MsoCustomXMLValidationErrorType
	Sub Delete()
	Property Get ErrorCode() As Long
End Class

Class CustomXMLValidationErrors
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As CustomXMLValidationError
	Attribute Item.VB_UserMemId = 0
	Sub Add(ByVal Node As CustomXMLNode, ByVal ErrorName As String, Optional ByVal ErrorText As String, Optional ByVal ClearedOnUpdate As Boolean)
	Property Get [_NewEnum]() As Any
End Class

Alias [_CustomXMLPart] As CustomXMLPart

Class ICustomXMLPartEvents
End Class

Class [_CustomXMLPartEvents]
	Sub NodeAfterInsert(ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
	Sub NodeAfterDelete(ByVal OldNode As CustomXMLNode, ByVal OldParentNode As CustomXMLNode, ByVal OldNextSibling As CustomXMLNode, ByVal InUndoRedo As Boolean)
	Sub NodeAfterReplace(ByVal OldNode As CustomXMLNode, ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
End Class

Class CustomXMLPart
	Attribute Lib_Closed = True
	Event NodeAfterInsert(ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
	Event NodeAfterDelete(ByVal OldNode As CustomXMLNode, ByVal OldParentNode As CustomXMLNode, ByVal OldNextSibling As CustomXMLNode, ByVal InUndoRedo As Boolean)
	Event NodeAfterReplace(ByVal OldNode As CustomXMLNode, ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get DocumentElement() As CustomXMLNode
	Property Get Id() As String
	Property Get NamespaceURI() As String
	Property Get SchemaCollection() As CustomXMLSchemaCollection
	Property Let SchemaCollection(ByVal RHS As CustomXMLSchemaCollection)
	Property Get NamespaceManager() As CustomXMLPrefixMappings
	Property Get XML() As String
	Sub AddNode(ByVal Parent As CustomXMLNode, Optional ByVal Name As String, Optional ByVal NamespaceURI As String, Optional ByVal NextSibling As CustomXMLNode, Optional ByVal NodeType As MsoCustomXMLNodeType, Optional ByVal NodeValue As String)
	Sub Delete()
	Function Load(ByVal FilePath As String) As Boolean
	Function LoadXML(ByVal XML As String) As Boolean
	Function SelectNodes(ByVal XPath As String) As CustomXMLNodes
	Function SelectSingleNode(ByVal XPath As String) As CustomXMLNode
	Property Get Errors() As CustomXMLValidationErrors
	Property Get BuiltIn() As Boolean
End Class

Alias [_CustomXMLParts] As CustomXMLParts

Class ICustomXMLPartsEvents
End Class

Class [_CustomXMLPartsEvents]
	Sub PartAfterAdd(ByVal NewPart As CustomXMLPart)
	Sub PartBeforeDelete(ByVal OldPart As CustomXMLPart)
	Sub PartAfterLoad(ByVal Part As CustomXMLPart)
End Class

Class CustomXMLParts
	Attribute Lib_Closed = True
	Event PartAfterAdd(ByVal NewPart As CustomXMLPart)
	Event PartBeforeDelete(ByVal OldPart As CustomXMLPart)
	Event PartAfterLoad(ByVal Part As CustomXMLPart)
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Variant) As CustomXMLPart
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal XML As String, Optional ByVal SchemaCollection As Variant) As CustomXMLPart
	Function SelectByID(ByVal Id As String) As CustomXMLPart
	Function SelectByNamespace(ByVal NamespaceURI As String) As CustomXMLParts
	Property Get [_NewEnum]() As Any
End Class

Enum MsoTextureAlignment
	msoTextureAlignmentMixed = -2
	msoTextureTopLeft = 0
	msoTextureTop = 1
	msoTextureTopRight = 2
	msoTextureLeft = 3
	msoTextureCenter = 4
	msoTextureRight = 5
	msoTextureBottomLeft = 6
	msoTextureBottom = 7
	msoTextureBottomRight = 8
End Enum

Class GradientStop
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Color() As ColorFormat
	Property Get Position() As Single
	Property Let Position(ByVal RHS As Single)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
End Class

Class GradientStops
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As GradientStop
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Sub Delete(Optional ByVal Index As Long)
	Sub Insert(ByVal RGB As MsoRGBType, ByVal Position As Single, Optional ByVal Transparency As Single, Optional ByVal Index As Long)
	Sub Insert2(ByVal RGB As MsoRGBType, ByVal Position As Single, Optional ByVal Transparency As Single, Optional ByVal Index As Long, Optional ByVal Brightness As Single)
End Class

Enum MsoSoftEdgeType
	msoSoftEdgeTypeMixed = -2
	msoSoftEdgeTypeNone = 0
	msoSoftEdgeType1 = 1
	msoSoftEdgeType2 = 2
	msoSoftEdgeType3 = 3
	msoSoftEdgeType4 = 4
	msoSoftEdgeType5 = 5
	msoSoftEdgeType6 = 6
End Enum

Enum MsoReflectionType
	msoReflectionTypeMixed = -2
	msoReflectionTypeNone = 0
	msoReflectionType1 = 1
	msoReflectionType2 = 2
	msoReflectionType3 = 3
	msoReflectionType4 = 4
	msoReflectionType5 = 5
	msoReflectionType6 = 6
	msoReflectionType7 = 7
	msoReflectionType8 = 8
	msoReflectionType9 = 9
End Enum

Class SoftEdgeFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Type() As MsoSoftEdgeType
	Property Let Type(ByVal RHS As MsoSoftEdgeType)
	Property Get Radius() As Single
	Property Let Radius(ByVal RHS As Single)
End Class

Class GlowFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Radius() As Single
	Property Let Radius(ByVal RHS As Single)
	Property Get Color() As ColorFormat
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
End Class

Class ReflectionFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Type() As MsoReflectionType
	Property Let Type(ByVal RHS As MsoReflectionType)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get Offset() As Single
	Property Let Offset(ByVal RHS As Single)
	Property Get Blur() As Single
	Property Let Blur(ByVal RHS As Single)
End Class

Class ParagraphFormat2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Alignment() As MsoParagraphAlignment
	Property Let Alignment(ByVal RHS As MsoParagraphAlignment)
	Property Get BaselineAlignment() As MsoBaselineAlignment
	Property Let BaselineAlignment(ByVal RHS As MsoBaselineAlignment)
	Property Get Bullet() As BulletFormat2
	Property Get FarEastLineBreakLevel() As MsoTriState
	Property Let FarEastLineBreakLevel(ByVal RHS As MsoTriState)
	Property Get FirstLineIndent() As Single
	Property Let FirstLineIndent(ByVal RHS As Single)
	Property Get HangingPunctuation() As MsoTriState
	Property Let HangingPunctuation(ByVal RHS As MsoTriState)
	Property Get IndentLevel() As Long
	Property Let IndentLevel(ByVal RHS As Long)
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get LineRuleAfter() As MsoTriState
	Property Let LineRuleAfter(ByVal RHS As MsoTriState)
	Property Get LineRuleBefore() As MsoTriState
	Property Let LineRuleBefore(ByVal RHS As MsoTriState)
	Property Get LineRuleWithin() As MsoTriState
	Property Let LineRuleWithin(ByVal RHS As MsoTriState)
	Property Get RightIndent() As Single
	Property Let RightIndent(ByVal RHS As Single)
	Property Get SpaceAfter() As Single
	Property Let SpaceAfter(ByVal RHS As Single)
	Property Get SpaceBefore() As Single
	Property Let SpaceBefore(ByVal RHS As Single)
	Property Get SpaceWithin() As Single
	Property Let SpaceWithin(ByVal RHS As Single)
	Property Get TabStops() As TabStops2
	Property Get TextDirection() As MsoTextDirection
	Property Let TextDirection(ByVal RHS As MsoTextDirection)
	Property Get WordWrap() As MsoTriState
	Property Let WordWrap(ByVal RHS As MsoTriState)
End Class

Class Font2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Bold() As MsoTriState
	Property Let Bold(ByVal RHS As MsoTriState)
	Property Get Italic() As MsoTriState
	Property Let Italic(ByVal RHS As MsoTriState)
	Property Get Strike() As MsoTextStrike
	Property Let Strike(ByVal RHS As MsoTextStrike)
	Property Get Caps() As MsoTextCaps
	Property Let Caps(ByVal RHS As MsoTextCaps)
	Property Get AutorotateNumbers() As MsoTriState
	Property Let AutorotateNumbers(ByVal RHS As MsoTriState)
	Property Get BaselineOffset() As Single
	Property Let BaselineOffset(ByVal RHS As Single)
	Property Get Kerning() As Single
	Property Let Kerning(ByVal RHS As Single)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get Spacing() As Single
	Property Let Spacing(ByVal RHS As Single)
	Property Get UnderlineStyle() As MsoTextUnderlineType
	Property Let UnderlineStyle(ByVal RHS As MsoTextUnderlineType)
	Property Get Allcaps() As MsoTriState
	Property Let Allcaps(ByVal RHS As MsoTriState)
	Property Get DoubleStrikeThrough() As MsoTriState
	Property Let DoubleStrikeThrough(ByVal RHS As MsoTriState)
	Property Get Equalize() As MsoTriState
	Property Let Equalize(ByVal RHS As MsoTriState)
	Property Get Fill() As FillFormat
	Property Get Glow() As GlowFormat
	Property Get Reflection() As ReflectionFormat
	Property Get Line() As LineFormat
	Property Get Shadow() As ShadowFormat
	Property Get Highlight() As ColorFormat
	Property Get UnderlineColor() As ColorFormat
	Property Get Smallcaps() As MsoTriState
	Property Let Smallcaps(ByVal RHS As MsoTriState)
	Property Get SoftEdgeFormat() As MsoSoftEdgeType
	Property Let SoftEdgeFormat(ByVal RHS As MsoSoftEdgeType)
	Property Get StrikeThrough() As MsoTriState
	Property Let StrikeThrough(ByVal RHS As MsoTriState)
	Property Get Subscript() As MsoTriState
	Property Let Subscript(ByVal RHS As MsoTriState)
	Property Get Superscript() As MsoTriState
	Property Let Superscript(ByVal RHS As MsoTriState)
	Property Get WordArtformat() As MsoPresetTextEffect
	Property Let WordArtformat(ByVal RHS As MsoPresetTextEffect)
	Property Get Embeddable() As MsoTriState
	Property Get Embedded() As MsoTriState
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get NameAscii() As String
	Property Let NameAscii(ByVal RHS As String)
	Property Get NameComplexScript() As String
	Property Let NameComplexScript(ByVal RHS As String)
	Property Get NameFarEast() As String
	Property Let NameFarEast(ByVal RHS As String)
	Property Get NameOther() As String
	Property Let NameOther(ByVal RHS As String)
End Class

Class TextColumn2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Number() As Long
	Property Let Number(ByVal RHS As Long)
	Property Get Spacing() As Single
	Property Let Spacing(ByVal RHS As Single)
	Property Get TextDirection() As MsoTextDirection
	Property Let TextDirection(ByVal RHS As MsoTextDirection)
End Class

Class TextRange2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Attribute Text.VB_UserMemId = 0
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As TextRange2
	Property Get [_NewEnum]() As Any
	Property Get Parent() As Object
	Property Get Paragraphs(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange2
	Property Get Sentences(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange2
	Property Get Words(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange2
	Property Get Characters(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange2
	Property Get Lines(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange2
	Property Get Runs(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange2
	Property Get ParagraphFormat() As ParagraphFormat2
	Property Get Font() As Font2
	Property Get Length() As Long
	Property Get Start() As Long
	Property Get BoundLeft() As Single
	Property Get BoundTop() As Single
	Property Get BoundWidth() As Single
	Property Get BoundHeight() As Single
	Function TrimText() As TextRange2
	Function InsertAfter(Optional ByVal NewText As String) As TextRange2
	Function InsertBefore(Optional ByVal NewText As String) As TextRange2
	Function InsertSymbol(ByVal FontName As String, ByVal CharNumber As Long, Optional ByVal Unicode As MsoTriState) As TextRange2
	Sub Select()
	Sub Cut()
	Sub Copy()
	Sub Delete()
	Function Paste() As TextRange2
	Function PasteSpecial(ByVal Format As MsoClipboardFormat) As TextRange2
	Sub ChangeCase(ByVal Type As MsoTextChangeCase)
	Sub AddPeriods()
	Sub RemovePeriods()
	Function Find(ByVal FindWhat As String, Optional ByVal After As Long, Optional ByVal MatchCase As MsoTriState, Optional ByVal WholeWords As MsoTriState) As TextRange2
	Function Replace(ByVal FindWhat As String, ByVal ReplaceWhat As String, Optional ByVal After As Long, Optional ByVal MatchCase As MsoTriState, Optional ByVal WholeWords As MsoTriState) As TextRange2
	Sub RotatedBounds(ByRef X1 As Single, ByRef Y1 As Single, ByRef X2 As Single, ByRef Y2 As Single, ByRef X3 As Single, ByRef Y3 As Single, ByRef x4 As Single, ByRef y4 As Single)
	Property Get LanguageID() As MsoLanguageID
	Property Let LanguageID(ByVal RHS As MsoLanguageID)
	Sub RtlRun()
	Sub LtrRun()
	Property Get MathZones(Optional ByVal Start As Long, Optional ByVal Length As Long) As TextRange2
	Function InsertChartField(ByVal ChartFieldType As MsoChartFieldType, Optional ByVal Formula As String, Optional ByVal Position As Long) As TextRange2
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
	Property Get Orientation() As MsoTextOrientation
	Property Let Orientation(ByVal RHS As MsoTextOrientation)
	Property Get HorizontalAnchor() As MsoHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As MsoHorizontalAnchor)
	Property Get VerticalAnchor() As MsoVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As MsoVerticalAnchor)
	Property Get PathFormat() As MsoPathFormat
	Property Let PathFormat(ByVal RHS As MsoPathFormat)
	Property Get WarpFormat() As MsoWarpFormat
	Property Let WarpFormat(ByVal RHS As MsoWarpFormat)
	Property Get WordArtformat() As MsoPresetTextEffect
	Property Let WordArtformat(ByVal RHS As MsoPresetTextEffect)
	Property Get WordWrap() As MsoTriState
	Property Let WordWrap(ByVal RHS As MsoTriState)
	Property Get AutoSize() As MsoAutoSize
	Property Let AutoSize(ByVal RHS As MsoAutoSize)
	Property Get ThreeD() As ThreeDFormat
	Property Get HasText() As MsoTriState
	Property Get TextRange() As TextRange2
	Property Get Column() As TextColumn2
	Property Get Ruler() As Ruler2
	Sub DeleteText()
	Property Get NoTextRotation() As MsoTriState
	Property Let NoTextRotation(ByVal RHS As MsoTriState)
End Class

Enum MsoPresetCamera
	msoPresetCameraMixed = -2
	msoCameraLegacyObliqueTopLeft = 1
	msoCameraLegacyObliqueTop = 2
	msoCameraLegacyObliqueTopRight = 3
	msoCameraLegacyObliqueLeft = 4
	msoCameraLegacyObliqueFront = 5
	msoCameraLegacyObliqueRight = 6
	msoCameraLegacyObliqueBottomLeft = 7
	msoCameraLegacyObliqueBottom = 8
	msoCameraLegacyObliqueBottomRight = 9
	msoCameraLegacyPerspectiveTopLeft = 10
	msoCameraLegacyPerspectiveTop = 11
	msoCameraLegacyPerspectiveTopRight = 12
	msoCameraLegacyPerspectiveLeft = 13
	msoCameraLegacyPerspectiveFront = 14
	msoCameraLegacyPerspectiveRight = 15
	msoCameraLegacyPerspectiveBottomLeft = 16
	msoCameraLegacyPerspectiveBottom = 17
	msoCameraLegacyPerspectiveBottomRight = 18
	msoCameraOrthographicFront = 19
	msoCameraIsometricTopUp = 20
	msoCameraIsometricTopDown = 21
	msoCameraIsometricBottomUp = 22
	msoCameraIsometricBottomDown = 23
	msoCameraIsometricLeftUp = 24
	msoCameraIsometricLeftDown = 25
	msoCameraIsometricRightUp = 26
	msoCameraIsometricRightDown = 27
	msoCameraIsometricOffAxis1Left = 28
	msoCameraIsometricOffAxis1Right = 29
	msoCameraIsometricOffAxis1Top = 30
	msoCameraIsometricOffAxis2Left = 31
	msoCameraIsometricOffAxis2Right = 32
	msoCameraIsometricOffAxis2Top = 33
	msoCameraIsometricOffAxis3Left = 34
	msoCameraIsometricOffAxis3Right = 35
	msoCameraIsometricOffAxis3Bottom = 36
	msoCameraIsometricOffAxis4Left = 37
	msoCameraIsometricOffAxis4Right = 38
	msoCameraIsometricOffAxis4Bottom = 39
	msoCameraObliqueTopLeft = 40
	msoCameraObliqueTop = 41
	msoCameraObliqueTopRight = 42
	msoCameraObliqueLeft = 43
	msoCameraObliqueRight = 44
	msoCameraObliqueBottomLeft = 45
	msoCameraObliqueBottom = 46
	msoCameraObliqueBottomRight = 47
	msoCameraPerspectiveFront = 48
	msoCameraPerspectiveLeft = 49
	msoCameraPerspectiveRight = 50
	msoCameraPerspectiveAbove = 51
	msoCameraPerspectiveBelow = 52
	msoCameraPerspectiveAboveLeftFacing = 53
	msoCameraPerspectiveAboveRightFacing = 54
	msoCameraPerspectiveContrastingLeftFacing = 55
	msoCameraPerspectiveContrastingRightFacing = 56
	msoCameraPerspectiveHeroicLeftFacing = 57
	msoCameraPerspectiveHeroicRightFacing = 58
	msoCameraPerspectiveHeroicExtremeLeftFacing = 59
	msoCameraPerspectiveHeroicExtremeRightFacing = 60
	msoCameraPerspectiveRelaxed = 61
	msoCameraPerspectiveRelaxedModerately = 62
End Enum

Enum MsoBevelType
	msoBevelTypeMixed = -2
	msoBevelNone = 1
	msoBevelRelaxedInset = 2
	msoBevelCircle = 3
	msoBevelSlope = 4
	msoBevelCross = 5
	msoBevelAngle = 6
	msoBevelSoftRound = 7
	msoBevelConvex = 8
	msoBevelCoolSlant = 9
	msoBevelDivot = 10
	msoBevelRiblet = 11
	msoBevelHardEdge = 12
	msoBevelArtDeco = 13
End Enum

Enum MsoLightRigType
	msoLightRigMixed = -2
	msoLightRigLegacyFlat1 = 1
	msoLightRigLegacyFlat2 = 2
	msoLightRigLegacyFlat3 = 3
	msoLightRigLegacyFlat4 = 4
	msoLightRigLegacyNormal1 = 5
	msoLightRigLegacyNormal2 = 6
	msoLightRigLegacyNormal3 = 7
	msoLightRigLegacyNormal4 = 8
	msoLightRigLegacyHarsh1 = 9
	msoLightRigLegacyHarsh2 = 10
	msoLightRigLegacyHarsh3 = 11
	msoLightRigLegacyHarsh4 = 12
	msoLightRigThreePoint = 13
	msoLightRigBalanced = 14
	msoLightRigSoft = 15
	msoLightRigHarsh = 16
	msoLightRigFlood = 17
	msoLightRigContrasting = 18
	msoLightRigMorning = 19
	msoLightRigSunrise = 20
	msoLightRigSunset = 21
	msoLightRigChilly = 22
	msoLightRigFreezing = 23
	msoLightRigFlat = 24
	msoLightRigTwoPoint = 25
	msoLightRigGlow = 26
	msoLightRigBrightRoom = 27
End Enum

Enum MsoParagraphAlignment
	msoAlignMixed = -2
	msoAlignLeft = 1
	msoAlignCenter = 2
	msoAlignRight = 3
	msoAlignJustify = 4
	msoAlignDistribute = 5
	msoAlignThaiDistribute = 6
	msoAlignJustifyLow = 7
End Enum

Enum MsoTextStrike
	msoStrikeMixed = -2
	msoNoStrike = 0
	msoSingleStrike = 1
	msoDoubleStrike = 2
End Enum

Enum MsoTextCaps
	msoCapsMixed = -2
	msoNoCaps = 0
	msoSmallCaps = 1
	msoAllCaps = 2
End Enum

Enum MsoTextUnderlineType
	msoUnderlineMixed = -2
	msoNoUnderline = 0
	msoUnderlineWords = 1
	msoUnderlineSingleLine = 2
	msoUnderlineDoubleLine = 3
	msoUnderlineHeavyLine = 4
	msoUnderlineDottedLine = 5
	msoUnderlineDottedHeavyLine = 6
	msoUnderlineDashLine = 7
	msoUnderlineDashHeavyLine = 8
	msoUnderlineDashLongLine = 9
	msoUnderlineDashLongHeavyLine = 10
	msoUnderlineDotDashLine = 11
	msoUnderlineDotDashHeavyLine = 12
	msoUnderlineDotDotDashLine = 13
	msoUnderlineDotDotDashHeavyLine = 14
	msoUnderlineWavyLine = 15
	msoUnderlineWavyHeavyLine = 16
	msoUnderlineWavyDoubleLine = 17
End Enum

Enum MsoTextTabAlign
	msoTabAlignMixed = -2
	msoTabAlignLeft = 0
	msoTabAlignCenter = 1
	msoTabAlignRight = 2
	msoTabAlignDecimal = 3
End Enum

Enum MsoTextCharWrap
	msoCharWrapMixed = -2
	msoNoCharWrap = 0
	msoStandardCharWrap = 1
	msoStrictCharWrap = 2
	msoCustomCharWrap = 3
End Enum

Enum MsoTextFontAlign
	msoFontAlignMixed = -2
	msoFontAlignAuto = 0
	msoFontAlignTop = 1
	msoFontAlignCenter = 2
	msoFontAlignBaseline = 3
	msoFontAlignBottom = 4
End Enum

Enum MsoAutoSize
	msoAutoSizeMixed = -2
	msoAutoSizeNone = 0
	msoAutoSizeShapeToFitText = 1
	msoAutoSizeTextToFitShape = 2
End Enum

Enum MsoPathFormat
	msoPathTypeMixed = -2
	msoPathTypeNone = 0
	msoPathType1 = 1
	msoPathType2 = 2
	msoPathType3 = 3
	msoPathType4 = 4
End Enum

Enum MsoWarpFormat
	msoWarpFormatMixed = -2
	msoWarpFormat1 = 0
	msoWarpFormat2 = 1
	msoWarpFormat3 = 2
	msoWarpFormat4 = 3
	msoWarpFormat5 = 4
	msoWarpFormat6 = 5
	msoWarpFormat7 = 6
	msoWarpFormat8 = 7
	msoWarpFormat9 = 8
	msoWarpFormat10 = 9
	msoWarpFormat11 = 10
	msoWarpFormat12 = 11
	msoWarpFormat13 = 12
	msoWarpFormat14 = 13
	msoWarpFormat15 = 14
	msoWarpFormat16 = 15
	msoWarpFormat17 = 16
	msoWarpFormat18 = 17
	msoWarpFormat19 = 18
	msoWarpFormat20 = 19
	msoWarpFormat21 = 20
	msoWarpFormat22 = 21
	msoWarpFormat23 = 22
	msoWarpFormat24 = 23
	msoWarpFormat25 = 24
	msoWarpFormat26 = 25
	msoWarpFormat27 = 26
	msoWarpFormat28 = 27
	msoWarpFormat29 = 28
	msoWarpFormat30 = 29
	msoWarpFormat31 = 30
	msoWarpFormat32 = 31
	msoWarpFormat33 = 32
	msoWarpFormat34 = 33
	msoWarpFormat35 = 34
	msoWarpFormat36 = 35
	msoWarpFormat37 = 36
End Enum

Enum MsoTextChangeCase
	msoCaseSentence = 1
	msoCaseLower = 2
	msoCaseUpper = 3
	msoCaseTitle = 4
	msoCaseToggle = 5
End Enum

Enum MsoDateTimeFormat
	msoDateTimeFormatMixed = -2
	msoDateTimeMdyy = 1
	msoDateTimeddddMMMMddyyyy = 2
	msoDateTimedMMMMyyyy = 3
	msoDateTimeMMMMdyyyy = 4
	msoDateTimedMMMyy = 5
	msoDateTimeMMMMyy = 6
	msoDateTimeMMyy = 7
	msoDateTimeMMddyyHmm = 8
	msoDateTimeMMddyyhmmAMPM = 9
	msoDateTimeHmm = 10
	msoDateTimeHmmss = 11
	msoDateTimehmmAMPM = 12
	msoDateTimehmmssAMPM = 13
	msoDateTimeFigureOut = 14
End Enum

Enum MsoThemeColorSchemeIndex
	msoThemeDark1 = 1
	msoThemeLight1 = 2
	msoThemeDark2 = 3
	msoThemeLight2 = 4
	msoThemeAccent1 = 5
	msoThemeAccent2 = 6
	msoThemeAccent3 = 7
	msoThemeAccent4 = 8
	msoThemeAccent5 = 9
	msoThemeAccent6 = 10
	msoThemeHyperlink = 11
	msoThemeFollowedHyperlink = 12
End Enum

Enum MsoThemeColorIndex
	msoThemeColorMixed = -2
	msoNotThemeColor = 0
	msoThemeColorDark1 = 1
	msoThemeColorLight1 = 2
	msoThemeColorDark2 = 3
	msoThemeColorLight2 = 4
	msoThemeColorAccent1 = 5
	msoThemeColorAccent2 = 6
	msoThemeColorAccent3 = 7
	msoThemeColorAccent4 = 8
	msoThemeColorAccent5 = 9
	msoThemeColorAccent6 = 10
	msoThemeColorHyperlink = 11
	msoThemeColorFollowedHyperlink = 12
	msoThemeColorText1 = 13
	msoThemeColorBackground1 = 14
	msoThemeColorText2 = 15
	msoThemeColorBackground2 = 16
End Enum

Enum MsoFontLanguageIndex
	msoThemeLatin = 1
	msoThemeComplexScript = 2
	msoThemeEastAsian = 3
End Enum

Enum MsoShapeStyleIndex
	msoShapeStyleMixed = -2
	msoShapeStyleNotAPreset = 0
	msoShapeStylePreset1 = 1
	msoShapeStylePreset2 = 2
	msoShapeStylePreset3 = 3
	msoShapeStylePreset4 = 4
	msoShapeStylePreset5 = 5
	msoShapeStylePreset6 = 6
	msoShapeStylePreset7 = 7
	msoShapeStylePreset8 = 8
	msoShapeStylePreset9 = 9
	msoShapeStylePreset10 = 10
	msoShapeStylePreset11 = 11
	msoShapeStylePreset12 = 12
	msoShapeStylePreset13 = 13
	msoShapeStylePreset14 = 14
	msoShapeStylePreset15 = 15
	msoShapeStylePreset16 = 16
	msoShapeStylePreset17 = 17
	msoShapeStylePreset18 = 18
	msoShapeStylePreset19 = 19
	msoShapeStylePreset20 = 20
	msoShapeStylePreset21 = 21
	msoShapeStylePreset22 = 22
	msoShapeStylePreset23 = 23
	msoShapeStylePreset24 = 24
	msoShapeStylePreset25 = 25
	msoShapeStylePreset26 = 26
	msoShapeStylePreset27 = 27
	msoShapeStylePreset28 = 28
	msoShapeStylePreset29 = 29
	msoShapeStylePreset30 = 30
	msoShapeStylePreset31 = 31
	msoShapeStylePreset32 = 32
	msoShapeStylePreset33 = 33
	msoShapeStylePreset34 = 34
	msoShapeStylePreset35 = 35
	msoShapeStylePreset36 = 36
	msoShapeStylePreset37 = 37
	msoShapeStylePreset38 = 38
	msoShapeStylePreset39 = 39
	msoShapeStylePreset40 = 40
	msoShapeStylePreset41 = 41
	msoShapeStylePreset42 = 42
	msoShapeStylePreset43 = 43
	msoShapeStylePreset44 = 44
	msoShapeStylePreset45 = 45
	msoShapeStylePreset46 = 46
	msoShapeStylePreset47 = 47
	msoShapeStylePreset48 = 48
	msoShapeStylePreset49 = 49
	msoShapeStylePreset50 = 50
	msoShapeStylePreset51 = 51
	msoShapeStylePreset52 = 52
	msoShapeStylePreset53 = 53
	msoShapeStylePreset54 = 54
	msoShapeStylePreset55 = 55
	msoShapeStylePreset56 = 56
	msoShapeStylePreset57 = 57
	msoShapeStylePreset58 = 58
	msoShapeStylePreset59 = 59
	msoShapeStylePreset60 = 60
	msoShapeStylePreset61 = 61
	msoShapeStylePreset62 = 62
	msoShapeStylePreset63 = 63
	msoShapeStylePreset64 = 64
	msoShapeStylePreset65 = 65
	msoShapeStylePreset66 = 66
	msoShapeStylePreset67 = 67
	msoShapeStylePreset68 = 68
	msoShapeStylePreset69 = 69
	msoShapeStylePreset70 = 70
	msoShapeStylePreset71 = 71
	msoShapeStylePreset72 = 72
	msoShapeStylePreset73 = 73
	msoShapeStylePreset74 = 74
	msoShapeStylePreset75 = 75
	msoShapeStylePreset76 = 76
	msoShapeStylePreset77 = 77
	msoLineStylePreset1 = 10001
	msoLineStylePreset2 = 10002
	msoLineStylePreset3 = 10003
	msoLineStylePreset4 = 10004
	msoLineStylePreset5 = 10005
	msoLineStylePreset6 = 10006
	msoLineStylePreset7 = 10007
	msoLineStylePreset8 = 10008
	msoLineStylePreset9 = 10009
	msoLineStylePreset10 = 10010
	msoLineStylePreset11 = 10011
	msoLineStylePreset12 = 10012
	msoLineStylePreset13 = 10013
	msoLineStylePreset14 = 10014
	msoLineStylePreset15 = 10015
	msoLineStylePreset16 = 10016
	msoLineStylePreset17 = 10017
	msoLineStylePreset18 = 10018
	msoLineStylePreset19 = 10019
	msoLineStylePreset20 = 10020
	msoLineStylePreset21 = 10021
	msoLineStylePreset22 = 10022
	msoLineStylePreset23 = 10023
	msoLineStylePreset24 = 10024
	msoLineStylePreset25 = 10025
	msoLineStylePreset26 = 10026
	msoLineStylePreset27 = 10027
	msoLineStylePreset28 = 10028
	msoLineStylePreset29 = 10029
	msoLineStylePreset30 = 10030
	msoLineStylePreset31 = 10031
	msoLineStylePreset32 = 10032
	msoLineStylePreset33 = 10033
	msoLineStylePreset34 = 10034
	msoLineStylePreset35 = 10035
	msoLineStylePreset36 = 10036
	msoLineStylePreset37 = 10037
	msoLineStylePreset38 = 10038
	msoLineStylePreset39 = 10039
	msoLineStylePreset40 = 10040
	msoLineStylePreset41 = 10041
	msoLineStylePreset42 = 10042
End Enum

Enum MsoBackgroundStyleIndex
	msoBackgroundStyleMixed = -2
	msoBackgroundStyleNotAPreset = 0
	msoBackgroundStylePreset1 = 1
	msoBackgroundStylePreset2 = 2
	msoBackgroundStylePreset3 = 3
	msoBackgroundStylePreset4 = 4
	msoBackgroundStylePreset5 = 5
	msoBackgroundStylePreset6 = 6
	msoBackgroundStylePreset7 = 7
	msoBackgroundStylePreset8 = 8
	msoBackgroundStylePreset9 = 9
	msoBackgroundStylePreset10 = 10
	msoBackgroundStylePreset11 = 11
	msoBackgroundStylePreset12 = 12
End Enum

Class ThemeColor
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get RGB() As MsoRGBType
	Property Let RGB(ByVal RHS As MsoRGBType)
	Attribute RGB.VB_UserMemId = 0
	Property Get Parent() As Object
	Property Get ThemeColorSchemeIndex() As MsoThemeColorSchemeIndex
End Class

Class ThemeColorScheme
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Colors(ByVal Index As MsoThemeColorSchemeIndex) As ThemeColor
	Attribute Colors.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
	Sub Load(ByVal FileName As String)
	Sub Save(ByVal FileName As String)
	Function GetCustomColor(ByVal Name As String) As MsoRGBType
End Class

Class ThemeFont
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Attribute Name.VB_UserMemId = 0
	Property Get Parent() As Object
End Class

Class ThemeFonts
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As MsoFontLanguageIndex) As ThemeFont
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class ThemeFontScheme
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Load(ByVal FileName As String)
	Sub Save(ByVal FileName As String)
	Property Get MinorFont() As ThemeFonts
	Property Get MajorFont() As ThemeFonts
End Class

Class ThemeEffectScheme
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Load(ByVal FileName As String)
End Class

Class OfficeTheme
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ThemeColorScheme() As ThemeColorScheme
	Property Get ThemeFontScheme() As ThemeFontScheme
	Property Get ThemeEffectScheme() As ThemeEffectScheme
End Class

Enum MsoCTPDockPosition
	msoCTPDockPositionLeft = 0
	msoCTPDockPositionTop = 1
	msoCTPDockPositionRight = 2
	msoCTPDockPositionBottom = 3
	msoCTPDockPositionFloating = 4
End Enum

Enum MsoCTPDockPositionRestrict
	msoCTPDockPositionRestrictNone = 0
	msoCTPDockPositionRestrictNoChange = 1
	msoCTPDockPositionRestrictNoHorizontal = 2
	msoCTPDockPositionRestrictNoVertical = 3
End Enum

Alias [_CustomTaskPane] As CustomTaskPane

Class CustomTaskPaneEvents
	Attribute Lib_Closed = True
	Sub VisibleStateChange(ByVal CustomTaskPaneInst As [_CustomTaskPane])
	Sub DockPositionStateChange(ByVal CustomTaskPaneInst As [_CustomTaskPane])
End Class

Class [_CustomTaskPaneEvents]
	Sub VisibleStateChange(ByVal CustomTaskPaneInst As [_CustomTaskPane])
	Sub DockPositionStateChange(ByVal CustomTaskPaneInst As [_CustomTaskPane])
End Class

Class CustomTaskPane
	Attribute Lib_Closed = True
	Event VisibleStateChange(ByVal CustomTaskPaneInst As [_CustomTaskPane])
	Event DockPositionStateChange(ByVal CustomTaskPaneInst As [_CustomTaskPane])
	Property Get Title() As String
	Attribute Title.VB_UserMemId = 0
	Property Get Application() As Object
	Property Get Window() As Object
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get ContentControl() As Object
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get DockPosition() As MsoCTPDockPosition
	Property Let DockPosition(ByVal RHS As MsoCTPDockPosition)
	Property Get DockPositionRestrict() As MsoCTPDockPositionRestrict
	Property Let DockPositionRestrict(ByVal RHS As MsoCTPDockPositionRestrict)
	Sub Delete()
End Class

Class ICTPFactory
	Attribute Lib_Closed = True
	Function CreateCTP(ByVal CTPAxID As String, ByVal CTPTitle As String, Optional ByVal CTPParentWindow As Variant) As [_CustomTaskPane]
End Class

Class ICustomTaskPaneConsumer
	Attribute Lib_Closed = True
	Sub CTPFactoryAvailable(ByVal CTPFactoryInst As ICTPFactory)
End Class

Class IRibbonUI
	Sub Invalidate()
	Sub InvalidateControl(ByVal ControlID As String)
	Sub InvalidateControlMso(ByVal ControlID As String)
	Sub ActivateTab(ByVal ControlID As String)
	Sub ActivateTabMso(ByVal ControlID As String)
	Sub ActivateTabQ(ByVal ControlID As String, ByVal Namespace As String)
End Class

Class IRibbonControl
	Property Get Id() As String
	Property Get Context() As Object
	Property Get Tag() As String
End Class

Class IRibbonExtensibility
	Function GetCustomUI(ByVal RibbonID As String) As String
End Class

Enum RibbonControlSize
	RibbonControlSizeRegular = 0
	RibbonControlSizeLarge = 1
End Enum

Enum MsoShadowStyle
	msoShadowStyleMixed = -2
	msoShadowStyleInnerShadow = 1
	msoShadowStyleOuterShadow = 2
End Enum

Enum MsoTextDirection
	msoTextDirectionMixed = -2
	msoTextDirectionLeftToRight = 1
	msoTextDirectionRightToLeft = 2
End Enum

Class IAssistance
	Attribute Lib_Closed = True
	Sub ShowHelp(Optional ByVal HelpId As String, Optional ByVal Scope As String)
	Sub SearchHelp(ByVal Query As String, Optional ByVal Scope As String)
	Sub SetDefaultContext(ByVal HelpId As String)
	Sub ClearDefaultContext(ByVal HelpId As String)
End Class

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
	xlCombo = -4152
	xlComboColumnClusteredLine = 113
	xlComboColumnClusteredLineSecondaryAxis = 114
	xlComboAreaStackedColumnClustered = 115
	xlOtherCombinations = 116
	xlSuggestedChart = -2
	xlTreemap = 117
	xlHistogram = 118
	xlWaterfall = 119
	xlSunburst = 120
	xlBoxwhisker = 121
	xlPareto = 122
	xlFunnel = 123
	xlColumnClusteredEx = 124
	xlColumnStackedEx = 125
	xlColumnStacked100Ex = 126
	xlLineEx = 127
	xlLineStackedEx = 128
	xlLineStacked100Ex = 129
	xlPieEx = 130
	xlDoughnutEx = 131
	xlBarClusteredEx = 132
	xlBarStackedEx = 133
	xlBarStacked100Ex = 134
	xlAreaEx = 135
	xlAreaStackedEx = 136
	xlAreaStacked100Ex = 137
	xlXYScatterEx = 138
	xlBubbleEx = 139
	xlRegionMap = 140
End Enum

Enum XlChartSplitType
	xlSplitByPosition = 1
	xlSplitByPercentValue = 3
	xlSplitByCustomSplit = 4
	xlSplitByValue = 2
End Enum

Enum XlSizeRepresents
	xlSizeIsWidth = 2
	xlSizeIsArea = 1
End Enum

Enum XlAxisGroup
	xlPrimary = 1
	xlSecondary = 2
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

Enum XlReadingOrder
	xlContext = -5002
	xlLTR = -5003
	xlRTL = -5004
End Enum

Enum XlBorderWeight
	xlHairline = 1
	xlMedium = -4138
	xlThick = 4
	xlThin = 2
End Enum

Enum XlLegendPosition
	xlLegendPositionBottom = -4107
	xlLegendPositionCorner = 2
	xlLegendPositionLeft = -4131
	xlLegendPositionRight = -4152
	xlLegendPositionTop = -4160
	xlLegendPositionCustom = -4161
End Enum

Enum XlUnderlineStyle
	xlUnderlineStyleDouble = -4119
	xlUnderlineStyleDoubleAccounting = 5
	xlUnderlineStyleNone = -4142
	xlUnderlineStyleSingle = 2
	xlUnderlineStyleSingleAccounting = 4
End Enum

Enum XlColorIndex
	xlColorIndexAutomatic = -4105
	xlColorIndexNone = -4142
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

Enum XlRowCol
	xlColumns = 2
	xlRows = 1
End Enum

Enum XlDataLabelsType
	xlDataLabelsShowNone = -4142
	xlDataLabelsShowValue = 2
	xlDataLabelsShowPercent = 3
	xlDataLabelsShowLabel = 4
	xlDataLabelsShowLabelAndPercent = 5
	xlDataLabelsShowBubbleSizes = 6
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

Enum XlErrorBarDirection
	xlChartX = -4168
	xlChartY = 1
End Enum

Enum XlChartPictureType
	xlStackScale = 3
	xlStack = 2
	xlStretch = 1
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

Enum XlBarShape
	xlBox = 0
	xlPyramidToPoint = 1
	xlPyramidToMax = 2
	xlCylinder = 3
	xlConeToPoint = 4
	xlConeToMax = 5
End Enum

Enum XlEndStyleCap
	xlCap = 1
	xlNoCap = 2
End Enum

Enum XlTrendlineType
	xlExponential = 5
	xlLinear = -4132
	xlLogarithmic = -4133
	xlMovingAvg = 6
	xlPolynomial = 3
	xlPower = 4
End Enum

Enum XlAxisType
	xlCategory = 1
	xlSeriesAxis = 3
	xlValue = 2
End Enum

Enum XlAxisCrosses
	xlAxisCrossesAutomatic = -4105
	xlAxisCrossesCustom = -4114
	xlAxisCrossesMaximum = 2
	xlAxisCrossesMinimum = 4
End Enum

Enum XlTickMark
	xlTickMarkCross = 4
	xlTickMarkInside = 2
	xlTickMarkNone = -4142
	xlTickMarkOutside = 3
End Enum

Enum XlScaleType
	xlScaleLinear = -4132
	xlScaleLogarithmic = -4133
End Enum

Enum XlTickLabelPosition
	xlTickLabelPositionHigh = -4127
	xlTickLabelPositionLow = -4134
	xlTickLabelPositionNextToAxis = 4
	xlTickLabelPositionNone = -4142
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
	xlDisplayUnitCustom = -4114
	xlDisplayUnitNone = -4142
End Enum

Enum XlChartOrientation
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

Enum XlDisplayBlanksAs
	xlInterpolated = 3
	xlNotPlotted = 1
	xlZero = 2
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

Enum XlPivotFieldOrientation
	xlColumnField = 2
	xlDataField = 4
	xlHidden = 0
	xlPageField = 3
	xlRowField = 1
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

Enum XlVAlign
	xlVAlignBottom = -4107
	xlVAlignCenter = -4108
	xlVAlignDistributed = -4117
	xlVAlignJustify = -4130
	xlVAlignTop = -4160
End Enum

Enum XlChartElementPosition
	xlChartElementPositionAutomatic = -4105
	xlChartElementPositionCustom = -4114
End Enum

Enum MsoChartElementType
	msoElementChartTitleNone = 0
	msoElementChartTitleCenteredOverlay = 1
	msoElementChartTitleAboveChart = 2
	msoElementLegendNone = 100
	msoElementLegendRight = 101
	msoElementLegendTop = 102
	msoElementLegendLeft = 103
	msoElementLegendBottom = 104
	msoElementLegendRightOverlay = 105
	msoElementLegendLeftOverlay = 106
	msoElementDataLabelNone = 200
	msoElementDataLabelShow = 201
	msoElementDataLabelCenter = 202
	msoElementDataLabelInsideEnd = 203
	msoElementDataLabelInsideBase = 204
	msoElementDataLabelOutSideEnd = 205
	msoElementDataLabelLeft = 206
	msoElementDataLabelRight = 207
	msoElementDataLabelTop = 208
	msoElementDataLabelBottom = 209
	msoElementDataLabelBestFit = 210
	msoElementDataLabelCallout = 211
	msoElementPrimaryCategoryAxisTitleNone = 300
	msoElementPrimaryCategoryAxisTitleAdjacentToAxis = 301
	msoElementPrimaryCategoryAxisTitleBelowAxis = 302
	msoElementPrimaryCategoryAxisTitleRotated = 303
	msoElementPrimaryCategoryAxisTitleVertical = 304
	msoElementPrimaryCategoryAxisTitleHorizontal = 305
	msoElementPrimaryValueAxisTitleNone = 306
	msoElementPrimaryValueAxisTitleAdjacentToAxis = 306
	msoElementPrimaryValueAxisTitleBelowAxis = 308
	msoElementPrimaryValueAxisTitleRotated = 309
	msoElementPrimaryValueAxisTitleVertical = 310
	msoElementPrimaryValueAxisTitleHorizontal = 311
	msoElementSecondaryCategoryAxisTitleNone = 312
	msoElementSecondaryCategoryAxisTitleAdjacentToAxis = 313
	msoElementSecondaryCategoryAxisTitleBelowAxis = 314
	msoElementSecondaryCategoryAxisTitleRotated = 315
	msoElementSecondaryCategoryAxisTitleVertical = 316
	msoElementSecondaryCategoryAxisTitleHorizontal = 317
	msoElementSecondaryValueAxisTitleNone = 318
	msoElementSecondaryValueAxisTitleAdjacentToAxis = 319
	msoElementSecondaryValueAxisTitleBelowAxis = 320
	msoElementSecondaryValueAxisTitleRotated = 321
	msoElementSecondaryValueAxisTitleVertical = 322
	msoElementSecondaryValueAxisTitleHorizontal = 323
	msoElementSeriesAxisTitleNone = 324
	msoElementSeriesAxisTitleRotated = 325
	msoElementSeriesAxisTitleVertical = 326
	msoElementSeriesAxisTitleHorizontal = 327
	msoElementPrimaryValueGridLinesNone = 328
	msoElementPrimaryValueGridLinesMinor = 329
	msoElementPrimaryValueGridLinesMajor = 330
	msoElementPrimaryValueGridLinesMinorMajor = 331
	msoElementPrimaryCategoryGridLinesNone = 332
	msoElementPrimaryCategoryGridLinesMinor = 333
	msoElementPrimaryCategoryGridLinesMajor = 334
	msoElementPrimaryCategoryGridLinesMinorMajor = 335
	msoElementSecondaryValueGridLinesNone = 336
	msoElementSecondaryValueGridLinesMinor = 337
	msoElementSecondaryValueGridLinesMajor = 338
	msoElementSecondaryValueGridLinesMinorMajor = 339
	msoElementSecondaryCategoryGridLinesNone = 340
	msoElementSecondaryCategoryGridLinesMinor = 341
	msoElementSecondaryCategoryGridLinesMajor = 342
	msoElementSecondaryCategoryGridLinesMinorMajor = 343
	msoElementSeriesAxisGridLinesNone = 344
	msoElementSeriesAxisGridLinesMinor = 345
	msoElementSeriesAxisGridLinesMajor = 346
	msoElementSeriesAxisGridLinesMinorMajor = 347
	msoElementPrimaryCategoryAxisNone = 348
	msoElementPrimaryCategoryAxisShow = 349
	msoElementPrimaryCategoryAxisWithoutLabels = 350
	msoElementPrimaryCategoryAxisReverse = 351
	msoElementPrimaryValueAxisNone = 352
	msoElementPrimaryValueAxisShow = 353
	msoElementPrimaryValueAxisThousands = 354
	msoElementPrimaryValueAxisMillions = 355
	msoElementPrimaryValueAxisBillions = 356
	msoElementPrimaryValueAxisLogScale = 357
	msoElementSecondaryCategoryAxisNone = 358
	msoElementSecondaryCategoryAxisShow = 359
	msoElementSecondaryCategoryAxisWithoutLabels = 360
	msoElementSecondaryCategoryAxisReverse = 361
	msoElementSecondaryValueAxisNone = 362
	msoElementSecondaryValueAxisShow = 363
	msoElementSecondaryValueAxisThousands = 364
	msoElementSecondaryValueAxisMillions = 365
	msoElementSecondaryValueAxisBillions = 366
	msoElementSecondaryValueAxisLogScale = 367
	msoElementSeriesAxisNone = 368
	msoElementSeriesAxisShow = 369
	msoElementSeriesAxisWithoutLabeling = 370
	msoElementSeriesAxisReverse = 371
	msoElementPrimaryCategoryAxisThousands = 372
	msoElementPrimaryCategoryAxisMillions = 373
	msoElementPrimaryCategoryAxisBillions = 374
	msoElementPrimaryCategoryAxisLogScale = 375
	msoElementSecondaryCategoryAxisThousands = 376
	msoElementSecondaryCategoryAxisMillions = 377
	msoElementSecondaryCategoryAxisBillions = 378
	msoElementSecondaryCategoryAxisLogScale = 379
	msoElementDataTableNone = 500
	msoElementDataTableShow = 501
	msoElementDataTableWithLegendKeys = 502
	msoElementTrendlineNone = 600
	msoElementTrendlineAddLinear = 601
	msoElementTrendlineAddExponential = 602
	msoElementTrendlineAddLinearForecast = 603
	msoElementTrendlineAddTwoPeriodMovingAverage = 604
	msoElementErrorBarNone = 700
	msoElementErrorBarStandardError = 701
	msoElementErrorBarPercentage = 702
	msoElementErrorBarStandardDeviation = 703
	msoElementLineNone = 800
	msoElementLineDropLine = 801
	msoElementLineHiLoLine = 802
	msoElementLineSeriesLine = 803
	msoElementLineDropHiLoLine = 804
	msoElementUpDownBarsNone = 900
	msoElementUpDownBarsShow = 901
	msoElementPlotAreaNone = 1000
	msoElementPlotAreaShow = 1001
	msoElementChartWallNone = 1100
	msoElementChartWallShow = 1101
	msoElementChartFloorNone = 1200
	msoElementChartFloorShow = 1201
End Enum

Class IMsoChartData
	Attribute Lib_Closed = True
	Property Get Workbook() As Object
	Sub Activate()
	Property Get IsLinked() As Boolean
	Sub BreakLink()
	Sub ActivateChartDataWindow()
End Class

Class IMsoChart
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Let HasTitle(ByVal RHS As Boolean)
	Property Get HasTitle() As Boolean
	Property Get ChartTitle() As IMsoChartTitle
	Property Get DepthPercent() As Long
	Property Let DepthPercent(ByVal RHS As Long)
	Property Get Elevation() As Long
	Property Let Elevation(ByVal RHS As Long)
	Property Get GapDepth() As Long
	Property Let GapDepth(ByVal RHS As Long)
	Property Get HeightPercent() As Long
	Property Let HeightPercent(ByVal RHS As Long)
	Property Get Perspective() As Long
	Property Let Perspective(ByVal RHS As Long)
	Property Get RightAngleAxes() As Variant
	Property Let RightAngleAxes(ByVal RHS As Variant)
	Property Get Rotation() As Variant
	Property Let Rotation(ByVal RHS As Variant)
	Property Let DisplayBlanksAs(ByVal RHS As XlDisplayBlanksAs)
	Property Get DisplayBlanksAs() As XlDisplayBlanksAs
	Property Let ProtectData(ByVal RHS As Boolean)
	Property Get ProtectData() As Boolean
	Attribute ProtectData.VB_MemberFlags = "1"
	Property Let ProtectFormatting(ByVal RHS As Boolean)
	Property Get ProtectFormatting() As Boolean
	Attribute ProtectFormatting.VB_MemberFlags = "1"
	Property Let ProtectGoalSeek(ByVal RHS As Boolean)
	Property Get ProtectGoalSeek() As Boolean
	Attribute ProtectGoalSeek.VB_MemberFlags = "1"
	Property Let ProtectSelection(ByVal RHS As Boolean)
	Property Get ProtectSelection() As Boolean
	Attribute ProtectSelection.VB_MemberFlags = "1"
	Property Let ProtectChartObjects(ByVal RHS As Boolean)
	Property Get ProtectChartObjects() As Boolean
	Attribute ProtectChartObjects.VB_MemberFlags = "1"
	Sub UnProtect(Optional ByVal Password As Variant)
	Attribute UnProtect.VB_MemberFlags = "1"
	Sub Protect(Optional ByVal Password As Variant, Optional ByVal DrawingObjects As Variant, Optional ByVal Contents As Variant, Optional ByVal Scenarios As Variant, Optional ByVal UserInterfaceOnly As Variant)
	Attribute Protect.VB_MemberFlags = "1"
	Property Get ChartGroups(Optional ByRef pvarIndex As Variant, Optional ByVal varIgallery As Variant) As Object
	Function SeriesCollection(Optional ByVal Index As Variant) As Object
	Sub [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal IMsoLegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant)
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Property Get SubType() As Long
	Property Let SubType(ByVal RHS As Long)
	Attribute SubType.VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Attribute Type.VB_MemberFlags = "40"
	Property Get Corners() As IMsoCorners
	Attribute Corners.VB_MemberFlags = "40"
	Sub ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal IMsoLegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant)
	Property Get ChartType() As XlChartType
	Property Let ChartType(ByVal RHS As XlChartType)
	Property Get HasDataTable() As Boolean
	Property Let HasDataTable(ByVal RHS As Boolean)
	Sub ApplyCustomType(ByVal ChartType As XlChartType, Optional ByVal TypeName As Variant)
	Sub GetChartElement(ByVal x As Long, ByVal y As Long, ByRef ElementID As Long, ByRef Arg1 As Long, ByRef Arg2 As Long)
	Sub SetSourceData(ByVal Source As String, Optional ByVal PlotBy As Variant)
	Property Get PlotBy() As XlRowCol
	Property Let PlotBy(ByVal RHS As XlRowCol)
	Property Get HasLegend() As Boolean
	Property Let HasLegend(ByVal RHS As Boolean)
	Property Get Legend() As IMsoLegend
	Function Axes(Optional ByVal Type As Variant, Optional ByVal AxisGroup As XlAxisGroup) As Object
	Property Let HasAxis(Optional ByVal axisType As Variant, Optional ByVal AxisGroup As Variant, Optional ByVal RHS As Variant)
	Property Get HasAxis(Optional ByVal axisType As Variant, Optional ByVal AxisGroup As Variant) As Variant
	Property Get Walls(Optional ByVal fBackWall As Boolean) As IMsoWalls
	Property Get Floor() As IMsoFloor
	Property Get PlotArea() As IMsoPlotArea
	Property Get PlotVisibleOnly() As Boolean
	Property Let PlotVisibleOnly(ByVal RHS As Boolean)
	Property Get ChartArea() As IMsoChartArea
	Sub AutoFormat(ByVal rGallery As Long, Optional ByVal varFormat As Variant)
	Property Get AutoScaling() As Boolean
	Property Let AutoScaling(ByVal RHS As Boolean)
	Sub SetBackgroundPicture(ByVal bstr As String)
	Attribute SetBackgroundPicture.VB_MemberFlags = "1"
	Sub ChartWizard(Optional ByVal varSource As Variant, Optional ByVal varGallery As Variant, Optional ByVal varFormat As Variant, Optional ByVal varPlotBy As Variant, Optional ByVal varCategoryLabels As Variant, Optional ByVal varSeriesLabels As Variant, Optional ByVal varHasLegend As Variant, Optional ByVal varTitle As Variant, Optional ByVal varCategoryTitle As Variant, Optional ByVal varValueTitle As Variant, Optional ByVal varExtraTitle As Variant)
	Sub CopyPicture(Optional ByVal Appearance As Long, Optional ByVal Format As Long, Optional ByVal Size As Long)
	Property Get DataTable() As IMsoDataTable
	Function Evaluate(ByVal varName As Variant, ByVal LocaleID As Long, ByRef ObjType As Long) As Variant
	Attribute Evaluate.VB_MemberFlags = "1"
	Function [_Evaluate](ByVal varName As Variant, ByVal LocaleID As Long) As Variant
	Attribute [_Evaluate].VB_MemberFlags = "1"
	Sub Paste(Optional ByVal varType As Variant)
	Attribute Paste.VB_MemberFlags = "1"
	Property Get BarShape() As XlBarShape
	Property Let BarShape(ByVal RHS As XlBarShape)
	Function Export(ByVal bstr As String, Optional ByVal varFilterName As Variant, Optional ByVal varInteractive As Variant) As Boolean
	Sub SetDefaultChart(ByVal varName As Variant)
	Sub ApplyChartTemplate(ByVal bstrFileName As String)
	Sub SaveChartTemplate(ByVal bstrFileName As String)
	Property Get SideWall() As IMsoWalls
	Property Get BackWall() As IMsoWalls
	Property Get ChartStyle() As Variant
	Property Let ChartStyle(ByVal RHS As Variant)
	Sub ClearToMatchStyle()
	Property Get PivotLayout() As Object
	Property Get HasPivotFields() As Boolean
	Property Let HasPivotFields(ByVal RHS As Boolean)
	Attribute HasPivotFields.VB_MemberFlags = "40"
	Sub RefreshPivotTable()
	Property Let ShowDataLabelsOverMaximum(ByVal RHS As Boolean)
	Property Get ShowDataLabelsOverMaximum() As Boolean
	Sub ApplyLayout(ByVal Layout As Long, Optional ByVal varChartType As Variant)
	Property Get Selection() As Object
	Attribute Selection.VB_MemberFlags = "1"
	Sub Refresh()
	Sub SetElement(ByVal RHS As MsoChartElementType)
	Property Get ChartData() As IMsoChartData
	Property Get Format() As IMsoChartFormat
	Property Get Shapes() As Shapes
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Area3DGroup() As IMsoChartGroup
	Attribute Area3DGroup.VB_MemberFlags = "40"
	Function AreaGroups(Optional ByVal Index As Variant) As Object
	Attribute AreaGroups.VB_MemberFlags = "40"
	Property Get Bar3DGroup() As IMsoChartGroup
	Attribute Bar3DGroup.VB_MemberFlags = "40"
	Function BarGroups(Optional ByVal Index As Variant) As Object
	Attribute BarGroups.VB_MemberFlags = "40"
	Property Get Column3DGroup() As IMsoChartGroup
	Attribute Column3DGroup.VB_MemberFlags = "40"
	Function ColumnGroups(Optional ByVal Index As Variant) As Object
	Attribute ColumnGroups.VB_MemberFlags = "40"
	Property Get Line3DGroup() As IMsoChartGroup
	Attribute Line3DGroup.VB_MemberFlags = "40"
	Function LineGroups(Optional ByVal Index As Variant) As Object
	Attribute LineGroups.VB_MemberFlags = "40"
	Property Get Pie3DGroup() As IMsoChartGroup
	Attribute Pie3DGroup.VB_MemberFlags = "40"
	Function PieGroups(Optional ByVal Index As Variant) As Object
	Attribute PieGroups.VB_MemberFlags = "40"
	Function DoughnutGroups(Optional ByVal Index As Variant) As Object
	Attribute DoughnutGroups.VB_MemberFlags = "40"
	Function RadarGroups(Optional ByVal Index As Variant) As Object
	Attribute RadarGroups.VB_MemberFlags = "40"
	Property Get SurfaceGroup() As IMsoChartGroup
	Attribute SurfaceGroup.VB_MemberFlags = "40"
	Function XYGroups(Optional ByVal Index As Variant) As Object
	Attribute XYGroups.VB_MemberFlags = "40"
	Function Delete() As Variant
	Function Copy() As Variant
	Function Select(Optional ByVal Replace As Variant) As Variant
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
	Property Let ProtectChartSheetFormatting(ByVal RHS As Boolean)
	Attribute ProtectChartSheetFormatting.VB_MemberFlags = "1"
	Function FullSeriesCollection(Optional ByVal Index As Variant) As Object
	Property Let CategoryLabelLevel(ByVal RHS As XlCategoryLabelLevel)
	Property Get CategoryLabelLevel() As XlCategoryLabelLevel
	Property Let SeriesNameLevel(ByVal RHS As XlSeriesNameLevel)
	Property Get SeriesNameLevel() As XlSeriesNameLevel
	Property Get HasHiddenContent() As Boolean
	Attribute HasHiddenContent.VB_MemberFlags = "40"
	Sub DeleteHiddenContent()
	Attribute DeleteHiddenContent.VB_MemberFlags = "40"
	Property Get ChartColor() As Variant
	Property Let ChartColor(ByVal RHS As Variant)
	Sub ClearToMatchColorStyle()
	Property Get ShowExpandCollapseEntireFieldButtons() As Boolean
	Property Let ShowExpandCollapseEntireFieldButtons(ByVal RHS As Boolean)
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
	Property Get DisplayValueNotAvailableAsBlank() As Boolean
	Property Let DisplayValueNotAvailableAsBlank(ByVal RHS As Boolean)
End Class

Class IMsoCorners
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoLegend
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Property Get Font() As ChartFont
	Function LegendEntries(Optional ByVal Index As Variant) As Object
	Property Get Position() As XlLegendPosition
	Property Let Position(ByVal RHS As XlLegendPosition)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function Clear() As Variant
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoBorder
	Attribute Lib_Closed = True
	Property Let Color(ByVal RHS As Variant)
	Property Get Color() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let LineStyle(ByVal RHS As Variant)
	Property Get LineStyle() As Variant
	Property Let Weight(ByVal RHS As Variant)
	Property Get Weight() As Variant
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class IMsoWalls
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function ClearFormats() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get PictureType() As Variant
	Property Let PictureType(ByVal RHS As Variant)
	Sub Paste()
	Property Get PictureUnit() As Variant
	Property Let PictureUnit(ByVal RHS As Variant)
	Property Get Thickness() As Long
	Property Let Thickness(ByVal RHS As Long)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoFloor
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function ClearFormats() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get PictureType() As Variant
	Property Let PictureType(ByVal RHS As Variant)
	Sub Paste()
	Property Get Thickness() As Long
	Property Let Thickness(ByVal RHS As Long)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoPlotArea
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function ClearFormats() As Variant
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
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
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoChartArea
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function Clear() As Variant
	Function ClearContents() As Variant
	Function Copy() As Variant
	Property Get Font() As ChartFont
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Function ClearFormats() As Variant
	Property Get Height() As Double
	Property Let Height(ByVal RHS As Double)
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get Left() As Double
	Property Let Left(ByVal RHS As Double)
	Property Get Top() As Double
	Property Let Top(ByVal RHS As Double)
	Property Get Width() As Double
	Property Let Width(ByVal RHS As Double)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get Format() As IMsoChartFormat
	Property Get RoundedCorners() As Boolean
	Property Let RoundedCorners(ByVal RHS As Boolean)
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoSeriesLines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoLeaderLines
	Attribute Lib_Closed = True
	Sub Select()
	Property Get Border() As IMsoBorder
	Sub Delete()
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class GridLines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoUpBars
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoDownBars
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoInterior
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class ChartFillFormat
	Attribute Lib_Closed = True
	Sub OneColorGradient(ByVal Style As Long, ByVal Variant As Long, ByVal Degree As Single)
	Sub TwoColorGradient(ByVal Style As Long, ByVal Variant As Long)
	Sub PresetTextured(ByVal PresetTexture As Long)
	Sub Solid()
	Sub Patterned(ByVal Pattern As Long)
	Sub UserPicture(ByVal PictureFile As Variant, ByVal PictureFormat As Variant, ByVal PictureStackUnit As Variant, ByVal PicturePlacement As Variant)
	Sub UserTextured(ByVal TextureFile As String)
	Sub PresetGradient(ByVal Style As Long, ByVal Variant As Long, ByVal PresetGradientType As Long)
	Property Get BackColor() As ChartColorFormat
	Property Get ForeColor() As ChartColorFormat
	Property Get GradientColorType() As Long
	Property Get GradientDegree() As Single
	Property Get GradientStyle() As Long
	Property Get GradientVariant() As Long
	Property Get Pattern() As Long
	Property Get PresetGradientType() As Long
	Property Get PresetTexture() As Long
	Property Get TextureName() As String
	Property Get TextureType() As Long
	Property Get Type() As Long
	Property Let Visible(ByVal RHS As Long)
	Property Get Visible() As Long
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class LegendEntries
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As LegendEntry
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](ByVal Index As Variant) As LegendEntry
	Attribute [_Default].VB_UserMemId = 0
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
	Property Let Shadow(ByVal RHS As Variant)
	Property Get Shadow() As Variant
	Property Let Size(ByVal RHS As Variant)
	Property Get Size() As Variant
	Property Let StrikeThrough(ByVal RHS As Variant)
	Property Get StrikeThrough() As Variant
	Property Let Subscript(ByVal RHS As Variant)
	Property Get Subscript() As Variant
	Property Let Superscript(ByVal RHS As Variant)
	Property Get Superscript() As Variant
	Property Let Underline(ByVal RHS As Variant)
	Property Get Underline() As Variant
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class ChartColorFormat
	Property Get Parent() As Object
	Property Get SchemeColor() As Long
	Property Let SchemeColor(ByVal RHS As Long)
	Property Get RGB() As Long
	Property Let RGB(ByVal RHS As Long)
	Property Get [_Default]() As Long
	Attribute [_Default].VB_UserMemId = 0
	Property Get Type() As Long
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class LegendEntry
	Property Get Parent() As Object
	Function Delete() As Variant
	Property Get Font() As ChartFont
	Property Get Index() As Long
	Property Get LegendKey() As IMsoLegendKey
	Function Select() As Variant
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get Left() As Double
	Property Get Top() As Double
	Property Get Width() As Double
	Property Get Height() As Double
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoLegendKey
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Function ClearFormats() As Variant
	Function Delete() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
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
	Property Get PictureUnit() As Double
	Property Let PictureUnit(ByVal RHS As Double)
	Function Select() As Variant
	Property Get Smooth() As Boolean
	Property Let Smooth(ByVal RHS As Boolean)
	Property Get Left() As Double
	Property Get Top() As Double
	Property Get Width() As Double
	Property Get Height() As Double
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
End Class

Class SeriesCollection
	Property Get Parent() As Object
	Function Add(ByVal Source As Variant, Optional ByVal Rowcol As XlRowCol, Optional ByVal SeriesLabels As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal Replace As Variant) As IMsoSeries
	Property Get Count() As Long
	Function Extend(ByVal Source As Variant, Optional ByVal Rowcol As Variant, Optional ByVal CategoryLabels As Variant) As Variant
	Function Item(ByVal Index As Variant) As IMsoSeries
	Function [_NewEnum]() As Any
	Function Paste(Optional ByVal Rowcol As XlRowCol, Optional ByVal SeriesLabels As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal Replace As Variant, Optional ByVal NewSeries As Variant) As Variant
	Function NewSeries() As IMsoSeries
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](ByVal Index As Variant) As IMsoSeries
	Attribute [_Default].VB_UserMemId = 0
End Class

Class IMsoSeries
	Property Get Parent() As Object
	Function [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal IMsoLegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant) As Variant
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Property Get AxisGroup() As XlAxisGroup
	Property Let AxisGroup(ByVal RHS As XlAxisGroup)
	Property Get Border() As IMsoBorder
	Function ClearFormats() As Variant
	Function Copy() As Variant
	Function DataLabels(Optional ByVal Index As Variant) As Object
	Function Delete() As Variant
	Function ErrorBar(ByVal Direction As XlErrorBarDirection, ByVal Include As XlErrorBarInclude, ByVal Type As XlErrorBarType, Optional ByVal Amount As Variant, Optional ByVal MinusValues As Variant) As Variant
	Property Get ErrorBars() As IMsoErrorBars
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
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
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
	Property Get PictureUnit() As Double
	Property Let PictureUnit(ByVal RHS As Double)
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
	Property Get LeaderLines() As IMsoLeaderLines
	Function ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal IMsoLegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant) As Variant
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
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
	Property Get SeriesColorMinGradientStop() As SeriesGradientStopData
	Property Get SeriesColorMidGradientStop() As SeriesGradientStopData
	Property Get SeriesColorMaxGradientStop() As SeriesGradientStopData
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoErrorBars
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Function ClearFormats() As Variant
	Property Get EndStyle() As XlEndStyleCap
	Property Let EndStyle(ByVal RHS As XlEndStyleCap)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoTrendline
	Property Get Parent() As Object
	Property Get Backward() As Double
	Property Let Backward(ByVal RHS As Double)
	Property Get Border() As IMsoBorder
	Function ClearFormats() As Variant
	Property Get DataLabel() As IMsoDataLabel
	Function Delete() As Variant
	Property Get DisplayEquation() As Boolean
	Property Let DisplayEquation(ByVal RHS As Boolean)
	Property Get DisplayRSquared() As Boolean
	Property Let DisplayRSquared(ByVal RHS As Boolean)
	Property Get Forward() As Double
	Property Let Forward(ByVal RHS As Double)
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
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Backward2() As Double
	Property Let Backward2(ByVal RHS As Double)
	Property Get Forward2() As Double
	Property Let Forward2(ByVal RHS As Double)
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class Trendlines
	Property Get Parent() As Object
	Function Add(Optional ByVal Type As XlTrendlineType, Optional ByVal Order As Variant, Optional ByVal Period As Variant, Optional ByVal Forward As Variant, Optional ByVal Backward As Variant, Optional ByVal Intercept As Variant, Optional ByVal DisplayEquation As Variant, Optional ByVal DisplayRSquared As Variant, Optional ByVal Name As Variant) As IMsoTrendline
	Property Get Count() As Long
	Function Item(Optional ByVal Index As Variant) As IMsoTrendline
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](Optional ByVal Index As Variant) As IMsoTrendline
	Attribute [_Default].VB_UserMemId = 0
End Class

Class IMsoDataLabels
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As IMsoCharacters
	Property Get Font() As ChartFont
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
	Function Item(ByVal Index As Variant) As IMsoDataLabel
	Function [_NewEnum]() As Any
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](ByVal Index As Variant) As IMsoDataLabel
	Attribute [_Default].VB_UserMemId = 0
	Sub Propagate(ByVal Index As Variant)
	Property Get ShowRange() As Boolean
	Property Let ShowRange(ByVal RHS As Boolean)
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoDataLabel
	Property Get Parent() As Object
	Property Get Name() As String
	Function Select() As Variant
	Property Get Border() As IMsoBorder
	Function Delete() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As IMsoCharacters
	Property Get Font() As ChartFont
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
	Property Get Format() As IMsoChartFormat
	Property Get [_Height]() As Double
	Attribute [_Height].VB_MemberFlags = "40"
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Width]() As Double
	Attribute [_Width].VB_MemberFlags = "40"
	Property Let Formula(ByVal pbstr As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal pbstr As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal pbstr As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal pbstr As String)
	Property Get FormulaR1C1Local() As String
	Property Get ShowRange() As Boolean
	Property Let ShowRange(ByVal RHS As Boolean)
	Property Get Height() As Double
	Property Let Height(ByVal pHeight As Double)
	Property Get Width() As Double
	Property Let Width(ByVal pWidth As Double)
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class Points
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As ChartPoint
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](ByVal Index As Long) As ChartPoint
	Attribute [_Default].VB_UserMemId = 0
End Class

Class ChartPoint
	Property Get Parent() As Object
	Function [_ApplyDataLabels](Optional ByVal Type As XlDataLabelsType, Optional ByVal IMsoLegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant) As Variant
	Attribute [_ApplyDataLabels].VB_MemberFlags = "40"
	Property Get Border() As IMsoBorder
	Function ClearFormats() As Variant
	Function Copy() As Variant
	Property Get DataLabel() As IMsoDataLabel
	Function Delete() As Variant
	Property Get Explosion() As Long
	Property Let Explosion(ByVal RHS As Long)
	Property Get HasDataLabel() As Boolean
	Property Let HasDataLabel(ByVal RHS As Boolean)
	Property Get Interior() As IMsoInterior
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
	Property Get PictureUnit() As Double
	Property Let PictureUnit(ByVal RHS As Double)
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
	Function ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal IMsoLegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant) As Variant
	Property Get Has3DEffect() As Boolean
	Property Let Has3DEffect(ByVal RHS As Boolean)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
	Property Get Name() As String
	Property Get Height() As Double
	Property Get Width() As Double
	Property Get Left() As Double
	Property Get Top() As Double
	Function PieSliceLocation(ByVal loc As XlPieSliceLocation, Optional ByVal Index As XlPieSliceIndex) As Double
	Property Get IsTotal() As Boolean
	Property Let IsTotal(ByVal pval As Boolean)
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class Axes
	Attribute Lib_Closed = True
	Property Get Count() As Long
	Property Get Item(ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As IMsoAxis
	Property Get [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As IMsoAxis
	Attribute [_Default].VB_UserMemId = 0
	Property Get Parent() As Object
End Class

Class IMsoAxis
	Attribute Lib_Closed = True
	Property Get AxisBetweenCategories() As Boolean
	Property Let AxisBetweenCategories(ByVal RHS As Boolean)
	Property Get AxisGroup() As XlAxisGroup
	Property Get AxisTitle() As IMsoAxisTitle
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
	Property Get MajorGridlines() As GridLines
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
	Property Get MinorGridlines() As GridLines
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
	Property Get TickLabels() As IMsoTickLabels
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
	Property Get DisplayUnitLabel() As IMsoDisplayUnitLabel
	Property Get Border() As IMsoBorder
	Property Get Name() As String
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Let CategorySortOrder(ByVal RHS As XlCategorySortOrder)
	Property Get CategorySortOrder() As XlCategorySortOrder
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoDataTable
	Attribute Lib_Closed = True
	Property Let ShowLegendKey(ByVal RHS As Boolean)
	Property Get ShowLegendKey() As Boolean
	Property Let HasBorderHorizontal(ByVal RHS As Boolean)
	Property Get HasBorderHorizontal() As Boolean
	Property Let HasBorderVertical(ByVal RHS As Boolean)
	Property Get HasBorderVertical() As Boolean
	Property Let HasBorderOutline(ByVal RHS As Boolean)
	Property Get HasBorderOutline() As Boolean
	Property Get Border() As IMsoBorder
	Property Get Font() As ChartFont
	Sub Select()
	Sub Delete()
	Property Get Parent() As Object
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoChartTitle
	Attribute Lib_Closed = True
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As IMsoCharacters
	Property Get Font() As ChartFont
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
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoScaleFont() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Function Delete() As Variant
	Property Get Border() As IMsoBorder
	Property Get Name() As String
	Property Get Parent() As Object
	Function Select() As Variant
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As IMsoChartFormat
	Property Get Height() As Double
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Width() As Double
	Property Let Formula(ByVal RHS As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoAxisTitle
	Attribute Lib_Closed = True
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As IMsoCharacters
	Property Get Font() As ChartFont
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
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoScaleFont() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Function Delete() As Variant
	Property Get Border() As IMsoBorder
	Property Get Name() As String
	Property Get Parent() As Object
	Function Select() As Variant
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As IMsoChartFormat
	Property Get Height() As Double
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Width() As Double
	Property Let Formula(ByVal RHS As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoDisplayUnitLabel
	Attribute Lib_Closed = True
	Property Let Caption(ByVal RHS As String)
	Property Get Caption() As String
	Property Get Characters(Optional ByVal Start As Variant, Optional ByVal Length As Variant) As IMsoCharacters
	Property Get Font() As ChartFont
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
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get AutoScaleFont() As Variant
	Property Get Interior() As IMsoInterior
	Property Get Fill() As ChartFillFormat
	Function Delete() As Variant
	Property Get Border() As IMsoBorder
	Property Get Name() As String
	Property Get Parent() As Object
	Function Select() As Variant
	Property Get IncludeInLayout() As Boolean
	Property Let IncludeInLayout(ByVal RHS As Boolean)
	Property Get Position() As XlChartElementPosition
	Property Let Position(ByVal RHS As XlChartElementPosition)
	Property Get Format() As IMsoChartFormat
	Property Get Height() As Double
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Width() As Double
	Property Let Formula(ByVal RHS As String)
	Property Get Formula() As String
	Property Let FormulaR1C1(ByVal RHS As String)
	Property Get FormulaR1C1() As String
	Property Let FormulaLocal(ByVal RHS As String)
	Property Get FormulaLocal() As String
	Property Let FormulaR1C1Local(ByVal RHS As String)
	Property Get FormulaR1C1Local() As String
	Sub SetProperty(ByVal bstrId As String, ByVal Value As Variant)
	Function GetProperty(ByVal bstrId As String) As Variant
End Class

Class IMsoTickLabels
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
	Property Get ReadingOrder() As Long
	Property Let ReadingOrder(ByVal RHS As Long)
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Property Get Depth() As Long
	Property Get Offset() As Long
	Property Let Offset(ByVal RHS As Long)
	Property Get Alignment() As Long
	Property Let Alignment(ByVal RHS As Long)
	Property Get MultiLevel() As Boolean
	Property Let MultiLevel(ByVal RHS As Boolean)
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoHyperlinks
	Attribute Lib_Closed = True
End Class

Class IMsoDropLines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Sub Select()
	Property Get Parent() As Object
	Property Get Border() As IMsoBorder
	Sub Delete()
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoHiLoLines
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Sub Select()
	Property Get Border() As IMsoBorder
	Sub Delete()
	Property Get Format() As IMsoChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoChartGroup
	Attribute Lib_Closed = True
	Property Let AxisGroup(ByVal RHS As Long)
	Property Get AxisGroup() As Long
	Property Let DoughnutHoleSize(ByVal RHS As Long)
	Property Get DoughnutHoleSize() As Long
	Property Get DownBars() As IMsoDownBars
	Property Get DropLines() As IMsoDropLines
	Property Let FirstSliceAngle(ByVal RHS As Long)
	Property Get FirstSliceAngle() As Long
	Property Let GapWidth(ByVal RHS As Long)
	Property Get GapWidth() As Long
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
	Property Get HiLoLines() As IMsoHiLoLines
	Property Get Index() As Long
	Property Let Overlap(ByVal RHS As Long)
	Property Get Overlap() As Long
	Property Get RadarAxisLabels() As Object
	Function SeriesCollection(Optional ByVal Index As Variant) As Object
	Property Get SeriesLines() As IMsoSeriesLines
	Property Let SubType(ByVal RHS As Long)
	Property Get SubType() As Long
	Attribute SubType.VB_MemberFlags = "40"
	Property Let Type(ByVal RHS As Long)
	Property Get Type() As Long
	Attribute Type.VB_MemberFlags = "40"
	Property Get UpBars() As IMsoUpBars
	Property Let VaryByCategories(ByVal RHS As Boolean)
	Property Get VaryByCategories() As Boolean
	Property Get SizeRepresents() As XlSizeRepresents
	Property Let SizeRepresents(ByVal RHS As XlSizeRepresents)
	Property Let BubbleScale(ByVal RHS As Long)
	Property Get BubbleScale() As Long
	Property Let ShowNegativeBubbles(ByVal RHS As Boolean)
	Property Get ShowNegativeBubbles() As Boolean
	Property Let SplitType(ByVal RHS As XlChartSplitType)
	Property Get SplitType() As XlChartSplitType
	Property Get SplitValue() As Variant
	Property Let SplitValue(ByVal RHS As Variant)
	Property Get SecondPlotSize() As Long
	Property Let SecondPlotSize(ByVal RHS As Long)
	Property Get Has3DShading() As Boolean
	Property Let Has3DShading(ByVal RHS As Boolean)
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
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
	Function Item(ByVal Index As Variant) As IMsoChartGroup
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoCharacters
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Count() As Long
	Function Delete() As Variant
	Property Get Font() As ChartFont
	Function Insert(ByVal bstr As String) As Variant
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get PhoneticCharacters() As String
	Property Let PhoneticCharacters(ByVal RHS As String)
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class IMsoChartFormat
	Attribute Lib_Closed = True
	Property Get Fill() As FillFormat
	Property Get Glow() As GlowFormat
	Property Get Line() As LineFormat
	Property Get Parent() As Object
	Property Get PictureFormat() As PictureFormat
	Property Get Shadow() As ShadowFormat
	Property Get SoftEdge() As SoftEdgeFormat
	Property Get TextFrame2() As TextFrame2
	Property Get ThreeD() As ThreeDFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As MsoAutoShapeType)
End Class

Enum MsoBulletType
	msoBulletMixed = -2
	msoBulletNone = 0
	msoBulletUnnumbered = 1
	msoBulletNumbered = 2
	msoBulletPicture = 3
End Enum

Enum MsoNumberedBulletStyle
	msoBulletStyleMixed = -2
	msoBulletAlphaLCPeriod = 0
	msoBulletAlphaUCPeriod = 1
	msoBulletArabicParenRight = 2
	msoBulletArabicPeriod = 3
	msoBulletRomanLCParenBoth = 4
	msoBulletRomanLCParenRight = 5
	msoBulletRomanLCPeriod = 6
	msoBulletRomanUCPeriod = 7
	msoBulletAlphaLCParenBoth = 8
	msoBulletAlphaLCParenRight = 9
	msoBulletAlphaUCParenBoth = 10
	msoBulletAlphaUCParenRight = 11
	msoBulletArabicParenBoth = 12
	msoBulletArabicPlain = 13
	msoBulletRomanUCParenBoth = 14
	msoBulletRomanUCParenRight = 15
	msoBulletSimpChinPlain = 16
	msoBulletSimpChinPeriod = 17
	msoBulletCircleNumDBPlain = 18
	msoBulletCircleNumWDWhitePlain = 19
	msoBulletCircleNumWDBlackPlain = 20
	msoBulletTradChinPlain = 21
	msoBulletTradChinPeriod = 22
	msoBulletArabicAlphaDash = 23
	msoBulletArabicAbjadDash = 24
	msoBulletHebrewAlphaDash = 25
	msoBulletKanjiKoreanPlain = 26
	msoBulletKanjiKoreanPeriod = 27
	msoBulletArabicDBPlain = 28
	msoBulletArabicDBPeriod = 29
	msoBulletThaiAlphaPeriod = 30
	msoBulletThaiAlphaParenRight = 31
	msoBulletThaiAlphaParenBoth = 32
	msoBulletThaiNumPeriod = 33
	msoBulletThaiNumParenRight = 34
	msoBulletThaiNumParenBoth = 35
	msoBulletHindiAlphaPeriod = 36
	msoBulletHindiNumPeriod = 37
	msoBulletKanjiSimpChinDBPeriod = 38
	msoBulletHindiNumParenRight = 39
	msoBulletHindiAlpha1Period = 40
End Enum

Class BulletFormat2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Character() As Long
	Property Let Character(ByVal RHS As Long)
	Property Get Font() As Font2
	Property Get Number() As Long
	Sub Picture(ByVal FileName As String)
	Property Get RelativeSize() As Single
	Property Let RelativeSize(ByVal RHS As Single)
	Property Get StartValue() As Long
	Property Let StartValue(ByVal RHS As Long)
	Property Get Style() As MsoNumberedBulletStyle
	Property Let Style(ByVal RHS As MsoNumberedBulletStyle)
	Property Get Type() As MsoBulletType
	Property Let Type(ByVal RHS As MsoBulletType)
	Property Get UseTextColor() As MsoTriState
	Property Let UseTextColor(ByVal RHS As MsoTriState)
	Property Get UseTextFont() As MsoTriState
	Property Let UseTextFont(ByVal RHS As MsoTriState)
	Property Get Visible() As MsoTriState
	Property Let Visible(ByVal RHS As MsoTriState)
End Class

Enum MsoTabStopType
	msoTabStopMixed = -2
	msoTabStopLeft = 1
	msoTabStopCenter = 2
	msoTabStopRight = 3
	msoTabStopDecimal = 4
End Enum

Class TabStops2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function Item(ByVal Index As Variant) As TabStop2
	Attribute Item.VB_UserMemId = 0
	Property Get Parent() As Object
	Function Add(ByVal Type As MsoTabStopType, ByVal Position As Single) As TabStop2
	Property Get Count() As Long
	Property Get DefaultSpacing() As Single
	Property Let DefaultSpacing(ByVal RHS As Single)
	Property Get [_NewEnum]() As Any
End Class

Class TabStop2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Clear()
	Property Get Position() As Single
	Property Let Position(ByVal RHS As Single)
	Property Get Type() As MsoTabStopType
	Property Let Type(ByVal RHS As MsoTabStopType)
End Class

Enum MsoBaselineAlignment
	msoBaselineAlignMixed = -2
	msoBaselineAlignBaseline = 1
	msoBaselineAlignTop = 2
	msoBaselineAlignCenter = 3
	msoBaselineAlignFarEast50 = 4
	msoBaselineAlignAuto = 5
End Enum

Class Ruler2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Levels() As RulerLevels2
	Property Get TabStops() As TabStops2
End Class

Class RulerLevels2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As RulerLevel2
	Attribute Item.VB_UserMemId = 0
	Property Get [_NewEnum]() As Any
End Class

Class RulerLevel2
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get FirstMargin() As Single
	Property Let FirstMargin(ByVal RHS As Single)
	Property Get LeftMargin() As Single
	Property Let LeftMargin(ByVal RHS As Single)
End Class

Enum EncryptionProviderDetail
	encprovdetUrl = 0
	encprovdetAlgorithm = 1
	encprovdetBlockCipher = 2
	encprovdetCipherBlockSize = 3
	encprovdetCipherMode = 4
End Enum

Enum EncryptionCipherMode
	cipherModeECB = 0
	cipherModeCBC = 1
End Enum

Class EncryptionProvider
	Function GetProviderDetail(ByVal encprovdet As EncryptionProviderDetail) As Variant
	Function NewSession(ByVal ParentWindow As Any) As Long
	Function Authenticate(ByVal ParentWindow As Any, ByVal EncryptionData As Any, ByRef PermissionsMask As Any) As Long
	Function CloneSession(ByVal SessionHandle As Long) As Long
	Sub EndSession(ByVal SessionHandle As Long)
	Function Save(ByVal SessionHandle As Long, ByVal EncryptionData As Any) As Long
	Sub EncryptStream(ByVal SessionHandle As Long, ByVal StreamName As String, ByVal UnencryptedStream As Any, ByVal EncryptedStream As Any)
	Sub DecryptStream(ByVal SessionHandle As Long, ByVal StreamName As String, ByVal EncryptedStream As Any, ByVal UnencryptedStream As Any)
	Sub ShowSettings(ByVal SessionHandle As Long, ByVal ParentWindow As Any, ByVal ReadOnly As Boolean, ByRef Remove As Boolean)
End Class

Enum MsoClipboardFormat
	msoClipboardFormatMixed = -2
	msoClipboardFormatNative = 1
	msoClipboardFormatHTML = 2
	msoClipboardFormatRTF = 3
	msoClipboardFormatPlainText = 4
End Enum

Enum MsoBlogCategorySupport
	msoBlogNoCategories = 0
	msoBlogOneCategory = 1
	msoBlogMultipleCategories = 2
End Enum

Enum MsoBlogImageType
	msoblogImageTypeJPEG = 1
	msoblogImageTypeGIF = 2
	msoblogImageTypePNG = 3
End Enum

Class IBlogExtensibility
	Attribute Lib_Closed = True
	Sub BlogProviderProperties(ByRef BlogProvider As String, ByRef FriendlyName As String, ByRef CategorySupport As MsoBlogCategorySupport, ByRef Padding As Boolean)
	Sub SetupBlogAccount(ByVal Account As String, ByVal ParentWindow As Long, ByVal Document As Object, ByVal NewAccount As Boolean, ByRef ShowPictureUI As Boolean)
	Sub GetUserBlogs(ByVal Account As String, ByVal ParentWindow As Long, ByVal Document As Object, ByRef BlogNames() As String, ByRef BlogIDs() As String, ByRef BlogURLs() As String)
	Sub GetRecentPosts(ByVal Account As String, ByVal ParentWindow As Long, ByVal Document As Object, ByRef PostTitles() As String, ByRef PostDates() As String, ByRef PostIDs() As String)
	Sub Open(ByVal Account As String, ByVal PostID As String, ByVal ParentWindow As Long, ByRef xHTML As String, ByRef Title As String, ByRef DatePosted As String, ByRef Categories() As String)
	Sub PublishPost(ByVal Account As String, ByVal ParentWindow As Long, ByVal Document As Object, ByVal xHTML As String, ByVal Title As String, ByVal DateTime As String, ByRef Categories() As String, ByVal Draft As Boolean, ByRef PostID As String, ByRef PublishMessage As String)
	Sub RepublishPost(ByVal Account As String, ByVal ParentWindow As Long, ByVal Document As Object, ByVal PostID As String, ByVal xHTML As String, ByVal Title As String, ByVal DateTime As String, ByRef Categories() As String, ByVal Draft As Boolean, ByRef PublishMessage As String)
	Sub GetCategories(ByVal Account As String, ByVal ParentWindow As Long, ByVal Document As Object, ByRef Categories() As String)
End Class

Class IBlogPictureExtensibility
	Attribute Lib_Closed = True
	Sub BlogPictureProviderProperties(ByRef BlogPictureProvider As String, ByRef FriendlyName As String)
	Sub CreatePictureAccount(ByVal Account As String, ByVal BlogProvider As String, ByVal ParentWindow As Long, ByVal Document As Object)
	Sub PublishPicture(ByVal Account As String, ByVal ParentWindow As Long, ByVal Document As Object, ByVal Image As Any, ByRef PictureURI As String, ByVal ImageType As Long)
End Class

Class IConverterPreferences
	Sub HrGetMacroEnabled(ByRef pfMacroEnabled As Long)
	Sub HrCheckFormat(ByRef pFormat As Long)
	Sub HrGetLossySave(ByRef pfLossySave As Long)
End Class

Class IConverterApplicationPreferences
	Sub HrGetLcid(ByRef plcid As Any)
	Sub HrGetHwnd(ByRef phwnd As Long)
	Sub HrGetApplication(ByRef pbstrApplication As String)
	Sub HrCheckFormat(ByRef pFormat As Long)
End Class

Class IConverterUICallback
	Sub HrReportProgress(ByVal uPercentComplete As Any)
	Sub HrMessageBox(ByVal bstrText As String, ByVal bstrCaption As String, ByVal uType As Any, ByRef pidResult As Long)
	Sub HrInputBox(ByVal bstrText As String, ByVal bstrCaption As String, ByRef pbstrInput As String, ByVal fPassword As Long)
End Class

Class IConverter
	Sub HrInitConverter(ByVal pcap As IConverterApplicationPreferences, ByRef ppcp As IConverterPreferences, ByVal pcuic As IConverterUICallback)
	Sub HrUninitConverter(ByVal pcuic As IConverterUICallback)
	Sub HrImport(ByVal bstrSourcePath As String, ByVal bstrDestPath As String, ByVal pcap As IConverterApplicationPreferences, ByRef ppcp As IConverterPreferences, ByVal pcuic As IConverterUICallback)
	Sub HrExport(ByVal bstrSourcePath As String, ByVal bstrDestPath As String, ByVal bstrClass As String, ByVal pcap As IConverterApplicationPreferences, ByRef ppcp As IConverterPreferences, ByVal pcuic As IConverterUICallback)
	Sub HrGetFormat(ByVal bstrPath As String, ByRef pbstrClass As String, ByVal pcap As IConverterApplicationPreferences, ByRef ppcp As IConverterPreferences, ByVal pcuic As IConverterUICallback)
	Sub HrGetErrorString(ByVal hrErr As Long, ByRef pbstrErrorMsg As String, ByVal pcap As IConverterApplicationPreferences)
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

Enum MsoSmartArtNodePosition
	msoSmartArtNodeDefault = 1
	msoSmartArtNodeAfter = 2
	msoSmartArtNodeBefore = 3
	msoSmartArtNodeAbove = 4
	msoSmartArtNodeBelow = 5
End Enum

Enum MsoSmartArtNodeType
	msoSmartArtNodeTypeDefault = 1
	msoSmartArtNodeTypeAssistant = 2
End Enum

Class SmartArt
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AllNodes() As SmartArtNodes
	Property Get Nodes() As SmartArtNodes
	Property Get Layout() As SmartArtLayout
	Property Let Layout(ByVal RHS As SmartArtLayout)
	Property Get QuickStyle() As SmartArtQuickStyle
	Property Let QuickStyle(ByVal RHS As SmartArtQuickStyle)
	Property Get Color() As SmartArtColor
	Property Let Color(ByVal RHS As SmartArtColor)
	Property Get Reverse() As MsoTriState
	Property Let Reverse(ByVal RHS As MsoTriState)
	Sub Reset()
End Class

Class SmartArtNodes
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As SmartArtNode
	Attribute Item.VB_UserMemId = 0
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Add() As SmartArtNode
End Class

Class SmartArtNode
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function AddNode(Optional ByVal Position As MsoSmartArtNodePosition, Optional ByVal Type As MsoSmartArtNodeType) As SmartArtNode
	Sub Delete()
	Sub Promote()
	Sub Demote()
	Property Get OrgChartLayout() As MsoOrgChartLayoutType
	Property Let OrgChartLayout(ByVal RHS As MsoOrgChartLayoutType)
	Property Get Shapes() As ShapeRange
	Property Get TextFrame2() As TextFrame2
	Sub Larger()
	Sub Smaller()
	Property Get Level() As Long
	Property Get Hidden() As MsoTriState
	Property Get Nodes() As SmartArtNodes
	Property Get ParentNode() As SmartArtNode
	Property Get Type() As MsoSmartArtNodeType
	Sub ReorderUp()
	Sub ReorderDown()
End Class

Class SmartArtLayouts
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As SmartArtLayout
	Attribute Item.VB_UserMemId = 0
	Property Get Parent() As Object
	Property Get Count() As Long
End Class

Class SmartArtLayout
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Id() As String
	Property Get Name() As String
	Property Get Description() As String
	Property Get Category() As String
End Class

Class SmartArtQuickStyles
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As SmartArtQuickStyle
	Attribute Item.VB_UserMemId = 0
	Property Get Parent() As Object
	Property Get Count() As Long
End Class

Class SmartArtQuickStyle
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Id() As String
	Property Get Name() As String
	Property Get Description() As String
	Property Get Category() As String
End Class

Class SmartArtColors
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As SmartArtColor
	Attribute Item.VB_UserMemId = 0
	Property Get Parent() As Object
	Property Get Count() As Long
End Class

Class SmartArtColor
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Id() As String
	Property Get Name() As String
	Property Get Description() As String
	Property Get Category() As String
End Class

Enum MsoPickerField
	msoPickerFieldUnknown = 0
	msoPickerFieldDateTime = 1
	msoPickerFieldNumber = 2
	msoPickerFieldText = 3
	msoPickerFieldUser = 4
	msoPickerFieldMax = 5
End Enum

Class PickerField
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Property Get Type() As MsoPickerField
	Property Get IsHidden() As Boolean
End Class

Class PickerFields
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As PickerField
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Class PickerProperty
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Id() As String
	Property Get Value() As Variant
	Property Get Type() As MsoPickerField
End Class

Class PickerProperties
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As PickerProperty
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal Id As String, ByVal Value As String, ByVal Type As MsoPickerField) As PickerProperty
	Sub Remove(ByVal Id As String)
	Property Get [_NewEnum]() As Any
End Class

Class PickerResult
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Id() As String
	Property Get DisplayName() As String
	Property Let DisplayName(ByVal RHS As String)
	Property Get Type() As String
	Property Let Type(ByVal RHS As String)
	Property Get SIPId() As String
	Property Let SIPId(ByVal RHS As String)
	Property Get ItemData() As Variant
	Property Let ItemData(ByVal RHS As Variant)
	Property Get SubItems() As Variant
	Property Let SubItems(ByVal RHS As Variant)
	Property Get DuplicateResults() As Variant
	Property Get Fields() As PickerFields
	Property Let Fields(ByVal RHS As PickerFields)
End Class

Class PickerResults
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As PickerResult
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Function Add(ByVal Id As String, ByVal DisplayName As String, ByVal Type As String, Optional ByVal SIPId As String, Optional ByVal ItemData As Variant, Optional ByVal SubItems As Variant) As PickerResult
	Property Get [_NewEnum]() As Any
End Class

Class PickerDialog
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get DataHandlerId() As String
	Property Let DataHandlerId(ByVal RHS As String)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get Properties() As PickerProperties
	Function CreatePickerResults() As PickerResults
	Function Show(Optional ByVal IsMultiSelect As Boolean, Optional ByVal ExistingResults As PickerResults) As PickerResults
	Function Resolve(ByVal TokenText As String, ByVal duplicateDlgMode As Long) As PickerResults
End Class

Enum MsoContactCardAddressType
	msoContactCardAddressTypeUnknown = 0
	msoContactCardAddressTypeOutlook = 1
	msoContactCardAddressTypeSMTP = 2
	msoContactCardAddressTypeIM = 3
End Enum

Enum MsoContactCardType
	msoContactCardTypeEnterpriseContact = 0
	msoContactCardTypePersonalContact = 1
	msoContactCardTypeUnknownContact = 2
	msoContactCardTypeEnterpriseGroup = 3
	msoContactCardTypePersonalDistributionList = 4
End Enum

Class IMsoContactCard
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Address() As String
	Property Get AddressType() As MsoContactCardAddressType
	Property Get CardType() As MsoContactCardType
	Property Get Parent() As Object
End Class

Class EffectParameter
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Value() As Variant
	Property Let Value(ByVal RHS As Variant)
End Class

Class EffectParameters
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Variant) As EffectParameter
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
End Class

Enum MsoPictureEffectType
	msoEffectNone = 0
	msoEffectBackgroundRemoval = 1
	msoEffectBlur = 2
	msoEffectBrightnessContrast = 3
	msoEffectCement = 4
	msoEffectCrisscrossEtching = 5
	msoEffectChalkSketch = 6
	msoEffectColorTemperature = 7
	msoEffectCutout = 8
	msoEffectFilmGrain = 9
	msoEffectGlass = 10
	msoEffectGlowDiffused = 11
	msoEffectGlowEdges = 12
	msoEffectLightScreen = 13
	msoEffectLineDrawing = 14
	msoEffectMarker = 15
	msoEffectMosiaicBubbles = 16
	msoEffectPaintBrush = 17
	msoEffectPaintStrokes = 18
	msoEffectPastelsSmooth = 19
	msoEffectPencilGrayscale = 20
	msoEffectPencilSketch = 21
	msoEffectPhotocopy = 22
	msoEffectPlasticWrap = 23
	msoEffectSaturation = 24
	msoEffectSharpenSoften = 25
	msoEffectTexturizer = 26
	msoEffectWatercolorSponge = 27
End Enum

Class PictureEffect
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Type() As MsoPictureEffectType
	Attribute Type.VB_UserMemId = 0
	Property Let Position(ByVal RHS As Long)
	Property Get Position() As Long
	Sub Delete()
	Property Get EffectParameters() As EffectParameters
	Property Let Visible(ByVal RHS As MsoTriState)
	Property Get Visible() As MsoTriState
End Class

Class PictureEffects
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Item(ByVal Index As Long) As PictureEffect
	Attribute Item.VB_UserMemId = 0
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Insert(ByVal EffectType As MsoPictureEffectType, Optional ByVal Position As Long) As PictureEffect
	Sub Delete(Optional ByVal Index As Long)
End Class

Class Crop
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get PictureOffsetX() As Single
	Property Let PictureOffsetX(ByVal RHS As Single)
	Attribute PictureOffsetX.VB_UserMemId = 0
	Property Get PictureOffsetY() As Single
	Property Let PictureOffsetY(ByVal RHS As Single)
	Property Get PictureWidth() As Single
	Property Let PictureWidth(ByVal RHS As Single)
	Property Get PictureHeight() As Single
	Property Let PictureHeight(ByVal RHS As Single)
	Property Get ShapeLeft() As Single
	Property Let ShapeLeft(ByVal RHS As Single)
	Property Get ShapeTop() As Single
	Property Let ShapeTop(ByVal RHS As Single)
	Property Get ShapeWidth() As Single
	Property Let ShapeWidth(ByVal RHS As Single)
	Property Get ShapeHeight() As Single
	Property Let ShapeHeight(ByVal RHS As Single)
End Class

Enum MsoIodGroup
	msoIodGroupPIAs = 0
	msoIodGroupVSTOR35Mgd = 1
	msoIodGroupVSTOR40Mgd = 2
End Enum

Enum BackstageGroupStyle
	BackstageGroupStyleNormal = 0
	BackstageGroupStyleWarning = 1
	BackstageGroupStyleError = 2
End Enum

Enum MsoFileValidationMode
	msoFileValidationDefault = 0
	msoFileValidationSkip = 1
End Enum

Enum MsoContactCardStyle
	msoContactCardHover = 0
	msoContactCardFull = 1
End Enum

Class ContactCard
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub Close()
	Sub Show(ByVal CardStyle As MsoContactCardStyle, ByVal RectangleLeft As Long, ByVal RectangleRight As Long, ByVal RectangleTop As Long, ByVal RectangleBottom As Long, ByVal HorizontalPosition As Long, Optional ByVal ShowWithDelay As Boolean)
End Class

Enum MsoMergeCmd
	msoMergeUnion = 1
	msoMergeCombine = 2
	msoMergeIntersect = 3
	msoMergeSubtract = 4
	msoMergeFragment = 5
End Enum

Enum MsoLineCapStyle
	msoLineCapMixed = -2
	msoLineCapSquare = 1
	msoLineCapRound = 2
	msoLineCapFlat = 3
End Enum

Enum MsoLineJoinStyle
	msoLineJoinMixed = -2
	msoLineJoinRound = 1
	msoLineJoinBevel = 2
	msoLineJoinMiter = 3
End Enum

Enum MsoLineFillType
	msoLineFillMixed = -2
	msoLineFillNone = 0
	msoLineFillSolid = 1
	msoLineFillPatterned = 2
	msoLineFillGradient = 3
	msoLineFillTextured = 4
	msoLineFillBackground = 5
	msoLineFillPicture = 6
End Enum

Enum MsoChartFieldType
	msoChartFieldBubbleSize = 1
	msoChartFieldCategoryName = 2
	msoChartFieldPercentage = 3
	msoChartFieldSeriesName = 4
	msoChartFieldValue = 5
	msoChartFieldFormula = 6
	msoChartFieldRange = 7
End Enum

Enum MsoBroadcastState
	NoBroadcast = 0
	BroadcastStarted = 1
	BroadcastPaused = 2
End Enum

Enum MsoBroadcastCapabilities
	BroadcastCapFileSizeLimited = 1
	BroadcastCapSupportsMeetingNotes = 2
	BroadcastCapSupportsUpdateDoc = 4
End Enum

Enum MsoPictureCompress
	msoPictureCompressDocDefault = -1
	msoPictureCompressFalse = 0
	msoPictureCompressTrue = 1
End Enum

Class FullSeriesCollection
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As IMsoSeries
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](ByVal Index As Variant) As IMsoSeries
	Attribute [_Default].VB_UserMemId = 0
End Class

Class IMsoCategory
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get IsFiltered() As Boolean
	Property Let IsFiltered(ByVal pfIsFiltered As Boolean)
End Class

Class CategoryCollection
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As IMsoCategory
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get [_Default](ByVal Index As Variant) As IMsoCategory
	Attribute [_Default].VB_UserMemId = 0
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

Class SeriesGradientStopColorFormat
	Property Get Parent() As Object
	Property Get TintAndShade() As Single
	Property Let TintAndShade(ByVal RHS As Single)
	Property Get ObjectThemeColor() As MsoThemeColorIndex
	Property Let ObjectThemeColor(ByVal RHS As MsoThemeColorIndex)
	Property Get RGB() As MsoRGBType
	Property Let RGB(ByVal RHS As MsoRGBType)
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Type(ByRef RHS As MsoColorType) As Any
End Class

Class SeriesGradientStopData
	Property Get Parent() As Object
	Property Get StopColor() As SeriesGradientStopColorFormat
	Property Get StopPositionType() As XlGradientStopPositionType
	Property Let StopPositionType(ByVal RHS As XlGradientStopPositionType)
	Property Get StopValue() As String
	Property Let StopValue(ByVal RHS As String)
End Class

Enum MsoGraphicStyleIndex
	msoGraphicStyleMixed = -2
	msoGraphicStyleNotAPreset = 0
	msoGraphicStylePreset1 = 1
	msoGraphicStylePreset2 = 2
	msoGraphicStylePreset3 = 3
	msoGraphicStylePreset4 = 4
	msoGraphicStylePreset5 = 5
	msoGraphicStylePreset6 = 6
	msoGraphicStylePreset7 = 7
	msoGraphicStylePreset8 = 8
	msoGraphicStylePreset9 = 9
	msoGraphicStylePreset10 = 10
	msoGraphicStylePreset11 = 11
	msoGraphicStylePreset12 = 12
	msoGraphicStylePreset13 = 13
	msoGraphicStylePreset14 = 14
	msoGraphicStylePreset15 = 15
	msoGraphicStylePreset16 = 16
	msoGraphicStylePreset17 = 17
	msoGraphicStylePreset18 = 18
	msoGraphicStylePreset19 = 19
	msoGraphicStylePreset20 = 20
	msoGraphicStylePreset21 = 21
	msoGraphicStylePreset22 = 22
	msoGraphicStylePreset23 = 23
	msoGraphicStylePreset24 = 24
	msoGraphicStylePreset25 = 25
	msoGraphicStylePreset26 = 26
	msoGraphicStylePreset27 = 27
	msoGraphicStylePreset28 = 28
End Enum

Enum MsoTextRangeInsertPosition
	msoMsoTextRangeInsertBefore = 0
	msoMsoTextRangeInsertAfter = 1
End Enum

Enum MsoPictureType
	msoPictureTypeDefault = -2
	msoPictureTypePNG = 0
	msoPictureTypeBMP = 1
	msoPictureTypeGIF = 2
	msoPictureTypeJPG = 3
	msoPictureTypePDF = 4
End Enum

Class Model3DFormat
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AutoFit() As MsoTriState
	Property Let AutoFit(ByVal RHS As MsoTriState)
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

Enum MsoTelemetryConsentLevel
	msoTelemetryConsentLevelUnset = 0
	msoTelemetryConsentLevelBasic = 1
	msoTelemetryConsentLevelFull = 2
	msoTelemetryConsentLevelZero = 3
	msoTelemetryConsentLevelDefault = 4
End Enum

Enum MsoPrivacyOptionSetting
	msoUserContentEnabled = 0
	msoDownloadContentEnabled = 1
	msoControllerConnectedServicesEnabled = 2
	msoDisconnectedState = 3
End Enum

Class DataPrivacyOptions
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function GetPrivacyOptionSetting(ByVal PrivacyOption As MsoPrivacyOptionSetting) As Boolean
	Property Get SendTelemetryOption() As MsoTelemetryConsentLevel
End Class

Enum MsoAssignmentMethod
	NOT_SET = -1
	STANDARD = 0
	PRIVILEGED = 1
	AUTO = 2
End Enum

Enum MsoSensitivityLabelError
	msoNoError = 0
	msoUserNotSignedIn = 1
End Enum

Class SensitivityLabelInitInfo
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get UserId() As String
	Property Let UserId(ByVal RHS As String)
	Attribute UserId.VB_UserMemId = 0
	Property Get SensitivityLabelsPolicyXml() As String
	Property Let SensitivityLabelsPolicyXml(ByVal RHS As String)
End Class

Class SensitivityLabelPolicy
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Function BeginInitialize() As String
	Attribute BeginInitialize.VB_UserMemId = 0
	Sub CompleteInitialize(ByVal SensitivityLabelInitInfo As SensitivityLabelInitInfo)
	Function CreateSensitivityLabelInitInfo() As SensitivityLabelInitInfo
	Property Get SensitivityLabelError() As MsoSensitivityLabelError
	Attribute SensitivityLabelError.VB_MemberFlags = "40"
End Class

Class LabelInfo
	Attribute Lib_Closed = True
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get LabelId() As String
	Property Let LabelId(ByVal RHS As String)
	Attribute LabelId.VB_UserMemId = 0
	Property Get LabelName() As String
	Property Let LabelName(ByVal RHS As String)
	Property Get AssignmentMethod() As MsoAssignmentMethod
	Property Let AssignmentMethod(ByVal RHS As MsoAssignmentMethod)
	Property Get Justification() As String
	Property Let Justification(ByVal RHS As String)
	Property Get IsEnabled() As Boolean
	Property Let IsEnabled(ByVal RHS As Boolean)
	Property Get SetDate() As String
	Property Let SetDate(ByVal RHS As String)
	Property Get SiteId() As String
	Property Let SiteId(ByVal RHS As String)
	Property Get ActionId() As String
	Property Let ActionId(ByVal RHS As String)
	Property Get ContentBits() As Long
	Property Let ContentBits(ByVal RHS As Long)
End Class

Alias ISensitivityLabel As SensitivityLabel

Class ISensitivityLabelEvents
End Class

Class [_SensitivityLabelEvents]
	Sub LabelChanged(ByVal OldLabelInfo As LabelInfo, ByVal NewLabelInfo As LabelInfo, ByVal HResult As Long, ByVal Context As Object)
End Class

Class SensitivityLabel
	Attribute Lib_Closed = True
	Event LabelChanged(ByVal OldLabelInfo As LabelInfo, ByVal NewLabelInfo As LabelInfo, ByVal HResult As Long, ByVal Context As Object)
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function GetLabel() As LabelInfo
	Sub SetLabel(ByVal LabelInfo As LabelInfo, ByVal Context As Object)
	Function CreateLabelInfo() As LabelInfo
	Property Get SensitivityLabelError() As MsoSensitivityLabelError
	Attribute SensitivityLabelError.VB_MemberFlags = "40"
End Class
