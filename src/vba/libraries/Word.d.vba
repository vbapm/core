' Written by `vba declare`
Attribute VB_Name = "Word"
Attribute Lib_Guid = "{00020905-0000-0000-C000-000000000046}"
Attribute Lib_Version = "8.7"
Attribute Lib_Closed = True

Enum WdMailSystem
	wdNoMailSystem = 0
	wdMAPI = 1
	wdPowerTalk = 2
	wdMAPIandPowerTalk = 3
End Enum

Enum WdTemplateType
	wdNormalTemplate = 0
	wdGlobalTemplate = 1
	wdAttachedTemplate = 2
End Enum

Enum WdContinue
	wdContinueDisabled = 0
	wdResetList = 1
	wdContinueList = 2
End Enum

Enum WdIMEMode
	wdIMEModeNoControl = 0
	wdIMEModeOn = 1
	wdIMEModeOff = 2
	wdIMEModeHiragana = 4
	wdIMEModeKatakana = 5
	wdIMEModeKatakanaHalf = 6
	wdIMEModeAlphaFull = 7
	wdIMEModeAlpha = 8
	wdIMEModeHangulFull = 9
	wdIMEModeHangul = 10
End Enum

Enum WdBaselineAlignment
	wdBaselineAlignTop = 0
	wdBaselineAlignCenter = 1
	wdBaselineAlignBaseline = 2
	wdBaselineAlignFarEast50 = 3
	wdBaselineAlignAuto = 4
End Enum

Enum WdIndexFilter
	wdIndexFilterNone = 0
	wdIndexFilterAiueo = 1
	wdIndexFilterAkasatana = 2
	wdIndexFilterChosung = 3
	wdIndexFilterLow = 4
	wdIndexFilterMedium = 5
	wdIndexFilterFull = 6
End Enum

Enum WdIndexSortBy
	wdIndexSortByStroke = 0
	wdIndexSortBySyllable = 1
End Enum

Enum WdJustificationMode
	wdJustificationModeExpand = 0
	wdJustificationModeCompress = 1
	wdJustificationModeCompressKana = 2
End Enum

Enum WdFarEastLineBreakLevel
	wdFarEastLineBreakLevelNormal = 0
	wdFarEastLineBreakLevelStrict = 1
	wdFarEastLineBreakLevelCustom = 2
End Enum

Enum WdMultipleWordConversionsMode
	wdHangulToHanja = 0
	wdHanjaToHangul = 1
End Enum

Enum WdColorIndex
	wdAuto = 0
	wdBlack = 1
	wdBlue = 2
	wdTurquoise = 3
	wdBrightGreen = 4
	wdPink = 5
	wdRed = 6
	wdYellow = 7
	wdWhite = 8
	wdDarkBlue = 9
	wdTeal = 10
	wdGreen = 11
	wdViolet = 12
	wdDarkRed = 13
	wdDarkYellow = 14
	wdGray50 = 15
	wdGray25 = 16
	wdClassicRed = 17
	wdClassicBlue = 18
	wdByAuthor = -1
	wdNoHighlight = 0
End Enum

Enum WdTextureIndex
	wdTextureNone = 0
	wdTexture2Pt5Percent = 25
	wdTexture5Percent = 50
	wdTexture7Pt5Percent = 75
	wdTexture10Percent = 100
	wdTexture12Pt5Percent = 125
	wdTexture15Percent = 150
	wdTexture17Pt5Percent = 175
	wdTexture20Percent = 200
	wdTexture22Pt5Percent = 225
	wdTexture25Percent = 250
	wdTexture27Pt5Percent = 275
	wdTexture30Percent = 300
	wdTexture32Pt5Percent = 325
	wdTexture35Percent = 350
	wdTexture37Pt5Percent = 375
	wdTexture40Percent = 400
	wdTexture42Pt5Percent = 425
	wdTexture45Percent = 450
	wdTexture47Pt5Percent = 475
	wdTexture50Percent = 500
	wdTexture52Pt5Percent = 525
	wdTexture55Percent = 550
	wdTexture57Pt5Percent = 575
	wdTexture60Percent = 600
	wdTexture62Pt5Percent = 625
	wdTexture65Percent = 650
	wdTexture67Pt5Percent = 675
	wdTexture70Percent = 700
	wdTexture72Pt5Percent = 725
	wdTexture75Percent = 750
	wdTexture77Pt5Percent = 775
	wdTexture80Percent = 800
	wdTexture82Pt5Percent = 825
	wdTexture85Percent = 850
	wdTexture87Pt5Percent = 875
	wdTexture90Percent = 900
	wdTexture92Pt5Percent = 925
	wdTexture95Percent = 950
	wdTexture97Pt5Percent = 975
	wdTextureSolid = 1000
	wdTextureDarkHorizontal = -1
	wdTextureDarkVertical = -2
	wdTextureDarkDiagonalDown = -3
	wdTextureDarkDiagonalUp = -4
	wdTextureDarkCross = -5
	wdTextureDarkDiagonalCross = -6
	wdTextureHorizontal = -7
	wdTextureVertical = -8
	wdTextureDiagonalDown = -9
	wdTextureDiagonalUp = -10
	wdTextureCross = -11
	wdTextureDiagonalCross = -12
End Enum

Enum WdUnderline
	wdUnderlineNone = 0
	wdUnderlineSingle = 1
	wdUnderlineWords = 2
	wdUnderlineDouble = 3
	wdUnderlineDotted = 4
	wdUnderlineThick = 6
	wdUnderlineDash = 7
	wdUnderlineDotDash = 9
	wdUnderlineDotDotDash = 10
	wdUnderlineWavy = 11
	wdUnderlineWavyHeavy = 27
	wdUnderlineDottedHeavy = 20
	wdUnderlineDashHeavy = 23
	wdUnderlineDotDashHeavy = 25
	wdUnderlineDotDotDashHeavy = 26
	wdUnderlineDashLong = 39
	wdUnderlineDashLongHeavy = 55
	wdUnderlineWavyDouble = 43
End Enum

Enum WdEmphasisMark
	wdEmphasisMarkNone = 0
	wdEmphasisMarkOverSolidCircle = 1
	wdEmphasisMarkOverComma = 2
	wdEmphasisMarkOverWhiteCircle = 3
	wdEmphasisMarkUnderSolidCircle = 4
End Enum

Enum WdInternationalIndex
	wdListSeparator = 17
	wdDecimalSeparator = 18
	wdThousandsSeparator = 19
	wdCurrencyCode = 20
	wd24HourClock = 21
	wdInternationalAM = 22
	wdInternationalPM = 23
	wdTimeSeparator = 24
	wdDateSeparator = 25
	wdProductLanguageID = 26
End Enum

Enum WdAutoMacros
	wdAutoExec = 0
	wdAutoNew = 1
	wdAutoOpen = 2
	wdAutoClose = 3
	wdAutoExit = 4
	wdAutoSync = 5
End Enum

Enum WdCaptionPosition
	wdCaptionPositionAbove = 0
	wdCaptionPositionBelow = 1
End Enum

Enum WdCountry
	wdUS = 1
	wdCanada = 2
	wdLatinAmerica = 3
	wdNetherlands = 31
	wdFrance = 33
	wdSpain = 34
	wdItaly = 39
	wdUK = 44
	wdDenmark = 45
	wdSweden = 46
	wdNorway = 47
	wdGermany = 49
	wdPeru = 51
	wdMexico = 52
	wdArgentina = 54
	wdBrazil = 55
	wdChile = 56
	wdVenezuela = 58
	wdJapan = 81
	wdTaiwan = 886
	wdChina = 86
	wdKorea = 82
	wdFinland = 358
	wdIceland = 354
End Enum

Enum WdHeadingSeparator
	wdHeadingSeparatorNone = 0
	wdHeadingSeparatorBlankLine = 1
	wdHeadingSeparatorLetter = 2
	wdHeadingSeparatorLetterLow = 3
	wdHeadingSeparatorLetterFull = 4
End Enum

Enum WdSeparatorType
	wdSeparatorHyphen = 0
	wdSeparatorPeriod = 1
	wdSeparatorColon = 2
	wdSeparatorEmDash = 3
	wdSeparatorEnDash = 4
End Enum

Enum WdPageNumberAlignment
	wdAlignPageNumberLeft = 0
	wdAlignPageNumberCenter = 1
	wdAlignPageNumberRight = 2
	wdAlignPageNumberInside = 3
	wdAlignPageNumberOutside = 4
End Enum

Enum WdBorderType
	wdBorderTop = -1
	wdBorderLeft = -2
	wdBorderBottom = -3
	wdBorderRight = -4
	wdBorderHorizontal = -5
	wdBorderVertical = -6
	wdBorderDiagonalDown = -7
	wdBorderDiagonalUp = -8
End Enum

Enum WdBorderTypeHID
	emptyenum = 0
End Enum

Enum WdFramePosition
	wdFrameTop = -999999
	wdFrameLeft = -999998
	wdFrameBottom = -999997
	wdFrameRight = -999996
	wdFrameCenter = -999995
	wdFrameInside = -999994
	wdFrameOutside = -999993
End Enum

Enum WdAnimation
	wdAnimationNone = 0
	wdAnimationLasVegasLights = 1
	wdAnimationBlinkingBackground = 2
	wdAnimationSparkleText = 3
	wdAnimationMarchingBlackAnts = 4
	wdAnimationMarchingRedAnts = 5
	wdAnimationShimmer = 6
End Enum

Enum WdCharacterCase
	wdNextCase = -1
	wdLowerCase = 0
	wdUpperCase = 1
	wdTitleWord = 2
	wdTitleSentence = 4
	wdToggleCase = 5
	wdHalfWidth = 6
	wdFullWidth = 7
	wdKatakana = 8
	wdHiragana = 9
End Enum

Enum WdCharacterCaseHID
	emptyenum = 0
End Enum

Enum WdSummaryMode
	wdSummaryModeHighlight = 0
	wdSummaryModeHideAllButSummary = 1
	wdSummaryModeInsert = 2
	wdSummaryModeCreateNew = 3
End Enum

Enum WdSummaryLength
	wd10Sentences = -2
	wd20Sentences = -3
	wd100Words = -4
	wd500Words = -5
	wd10Percent = -6
	wd25Percent = -7
	wd50Percent = -8
	wd75Percent = -9
End Enum

Enum WdStyleType
	wdStyleTypeParagraph = 1
	wdStyleTypeCharacter = 2
	wdStyleTypeTable = 3
	wdStyleTypeList = 4
	wdStyleTypeParagraphOnly = 5
	wdStyleTypeLinked = 6
End Enum

Enum WdUnits
	wdCharacter = 1
	wdWord = 2
	wdSentence = 3
	wdParagraph = 4
	wdLine = 5
	wdStory = 6
	wdScreen = 7
	wdSection = 8
	wdColumn = 9
	wdRow = 10
	wdWindow = 11
	wdCell = 12
	wdCharacterFormatting = 13
	wdParagraphFormatting = 14
	wdTable = 15
	wdItem = 16
End Enum

Enum WdGoToItem
	wdGoToBookmark = -1
	wdGoToSection = 0
	wdGoToPage = 1
	wdGoToTable = 2
	wdGoToLine = 3
	wdGoToFootnote = 4
	wdGoToEndnote = 5
	wdGoToComment = 6
	wdGoToField = 7
	wdGoToGraphic = 8
	wdGoToObject = 9
	wdGoToEquation = 10
	wdGoToHeading = 11
	wdGoToPercent = 12
	wdGoToSpellingError = 13
	wdGoToGrammaticalError = 14
	wdGoToProofreadingError = 15
End Enum

Enum WdGoToDirection
	wdGoToFirst = 1
	wdGoToLast = -1
	wdGoToNext = 2
	wdGoToRelative = 2
	wdGoToPrevious = 3
	wdGoToAbsolute = 1
End Enum

Enum WdCollapseDirection
	wdCollapseStart = 1
	wdCollapseEnd = 0
End Enum

Enum WdRowHeightRule
	wdRowHeightAuto = 0
	wdRowHeightAtLeast = 1
	wdRowHeightExactly = 2
End Enum

Enum WdFrameSizeRule
	wdFrameAuto = 0
	wdFrameAtLeast = 1
	wdFrameExact = 2
End Enum

Enum WdInsertCells
	wdInsertCellsShiftRight = 0
	wdInsertCellsShiftDown = 1
	wdInsertCellsEntireRow = 2
	wdInsertCellsEntireColumn = 3
End Enum

Enum WdDeleteCells
	wdDeleteCellsShiftLeft = 0
	wdDeleteCellsShiftUp = 1
	wdDeleteCellsEntireRow = 2
	wdDeleteCellsEntireColumn = 3
End Enum

Enum WdListApplyTo
	wdListApplyToWholeList = 0
	wdListApplyToThisPointForward = 1
	wdListApplyToSelection = 2
End Enum

Enum WdAlertLevel
	wdAlertsNone = 0
	wdAlertsMessageBox = -2
	wdAlertsAll = -1
End Enum

Enum WdCursorType
	wdCursorWait = 0
	wdCursorIBeam = 1
	wdCursorNormal = 2
	wdCursorNorthwestArrow = 3
End Enum

Enum WdEnableCancelKey
	wdCancelDisabled = 0
	wdCancelInterrupt = 1
End Enum

Enum WdRulerStyle
	wdAdjustNone = 0
	wdAdjustProportional = 1
	wdAdjustFirstColumn = 2
	wdAdjustSameWidth = 3
End Enum

Enum WdParagraphAlignment
	wdAlignParagraphLeft = 0
	wdAlignParagraphCenter = 1
	wdAlignParagraphRight = 2
	wdAlignParagraphJustify = 3
	wdAlignParagraphDistribute = 4
	wdAlignParagraphJustifyMed = 5
	wdAlignParagraphJustifyHi = 7
	wdAlignParagraphJustifyLow = 8
	wdAlignParagraphThaiJustify = 9
End Enum

Enum WdParagraphAlignmentHID
	emptyenum = 0
End Enum

Enum WdListLevelAlignment
	wdListLevelAlignLeft = 0
	wdListLevelAlignCenter = 1
	wdListLevelAlignRight = 2
End Enum

Enum WdRowAlignment
	wdAlignRowLeft = 0
	wdAlignRowCenter = 1
	wdAlignRowRight = 2
End Enum

Enum WdTabAlignment
	wdAlignTabLeft = 0
	wdAlignTabCenter = 1
	wdAlignTabRight = 2
	wdAlignTabDecimal = 3
	wdAlignTabBar = 4
	wdAlignTabList = 6
End Enum

Enum WdVerticalAlignment
	wdAlignVerticalTop = 0
	wdAlignVerticalCenter = 1
	wdAlignVerticalJustify = 2
	wdAlignVerticalBottom = 3
End Enum

Enum WdCellVerticalAlignment
	wdCellAlignVerticalTop = 0
	wdCellAlignVerticalCenter = 1
	wdCellAlignVerticalBottom = 3
End Enum

Enum WdTrailingCharacter
	wdTrailingTab = 0
	wdTrailingSpace = 1
	wdTrailingNone = 2
End Enum

Enum WdListGalleryType
	wdBulletGallery = 1
	wdNumberGallery = 2
	wdOutlineNumberGallery = 3
End Enum

Enum WdListNumberStyle
	wdListNumberStyleArabic = 0
	wdListNumberStyleUppercaseRoman = 1
	wdListNumberStyleLowercaseRoman = 2
	wdListNumberStyleUppercaseLetter = 3
	wdListNumberStyleLowercaseLetter = 4
	wdListNumberStyleOrdinal = 5
	wdListNumberStyleCardinalText = 6
	wdListNumberStyleOrdinalText = 7
	wdListNumberStyleKanji = 10
	wdListNumberStyleKanjiDigit = 11
	wdListNumberStyleAiueoHalfWidth = 12
	wdListNumberStyleIrohaHalfWidth = 13
	wdListNumberStyleArabicFullWidth = 14
	wdListNumberStyleKanjiTraditional = 16
	wdListNumberStyleKanjiTraditional2 = 17
	wdListNumberStyleNumberInCircle = 18
	wdListNumberStyleAiueo = 20
	wdListNumberStyleIroha = 21
	wdListNumberStyleArabicLZ = 22
	wdListNumberStyleBullet = 23
	wdListNumberStyleGanada = 24
	wdListNumberStyleChosung = 25
	wdListNumberStyleGBNum1 = 26
	wdListNumberStyleGBNum2 = 27
	wdListNumberStyleGBNum3 = 28
	wdListNumberStyleGBNum4 = 29
	wdListNumberStyleZodiac1 = 30
	wdListNumberStyleZodiac2 = 31
	wdListNumberStyleZodiac3 = 32
	wdListNumberStyleTradChinNum1 = 33
	wdListNumberStyleTradChinNum2 = 34
	wdListNumberStyleTradChinNum3 = 35
	wdListNumberStyleTradChinNum4 = 36
	wdListNumberStyleSimpChinNum1 = 37
	wdListNumberStyleSimpChinNum2 = 38
	wdListNumberStyleSimpChinNum3 = 39
	wdListNumberStyleSimpChinNum4 = 40
	wdListNumberStyleHanjaRead = 41
	wdListNumberStyleHanjaReadDigit = 42
	wdListNumberStyleHangul = 43
	wdListNumberStyleHanja = 44
	wdListNumberStyleHebrew1 = 45
	wdListNumberStyleArabic1 = 46
	wdListNumberStyleHebrew2 = 47
	wdListNumberStyleArabic2 = 48
	wdListNumberStyleHindiLetter1 = 49
	wdListNumberStyleHindiLetter2 = 50
	wdListNumberStyleHindiArabic = 51
	wdListNumberStyleHindiCardinalText = 52
	wdListNumberStyleThaiLetter = 53
	wdListNumberStyleThaiArabic = 54
	wdListNumberStyleThaiCardinalText = 55
	wdListNumberStyleVietCardinalText = 56
	wdListNumberStyleLowercaseRussian = 58
	wdListNumberStyleUppercaseRussian = 59
	wdListNumberStyleLowercaseGreek = 60
	wdListNumberStyleUppercaseGreek = 61
	wdListNumberStyleArabicLZ2 = 62
	wdListNumberStyleArabicLZ3 = 63
	wdListNumberStyleArabicLZ4 = 64
	wdListNumberStyleLowercaseTurkish = 65
	wdListNumberStyleUppercaseTurkish = 66
	wdListNumberStyleLowercaseBulgarian = 67
	wdListNumberStyleUppercaseBulgarian = 68
	wdListNumberStylePictureBullet = 249
	wdListNumberStyleLegal = 253
	wdListNumberStyleLegalLZ = 254
	wdListNumberStyleNone = 255
End Enum

Enum WdListNumberStyleHID
	emptyenum = 0
End Enum

Enum WdNoteNumberStyle
	wdNoteNumberStyleArabic = 0
	wdNoteNumberStyleUppercaseRoman = 1
	wdNoteNumberStyleLowercaseRoman = 2
	wdNoteNumberStyleUppercaseLetter = 3
	wdNoteNumberStyleLowercaseLetter = 4
	wdNoteNumberStyleSymbol = 9
	wdNoteNumberStyleArabicFullWidth = 14
	wdNoteNumberStyleKanji = 10
	wdNoteNumberStyleKanjiDigit = 11
	wdNoteNumberStyleKanjiTraditional = 16
	wdNoteNumberStyleNumberInCircle = 18
	wdNoteNumberStyleHanjaRead = 41
	wdNoteNumberStyleHanjaReadDigit = 42
	wdNoteNumberStyleTradChinNum1 = 33
	wdNoteNumberStyleTradChinNum2 = 34
	wdNoteNumberStyleSimpChinNum1 = 37
	wdNoteNumberStyleSimpChinNum2 = 38
	wdNoteNumberStyleHebrewLetter1 = 45
	wdNoteNumberStyleArabicLetter1 = 46
	wdNoteNumberStyleHebrewLetter2 = 47
	wdNoteNumberStyleArabicLetter2 = 48
	wdNoteNumberStyleHindiLetter1 = 49
	wdNoteNumberStyleHindiLetter2 = 50
	wdNoteNumberStyleHindiArabic = 51
	wdNoteNumberStyleHindiCardinalText = 52
	wdNoteNumberStyleThaiLetter = 53
	wdNoteNumberStyleThaiArabic = 54
	wdNoteNumberStyleThaiCardinalText = 55
	wdNoteNumberStyleVietCardinalText = 56
End Enum

Enum WdNoteNumberStyleHID
	emptyenum = 0
End Enum

Enum WdCaptionNumberStyle
	wdCaptionNumberStyleArabic = 0
	wdCaptionNumberStyleUppercaseRoman = 1
	wdCaptionNumberStyleLowercaseRoman = 2
	wdCaptionNumberStyleUppercaseLetter = 3
	wdCaptionNumberStyleLowercaseLetter = 4
	wdCaptionNumberStyleArabicFullWidth = 14
	wdCaptionNumberStyleKanji = 10
	wdCaptionNumberStyleKanjiDigit = 11
	wdCaptionNumberStyleKanjiTraditional = 16
	wdCaptionNumberStyleNumberInCircle = 18
	wdCaptionNumberStyleGanada = 24
	wdCaptionNumberStyleChosung = 25
	wdCaptionNumberStyleZodiac1 = 30
	wdCaptionNumberStyleZodiac2 = 31
	wdCaptionNumberStyleHanjaRead = 41
	wdCaptionNumberStyleHanjaReadDigit = 42
	wdCaptionNumberStyleTradChinNum2 = 34
	wdCaptionNumberStyleTradChinNum3 = 35
	wdCaptionNumberStyleSimpChinNum2 = 38
	wdCaptionNumberStyleSimpChinNum3 = 39
	wdCaptionNumberStyleHebrewLetter1 = 45
	wdCaptionNumberStyleArabicLetter1 = 46
	wdCaptionNumberStyleHebrewLetter2 = 47
	wdCaptionNumberStyleArabicLetter2 = 48
	wdCaptionNumberStyleHindiLetter1 = 49
	wdCaptionNumberStyleHindiLetter2 = 50
	wdCaptionNumberStyleHindiArabic = 51
	wdCaptionNumberStyleHindiCardinalText = 52
	wdCaptionNumberStyleThaiLetter = 53
	wdCaptionNumberStyleThaiArabic = 54
	wdCaptionNumberStyleThaiCardinalText = 55
	wdCaptionNumberStyleVietCardinalText = 56
End Enum

Enum WdCaptionNumberStyleHID
	emptyenum = 0
End Enum

Enum WdPageNumberStyle
	wdPageNumberStyleArabic = 0
	wdPageNumberStyleUppercaseRoman = 1
	wdPageNumberStyleLowercaseRoman = 2
	wdPageNumberStyleUppercaseLetter = 3
	wdPageNumberStyleLowercaseLetter = 4
	wdPageNumberStyleArabicFullWidth = 14
	wdPageNumberStyleKanji = 10
	wdPageNumberStyleKanjiDigit = 11
	wdPageNumberStyleKanjiTraditional = 16
	wdPageNumberStyleNumberInCircle = 18
	wdPageNumberStyleHanjaRead = 41
	wdPageNumberStyleHanjaReadDigit = 42
	wdPageNumberStyleTradChinNum1 = 33
	wdPageNumberStyleTradChinNum2 = 34
	wdPageNumberStyleSimpChinNum1 = 37
	wdPageNumberStyleSimpChinNum2 = 38
	wdPageNumberStyleHebrewLetter1 = 45
	wdPageNumberStyleArabicLetter1 = 46
	wdPageNumberStyleHebrewLetter2 = 47
	wdPageNumberStyleArabicLetter2 = 48
	wdPageNumberStyleHindiLetter1 = 49
	wdPageNumberStyleHindiLetter2 = 50
	wdPageNumberStyleHindiArabic = 51
	wdPageNumberStyleHindiCardinalText = 52
	wdPageNumberStyleThaiLetter = 53
	wdPageNumberStyleThaiArabic = 54
	wdPageNumberStyleThaiCardinalText = 55
	wdPageNumberStyleVietCardinalText = 56
	wdPageNumberStyleNumberInDash = 57
End Enum

Enum WdPageNumberStyleHID
	emptyenum = 0
End Enum

Enum WdStatistic
	wdStatisticWords = 0
	wdStatisticLines = 1
	wdStatisticPages = 2
	wdStatisticCharacters = 3
	wdStatisticParagraphs = 4
	wdStatisticCharactersWithSpaces = 5
	wdStatisticFarEastCharacters = 6
End Enum

Enum WdStatisticHID
	emptyenum = 0
End Enum

Enum WdBuiltInProperty
	wdPropertyTitle = 1
	wdPropertySubject = 2
	wdPropertyAuthor = 3
	wdPropertyKeywords = 4
	wdPropertyComments = 5
	wdPropertyTemplate = 6
	wdPropertyLastAuthor = 7
	wdPropertyRevision = 8
	wdPropertyAppName = 9
	wdPropertyTimeLastPrinted = 10
	wdPropertyTimeCreated = 11
	wdPropertyTimeLastSaved = 12
	wdPropertyVBATotalEdit = 13
	wdPropertyPages = 14
	wdPropertyWords = 15
	wdPropertyCharacters = 16
	wdPropertySecurity = 17
	wdPropertyCategory = 18
	wdPropertyFormat = 19
	wdPropertyManager = 20
	wdPropertyCompany = 21
	wdPropertyBytes = 22
	wdPropertyLines = 23
	wdPropertyParas = 24
	wdPropertySlides = 25
	wdPropertyNotes = 26
	wdPropertyHiddenSlides = 27
	wdPropertyMMClips = 28
	wdPropertyHyperlinkBase = 29
	wdPropertyCharsWSpaces = 30
End Enum

Enum WdLineSpacing
	wdLineSpaceSingle = 0
	wdLineSpace1pt5 = 1
	wdLineSpaceDouble = 2
	wdLineSpaceAtLeast = 3
	wdLineSpaceExactly = 4
	wdLineSpaceMultiple = 5
End Enum

Enum WdNumberType
	wdNumberParagraph = 1
	wdNumberListNum = 2
	wdNumberAllNumbers = 3
End Enum

Enum WdListType
	wdListNoNumbering = 0
	wdListListNumOnly = 1
	wdListBullet = 2
	wdListSimpleNumbering = 3
	wdListOutlineNumbering = 4
	wdListMixedNumbering = 5
	wdListPictureBullet = 6
End Enum

Enum WdStoryType
	wdMainTextStory = 1
	wdFootnotesStory = 2
	wdEndnotesStory = 3
	wdCommentsStory = 4
	wdTextFrameStory = 5
	wdEvenPagesHeaderStory = 6
	wdPrimaryHeaderStory = 7
	wdEvenPagesFooterStory = 8
	wdPrimaryFooterStory = 9
	wdFirstPageHeaderStory = 10
	wdFirstPageFooterStory = 11
	wdFootnoteSeparatorStory = 12
	wdFootnoteContinuationSeparatorStory = 13
	wdFootnoteContinuationNoticeStory = 14
	wdEndnoteSeparatorStory = 15
	wdEndnoteContinuationSeparatorStory = 16
	wdEndnoteContinuationNoticeStory = 17
End Enum

Enum WdSaveFormat
	wdFormatDocument = 0
	wdFormatDocument97 = 0
	wdFormatTemplate = 1
	wdFormatTemplate97 = 1
	wdFormatText = 2
	wdFormatTextLineBreaks = 3
	wdFormatDOSText = 4
	wdFormatDOSTextLineBreaks = 5
	wdFormatRTF = 6
	wdFormatUnicodeText = 7
	wdFormatEncodedText = 7
	wdFormatHTML = 8
	wdFormatWebArchive = 9
	wdFormatFilteredHTML = 10
	wdFormatXML = 11
	wdFormatXMLDocument = 12
	wdFormatXMLDocumentMacroEnabled = 13
	wdFormatXMLTemplate = 14
	wdFormatXMLTemplateMacroEnabled = 15
	wdFormatDocumentDefault = 16
	wdFormatPDF = 17
	wdFormatXPS = 18
	wdFormatFlatXML = 19
	wdFormatFlatXMLMacroEnabled = 20
	wdFormatFlatXMLTemplate = 21
	wdFormatFlatXMLTemplateMacroEnabled = 22
	wdFormatOpenDocumentText = 23
	wdFormatStrictOpenXMLDocument = 24
End Enum

Enum WdOpenFormat
	wdOpenFormatAuto = 0
	wdOpenFormatDocument = 1
	wdOpenFormatTemplate = 2
	wdOpenFormatRTF = 3
	wdOpenFormatText = 4
	wdOpenFormatUnicodeText = 5
	wdOpenFormatEncodedText = 5
	wdOpenFormatAllWord = 6
	wdOpenFormatWebPages = 7
	wdOpenFormatXML = 8
	wdOpenFormatXMLDocument = 9
	wdOpenFormatXMLDocumentMacroEnabled = 10
	wdOpenFormatXMLTemplate = 11
	wdOpenFormatXMLTemplateMacroEnabled = 12
	wdOpenFormatDocument97 = 1
	wdOpenFormatTemplate97 = 2
	wdOpenFormatAllWordTemplates = 13
	wdOpenFormatXMLDocumentSerialized = 14
	wdOpenFormatXMLDocumentMacroEnabledSerialized = 15
	wdOpenFormatXMLTemplateSerialized = 16
	wdOpenFormatXMLTemplateMacroEnabledSerialized = 17
	wdOpenFormatOpenDocumentText = 18
End Enum

Enum WdHeaderFooterIndex
	wdHeaderFooterPrimary = 1
	wdHeaderFooterFirstPage = 2
	wdHeaderFooterEvenPages = 3
End Enum

Enum WdTocFormat
	wdTOCTemplate = 0
	wdTOCClassic = 1
	wdTOCDistinctive = 2
	wdTOCFancy = 3
	wdTOCModern = 4
	wdTOCFormal = 5
	wdTOCSimple = 6
End Enum

Enum WdTofFormat
	wdTOFTemplate = 0
	wdTOFClassic = 1
	wdTOFDistinctive = 2
	wdTOFCentered = 3
	wdTOFFormal = 4
	wdTOFSimple = 5
End Enum

Enum WdToaFormat
	wdTOATemplate = 0
	wdTOAClassic = 1
	wdTOADistinctive = 2
	wdTOAFormal = 3
	wdTOASimple = 4
End Enum

Enum WdLineStyle
	wdLineStyleNone = 0
	wdLineStyleSingle = 1
	wdLineStyleDot = 2
	wdLineStyleDashSmallGap = 3
	wdLineStyleDashLargeGap = 4
	wdLineStyleDashDot = 5
	wdLineStyleDashDotDot = 6
	wdLineStyleDouble = 7
	wdLineStyleTriple = 8
	wdLineStyleThinThickSmallGap = 9
	wdLineStyleThickThinSmallGap = 10
	wdLineStyleThinThickThinSmallGap = 11
	wdLineStyleThinThickMedGap = 12
	wdLineStyleThickThinMedGap = 13
	wdLineStyleThinThickThinMedGap = 14
	wdLineStyleThinThickLargeGap = 15
	wdLineStyleThickThinLargeGap = 16
	wdLineStyleThinThickThinLargeGap = 17
	wdLineStyleSingleWavy = 18
	wdLineStyleDoubleWavy = 19
	wdLineStyleDashDotStroked = 20
	wdLineStyleEmboss3D = 21
	wdLineStyleEngrave3D = 22
	wdLineStyleOutset = 23
	wdLineStyleInset = 24
End Enum

Enum WdLineWidth
	wdLineWidth025pt = 2
	wdLineWidth050pt = 4
	wdLineWidth075pt = 6
	wdLineWidth100pt = 8
	wdLineWidth150pt = 12
	wdLineWidth225pt = 18
	wdLineWidth300pt = 24
	wdLineWidth450pt = 36
	wdLineWidth600pt = 48
End Enum

Enum WdBreakType
	wdSectionBreakNextPage = 2
	wdSectionBreakContinuous = 3
	wdSectionBreakEvenPage = 4
	wdSectionBreakOddPage = 5
	wdLineBreak = 6
	wdPageBreak = 7
	wdColumnBreak = 8
	wdLineBreakClearLeft = 9
	wdLineBreakClearRight = 10
	wdTextWrappingBreak = 11
End Enum

Enum WdTabLeader
	wdTabLeaderSpaces = 0
	wdTabLeaderDots = 1
	wdTabLeaderDashes = 2
	wdTabLeaderLines = 3
	wdTabLeaderHeavy = 4
	wdTabLeaderMiddleDot = 5
End Enum

Enum WdTabLeaderHID
	emptyenum = 0
End Enum

Enum WdMeasurementUnits
	wdInches = 0
	wdCentimeters = 1
	wdMillimeters = 2
	wdPoints = 3
	wdPicas = 4
End Enum

Enum WdMeasurementUnitsHID
	emptyenum = 0
End Enum

Enum WdDropPosition
	wdDropNone = 0
	wdDropNormal = 1
	wdDropMargin = 2
End Enum

Enum WdNumberingRule
	wdRestartContinuous = 0
	wdRestartSection = 1
	wdRestartPage = 2
End Enum

Enum WdFootnoteLocation
	wdBottomOfPage = 0
	wdBeneathText = 1
End Enum

Enum WdEndnoteLocation
	wdEndOfSection = 0
	wdEndOfDocument = 1
End Enum

Enum WdSortSeparator
	wdSortSeparateByTabs = 0
	wdSortSeparateByCommas = 1
	wdSortSeparateByDefaultTableSeparator = 2
End Enum

Enum WdTableFieldSeparator
	wdSeparateByParagraphs = 0
	wdSeparateByTabs = 1
	wdSeparateByCommas = 2
	wdSeparateByDefaultListSeparator = 3
End Enum

Enum WdSortFieldType
	wdSortFieldAlphanumeric = 0
	wdSortFieldNumeric = 1
	wdSortFieldDate = 2
	wdSortFieldSyllable = 3
	wdSortFieldJapanJIS = 4
	wdSortFieldStroke = 5
	wdSortFieldKoreaKS = 6
End Enum

Enum WdSortFieldTypeHID
	emptyenum = 0
End Enum

Enum WdSortOrder
	wdSortOrderAscending = 0
	wdSortOrderDescending = 1
End Enum

Enum WdTableFormat
	wdTableFormatNone = 0
	wdTableFormatSimple1 = 1
	wdTableFormatSimple2 = 2
	wdTableFormatSimple3 = 3
	wdTableFormatClassic1 = 4
	wdTableFormatClassic2 = 5
	wdTableFormatClassic3 = 6
	wdTableFormatClassic4 = 7
	wdTableFormatColorful1 = 8
	wdTableFormatColorful2 = 9
	wdTableFormatColorful3 = 10
	wdTableFormatColumns1 = 11
	wdTableFormatColumns2 = 12
	wdTableFormatColumns3 = 13
	wdTableFormatColumns4 = 14
	wdTableFormatColumns5 = 15
	wdTableFormatGrid1 = 16
	wdTableFormatGrid2 = 17
	wdTableFormatGrid3 = 18
	wdTableFormatGrid4 = 19
	wdTableFormatGrid5 = 20
	wdTableFormatGrid6 = 21
	wdTableFormatGrid7 = 22
	wdTableFormatGrid8 = 23
	wdTableFormatList1 = 24
	wdTableFormatList2 = 25
	wdTableFormatList3 = 26
	wdTableFormatList4 = 27
	wdTableFormatList5 = 28
	wdTableFormatList6 = 29
	wdTableFormatList7 = 30
	wdTableFormatList8 = 31
	wdTableFormat3DEffects1 = 32
	wdTableFormat3DEffects2 = 33
	wdTableFormat3DEffects3 = 34
	wdTableFormatContemporary = 35
	wdTableFormatElegant = 36
	wdTableFormatProfessional = 37
	wdTableFormatSubtle1 = 38
	wdTableFormatSubtle2 = 39
	wdTableFormatWeb1 = 40
	wdTableFormatWeb2 = 41
	wdTableFormatWeb3 = 42
End Enum

Enum WdTableFormatApply
	wdTableFormatApplyBorders = 1
	wdTableFormatApplyShading = 2
	wdTableFormatApplyFont = 4
	wdTableFormatApplyColor = 8
	wdTableFormatApplyAutoFit = 16
	wdTableFormatApplyHeadingRows = 32
	wdTableFormatApplyLastRow = 64
	wdTableFormatApplyFirstColumn = 128
	wdTableFormatApplyLastColumn = 256
End Enum

Enum WdLanguageID
	wdLanguageNone = 0
	wdNoProofing = 1024
	wdAfrikaans = 1078
	wdAlbanian = 1052
	wdAmharic = 1118
	wdArabicAlgeria = 5121
	wdArabicBahrain = 15361
	wdArabicEgypt = 3073
	wdArabicIraq = 2049
	wdArabicJordan = 11265
	wdArabicKuwait = 13313
	wdArabicLebanon = 12289
	wdArabicLibya = 4097
	wdArabicMorocco = 6145
	wdArabicOman = 8193
	wdArabicQatar = 16385
	wdArabic = 1025
	wdArabicSyria = 10241
	wdArabicTunisia = 7169
	wdArabicUAE = 14337
	wdArabicYemen = 9217
	wdArmenian = 1067
	wdAssamese = 1101
	wdAzeriCyrillic = 2092
	wdAzeriLatin = 1068
	wdBasque = 1069
	wdByelorussian = 1059
	wdBengali = 1093
	wdBulgarian = 1026
	wdBurmese = 1109
	wdCatalan = 1027
	wdCherokee = 1116
	wdChineseHongKongSAR = 3076
	wdChineseMacaoSAR = 5124
	wdSimplifiedChinese = 2052
	wdChineseSingapore = 4100
	wdTraditionalChinese = 1028
	wdCroatian = 1050
	wdCzech = 1029
	wdDanish = 1030
	wdDivehi = 1125
	wdBelgianDutch = 2067
	wdDutch = 1043
	wdEdo = 1126
	wdEnglishAUS = 3081
	wdEnglishBelize = 10249
	wdEnglishCanadian = 4105
	wdEnglishCaribbean = 9225
	wdEnglishIreland = 6153
	wdEnglishJamaica = 8201
	wdEnglishNewZealand = 5129
	wdEnglishPhilippines = 13321
	wdEnglishSouthAfrica = 7177
	wdEnglishTrinidadTobago = 11273
	wdEnglishUK = 2057
	wdEnglishUS = 1033
	wdEnglishZimbabwe = 12297
	wdEnglishIndonesia = 14345
	wdEstonian = 1061
	wdFaeroese = 1080
	wdPersian = 1065
	wdFilipino = 1124
	wdFinnish = 1035
	wdFulfulde = 1127
	wdBelgianFrench = 2060
	wdFrenchCameroon = 11276
	wdFrenchCanadian = 3084
	wdFrenchCotedIvoire = 12300
	wdFrench = 1036
	wdFrenchLuxembourg = 5132
	wdFrenchMali = 13324
	wdFrenchMonaco = 6156
	wdFrenchReunion = 8204
	wdFrenchSenegal = 10252
	wdFrenchMorocco = 14348
	wdFrenchHaiti = 15372
	wdSwissFrench = 4108
	wdFrenchWestIndies = 7180
	wdFrenchCongoDRC = 9228
	wdFrisianNetherlands = 1122
	wdGaelicIreland = 2108
	wdGaelicScotland = 1084
	wdGalician = 1110
	wdGeorgian = 1079
	wdGermanAustria = 3079
	wdGerman = 1031
	wdGermanLiechtenstein = 5127
	wdGermanLuxembourg = 4103
	wdSwissGerman = 2055
	wdGreek = 1032
	wdGuarani = 1140
	wdGujarati = 1095
	wdHausa = 1128
	wdHawaiian = 1141
	wdHebrew = 1037
	wdHindi = 1081
	wdHungarian = 1038
	wdIbibio = 1129
	wdIcelandic = 1039
	wdIgbo = 1136
	wdIndonesian = 1057
	wdInuktitut = 1117
	wdItalian = 1040
	wdSwissItalian = 2064
	wdJapanese = 1041
	wdKannada = 1099
	wdKanuri = 1137
	wdKashmiri = 1120
	wdKazakh = 1087
	wdKhmer = 1107
	wdKirghiz = 1088
	wdKonkani = 1111
	wdKorean = 1042
	wdKyrgyz = 1088
	wdLao = 1108
	wdLatin = 1142
	wdLatvian = 1062
	wdLithuanian = 1063
	wdMacedonianFYROM = 1071
	wdMalaysian = 1086
	wdMalayBruneiDarussalam = 2110
	wdMalayalam = 1100
	wdMaltese = 1082
	wdManipuri = 1112
	wdMarathi = 1102
	wdMongolian = 1104
	wdNepali = 1121
	wdNorwegianBokmol = 1044
	wdNorwegianNynorsk = 2068
	wdOriya = 1096
	wdOromo = 1138
	wdPashto = 1123
	wdPolish = 1045
	wdPortugueseBrazil = 1046
	wdPortuguese = 2070
	wdPunjabi = 1094
	wdRhaetoRomanic = 1047
	wdRomanianMoldova = 2072
	wdRomanian = 1048
	wdRussianMoldova = 2073
	wdRussian = 1049
	wdSamiLappish = 1083
	wdSanskrit = 1103
	wdSerbianCyrillic = 3098
	wdSerbianLatin = 2074
	wdSinhalese = 1115
	wdSindhi = 1113
	wdSindhiPakistan = 2137
	wdSlovak = 1051
	wdSlovenian = 1060
	wdSomali = 1143
	wdSorbian = 1070
	wdSpanishArgentina = 11274
	wdSpanishBolivia = 16394
	wdSpanishChile = 13322
	wdSpanishColombia = 9226
	wdSpanishCostaRica = 5130
	wdSpanishDominicanRepublic = 7178
	wdSpanishEcuador = 12298
	wdSpanishElSalvador = 17418
	wdSpanishGuatemala = 4106
	wdSpanishHonduras = 18442
	wdMexicanSpanish = 2058
	wdSpanishNicaragua = 19466
	wdSpanishPanama = 6154
	wdSpanishParaguay = 15370
	wdSpanishPeru = 10250
	wdSpanishPuertoRico = 20490
	wdSpanishModernSort = 3082
	wdSpanish = 1034
	wdSpanishUruguay = 14346
	wdSpanishVenezuela = 8202
	wdSesotho = 1072
	wdSutu = 1072
	wdSwahili = 1089
	wdSwedishFinland = 2077
	wdSwedish = 1053
	wdSyriac = 1114
	wdTajik = 1064
	wdTamazight = 1119
	wdTamazightLatin = 2143
	wdTamil = 1097
	wdTatar = 1092
	wdTelugu = 1098
	wdThai = 1054
	wdTibetan = 1105
	wdTigrignaEthiopic = 1139
	wdTigrignaEritrea = 2163
	wdTsonga = 1073
	wdTswana = 1074
	wdTurkish = 1055
	wdTurkmen = 1090
	wdUkrainian = 1058
	wdUrdu = 1056
	wdUzbekCyrillic = 2115
	wdUzbekLatin = 1091
	wdVenda = 1075
	wdVietnamese = 1066
	wdWelsh = 1106
	wdXhosa = 1076
	wdYi = 1144
	wdYiddish = 1085
	wdYoruba = 1130
	wdZulu = 1077
End Enum

Enum WdFieldType
	wdFieldEmpty = -1
	wdFieldRef = 3
	wdFieldIndexEntry = 4
	wdFieldFootnoteRef = 5
	wdFieldSet = 6
	wdFieldIf = 7
	wdFieldIndex = 8
	wdFieldTOCEntry = 9
	wdFieldStyleRef = 10
	wdFieldRefDoc = 11
	wdFieldSequence = 12
	wdFieldTOC = 13
	wdFieldInfo = 14
	wdFieldTitle = 15
	wdFieldSubject = 16
	wdFieldAuthor = 17
	wdFieldKeyWord = 18
	wdFieldComments = 19
	wdFieldLastSavedBy = 20
	wdFieldCreateDate = 21
	wdFieldSaveDate = 22
	wdFieldPrintDate = 23
	wdFieldRevisionNum = 24
	wdFieldEditTime = 25
	wdFieldNumPages = 26
	wdFieldNumWords = 27
	wdFieldNumChars = 28
	wdFieldFileName = 29
	wdFieldTemplate = 30
	wdFieldDate = 31
	wdFieldTime = 32
	wdFieldPage = 33
	wdFieldExpression = 34
	wdFieldQuote = 35
	wdFieldInclude = 36
	wdFieldPageRef = 37
	wdFieldAsk = 38
	wdFieldFillIn = 39
	wdFieldData = 40
	wdFieldNext = 41
	wdFieldNextIf = 42
	wdFieldSkipIf = 43
	wdFieldMergeRec = 44
	wdFieldDDE = 45
	wdFieldDDEAuto = 46
	wdFieldGlossary = 47
	wdFieldPrint = 48
	wdFieldFormula = 49
	wdFieldGoToButton = 50
	wdFieldMacroButton = 51
	wdFieldAutoNumOutline = 52
	wdFieldAutoNumLegal = 53
	wdFieldAutoNum = 54
	wdFieldImport = 55
	wdFieldLink = 56
	wdFieldSymbol = 57
	wdFieldEmbed = 58
	wdFieldMergeField = 59
	wdFieldUserName = 60
	wdFieldUserInitials = 61
	wdFieldUserAddress = 62
	wdFieldBarCode = 63
	wdFieldDocVariable = 64
	wdFieldSection = 65
	wdFieldSectionPages = 66
	wdFieldIncludePicture = 67
	wdFieldIncludeText = 68
	wdFieldFileSize = 69
	wdFieldFormTextInput = 70
	wdFieldFormCheckBox = 71
	wdFieldNoteRef = 72
	wdFieldTOA = 73
	wdFieldTOAEntry = 74
	wdFieldMergeSeq = 75
	wdFieldPrivate = 77
	wdFieldDatabase = 78
	wdFieldAutoText = 79
	wdFieldCompare = 80
	wdFieldAddin = 81
	wdFieldSubscriber = 82
	wdFieldFormDropDown = 83
	wdFieldAdvance = 84
	wdFieldDocProperty = 85
	wdFieldOCX = 87
	wdFieldHyperlink = 88
	wdFieldAutoTextList = 89
	wdFieldListNum = 90
	wdFieldHTMLActiveX = 91
	wdFieldBidiOutline = 92
	wdFieldAddressBlock = 93
	wdFieldGreetingLine = 94
	wdFieldShape = 95
	wdFieldCitation = 96
	wdFieldBibliography = 97
	wdFieldMergeBarcode = 98
	wdFieldDisplayBarcode = 99
	wdFieldCopilot = 100
End Enum

Enum WdBuiltinStyle
	wdStyleNormal = -1
	wdStyleEnvelopeAddress = -37
	wdStyleEnvelopeReturn = -38
	wdStyleBodyText = -67
	wdStyleHeading1 = -2
	wdStyleHeading2 = -3
	wdStyleHeading3 = -4
	wdStyleHeading4 = -5
	wdStyleHeading5 = -6
	wdStyleHeading6 = -7
	wdStyleHeading7 = -8
	wdStyleHeading8 = -9
	wdStyleHeading9 = -10
	wdStyleIndex1 = -11
	wdStyleIndex2 = -12
	wdStyleIndex3 = -13
	wdStyleIndex4 = -14
	wdStyleIndex5 = -15
	wdStyleIndex6 = -16
	wdStyleIndex7 = -17
	wdStyleIndex8 = -18
	wdStyleIndex9 = -19
	wdStyleTOC1 = -20
	wdStyleTOC2 = -21
	wdStyleTOC3 = -22
	wdStyleTOC4 = -23
	wdStyleTOC5 = -24
	wdStyleTOC6 = -25
	wdStyleTOC7 = -26
	wdStyleTOC8 = -27
	wdStyleTOC9 = -28
	wdStyleNormalIndent = -29
	wdStyleFootnoteText = -30
	wdStyleCommentText = -31
	wdStyleHeader = -32
	wdStyleFooter = -33
	wdStyleIndexHeading = -34
	wdStyleCaption = -35
	wdStyleTableOfFigures = -36
	wdStyleFootnoteReference = -39
	wdStyleCommentReference = -40
	wdStyleLineNumber = -41
	wdStylePageNumber = -42
	wdStyleEndnoteReference = -43
	wdStyleEndnoteText = -44
	wdStyleTableOfAuthorities = -45
	wdStyleMacroText = -46
	wdStyleTOAHeading = -47
	wdStyleList = -48
	wdStyleListBullet = -49
	wdStyleListNumber = -50
	wdStyleList2 = -51
	wdStyleList3 = -52
	wdStyleList4 = -53
	wdStyleList5 = -54
	wdStyleListBullet2 = -55
	wdStyleListBullet3 = -56
	wdStyleListBullet4 = -57
	wdStyleListBullet5 = -58
	wdStyleListNumber2 = -59
	wdStyleListNumber3 = -60
	wdStyleListNumber4 = -61
	wdStyleListNumber5 = -62
	wdStyleTitle = -63
	wdStyleClosing = -64
	wdStyleSignature = -65
	wdStyleDefaultParagraphFont = -66
	wdStyleBodyTextIndent = -68
	wdStyleListContinue = -69
	wdStyleListContinue2 = -70
	wdStyleListContinue3 = -71
	wdStyleListContinue4 = -72
	wdStyleListContinue5 = -73
	wdStyleMessageHeader = -74
	wdStyleSubtitle = -75
	wdStyleSalutation = -76
	wdStyleDate = -77
	wdStyleBodyTextFirstIndent = -78
	wdStyleBodyTextFirstIndent2 = -79
	wdStyleNoteHeading = -80
	wdStyleBodyText2 = -81
	wdStyleBodyText3 = -82
	wdStyleBodyTextIndent2 = -83
	wdStyleBodyTextIndent3 = -84
	wdStyleBlockQuotation = -85
	wdStyleHyperlink = -86
	wdStyleHyperlinkFollowed = -87
	wdStyleStrong = -88
	wdStyleEmphasis = -89
	wdStyleNavPane = -90
	wdStylePlainText = -91
	wdStyleHtmlNormal = -95
	wdStyleHtmlAcronym = -96
	wdStyleHtmlAddress = -97
	wdStyleHtmlCite = -98
	wdStyleHtmlCode = -99
	wdStyleHtmlDfn = -100
	wdStyleHtmlKbd = -101
	wdStyleHtmlPre = -102
	wdStyleHtmlSamp = -103
	wdStyleHtmlTt = -104
	wdStyleHtmlVar = -105
	wdStyleNormalTable = -106
	wdStyleNormalObject = -158
	wdStyleTableLightShading = -159
	wdStyleTableLightList = -160
	wdStyleTableLightGrid = -161
	wdStyleTableMediumShading1 = -162
	wdStyleTableMediumShading2 = -163
	wdStyleTableMediumList1 = -164
	wdStyleTableMediumList2 = -165
	wdStyleTableMediumGrid1 = -166
	wdStyleTableMediumGrid2 = -167
	wdStyleTableMediumGrid3 = -168
	wdStyleTableDarkList = -169
	wdStyleTableColorfulShading = -170
	wdStyleTableColorfulList = -171
	wdStyleTableColorfulGrid = -172
	wdStyleTableLightShadingAccent1 = -173
	wdStyleTableLightListAccent1 = -174
	wdStyleTableLightGridAccent1 = -175
	wdStyleTableMediumShading1Accent1 = -176
	wdStyleTableMediumShading2Accent1 = -177
	wdStyleTableMediumList1Accent1 = -178
	wdStyleListParagraph = -180
	wdStyleQuote = -181
	wdStyleIntenseQuote = -182
	wdStyleSubtleEmphasis = -261
	wdStyleIntenseEmphasis = -262
	wdStyleSubtleReference = -263
	wdStyleIntenseReference = -264
	wdStyleBookTitle = -265
	wdStyleBibliography = -266
	wdStyleTocHeading = -267
End Enum

Enum WdWordDialogTab
	wdDialogToolsOptionsTabView = 204
	wdDialogToolsOptionsTabGeneral = 203
	wdDialogToolsOptionsTabEdit = 224
	wdDialogToolsOptionsTabPrint = 208
	wdDialogToolsOptionsTabSave = 209
	wdDialogToolsOptionsTabProofread = 211
	wdDialogToolsOptionsTabTrackChanges = 386
	wdDialogToolsOptionsTabUserInfo = 213
	wdDialogToolsOptionsTabCompatibility = 525
	wdDialogToolsOptionsTabTypography = 739
	wdDialogToolsOptionsTabFileLocations = 225
	wdDialogToolsOptionsTabFuzzy = 790
	wdDialogToolsOptionsTabHangulHanjaConversion = 786
	wdDialogToolsOptionsTabBidi = 1029
	wdDialogToolsOptionsTabSecurity = 1361
	wdDialogFilePageSetupTabMargins = 150000
	wdDialogFilePageSetupTabPaper = 150001
	wdDialogFilePageSetupTabLayout = 150003
	wdDialogFilePageSetupTabCharsLines = 150004
	wdDialogInsertSymbolTabSymbols = 200000
	wdDialogInsertSymbolTabSpecialCharacters = 200001
	wdDialogNoteOptionsTabAllFootnotes = 300000
	wdDialogNoteOptionsTabAllEndnotes = 300001
	wdDialogInsertIndexAndTablesTabIndex = 400000
	wdDialogInsertIndexAndTablesTabTableOfContents = 400001
	wdDialogInsertIndexAndTablesTabTableOfFigures = 400002
	wdDialogInsertIndexAndTablesTabTableOfAuthorities = 400003
	wdDialogOrganizerTabStyles = 500000
	wdDialogOrganizerTabAutoText = 500001
	wdDialogOrganizerTabCommandBars = 500002
	wdDialogOrganizerTabMacros = 500003
	wdDialogFormatFontTabFont = 600000
	wdDialogFormatFontTabCharacterSpacing = 600001
	wdDialogFormatFontTabAnimation = 600002
	wdDialogFormatBordersAndShadingTabBorders = 700000
	wdDialogFormatBordersAndShadingTabPageBorder = 700001
	wdDialogFormatBordersAndShadingTabShading = 700002
	wdDialogToolsEnvelopesAndLabelsTabEnvelopes = 800000
	wdDialogToolsEnvelopesAndLabelsTabLabels = 800001
	wdDialogFormatParagraphTabIndentsAndSpacing = 1000000
	wdDialogFormatParagraphTabTextFlow = 1000001
	wdDialogFormatParagraphTabTeisai = 1000002
	wdDialogFormatDrawingObjectTabColorsAndLines = 1200000
	wdDialogFormatDrawingObjectTabSize = 1200001
	wdDialogFormatDrawingObjectTabPosition = 1200002
	wdDialogFormatDrawingObjectTabWrapping = 1200003
	wdDialogFormatDrawingObjectTabPicture = 1200004
	wdDialogFormatDrawingObjectTabTextbox = 1200005
	wdDialogFormatDrawingObjectTabWeb = 1200006
	wdDialogFormatDrawingObjectTabHR = 1200007
	wdDialogToolsAutoCorrectExceptionsTabFirstLetter = 1400000
	wdDialogToolsAutoCorrectExceptionsTabInitialCaps = 1400001
	wdDialogToolsAutoCorrectExceptionsTabHangulAndAlphabet = 1400002
	wdDialogToolsAutoCorrectExceptionsTabIac = 1400003
	wdDialogFormatBulletsAndNumberingTabBulleted = 1500000
	wdDialogFormatBulletsAndNumberingTabNumbered = 1500001
	wdDialogFormatBulletsAndNumberingTabOutlineNumbered = 1500002
	wdDialogLetterWizardTabLetterFormat = 1600000
	wdDialogLetterWizardTabRecipientInfo = 1600001
	wdDialogLetterWizardTabOtherElements = 1600002
	wdDialogLetterWizardTabSenderInfo = 1600003
	wdDialogToolsAutoManagerTabAutoCorrect = 1700000
	wdDialogToolsAutoManagerTabAutoFormatAsYouType = 1700001
	wdDialogToolsAutoManagerTabAutoText = 1700002
	wdDialogToolsAutoManagerTabAutoFormat = 1700003
	wdDialogToolsAutoManagerTabSmartTags = 1700004
	wdDialogTablePropertiesTabTable = 1800000
	wdDialogTablePropertiesTabRow = 1800001
	wdDialogTablePropertiesTabColumn = 1800002
	wdDialogTablePropertiesTabCell = 1800003
	wdDialogEmailOptionsTabSignature = 1900000
	wdDialogEmailOptionsTabStationary = 1900001
	wdDialogEmailOptionsTabQuoting = 1900002
	wdDialogWebOptionsBrowsers = 2000000
	wdDialogWebOptionsGeneral = 2000000
	wdDialogWebOptionsFiles = 2000001
	wdDialogWebOptionsPictures = 2000002
	wdDialogWebOptionsEncoding = 2000003
	wdDialogWebOptionsFonts = 2000004
	wdDialogToolsOptionsTabAcetate = 1266
	wdDialogTemplates = 2100000
	wdDialogTemplatesXMLSchema = 2100001
	wdDialogTemplatesXMLExpansionPacks = 2100002
	wdDialogTemplatesLinkedCSS = 2100003
	wdDialogStyleManagementTabEdit = 2200000
	wdDialogStyleManagementTabRecommend = 2200001
	wdDialogStyleManagementTabRestrict = 2200002
End Enum

Enum WdWordDialogTabHID
	wdDialogFilePageSetupTabPaperSize = 150001
	wdDialogFilePageSetupTabPaperSource = 150002
End Enum

Enum WdWordDialog
	wdDialogHelpAbout = 9
	wdDialogHelpWordPerfectHelp = 10
	wdDialogDocumentStatistics = 78
	wdDialogFileNew = 79
	wdDialogFileOpen = 80
	wdDialogMailMergeOpenDataSource = 81
	wdDialogMailMergeOpenHeaderSource = 82
	wdDialogFileSaveAs = 84
	wdDialogFileSummaryInfo = 86
	wdDialogToolsTemplates = 87
	wdDialogFilePrint = 88
	wdDialogFilePrintSetup = 97
	wdDialogFileFind = 99
	wdDialogFormatAddrFonts = 103
	wdDialogEditPasteSpecial = 111
	wdDialogEditFind = 112
	wdDialogEditReplace = 117
	wdDialogEditStyle = 120
	wdDialogEditLinks = 124
	wdDialogEditObject = 125
	wdDialogTableToText = 128
	wdDialogTextToTable = 127
	wdDialogTableInsertTable = 129
	wdDialogTableInsertCells = 130
	wdDialogTableInsertRow = 131
	wdDialogTableDeleteCells = 133
	wdDialogTableSplitCells = 137
	wdDialogTableRowHeight = 142
	wdDialogTableColumnWidth = 143
	wdDialogToolsCustomize = 152
	wdDialogInsertBreak = 159
	wdDialogInsertSymbol = 162
	wdDialogInsertPicture = 163
	wdDialogInsertFile = 164
	wdDialogInsertDateTime = 165
	wdDialogInsertField = 166
	wdDialogInsertMergeField = 167
	wdDialogInsertBookmark = 168
	wdDialogMarkIndexEntry = 169
	wdDialogInsertIndex = 170
	wdDialogInsertTableOfContents = 171
	wdDialogInsertObject = 172
	wdDialogToolsCreateEnvelope = 173
	wdDialogFormatFont = 174
	wdDialogFormatParagraph = 175
	wdDialogFormatSectionLayout = 176
	wdDialogFormatColumns = 177
	wdDialogFileDocumentLayout = 178
	wdDialogFilePageSetup = 178
	wdDialogFormatTabs = 179
	wdDialogFormatStyle = 180
	wdDialogFormatDefineStyleFont = 181
	wdDialogFormatDefineStylePara = 182
	wdDialogFormatDefineStyleTabs = 183
	wdDialogFormatDefineStyleFrame = 184
	wdDialogFormatDefineStyleBorders = 185
	wdDialogFormatDefineStyleLang = 186
	wdDialogFormatPicture = 187
	wdDialogToolsLanguage = 188
	wdDialogFormatBordersAndShading = 189
	wdDialogFormatFrame = 190
	wdDialogToolsThesaurus = 194
	wdDialogToolsHyphenation = 195
	wdDialogToolsBulletsNumbers = 196
	wdDialogToolsHighlightChanges = 197
	wdDialogToolsRevisions = 197
	wdDialogToolsCompareDocuments = 198
	wdDialogTableSort = 199
	wdDialogToolsOptionsGeneral = 203
	wdDialogToolsOptionsView = 204
	wdDialogToolsAdvancedSettings = 206
	wdDialogToolsOptionsPrint = 208
	wdDialogToolsOptionsSave = 209
	wdDialogToolsOptionsSpellingAndGrammar = 211
	wdDialogToolsOptionsUserInfo = 213
	wdDialogToolsMacroRecord = 214
	wdDialogToolsMacro = 215
	wdDialogWindowActivate = 220
	wdDialogFormatRetAddrFonts = 221
	wdDialogOrganizer = 222
	wdDialogToolsOptionsEdit = 224
	wdDialogToolsOptionsFileLocations = 225
	wdDialogToolsWordCount = 228
	wdDialogControlRun = 235
	wdDialogInsertPageNumbers = 294
	wdDialogFormatPageNumber = 298
	wdDialogCopyFile = 300
	wdDialogFormatChangeCase = 322
	wdDialogUpdateTOC = 331
	wdDialogInsertDatabase = 341
	wdDialogTableFormula = 348
	wdDialogFormFieldOptions = 353
	wdDialogInsertCaption = 357
	wdDialogInsertCaptionNumbering = 358
	wdDialogInsertAutoCaption = 359
	wdDialogFormFieldHelp = 361
	wdDialogInsertCrossReference = 367
	wdDialogInsertFootnote = 370
	wdDialogNoteOptions = 373
	wdDialogToolsAutoCorrect = 378
	wdDialogToolsOptionsTrackChanges = 386
	wdDialogConvertObject = 392
	wdDialogInsertAddCaption = 402
	wdDialogConnect = 420
	wdDialogToolsCustomizeKeyboard = 432
	wdDialogToolsCustomizeMenus = 433
	wdDialogToolsMergeDocuments = 435
	wdDialogMarkTableOfContentsEntry = 442
	wdDialogFileMacPageSetupGX = 444
	wdDialogFilePrintOneCopy = 445
	wdDialogEditFrame = 458
	wdDialogMarkCitation = 463
	wdDialogTableOfContentsOptions = 470
	wdDialogInsertTableOfAuthorities = 471
	wdDialogInsertTableOfFigures = 472
	wdDialogInsertIndexAndTables = 473
	wdDialogInsertFormField = 483
	wdDialogFormatDropCap = 488
	wdDialogToolsCreateLabels = 489
	wdDialogToolsProtectDocument = 503
	wdDialogFormatStyleGallery = 505
	wdDialogToolsAcceptRejectChanges = 506
	wdDialogHelpWordPerfectHelpOptions = 511
	wdDialogToolsUnprotectDocument = 521
	wdDialogToolsOptionsCompatibility = 525
	wdDialogTableOfCaptionsOptions = 551
	wdDialogTableAutoFormat = 563
	wdDialogMailMergeFindRecord = 569
	wdDialogReviewAfmtRevisions = 570
	wdDialogViewZoom = 577
	wdDialogToolsProtectSection = 578
	wdDialogFontSubstitution = 581
	wdDialogInsertSubdocument = 583
	wdDialogNewToolbar = 586
	wdDialogToolsEnvelopesAndLabels = 607
	wdDialogFormatCallout = 610
	wdDialogTableFormatCell = 612
	wdDialogToolsCustomizeMenuBar = 615
	wdDialogFileRoutingSlip = 624
	wdDialogEditTOACategory = 625
	wdDialogToolsManageFields = 631
	wdDialogDrawSnapToGrid = 633
	wdDialogDrawAlign = 634
	wdDialogMailMergeCreateDataSource = 642
	wdDialogMailMergeCreateHeaderSource = 643
	wdDialogMailMerge = 676
	wdDialogMailMergeCheck = 677
	wdDialogMailMergeHelper = 680
	wdDialogMailMergeQueryOptions = 681
	wdDialogFileMacPageSetup = 685
	wdDialogListCommands = 723
	wdDialogEditCreatePublisher = 732
	wdDialogEditSubscribeTo = 733
	wdDialogEditPublishOptions = 735
	wdDialogEditSubscribeOptions = 736
	wdDialogFileMacCustomPageSetupGX = 737
	wdDialogToolsOptionsTypography = 739
	wdDialogToolsAutoCorrectExceptions = 762
	wdDialogToolsOptionsAutoFormatAsYouType = 778
	wdDialogMailMergeUseAddressBook = 779
	wdDialogToolsHangulHanjaConversion = 784
	wdDialogToolsOptionsFuzzy = 790
	wdDialogEditGoToOld = 811
	wdDialogInsertNumber = 812
	wdDialogLetterWizard = 821
	wdDialogFormatBulletsAndNumbering = 824
	wdDialogToolsSpellingAndGrammar = 828
	wdDialogToolsCreateDirectory = 833
	wdDialogTableWrapping = 854
	wdDialogFormatTheme = 855
	wdDialogTableProperties = 861
	wdDialogEmailOptions = 863
	wdDialogCreateAutoText = 872
	wdDialogToolsAutoSummarize = 874
	wdDialogToolsGrammarSettings = 885
	wdDialogEditGoTo = 896
	wdDialogWebOptions = 898
	wdDialogInsertHyperlink = 925
	wdDialogToolsAutoManager = 915
	wdDialogFileVersions = 945
	wdDialogToolsOptionsAutoFormat = 959
	wdDialogFormatDrawingObject = 960
	wdDialogToolsOptions = 974
	wdDialogFitText = 983
	wdDialogEditAutoText = 985
	wdDialogPhoneticGuide = 986
	wdDialogToolsDictionary = 989
	wdDialogFileSaveVersion = 1007
	wdDialogToolsOptionsBidi = 1029
	wdDialogFrameSetProperties = 1074
	wdDialogTableTableOptions = 1080
	wdDialogTableCellOptions = 1081
	wdDialogIMESetDefault = 1094
	wdDialogTCSCTranslator = 1156
	wdDialogHorizontalInVertical = 1160
	wdDialogTwoLinesInOne = 1161
	wdDialogFormatEncloseCharacters = 1162
	wdDialogConsistencyChecker = 1121
	wdDialogToolsOptionsSmartTag = 1395
	wdDialogFormatStylesCustom = 1248
	wdDialogCSSLinks = 1261
	wdDialogInsertWebComponent = 1324
	wdDialogToolsOptionsEditCopyPaste = 1356
	wdDialogToolsOptionsSecurity = 1361
	wdDialogSearch = 1363
	wdDialogShowRepairs = 1381
	wdDialogMailMergeInsertAsk = 4047
	wdDialogMailMergeInsertFillIn = 4048
	wdDialogMailMergeInsertIf = 4049
	wdDialogMailMergeInsertNextIf = 4053
	wdDialogMailMergeInsertSet = 4054
	wdDialogMailMergeInsertSkipIf = 4055
	wdDialogMailMergeFieldMapping = 1304
	wdDialogMailMergeInsertAddressBlock = 1305
	wdDialogMailMergeInsertGreetingLine = 1306
	wdDialogMailMergeInsertFields = 1307
	wdDialogMailMergeRecipients = 1308
	wdDialogMailMergeFindRecipient = 1326
	wdDialogMailMergeSetDocumentType = 1339
	wdDialogLabelOptions = 1367
	wdDialogXMLElementAttributes = 1460
	wdDialogSchemaLibrary = 1417
	wdDialogPermission = 1469
	wdDialogMyPermission = 1437
	wdDialogXMLOptions = 1425
	wdDialogFormattingRestrictions = 1427
	wdDialogSourceManager = 1920
	wdDialogCreateSource = 1922
	wdDialogDocumentInspector = 1482
	wdDialogStyleManagement = 1948
	wdDialogInsertSource = 2120
	wdDialogOMathRecognizedFunctions = 2165
	wdDialogInsertPlaceholder = 2348
	wdDialogBuildingBlockOrganizer = 2067
	wdDialogContentControlProperties = 2394
	wdDialogCompatibilityChecker = 2439
	wdDialogExportAsFixedFormat = 2349
	wdDialogFileNew2007 = 1116
End Enum

Enum WdWordDialogHID
	emptyenum = 0
End Enum

Enum WdFieldKind
	wdFieldKindNone = 0
	wdFieldKindHot = 1
	wdFieldKindWarm = 2
	wdFieldKindCold = 3
End Enum

Enum WdTextFormFieldType
	wdRegularText = 0
	wdNumberText = 1
	wdDateText = 2
	wdCurrentDateText = 3
	wdCurrentTimeText = 4
	wdCalculationText = 5
End Enum

Enum WdChevronConvertRule
	wdNeverConvert = 0
	wdAlwaysConvert = 1
	wdAskToNotConvert = 2
	wdAskToConvert = 3
End Enum

Enum WdMailMergeMainDocType
	wdNotAMergeDocument = -1
	wdFormLetters = 0
	wdMailingLabels = 1
	wdEnvelopes = 2
	wdCatalog = 3
	wdEMail = 4
	wdFax = 5
	wdDirectory = 3
End Enum

Enum WdMailMergeState
	wdNormalDocument = 0
	wdMainDocumentOnly = 1
	wdMainAndDataSource = 2
	wdMainAndHeader = 3
	wdMainAndSourceAndHeader = 4
	wdDataSource = 5
End Enum

Enum WdMailMergeDestination
	wdSendToNewDocument = 0
	wdSendToPrinter = 1
	wdSendToEmail = 2
	wdSendToFax = 3
End Enum

Enum WdMailMergeActiveRecord
	wdNoActiveRecord = -1
	wdNextRecord = -2
	wdPreviousRecord = -3
	wdFirstRecord = -4
	wdLastRecord = -5
	wdFirstDataSourceRecord = -6
	wdLastDataSourceRecord = -7
	wdNextDataSourceRecord = -8
	wdPreviousDataSourceRecord = -9
End Enum

Enum WdMailMergeDefaultRecord
	wdDefaultFirstRecord = 1
	wdDefaultLastRecord = -16
End Enum

Enum WdMailMergeDataSource
	wdNoMergeInfo = -1
	wdMergeInfoFromWord = 0
	wdMergeInfoFromAccessDDE = 1
	wdMergeInfoFromExcelDDE = 2
	wdMergeInfoFromMSQueryDDE = 3
	wdMergeInfoFromODBC = 4
	wdMergeInfoFromODSO = 5
End Enum

Enum WdMailMergeComparison
	wdMergeIfEqual = 0
	wdMergeIfNotEqual = 1
	wdMergeIfLessThan = 2
	wdMergeIfGreaterThan = 3
	wdMergeIfLessThanOrEqual = 4
	wdMergeIfGreaterThanOrEqual = 5
	wdMergeIfIsBlank = 6
	wdMergeIfIsNotBlank = 7
End Enum

Enum WdBookmarkSortBy
	wdSortByName = 0
	wdSortByLocation = 1
End Enum

Enum WdWindowState
	wdWindowStateNormal = 0
	wdWindowStateMaximize = 1
	wdWindowStateMinimize = 2
End Enum

Enum WdPictureLinkType
	wdLinkNone = 0
	wdLinkDataInDoc = 1
	wdLinkDataOnDisk = 2
End Enum

Enum WdLinkType
	wdLinkTypeOLE = 0
	wdLinkTypePicture = 1
	wdLinkTypeText = 2
	wdLinkTypeReference = 3
	wdLinkTypeInclude = 4
	wdLinkTypeImport = 5
	wdLinkTypeDDE = 6
	wdLinkTypeDDEAuto = 7
	wdLinkTypeChart = 8
End Enum

Enum WdWindowType
	wdWindowDocument = 0
	wdWindowTemplate = 1
End Enum

Enum WdViewType
	wdNormalView = 1
	wdOutlineView = 2
	wdPrintView = 3
	wdPrintPreview = 4
	wdMasterView = 5
	wdWebView = 6
	wdReadingView = 7
	wdConflictView = 8
End Enum

Enum WdSeekView
	wdSeekMainDocument = 0
	wdSeekPrimaryHeader = 1
	wdSeekFirstPageHeader = 2
	wdSeekEvenPagesHeader = 3
	wdSeekPrimaryFooter = 4
	wdSeekFirstPageFooter = 5
	wdSeekEvenPagesFooter = 6
	wdSeekFootnotes = 7
	wdSeekEndnotes = 8
	wdSeekCurrentPageHeader = 9
	wdSeekCurrentPageFooter = 10
End Enum

Enum WdSpecialPane
	wdPaneNone = 0
	wdPanePrimaryHeader = 1
	wdPaneFirstPageHeader = 2
	wdPaneEvenPagesHeader = 3
	wdPanePrimaryFooter = 4
	wdPaneFirstPageFooter = 5
	wdPaneEvenPagesFooter = 6
	wdPaneFootnotes = 7
	wdPaneEndnotes = 8
	wdPaneFootnoteContinuationNotice = 9
	wdPaneFootnoteContinuationSeparator = 10
	wdPaneFootnoteSeparator = 11
	wdPaneEndnoteContinuationNotice = 12
	wdPaneEndnoteContinuationSeparator = 13
	wdPaneEndnoteSeparator = 14
	wdPaneComments = 15
	wdPaneCurrentPageHeader = 16
	wdPaneCurrentPageFooter = 17
	wdPaneRevisions = 18
	wdPaneRevisionsHoriz = 19
	wdPaneRevisionsVert = 20
End Enum

Enum WdPageFit
	wdPageFitNone = 0
	wdPageFitFullPage = 1
	wdPageFitBestFit = 2
	wdPageFitTextFit = 3
End Enum

Enum WdBrowseTarget
	wdBrowsePage = 1
	wdBrowseSection = 2
	wdBrowseComment = 3
	wdBrowseFootnote = 4
	wdBrowseEndnote = 5
	wdBrowseField = 6
	wdBrowseTable = 7
	wdBrowseGraphic = 8
	wdBrowseHeading = 9
	wdBrowseEdit = 10
	wdBrowseFind = 11
	wdBrowseGoTo = 12
End Enum

Enum WdPaperTray
	wdPrinterDefaultBin = 0
	wdPrinterUpperBin = 1
	wdPrinterOnlyBin = 1
	wdPrinterLowerBin = 2
	wdPrinterMiddleBin = 3
	wdPrinterManualFeed = 4
	wdPrinterEnvelopeFeed = 5
	wdPrinterManualEnvelopeFeed = 6
	wdPrinterAutomaticSheetFeed = 7
	wdPrinterTractorFeed = 8
	wdPrinterSmallFormatBin = 9
	wdPrinterLargeFormatBin = 10
	wdPrinterLargeCapacityBin = 11
	wdPrinterPaperCassette = 14
	wdPrinterFormSource = 15
End Enum

Enum WdOrientation
	wdOrientPortrait = 0
	wdOrientLandscape = 1
End Enum

Enum WdSelectionType
	wdNoSelection = 0
	wdSelectionIP = 1
	wdSelectionNormal = 2
	wdSelectionFrame = 3
	wdSelectionColumn = 4
	wdSelectionRow = 5
	wdSelectionBlock = 6
	wdSelectionInlineShape = 7
	wdSelectionShape = 8
End Enum

Enum WdCaptionLabelID
	wdCaptionFigure = -1
	wdCaptionTable = -2
	wdCaptionEquation = -3
End Enum

Enum WdReferenceType
	wdRefTypeNumberedItem = 0
	wdRefTypeHeading = 1
	wdRefTypeBookmark = 2
	wdRefTypeFootnote = 3
	wdRefTypeEndnote = 4
End Enum

Enum WdReferenceKind
	wdContentText = -1
	wdNumberRelativeContext = -2
	wdNumberNoContext = -3
	wdNumberFullContext = -4
	wdEntireCaption = 2
	wdOnlyLabelAndNumber = 3
	wdOnlyCaptionText = 4
	wdFootnoteNumber = 5
	wdEndnoteNumber = 6
	wdPageNumber = 7
	wdPosition = 15
	wdFootnoteNumberFormatted = 16
	wdEndnoteNumberFormatted = 17
End Enum

Enum WdIndexFormat
	wdIndexTemplate = 0
	wdIndexClassic = 1
	wdIndexFancy = 2
	wdIndexModern = 3
	wdIndexBulleted = 4
	wdIndexFormal = 5
	wdIndexSimple = 6
End Enum

Enum WdIndexType
	wdIndexIndent = 0
	wdIndexRunin = 1
End Enum

Enum WdRevisionsWrap
	wdWrapNever = 0
	wdWrapAlways = 1
	wdWrapAsk = 2
End Enum

Enum WdRevisionType
	wdNoRevision = 0
	wdRevisionInsert = 1
	wdRevisionDelete = 2
	wdRevisionProperty = 3
	wdRevisionParagraphNumber = 4
	wdRevisionDisplayField = 5
	wdRevisionReconcile = 6
	wdRevisionConflict = 7
	wdRevisionStyle = 8
	wdRevisionReplace = 9
	wdRevisionParagraphProperty = 10
	wdRevisionTableProperty = 11
	wdRevisionSectionProperty = 12
	wdRevisionStyleDefinition = 13
	wdRevisionMovedFrom = 14
	wdRevisionMovedTo = 15
	wdRevisionCellInsertion = 16
	wdRevisionCellDeletion = 17
	wdRevisionCellMerge = 18
	wdRevisionCellSplit = 19
	wdRevisionConflictInsert = 20
	wdRevisionConflictDelete = 21
End Enum

Enum WdRoutingSlipDelivery
	wdOneAfterAnother = 0
	wdAllAtOnce = 1
End Enum

Enum WdRoutingSlipStatus
	wdNotYetRouted = 0
	wdRouteInProgress = 1
	wdRouteComplete = 2
End Enum

Enum WdSectionStart
	wdSectionContinuous = 0
	wdSectionNewColumn = 1
	wdSectionNewPage = 2
	wdSectionEvenPage = 3
	wdSectionOddPage = 4
End Enum

Enum WdSaveOptions
	wdDoNotSaveChanges = 0
	wdSaveChanges = -1
	wdPromptToSaveChanges = -2
End Enum

Enum WdDocumentKind
	wdDocumentNotSpecified = 0
	wdDocumentLetter = 1
	wdDocumentEmail = 2
End Enum

Enum WdDocumentType
	wdTypeDocument = 0
	wdTypeTemplate = 1
	wdTypeFrameset = 2
End Enum

Enum WdOriginalFormat
	wdWordDocument = 0
	wdOriginalDocumentFormat = 1
	wdPromptUser = 2
End Enum

Enum WdRelocate
	wdRelocateUp = 0
	wdRelocateDown = 1
End Enum

Enum WdInsertedTextMark
	wdInsertedTextMarkNone = 0
	wdInsertedTextMarkBold = 1
	wdInsertedTextMarkItalic = 2
	wdInsertedTextMarkUnderline = 3
	wdInsertedTextMarkDoubleUnderline = 4
	wdInsertedTextMarkColorOnly = 5
	wdInsertedTextMarkStrikeThrough = 6
	wdInsertedTextMarkDoubleStrikeThrough = 7
End Enum

Enum WdRevisedLinesMark
	wdRevisedLinesMarkNone = 0
	wdRevisedLinesMarkLeftBorder = 1
	wdRevisedLinesMarkRightBorder = 2
	wdRevisedLinesMarkOutsideBorder = 3
End Enum

Enum WdDeletedTextMark
	wdDeletedTextMarkHidden = 0
	wdDeletedTextMarkStrikeThrough = 1
	wdDeletedTextMarkCaret = 2
	wdDeletedTextMarkPound = 3
	wdDeletedTextMarkNone = 4
	wdDeletedTextMarkBold = 5
	wdDeletedTextMarkItalic = 6
	wdDeletedTextMarkUnderline = 7
	wdDeletedTextMarkDoubleUnderline = 8
	wdDeletedTextMarkColorOnly = 9
	wdDeletedTextMarkDoubleStrikeThrough = 10
End Enum

Enum WdRevisedPropertiesMark
	wdRevisedPropertiesMarkNone = 0
	wdRevisedPropertiesMarkBold = 1
	wdRevisedPropertiesMarkItalic = 2
	wdRevisedPropertiesMarkUnderline = 3
	wdRevisedPropertiesMarkDoubleUnderline = 4
	wdRevisedPropertiesMarkColorOnly = 5
	wdRevisedPropertiesMarkStrikeThrough = 6
	wdRevisedPropertiesMarkDoubleStrikeThrough = 7
End Enum

Enum WdFieldShading
	wdFieldShadingNever = 0
	wdFieldShadingAlways = 1
	wdFieldShadingWhenSelected = 2
End Enum

Enum WdDefaultFilePath
	wdDocumentsPath = 0
	wdPicturesPath = 1
	wdUserTemplatesPath = 2
	wdWorkgroupTemplatesPath = 3
	wdUserOptionsPath = 4
	wdAutoRecoverPath = 5
	wdToolsPath = 6
	wdTutorialPath = 7
	wdStartupPath = 8
	wdProgramPath = 9
	wdGraphicsFiltersPath = 10
	wdTextConvertersPath = 11
	wdProofingToolsPath = 12
	wdTempFilePath = 13
	wdCurrentFolderPath = 14
	wdStyleGalleryPath = 15
	wdBorderArtPath = 19
End Enum

Enum WdCompatibility
	wdNoTabHangIndent = 1
	wdNoSpaceRaiseLower = 2
	wdPrintColBlack = 3
	wdWrapTrailSpaces = 4
	wdNoColumnBalance = 5
	wdConvMailMergeEsc = 6
	wdSuppressSpBfAfterPgBrk = 7
	wdSuppressTopSpacing = 8
	wdOrigWordTableRules = 9
	wdTransparentMetafiles = 10
	wdShowBreaksInFrames = 11
	wdSwapBordersFacingPages = 12
	wdLeaveBackslashAlone = 13
	wdExpandShiftReturn = 14
	wdDontULTrailSpace = 15
	wdDontBalanceSingleByteDoubleByteWidth = 16
	wdSuppressTopSpacingMac5 = 17
	wdSpacingInWholePoints = 18
	wdPrintBodyTextBeforeHeader = 19
	wdNoLeading = 20
	wdNoSpaceForUL = 21
	wdMWSmallCaps = 22
	wdNoExtraLineSpacing = 23
	wdTruncateFontHeight = 24
	wdSubFontBySize = 25
	wdUsePrinterMetrics = 26
	wdWW6BorderRules = 27
	wdExactOnTop = 28
	wdSuppressBottomSpacing = 29
	wdWPSpaceWidth = 30
	wdWPJustification = 31
	wdLineWrapLikeWord6 = 32
	wdShapeLayoutLikeWW8 = 33
	wdFootnoteLayoutLikeWW8 = 34
	wdDontUseHTMLParagraphAutoSpacing = 35
	wdDontAdjustLineHeightInTable = 36
	wdForgetLastTabAlignment = 37
	wdAutospaceLikeWW7 = 38
	wdAlignTablesRowByRow = 39
	wdLayoutRawTableWidth = 40
	wdLayoutTableRowsApart = 41
	wdUseWord97LineBreakingRules = 42
	wdDontBreakWrappedTables = 43
	wdDontSnapTextToGridInTableWithObjects = 44
	wdSelectFieldWithFirstOrLastCharacter = 45
	wdApplyBreakingRules = 46
	wdDontWrapTextWithPunctuation = 47
	wdDontUseAsianBreakRulesInGrid = 48
	wdUseWord2002TableStyleRules = 49
	wdGrowAutofit = 50
	wdUseNormalStyleForList = 51
	wdDontUseIndentAsNumberingTabStop = 52
	wdFELineBreak11 = 53
	wdAllowSpaceOfSameStyleInTable = 54
	wdWW11IndentRules = 55
	wdDontAutofitConstrainedTables = 56
	wdAutofitLikeWW11 = 57
	wdUnderlineTabInNumList = 58
	wdHangulWidthLikeWW11 = 59
	wdSplitPgBreakAndParaMark = 60
	wdDontVertAlignCellWithShape = 61
	wdDontBreakConstrainedForcedTables = 62
	wdDontVertAlignInTextbox = 63
	wdWord11KerningPairs = 64
	wdCachedColBalance = 65
	wdDisableOTKerning = 66
	wdFlipMirrorIndents = 67
	wdDontOverrideTableStyleFontSzAndJustification = 68
	wdUseWord2010TableStyleRules = 69
	wdDelayableFloatingTable = 70
	wdAllowHyphenationAtTrackBottom = 71
	wdUseWord2013TrackBottomHyphenation = 72
	wdUsePre2018iOSMacLayout = 73
End Enum

Enum WdPaperSize
	wdPaper10x14 = 0
	wdPaper11x17 = 1
	wdPaperLetter = 2
	wdPaperLetterSmall = 3
	wdPaperLegal = 4
	wdPaperExecutive = 5
	wdPaperA3 = 6
	wdPaperA4 = 7
	wdPaperA4Small = 8
	wdPaperA5 = 9
	wdPaperB4 = 10
	wdPaperB5 = 11
	wdPaperCSheet = 12
	wdPaperDSheet = 13
	wdPaperESheet = 14
	wdPaperFanfoldLegalGerman = 15
	wdPaperFanfoldStdGerman = 16
	wdPaperFanfoldUS = 17
	wdPaperFolio = 18
	wdPaperLedger = 19
	wdPaperNote = 20
	wdPaperQuarto = 21
	wdPaperStatement = 22
	wdPaperTabloid = 23
	wdPaperEnvelope9 = 24
	wdPaperEnvelope10 = 25
	wdPaperEnvelope11 = 26
	wdPaperEnvelope12 = 27
	wdPaperEnvelope14 = 28
	wdPaperEnvelopeB4 = 29
	wdPaperEnvelopeB5 = 30
	wdPaperEnvelopeB6 = 31
	wdPaperEnvelopeC3 = 32
	wdPaperEnvelopeC4 = 33
	wdPaperEnvelopeC5 = 34
	wdPaperEnvelopeC6 = 35
	wdPaperEnvelopeC65 = 36
	wdPaperEnvelopeDL = 37
	wdPaperEnvelopeItaly = 38
	wdPaperEnvelopeMonarch = 39
	wdPaperEnvelopePersonal = 40
	wdPaperCustom = 41
End Enum

Enum WdCustomLabelPageSize
	wdCustomLabelLetter = 0
	wdCustomLabelLetterLS = 1
	wdCustomLabelA4 = 2
	wdCustomLabelA4LS = 3
	wdCustomLabelA5 = 4
	wdCustomLabelA5LS = 5
	wdCustomLabelB5 = 6
	wdCustomLabelMini = 7
	wdCustomLabelFanfold = 8
	wdCustomLabelVertHalfSheet = 9
	wdCustomLabelVertHalfSheetLS = 10
	wdCustomLabelHigaki = 11
	wdCustomLabelHigakiLS = 12
	wdCustomLabelB4JIS = 13
End Enum

Enum WdProtectionType
	wdNoProtection = -1
	wdAllowOnlyRevisions = 0
	wdAllowOnlyComments = 1
	wdAllowOnlyFormFields = 2
	wdAllowOnlyReading = 3
End Enum

Enum WdPartOfSpeech
	wdAdjective = 0
	wdNoun = 1
	wdAdverb = 2
	wdVerb = 3
	wdPronoun = 4
	wdConjunction = 5
	wdPreposition = 6
	wdInterjection = 7
	wdIdiom = 8
	wdOther = 9
End Enum

Enum WdSubscriberFormats
	wdSubscriberBestFormat = 0
	wdSubscriberRTF = 1
	wdSubscriberText = 2
	wdSubscriberPict = 4
End Enum

Enum WdEditionType
	wdPublisher = 0
	wdSubscriber = 1
End Enum

Enum WdEditionOption
	wdCancelPublisher = 0
	wdSendPublisher = 1
	wdSelectPublisher = 2
	wdAutomaticUpdate = 3
	wdManualUpdate = 4
	wdChangeAttributes = 5
	wdUpdateSubscriber = 6
	wdOpenSource = 7
End Enum

Enum WdRelativeHorizontalPosition
	wdRelativeHorizontalPositionMargin = 0
	wdRelativeHorizontalPositionPage = 1
	wdRelativeHorizontalPositionColumn = 2
	wdRelativeHorizontalPositionCharacter = 3
	wdRelativeHorizontalPositionLeftMarginArea = 4
	wdRelativeHorizontalPositionRightMarginArea = 5
	wdRelativeHorizontalPositionInnerMarginArea = 6
	wdRelativeHorizontalPositionOuterMarginArea = 7
End Enum

Enum WdRelativeVerticalPosition
	wdRelativeVerticalPositionMargin = 0
	wdRelativeVerticalPositionPage = 1
	wdRelativeVerticalPositionParagraph = 2
	wdRelativeVerticalPositionLine = 3
	wdRelativeVerticalPositionTopMarginArea = 4
	wdRelativeVerticalPositionBottomMarginArea = 5
	wdRelativeVerticalPositionInnerMarginArea = 6
	wdRelativeVerticalPositionOuterMarginArea = 7
End Enum

Enum WdHelpType
	wdHelp = 0
	wdHelpAbout = 1
	wdHelpActiveWindow = 2
	wdHelpContents = 3
	wdHelpExamplesAndDemos = 4
	wdHelpIndex = 5
	wdHelpKeyboard = 6
	wdHelpPSSHelp = 7
	wdHelpQuickPreview = 8
	wdHelpSearch = 9
	wdHelpUsingHelp = 10
	wdHelpIchitaro = 11
	wdHelpPE2 = 12
	wdHelpHWP = 13
End Enum

Enum WdHelpTypeHID
	emptyenum = 0
End Enum

Enum WdKeyCategory
	wdKeyCategoryNil = -1
	wdKeyCategoryDisable = 0
	wdKeyCategoryCommand = 1
	wdKeyCategoryMacro = 2
	wdKeyCategoryFont = 3
	wdKeyCategoryAutoText = 4
	wdKeyCategoryStyle = 5
	wdKeyCategorySymbol = 6
	wdKeyCategoryPrefix = 7
End Enum

Enum WdKey
	wdNoKey = 255
	wdKeyShift = 256
	wdKeyControl = 512
	wdKeyCommand = 512
	wdKeyAlt = 1024
	wdKeyOption = 1024
	wdKeyA = 65
	wdKeyB = 66
	wdKeyC = 67
	wdKeyD = 68
	wdKeyE = 69
	wdKeyF = 70
	wdKeyG = 71
	wdKeyH = 72
	wdKeyI = 73
	wdKeyJ = 74
	wdKeyK = 75
	wdKeyL = 76
	wdKeyM = 77
	wdKeyN = 78
	wdKeyO = 79
	wdKeyP = 80
	wdKeyQ = 81
	wdKeyR = 82
	wdKeyS = 83
	wdKeyT = 84
	wdKeyU = 85
	wdKeyV = 86
	wdKeyW = 87
	wdKeyX = 88
	wdKeyY = 89
	wdKeyZ = 90
	wdKey0 = 48
	wdKey1 = 49
	wdKey2 = 50
	wdKey3 = 51
	wdKey4 = 52
	wdKey5 = 53
	wdKey6 = 54
	wdKey7 = 55
	wdKey8 = 56
	wdKey9 = 57
	wdKeyBackspace = 8
	wdKeyTab = 9
	wdKeyNumeric5Special = 12
	wdKeyReturn = 13
	wdKeyPause = 19
	wdKeyEsc = 27
	wdKeySpacebar = 32
	wdKeyPageUp = 33
	wdKeyPageDown = 34
	wdKeyEnd = 35
	wdKeyHome = 36
	wdKeyInsert = 45
	wdKeyDelete = 46
	wdKeyNumeric0 = 96
	wdKeyNumeric1 = 97
	wdKeyNumeric2 = 98
	wdKeyNumeric3 = 99
	wdKeyNumeric4 = 100
	wdKeyNumeric5 = 101
	wdKeyNumeric6 = 102
	wdKeyNumeric7 = 103
	wdKeyNumeric8 = 104
	wdKeyNumeric9 = 105
	wdKeyNumericMultiply = 106
	wdKeyNumericAdd = 107
	wdKeyNumericSubtract = 109
	wdKeyNumericDecimal = 110
	wdKeyNumericDivide = 111
	wdKeyF1 = 112
	wdKeyF2 = 113
	wdKeyF3 = 114
	wdKeyF4 = 115
	wdKeyF5 = 116
	wdKeyF6 = 117
	wdKeyF7 = 118
	wdKeyF8 = 119
	wdKeyF9 = 120
	wdKeyF10 = 121
	wdKeyF11 = 122
	wdKeyF12 = 123
	wdKeyF13 = 124
	wdKeyF14 = 125
	wdKeyF15 = 126
	wdKeyF16 = 127
	wdKeyScrollLock = 145
	wdKeySemiColon = 186
	wdKeyEquals = 187
	wdKeyComma = 188
	wdKeyHyphen = 189
	wdKeyPeriod = 190
	wdKeySlash = 191
	wdKeyBackSingleQuote = 192
	wdKeyOpenSquareBrace = 219
	wdKeyBackSlash = 220
	wdKeyCloseSquareBrace = 221
	wdKeySingleQuote = 222
End Enum

Enum WdOLEType
	wdOLELink = 0
	wdOLEEmbed = 1
	wdOLEControl = 2
End Enum

Enum WdOLEVerb
	wdOLEVerbPrimary = 0
	wdOLEVerbShow = -1
	wdOLEVerbOpen = -2
	wdOLEVerbHide = -3
	wdOLEVerbUIActivate = -4
	wdOLEVerbInPlaceActivate = -5
	wdOLEVerbDiscardUndoState = -6
End Enum

Enum WdOLEPlacement
	wdInLine = 0
	wdFloatOverText = 1
End Enum

Enum WdEnvelopeOrientation
	wdLeftPortrait = 0
	wdCenterPortrait = 1
	wdRightPortrait = 2
	wdLeftLandscape = 3
	wdCenterLandscape = 4
	wdRightLandscape = 5
	wdLeftClockwise = 6
	wdCenterClockwise = 7
	wdRightClockwise = 8
End Enum

Enum WdLetterStyle
	wdFullBlock = 0
	wdModifiedBlock = 1
	wdSemiBlock = 2
End Enum

Enum WdLetterheadLocation
	wdLetterTop = 0
	wdLetterBottom = 1
	wdLetterLeft = 2
	wdLetterRight = 3
End Enum

Enum WdSalutationType
	wdSalutationInformal = 0
	wdSalutationFormal = 1
	wdSalutationBusiness = 2
	wdSalutationOther = 3
End Enum

Enum WdSalutationGender
	wdGenderFemale = 0
	wdGenderMale = 1
	wdGenderNeutral = 2
	wdGenderUnknown = 3
End Enum

Enum WdMovementType
	wdMove = 0
	wdExtend = 1
End Enum

Enum WdConstants
	wdUndefined = 9999999
	wdToggle = 9999998
	wdForward = 1073741823
	wdBackward = -1073741823
	wdAutoPosition = 0
	wdFirst = 1
	wdCreatorCode = 1297307460
End Enum

Enum WdPasteDataType
	wdPasteOLEObject = 0
	wdPasteRTF = 1
	wdPasteText = 2
	wdPasteMetafilePicture = 3
	wdPasteBitmap = 4
	wdPasteDeviceIndependentBitmap = 5
	wdPasteHyperlink = 7
	wdPasteShape = 8
	wdPasteEnhancedMetafile = 9
	wdPasteHTML = 10
End Enum

Enum WdPrintOutItem
	wdPrintDocumentContent = 0
	wdPrintProperties = 1
	wdPrintComments = 2
	wdPrintMarkup = 2
	wdPrintStyles = 3
	wdPrintAutoTextEntries = 4
	wdPrintKeyAssignments = 5
	wdPrintEnvelope = 6
	wdPrintDocumentWithMarkup = 7
End Enum

Enum WdPrintOutPages
	wdPrintAllPages = 0
	wdPrintOddPagesOnly = 1
	wdPrintEvenPagesOnly = 2
End Enum

Enum WdPrintOutRange
	wdPrintAllDocument = 0
	wdPrintSelection = 1
	wdPrintCurrentPage = 2
	wdPrintFromTo = 3
	wdPrintRangeOfPages = 4
End Enum

Enum WdDictionaryType
	wdSpelling = 0
	wdGrammar = 1
	wdThesaurus = 2
	wdHyphenation = 3
	wdSpellingComplete = 4
	wdSpellingCustom = 5
	wdSpellingLegal = 6
	wdSpellingMedical = 7
	wdHangulHanjaConversion = 8
	wdHangulHanjaConversionCustom = 9
End Enum

Enum WdDictionaryTypeHID
	emptyenum = 0
End Enum

Enum WdSpellingWordType
	wdSpellword = 0
	wdWildcard = 1
	wdAnagram = 2
End Enum

Enum WdSpellingErrorType
	wdSpellingCorrect = 0
	wdSpellingNotInDictionary = 1
	wdSpellingCapitalization = 2
End Enum

Enum WdProofreadingErrorType
	wdSpellingError = 0
	wdGrammaticalError = 1
End Enum

Enum WdInlineShapeType
	wdInlineShapeEmbeddedOLEObject = 1
	wdInlineShapeLinkedOLEObject = 2
	wdInlineShapePicture = 3
	wdInlineShapeLinkedPicture = 4
	wdInlineShapeOLEControlObject = 5
	wdInlineShapeHorizontalLine = 6
	wdInlineShapePictureHorizontalLine = 7
	wdInlineShapeLinkedPictureHorizontalLine = 8
	wdInlineShapePictureBullet = 9
	wdInlineShapeScriptAnchor = 10
	wdInlineShapeOWSAnchor = 11
	wdInlineShapeChart = 12
	wdInlineShapeDiagram = 13
	wdInlineShapeLockedCanvas = 14
	wdInlineShapeSmartArt = 15
	wdInlineShapeWebVideo = 16
	wdInlineShapeGraphic = 17
	wdInlineShapeLinkedGraphic = 18
	wdInlineShape3DModel = 19
	wdInlineShapeLinked3DModel = 20
End Enum

Enum WdArrangeStyle
	wdTiled = 0
	wdIcons = 1
End Enum

Enum WdSelectionFlags
	wdSelStartActive = 1
	wdSelAtEOL = 2
	wdSelOvertype = 4
	wdSelActive = 8
	wdSelReplace = 16
End Enum

Enum WdAutoVersions
	wdAutoVersionOff = 0
	wdAutoVersionOnClose = 1
End Enum

Enum WdOrganizerObject
	wdOrganizerObjectStyles = 0
	wdOrganizerObjectAutoText = 1
	wdOrganizerObjectCommandBars = 2
	wdOrganizerObjectProjectItems = 3
End Enum

Enum WdFindMatch
	wdMatchParagraphMark = 65551
	wdMatchTabCharacter = 9
	wdMatchCommentMark = 5
	wdMatchAnyCharacter = 65599
	wdMatchAnyDigit = 65567
	wdMatchAnyLetter = 65583
	wdMatchCaretCharacter = 11
	wdMatchColumnBreak = 14
	wdMatchEmDash = 8212
	wdMatchEnDash = 8211
	wdMatchEndnoteMark = 65555
	wdMatchField = 19
	wdMatchFootnoteMark = 65554
	wdMatchGraphic = 1
	wdMatchManualLineBreak = 65551
	wdMatchManualPageBreak = 65564
	wdMatchNonbreakingHyphen = 30
	wdMatchNonbreakingSpace = 160
	wdMatchOptionalHyphen = 31
	wdMatchSectionBreak = 65580
	wdMatchWhiteSpace = 65655
End Enum

Enum WdFindWrap
	wdFindStop = 0
	wdFindContinue = 1
	wdFindAsk = 2
End Enum

Enum WdInformation
	wdActiveEndAdjustedPageNumber = 1
	wdActiveEndSectionNumber = 2
	wdActiveEndPageNumber = 3
	wdNumberOfPagesInDocument = 4
	wdHorizontalPositionRelativeToPage = 5
	wdVerticalPositionRelativeToPage = 6
	wdHorizontalPositionRelativeToTextBoundary = 7
	wdVerticalPositionRelativeToTextBoundary = 8
	wdFirstCharacterColumnNumber = 9
	wdFirstCharacterLineNumber = 10
	wdFrameIsSelected = 11
	wdWithInTable = 12
	wdStartOfRangeRowNumber = 13
	wdEndOfRangeRowNumber = 14
	wdMaximumNumberOfRows = 15
	wdStartOfRangeColumnNumber = 16
	wdEndOfRangeColumnNumber = 17
	wdMaximumNumberOfColumns = 18
	wdZoomPercentage = 19
	wdSelectionMode = 20
	wdCapsLock = 21
	wdNumLock = 22
	wdOverType = 23
	wdRevisionMarking = 24
	wdInFootnoteEndnotePane = 25
	wdInCommentPane = 26
	wdInHeaderFooter = 28
	wdAtEndOfRowMarker = 31
	wdReferenceOfType = 32
	wdHeaderFooterType = 33
	wdInMasterDocument = 34
	wdInFootnote = 35
	wdInEndnote = 36
	wdInWordMail = 37
	wdInClipboard = 38
	wdInCoverPage = 41
	wdInBibliography = 42
	wdInCitation = 43
	wdInFieldCode = 44
	wdInFieldResult = 45
	wdInContentControl = 46
End Enum

Enum WdWrapType
	wdWrapSquare = 0
	wdWrapTight = 1
	wdWrapThrough = 2
	wdWrapNone = 3
	wdWrapTopBottom = 4
	wdWrapBehind = 5
	wdWrapFront = 3
	wdWrapInline = 7
End Enum

Enum WdWrapSideType
	wdWrapBoth = 0
	wdWrapLeft = 1
	wdWrapRight = 2
	wdWrapLargest = 3
End Enum

Enum WdOutlineLevel
	wdOutlineLevel1 = 1
	wdOutlineLevel2 = 2
	wdOutlineLevel3 = 3
	wdOutlineLevel4 = 4
	wdOutlineLevel5 = 5
	wdOutlineLevel6 = 6
	wdOutlineLevel7 = 7
	wdOutlineLevel8 = 8
	wdOutlineLevel9 = 9
	wdOutlineLevelBodyText = 10
End Enum

Enum WdTextOrientation
	wdTextOrientationHorizontal = 0
	wdTextOrientationUpward = 2
	wdTextOrientationDownward = 3
	wdTextOrientationVerticalFarEast = 1
	wdTextOrientationHorizontalRotatedFarEast = 4
	wdTextOrientationVertical = 5
End Enum

Enum WdTextOrientationHID
	emptyenum = 0
End Enum

Enum WdPageBorderArt
	wdArtApples = 1
	wdArtMapleMuffins = 2
	wdArtCakeSlice = 3
	wdArtCandyCorn = 4
	wdArtIceCreamCones = 5
	wdArtChampagneBottle = 6
	wdArtPartyGlass = 7
	wdArtChristmasTree = 8
	wdArtTrees = 9
	wdArtPalmsColor = 10
	wdArtBalloons3Colors = 11
	wdArtBalloonsHotAir = 12
	wdArtPartyFavor = 13
	wdArtConfettiStreamers = 14
	wdArtHearts = 15
	wdArtHeartBalloon = 16
	wdArtStars3D = 17
	wdArtStarsShadowed = 18
	wdArtStars = 19
	wdArtSun = 20
	wdArtEarth2 = 21
	wdArtEarth1 = 22
	wdArtPeopleHats = 23
	wdArtSombrero = 24
	wdArtPencils = 25
	wdArtPackages = 26
	wdArtClocks = 27
	wdArtFirecrackers = 28
	wdArtRings = 29
	wdArtMapPins = 30
	wdArtConfetti = 31
	wdArtCreaturesButterfly = 32
	wdArtCreaturesLadyBug = 33
	wdArtCreaturesFish = 34
	wdArtBirdsFlight = 35
	wdArtScaredCat = 36
	wdArtBats = 37
	wdArtFlowersRoses = 38
	wdArtFlowersRedRose = 39
	wdArtPoinsettias = 40
	wdArtHolly = 41
	wdArtFlowersTiny = 42
	wdArtFlowersPansy = 43
	wdArtFlowersModern2 = 44
	wdArtFlowersModern1 = 45
	wdArtWhiteFlowers = 46
	wdArtVine = 47
	wdArtFlowersDaisies = 48
	wdArtFlowersBlockPrint = 49
	wdArtDecoArchColor = 50
	wdArtFans = 51
	wdArtFilm = 52
	wdArtLightning1 = 53
	wdArtCompass = 54
	wdArtDoubleD = 55
	wdArtClassicalWave = 56
	wdArtShadowedSquares = 57
	wdArtTwistedLines1 = 58
	wdArtWaveline = 59
	wdArtQuadrants = 60
	wdArtCheckedBarColor = 61
	wdArtSwirligig = 62
	wdArtPushPinNote1 = 63
	wdArtPushPinNote2 = 64
	wdArtPumpkin1 = 65
	wdArtEggsBlack = 66
	wdArtCup = 67
	wdArtHeartGray = 68
	wdArtGingerbreadMan = 69
	wdArtBabyPacifier = 70
	wdArtBabyRattle = 71
	wdArtCabins = 72
	wdArtHouseFunky = 73
	wdArtStarsBlack = 74
	wdArtSnowflakes = 75
	wdArtSnowflakeFancy = 76
	wdArtSkyrocket = 77
	wdArtSeattle = 78
	wdArtMusicNotes = 79
	wdArtPalmsBlack = 80
	wdArtMapleLeaf = 81
	wdArtPaperClips = 82
	wdArtShorebirdTracks = 83
	wdArtPeople = 84
	wdArtPeopleWaving = 85
	wdArtEclipsingSquares2 = 86
	wdArtHypnotic = 87
	wdArtDiamondsGray = 88
	wdArtDecoArch = 89
	wdArtDecoBlocks = 90
	wdArtCirclesLines = 91
	wdArtPapyrus = 92
	wdArtWoodwork = 93
	wdArtWeavingBraid = 94
	wdArtWeavingRibbon = 95
	wdArtWeavingAngles = 96
	wdArtArchedScallops = 97
	wdArtSafari = 98
	wdArtCelticKnotwork = 99
	wdArtCrazyMaze = 100
	wdArtEclipsingSquares1 = 101
	wdArtBirds = 102
	wdArtFlowersTeacup = 103
	wdArtNorthwest = 104
	wdArtSouthwest = 105
	wdArtTribal6 = 106
	wdArtTribal4 = 107
	wdArtTribal3 = 108
	wdArtTribal2 = 109
	wdArtTribal5 = 110
	wdArtXIllusions = 111
	wdArtZanyTriangles = 112
	wdArtPyramids = 113
	wdArtPyramidsAbove = 114
	wdArtConfettiGrays = 115
	wdArtConfettiOutline = 116
	wdArtConfettiWhite = 117
	wdArtMosaic = 118
	wdArtLightning2 = 119
	wdArtHeebieJeebies = 120
	wdArtLightBulb = 121
	wdArtGradient = 122
	wdArtTriangleParty = 123
	wdArtTwistedLines2 = 124
	wdArtMoons = 125
	wdArtOvals = 126
	wdArtDoubleDiamonds = 127
	wdArtChainLink = 128
	wdArtTriangles = 129
	wdArtTribal1 = 130
	wdArtMarqueeToothed = 131
	wdArtSharksTeeth = 132
	wdArtSawtooth = 133
	wdArtSawtoothGray = 134
	wdArtPostageStamp = 135
	wdArtWeavingStrips = 136
	wdArtZigZag = 137
	wdArtCrossStitch = 138
	wdArtGems = 139
	wdArtCirclesRectangles = 140
	wdArtCornerTriangles = 141
	wdArtCreaturesInsects = 142
	wdArtZigZagStitch = 143
	wdArtCheckered = 144
	wdArtCheckedBarBlack = 145
	wdArtMarquee = 146
	wdArtBasicWhiteDots = 147
	wdArtBasicWideMidline = 148
	wdArtBasicWideOutline = 149
	wdArtBasicWideInline = 150
	wdArtBasicThinLines = 151
	wdArtBasicWhiteDashes = 152
	wdArtBasicWhiteSquares = 153
	wdArtBasicBlackSquares = 154
	wdArtBasicBlackDashes = 155
	wdArtBasicBlackDots = 156
	wdArtStarsTop = 157
	wdArtCertificateBanner = 158
	wdArtHandmade1 = 159
	wdArtHandmade2 = 160
	wdArtTornPaper = 161
	wdArtTornPaperBlack = 162
	wdArtCouponCutoutDashes = 163
	wdArtCouponCutoutDots = 164
End Enum

Enum WdBorderDistanceFrom
	wdBorderDistanceFromText = 0
	wdBorderDistanceFromPageEdge = 1
End Enum

Enum WdReplace
	wdReplaceNone = 0
	wdReplaceOne = 1
	wdReplaceAll = 2
End Enum

Enum WdFontBias
	wdFontBiasDontCare = 255
	wdFontBiasDefault = 0
	wdFontBiasFareast = 1
End Enum

Alias [_Application] As Application
Alias [_Global] As [Global]

Class FontNames
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As String
	Attribute Item.VB_UserMemId = 0
End Class

Class Languages
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As Language
	Attribute Item.VB_UserMemId = 0
End Class

Class Language
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ID() As WdLanguageID
	Property Get NameLocal() As String
	Attribute NameLocal.VB_UserMemId = 0
	Property Get Name() As String
	Property Get ActiveGrammarDictionary() As Dictionary
	Property Get ActiveHyphenationDictionary() As Dictionary
	Property Get ActiveSpellingDictionary() As Dictionary
	Property Get ActiveThesaurusDictionary() As Dictionary
	Property Get DefaultWritingStyle() As String
	Property Let DefaultWritingStyle(ByVal RHS As String)
	Property Get WritingStyleList() As Variant
	Property Get SpellingDictionaryType() As WdDictionaryType
	Property Let SpellingDictionaryType(ByVal RHS As WdDictionaryType)
End Class

Class Documents
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As Document
	Attribute Item.VB_UserMemId = 0
	Sub Close(Optional ByRef SaveChanges As Variant, Optional ByRef OriginalFormat As Variant, Optional ByRef RouteDocument As Variant)
	Function AddOld(Optional ByRef Template As Variant, Optional ByRef NewTemplate As Variant) As Document
	Attribute AddOld.VB_MemberFlags = "40"
	Function OpenOld(ByRef FileName As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef Format As Variant) As Document
	Attribute OpenOld.VB_MemberFlags = "40"
	Sub Save(Optional ByRef NoPrompt As Variant, Optional ByRef OriginalFormat As Variant)
	Function Add(Optional ByRef Template As Variant, Optional ByRef NewTemplate As Variant, Optional ByRef DocumentType As Variant, Optional ByRef Visible As Variant) As Document
	Function Open2000(ByRef FileName As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef Format As Variant, Optional ByRef Encoding As Variant, Optional ByRef Visible As Variant) As Document
	Attribute Open2000.VB_MemberFlags = "40"
	Sub CheckOut(ByVal FileName As String)
	Function CanCheckOut(ByVal FileName As String) As Boolean
	Function Open2002(ByRef FileName As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef Format As Variant, Optional ByRef Encoding As Variant, Optional ByRef Visible As Variant, Optional ByRef OpenAndRepair As Variant, Optional ByRef DocumentDirection As Variant, Optional ByRef NoEncodingDialog As Variant) As Document
	Attribute Open2002.VB_MemberFlags = "40"
	Function Open(ByRef FileName As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef Format As Variant, Optional ByRef Encoding As Variant, Optional ByRef Visible As Variant, Optional ByRef OpenAndRepair As Variant, Optional ByRef DocumentDirection As Variant, Optional ByRef NoEncodingDialog As Variant, Optional ByRef XMLTransform As Variant) As Document
	Function OpenNoRepairDialog(ByRef FileName As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef Format As Variant, Optional ByRef Encoding As Variant, Optional ByRef Visible As Variant, Optional ByRef OpenAndRepair As Variant, Optional ByRef DocumentDirection As Variant, Optional ByRef NoEncodingDialog As Variant, Optional ByRef XMLTransform As Variant) As Document
	Function AddBlogDocument(ByVal ProviderID As String, ByVal PostURL As String, ByVal BlogName As String, Optional ByVal PostID As String) As Document
End Class

Alias [_Document] As Document

Class Template
	Attribute Lib_Closed = True
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Path() As String
	Property Get AutoTextEntries() As AutoTextEntries
	Attribute AutoTextEntries.VB_MemberFlags = "40"
	Property Get LanguageID() As WdLanguageID
	Property Let LanguageID(ByVal RHS As WdLanguageID)
	Property Get Saved() As Boolean
	Property Let Saved(ByVal RHS As Boolean)
	Property Get Type() As WdTemplateType
	Property Get FullName() As String
	Property Get BuiltInDocumentProperties() As Object
	Property Get CustomDocumentProperties() As Object
	Property Get ListTemplates() As ListTemplates
	Property Get LanguageIDFarEast() As WdLanguageID
	Property Let LanguageIDFarEast(ByVal RHS As WdLanguageID)
	Property Get VBProject() As VBIDE.VBProject
	Property Get KerningByAlgorithm() As Boolean
	Property Let KerningByAlgorithm(ByVal RHS As Boolean)
	Property Get JustificationMode() As WdJustificationMode
	Property Let JustificationMode(ByVal RHS As WdJustificationMode)
	Property Get FarEastLineBreakLevel() As WdFarEastLineBreakLevel
	Property Let FarEastLineBreakLevel(ByVal RHS As WdFarEastLineBreakLevel)
	Property Get NoLineBreakBefore() As String
	Property Let NoLineBreakBefore(ByVal RHS As String)
	Property Get NoLineBreakAfter() As String
	Property Let NoLineBreakAfter(ByVal RHS As String)
	Function OpenAsDocument() As Document
	Sub Save()
	Property Get NoProofing() As Long
	Property Let NoProofing(ByVal RHS As Long)
	Property Get FarEastLineBreakLanguage() As WdFarEastLineBreakLanguageID
	Property Let FarEastLineBreakLanguage(ByVal RHS As WdFarEastLineBreakLanguageID)
	Property Get BuildingBlockEntries() As BuildingBlockEntries
	Property Get BuildingBlockTypes() As BuildingBlockTypes
	Property Get AutoSaveOn() As Boolean
	Property Let AutoSaveOn(ByVal RHS As Boolean)
End Class

Class Templates
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByRef Index As Variant) As Template
	Attribute Item.VB_UserMemId = 0
	Sub LoadBuildingBlocks()
End Class

Class RoutingSlip
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Subject() As String
	Property Let Subject(ByVal RHS As String)
	Property Get Message() As String
	Property Let Message(ByVal RHS As String)
	Property Get Delivery() As WdRoutingSlipDelivery
	Property Let Delivery(ByVal RHS As WdRoutingSlipDelivery)
	Property Get TrackStatus() As Boolean
	Property Let TrackStatus(ByVal RHS As Boolean)
	Property Get Protect() As WdProtectionType
	Property Let Protect(ByVal RHS As WdProtectionType)
	Property Get ReturnWhenDone() As Boolean
	Property Let ReturnWhenDone(ByVal RHS As Boolean)
	Property Get Status() As WdRoutingSlipStatus
	Property Get Recipients(Optional ByRef Index As Variant) As Variant
	Sub Reset()
	Sub AddRecipient(ByVal Recipient As String)
End Class

Class Bookmark
	Attribute Lib_Closed = True
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Range() As Range
	Property Get Empty() As Boolean
	Property Get Start() As Long
	Property Let Start(ByVal RHS As Long)
	Property Get End() As Long
	Property Let End(ByVal RHS As Long)
	Property Get Column() As Boolean
	Property Get StoryType() As WdStoryType
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Select()
	Sub Delete()
	Function Copy(ByVal Name As String) As Bookmark
End Class

Class Bookmarks
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get DefaultSorting() As WdBookmarkSortBy
	Property Let DefaultSorting(ByVal RHS As WdBookmarkSortBy)
	Property Get ShowHidden() As Boolean
	Property Let ShowHidden(ByVal RHS As Boolean)
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As Bookmark
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, Optional ByRef Range As Variant) As Bookmark
	Function Exists(ByVal Name As String) As Boolean
End Class

Class Variable
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Attribute Value.VB_UserMemId = 0
	Property Get Index() As Long
	Sub Delete()
End Class

Class Variables
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As Variable
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, Optional ByRef Value As Variant) As Variable
End Class

Class RecentFile
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Index() As Long
	Property Get ReadOnly() As Boolean
	Property Let ReadOnly(ByVal RHS As Boolean)
	Property Get Path() As String
	Function Open() As Document
	Sub Delete()
End Class

Class RecentFiles
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Maximum() As Long
	Property Let Maximum(ByVal RHS As Long)
	Function Item(ByVal Index As Long) As RecentFile
	Attribute Item.VB_UserMemId = 0
	Function Add(ByRef Document As Variant, Optional ByRef ReadOnly As Variant) As RecentFile
End Class

Class Window
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ActivePane() As Pane
	Property Get Document() As Document
	Property Get Panes() As Panes
	Property Get Selection() As Selection
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get Split() As Boolean
	Property Let Split(ByVal RHS As Boolean)
	Property Get SplitVertical() As Long
	Property Let SplitVertical(ByVal RHS As Long)
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Attribute Caption.VB_UserMemId = 0
	Property Get WindowState() As WdWindowState
	Property Let WindowState(ByVal RHS As WdWindowState)
	Property Get DisplayRulers() As Boolean
	Property Let DisplayRulers(ByVal RHS As Boolean)
	Property Get DisplayVerticalRuler() As Boolean
	Property Let DisplayVerticalRuler(ByVal RHS As Boolean)
	Property Get View() As View
	Property Get Type() As WdWindowType
	Property Get Next() As Window
	Property Get Previous() As Window
	Property Get WindowNumber() As Long
	Property Get DisplayVerticalScrollBar() As Boolean
	Property Let DisplayVerticalScrollBar(ByVal RHS As Boolean)
	Property Get DisplayHorizontalScrollBar() As Boolean
	Property Let DisplayHorizontalScrollBar(ByVal RHS As Boolean)
	Property Get StyleAreaWidth() As Single
	Property Let StyleAreaWidth(ByVal RHS As Single)
	Property Get DisplayScreenTips() As Boolean
	Property Let DisplayScreenTips(ByVal RHS As Boolean)
	Property Get HorizontalPercentScrolled() As Long
	Property Let HorizontalPercentScrolled(ByVal RHS As Long)
	Property Get VerticalPercentScrolled() As Long
	Property Let VerticalPercentScrolled(ByVal RHS As Long)
	Property Get DocumentMap() As Boolean
	Property Let DocumentMap(ByVal RHS As Boolean)
	Property Get Active() As Boolean
	Property Get DocumentMapPercentWidth() As Long
	Property Let DocumentMapPercentWidth(ByVal RHS As Long)
	Attribute DocumentMapPercentWidth.VB_MemberFlags = "40"
	Property Get Index() As Long
	Property Get IMEMode() As WdIMEMode
	Property Let IMEMode(ByVal RHS As WdIMEMode)
	Sub Activate()
	Sub Close(Optional ByRef SaveChanges As Variant, Optional ByRef RouteDocument As Variant)
	Sub LargeScroll(Optional ByRef Down As Variant, Optional ByRef Up As Variant, Optional ByRef ToRight As Variant, Optional ByRef ToLeft As Variant)
	Sub SmallScroll(Optional ByRef Down As Variant, Optional ByRef Up As Variant, Optional ByRef ToRight As Variant, Optional ByRef ToLeft As Variant)
	Function NewWindow() As Window
	Sub PrintOutOld(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant)
	Attribute PrintOutOld.VB_MemberFlags = "40"
	Sub PageScroll(Optional ByRef Down As Variant, Optional ByRef Up As Variant)
	Sub SetFocus()
	Function RangeFromPoint(ByVal x As Long, ByVal y As Long) As Object
	Sub ScrollIntoView(ByVal obj As Object, Optional ByRef Start As Variant)
	Sub GetPoint(ByRef ScreenPixelsLeft As Long, ByRef ScreenPixelsTop As Long, ByRef ScreenPixelsWidth As Long, ByRef ScreenPixelsHeight As Long, ByVal obj As Object)
	Sub PrintOut2000(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant, Optional ByRef PrintZoomColumn As Variant, Optional ByRef PrintZoomRow As Variant, Optional ByRef PrintZoomPaperWidth As Variant, Optional ByRef PrintZoomPaperHeight As Variant)
	Attribute PrintOut2000.VB_MemberFlags = "40"
	Property Get UsableWidth() As Long
	Property Get UsableHeight() As Long
	Property Get EnvelopeVisible() As Boolean
	Property Let EnvelopeVisible(ByVal RHS As Boolean)
	Property Get DisplayRightRuler() As Boolean
	Property Let DisplayRightRuler(ByVal RHS As Boolean)
	Property Get DisplayLeftScrollBar() As Boolean
	Property Let DisplayLeftScrollBar(ByVal RHS As Boolean)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Sub PrintOut(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant, Optional ByRef PrintZoomColumn As Variant, Optional ByRef PrintZoomRow As Variant, Optional ByRef PrintZoomPaperWidth As Variant, Optional ByRef PrintZoomPaperHeight As Variant)
	Sub ToggleShowAllReviewers()
	Attribute ToggleShowAllReviewers.VB_MemberFlags = "40"
	Property Get Thumbnails() As Boolean
	Property Let Thumbnails(ByVal RHS As Boolean)
	Property Get ShowSourceDocuments() As WdShowSourceDocuments
	Property Let ShowSourceDocuments(ByVal RHS As WdShowSourceDocuments)
	Sub ToggleRibbon()
	Property Get Hwnd() As Long
	Property Let DispLog(ByVal RHS As String)
	Attribute DispLog.VB_MemberFlags = "40"
	Property Let DispLogPage(ByVal RHS As Long)
	Attribute DispLogPage.VB_MemberFlags = "40"
	Sub EndDispLog()
	Attribute EndDispLog.VB_MemberFlags = "40"
	Sub DispLogDirtyPage(ByVal iPage As Long)
	Attribute DispLogDirtyPage.VB_MemberFlags = "40"
	Sub DispLogUpdateWwd()
	Attribute DispLogUpdateWwd.VB_MemberFlags = "40"
End Class

Class Windows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As Window
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef Window As Variant) As Window
	Sub Arrange(Optional ByRef ArrangeStyle As Variant)
	Function CompareSideBySideWith(ByRef Document As Variant) As Boolean
	Function BreakSideBySide() As Boolean
	Sub ResetPositionsSideBySide()
	Property Get SyncScrollingSideBySide() As Boolean
	Property Let SyncScrollingSideBySide(ByVal RHS As Boolean)
End Class

Class Pane
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Document() As Document
	Property Get Selection() As Selection
	Property Get DisplayRulers() As Boolean
	Property Let DisplayRulers(ByVal RHS As Boolean)
	Property Get DisplayVerticalRuler() As Boolean
	Property Let DisplayVerticalRuler(ByVal RHS As Boolean)
	Property Get Zooms() As Zooms
	Property Get Index() As Long
	Property Get View() As View
	Property Get Next() As Pane
	Property Get Previous() As Pane
	Property Get HorizontalPercentScrolled() As Long
	Property Let HorizontalPercentScrolled(ByVal RHS As Long)
	Property Get VerticalPercentScrolled() As Long
	Property Let VerticalPercentScrolled(ByVal RHS As Long)
	Property Get MinimumFontSize() As Long
	Property Let MinimumFontSize(ByVal RHS As Long)
	Property Get BrowseToWindow() As Boolean
	Property Let BrowseToWindow(ByVal RHS As Boolean)
	Attribute BrowseToWindow.VB_MemberFlags = "40"
	Property Get BrowseWidth() As Long
	Sub Activate()
	Sub Close()
	Sub LargeScroll(Optional ByRef Down As Variant, Optional ByRef Up As Variant, Optional ByRef ToRight As Variant, Optional ByRef ToLeft As Variant)
	Sub SmallScroll(Optional ByRef Down As Variant, Optional ByRef Up As Variant, Optional ByRef ToRight As Variant, Optional ByRef ToLeft As Variant)
	Sub AutoScroll(ByVal Velocity As Long)
	Sub PageScroll(Optional ByRef Down As Variant, Optional ByRef Up As Variant)
	Sub NewFrameset()
	Sub TOCInFrameset()
	Property Get Frameset() As Frameset
	Property Get Pages() As Pages
End Class

Class Panes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Pane
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef SplitVertical As Variant) As Pane
End Class

Class Range
	Attribute Lib_Closed = True
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Attribute Text.VB_UserMemId = 0
	Property Get FormattedText() As Range
	Property Let FormattedText(ByVal RHS As Range)
	Property Get Start() As Long
	Property Let Start(ByVal RHS As Long)
	Property Get End() As Long
	Property Let End(ByVal RHS As Long)
	Property Get Font() As Font
	Property Let Font(ByVal RHS As Font)
	Property Get Duplicate() As Range
	Property Get StoryType() As WdStoryType
	Property Get Tables() As Tables
	Property Get Words() As Words
	Property Get Sentences() As Sentences
	Property Get Characters() As Characters
	Property Get Footnotes() As Footnotes
	Property Get Endnotes() As Endnotes
	Property Get Comments() As Comments
	Property Get Cells() As Cells
	Property Get Sections() As Sections
	Property Get Paragraphs() As Paragraphs
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Property Get TextRetrievalMode() As TextRetrievalMode
	Property Let TextRetrievalMode(ByVal RHS As TextRetrievalMode)
	Property Get Fields() As Fields
	Property Get FormFields() As FormFields
	Property Get Frames() As Frames
	Property Get ParagraphFormat() As ParagraphFormat
	Property Let ParagraphFormat(ByVal RHS As ParagraphFormat)
	Property Get ListFormat() As ListFormat
	Property Get Bookmarks() As Bookmarks
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Bold() As Long
	Property Let Bold(ByVal RHS As Long)
	Property Get Italic() As Long
	Property Let Italic(ByVal RHS As Long)
	Property Get Underline() As WdUnderline
	Property Let Underline(ByVal RHS As WdUnderline)
	Property Get EmphasisMark() As WdEmphasisMark
	Property Let EmphasisMark(ByVal RHS As WdEmphasisMark)
	Property Get DisableCharacterSpaceGrid() As Boolean
	Property Let DisableCharacterSpaceGrid(ByVal RHS As Boolean)
	Property Get Revisions() As Revisions
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get StoryLength() As Long
	Property Get LanguageID() As WdLanguageID
	Property Let LanguageID(ByVal RHS As WdLanguageID)
	Property Get SynonymInfo() As SynonymInfo
	Property Get Hyperlinks() As Hyperlinks
	Property Get ListParagraphs() As ListParagraphs
	Property Get Subdocuments() As Subdocuments
	Property Get GrammarChecked() As Boolean
	Property Let GrammarChecked(ByVal RHS As Boolean)
	Property Get SpellingChecked() As Boolean
	Property Let SpellingChecked(ByVal RHS As Boolean)
	Property Get HighlightColorIndex() As WdColorIndex
	Property Let HighlightColorIndex(ByVal RHS As WdColorIndex)
	Property Get Columns() As Columns
	Property Get Rows() As Rows
	Property Get CanEdit() As Long
	Attribute CanEdit.VB_MemberFlags = "40"
	Property Get CanPaste() As Long
	Attribute CanPaste.VB_MemberFlags = "40"
	Property Get IsEndOfRowMark() As Boolean
	Property Get BookmarkID() As Long
	Property Get PreviousBookmarkID() As Long
	Property Get Find() As Find
	Property Get PageSetup() As PageSetup
	Property Let PageSetup(ByVal RHS As PageSetup)
	Property Get ShapeRange() As ShapeRange
	Property Get Case() As WdCharacterCase
	Property Let Case(ByVal RHS As WdCharacterCase)
	Property Get Information(ByVal Type As WdInformation) As Variant
	Property Get ReadabilityStatistics() As ReadabilityStatistics
	Property Get GrammaticalErrors() As ProofreadingErrors
	Property Get SpellingErrors() As ProofreadingErrors
	Property Get Orientation() As WdTextOrientation
	Property Let Orientation(ByVal RHS As WdTextOrientation)
	Property Get InlineShapes() As InlineShapes
	Property Get NextStoryRange() As Range
	Property Get LanguageIDFarEast() As WdLanguageID
	Property Let LanguageIDFarEast(ByVal RHS As WdLanguageID)
	Property Get LanguageIDOther() As WdLanguageID
	Property Let LanguageIDOther(ByVal RHS As WdLanguageID)
	Sub Select()
	Sub SetRange(ByVal Start As Long, ByVal End As Long)
	Sub Collapse(Optional ByRef Direction As Variant)
	Sub InsertBefore(ByVal Text As String)
	Sub InsertAfter(ByVal Text As String)
	Function Next(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Range
	Function Previous(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Range
	Function StartOf(Optional ByRef Unit As Variant, Optional ByRef Extend As Variant) As Long
	Function EndOf(Optional ByRef Unit As Variant, Optional ByRef Extend As Variant) As Long
	Function Move(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Function MoveStart(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Function MoveEnd(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Function MoveWhile(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveStartWhile(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveEndWhile(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveUntil(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveStartUntil(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveEndUntil(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Sub Cut()
	Sub Copy()
	Sub Paste()
	Sub InsertBreak(Optional ByRef Type As Variant)
	Sub InsertFile(ByVal FileName As String, Optional ByRef Range As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef Link As Variant, Optional ByRef Attachment As Variant)
	Function InStory(ByVal Range As Range) As Boolean
	Function InRange(ByVal Range As Range) As Boolean
	Function Delete(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Sub WholeStory()
	Function Expand(Optional ByRef Unit As Variant) As Long
	Sub InsertParagraph()
	Sub InsertParagraphAfter()
	Function ConvertToTableOld(Optional ByRef Separator As Variant, Optional ByRef NumRows As Variant, Optional ByRef NumColumns As Variant, Optional ByRef InitialColumnWidth As Variant, Optional ByRef Format As Variant, Optional ByRef ApplyBorders As Variant, Optional ByRef ApplyShading As Variant, Optional ByRef ApplyFont As Variant, Optional ByRef ApplyColor As Variant, Optional ByRef ApplyHeadingRows As Variant, Optional ByRef ApplyLastRow As Variant, Optional ByRef ApplyFirstColumn As Variant, Optional ByRef ApplyLastColumn As Variant, Optional ByRef AutoFit As Variant) As Table
	Attribute ConvertToTableOld.VB_MemberFlags = "40"
	Sub InsertDateTimeOld(Optional ByRef DateTimeFormat As Variant, Optional ByRef InsertAsField As Variant, Optional ByRef InsertAsFullWidth As Variant)
	Attribute InsertDateTimeOld.VB_MemberFlags = "40"
	Sub InsertSymbol(ByVal CharacterNumber As Long, Optional ByRef Font As Variant, Optional ByRef Unicode As Variant, Optional ByRef Bias As Variant)
	Sub InsertCrossReference_2002(ByRef ReferenceType As Variant, ByVal ReferenceKind As WdReferenceKind, ByRef ReferenceItem As Variant, Optional ByRef InsertAsHyperlink As Variant, Optional ByRef IncludePosition As Variant)
	Attribute InsertCrossReference_2002.VB_MemberFlags = "40"
	Sub InsertCaptionXP(ByRef Label As Variant, Optional ByRef Title As Variant, Optional ByRef TitleAutoText As Variant, Optional ByRef Position As Variant)
	Attribute InsertCaptionXP.VB_MemberFlags = "40"
	Sub CopyAsPicture()
	Sub SortOld(Optional ByRef ExcludeHeader As Variant, Optional ByRef FieldNumber As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef FieldNumber2 As Variant, Optional ByRef SortFieldType2 As Variant, Optional ByRef SortOrder2 As Variant, Optional ByRef FieldNumber3 As Variant, Optional ByRef SortFieldType3 As Variant, Optional ByRef SortOrder3 As Variant, Optional ByRef SortColumn As Variant, Optional ByRef Separator As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef LanguageID As Variant)
	Attribute SortOld.VB_MemberFlags = "40"
	Sub SortAscending()
	Sub SortDescending()
	Function IsEqual(ByVal Range As Range) As Boolean
	Function Calculate() As Single
	Function GoTo(Optional ByRef What As Variant, Optional ByRef Which As Variant, Optional ByRef Count As Variant, Optional ByRef Name As Variant) As Range
	Function GoToNext(ByVal What As WdGoToItem) As Range
	Function GoToPrevious(ByVal What As WdGoToItem) As Range
	Sub PasteSpecial(Optional ByRef IconIndex As Variant, Optional ByRef Link As Variant, Optional ByRef Placement As Variant, Optional ByRef DisplayAsIcon As Variant, Optional ByRef DataType As Variant, Optional ByRef IconFileName As Variant, Optional ByRef IconLabel As Variant)
	Sub LookupNameProperties()
	Function ComputeStatistics(ByVal Statistic As WdStatistic) As Long
	Sub Relocate(ByVal Direction As Long)
	Sub CheckSynonyms()
	Sub SubscribeTo(ByVal Edition As String, Optional ByRef Format As Variant)
	Attribute SubscribeTo.VB_MemberFlags = "40"
	Sub CreatePublisher(Optional ByRef Edition As Variant, Optional ByRef ContainsPICT As Variant, Optional ByRef ContainsRTF As Variant, Optional ByRef ContainsText As Variant)
	Attribute CreatePublisher.VB_MemberFlags = "40"
	Sub InsertAutoText()
	Sub InsertDatabase(Optional ByRef Format As Variant, Optional ByRef Style As Variant, Optional ByRef LinkToSource As Variant, Optional ByRef Connection As Variant, Optional ByRef SQLStatement As Variant, Optional ByRef SQLStatement1 As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef DataSource As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef IncludeFields As Variant)
	Sub AutoFormat()
	Sub CheckGrammar()
	Sub CheckSpelling(Optional ByRef CustomDictionary As Variant, Optional ByRef IgnoreUppercase As Variant, Optional ByRef AlwaysSuggest As Variant, Optional ByRef CustomDictionary2 As Variant, Optional ByRef CustomDictionary3 As Variant, Optional ByRef CustomDictionary4 As Variant, Optional ByRef CustomDictionary5 As Variant, Optional ByRef CustomDictionary6 As Variant, Optional ByRef CustomDictionary7 As Variant, Optional ByRef CustomDictionary8 As Variant, Optional ByRef CustomDictionary9 As Variant, Optional ByRef CustomDictionary10 As Variant)
	Function GetSpellingSuggestions(Optional ByRef CustomDictionary As Variant, Optional ByRef IgnoreUppercase As Variant, Optional ByRef MainDictionary As Variant, Optional ByRef SuggestionMode As Variant, Optional ByRef CustomDictionary2 As Variant, Optional ByRef CustomDictionary3 As Variant, Optional ByRef CustomDictionary4 As Variant, Optional ByRef CustomDictionary5 As Variant, Optional ByRef CustomDictionary6 As Variant, Optional ByRef CustomDictionary7 As Variant, Optional ByRef CustomDictionary8 As Variant, Optional ByRef CustomDictionary9 As Variant, Optional ByRef CustomDictionary10 As Variant) As SpellingSuggestions
	Sub InsertParagraphBefore()
	Sub NextSubdocument()
	Sub PreviousSubdocument()
	Sub ConvertHangulAndHanja(Optional ByRef ConversionsMode As Variant, Optional ByRef FastConversion As Variant, Optional ByRef CheckHangulEnding As Variant, Optional ByRef EnableRecentOrdering As Variant, Optional ByRef CustomDictionary As Variant)
	Sub PasteAsNestedTable()
	Sub ModifyEnclosure(ByRef Style As Variant, Optional ByRef Symbol As Variant, Optional ByRef EnclosedText As Variant)
	Sub PhoneticGuide(ByVal Text As String, Optional ByVal Alignment As WdPhoneticGuideAlignmentType, Optional ByVal Raise As Long, Optional ByVal FontSize As Long, Optional ByVal FontName As String)
	Sub InsertDateTime(Optional ByRef DateTimeFormat As Variant, Optional ByRef InsertAsField As Variant, Optional ByRef InsertAsFullWidth As Variant, Optional ByRef DateLanguage As Variant, Optional ByRef CalendarType As Variant)
	Sub Sort(Optional ByRef ExcludeHeader As Variant, Optional ByRef FieldNumber As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef FieldNumber2 As Variant, Optional ByRef SortFieldType2 As Variant, Optional ByRef SortOrder2 As Variant, Optional ByRef FieldNumber3 As Variant, Optional ByRef SortFieldType3 As Variant, Optional ByRef SortOrder3 As Variant, Optional ByRef SortColumn As Variant, Optional ByRef Separator As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef BidiSort As Variant, Optional ByRef IgnoreThe As Variant, Optional ByRef IgnoreKashida As Variant, Optional ByRef IgnoreDiacritics As Variant, Optional ByRef IgnoreHe As Variant, Optional ByRef LanguageID As Variant)
	Sub DetectLanguage()
	Function ConvertToTable(Optional ByRef Separator As Variant, Optional ByRef NumRows As Variant, Optional ByRef NumColumns As Variant, Optional ByRef InitialColumnWidth As Variant, Optional ByRef Format As Variant, Optional ByRef ApplyBorders As Variant, Optional ByRef ApplyShading As Variant, Optional ByRef ApplyFont As Variant, Optional ByRef ApplyColor As Variant, Optional ByRef ApplyHeadingRows As Variant, Optional ByRef ApplyLastRow As Variant, Optional ByRef ApplyFirstColumn As Variant, Optional ByRef ApplyLastColumn As Variant, Optional ByRef AutoFit As Variant, Optional ByRef AutoFitBehavior As Variant, Optional ByRef DefaultTableBehavior As Variant) As Table
	Sub TCSCConverter(Optional ByVal WdTCSCConverterDirection As WdTCSCConverterDirection, Optional ByVal CommonTerms As Boolean, Optional ByVal UseVariants As Boolean)
	Property Get LanguageDetected() As Boolean
	Property Let LanguageDetected(ByVal RHS As Boolean)
	Property Get FitTextWidth() As Single
	Property Let FitTextWidth(ByVal RHS As Single)
	Property Get HorizontalInVertical() As WdHorizontalInVerticalType
	Property Let HorizontalInVertical(ByVal RHS As WdHorizontalInVerticalType)
	Property Get TwoLinesInOne() As WdTwoLinesInOneType
	Property Let TwoLinesInOne(ByVal RHS As WdTwoLinesInOneType)
	Property Get CombineCharacters() As Boolean
	Property Let CombineCharacters(ByVal RHS As Boolean)
	Property Get NoProofing() As Long
	Property Let NoProofing(ByVal RHS As Long)
	Property Get TopLevelTables() As Tables
	Property Get Scripts() As Office.Scripts
	Property Get CharacterWidth() As WdCharacterWidth
	Property Let CharacterWidth(ByVal RHS As WdCharacterWidth)
	Property Get Kana() As WdKana
	Property Let Kana(ByVal RHS As WdKana)
	Property Get BoldBi() As Long
	Property Let BoldBi(ByVal RHS As Long)
	Property Get ItalicBi() As Long
	Property Let ItalicBi(ByVal RHS As Long)
	Property Get ID() As String
	Property Let ID(ByVal RHS As String)
	Property Get HTMLDivisions() As HTMLDivisions
	Property Get SmartTags() As SmartTags
	Attribute SmartTags.VB_MemberFlags = "40"
	Property Get ShowAll() As Boolean
	Property Let ShowAll(ByVal RHS As Boolean)
	Property Get Document() As Document
	Property Get FootnoteOptions() As FootnoteOptions
	Property Get EndnoteOptions() As EndnoteOptions
	Sub PasteAndFormat(ByVal Type As WdRecoveryType)
	Sub PasteExcelTable(ByVal LinkedToExcel As Boolean, ByVal WordFormatting As Boolean, ByVal RTF As Boolean)
	Sub PasteAppendTable()
	Property Get XMLNodes() As XMLNodes
	Attribute XMLNodes.VB_MemberFlags = "40"
	Property Get XMLParentNode() As XMLNode
	Attribute XMLParentNode.VB_MemberFlags = "40"
	Property Get Editors() As Editors
	Property Get XML(Optional ByVal DataOnly As Boolean) As String
	Property Get EnhMetaFileBits() As Variant
	Function GoToEditableRange(Optional ByRef EditorID As Variant) As Range
	Sub InsertXML(ByVal XML As String, Optional ByRef Transform As Variant)
	Sub InsertCaption(ByRef Label As Variant, Optional ByRef Title As Variant, Optional ByRef TitleAutoText As Variant, Optional ByRef Position As Variant, Optional ByRef ExcludeLabel As Variant)
	Sub InsertCrossReference(ByRef ReferenceType As Variant, ByVal ReferenceKind As WdReferenceKind, ByRef ReferenceItem As Variant, Optional ByRef InsertAsHyperlink As Variant, Optional ByRef IncludePosition As Variant, Optional ByRef SeparateNumbers As Variant, Optional ByRef SeparatorString As Variant)
	Property Get OMaths() As OMaths
	Property Get CharacterStyle() As Variant
	Property Get ParagraphStyle() As Variant
	Property Get ListStyle() As Variant
	Property Get TableStyle() As Variant
	Property Get ContentControls() As ContentControls
	Sub ExportFragment(ByVal FileName As String, ByVal Format As WdSaveFormat)
	Property Get WordOpenXML() As String
	Sub SetListLevel(ByVal Level As Integer)
	Sub InsertAlignmentTab(ByVal Alignment As Long, Optional ByVal RelativeTo As Long)
	Property Get ParentContentControl() As ContentControl
	Sub ImportFragment(ByVal FileName As String, Optional ByVal MatchDestination As Boolean)
	Sub ExportAsFixedFormat(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal ExportCurrentPage As Boolean, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
	Property Get Locks() As CoAuthLocks
	Property Get Updates() As CoAuthUpdates
	Property Get Conflicts() As Conflicts
	Property Get TextVisibleOnScreen() As Long
	Sub SortByHeadings(Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef BidiSort As Variant, Optional ByRef IgnoreThe As Variant, Optional ByRef IgnoreKashida As Variant, Optional ByRef IgnoreDiacritics As Variant, Optional ByRef IgnoreHe As Variant, Optional ByRef LanguageID As Variant)
	Sub ExportAsFixedFormat2(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal ExportCurrentPage As Boolean, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal OptimizeForImageQuality As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
	Sub ExportAsFixedFormat3(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal ExportCurrentPage As Boolean, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal OptimizeForImageQuality As Boolean, Optional ByVal ImproveExportTagging As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
End Class

Class ListFormat
	Attribute Lib_Closed = True
	Property Get ListLevelNumber() As Long
	Property Let ListLevelNumber(ByVal RHS As Long)
	Property Get List() As List
	Property Get ListTemplate() As ListTemplate
	Property Get ListValue() As Long
	Property Get SingleList() As Boolean
	Property Get SingleListTemplate() As Boolean
	Property Get ListType() As WdListType
	Property Get ListString() As String
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function CanContinuePreviousList(ByVal ListTemplate As ListTemplate) As WdContinue
	Sub RemoveNumbers(Optional ByRef NumberType As Variant)
	Sub ConvertNumbersToText(Optional ByRef NumberType As Variant)
	Function CountNumberedItems(Optional ByRef NumberType As Variant, Optional ByRef Level As Variant) As Long
	Sub ApplyBulletDefaultOld()
	Attribute ApplyBulletDefaultOld.VB_MemberFlags = "40"
	Sub ApplyNumberDefaultOld()
	Attribute ApplyNumberDefaultOld.VB_MemberFlags = "40"
	Sub ApplyOutlineNumberDefaultOld()
	Attribute ApplyOutlineNumberDefaultOld.VB_MemberFlags = "40"
	Sub ApplyListTemplateOld(ByVal ListTemplate As ListTemplate, Optional ByRef ContinuePreviousList As Variant, Optional ByRef ApplyTo As Variant)
	Attribute ApplyListTemplateOld.VB_MemberFlags = "40"
	Sub ListOutdent()
	Sub ListIndent()
	Sub ApplyBulletDefault(Optional ByRef DefaultListBehavior As Variant)
	Sub ApplyNumberDefault(Optional ByRef DefaultListBehavior As Variant)
	Sub ApplyOutlineNumberDefault(Optional ByRef DefaultListBehavior As Variant)
	Sub ApplyListTemplate(ByVal ListTemplate As ListTemplate, Optional ByRef ContinuePreviousList As Variant, Optional ByRef ApplyTo As Variant, Optional ByRef DefaultListBehavior As Variant)
	Property Get ListPictureBullet() As InlineShape
	Sub ApplyListTemplateWithLevel(ByVal ListTemplate As ListTemplate, Optional ByRef ContinuePreviousList As Variant, Optional ByRef ApplyTo As Variant, Optional ByRef DefaultListBehavior As Variant, Optional ByRef ApplyLevel As Variant)
End Class

Class Find
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Forward() As Boolean
	Property Let Forward(ByVal RHS As Boolean)
	Property Get Font() As Font
	Property Let Font(ByVal RHS As Font)
	Property Get Found() As Boolean
	Property Get MatchAllWordForms() As Boolean
	Property Let MatchAllWordForms(ByVal RHS As Boolean)
	Property Get MatchCase() As Boolean
	Property Let MatchCase(ByVal RHS As Boolean)
	Property Get MatchWildcards() As Boolean
	Property Let MatchWildcards(ByVal RHS As Boolean)
	Property Get MatchSoundsLike() As Boolean
	Property Let MatchSoundsLike(ByVal RHS As Boolean)
	Property Get MatchWholeWord() As Boolean
	Property Let MatchWholeWord(ByVal RHS As Boolean)
	Property Get MatchFuzzy() As Boolean
	Property Let MatchFuzzy(ByVal RHS As Boolean)
	Property Get MatchByte() As Boolean
	Property Let MatchByte(ByVal RHS As Boolean)
	Property Get ParagraphFormat() As ParagraphFormat
	Property Let ParagraphFormat(ByVal RHS As ParagraphFormat)
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get LanguageID() As WdLanguageID
	Property Let LanguageID(ByVal RHS As WdLanguageID)
	Property Get Highlight() As Long
	Property Let Highlight(ByVal RHS As Long)
	Property Get Replacement() As Replacement
	Property Get Frame() As Frame
	Property Get Wrap() As WdFindWrap
	Property Let Wrap(ByVal RHS As WdFindWrap)
	Property Get Format() As Boolean
	Property Let Format(ByVal RHS As Boolean)
	Property Get LanguageIDFarEast() As WdLanguageID
	Property Let LanguageIDFarEast(ByVal RHS As WdLanguageID)
	Property Get LanguageIDOther() As WdLanguageID
	Property Let LanguageIDOther(ByVal RHS As WdLanguageID)
	Property Get CorrectHangulEndings() As Boolean
	Property Let CorrectHangulEndings(ByVal RHS As Boolean)
	Function ExecuteOld(Optional ByRef FindText As Variant, Optional ByRef MatchCase As Variant, Optional ByRef MatchWholeWord As Variant, Optional ByRef MatchWildcards As Variant, Optional ByRef MatchSoundsLike As Variant, Optional ByRef MatchAllWordForms As Variant, Optional ByRef Forward As Variant, Optional ByRef Wrap As Variant, Optional ByRef Format As Variant, Optional ByRef ReplaceWith As Variant, Optional ByRef Replace As Variant) As Boolean
	Attribute ExecuteOld.VB_MemberFlags = "40"
	Sub ClearFormatting()
	Sub SetAllFuzzyOptions()
	Sub ClearAllFuzzyOptions()
	Function Execute(Optional ByRef FindText As Variant, Optional ByRef MatchCase As Variant, Optional ByRef MatchWholeWord As Variant, Optional ByRef MatchWildcards As Variant, Optional ByRef MatchSoundsLike As Variant, Optional ByRef MatchAllWordForms As Variant, Optional ByRef Forward As Variant, Optional ByRef Wrap As Variant, Optional ByRef Format As Variant, Optional ByRef ReplaceWith As Variant, Optional ByRef Replace As Variant, Optional ByRef MatchKashida As Variant, Optional ByRef MatchDiacritics As Variant, Optional ByRef MatchAlefHamza As Variant, Optional ByRef MatchControl As Variant) As Boolean
	Property Get NoProofing() As Long
	Property Let NoProofing(ByVal RHS As Long)
	Property Get MatchKashida() As Boolean
	Property Let MatchKashida(ByVal RHS As Boolean)
	Property Get MatchDiacritics() As Boolean
	Property Let MatchDiacritics(ByVal RHS As Boolean)
	Property Get MatchAlefHamza() As Boolean
	Property Let MatchAlefHamza(ByVal RHS As Boolean)
	Property Get MatchControl() As Boolean
	Property Let MatchControl(ByVal RHS As Boolean)
	Property Get MatchPhrase() As Boolean
	Property Let MatchPhrase(ByVal RHS As Boolean)
	Property Get MatchPrefix() As Boolean
	Property Let MatchPrefix(ByVal RHS As Boolean)
	Property Get MatchSuffix() As Boolean
	Property Let MatchSuffix(ByVal RHS As Boolean)
	Property Get IgnoreSpace() As Boolean
	Property Let IgnoreSpace(ByVal RHS As Boolean)
	Property Get IgnorePunct() As Boolean
	Property Let IgnorePunct(ByVal RHS As Boolean)
	Function HitHighlight(ByRef FindText As Variant, Optional ByRef HighlightColor As Variant, Optional ByRef TextColor As Variant, Optional ByRef MatchCase As Variant, Optional ByRef MatchWholeWord As Variant, Optional ByRef MatchPrefix As Variant, Optional ByRef MatchSuffix As Variant, Optional ByRef MatchPhrase As Variant, Optional ByRef MatchWildcards As Variant, Optional ByRef MatchSoundsLike As Variant, Optional ByRef MatchAllWordForms As Variant, Optional ByRef MatchByte As Variant, Optional ByRef MatchFuzzy As Variant, Optional ByRef MatchKashida As Variant, Optional ByRef MatchDiacritics As Variant, Optional ByRef MatchAlefHamza As Variant, Optional ByRef MatchControl As Variant, Optional ByRef IgnoreSpace As Variant, Optional ByRef IgnorePunct As Variant, Optional ByRef HanjaPhoneticHangul As Variant) As Boolean
	Function ClearHitHighlight() As Boolean
	Function Execute2007(Optional ByRef FindText As Variant, Optional ByRef MatchCase As Variant, Optional ByRef MatchWholeWord As Variant, Optional ByRef MatchWildcards As Variant, Optional ByRef MatchSoundsLike As Variant, Optional ByRef MatchAllWordForms As Variant, Optional ByRef Forward As Variant, Optional ByRef Wrap As Variant, Optional ByRef Format As Variant, Optional ByRef ReplaceWith As Variant, Optional ByRef Replace As Variant, Optional ByRef MatchKashida As Variant, Optional ByRef MatchDiacritics As Variant, Optional ByRef MatchAlefHamza As Variant, Optional ByRef MatchControl As Variant, Optional ByRef MatchPrefix As Variant, Optional ByRef MatchSuffix As Variant, Optional ByRef MatchPhrase As Variant, Optional ByRef IgnoreSpace As Variant, Optional ByRef IgnorePunct As Variant) As Boolean
	Property Get HanjaPhoneticHangul() As Boolean
	Property Let HanjaPhoneticHangul(ByVal RHS As Boolean)
End Class

Class Replacement
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Font() As Font
	Property Let Font(ByVal RHS As Font)
	Property Get ParagraphFormat() As ParagraphFormat
	Property Let ParagraphFormat(ByVal RHS As ParagraphFormat)
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get LanguageID() As WdLanguageID
	Property Let LanguageID(ByVal RHS As WdLanguageID)
	Property Get Highlight() As Long
	Property Let Highlight(ByVal RHS As Long)
	Property Get Frame() As Frame
	Property Get LanguageIDFarEast() As WdLanguageID
	Property Let LanguageIDFarEast(ByVal RHS As WdLanguageID)
	Sub ClearFormatting()
	Property Get NoProofing() As Long
	Property Let NoProofing(ByVal RHS As Long)
End Class

Class Characters
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get First() As Range
	Property Get Last() As Range
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Range
	Attribute Item.VB_UserMemId = 0
End Class

Class Words
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get First() As Range
	Property Get Last() As Range
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Range
	Attribute Item.VB_UserMemId = 0
End Class

Class Sentences
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get First() As Range
	Property Get Last() As Range
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Range
	Attribute Item.VB_UserMemId = 0
End Class

Class Sections
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get First() As Section
	Property Get Last() As Section
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get PageSetup() As PageSetup
	Property Let PageSetup(ByVal RHS As PageSetup)
	Function Item(ByVal Index As Long) As Section
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef Range As Variant, Optional ByRef Start As Variant) As Section
End Class

Class Section
	Attribute Lib_Closed = True
	Property Get Range() As Range
	Attribute Range.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get PageSetup() As PageSetup
	Property Let PageSetup(ByVal RHS As PageSetup)
	Property Get Headers() As HeadersFooters
	Property Get Footers() As HeadersFooters
	Property Get ProtectedForForms() As Boolean
	Property Let ProtectedForForms(ByVal RHS As Boolean)
	Property Get Index() As Long
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
End Class

Class Paragraphs
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get First() As Paragraph
	Property Get Last() As Paragraph
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Format() As ParagraphFormat
	Property Let Format(ByVal RHS As ParagraphFormat)
	Property Get TabStops() As TabStops
	Property Let TabStops(ByVal RHS As TabStops)
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get Alignment() As WdParagraphAlignment
	Property Let Alignment(ByVal RHS As WdParagraphAlignment)
	Property Get KeepTogether() As Long
	Property Let KeepTogether(ByVal RHS As Long)
	Property Get KeepWithNext() As Long
	Property Let KeepWithNext(ByVal RHS As Long)
	Property Get PageBreakBefore() As Long
	Property Let PageBreakBefore(ByVal RHS As Long)
	Property Get NoLineNumber() As Long
	Property Let NoLineNumber(ByVal RHS As Long)
	Property Get RightIndent() As Single
	Property Let RightIndent(ByVal RHS As Single)
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get FirstLineIndent() As Single
	Property Let FirstLineIndent(ByVal RHS As Single)
	Property Get LineSpacing() As Single
	Property Let LineSpacing(ByVal RHS As Single)
	Property Get LineSpacingRule() As WdLineSpacing
	Property Let LineSpacingRule(ByVal RHS As WdLineSpacing)
	Property Get SpaceBefore() As Single
	Property Let SpaceBefore(ByVal RHS As Single)
	Property Get SpaceAfter() As Single
	Property Let SpaceAfter(ByVal RHS As Single)
	Property Get Hyphenation() As Long
	Property Let Hyphenation(ByVal RHS As Long)
	Property Get WidowControl() As Long
	Property Let WidowControl(ByVal RHS As Long)
	Property Get Shading() As Shading
	Property Get FarEastLineBreakControl() As Long
	Property Let FarEastLineBreakControl(ByVal RHS As Long)
	Property Get WordWrap() As Long
	Property Let WordWrap(ByVal RHS As Long)
	Property Get HangingPunctuation() As Long
	Property Let HangingPunctuation(ByVal RHS As Long)
	Property Get HalfWidthPunctuationOnTopOfLine() As Long
	Property Let HalfWidthPunctuationOnTopOfLine(ByVal RHS As Long)
	Property Get AddSpaceBetweenFarEastAndAlpha() As Long
	Property Let AddSpaceBetweenFarEastAndAlpha(ByVal RHS As Long)
	Property Get AddSpaceBetweenFarEastAndDigit() As Long
	Property Let AddSpaceBetweenFarEastAndDigit(ByVal RHS As Long)
	Property Get BaseLineAlignment() As WdBaselineAlignment
	Property Let BaseLineAlignment(ByVal RHS As WdBaselineAlignment)
	Property Get AutoAdjustRightIndent() As Long
	Property Let AutoAdjustRightIndent(ByVal RHS As Long)
	Property Get DisableLineHeightGrid() As Long
	Property Let DisableLineHeightGrid(ByVal RHS As Long)
	Property Get OutlineLevel() As WdOutlineLevel
	Property Let OutlineLevel(ByVal RHS As WdOutlineLevel)
	Function Item(ByVal Index As Long) As Paragraph
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef Range As Variant) As Paragraph
	Sub CloseUp()
	Sub OpenUp()
	Sub OpenOrCloseUp()
	Sub TabHangingIndent(ByVal Count As Integer)
	Sub TabIndent(ByVal Count As Integer)
	Sub Reset()
	Sub Space1()
	Sub Space15()
	Sub Space2()
	Sub IndentCharWidth(ByVal Count As Integer)
	Sub IndentFirstLineCharWidth(ByVal Count As Integer)
	Sub OutlinePromote()
	Sub OutlineDemote()
	Sub OutlineDemoteToBody()
	Sub Indent()
	Sub Outdent()
	Property Get CharacterUnitRightIndent() As Single
	Property Let CharacterUnitRightIndent(ByVal RHS As Single)
	Property Get CharacterUnitLeftIndent() As Single
	Property Let CharacterUnitLeftIndent(ByVal RHS As Single)
	Property Get CharacterUnitFirstLineIndent() As Single
	Property Let CharacterUnitFirstLineIndent(ByVal RHS As Single)
	Property Get LineUnitBefore() As Single
	Property Let LineUnitBefore(ByVal RHS As Single)
	Property Get LineUnitAfter() As Single
	Property Let LineUnitAfter(ByVal RHS As Single)
	Property Get ReadingOrder() As WdReadingOrder
	Property Let ReadingOrder(ByVal RHS As WdReadingOrder)
	Property Get SpaceBeforeAuto() As Long
	Property Let SpaceBeforeAuto(ByVal RHS As Long)
	Property Get SpaceAfterAuto() As Long
	Property Let SpaceAfterAuto(ByVal RHS As Long)
	Sub IncreaseSpacing()
	Sub DecreaseSpacing()
End Class

Class Paragraph
	Attribute Lib_Closed = True
	Property Get Range() As Range
	Attribute Range.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Format() As ParagraphFormat
	Property Let Format(ByVal RHS As ParagraphFormat)
	Property Get TabStops() As TabStops
	Property Let TabStops(ByVal RHS As TabStops)
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get DropCap() As DropCap
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get Alignment() As WdParagraphAlignment
	Property Let Alignment(ByVal RHS As WdParagraphAlignment)
	Property Get KeepTogether() As Long
	Property Let KeepTogether(ByVal RHS As Long)
	Property Get KeepWithNext() As Long
	Property Let KeepWithNext(ByVal RHS As Long)
	Property Get PageBreakBefore() As Long
	Property Let PageBreakBefore(ByVal RHS As Long)
	Property Get NoLineNumber() As Long
	Property Let NoLineNumber(ByVal RHS As Long)
	Property Get RightIndent() As Single
	Property Let RightIndent(ByVal RHS As Single)
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get FirstLineIndent() As Single
	Property Let FirstLineIndent(ByVal RHS As Single)
	Property Get LineSpacing() As Single
	Property Let LineSpacing(ByVal RHS As Single)
	Property Get LineSpacingRule() As WdLineSpacing
	Property Let LineSpacingRule(ByVal RHS As WdLineSpacing)
	Property Get SpaceBefore() As Single
	Property Let SpaceBefore(ByVal RHS As Single)
	Property Get SpaceAfter() As Single
	Property Let SpaceAfter(ByVal RHS As Single)
	Property Get Hyphenation() As Long
	Property Let Hyphenation(ByVal RHS As Long)
	Property Get WidowControl() As Long
	Property Let WidowControl(ByVal RHS As Long)
	Property Get Shading() As Shading
	Property Get FarEastLineBreakControl() As Long
	Property Let FarEastLineBreakControl(ByVal RHS As Long)
	Property Get WordWrap() As Long
	Property Let WordWrap(ByVal RHS As Long)
	Property Get HangingPunctuation() As Long
	Property Let HangingPunctuation(ByVal RHS As Long)
	Property Get HalfWidthPunctuationOnTopOfLine() As Long
	Property Let HalfWidthPunctuationOnTopOfLine(ByVal RHS As Long)
	Property Get AddSpaceBetweenFarEastAndAlpha() As Long
	Property Let AddSpaceBetweenFarEastAndAlpha(ByVal RHS As Long)
	Property Get AddSpaceBetweenFarEastAndDigit() As Long
	Property Let AddSpaceBetweenFarEastAndDigit(ByVal RHS As Long)
	Property Get BaseLineAlignment() As WdBaselineAlignment
	Property Let BaseLineAlignment(ByVal RHS As WdBaselineAlignment)
	Property Get AutoAdjustRightIndent() As Long
	Property Let AutoAdjustRightIndent(ByVal RHS As Long)
	Property Get DisableLineHeightGrid() As Long
	Property Let DisableLineHeightGrid(ByVal RHS As Long)
	Property Get OutlineLevel() As WdOutlineLevel
	Property Let OutlineLevel(ByVal RHS As WdOutlineLevel)
	Sub CloseUp()
	Sub OpenUp()
	Sub OpenOrCloseUp()
	Sub TabHangingIndent(ByVal Count As Integer)
	Sub TabIndent(ByVal Count As Integer)
	Sub Reset()
	Sub Space1()
	Sub Space15()
	Sub Space2()
	Sub IndentCharWidth(ByVal Count As Integer)
	Sub IndentFirstLineCharWidth(ByVal Count As Integer)
	Function Next(Optional ByRef Count As Variant) As Paragraph
	Function Previous(Optional ByRef Count As Variant) As Paragraph
	Sub OutlinePromote()
	Sub OutlineDemote()
	Sub OutlineDemoteToBody()
	Sub Indent()
	Sub Outdent()
	Property Get CharacterUnitRightIndent() As Single
	Property Let CharacterUnitRightIndent(ByVal RHS As Single)
	Property Get CharacterUnitLeftIndent() As Single
	Property Let CharacterUnitLeftIndent(ByVal RHS As Single)
	Property Get CharacterUnitFirstLineIndent() As Single
	Property Let CharacterUnitFirstLineIndent(ByVal RHS As Single)
	Property Get LineUnitBefore() As Single
	Property Let LineUnitBefore(ByVal RHS As Single)
	Property Get LineUnitAfter() As Single
	Property Let LineUnitAfter(ByVal RHS As Single)
	Property Get ReadingOrder() As WdReadingOrder
	Property Let ReadingOrder(ByVal RHS As WdReadingOrder)
	Property Get ID() As String
	Property Let ID(ByVal RHS As String)
	Property Get SpaceBeforeAuto() As Long
	Property Let SpaceBeforeAuto(ByVal RHS As Long)
	Property Get SpaceAfterAuto() As Long
	Property Let SpaceAfterAuto(ByVal RHS As Long)
	Property Get IsStyleSeparator() As Boolean
	Sub SelectNumber()
	Sub ListAdvanceTo(Optional ByVal Level1 As Integer, Optional ByVal Level2 As Integer, Optional ByVal Level3 As Integer, Optional ByVal Level4 As Integer, Optional ByVal Level5 As Integer, Optional ByVal Level6 As Integer, Optional ByVal Level7 As Integer, Optional ByVal Level8 As Integer, Optional ByVal Level9 As Integer)
	Sub ResetAdvanceTo()
	Sub SeparateList()
	Sub JoinList()
	Property Get MirrorIndents() As Long
	Property Let MirrorIndents(ByVal RHS As Long)
	Property Get TextboxTightWrap() As WdTextboxTightWrap
	Property Let TextboxTightWrap(ByVal RHS As WdTextboxTightWrap)
	Property Get ListNumberOriginal(ByVal Level As Integer) As Integer
	Property Get ParaID() As Long
	Attribute ParaID.VB_MemberFlags = "40"
	Property Get TextID() As Long
	Attribute TextID.VB_MemberFlags = "40"
	Property Get CollapsedState() As Boolean
	Property Let CollapsedState(ByVal RHS As Boolean)
	Property Get CollapseHeadingByDefault() As Boolean
	Property Let CollapseHeadingByDefault(ByVal RHS As Boolean)
End Class

Class DropCap
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Position() As WdDropPosition
	Property Let Position(ByVal RHS As WdDropPosition)
	Property Get FontName() As String
	Property Let FontName(ByVal RHS As String)
	Property Get LinesToDrop() As Long
	Property Let LinesToDrop(ByVal RHS As Long)
	Property Get DistanceFromText() As Single
	Property Let DistanceFromText(ByVal RHS As Single)
	Sub Clear()
	Sub Enable()
End Class

Class TabStops
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As TabStop
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Position As Single, Optional ByRef Alignment As Variant, Optional ByRef Leader As Variant) As TabStop
	Sub ClearAll()
	Function Before(ByVal Position As Single) As TabStop
	Function After(ByVal Position As Single) As TabStop
End Class

Class TabStop
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Alignment() As WdTabAlignment
	Property Let Alignment(ByVal RHS As WdTabAlignment)
	Property Get Leader() As WdTabLeader
	Property Let Leader(ByVal RHS As WdTabLeader)
	Property Get Position() As Single
	Property Let Position(ByVal RHS As Single)
	Property Get CustomTab() As Boolean
	Property Get Next() As TabStop
	Property Get Previous() As TabStop
	Sub Clear()
End Class

Alias [_ParagraphFormat] As ParagraphFormat
Alias [_Font] As Font

Class Table
	Attribute Lib_Closed = True
	Property Get Range() As Range
	Attribute Range.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Columns() As Columns
	Property Get Rows() As Rows
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Property Get Uniform() As Boolean
	Property Get AutoFormatType() As Long
	Sub Select()
	Sub Delete()
	Sub SortOld(Optional ByRef ExcludeHeader As Variant, Optional ByRef FieldNumber As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef FieldNumber2 As Variant, Optional ByRef SortFieldType2 As Variant, Optional ByRef SortOrder2 As Variant, Optional ByRef FieldNumber3 As Variant, Optional ByRef SortFieldType3 As Variant, Optional ByRef SortOrder3 As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef LanguageID As Variant)
	Attribute SortOld.VB_MemberFlags = "40"
	Sub SortAscending()
	Sub SortDescending()
	Sub AutoFormat(Optional ByRef Format As Variant, Optional ByRef ApplyBorders As Variant, Optional ByRef ApplyShading As Variant, Optional ByRef ApplyFont As Variant, Optional ByRef ApplyColor As Variant, Optional ByRef ApplyHeadingRows As Variant, Optional ByRef ApplyLastRow As Variant, Optional ByRef ApplyFirstColumn As Variant, Optional ByRef ApplyLastColumn As Variant, Optional ByRef AutoFit As Variant)
	Sub UpdateAutoFormat()
	Function ConvertToTextOld(Optional ByRef Separator As Variant) As Range
	Attribute ConvertToTextOld.VB_MemberFlags = "40"
	Function Cell(ByVal Row As Long, ByVal Column As Long) As Cell
	Function Split(ByRef BeforeRow As Variant) As Table
	Function ConvertToText(Optional ByRef Separator As Variant, Optional ByRef NestedTables As Variant) As Range
	Sub AutoFitBehavior(ByVal Behavior As WdAutoFitBehavior)
	Sub Sort(Optional ByRef ExcludeHeader As Variant, Optional ByRef FieldNumber As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef FieldNumber2 As Variant, Optional ByRef SortFieldType2 As Variant, Optional ByRef SortOrder2 As Variant, Optional ByRef FieldNumber3 As Variant, Optional ByRef SortFieldType3 As Variant, Optional ByRef SortOrder3 As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef BidiSort As Variant, Optional ByRef IgnoreThe As Variant, Optional ByRef IgnoreKashida As Variant, Optional ByRef IgnoreDiacritics As Variant, Optional ByRef IgnoreHe As Variant, Optional ByRef LanguageID As Variant)
	Property Get Tables() As Tables
	Property Get NestingLevel() As Long
	Property Get AllowPageBreaks() As Boolean
	Property Let AllowPageBreaks(ByVal RHS As Boolean)
	Attribute AllowPageBreaks.VB_MemberFlags = "40"
	Property Get AllowAutoFit() As Boolean
	Property Let AllowAutoFit(ByVal RHS As Boolean)
	Property Get PreferredWidth() As Single
	Property Let PreferredWidth(ByVal RHS As Single)
	Property Get PreferredWidthType() As WdPreferredWidthType
	Property Let PreferredWidthType(ByVal RHS As WdPreferredWidthType)
	Property Get TopPadding() As Single
	Property Let TopPadding(ByVal RHS As Single)
	Property Get BottomPadding() As Single
	Property Let BottomPadding(ByVal RHS As Single)
	Property Get LeftPadding() As Single
	Property Let LeftPadding(ByVal RHS As Single)
	Property Get RightPadding() As Single
	Property Let RightPadding(ByVal RHS As Single)
	Property Get Spacing() As Single
	Property Let Spacing(ByVal RHS As Single)
	Property Get TableDirection() As WdTableDirection
	Property Let TableDirection(ByVal RHS As WdTableDirection)
	Property Get ID() As String
	Property Let ID(ByVal RHS As String)
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get ApplyStyleHeadingRows() As Boolean
	Property Let ApplyStyleHeadingRows(ByVal RHS As Boolean)
	Property Get ApplyStyleLastRow() As Boolean
	Property Let ApplyStyleLastRow(ByVal RHS As Boolean)
	Property Get ApplyStyleFirstColumn() As Boolean
	Property Let ApplyStyleFirstColumn(ByVal RHS As Boolean)
	Property Get ApplyStyleLastColumn() As Boolean
	Property Let ApplyStyleLastColumn(ByVal RHS As Boolean)
	Property Get ApplyStyleRowBands() As Boolean
	Property Let ApplyStyleRowBands(ByVal RHS As Boolean)
	Property Get ApplyStyleColumnBands() As Boolean
	Property Let ApplyStyleColumnBands(ByVal RHS As Boolean)
	Sub ApplyStyleDirectFormatting(ByVal StyleName As String)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get Descr() As String
	Property Let Descr(ByVal RHS As String)
End Class

Class Row
	Attribute Lib_Closed = True
	Property Get Range() As Range
	Attribute Range.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AllowBreakAcrossPages() As Long
	Property Let AllowBreakAcrossPages(ByVal RHS As Long)
	Property Get Alignment() As WdRowAlignment
	Property Let Alignment(ByVal RHS As WdRowAlignment)
	Property Get HeadingFormat() As Long
	Property Let HeadingFormat(ByVal RHS As Long)
	Property Get SpaceBetweenColumns() As Single
	Property Let SpaceBetweenColumns(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HeightRule() As WdRowHeightRule
	Property Let HeightRule(ByVal RHS As WdRowHeightRule)
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get IsLast() As Boolean
	Property Get IsFirst() As Boolean
	Property Get Index() As Long
	Property Get Cells() As Cells
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Property Get Next() As Row
	Property Get Previous() As Row
	Sub Select()
	Sub Delete()
	Sub SetLeftIndent(ByVal LeftIndent As Single, ByVal RulerStyle As WdRulerStyle)
	Sub SetHeight(ByVal RowHeight As Single, ByVal HeightRule As WdRowHeightRule)
	Function ConvertToTextOld(Optional ByRef Separator As Variant) As Range
	Attribute ConvertToTextOld.VB_MemberFlags = "40"
	Function ConvertToText(Optional ByRef Separator As Variant, Optional ByRef NestedTables As Variant) As Range
	Property Get NestingLevel() As Long
	Property Get ID() As String
	Property Let ID(ByVal RHS As String)
End Class

Class Column
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get IsFirst() As Boolean
	Property Get IsLast() As Boolean
	Property Get Index() As Long
	Property Get Cells() As Cells
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Property Get Next() As Column
	Property Get Previous() As Column
	Sub Select()
	Sub Delete()
	Sub SetWidth(ByVal ColumnWidth As Single, ByVal RulerStyle As WdRulerStyle)
	Sub AutoFit()
	Sub SortOld(Optional ByRef ExcludeHeader As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef LanguageID As Variant)
	Attribute SortOld.VB_MemberFlags = "40"
	Sub Sort(Optional ByRef ExcludeHeader As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef BidiSort As Variant, Optional ByRef IgnoreThe As Variant, Optional ByRef IgnoreKashida As Variant, Optional ByRef IgnoreDiacritics As Variant, Optional ByRef IgnoreHe As Variant, Optional ByRef LanguageID As Variant)
	Property Get NestingLevel() As Long
	Property Get PreferredWidth() As Single
	Property Let PreferredWidth(ByVal RHS As Single)
	Property Get PreferredWidthType() As WdPreferredWidthType
	Property Let PreferredWidthType(ByVal RHS As WdPreferredWidthType)
End Class

Class Cell
	Attribute Lib_Closed = True
	Property Get Range() As Range
	Attribute Range.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get RowIndex() As Long
	Property Get ColumnIndex() As Long
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HeightRule() As WdRowHeightRule
	Property Let HeightRule(ByVal RHS As WdRowHeightRule)
	Property Get VerticalAlignment() As WdCellVerticalAlignment
	Property Let VerticalAlignment(ByVal RHS As WdCellVerticalAlignment)
	Property Get Column() As Column
	Property Get Row() As Row
	Property Get Next() As Cell
	Property Get Previous() As Cell
	Property Get Shading() As Shading
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Sub Select()
	Sub Delete(Optional ByRef ShiftCells As Variant)
	Sub Formula(Optional ByRef Formula As Variant, Optional ByRef NumFormat As Variant)
	Sub SetWidth(ByVal ColumnWidth As Single, ByVal RulerStyle As WdRulerStyle)
	Sub SetHeight(ByRef RowHeight As Variant, ByVal HeightRule As WdRowHeightRule)
	Sub Merge(ByVal MergeTo As Cell)
	Sub Split(Optional ByRef NumRows As Variant, Optional ByRef NumColumns As Variant)
	Sub AutoSum()
	Property Get Tables() As Tables
	Property Get NestingLevel() As Long
	Property Get WordWrap() As Boolean
	Property Let WordWrap(ByVal RHS As Boolean)
	Property Get PreferredWidth() As Single
	Property Let PreferredWidth(ByVal RHS As Single)
	Property Get FitText() As Boolean
	Property Let FitText(ByVal RHS As Boolean)
	Property Get TopPadding() As Single
	Property Let TopPadding(ByVal RHS As Single)
	Property Get BottomPadding() As Single
	Property Let BottomPadding(ByVal RHS As Single)
	Property Get LeftPadding() As Single
	Property Let LeftPadding(ByVal RHS As Single)
	Property Get RightPadding() As Single
	Property Let RightPadding(ByVal RHS As Single)
	Property Get ID() As String
	Property Let ID(ByVal RHS As String)
	Property Get PreferredWidthType() As WdPreferredWidthType
	Property Let PreferredWidthType(ByVal RHS As WdPreferredWidthType)
End Class

Class Tables
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Table
	Attribute Item.VB_UserMemId = 0
	Function AddOld(ByVal Range As Range, ByVal NumRows As Long, ByVal NumColumns As Long) As Table
	Attribute AddOld.VB_MemberFlags = "40"
	Function Add(ByVal Range As Range, ByVal NumRows As Long, ByVal NumColumns As Long, Optional ByRef DefaultTableBehavior As Variant, Optional ByRef AutoFitBehavior As Variant) As Table
	Property Get NestingLevel() As Long
End Class

Class Rows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get AllowBreakAcrossPages() As Long
	Property Let AllowBreakAcrossPages(ByVal RHS As Long)
	Property Get Alignment() As WdRowAlignment
	Property Let Alignment(ByVal RHS As WdRowAlignment)
	Property Get HeadingFormat() As Long
	Property Let HeadingFormat(ByVal RHS As Long)
	Property Get SpaceBetweenColumns() As Single
	Property Let SpaceBetweenColumns(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HeightRule() As WdRowHeightRule
	Property Let HeightRule(ByVal RHS As WdRowHeightRule)
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get First() As Row
	Property Get Last() As Row
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Function Item(ByVal Index As Long) As Row
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef BeforeRow As Variant) As Row
	Sub Select()
	Sub Delete()
	Sub SetLeftIndent(ByVal LeftIndent As Single, ByVal RulerStyle As WdRulerStyle)
	Sub SetHeight(ByVal RowHeight As Single, ByVal HeightRule As WdRowHeightRule)
	Function ConvertToTextOld(Optional ByRef Separator As Variant) As Range
	Attribute ConvertToTextOld.VB_MemberFlags = "40"
	Sub DistributeHeight()
	Function ConvertToText(Optional ByRef Separator As Variant, Optional ByRef NestedTables As Variant) As Range
	Property Get WrapAroundText() As Long
	Property Let WrapAroundText(ByVal RHS As Long)
	Property Get DistanceTop() As Single
	Property Let DistanceTop(ByVal RHS As Single)
	Property Get DistanceBottom() As Single
	Property Let DistanceBottom(ByVal RHS As Single)
	Property Get DistanceLeft() As Single
	Property Let DistanceLeft(ByVal RHS As Single)
	Property Get DistanceRight() As Single
	Property Let DistanceRight(ByVal RHS As Single)
	Property Get HorizontalPosition() As Single
	Property Let HorizontalPosition(ByVal RHS As Single)
	Property Get VerticalPosition() As Single
	Property Let VerticalPosition(ByVal RHS As Single)
	Property Get RelativeHorizontalPosition() As WdRelativeHorizontalPosition
	Property Let RelativeHorizontalPosition(ByVal RHS As WdRelativeHorizontalPosition)
	Property Get RelativeVerticalPosition() As WdRelativeVerticalPosition
	Property Let RelativeVerticalPosition(ByVal RHS As WdRelativeVerticalPosition)
	Property Get AllowOverlap() As Long
	Property Let AllowOverlap(ByVal RHS As Long)
	Property Get NestingLevel() As Long
	Property Get TableDirection() As WdTableDirection
	Property Let TableDirection(ByVal RHS As WdTableDirection)
End Class

Class Columns
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get First() As Column
	Property Get Last() As Column
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Function Item(ByVal Index As Long) As Column
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef BeforeColumn As Variant) As Column
	Sub Select()
	Sub Delete()
	Sub SetWidth(ByVal ColumnWidth As Single, ByVal RulerStyle As WdRulerStyle)
	Sub AutoFit()
	Sub DistributeWidth()
	Property Get NestingLevel() As Long
	Property Get PreferredWidth() As Single
	Property Let PreferredWidth(ByVal RHS As Single)
	Property Get PreferredWidthType() As WdPreferredWidthType
	Property Let PreferredWidthType(ByVal RHS As WdPreferredWidthType)
End Class

Class Cells
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HeightRule() As WdRowHeightRule
	Property Let HeightRule(ByVal RHS As WdRowHeightRule)
	Property Get VerticalAlignment() As WdCellVerticalAlignment
	Property Let VerticalAlignment(ByVal RHS As WdCellVerticalAlignment)
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Function Item(ByVal Index As Long) As Cell
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef BeforeCell As Variant) As Cell
	Sub Delete(Optional ByRef ShiftCells As Variant)
	Sub SetWidth(ByVal ColumnWidth As Single, ByVal RulerStyle As WdRulerStyle)
	Sub SetHeight(ByRef RowHeight As Variant, ByVal HeightRule As WdRowHeightRule)
	Sub Merge()
	Sub Split(Optional ByRef NumRows As Variant, Optional ByRef NumColumns As Variant, Optional ByRef MergeBeforeSplit As Variant)
	Sub DistributeHeight()
	Sub DistributeWidth()
	Sub AutoFit()
	Property Get NestingLevel() As Long
	Property Get PreferredWidth() As Single
	Property Let PreferredWidth(ByVal RHS As Single)
	Property Get PreferredWidthType() As WdPreferredWidthType
	Property Let PreferredWidthType(ByVal RHS As WdPreferredWidthType)
End Class

Class AutoCorrect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get CorrectDays() As Boolean
	Property Let CorrectDays(ByVal RHS As Boolean)
	Property Get CorrectInitialCaps() As Boolean
	Property Let CorrectInitialCaps(ByVal RHS As Boolean)
	Property Get CorrectSentenceCaps() As Boolean
	Property Let CorrectSentenceCaps(ByVal RHS As Boolean)
	Property Get ReplaceText() As Boolean
	Property Let ReplaceText(ByVal RHS As Boolean)
	Property Get Entries() As AutoCorrectEntries
	Property Get FirstLetterExceptions() As FirstLetterExceptions
	Property Get FirstLetterAutoAdd() As Boolean
	Property Let FirstLetterAutoAdd(ByVal RHS As Boolean)
	Property Get TwoInitialCapsExceptions() As TwoInitialCapsExceptions
	Property Get TwoInitialCapsAutoAdd() As Boolean
	Property Let TwoInitialCapsAutoAdd(ByVal RHS As Boolean)
	Property Get CorrectCapsLock() As Boolean
	Property Let CorrectCapsLock(ByVal RHS As Boolean)
	Property Get CorrectHangulAndAlphabet() As Boolean
	Property Let CorrectHangulAndAlphabet(ByVal RHS As Boolean)
	Property Get HangulAndAlphabetExceptions() As HangulAndAlphabetExceptions
	Property Get HangulAndAlphabetAutoAdd() As Boolean
	Property Let HangulAndAlphabetAutoAdd(ByVal RHS As Boolean)
	Property Get ReplaceTextFromSpellingChecker() As Boolean
	Property Let ReplaceTextFromSpellingChecker(ByVal RHS As Boolean)
	Property Get OtherCorrectionsAutoAdd() As Boolean
	Property Let OtherCorrectionsAutoAdd(ByVal RHS As Boolean)
	Property Get OtherCorrectionsExceptions() As OtherCorrectionsExceptions
	Property Get CorrectKeyboardSetting() As Boolean
	Property Let CorrectKeyboardSetting(ByVal RHS As Boolean)
	Property Get CorrectTableCells() As Boolean
	Property Let CorrectTableCells(ByVal RHS As Boolean)
	Property Get DisplayAutoCorrectOptions() As Boolean
	Property Let DisplayAutoCorrectOptions(ByVal RHS As Boolean)
End Class

Class AutoCorrectEntries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As AutoCorrectEntry
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Value As String) As AutoCorrectEntry
	Function AddRichText(ByVal Name As String, ByVal Range As Range) As AutoCorrectEntry
End Class

Class AutoCorrectEntry
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Property Get RichText() As Boolean
	Sub Delete()
	Sub Apply(ByVal Range As Range)
End Class

Class FirstLetterExceptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As FirstLetterException
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String) As FirstLetterException
End Class

Class FirstLetterException
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Sub Delete()
End Class

Class TwoInitialCapsExceptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As TwoInitialCapsException
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String) As TwoInitialCapsException
End Class

Class TwoInitialCapsException
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Sub Delete()
End Class

Class Footnotes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Location() As WdFootnoteLocation
	Property Let Location(ByVal RHS As WdFootnoteLocation)
	Property Get NumberStyle() As WdNoteNumberStyle
	Property Let NumberStyle(ByVal RHS As WdNoteNumberStyle)
	Property Get StartingNumber() As Long
	Property Let StartingNumber(ByVal RHS As Long)
	Property Get NumberingRule() As WdNumberingRule
	Property Let NumberingRule(ByVal RHS As WdNumberingRule)
	Property Get Separator() As Range
	Property Get ContinuationSeparator() As Range
	Property Get ContinuationNotice() As Range
	Function Item(ByVal Index As Long) As Footnote
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range, Optional ByRef Reference As Variant, Optional ByRef Text As Variant) As Footnote
	Sub Convert()
	Sub SwapWithEndnotes()
	Sub ResetSeparator()
	Sub ResetContinuationSeparator()
	Sub ResetContinuationNotice()
End Class

Class Endnotes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Location() As WdEndnoteLocation
	Property Let Location(ByVal RHS As WdEndnoteLocation)
	Property Get NumberStyle() As WdNoteNumberStyle
	Property Let NumberStyle(ByVal RHS As WdNoteNumberStyle)
	Property Get StartingNumber() As Long
	Property Let StartingNumber(ByVal RHS As Long)
	Property Get NumberingRule() As WdNumberingRule
	Property Let NumberingRule(ByVal RHS As WdNumberingRule)
	Property Get Separator() As Range
	Property Get ContinuationSeparator() As Range
	Property Get ContinuationNotice() As Range
	Function Item(ByVal Index As Long) As Endnote
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range, Optional ByRef Reference As Variant, Optional ByRef Text As Variant) As Endnote
	Sub Convert()
	Sub SwapWithFootnotes()
	Sub ResetSeparator()
	Sub ResetContinuationSeparator()
	Sub ResetContinuationNotice()
End Class

Class Comments
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ShowBy() As String
	Property Let ShowBy(ByVal RHS As String)
	Function Item(ByVal Index As Long) As Comment
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range, Optional ByRef Text As Variant) As Comment
End Class

Class Footnote
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Reference() As Range
	Property Get Index() As Long
	Sub Delete()
End Class

Class Endnote
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Reference() As Range
	Property Get Index() As Long
	Sub Delete()
End Class

Class Comment
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Reference() As Range
	Property Get Scope() As Range
	Property Get Index() As Long
	Property Get Author() As String
	Property Let Author(ByVal RHS As String)
	Attribute Author.VB_MemberFlags = "40"
	Property Get Initial() As String
	Property Let Initial(ByVal RHS As String)
	Attribute Initial.VB_MemberFlags = "40"
	Property Get ShowTip() As Boolean
	Property Let ShowTip(ByVal RHS As Boolean)
	Attribute ShowTip.VB_MemberFlags = "40"
	Sub Delete()
	Attribute Delete.VB_MemberFlags = "40"
	Sub Edit()
	Property Get Date() As Date
	Property Get IsInk() As Boolean
	Property Get Done() As Boolean
	Property Let Done(ByVal RHS As Boolean)
	Property Get Ancestor() As Comment
	Property Get Contact() As CoAuthor
	Sub DeleteRecursively()
	Property Get Replies() As Comments
End Class

Class Borders
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Enable() As Long
	Property Let Enable(ByVal RHS As Long)
	Property Get DistanceFromTop() As Long
	Property Let DistanceFromTop(ByVal RHS As Long)
	Property Get Shadow() As Boolean
	Property Let Shadow(ByVal RHS As Boolean)
	Property Get InsideLineStyle() As WdLineStyle
	Property Let InsideLineStyle(ByVal RHS As WdLineStyle)
	Property Get OutsideLineStyle() As WdLineStyle
	Property Let OutsideLineStyle(ByVal RHS As WdLineStyle)
	Property Get InsideLineWidth() As WdLineWidth
	Property Let InsideLineWidth(ByVal RHS As WdLineWidth)
	Property Get OutsideLineWidth() As WdLineWidth
	Property Let OutsideLineWidth(ByVal RHS As WdLineWidth)
	Property Get InsideColorIndex() As WdColorIndex
	Property Let InsideColorIndex(ByVal RHS As WdColorIndex)
	Property Get OutsideColorIndex() As WdColorIndex
	Property Let OutsideColorIndex(ByVal RHS As WdColorIndex)
	Property Get DistanceFromLeft() As Long
	Property Let DistanceFromLeft(ByVal RHS As Long)
	Property Get DistanceFromBottom() As Long
	Property Let DistanceFromBottom(ByVal RHS As Long)
	Property Get DistanceFromRight() As Long
	Property Let DistanceFromRight(ByVal RHS As Long)
	Property Get AlwaysInFront() As Boolean
	Property Let AlwaysInFront(ByVal RHS As Boolean)
	Property Get SurroundHeader() As Boolean
	Property Let SurroundHeader(ByVal RHS As Boolean)
	Property Get SurroundFooter() As Boolean
	Property Let SurroundFooter(ByVal RHS As Boolean)
	Property Get JoinBorders() As Boolean
	Property Let JoinBorders(ByVal RHS As Boolean)
	Property Get HasHorizontal() As Boolean
	Property Get HasVertical() As Boolean
	Property Get DistanceFrom() As WdBorderDistanceFrom
	Property Let DistanceFrom(ByVal RHS As WdBorderDistanceFrom)
	Property Get EnableFirstPageInSection() As Boolean
	Property Let EnableFirstPageInSection(ByVal RHS As Boolean)
	Property Get EnableOtherPagesInSection() As Boolean
	Property Let EnableOtherPagesInSection(ByVal RHS As Boolean)
	Function Item(ByVal Index As WdBorderType) As Border
	Attribute Item.VB_UserMemId = 0
	Sub ApplyPageBordersToAllSections()
	Property Get InsideColor() As WdColor
	Property Let InsideColor(ByVal RHS As WdColor)
	Property Get OutsideColor() As WdColor
	Property Let OutsideColor(ByVal RHS As WdColor)
End Class

Class Border
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Attribute Visible.VB_UserMemId = 0
	Property Get ColorIndex() As WdColorIndex
	Property Let ColorIndex(ByVal RHS As WdColorIndex)
	Property Get Inside() As Boolean
	Property Get LineStyle() As WdLineStyle
	Property Let LineStyle(ByVal RHS As WdLineStyle)
	Property Get LineWidth() As WdLineWidth
	Property Let LineWidth(ByVal RHS As WdLineWidth)
	Property Get ArtStyle() As WdPageBorderArt
	Property Let ArtStyle(ByVal RHS As WdPageBorderArt)
	Property Get ArtWidth() As Long
	Property Let ArtWidth(ByVal RHS As Long)
	Property Get Color() As WdColor
	Property Let Color(ByVal RHS As WdColor)
End Class

Class Shading
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ForegroundPatternColorIndex() As WdColorIndex
	Property Let ForegroundPatternColorIndex(ByVal RHS As WdColorIndex)
	Property Get BackgroundPatternColorIndex() As WdColorIndex
	Property Let BackgroundPatternColorIndex(ByVal RHS As WdColorIndex)
	Property Get Texture() As WdTextureIndex
	Property Let Texture(ByVal RHS As WdTextureIndex)
	Property Get ForegroundPatternColor() As WdColor
	Property Let ForegroundPatternColor(ByVal RHS As WdColor)
	Property Get BackgroundPatternColor() As WdColor
	Property Let BackgroundPatternColor(ByVal RHS As WdColor)
End Class

Class TextRetrievalMode
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ViewType() As WdViewType
	Property Let ViewType(ByVal RHS As WdViewType)
	Attribute ViewType.VB_UserMemId = 0
	Property Get Duplicate() As TextRetrievalMode
	Property Get IncludeHiddenText() As Boolean
	Property Let IncludeHiddenText(ByVal RHS As Boolean)
	Property Get IncludeFieldCodes() As Boolean
	Property Let IncludeFieldCodes(ByVal RHS As Boolean)
End Class

Class AutoTextEntries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As AutoTextEntry
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Range As Range) As AutoTextEntry
	Function AppendToSpike(ByVal Range As Range) As AutoTextEntry
End Class

Class AutoTextEntry
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get StyleName() As String
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Attribute Value.VB_UserMemId = 0
	Sub Delete()
	Function Insert(ByVal Where As Range, Optional ByRef RichText As Variant) As Range
End Class

Class System
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get OperatingSystem() As String
	Property Get ProcessorType() As String
	Attribute ProcessorType.VB_MemberFlags = "40"
	Property Get Version() As String
	Property Get FreeDiskSpace() As Long
	Property Get Country() As WdCountry
	Attribute Country.VB_MemberFlags = "40"
	Property Get LanguageDesignation() As String
	Property Get HorizontalResolution() As Long
	Property Get VerticalResolution() As Long
	Property Get ProfileString(ByVal Section As String, ByVal Key As String) As String
	Property Let ProfileString(ByVal Section As String, ByVal Key As String, ByVal RHS As String)
	Property Get PrivateProfileString(ByVal FileName As String, ByVal Section As String, ByVal Key As String) As String
	Property Let PrivateProfileString(ByVal FileName As String, ByVal Section As String, ByVal Key As String, ByVal RHS As String)
	Property Get MathCoprocessorInstalled() As Boolean
	Property Get ComputerType() As String
	Property Get MacintoshName() As String
	Property Get QuickDrawInstalled() As Boolean
	Property Get Cursor() As WdCursorType
	Property Let Cursor(ByVal RHS As WdCursorType)
	Sub MSInfo()
	Sub Connect(ByVal Path As String, Optional ByRef Drive As Variant, Optional ByRef Password As Variant)
	Property Get CountryRegion() As WdCountry
End Class

Class OLEFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ClassType() As String
	Property Let ClassType(ByVal RHS As String)
	Property Get DisplayAsIcon() As Boolean
	Property Let DisplayAsIcon(ByVal RHS As Boolean)
	Property Get IconName() As String
	Property Let IconName(ByVal RHS As String)
	Property Get IconPath() As String
	Property Get IconIndex() As Long
	Property Let IconIndex(ByVal RHS As Long)
	Property Get IconLabel() As String
	Property Let IconLabel(ByVal RHS As String)
	Property Get Label() As String
	Property Get Object() As Object
	Property Get ProgID() As String
	Sub Activate()
	Sub Edit()
	Sub Open()
	Sub DoVerb(Optional ByRef VerbIndex As Variant)
	Sub ConvertTo(Optional ByRef ClassType As Variant, Optional ByRef DisplayAsIcon As Variant, Optional ByRef IconFileName As Variant, Optional ByRef IconIndex As Variant, Optional ByRef IconLabel As Variant)
	Sub ActivateAs(ByVal ClassType As String)
	Property Get PreserveFormattingOnUpdate() As Boolean
	Property Let PreserveFormattingOnUpdate(ByVal RHS As Boolean)
End Class

Class LinkFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AutoUpdate() As Boolean
	Property Let AutoUpdate(ByVal RHS As Boolean)
	Property Get SourceName() As String
	Property Get SourcePath() As String
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Type() As WdLinkType
	Property Get SourceFullName() As String
	Property Let SourceFullName(ByVal RHS As String)
	Property Get SavePictureWithDocument() As Boolean
	Property Let SavePictureWithDocument(ByVal RHS As Boolean)
	Sub BreakLink()
	Sub Update()
End Class

Alias [_OLEControl] As OLEControl

Class Fields
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Locked() As Long
	Property Let Locked(ByVal RHS As Long)
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Long) As Field
	Attribute Item.VB_UserMemId = 0
	Sub ToggleShowCodes()
	Function Update() As Long
	Sub Unlink()
	Sub UpdateSource()
	Function Add(ByVal Range As Range, Optional ByRef Type As Variant, Optional ByRef Text As Variant, Optional ByRef PreserveFormatting As Variant) As Field
End Class

Class Field
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Code() As Range
	Property Let Code(ByVal RHS As Range)
	Attribute Code.VB_UserMemId = 0
	Property Get Type() As WdFieldType
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Kind() As WdFieldKind
	Property Get Result() As Range
	Property Let Result(ByVal RHS As Range)
	Property Get Data() As String
	Property Let Data(ByVal RHS As String)
	Property Get Next() As Field
	Property Get Previous() As Field
	Property Get Index() As Long
	Property Get ShowCodes() As Boolean
	Property Let ShowCodes(ByVal RHS As Boolean)
	Property Get LinkFormat() As LinkFormat
	Property Get OLEFormat() As OLEFormat
	Property Get InlineShape() As InlineShape
	Sub Select()
	Function Update() As Boolean
	Sub Unlink()
	Sub UpdateSource()
	Sub DoClick()
	Sub Copy()
	Sub Cut()
	Sub Delete()
End Class

Class Browser
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Target() As WdBrowseTarget
	Property Let Target(ByVal RHS As WdBrowseTarget)
	Sub Next()
	Sub Previous()
End Class

Class Styles
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As Style
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, Optional ByRef Type As Variant) As Style
End Class

Class Style
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get NameLocal() As String
	Property Let NameLocal(ByVal RHS As String)
	Attribute NameLocal.VB_UserMemId = 0
	Property Get BaseStyle() As Variant
	Property Let BaseStyle(ByRef RHS As Variant)
	Property Get Description() As String
	Property Get Type() As WdStyleType
	Property Get BuiltIn() As Boolean
	Property Get NextParagraphStyle() As Variant
	Property Let NextParagraphStyle(ByRef RHS As Variant)
	Property Get InUse() As Boolean
	Property Get Shading() As Shading
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get ParagraphFormat() As ParagraphFormat
	Property Let ParagraphFormat(ByVal RHS As ParagraphFormat)
	Property Get Font() As Font
	Property Let Font(ByVal RHS As Font)
	Property Get Frame() As Frame
	Property Get LanguageID() As WdLanguageID
	Property Let LanguageID(ByVal RHS As WdLanguageID)
	Property Get AutomaticallyUpdate() As Boolean
	Property Let AutomaticallyUpdate(ByVal RHS As Boolean)
	Property Get ListTemplate() As ListTemplate
	Property Get ListLevelNumber() As Long
	Property Get LanguageIDFarEast() As WdLanguageID
	Property Let LanguageIDFarEast(ByVal RHS As WdLanguageID)
	Property Get Hidden() As Boolean
	Property Let Hidden(ByVal RHS As Boolean)
	Attribute Hidden.VB_MemberFlags = "40"
	Sub Delete()
	Sub LinkToListTemplate(ByVal ListTemplate As ListTemplate, Optional ByRef ListLevelNumber As Variant)
	Property Get NoProofing() As Long
	Property Let NoProofing(ByVal RHS As Long)
	Property Get LinkStyle() As Variant
	Property Let LinkStyle(ByRef RHS As Variant)
	Property Get Visibility() As Boolean
	Property Let Visibility(ByVal RHS As Boolean)
	Property Get NoSpaceBetweenParagraphsOfSameStyle() As Boolean
	Property Let NoSpaceBetweenParagraphsOfSameStyle(ByVal RHS As Boolean)
	Property Get Table() As TableStyle
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Priority() As Long
	Property Let Priority(ByVal RHS As Long)
	Property Get UnhideWhenUsed() As Boolean
	Property Let UnhideWhenUsed(ByVal RHS As Boolean)
	Property Get QuickStyle() As Boolean
	Property Let QuickStyle(ByVal RHS As Boolean)
	Property Get Linked() As Boolean
End Class

Class Frames
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As Frame
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range) As Frame
	Sub Delete()
End Class

Class Frame
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get HeightRule() As WdFrameSizeRule
	Property Let HeightRule(ByVal RHS As WdFrameSizeRule)
	Property Get WidthRule() As WdFrameSizeRule
	Property Let WidthRule(ByVal RHS As WdFrameSizeRule)
	Property Get HorizontalDistanceFromText() As Single
	Property Let HorizontalDistanceFromText(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get HorizontalPosition() As Single
	Property Let HorizontalPosition(ByVal RHS As Single)
	Property Get LockAnchor() As Boolean
	Property Let LockAnchor(ByVal RHS As Boolean)
	Property Get RelativeHorizontalPosition() As WdRelativeHorizontalPosition
	Property Let RelativeHorizontalPosition(ByVal RHS As WdRelativeHorizontalPosition)
	Property Get RelativeVerticalPosition() As WdRelativeVerticalPosition
	Property Let RelativeVerticalPosition(ByVal RHS As WdRelativeVerticalPosition)
	Property Get VerticalDistanceFromText() As Single
	Property Let VerticalDistanceFromText(ByVal RHS As Single)
	Property Get VerticalPosition() As Single
	Property Let VerticalPosition(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get TextWrap() As Boolean
	Property Let TextWrap(ByVal RHS As Boolean)
	Property Get Shading() As Shading
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Range() As Range
	Sub Delete()
	Sub Select()
	Sub Copy()
	Sub Cut()
End Class

Class FormFields
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Shaded() As Boolean
	Property Let Shaded(ByVal RHS As Boolean)
	Property Get [_NewEnum]() As Any
	Function Item(ByRef Index As Variant) As FormField
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range, ByVal Type As WdFieldType) As FormField
End Class

Class FormField
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Type() As WdFieldType
	Attribute Type.VB_UserMemId = 0
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get EntryMacro() As String
	Property Let EntryMacro(ByVal RHS As String)
	Property Get ExitMacro() As String
	Property Let ExitMacro(ByVal RHS As String)
	Property Get OwnHelp() As Boolean
	Property Let OwnHelp(ByVal RHS As Boolean)
	Property Get OwnStatus() As Boolean
	Property Let OwnStatus(ByVal RHS As Boolean)
	Property Get HelpText() As String
	Property Let HelpText(ByVal RHS As String)
	Property Get StatusText() As String
	Property Let StatusText(ByVal RHS As String)
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Property Get Result() As String
	Property Let Result(ByVal RHS As String)
	Property Get TextInput() As TextInput
	Property Get CheckBox() As CheckBox
	Property Get DropDown() As DropDown
	Property Get Next() As FormField
	Property Get Previous() As FormField
	Property Get CalculateOnExit() As Boolean
	Property Let CalculateOnExit(ByVal RHS As Boolean)
	Property Get Range() As Range
	Sub Select()
	Sub Copy()
	Sub Cut()
	Sub Delete()
End Class

Class TextInput
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Valid() As Boolean
	Attribute Valid.VB_UserMemId = 0
	Property Get Default() As String
	Property Let Default(ByVal RHS As String)
	Property Get Type() As WdTextFormFieldType
	Property Get Format() As String
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Sub Clear()
	Sub EditType(ByVal Type As WdTextFormFieldType, Optional ByRef Default As Variant, Optional ByRef Format As Variant, Optional ByRef Enabled As Variant)
End Class

Class CheckBox
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Valid() As Boolean
	Attribute Valid.VB_UserMemId = 0
	Property Get AutoSize() As Boolean
	Property Let AutoSize(ByVal RHS As Boolean)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get Default() As Boolean
	Property Let Default(ByVal RHS As Boolean)
	Property Get Value() As Boolean
	Property Let Value(ByVal RHS As Boolean)
End Class

Class DropDown
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Valid() As Boolean
	Attribute Valid.VB_UserMemId = 0
	Property Get Default() As Long
	Property Let Default(ByVal RHS As Long)
	Property Get Value() As Long
	Property Let Value(ByVal RHS As Long)
	Property Get ListEntries() As ListEntries
End Class

Class ListEntries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As ListEntry
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, Optional ByRef Index As Variant) As ListEntry
	Sub Clear()
End Class

Class ListEntry
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Delete()
End Class

Class TablesOfFigures
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Format() As WdTofFormat
	Property Let Format(ByVal RHS As WdTofFormat)
	Function Item(ByVal Index As Long) As TableOfFigures
	Attribute Item.VB_UserMemId = 0
	Function AddOld(ByVal Range As Range, Optional ByRef Caption As Variant, Optional ByRef IncludeLabel As Variant, Optional ByRef UseHeadingStyles As Variant, Optional ByRef UpperHeadingLevel As Variant, Optional ByRef LowerHeadingLevel As Variant, Optional ByRef UseFields As Variant, Optional ByRef TableID As Variant, Optional ByRef RightAlignPageNumbers As Variant, Optional ByRef IncludePageNumbers As Variant, Optional ByRef AddedStyles As Variant) As TableOfFigures
	Attribute AddOld.VB_MemberFlags = "40"
	Function MarkEntry(ByVal Range As Range, Optional ByRef Entry As Variant, Optional ByRef EntryAutoText As Variant, Optional ByRef TableID As Variant, Optional ByRef Level As Variant) As Field
	Function Add(ByVal Range As Range, Optional ByRef Caption As Variant, Optional ByRef IncludeLabel As Variant, Optional ByRef UseHeadingStyles As Variant, Optional ByRef UpperHeadingLevel As Variant, Optional ByRef LowerHeadingLevel As Variant, Optional ByRef UseFields As Variant, Optional ByRef TableID As Variant, Optional ByRef RightAlignPageNumbers As Variant, Optional ByRef IncludePageNumbers As Variant, Optional ByRef AddedStyles As Variant, Optional ByRef UseHyperlinks As Variant, Optional ByRef HidePageNumbersInWeb As Variant) As TableOfFigures
End Class

Class TableOfFigures
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get IncludeLabel() As Boolean
	Property Let IncludeLabel(ByVal RHS As Boolean)
	Property Get RightAlignPageNumbers() As Boolean
	Property Let RightAlignPageNumbers(ByVal RHS As Boolean)
	Property Get UseHeadingStyles() As Boolean
	Property Let UseHeadingStyles(ByVal RHS As Boolean)
	Property Get LowerHeadingLevel() As Long
	Property Let LowerHeadingLevel(ByVal RHS As Long)
	Property Get UpperHeadingLevel() As Long
	Property Let UpperHeadingLevel(ByVal RHS As Long)
	Property Get IncludePageNumbers() As Boolean
	Property Let IncludePageNumbers(ByVal RHS As Boolean)
	Property Get Range() As Range
	Property Get UseFields() As Boolean
	Property Let UseFields(ByVal RHS As Boolean)
	Property Get TableID() As String
	Property Let TableID(ByVal RHS As String)
	Property Get HeadingStyles() As HeadingStyles
	Property Get TabLeader() As WdTabLeader
	Property Let TabLeader(ByVal RHS As WdTabLeader)
	Sub Delete()
	Sub UpdatePageNumbers()
	Sub Update()
	Property Get UseHyperlinks() As Boolean
	Property Let UseHyperlinks(ByVal RHS As Boolean)
	Property Get HidePageNumbersInWeb() As Boolean
	Property Let HidePageNumbersInWeb(ByVal RHS As Boolean)
End Class

Class MailMerge
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get MainDocumentType() As WdMailMergeMainDocType
	Property Let MainDocumentType(ByVal RHS As WdMailMergeMainDocType)
	Property Get State() As WdMailMergeState
	Property Get Destination() As WdMailMergeDestination
	Property Let Destination(ByVal RHS As WdMailMergeDestination)
	Property Get DataSource() As MailMergeDataSource
	Property Get Fields() As MailMergeFields
	Property Get ViewMailMergeFieldCodes() As Long
	Property Let ViewMailMergeFieldCodes(ByVal RHS As Long)
	Property Get SuppressBlankLines() As Boolean
	Property Let SuppressBlankLines(ByVal RHS As Boolean)
	Property Get MailAsAttachment() As Boolean
	Property Let MailAsAttachment(ByVal RHS As Boolean)
	Property Get MailAddressFieldName() As String
	Property Let MailAddressFieldName(ByVal RHS As String)
	Property Get MailSubject() As String
	Property Let MailSubject(ByVal RHS As String)
	Sub CreateDataSource(Optional ByRef Name As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef HeaderRecord As Variant, Optional ByRef MSQuery As Variant, Optional ByRef SQLStatement As Variant, Optional ByRef SQLStatement1 As Variant, Optional ByRef Connection As Variant, Optional ByRef LinkToSource As Variant)
	Sub CreateHeaderSource(ByVal Name As String, Optional ByRef PasswordDocument As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef HeaderRecord As Variant)
	Sub OpenDataSource2000(ByVal Name As String, Optional ByRef Format As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef LinkToSource As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef Connection As Variant, Optional ByRef SQLStatement As Variant, Optional ByRef SQLStatement1 As Variant)
	Attribute OpenDataSource2000.VB_MemberFlags = "40"
	Sub OpenHeaderSource2000(ByVal Name As String, Optional ByRef Format As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant)
	Attribute OpenHeaderSource2000.VB_MemberFlags = "40"
	Sub Execute(Optional ByRef Pause As Variant)
	Sub Check()
	Sub EditDataSource()
	Sub EditHeaderSource()
	Sub EditMainDocument()
	Sub UseAddressBook(ByVal Type As String)
	Attribute UseAddressBook.VB_MemberFlags = "40"
	Property Get HighlightMergeFields() As Boolean
	Property Let HighlightMergeFields(ByVal RHS As Boolean)
	Property Get MailFormat() As WdMailMergeMailFormat
	Property Let MailFormat(ByVal RHS As WdMailMergeMailFormat)
	Property Get ShowSendToCustom() As String
	Property Let ShowSendToCustom(ByVal RHS As String)
	Property Get WizardState() As Long
	Property Let WizardState(ByVal RHS As Long)
	Sub OpenDataSource(ByVal Name As String, Optional ByRef Format As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef LinkToSource As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef Connection As Variant, Optional ByRef SQLStatement As Variant, Optional ByRef SQLStatement1 As Variant, Optional ByRef OpenExclusive As Variant, Optional ByRef SubType As Variant)
	Sub OpenHeaderSource(ByVal Name As String, Optional ByRef Format As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant, Optional ByRef OpenExclusive As Variant)
	Sub ShowWizard(ByRef InitialState As Variant, Optional ByRef ShowDocumentStep As Variant, Optional ByRef ShowTemplateStep As Variant, Optional ByRef ShowDataStep As Variant, Optional ByRef ShowWriteStep As Variant, Optional ByRef ShowPreviewStep As Variant, Optional ByRef ShowMergeStep As Variant)
End Class

Class MailMergeFields
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As MailMergeField
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range, ByVal Name As String) As MailMergeField
	Function AddAsk(ByVal Range As Range, ByVal Name As String, Optional ByRef Prompt As Variant, Optional ByRef DefaultAskText As Variant, Optional ByRef AskOnce As Variant) As MailMergeField
	Function AddFillIn(ByVal Range As Range, Optional ByRef Prompt As Variant, Optional ByRef DefaultFillInText As Variant, Optional ByRef AskOnce As Variant) As MailMergeField
	Function AddIf(ByVal Range As Range, ByVal MergeField As String, ByVal Comparison As WdMailMergeComparison, Optional ByRef CompareTo As Variant, Optional ByRef TrueAutoText As Variant, Optional ByRef TrueText As Variant, Optional ByRef FalseAutoText As Variant, Optional ByRef FalseText As Variant) As MailMergeField
	Function AddMergeRec(ByVal Range As Range) As MailMergeField
	Function AddMergeSeq(ByVal Range As Range) As MailMergeField
	Function AddNext(ByVal Range As Range) As MailMergeField
	Function AddNextIf(ByVal Range As Range, ByVal MergeField As String, ByVal Comparison As WdMailMergeComparison, Optional ByRef CompareTo As Variant) As MailMergeField
	Function AddSet(ByVal Range As Range, ByVal Name As String, Optional ByRef ValueText As Variant, Optional ByRef ValueAutoText As Variant) As MailMergeField
	Function AddSkipIf(ByVal Range As Range, ByVal MergeField As String, ByVal Comparison As WdMailMergeComparison, Optional ByRef CompareTo As Variant) As MailMergeField
End Class

Class MailMergeField
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Type() As WdFieldType
	Attribute Type.VB_UserMemId = 0
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Code() As Range
	Property Let Code(ByVal RHS As Range)
	Property Get Next() As MailMergeField
	Property Get Previous() As MailMergeField
	Sub Select()
	Sub Copy()
	Sub Cut()
	Sub Delete()
End Class

Class MailMergeDataSource
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get HeaderSourceName() As String
	Property Get Type() As WdMailMergeDataSource
	Property Get HeaderSourceType() As WdMailMergeDataSource
	Property Get ConnectString() As String
	Property Get QueryString() As String
	Property Let QueryString(ByVal RHS As String)
	Property Get ActiveRecord() As WdMailMergeActiveRecord
	Property Let ActiveRecord(ByVal RHS As WdMailMergeActiveRecord)
	Property Get FirstRecord() As Long
	Property Let FirstRecord(ByVal RHS As Long)
	Property Get LastRecord() As Long
	Property Let LastRecord(ByVal RHS As Long)
	Property Get FieldNames() As MailMergeFieldNames
	Property Get DataFields() As MailMergeDataFields
	Function FindRecord2000(ByVal FindText As String, ByVal Field As String) As Boolean
	Attribute FindRecord2000.VB_MemberFlags = "40"
	Property Get RecordCount() As Long
	Property Get Included() As Boolean
	Property Let Included(ByVal RHS As Boolean)
	Property Get InvalidAddress() As Boolean
	Property Let InvalidAddress(ByVal RHS As Boolean)
	Property Get InvalidComments() As String
	Property Let InvalidComments(ByVal RHS As String)
	Property Get MappedDataFields() As MappedDataFields
	Property Get TableName() As String
	Function FindRecord(ByVal FindText As String, Optional ByRef Field As Variant) As Boolean
	Sub SetAllIncludedFlags(ByVal Included As Boolean)
	Sub SetAllErrorFlags(ByVal Invalid As Boolean, ByVal InvalidComment As String)
	Sub Close()
End Class

Class MailMergeFieldNames
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As MailMergeFieldName
	Attribute Item.VB_UserMemId = 0
End Class

Class MailMergeFieldName
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Index() As Long
End Class

Class MailMergeDataFields
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As MailMergeDataField
	Attribute Item.VB_UserMemId = 0
End Class

Class MailMergeDataField
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Value() As String
	Attribute Value.VB_UserMemId = 0
	Property Get Name() As String
	Property Get Index() As Long
End Class

Class Envelope
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Address() As Range
	Property Get ReturnAddress() As Range
	Property Get DefaultPrintBarCode() As Boolean
	Property Let DefaultPrintBarCode(ByVal RHS As Boolean)
	Attribute DefaultPrintBarCode.VB_MemberFlags = "40"
	Property Get DefaultPrintFIMA() As Boolean
	Property Let DefaultPrintFIMA(ByVal RHS As Boolean)
	Property Get DefaultHeight() As Single
	Property Let DefaultHeight(ByVal RHS As Single)
	Property Get DefaultWidth() As Single
	Property Let DefaultWidth(ByVal RHS As Single)
	Property Get DefaultSize() As String
	Property Let DefaultSize(ByVal RHS As String)
	Attribute DefaultSize.VB_UserMemId = 0
	Property Get DefaultOmitReturnAddress() As Boolean
	Property Let DefaultOmitReturnAddress(ByVal RHS As Boolean)
	Property Get FeedSource() As WdPaperTray
	Property Let FeedSource(ByVal RHS As WdPaperTray)
	Property Get AddressFromLeft() As Single
	Property Let AddressFromLeft(ByVal RHS As Single)
	Property Get AddressFromTop() As Single
	Property Let AddressFromTop(ByVal RHS As Single)
	Property Get ReturnAddressFromLeft() As Single
	Property Let ReturnAddressFromLeft(ByVal RHS As Single)
	Property Get ReturnAddressFromTop() As Single
	Property Let ReturnAddressFromTop(ByVal RHS As Single)
	Property Get AddressStyle() As Style
	Property Get ReturnAddressStyle() As Style
	Property Get DefaultOrientation() As WdEnvelopeOrientation
	Property Let DefaultOrientation(ByVal RHS As WdEnvelopeOrientation)
	Property Get DefaultFaceUp() As Boolean
	Property Let DefaultFaceUp(ByVal RHS As Boolean)
	Sub Insert2000(Optional ByRef ExtractAddress As Variant, Optional ByRef Address As Variant, Optional ByRef AutoText As Variant, Optional ByRef OmitReturnAddress As Variant, Optional ByRef ReturnAddress As Variant, Optional ByRef ReturnAutoText As Variant, Optional ByRef PrintBarCode As Variant, Optional ByRef PrintFIMA As Variant, Optional ByRef Size As Variant, Optional ByRef Height As Variant, Optional ByRef Width As Variant, Optional ByRef FeedSource As Variant, Optional ByRef AddressFromLeft As Variant, Optional ByRef AddressFromTop As Variant, Optional ByRef ReturnAddressFromLeft As Variant, Optional ByRef ReturnAddressFromTop As Variant, Optional ByRef DefaultFaceUp As Variant, Optional ByRef DefaultOrientation As Variant)
	Attribute Insert2000.VB_MemberFlags = "40"
	Sub PrintOut2000(Optional ByRef ExtractAddress As Variant, Optional ByRef Address As Variant, Optional ByRef AutoText As Variant, Optional ByRef OmitReturnAddress As Variant, Optional ByRef ReturnAddress As Variant, Optional ByRef ReturnAutoText As Variant, Optional ByRef PrintBarCode As Variant, Optional ByRef PrintFIMA As Variant, Optional ByRef Size As Variant, Optional ByRef Height As Variant, Optional ByRef Width As Variant, Optional ByRef FeedSource As Variant, Optional ByRef AddressFromLeft As Variant, Optional ByRef AddressFromTop As Variant, Optional ByRef ReturnAddressFromLeft As Variant, Optional ByRef ReturnAddressFromTop As Variant, Optional ByRef DefaultFaceUp As Variant, Optional ByRef DefaultOrientation As Variant)
	Attribute PrintOut2000.VB_MemberFlags = "40"
	Sub UpdateDocument()
	Sub Options()
	Property Get Vertical() As Boolean
	Property Let Vertical(ByVal RHS As Boolean)
	Property Get RecipientNamefromLeft() As Single
	Property Let RecipientNamefromLeft(ByVal RHS As Single)
	Property Get RecipientNamefromTop() As Single
	Property Let RecipientNamefromTop(ByVal RHS As Single)
	Property Get RecipientPostalfromLeft() As Single
	Property Let RecipientPostalfromLeft(ByVal RHS As Single)
	Property Get RecipientPostalfromTop() As Single
	Property Let RecipientPostalfromTop(ByVal RHS As Single)
	Property Get SenderNamefromLeft() As Single
	Property Let SenderNamefromLeft(ByVal RHS As Single)
	Property Get SenderNamefromTop() As Single
	Property Let SenderNamefromTop(ByVal RHS As Single)
	Property Get SenderPostalfromLeft() As Single
	Property Let SenderPostalfromLeft(ByVal RHS As Single)
	Property Get SenderPostalfromTop() As Single
	Property Let SenderPostalfromTop(ByVal RHS As Single)
	Sub Insert(Optional ByRef ExtractAddress As Variant, Optional ByRef Address As Variant, Optional ByRef AutoText As Variant, Optional ByRef OmitReturnAddress As Variant, Optional ByRef ReturnAddress As Variant, Optional ByRef ReturnAutoText As Variant, Optional ByRef PrintBarCode As Variant, Optional ByRef PrintFIMA As Variant, Optional ByRef Size As Variant, Optional ByRef Height As Variant, Optional ByRef Width As Variant, Optional ByRef FeedSource As Variant, Optional ByRef AddressFromLeft As Variant, Optional ByRef AddressFromTop As Variant, Optional ByRef ReturnAddressFromLeft As Variant, Optional ByRef ReturnAddressFromTop As Variant, Optional ByRef DefaultFaceUp As Variant, Optional ByRef DefaultOrientation As Variant, Optional ByRef PrintEPostage As Variant, Optional ByRef Vertical As Variant, Optional ByRef RecipientNamefromLeft As Variant, Optional ByRef RecipientNamefromTop As Variant, Optional ByRef RecipientPostalfromLeft As Variant, Optional ByRef RecipientPostalfromTop As Variant, Optional ByRef SenderNamefromLeft As Variant, Optional ByRef SenderNamefromTop As Variant, Optional ByRef SenderPostalfromLeft As Variant, Optional ByRef SenderPostalfromTop As Variant)
	Sub PrintOut(Optional ByRef ExtractAddress As Variant, Optional ByRef Address As Variant, Optional ByRef AutoText As Variant, Optional ByRef OmitReturnAddress As Variant, Optional ByRef ReturnAddress As Variant, Optional ByRef ReturnAutoText As Variant, Optional ByRef PrintBarCode As Variant, Optional ByRef PrintFIMA As Variant, Optional ByRef Size As Variant, Optional ByRef Height As Variant, Optional ByRef Width As Variant, Optional ByRef FeedSource As Variant, Optional ByRef AddressFromLeft As Variant, Optional ByRef AddressFromTop As Variant, Optional ByRef ReturnAddressFromLeft As Variant, Optional ByRef ReturnAddressFromTop As Variant, Optional ByRef DefaultFaceUp As Variant, Optional ByRef DefaultOrientation As Variant, Optional ByRef PrintEPostage As Variant, Optional ByRef Vertical As Variant, Optional ByRef RecipientNamefromLeft As Variant, Optional ByRef RecipientNamefromTop As Variant, Optional ByRef RecipientPostalfromLeft As Variant, Optional ByRef RecipientPostalfromTop As Variant, Optional ByRef SenderNamefromLeft As Variant, Optional ByRef SenderNamefromTop As Variant, Optional ByRef SenderPostalfromLeft As Variant, Optional ByRef SenderPostalfromTop As Variant)
End Class

Class MailingLabel
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get DefaultPrintBarCode() As Boolean
	Property Let DefaultPrintBarCode(ByVal RHS As Boolean)
	Attribute DefaultPrintBarCode.VB_MemberFlags = "40"
	Property Get DefaultLaserTray() As WdPaperTray
	Property Let DefaultLaserTray(ByVal RHS As WdPaperTray)
	Property Get CustomLabels() As CustomLabels
	Property Get DefaultLabelName() As String
	Property Let DefaultLabelName(ByVal RHS As String)
	Function CreateNewDocument2000(Optional ByRef Name As Variant, Optional ByRef Address As Variant, Optional ByRef AutoText As Variant, Optional ByRef ExtractAddress As Variant, Optional ByRef LaserTray As Variant) As Document
	Attribute CreateNewDocument2000.VB_MemberFlags = "40"
	Sub PrintOut2000(Optional ByRef Name As Variant, Optional ByRef Address As Variant, Optional ByRef ExtractAddress As Variant, Optional ByRef LaserTray As Variant, Optional ByRef SingleLabel As Variant, Optional ByRef Row As Variant, Optional ByRef Column As Variant)
	Attribute PrintOut2000.VB_MemberFlags = "40"
	Sub LabelOptions()
	Function CreateNewDocument(Optional ByRef Name As Variant, Optional ByRef Address As Variant, Optional ByRef AutoText As Variant, Optional ByRef ExtractAddress As Variant, Optional ByRef LaserTray As Variant, Optional ByRef PrintEPostageLabel As Variant, Optional ByRef Vertical As Variant) As Document
	Sub PrintOut(Optional ByRef Name As Variant, Optional ByRef Address As Variant, Optional ByRef ExtractAddress As Variant, Optional ByRef LaserTray As Variant, Optional ByRef SingleLabel As Variant, Optional ByRef Row As Variant, Optional ByRef Column As Variant, Optional ByRef PrintEPostageLabel As Variant, Optional ByRef Vertical As Variant)
	Property Get Vertical() As Boolean
	Property Let Vertical(ByVal RHS As Boolean)
	Function CreateNewDocumentByID(Optional ByRef LabelID As Variant, Optional ByRef Address As Variant, Optional ByRef AutoText As Variant, Optional ByRef ExtractAddress As Variant, Optional ByRef LaserTray As Variant, Optional ByRef PrintEPostageLabel As Variant, Optional ByRef Vertical As Variant) As Document
	Sub PrintOutByID(Optional ByRef LabelID As Variant, Optional ByRef Address As Variant, Optional ByRef ExtractAddress As Variant, Optional ByRef LaserTray As Variant, Optional ByRef SingleLabel As Variant, Optional ByRef Row As Variant, Optional ByRef Column As Variant, Optional ByRef PrintEPostageLabel As Variant, Optional ByRef Vertical As Variant)
End Class

Class CustomLabels
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As CustomLabel
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, Optional ByRef DotMatrix As Variant) As CustomLabel
End Class

Class CustomLabel
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get TopMargin() As Single
	Property Let TopMargin(ByVal RHS As Single)
	Property Get SideMargin() As Single
	Property Let SideMargin(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get VerticalPitch() As Single
	Property Let VerticalPitch(ByVal RHS As Single)
	Property Get HorizontalPitch() As Single
	Property Let HorizontalPitch(ByVal RHS As Single)
	Property Get NumberAcross() As Long
	Property Let NumberAcross(ByVal RHS As Long)
	Property Get NumberDown() As Long
	Property Let NumberDown(ByVal RHS As Long)
	Property Get DotMatrix() As Boolean
	Property Get PageSize() As WdCustomLabelPageSize
	Property Let PageSize(ByVal RHS As WdCustomLabelPageSize)
	Property Get Valid() As Boolean
	Sub Delete()
End Class

Class TablesOfContents
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Format() As WdTocFormat
	Property Let Format(ByVal RHS As WdTocFormat)
	Function Item(ByVal Index As Long) As TableOfContents
	Attribute Item.VB_UserMemId = 0
	Function AddOld(ByVal Range As Range, Optional ByRef UseHeadingStyles As Variant, Optional ByRef UpperHeadingLevel As Variant, Optional ByRef LowerHeadingLevel As Variant, Optional ByRef UseFields As Variant, Optional ByRef TableID As Variant, Optional ByRef RightAlignPageNumbers As Variant, Optional ByRef IncludePageNumbers As Variant, Optional ByRef AddedStyles As Variant) As TableOfContents
	Attribute AddOld.VB_MemberFlags = "40"
	Function MarkEntry(ByVal Range As Range, Optional ByRef Entry As Variant, Optional ByRef EntryAutoText As Variant, Optional ByRef TableID As Variant, Optional ByRef Level As Variant) As Field
	Function Add2000(ByVal Range As Range, Optional ByRef UseHeadingStyles As Variant, Optional ByRef UpperHeadingLevel As Variant, Optional ByRef LowerHeadingLevel As Variant, Optional ByRef UseFields As Variant, Optional ByRef TableID As Variant, Optional ByRef RightAlignPageNumbers As Variant, Optional ByRef IncludePageNumbers As Variant, Optional ByRef AddedStyles As Variant, Optional ByRef UseHyperlinks As Variant, Optional ByRef HidePageNumbersInWeb As Variant) As TableOfContents
	Attribute Add2000.VB_MemberFlags = "40"
	Function Add(ByVal Range As Range, Optional ByRef UseHeadingStyles As Variant, Optional ByRef UpperHeadingLevel As Variant, Optional ByRef LowerHeadingLevel As Variant, Optional ByRef UseFields As Variant, Optional ByRef TableID As Variant, Optional ByRef RightAlignPageNumbers As Variant, Optional ByRef IncludePageNumbers As Variant, Optional ByRef AddedStyles As Variant, Optional ByRef UseHyperlinks As Variant, Optional ByRef HidePageNumbersInWeb As Variant, Optional ByRef UseOutlineLevels As Variant) As TableOfContents
End Class

Class TableOfContents
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get UseHeadingStyles() As Boolean
	Property Let UseHeadingStyles(ByVal RHS As Boolean)
	Property Get UseFields() As Boolean
	Property Let UseFields(ByVal RHS As Boolean)
	Property Get UpperHeadingLevel() As Long
	Property Let UpperHeadingLevel(ByVal RHS As Long)
	Property Get LowerHeadingLevel() As Long
	Property Let LowerHeadingLevel(ByVal RHS As Long)
	Property Get TableID() As String
	Property Let TableID(ByVal RHS As String)
	Property Get HeadingStyles() As HeadingStyles
	Property Get RightAlignPageNumbers() As Boolean
	Property Let RightAlignPageNumbers(ByVal RHS As Boolean)
	Property Get IncludePageNumbers() As Boolean
	Property Let IncludePageNumbers(ByVal RHS As Boolean)
	Property Get Range() As Range
	Property Get TabLeader() As WdTabLeader
	Property Let TabLeader(ByVal RHS As WdTabLeader)
	Sub Delete()
	Sub UpdatePageNumbers()
	Sub Update()
	Property Get UseHyperlinks() As Boolean
	Property Let UseHyperlinks(ByVal RHS As Boolean)
	Property Get HidePageNumbersInWeb() As Boolean
	Property Let HidePageNumbersInWeb(ByVal RHS As Boolean)
End Class

Class TablesOfAuthorities
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Format() As WdToaFormat
	Property Let Format(ByVal RHS As WdToaFormat)
	Function Item(ByVal Index As Long) As TableOfAuthorities
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range, Optional ByRef Category As Variant, Optional ByRef Bookmark As Variant, Optional ByRef Passim As Variant, Optional ByRef KeepEntryFormatting As Variant, Optional ByRef Separator As Variant, Optional ByRef IncludeSequenceName As Variant, Optional ByRef EntrySeparator As Variant, Optional ByRef PageRangeSeparator As Variant, Optional ByRef IncludeCategoryHeader As Variant, Optional ByRef PageNumberSeparator As Variant) As TableOfAuthorities
	Sub NextCitation(ByVal ShortCitation As String)
	Function MarkCitation(ByVal Range As Range, ByVal ShortCitation As String, Optional ByRef LongCitation As Variant, Optional ByRef LongCitationAutoText As Variant, Optional ByRef Category As Variant) As Field
	Sub MarkAllCitations(ByVal ShortCitation As String, Optional ByRef LongCitation As Variant, Optional ByRef LongCitationAutoText As Variant, Optional ByRef Category As Variant)
End Class

Class TableOfAuthorities
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Passim() As Boolean
	Property Let Passim(ByVal RHS As Boolean)
	Property Get KeepEntryFormatting() As Boolean
	Property Let KeepEntryFormatting(ByVal RHS As Boolean)
	Property Get Category() As Long
	Property Let Category(ByVal RHS As Long)
	Property Get Bookmark() As String
	Property Let Bookmark(ByVal RHS As String)
	Property Get Separator() As String
	Property Let Separator(ByVal RHS As String)
	Property Get IncludeSequenceName() As String
	Property Let IncludeSequenceName(ByVal RHS As String)
	Property Get EntrySeparator() As String
	Property Let EntrySeparator(ByVal RHS As String)
	Property Get PageRangeSeparator() As String
	Property Let PageRangeSeparator(ByVal RHS As String)
	Property Get IncludeCategoryHeader() As Boolean
	Property Let IncludeCategoryHeader(ByVal RHS As Boolean)
	Property Get PageNumberSeparator() As String
	Property Let PageNumberSeparator(ByVal RHS As String)
	Property Get Range() As Range
	Property Get TabLeader() As WdTabLeader
	Property Let TabLeader(ByVal RHS As WdTabLeader)
	Sub Delete()
	Sub Update()
End Class

Class Dialogs
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As WdWordDialog) As Dialog
	Attribute Item.VB_UserMemId = 0
End Class

Class Dialog
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get DefaultTab() As WdWordDialogTab
	Property Let DefaultTab(ByVal RHS As WdWordDialogTab)
	Property Get Type() As WdWordDialog
	Attribute Type.VB_UserMemId = 0
	Function Show(Optional ByRef TimeOut As Variant) As Long
	Function Display(Optional ByRef TimeOut As Variant) As Long
	Sub Execute()
	Sub Update()
	Property Get CommandName() As String
	Property Get CommandBarId() As Long
End Class

Class PageSetup
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get TopMargin() As Single
	Property Let TopMargin(ByVal RHS As Single)
	Property Get BottomMargin() As Single
	Property Let BottomMargin(ByVal RHS As Single)
	Property Get LeftMargin() As Single
	Property Let LeftMargin(ByVal RHS As Single)
	Property Get RightMargin() As Single
	Property Let RightMargin(ByVal RHS As Single)
	Property Get Gutter() As Single
	Property Let Gutter(ByVal RHS As Single)
	Property Get PageWidth() As Single
	Property Let PageWidth(ByVal RHS As Single)
	Property Get PageHeight() As Single
	Property Let PageHeight(ByVal RHS As Single)
	Property Get Orientation() As WdOrientation
	Property Let Orientation(ByVal RHS As WdOrientation)
	Property Get FirstPageTray() As WdPaperTray
	Property Let FirstPageTray(ByVal RHS As WdPaperTray)
	Property Get OtherPagesTray() As WdPaperTray
	Property Let OtherPagesTray(ByVal RHS As WdPaperTray)
	Property Get VerticalAlignment() As WdVerticalAlignment
	Property Let VerticalAlignment(ByVal RHS As WdVerticalAlignment)
	Property Get MirrorMargins() As Long
	Property Let MirrorMargins(ByVal RHS As Long)
	Property Get HeaderDistance() As Single
	Property Let HeaderDistance(ByVal RHS As Single)
	Property Get FooterDistance() As Single
	Property Let FooterDistance(ByVal RHS As Single)
	Property Get SectionStart() As WdSectionStart
	Property Let SectionStart(ByVal RHS As WdSectionStart)
	Property Get OddAndEvenPagesHeaderFooter() As Long
	Property Let OddAndEvenPagesHeaderFooter(ByVal RHS As Long)
	Property Get DifferentFirstPageHeaderFooter() As Long
	Property Let DifferentFirstPageHeaderFooter(ByVal RHS As Long)
	Property Get SuppressEndnotes() As Long
	Property Let SuppressEndnotes(ByVal RHS As Long)
	Property Get LineNumbering() As LineNumbering
	Property Let LineNumbering(ByVal RHS As LineNumbering)
	Property Get TextColumns() As TextColumns
	Property Let TextColumns(ByVal RHS As TextColumns)
	Property Get PaperSize() As WdPaperSize
	Property Let PaperSize(ByVal RHS As WdPaperSize)
	Property Get TwoPagesOnOne() As Boolean
	Property Let TwoPagesOnOne(ByVal RHS As Boolean)
	Property Get GutterOnTop() As Boolean
	Property Let GutterOnTop(ByVal RHS As Boolean)
	Attribute GutterOnTop.VB_MemberFlags = "40"
	Property Get CharsLine() As Single
	Property Let CharsLine(ByVal RHS As Single)
	Property Get LinesPage() As Single
	Property Let LinesPage(ByVal RHS As Single)
	Property Get ShowGrid() As Boolean
	Property Let ShowGrid(ByVal RHS As Boolean)
	Sub TogglePortrait()
	Sub SetAsTemplateDefault()
	Property Get GutterStyle() As WdGutterStyleOld
	Property Let GutterStyle(ByVal RHS As WdGutterStyleOld)
	Property Get SectionDirection() As WdSectionDirection
	Property Let SectionDirection(ByVal RHS As WdSectionDirection)
	Property Get LayoutMode() As WdLayoutMode
	Property Let LayoutMode(ByVal RHS As WdLayoutMode)
	Property Get GutterPos() As WdGutterStyle
	Property Let GutterPos(ByVal RHS As WdGutterStyle)
	Property Get BookFoldPrinting() As Boolean
	Property Let BookFoldPrinting(ByVal RHS As Boolean)
	Property Get BookFoldRevPrinting() As Boolean
	Property Let BookFoldRevPrinting(ByVal RHS As Boolean)
	Property Get BookFoldPrintingSheets() As Long
	Property Let BookFoldPrintingSheets(ByVal RHS As Long)
End Class

Class LineNumbering
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get RestartMode() As WdNumberingRule
	Property Let RestartMode(ByVal RHS As WdNumberingRule)
	Property Get StartingNumber() As Long
	Property Let StartingNumber(ByVal RHS As Long)
	Property Get DistanceFromText() As Single
	Property Let DistanceFromText(ByVal RHS As Single)
	Property Get CountBy() As Long
	Property Let CountBy(ByVal RHS As Long)
	Property Get Active() As Long
	Property Let Active(ByVal RHS As Long)
End Class

Class TextColumns
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get EvenlySpaced() As Long
	Property Let EvenlySpaced(ByVal RHS As Long)
	Property Get LineBetween() As Long
	Property Let LineBetween(ByVal RHS As Long)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Spacing() As Single
	Property Let Spacing(ByVal RHS As Single)
	Function Item(ByVal Index As Long) As TextColumn
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef Width As Variant, Optional ByRef Spacing As Variant, Optional ByRef EvenlySpaced As Variant) As TextColumn
	Sub SetCount(ByVal NumColumns As Long)
	Property Get FlowDirection() As WdFlowDirection
	Property Let FlowDirection(ByVal RHS As WdFlowDirection)
End Class

Class TextColumn
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get SpaceAfter() As Single
	Property Let SpaceAfter(ByVal RHS As Single)
End Class

Class Selection
	Attribute Lib_Closed = True
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Attribute Text.VB_UserMemId = 0
	Property Get FormattedText() As Range
	Property Let FormattedText(ByVal RHS As Range)
	Property Get Start() As Long
	Property Let Start(ByVal RHS As Long)
	Property Get End() As Long
	Property Let End(ByVal RHS As Long)
	Property Get Font() As Font
	Property Let Font(ByVal RHS As Font)
	Property Get Type() As WdSelectionType
	Property Get StoryType() As WdStoryType
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get Tables() As Tables
	Property Get Words() As Words
	Property Get Sentences() As Sentences
	Property Get Characters() As Characters
	Property Get Footnotes() As Footnotes
	Property Get Endnotes() As Endnotes
	Property Get Comments() As Comments
	Property Get Cells() As Cells
	Property Get Sections() As Sections
	Property Get Paragraphs() As Paragraphs
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Property Get Fields() As Fields
	Property Get FormFields() As FormFields
	Property Get Frames() As Frames
	Property Get ParagraphFormat() As ParagraphFormat
	Property Let ParagraphFormat(ByVal RHS As ParagraphFormat)
	Property Get PageSetup() As PageSetup
	Property Let PageSetup(ByVal RHS As PageSetup)
	Property Get Bookmarks() As Bookmarks
	Property Get StoryLength() As Long
	Property Get LanguageID() As WdLanguageID
	Property Let LanguageID(ByVal RHS As WdLanguageID)
	Property Get LanguageIDFarEast() As WdLanguageID
	Property Let LanguageIDFarEast(ByVal RHS As WdLanguageID)
	Property Get LanguageIDOther() As WdLanguageID
	Property Let LanguageIDOther(ByVal RHS As WdLanguageID)
	Property Get Hyperlinks() As Hyperlinks
	Property Get Columns() As Columns
	Property Get Rows() As Rows
	Property Get HeaderFooter() As HeaderFooter
	Property Get IsEndOfRowMark() As Boolean
	Property Get BookmarkID() As Long
	Property Get PreviousBookmarkID() As Long
	Property Get Find() As Find
	Property Get Range() As Range
	Property Get Information(ByVal Type As WdInformation) As Variant
	Property Get Flags() As WdSelectionFlags
	Property Let Flags(ByVal RHS As WdSelectionFlags)
	Property Get Active() As Boolean
	Property Get StartIsActive() As Boolean
	Property Let StartIsActive(ByVal RHS As Boolean)
	Property Get IPAtEndOfLine() As Boolean
	Property Get ExtendMode() As Boolean
	Property Let ExtendMode(ByVal RHS As Boolean)
	Property Get ColumnSelectMode() As Boolean
	Property Let ColumnSelectMode(ByVal RHS As Boolean)
	Property Get Orientation() As WdTextOrientation
	Property Let Orientation(ByVal RHS As WdTextOrientation)
	Property Get InlineShapes() As InlineShapes
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Document() As Document
	Property Get ShapeRange() As ShapeRange
	Sub Select()
	Sub SetRange(ByVal Start As Long, ByVal End As Long)
	Sub Collapse(Optional ByRef Direction As Variant)
	Sub InsertBefore(ByVal Text As String)
	Sub InsertAfter(ByVal Text As String)
	Function Next(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Range
	Function Previous(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Range
	Function StartOf(Optional ByRef Unit As Variant, Optional ByRef Extend As Variant) As Long
	Function EndOf(Optional ByRef Unit As Variant, Optional ByRef Extend As Variant) As Long
	Function Move(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Function MoveStart(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Function MoveEnd(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Function MoveWhile(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveStartWhile(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveEndWhile(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveUntil(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveStartUntil(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Function MoveEndUntil(ByRef Cset As Variant, Optional ByRef Count As Variant) As Long
	Sub Cut()
	Sub Copy()
	Sub Paste()
	Sub InsertBreak(Optional ByRef Type As Variant)
	Sub InsertFile(ByVal FileName As String, Optional ByRef Range As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef Link As Variant, Optional ByRef Attachment As Variant)
	Function InStory(ByVal Range As Range) As Boolean
	Function InRange(ByVal Range As Range) As Boolean
	Function Delete(Optional ByRef Unit As Variant, Optional ByRef Count As Variant) As Long
	Function Expand(Optional ByRef Unit As Variant) As Long
	Sub InsertParagraph()
	Sub InsertParagraphAfter()
	Function ConvertToTableOld(Optional ByRef Separator As Variant, Optional ByRef NumRows As Variant, Optional ByRef NumColumns As Variant, Optional ByRef InitialColumnWidth As Variant, Optional ByRef Format As Variant, Optional ByRef ApplyBorders As Variant, Optional ByRef ApplyShading As Variant, Optional ByRef ApplyFont As Variant, Optional ByRef ApplyColor As Variant, Optional ByRef ApplyHeadingRows As Variant, Optional ByRef ApplyLastRow As Variant, Optional ByRef ApplyFirstColumn As Variant, Optional ByRef ApplyLastColumn As Variant, Optional ByRef AutoFit As Variant) As Table
	Attribute ConvertToTableOld.VB_MemberFlags = "40"
	Sub InsertDateTimeOld(Optional ByRef DateTimeFormat As Variant, Optional ByRef InsertAsField As Variant, Optional ByRef InsertAsFullWidth As Variant)
	Attribute InsertDateTimeOld.VB_MemberFlags = "40"
	Sub InsertSymbol(ByVal CharacterNumber As Long, Optional ByRef Font As Variant, Optional ByRef Unicode As Variant, Optional ByRef Bias As Variant)
	Sub InsertCrossReference_2002(ByRef ReferenceType As Variant, ByVal ReferenceKind As WdReferenceKind, ByRef ReferenceItem As Variant, Optional ByRef InsertAsHyperlink As Variant, Optional ByRef IncludePosition As Variant)
	Attribute InsertCrossReference_2002.VB_MemberFlags = "40"
	Sub InsertCaptionXP(ByRef Label As Variant, Optional ByRef Title As Variant, Optional ByRef TitleAutoText As Variant, Optional ByRef Position As Variant)
	Attribute InsertCaptionXP.VB_MemberFlags = "40"
	Sub CopyAsPicture()
	Sub SortOld(Optional ByRef ExcludeHeader As Variant, Optional ByRef FieldNumber As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef FieldNumber2 As Variant, Optional ByRef SortFieldType2 As Variant, Optional ByRef SortOrder2 As Variant, Optional ByRef FieldNumber3 As Variant, Optional ByRef SortFieldType3 As Variant, Optional ByRef SortOrder3 As Variant, Optional ByRef SortColumn As Variant, Optional ByRef Separator As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef LanguageID As Variant)
	Attribute SortOld.VB_MemberFlags = "40"
	Sub SortAscending()
	Sub SortDescending()
	Function IsEqual(ByVal Range As Range) As Boolean
	Function Calculate() As Single
	Function GoTo(Optional ByRef What As Variant, Optional ByRef Which As Variant, Optional ByRef Count As Variant, Optional ByRef Name As Variant) As Range
	Function GoToNext(ByVal What As WdGoToItem) As Range
	Function GoToPrevious(ByVal What As WdGoToItem) As Range
	Sub PasteSpecial(Optional ByRef IconIndex As Variant, Optional ByRef Link As Variant, Optional ByRef Placement As Variant, Optional ByRef DisplayAsIcon As Variant, Optional ByRef DataType As Variant, Optional ByRef IconFileName As Variant, Optional ByRef IconLabel As Variant)
	Function PreviousField() As Field
	Function NextField() As Field
	Sub InsertParagraphBefore()
	Sub InsertCells(Optional ByRef ShiftCells As Variant)
	Sub Extend(Optional ByRef Character As Variant)
	Sub Shrink()
	Function MoveLeft(Optional ByRef Unit As Variant, Optional ByRef Count As Variant, Optional ByRef Extend As Variant) As Long
	Function MoveRight(Optional ByRef Unit As Variant, Optional ByRef Count As Variant, Optional ByRef Extend As Variant) As Long
	Function MoveUp(Optional ByRef Unit As Variant, Optional ByRef Count As Variant, Optional ByRef Extend As Variant) As Long
	Function MoveDown(Optional ByRef Unit As Variant, Optional ByRef Count As Variant, Optional ByRef Extend As Variant) As Long
	Function HomeKey(Optional ByRef Unit As Variant, Optional ByRef Extend As Variant) As Long
	Function EndKey(Optional ByRef Unit As Variant, Optional ByRef Extend As Variant) As Long
	Sub EscapeKey()
	Sub TypeText(ByVal Text As String)
	Sub CopyFormat()
	Sub PasteFormat()
	Sub TypeParagraph()
	Sub TypeBackspace()
	Sub NextSubdocument()
	Sub PreviousSubdocument()
	Sub SelectColumn()
	Sub SelectCurrentFont()
	Sub SelectCurrentAlignment()
	Sub SelectCurrentSpacing()
	Sub SelectCurrentIndent()
	Sub SelectCurrentTabs()
	Sub SelectCurrentColor()
	Sub CreateTextbox()
	Sub WholeStory()
	Sub SelectRow()
	Sub SplitTable()
	Sub InsertRows(Optional ByRef NumRows As Variant)
	Sub InsertColumns()
	Sub InsertFormula(Optional ByRef Formula As Variant, Optional ByRef NumberFormat As Variant)
	Function NextRevision(Optional ByRef Wrap As Variant) As Revision
	Function PreviousRevision(Optional ByRef Wrap As Variant) As Revision
	Sub PasteAsNestedTable()
	Function CreateAutoTextEntry(ByVal Name As String, ByVal StyleName As String) As AutoTextEntry
	Sub DetectLanguage()
	Sub SelectCell()
	Sub InsertRowsBelow(Optional ByRef NumRows As Variant)
	Sub InsertColumnsRight()
	Sub InsertRowsAbove(Optional ByRef NumRows As Variant)
	Sub RtlRun()
	Sub LtrRun()
	Sub BoldRun()
	Sub ItalicRun()
	Sub RtlPara()
	Sub LtrPara()
	Sub InsertDateTime(Optional ByRef DateTimeFormat As Variant, Optional ByRef InsertAsField As Variant, Optional ByRef InsertAsFullWidth As Variant, Optional ByRef DateLanguage As Variant, Optional ByRef CalendarType As Variant)
	Sub Sort2000(Optional ByRef ExcludeHeader As Variant, Optional ByRef FieldNumber As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef FieldNumber2 As Variant, Optional ByRef SortFieldType2 As Variant, Optional ByRef SortOrder2 As Variant, Optional ByRef FieldNumber3 As Variant, Optional ByRef SortFieldType3 As Variant, Optional ByRef SortOrder3 As Variant, Optional ByRef SortColumn As Variant, Optional ByRef Separator As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef BidiSort As Variant, Optional ByRef IgnoreThe As Variant, Optional ByRef IgnoreKashida As Variant, Optional ByRef IgnoreDiacritics As Variant, Optional ByRef IgnoreHe As Variant, Optional ByRef LanguageID As Variant)
	Attribute Sort2000.VB_MemberFlags = "40"
	Function ConvertToTable(Optional ByRef Separator As Variant, Optional ByRef NumRows As Variant, Optional ByRef NumColumns As Variant, Optional ByRef InitialColumnWidth As Variant, Optional ByRef Format As Variant, Optional ByRef ApplyBorders As Variant, Optional ByRef ApplyShading As Variant, Optional ByRef ApplyFont As Variant, Optional ByRef ApplyColor As Variant, Optional ByRef ApplyHeadingRows As Variant, Optional ByRef ApplyLastRow As Variant, Optional ByRef ApplyFirstColumn As Variant, Optional ByRef ApplyLastColumn As Variant, Optional ByRef AutoFit As Variant, Optional ByRef AutoFitBehavior As Variant, Optional ByRef DefaultTableBehavior As Variant) As Table
	Property Get NoProofing() As Long
	Property Let NoProofing(ByVal RHS As Long)
	Property Get TopLevelTables() As Tables
	Property Get LanguageDetected() As Boolean
	Property Let LanguageDetected(ByVal RHS As Boolean)
	Property Get FitTextWidth() As Single
	Property Let FitTextWidth(ByVal RHS As Single)
	Sub ClearFormatting()
	Sub PasteAppendTable()
	Property Get HTMLDivisions() As HTMLDivisions
	Property Get SmartTags() As SmartTags
	Attribute SmartTags.VB_MemberFlags = "40"
	Property Get ChildShapeRange() As ShapeRange
	Property Get HasChildShapeRange() As Boolean
	Property Get FootnoteOptions() As FootnoteOptions
	Property Get EndnoteOptions() As EndnoteOptions
	Sub ToggleCharacterCode()
	Sub PasteAndFormat(ByVal Type As WdRecoveryType)
	Sub PasteExcelTable(ByVal LinkedToExcel As Boolean, ByVal WordFormatting As Boolean, ByVal RTF As Boolean)
	Sub ShrinkDiscontiguousSelection()
	Sub InsertStyleSeparator()
	Sub Sort(Optional ByRef ExcludeHeader As Variant, Optional ByRef FieldNumber As Variant, Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef FieldNumber2 As Variant, Optional ByRef SortFieldType2 As Variant, Optional ByRef SortOrder2 As Variant, Optional ByRef FieldNumber3 As Variant, Optional ByRef SortFieldType3 As Variant, Optional ByRef SortOrder3 As Variant, Optional ByRef SortColumn As Variant, Optional ByRef Separator As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef BidiSort As Variant, Optional ByRef IgnoreThe As Variant, Optional ByRef IgnoreKashida As Variant, Optional ByRef IgnoreDiacritics As Variant, Optional ByRef IgnoreHe As Variant, Optional ByRef LanguageID As Variant, Optional ByRef SubFieldNumber As Variant, Optional ByRef SubFieldNumber2 As Variant, Optional ByRef SubFieldNumber3 As Variant)
	Property Get XMLNodes() As XMLNodes
	Attribute XMLNodes.VB_MemberFlags = "40"
	Property Get XMLParentNode() As XMLNode
	Attribute XMLParentNode.VB_MemberFlags = "40"
	Property Get Editors() As Editors
	Property Get XML(Optional ByVal DataOnly As Boolean) As String
	Property Get EnhMetaFileBits() As Variant
	Function GoToEditableRange(Optional ByRef EditorID As Variant) As Range
	Sub InsertXML(ByVal XML As String, Optional ByRef Transform As Variant)
	Sub InsertCaption(ByRef Label As Variant, Optional ByRef Title As Variant, Optional ByRef TitleAutoText As Variant, Optional ByRef Position As Variant, Optional ByRef ExcludeLabel As Variant)
	Sub InsertCrossReference(ByRef ReferenceType As Variant, ByVal ReferenceKind As WdReferenceKind, ByRef ReferenceItem As Variant, Optional ByRef InsertAsHyperlink As Variant, Optional ByRef IncludePosition As Variant, Optional ByRef SeparateNumbers As Variant, Optional ByRef SeparatorString As Variant)
	Property Get OMaths() As OMaths
	Property Get WordOpenXML() As String
	Sub ClearParagraphStyle()
	Sub ClearCharacterAllFormatting()
	Sub ClearCharacterStyle()
	Sub ClearCharacterDirectFormatting()
	Property Get ContentControls() As ContentControls
	Attribute ContentControls.VB_MemberFlags = "40"
	Property Get ParentContentControl() As ContentControl
	Attribute ParentContentControl.VB_MemberFlags = "40"
	Sub ExportAsFixedFormat(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal ExportCurrentPage As Boolean, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
	Sub ReadingModeGrowFont()
	Sub ReadingModeShrinkFont()
	Sub ClearParagraphAllFormatting()
	Sub ClearParagraphDirectFormatting()
	Sub InsertNewPage()
	Sub SortByHeadings(Optional ByRef SortFieldType As Variant, Optional ByRef SortOrder As Variant, Optional ByRef CaseSensitive As Variant, Optional ByRef BidiSort As Variant, Optional ByRef IgnoreThe As Variant, Optional ByRef IgnoreKashida As Variant, Optional ByRef IgnoreDiacritics As Variant, Optional ByRef IgnoreHe As Variant, Optional ByRef LanguageID As Variant)
	Sub ExportAsFixedFormat2(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal ExportCurrentPage As Boolean, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal OptimizeForImageQuality As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
	Sub ExportAsFixedFormat3(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal ExportCurrentPage As Boolean, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal OptimizeForImageQuality As Boolean, Optional ByVal ImproveExportTagging As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
End Class

Class TablesOfAuthoritiesCategories
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As TableOfAuthoritiesCategory
	Attribute Item.VB_UserMemId = 0
End Class

Class TableOfAuthoritiesCategory
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Attribute Name.VB_UserMemId = 0
	Property Get Index() As Long
End Class

Class CaptionLabels
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As CaptionLabel
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String) As CaptionLabel
End Class

Class CaptionLabel
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get BuiltIn() As Boolean
	Property Get ID() As WdCaptionLabelID
	Property Get IncludeChapterNumber() As Boolean
	Property Let IncludeChapterNumber(ByVal RHS As Boolean)
	Property Get NumberStyle() As WdCaptionNumberStyle
	Property Let NumberStyle(ByVal RHS As WdCaptionNumberStyle)
	Property Get ChapterStyleLevel() As Long
	Property Let ChapterStyleLevel(ByVal RHS As Long)
	Property Get Separator() As WdSeparatorType
	Property Let Separator(ByVal RHS As WdSeparatorType)
	Property Get Position() As WdCaptionPosition
	Property Let Position(ByVal RHS As WdCaptionPosition)
	Sub Delete()
End Class

Class AutoCaptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As AutoCaption
	Attribute Item.VB_UserMemId = 0
	Sub CancelAutoInsert()
End Class

Class AutoCaption
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get AutoInsert() As Boolean
	Property Let AutoInsert(ByVal RHS As Boolean)
	Property Get Index() As Long
	Property Get CaptionLabel() As Variant
	Property Let CaptionLabel(ByRef RHS As Variant)
End Class

Class Indexes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Format() As WdIndexFormat
	Property Let Format(ByVal RHS As WdIndexFormat)
	Function Item(ByVal Index As Long) As Index
	Attribute Item.VB_UserMemId = 0
	Function AddOld(ByVal Range As Range, Optional ByRef HeadingSeparator As Variant, Optional ByRef RightAlignPageNumbers As Variant, Optional ByRef Type As Variant, Optional ByRef NumberOfColumns As Variant, Optional ByRef AccentedLetters As Variant) As Index
	Attribute AddOld.VB_MemberFlags = "40"
	Function MarkEntry(ByVal Range As Range, Optional ByRef Entry As Variant, Optional ByRef EntryAutoText As Variant, Optional ByRef CrossReference As Variant, Optional ByRef CrossReferenceAutoText As Variant, Optional ByRef BookmarkName As Variant, Optional ByRef Bold As Variant, Optional ByRef Italic As Variant, Optional ByRef Reading As Variant) As Field
	Sub MarkAllEntries(ByVal Range As Range, Optional ByRef Entry As Variant, Optional ByRef EntryAutoText As Variant, Optional ByRef CrossReference As Variant, Optional ByRef CrossReferenceAutoText As Variant, Optional ByRef BookmarkName As Variant, Optional ByRef Bold As Variant, Optional ByRef Italic As Variant)
	Sub AutoMarkEntries(ByVal ConcordanceFileName As String)
	Function Add(ByVal Range As Range, Optional ByRef HeadingSeparator As Variant, Optional ByRef RightAlignPageNumbers As Variant, Optional ByRef Type As Variant, Optional ByRef NumberOfColumns As Variant, Optional ByRef AccentedLetters As Variant, Optional ByRef SortBy As Variant, Optional ByRef IndexLanguage As Variant) As Index
End Class

Class Index
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get HeadingSeparator() As WdHeadingSeparator
	Property Let HeadingSeparator(ByVal RHS As WdHeadingSeparator)
	Property Get RightAlignPageNumbers() As Boolean
	Property Let RightAlignPageNumbers(ByVal RHS As Boolean)
	Property Get Type() As WdIndexType
	Property Let Type(ByVal RHS As WdIndexType)
	Property Get NumberOfColumns() As Long
	Property Let NumberOfColumns(ByVal RHS As Long)
	Property Get Range() As Range
	Property Get TabLeader() As WdTabLeader
	Property Let TabLeader(ByVal RHS As WdTabLeader)
	Property Get AccentedLetters() As Boolean
	Property Let AccentedLetters(ByVal RHS As Boolean)
	Property Get SortBy() As WdIndexSortBy
	Property Let SortBy(ByVal RHS As WdIndexSortBy)
	Property Get Filter() As WdIndexFilter
	Property Let Filter(ByVal RHS As WdIndexFilter)
	Sub Delete()
	Sub Update()
	Property Get IndexLanguage() As WdLanguageID
	Property Let IndexLanguage(ByVal RHS As WdLanguageID)
End Class

Class AddIn
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Index() As Long
	Property Get Path() As String
	Property Get Installed() As Boolean
	Property Let Installed(ByVal RHS As Boolean)
	Property Get Compiled() As Boolean
	Property Get Autoload() As Boolean
	Sub Delete()
End Class

Class AddIns
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As AddIn
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal FileName As String, Optional ByRef Install As Variant) As AddIn
	Sub Unload(ByVal RemoveFromList As Boolean)
End Class

Class Revisions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As Revision
	Attribute Item.VB_UserMemId = 0
	Sub AcceptAll()
	Sub RejectAll()
End Class

Class Revision
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Author() As String
	Property Get Date() As Date
	Property Get Range() As Range
	Property Get Type() As WdRevisionType
	Property Get Index() As Long
	Sub Accept()
	Sub Reject()
	Property Get Style() As Style
	Property Get FormatDescription() As String
	Property Get MovedRange() As Range
	Property Get Cells() As Cells
End Class

Class Task
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get WindowState() As WdWindowState
	Property Let WindowState(ByVal RHS As WdWindowState)
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Sub Activate(Optional ByRef Wait As Variant)
	Sub Close()
	Sub Move(ByVal Left As Long, ByVal Top As Long)
	Sub Resize(ByVal Width As Long, ByVal Height As Long)
	Sub SendWindowMessage(ByVal Message As Long, ByVal wParam As Long, ByVal lParam As Long)
End Class

Class Tasks
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As Task
	Attribute Item.VB_UserMemId = 0
	Function Exists(ByVal Name As String) As Boolean
	Sub ExitWindows()
End Class

Class HeadersFooters
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As WdHeaderFooterIndex) As HeaderFooter
	Attribute Item.VB_UserMemId = 0
End Class

Class HeaderFooter
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Attribute Range.VB_UserMemId = 0
	Property Get Index() As WdHeaderFooterIndex
	Property Get IsHeader() As Boolean
	Property Get Exists() As Boolean
	Property Let Exists(ByVal RHS As Boolean)
	Property Get PageNumbers() As PageNumbers
	Property Get LinkToPrevious() As Boolean
	Property Let LinkToPrevious(ByVal RHS As Boolean)
	Property Get Shapes() As Shapes
	Property Get IsEmpty() As Boolean
End Class

Class PageNumbers
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get NumberStyle() As WdPageNumberStyle
	Property Let NumberStyle(ByVal RHS As WdPageNumberStyle)
	Property Get IncludeChapterNumber() As Boolean
	Property Let IncludeChapterNumber(ByVal RHS As Boolean)
	Property Get HeadingLevelForChapter() As Long
	Property Let HeadingLevelForChapter(ByVal RHS As Long)
	Property Get ChapterPageSeparator() As WdSeparatorType
	Property Let ChapterPageSeparator(ByVal RHS As WdSeparatorType)
	Property Get RestartNumberingAtSection() As Boolean
	Property Let RestartNumberingAtSection(ByVal RHS As Boolean)
	Property Get StartingNumber() As Long
	Property Let StartingNumber(ByVal RHS As Long)
	Property Get ShowFirstPageNumber() As Boolean
	Property Let ShowFirstPageNumber(ByVal RHS As Boolean)
	Function Item(ByVal Index As Long) As PageNumber
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef PageNumberAlignment As Variant, Optional ByRef FirstPage As Variant) As PageNumber
	Property Get DoubleQuote() As Boolean
	Property Let DoubleQuote(ByVal RHS As Boolean)
End Class

Class PageNumber
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Alignment() As WdPageNumberAlignment
	Property Let Alignment(ByVal RHS As WdPageNumberAlignment)
	Sub Select()
	Sub Copy()
	Sub Cut()
	Sub Delete()
End Class

Class Subdocuments
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Property Get Expanded() As Boolean
	Property Let Expanded(ByVal RHS As Boolean)
	Function Item(ByVal Index As Long) As Subdocument
	Attribute Item.VB_UserMemId = 0
	Function AddFromFile(ByRef Name As Variant, Optional ByRef ConfirmConversions As Variant, Optional ByRef ReadOnly As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef PasswordTemplate As Variant, Optional ByRef Revert As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant) As Subdocument
	Function AddFromRange(ByVal Range As Range) As Subdocument
	Sub Merge(Optional ByRef FirstSubdocument As Variant, Optional ByRef LastSubdocument As Variant)
	Sub Delete()
	Sub Select()
End Class

Class Subdocument
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Locked() As Boolean
	Property Let Locked(ByVal RHS As Boolean)
	Property Get Range() As Range
	Property Get Name() As String
	Property Get Path() As String
	Property Get HasFile() As Boolean
	Property Get Level() As Long
	Sub Delete()
	Sub Split(ByVal Range As Range)
	Function Open() As Document
End Class

Class HeadingStyles
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As HeadingStyle
	Attribute Item.VB_UserMemId = 0
	Function Add(ByRef Style As Variant, ByVal Level As Integer) As HeadingStyle
End Class

Class HeadingStyle
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Attribute Style.VB_UserMemId = 0
	Property Get Level() As Integer
	Property Let Level(ByVal RHS As Integer)
	Sub Delete()
End Class

Class StoryRanges
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As WdStoryType) As Range
	Attribute Item.VB_UserMemId = 0
End Class

Class ListLevel
	Attribute Lib_Closed = True
	Property Get Index() As Long
	Property Get NumberFormat() As String
	Property Let NumberFormat(ByVal RHS As String)
	Property Get TrailingCharacter() As WdTrailingCharacter
	Property Let TrailingCharacter(ByVal RHS As WdTrailingCharacter)
	Property Get NumberStyle() As WdListNumberStyle
	Property Let NumberStyle(ByVal RHS As WdListNumberStyle)
	Property Get NumberPosition() As Single
	Property Let NumberPosition(ByVal RHS As Single)
	Property Get Alignment() As WdListLevelAlignment
	Property Let Alignment(ByVal RHS As WdListLevelAlignment)
	Property Get TextPosition() As Single
	Property Let TextPosition(ByVal RHS As Single)
	Property Get TabPosition() As Single
	Property Let TabPosition(ByVal RHS As Single)
	Property Get ResetOnHigherOld() As Boolean
	Property Let ResetOnHigherOld(ByVal RHS As Boolean)
	Attribute ResetOnHigherOld.VB_MemberFlags = "40"
	Property Get StartAt() As Long
	Property Let StartAt(ByVal RHS As Long)
	Property Get LinkedStyle() As String
	Property Let LinkedStyle(ByVal RHS As String)
	Property Get Font() As Font
	Property Let Font(ByVal RHS As Font)
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ResetOnHigher() As Long
	Property Let ResetOnHigher(ByVal RHS As Long)
	Property Get PictureBullet() As InlineShape
	Function ApplyPictureBullet(ByVal FileName As String) As InlineShape
	Attribute ApplyPictureBullet.VB_UserMemId = 0
End Class

Class ListLevels
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As ListLevel
	Attribute Item.VB_UserMemId = 0
End Class

Class ListTemplate
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get OutlineNumbered() As Boolean
	Property Let OutlineNumbered(ByVal RHS As Boolean)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get ListLevels() As ListLevels
	Function Convert(Optional ByRef Level As Variant) As ListTemplate
End Class

Class ListTemplates
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As ListTemplate
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef OutlineNumbered As Variant, Optional ByRef Name As Variant) As ListTemplate
End Class

Class ListParagraphs
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Paragraph
	Attribute Item.VB_UserMemId = 0
End Class

Class List
	Attribute Lib_Closed = True
	Property Get Range() As Range
	Property Get ListParagraphs() As ListParagraphs
	Property Get SingleListTemplate() As Boolean
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub ConvertNumbersToText(Optional ByRef NumberType As Variant)
	Sub RemoveNumbers(Optional ByRef NumberType As Variant)
	Function CountNumberedItems(Optional ByRef NumberType As Variant, Optional ByRef Level As Variant) As Long
	Sub ApplyListTemplateOld(ByVal ListTemplate As ListTemplate, Optional ByRef ContinuePreviousList As Variant)
	Attribute ApplyListTemplateOld.VB_MemberFlags = "40"
	Function CanContinuePreviousList(ByVal ListTemplate As ListTemplate) As WdContinue
	Sub ApplyListTemplate(ByVal ListTemplate As ListTemplate, Optional ByRef ContinuePreviousList As Variant, Optional ByRef DefaultListBehavior As Variant)
	Property Get StyleName() As String
	Sub ApplyListTemplateWithLevel(ByVal ListTemplate As ListTemplate, Optional ByRef ContinuePreviousList As Variant, Optional ByRef DefaultListBehavior As Variant, Optional ByRef ApplyLevel As Variant)
End Class

Class Lists
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As List
	Attribute Item.VB_UserMemId = 0
End Class

Class ListGallery
	Attribute Lib_Closed = True
	Property Get ListTemplates() As ListTemplates
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Modified(ByVal Index As Long) As Boolean
	Sub Reset(ByVal Index As Long)
End Class

Class ListGalleries
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As WdListGalleryType) As ListGallery
	Attribute Item.VB_UserMemId = 0
End Class

Class KeyBindings
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Context() As Object
	Function Item(ByVal Index As Long) As KeyBinding
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal KeyCategory As WdKeyCategory, ByVal Command As String, ByVal KeyCode As Long, Optional ByRef KeyCode2 As Variant, Optional ByRef CommandParameter As Variant) As KeyBinding
	Sub ClearAll()
	Function Key(ByVal KeyCode As Long, Optional ByRef KeyCode2 As Variant) As KeyBinding
End Class

Class KeysBoundTo
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get KeyCategory() As WdKeyCategory
	Property Get Command() As String
	Property Get CommandParameter() As String
	Property Get Context() As Object
	Function Item(ByVal Index As Long) As KeyBinding
	Attribute Item.VB_UserMemId = 0
	Function Key(ByVal KeyCode As Long, Optional ByRef KeyCode2 As Variant) As KeyBinding
End Class

Class KeyBinding
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Command() As String
	Property Get KeyString() As String
	Property Get Protected() As Boolean
	Property Get KeyCategory() As WdKeyCategory
	Property Get KeyCode() As Long
	Property Get KeyCode2() As Long
	Property Get CommandParameter() As String
	Property Get Context() As Object
	Sub Clear()
	Sub Disable()
	Sub Execute()
	Sub Rebind(ByVal KeyCategory As WdKeyCategory, ByVal Command As String, Optional ByRef CommandParameter As Variant)
End Class

Class FileConverter
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get FormatName() As String
	Attribute FormatName.VB_UserMemId = 0
	Property Get ClassName() As String
	Property Get SaveFormat() As Long
	Property Get OpenFormat() As Long
	Property Get CanSave() As Boolean
	Property Get CanOpen() As Boolean
	Property Get Path() As String
	Property Get Name() As String
	Property Get Extensions() As String
End Class

Class FileConverters
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Property Get ConvertMacWordChevrons() As WdChevronConvertRule
	Property Let ConvertMacWordChevrons(ByVal RHS As WdChevronConvertRule)
	Function Item(ByRef Index As Variant) As FileConverter
	Attribute Item.VB_UserMemId = 0
End Class

Class SynonymInfo
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Word() As String
	Property Get Found() As Boolean
	Property Get MeaningCount() As Long
	Property Get MeaningList() As Variant
	Property Get PartOfSpeechList() As Variant
	Property Get SynonymList(ByRef Meaning As Variant) As Variant
	Property Get AntonymList() As Variant
	Property Get RelatedExpressionList() As Variant
	Property Get RelatedWordList() As Variant
End Class

Class Hyperlinks
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByRef Index As Variant) As Hyperlink
	Attribute Item.VB_UserMemId = 0
	Function [_Add](ByVal Anchor As Object, Optional ByRef Address As Variant, Optional ByRef SubAddress As Variant) As Hyperlink
	Attribute [_Add].VB_MemberFlags = "40"
	Function Add(ByVal Anchor As Object, Optional ByRef Address As Variant, Optional ByRef SubAddress As Variant, Optional ByRef ScreenTip As Variant, Optional ByRef TextToDisplay As Variant, Optional ByRef Target As Variant) As Hyperlink
End Class

Class Hyperlink
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Property Get AddressOld() As String
	Attribute AddressOld.VB_MemberFlags = "40"
	Property Get Type() As Office.MsoHyperlinkType
	Property Get Range() As Range
	Property Get Shape() As Shape
	Property Get SubAddressOld() As String
	Attribute SubAddressOld.VB_MemberFlags = "40"
	Property Get ExtraInfoRequired() As Boolean
	Sub Delete()
	Sub Follow(Optional ByRef NewWindow As Variant, Optional ByRef AddHistory As Variant, Optional ByRef ExtraInfo As Variant, Optional ByRef Method As Variant, Optional ByRef HeaderInfo As Variant)
	Sub AddToFavorites()
	Sub CreateNewDocument(ByVal FileName As String, ByVal EditNow As Boolean, ByVal Overwrite As Boolean)
	Property Get Address() As String
	Property Let Address(ByVal RHS As String)
	Property Get SubAddress() As String
	Property Let SubAddress(ByVal RHS As String)
	Property Get EmailSubject() As String
	Property Let EmailSubject(ByVal RHS As String)
	Property Get ScreenTip() As String
	Property Let ScreenTip(ByVal RHS As String)
	Property Get TextToDisplay() As String
	Property Let TextToDisplay(ByVal RHS As String)
	Property Get Target() As String
	Property Let Target(ByVal RHS As String)
End Class

Class Shapes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByRef Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Function AddCallout(ByVal Type As Office.MsoCalloutType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Optional ByRef Anchor As Variant) As Shape
	Function AddConnector(ByVal Type As Office.MsoConnectorType, ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Attribute AddConnector.VB_MemberFlags = "40"
	Function AddCurve(ByRef SafeArrayOfPoints As Variant, Optional ByRef Anchor As Variant) As Shape
	Function AddLabel(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Optional ByRef Anchor As Variant) As Shape
	Function AddLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single, Optional ByRef Anchor As Variant) As Shape
	Function AddPicture(ByVal FileName As String, Optional ByRef LinkToFile As Variant, Optional ByRef SaveWithDocument As Variant, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant) As Shape
	Function AddPolyline(ByRef SafeArrayOfPoints As Variant, Optional ByRef Anchor As Variant) As Shape
	Function AddShape(ByVal Type As Long, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Optional ByRef Anchor As Variant) As Shape
	Function AddTextEffect(ByVal PresetTextEffect As Office.MsoPresetTextEffect, ByVal Text As String, ByVal FontName As String, ByVal FontSize As Single, ByVal FontBold As Office.MsoTriState, ByVal FontItalic As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single, Optional ByRef Anchor As Variant) As Shape
	Function AddTextbox(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Optional ByRef Anchor As Variant) As Shape
	Function BuildFreeform(ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single) As FreeformBuilder
	Function Range(ByRef Index As Variant) As ShapeRange
	Sub SelectAll()
	Function AddOLEObject(Optional ByRef ClassType As Variant, Optional ByRef FileName As Variant, Optional ByRef LinkToFile As Variant, Optional ByRef DisplayAsIcon As Variant, Optional ByRef IconFileName As Variant, Optional ByRef IconIndex As Variant, Optional ByRef IconLabel As Variant, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant) As Shape
	Function AddOLEControl(Optional ByRef ClassType As Variant, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant) As Shape
	Function AddDiagram(ByVal Type As Office.MsoDiagramType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Optional ByRef Anchor As Variant) As Shape
	Attribute AddDiagram.VB_MemberFlags = "40"
	Function AddCanvas(ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single, Optional ByRef Anchor As Variant) As Shape
	Function AddChart(Optional ByVal Type As Office.XlChartType, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant) As Shape
	Attribute AddChart.VB_MemberFlags = "40"
	Function AddSmartArt(ByVal Layout As Office.SmartArtLayout, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant) As Shape
	Function AddWebVideo(ByVal EmbedCode As String, ByRef VideoWidth As Variant, ByRef VideoHeight As Variant, Optional ByRef PosterFrameImage As Variant, Optional ByRef Url As Variant, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant) As Shape
	Function AddChart2(Optional ByVal Style As Long, Optional ByVal Type As Office.XlChartType, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant, Optional ByRef NewLayout As Variant) As Shape
	Function Add3DModel(ByVal FileName As String, Optional ByRef LinkToFile As Variant, Optional ByRef SaveWithDocument As Variant, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant, Optional ByRef Anchor As Variant) As Shape
End Class

Class ShapeRange
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
	Property Get Callout() As CalloutFormat
	Property Get ConnectionSiteCount() As Long
	Attribute ConnectionSiteCount.VB_MemberFlags = "40"
	Property Get Connector() As Office.MsoTriState
	Attribute Connector.VB_MemberFlags = "40"
	Property Get ConnectorFormat() As ConnectorFormat
	Attribute ConnectorFormat.VB_MemberFlags = "40"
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
	Property Get Hyperlink() As Hyperlink
	Property Get RelativeHorizontalPosition() As WdRelativeHorizontalPosition
	Property Let RelativeHorizontalPosition(ByVal RHS As WdRelativeHorizontalPosition)
	Property Get RelativeVerticalPosition() As WdRelativeVerticalPosition
	Property Let RelativeVerticalPosition(ByVal RHS As WdRelativeVerticalPosition)
	Property Get LockAnchor() As Long
	Property Let LockAnchor(ByVal RHS As Long)
	Property Get WrapFormat() As WrapFormat
	Property Get Anchor() As Range
	Function Item(ByRef Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Sub Align(ByVal Align As Office.MsoAlignCmd, ByVal RelativeTo As Long)
	Sub Apply()
	Sub Delete()
	Sub Distribute(ByVal Distribute As Office.MsoDistributeCmd, ByVal RelativeTo As Long)
	Function Duplicate() As ShapeRange
	Sub Flip(ByVal FlipCmd As Office.MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Function Group() As Shape
	Sub PickUp()
	Function Regroup() As Shape
	Attribute Regroup.VB_MemberFlags = "40"
	Sub RerouteConnections()
	Attribute RerouteConnections.VB_MemberFlags = "40"
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Office.MsoScaleFrom)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Office.MsoScaleFrom)
	Sub Select(Optional ByRef Replace As Variant)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As Office.MsoZOrderCmd)
	Function ConvertToFrame() As Frame
	Attribute ConvertToFrame.VB_MemberFlags = "40"
	Function ConvertToInlineShape() As InlineShape
	Sub Activate()
	Attribute Activate.VB_MemberFlags = "40"
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get HasDiagram() As Office.MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Diagram() As Office.IMsoDiagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As Office.MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get Child() As Office.MsoTriState
	Property Get ParentGroup() As Shape
	Property Get CanvasItems() As CanvasShapes
	Property Get ID() As Long
	Sub CanvasCropLeft(ByVal Increment As Single)
	Sub CanvasCropTop(ByVal Increment As Single)
	Sub CanvasCropRight(ByVal Increment As Single)
	Sub CanvasCropBottom(ByVal Increment As Single)
	Property Let RTF(ByVal RHS As String)
	Attribute RTF.VB_MemberFlags = "40"
	Property Get LayoutInCell() As Long
	Property Let LayoutInCell(ByVal RHS As Long)
	Property Get LeftRelative() As Single
	Property Let LeftRelative(ByVal RHS As Single)
	Property Get TopRelative() As Single
	Property Let TopRelative(ByVal RHS As Single)
	Property Get WidthRelative() As Single
	Property Let WidthRelative(ByVal RHS As Single)
	Property Get HeightRelative() As Single
	Property Let HeightRelative(ByVal RHS As Single)
	Property Get RelativeHorizontalSize() As WdRelativeHorizontalSize
	Property Let RelativeHorizontalSize(ByVal RHS As WdRelativeHorizontalSize)
	Property Get RelativeVerticalSize() As WdRelativeVerticalSize
	Property Let RelativeVerticalSize(ByVal RHS As WdRelativeVerticalSize)
	Property Get SoftEdge() As SoftEdgeFormat
	Property Get Glow() As GlowFormat
	Property Get Reflection() As ReflectionFormat
	Property Get TextFrame2() As Office.TextFrame2
	Property Get ShapeStyle() As Office.MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As Office.MsoShapeStyleIndex)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get GraphicStyle() As Office.MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As Office.MsoGraphicStyleIndex)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As Office.MsoTriState
	Property Let Decorative(ByVal RHS As Office.MsoTriState)
End Class

Class GroupShapes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByRef Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Function Range(ByRef Index As Variant) As ShapeRange
End Class

Class Shape
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
	Property Get Callout() As CalloutFormat
	Property Get ConnectionSiteCount() As Long
	Attribute ConnectionSiteCount.VB_MemberFlags = "40"
	Property Get Connector() As Office.MsoTriState
	Attribute Connector.VB_MemberFlags = "40"
	Property Get ConnectorFormat() As ConnectorFormat
	Attribute ConnectorFormat.VB_MemberFlags = "40"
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
	Property Get Hyperlink() As Hyperlink
	Property Get RelativeHorizontalPosition() As WdRelativeHorizontalPosition
	Property Let RelativeHorizontalPosition(ByVal RHS As WdRelativeHorizontalPosition)
	Property Get RelativeVerticalPosition() As WdRelativeVerticalPosition
	Property Let RelativeVerticalPosition(ByVal RHS As WdRelativeVerticalPosition)
	Property Get LockAnchor() As Long
	Property Let LockAnchor(ByVal RHS As Long)
	Property Get WrapFormat() As WrapFormat
	Property Get OLEFormat() As OLEFormat
	Property Get Anchor() As Range
	Property Get LinkFormat() As LinkFormat
	Sub Apply()
	Sub Delete()
	Function Duplicate() As Shape
	Sub Flip(ByVal FlipCmd As Office.MsoFlipCmd)
	Sub IncrementLeft(ByVal Increment As Single)
	Sub IncrementRotation(ByVal Increment As Single)
	Sub IncrementTop(ByVal Increment As Single)
	Sub PickUp()
	Sub RerouteConnections()
	Attribute RerouteConnections.VB_MemberFlags = "40"
	Sub ScaleHeight(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Office.MsoScaleFrom)
	Sub ScaleWidth(ByVal Factor As Single, ByVal RelativeToOriginalSize As Office.MsoTriState, Optional ByVal Scale As Office.MsoScaleFrom)
	Sub Select(Optional ByRef Replace As Variant)
	Sub SetShapesDefaultProperties()
	Function Ungroup() As ShapeRange
	Sub ZOrder(ByVal ZOrderCmd As Office.MsoZOrderCmd)
	Function ConvertToInlineShape() As InlineShape
	Function ConvertToFrame() As Frame
	Attribute ConvertToFrame.VB_MemberFlags = "40"
	Sub Activate()
	Attribute Activate.VB_MemberFlags = "40"
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get Script() As Office.Script
	Property Get HasDiagram() As Office.MsoTriState
	Attribute HasDiagram.VB_MemberFlags = "40"
	Property Get Diagram() As Office.IMsoDiagram
	Attribute Diagram.VB_MemberFlags = "40"
	Property Get HasDiagramNode() As Office.MsoTriState
	Attribute HasDiagramNode.VB_MemberFlags = "40"
	Property Get DiagramNode() As DiagramNode
	Attribute DiagramNode.VB_MemberFlags = "40"
	Property Get Child() As Office.MsoTriState
	Property Get ParentGroup() As Shape
	Property Get CanvasItems() As CanvasShapes
	Property Get ID() As Long
	Sub CanvasCropLeft(ByVal Increment As Single)
	Sub CanvasCropTop(ByVal Increment As Single)
	Sub CanvasCropRight(ByVal Increment As Single)
	Sub CanvasCropBottom(ByVal Increment As Single)
	Property Let RTF(ByVal RHS As String)
	Attribute RTF.VB_MemberFlags = "40"
	Property Get LayoutInCell() As Long
	Property Let LayoutInCell(ByVal RHS As Long)
	Property Get HasChart() As Office.MsoTriState
	Property Get Chart() As Chart
	Property Get LeftRelative() As Single
	Property Let LeftRelative(ByVal RHS As Single)
	Property Get TopRelative() As Single
	Property Let TopRelative(ByVal RHS As Single)
	Property Get WidthRelative() As Single
	Property Let WidthRelative(ByVal RHS As Single)
	Property Get HeightRelative() As Single
	Property Let HeightRelative(ByVal RHS As Single)
	Property Get RelativeHorizontalSize() As WdRelativeHorizontalSize
	Property Let RelativeHorizontalSize(ByVal RHS As WdRelativeHorizontalSize)
	Property Get RelativeVerticalSize() As WdRelativeVerticalSize
	Property Let RelativeVerticalSize(ByVal RHS As WdRelativeVerticalSize)
	Property Get SoftEdge() As SoftEdgeFormat
	Property Get Glow() As GlowFormat
	Property Get Reflection() As ReflectionFormat
	Property Get TextFrame2() As Office.TextFrame2
	Property Get HasSmartArt() As Office.MsoTriState
	Property Get SmartArt() As Office.SmartArt
	Property Get ShapeStyle() As Office.MsoShapeStyleIndex
	Property Let ShapeStyle(ByVal RHS As Office.MsoShapeStyleIndex)
	Property Get BackgroundStyle() As Office.MsoBackgroundStyleIndex
	Property Let BackgroundStyle(ByVal RHS As Office.MsoBackgroundStyleIndex)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get AnchorID() As Long
	Attribute AnchorID.VB_MemberFlags = "40"
	Property Get EditID() As Long
	Attribute EditID.VB_MemberFlags = "40"
	Property Get GraphicStyle() As Office.MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As Office.MsoGraphicStyleIndex)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As Office.MsoTriState
	Property Let Decorative(ByVal RHS As Office.MsoTriState)
End Class

Class TextFrame
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Shape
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
	Property Get TextRange() As Range
	Property Get ContainingRange() As Range
	Property Get Next() As TextFrame
	Property Let Next(ByVal RHS As TextFrame)
	Property Get Previous() As TextFrame
	Property Let Previous(ByVal RHS As TextFrame)
	Property Get Overflowing() As Boolean
	Property Get HasText() As Long
	Sub BreakForwardLink()
	Function ValidLinkTarget(ByVal TargetTextFrame As TextFrame) As Boolean
	Property Get AutoSize() As Long
	Property Let AutoSize(ByVal RHS As Long)
	Property Get WordWrap() As Long
	Property Let WordWrap(ByVal RHS As Long)
	Property Get VerticalAnchor() As Office.MsoVerticalAnchor
	Property Let VerticalAnchor(ByVal RHS As Office.MsoVerticalAnchor)
	Property Get HorizontalAnchor() As Office.MsoHorizontalAnchor
	Property Let HorizontalAnchor(ByVal RHS As Office.MsoHorizontalAnchor)
	Property Get PathFormat() As Office.MsoPathFormat
	Property Let PathFormat(ByVal RHS As Office.MsoPathFormat)
	Property Get WarpFormat() As Office.MsoWarpFormat
	Property Let WarpFormat(ByVal RHS As Office.MsoWarpFormat)
	Property Get Column() As Office.TextColumn2
	Property Get ThreeD() As ThreeDFormat
	Property Get NoTextRotation() As Office.MsoTriState
	Property Let NoTextRotation(ByVal RHS As Office.MsoTriState)
	Sub DeleteText()
End Class

Alias [_LetterContent] As LetterContent

Class View
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Type() As WdViewType
	Property Let Type(ByVal RHS As WdViewType)
	Attribute Type.VB_UserMemId = 0
	Property Get FullScreen() As Boolean
	Property Let FullScreen(ByVal RHS As Boolean)
	Property Get Draft() As Boolean
	Property Let Draft(ByVal RHS As Boolean)
	Property Get ShowAll() As Boolean
	Property Let ShowAll(ByVal RHS As Boolean)
	Property Get ShowFieldCodes() As Boolean
	Property Let ShowFieldCodes(ByVal RHS As Boolean)
	Property Get MailMergeDataView() As Boolean
	Property Let MailMergeDataView(ByVal RHS As Boolean)
	Property Get Magnifier() As Boolean
	Property Let Magnifier(ByVal RHS As Boolean)
	Property Get ShowFirstLineOnly() As Boolean
	Property Let ShowFirstLineOnly(ByVal RHS As Boolean)
	Property Get ShowFormat() As Boolean
	Property Let ShowFormat(ByVal RHS As Boolean)
	Property Get Zoom() As Zoom
	Property Get ShowObjectAnchors() As Boolean
	Property Let ShowObjectAnchors(ByVal RHS As Boolean)
	Property Get ShowTextBoundaries() As Boolean
	Property Let ShowTextBoundaries(ByVal RHS As Boolean)
	Property Get ShowHighlight() As Boolean
	Property Let ShowHighlight(ByVal RHS As Boolean)
	Property Get ShowDrawings() As Boolean
	Property Let ShowDrawings(ByVal RHS As Boolean)
	Property Get ShowTabs() As Boolean
	Property Let ShowTabs(ByVal RHS As Boolean)
	Property Get ShowSpaces() As Boolean
	Property Let ShowSpaces(ByVal RHS As Boolean)
	Property Get ShowParagraphs() As Boolean
	Property Let ShowParagraphs(ByVal RHS As Boolean)
	Property Get ShowHyphens() As Boolean
	Property Let ShowHyphens(ByVal RHS As Boolean)
	Property Get ShowHiddenText() As Boolean
	Property Let ShowHiddenText(ByVal RHS As Boolean)
	Property Get WrapToWindow() As Boolean
	Property Let WrapToWindow(ByVal RHS As Boolean)
	Property Get ShowPicturePlaceHolders() As Boolean
	Property Let ShowPicturePlaceHolders(ByVal RHS As Boolean)
	Property Get ShowBookmarks() As Boolean
	Property Let ShowBookmarks(ByVal RHS As Boolean)
	Property Get FieldShading() As WdFieldShading
	Property Let FieldShading(ByVal RHS As WdFieldShading)
	Property Get ShowAnimation() As Boolean
	Property Let ShowAnimation(ByVal RHS As Boolean)
	Attribute ShowAnimation.VB_MemberFlags = "40"
	Property Get TableGridlines() As Boolean
	Property Let TableGridlines(ByVal RHS As Boolean)
	Property Get EnlargeFontsLessThan() As Long
	Property Let EnlargeFontsLessThan(ByVal RHS As Long)
	Attribute EnlargeFontsLessThan.VB_MemberFlags = "40"
	Property Get ShowMainTextLayer() As Boolean
	Property Let ShowMainTextLayer(ByVal RHS As Boolean)
	Property Get SeekView() As WdSeekView
	Property Let SeekView(ByVal RHS As WdSeekView)
	Property Get SplitSpecial() As WdSpecialPane
	Property Let SplitSpecial(ByVal RHS As WdSpecialPane)
	Property Get BrowseToWindow() As Long
	Property Let BrowseToWindow(ByVal RHS As Long)
	Attribute BrowseToWindow.VB_MemberFlags = "40"
	Property Get ShowOptionalBreaks() As Boolean
	Property Let ShowOptionalBreaks(ByVal RHS As Boolean)
	Sub CollapseOutline(Optional ByRef Range As Variant)
	Sub ExpandOutline(Optional ByRef Range As Variant)
	Sub ShowAllHeadings()
	Sub ShowHeading(ByVal Level As Long)
	Sub PreviousHeaderFooter()
	Sub NextHeaderFooter()
	Property Get DisplayPageBoundaries() As Boolean
	Property Let DisplayPageBoundaries(ByVal RHS As Boolean)
	Property Get DisplaySmartTags() As Boolean
	Property Let DisplaySmartTags(ByVal RHS As Boolean)
	Attribute DisplaySmartTags.VB_MemberFlags = "40"
	Property Get ShowRevisionsAndComments() As Boolean
	Property Let ShowRevisionsAndComments(ByVal RHS As Boolean)
	Property Get ShowComments() As Boolean
	Property Let ShowComments(ByVal RHS As Boolean)
	Property Get ShowInsertionsAndDeletions() As Boolean
	Property Let ShowInsertionsAndDeletions(ByVal RHS As Boolean)
	Property Get ShowFormatChanges() As Boolean
	Property Let ShowFormatChanges(ByVal RHS As Boolean)
	Property Get RevisionsView() As WdRevisionsView
	Property Let RevisionsView(ByVal RHS As WdRevisionsView)
	Attribute RevisionsView.VB_MemberFlags = "40"
	Property Get RevisionsMode() As WdRevisionsMode
	Property Let RevisionsMode(ByVal RHS As WdRevisionsMode)
	Attribute RevisionsMode.VB_MemberFlags = "40"
	Property Get RevisionsBalloonWidth() As Single
	Property Let RevisionsBalloonWidth(ByVal RHS As Single)
	Property Get RevisionsBalloonWidthType() As WdRevisionsBalloonWidthType
	Property Let RevisionsBalloonWidthType(ByVal RHS As WdRevisionsBalloonWidthType)
	Property Get RevisionsBalloonSide() As WdRevisionsBalloonMargin
	Property Let RevisionsBalloonSide(ByVal RHS As WdRevisionsBalloonMargin)
	Property Get Reviewers() As Reviewers
	Attribute Reviewers.VB_MemberFlags = "40"
	Property Get RevisionsBalloonShowConnectingLines() As Boolean
	Property Let RevisionsBalloonShowConnectingLines(ByVal RHS As Boolean)
	Property Get ReadingLayout() As Boolean
	Property Let ReadingLayout(ByVal RHS As Boolean)
	Property Get ShowXMLMarkup() As Long
	Property Let ShowXMLMarkup(ByVal RHS As Long)
	Property Get ShadeEditableRanges() As Long
	Property Let ShadeEditableRanges(ByVal RHS As Long)
	Property Get ShowInkAnnotations() As Boolean
	Property Let ShowInkAnnotations(ByVal RHS As Boolean)
	Property Get DisplayBackgrounds() As Boolean
	Property Let DisplayBackgrounds(ByVal RHS As Boolean)
	Property Get ReadingLayoutActualView() As Boolean
	Property Let ReadingLayoutActualView(ByVal RHS As Boolean)
	Property Get ReadingLayoutAllowMultiplePages() As Boolean
	Property Let ReadingLayoutAllowMultiplePages(ByVal RHS As Boolean)
	Attribute ReadingLayoutAllowMultiplePages.VB_MemberFlags = "40"
	Property Get ReadingLayoutAllowEditing() As Boolean
	Property Let ReadingLayoutAllowEditing(ByVal RHS As Boolean)
	Attribute ReadingLayoutAllowEditing.VB_MemberFlags = "40"
	Property Get ReadingLayoutTruncateMargins() As WdReadingLayoutMargin
	Property Let ReadingLayoutTruncateMargins(ByVal RHS As WdReadingLayoutMargin)
	Property Get ShowMarkupAreaHighlight() As Boolean
	Property Let ShowMarkupAreaHighlight(ByVal RHS As Boolean)
	Attribute ShowMarkupAreaHighlight.VB_MemberFlags = "40"
	Property Get Panning() As Boolean
	Property Let Panning(ByVal RHS As Boolean)
	Property Get ShowCropMarks() As Boolean
	Property Let ShowCropMarks(ByVal RHS As Boolean)
	Property Get MarkupMode() As WdRevisionsMode
	Property Let MarkupMode(ByVal RHS As WdRevisionsMode)
	Property Get ConflictMode() As Boolean
	Property Let ConflictMode(ByVal RHS As Boolean)
	Property Get ShowOtherAuthors() As Boolean
	Property Let ShowOtherAuthors(ByVal RHS As Boolean)
	Sub ExpandAllHeadings()
	Sub CollapseAllHeadings()
	Property Get RevisionsFilter() As RevisionsFilter
	Property Get PageColor() As WdPageColor
	Property Let PageColor(ByVal RHS As WdPageColor)
	Property Get ColumnWidth() As WdColumnWidth
	Property Let ColumnWidth(ByVal RHS As WdColumnWidth)
	Property Get PageMovementType() As WdPageMovementType
	Property Let PageMovementType(ByVal RHS As WdPageMovementType)
End Class

Class Zoom
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Percentage() As Long
	Property Let Percentage(ByVal RHS As Long)
	Attribute Percentage.VB_UserMemId = 0
	Property Get PageFit() As WdPageFit
	Property Let PageFit(ByVal RHS As WdPageFit)
	Property Get PageRows() As Long
	Property Let PageRows(ByVal RHS As Long)
	Property Get PageColumns() As Long
	Property Let PageColumns(ByVal RHS As Long)
End Class

Class Zooms
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As WdViewType) As Zoom
	Attribute Item.VB_UserMemId = 0
End Class

Class InlineShape
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Range() As Range
	Property Get LinkFormat() As LinkFormat
	Property Get Field() As Field
	Property Get OLEFormat() As OLEFormat
	Property Get Type() As WdInlineShapeType
	Property Get Hyperlink() As Hyperlink
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get ScaleHeight() As Single
	Property Let ScaleHeight(ByVal RHS As Single)
	Property Get ScaleWidth() As Single
	Property Let ScaleWidth(ByVal RHS As Single)
	Property Get LockAspectRatio() As Office.MsoTriState
	Property Let LockAspectRatio(ByVal RHS As Office.MsoTriState)
	Property Get Line() As LineFormat
	Property Get Fill() As FillFormat
	Property Get PictureFormat() As PictureFormat
	Property Let PictureFormat(ByVal RHS As PictureFormat)
	Sub Activate()
	Attribute Activate.VB_MemberFlags = "40"
	Sub Reset()
	Sub Delete()
	Sub Select()
	Function ConvertToShape() As Shape
	Property Get HorizontalLineFormat() As HorizontalLineFormat
	Property Get Script() As Office.Script
	Property Get OWSAnchor() As Long
	Attribute OWSAnchor.VB_MemberFlags = "40"
	Property Get TextEffect() As TextEffectFormat
	Property Let TextEffect(ByVal RHS As TextEffectFormat)
	Property Get AlternativeText() As String
	Property Let AlternativeText(ByVal RHS As String)
	Property Get IsPictureBullet() As Boolean
	Property Get GroupItems() As GroupShapes
	Property Get HasChart() As Office.MsoTriState
	Property Get Chart() As Chart
	Property Get SoftEdge() As SoftEdgeFormat
	Property Get Glow() As GlowFormat
	Property Get Reflection() As ReflectionFormat
	Property Get Shadow() As ShadowFormat
	Property Get HasSmartArt() As Office.MsoTriState
	Property Get SmartArt() As Office.SmartArt
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get AnchorID() As Long
	Attribute AnchorID.VB_MemberFlags = "40"
	Property Get EditID() As Long
	Attribute EditID.VB_MemberFlags = "40"
	Property Get GraphicStyle() As Office.MsoGraphicStyleIndex
	Property Let GraphicStyle(ByVal RHS As Office.MsoGraphicStyleIndex)
	Property Get Model3D() As Model3DFormat
	Property Get Decorative() As Office.MsoTriState
	Property Let Decorative(ByVal RHS As Office.MsoTriState)
End Class

Class InlineShapes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Long) As InlineShape
	Attribute Item.VB_UserMemId = 0
	Function AddPicture(ByVal FileName As String, Optional ByRef LinkToFile As Variant, Optional ByRef SaveWithDocument As Variant, Optional ByRef Range As Variant) As InlineShape
	Function AddOLEObject(Optional ByRef ClassType As Variant, Optional ByRef FileName As Variant, Optional ByRef LinkToFile As Variant, Optional ByRef DisplayAsIcon As Variant, Optional ByRef IconFileName As Variant, Optional ByRef IconIndex As Variant, Optional ByRef IconLabel As Variant, Optional ByRef Range As Variant) As InlineShape
	Function AddOLEControl(Optional ByRef ClassType As Variant, Optional ByRef Range As Variant) As InlineShape
	Function New(ByVal Range As Range) As InlineShape
	Function AddHorizontalLine(ByVal FileName As String, Optional ByRef Range As Variant) As InlineShape
	Function AddHorizontalLineStandard(Optional ByRef Range As Variant) As InlineShape
	Function AddPictureBullet(ByVal FileName As String, Optional ByRef Range As Variant) As InlineShape
	Function AddChart(Optional ByVal Type As Office.XlChartType, Optional ByRef Range As Variant) As InlineShape
	Attribute AddChart.VB_MemberFlags = "40"
	Function AddSmartArt(ByVal Layout As Office.SmartArtLayout, Optional ByRef Range As Variant) As InlineShape
	Function AddWebVideo(ByVal EmbedCode As String, ByRef VideoWidth As Variant, ByRef VideoHeight As Variant, Optional ByRef PosterFrameImage As Variant, Optional ByRef Url As Variant, Optional ByRef Range As Variant) As InlineShape
	Function AddChart2(Optional ByVal Style As Long, Optional ByVal Type As Office.XlChartType, Optional ByRef Range As Variant, Optional ByRef NewLayout As Variant) As InlineShape
	Function Add3DModel(ByVal FileName As String, Optional ByRef LinkToFile As Variant, Optional ByRef SaveWithDocument As Variant, Optional ByRef Range As Variant) As InlineShape
End Class

Class SpellingSuggestions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get SpellingErrorType() As WdSpellingErrorType
	Function Item(ByVal Index As Long) As SpellingSuggestion
	Attribute Item.VB_UserMemId = 0
End Class

Class SpellingSuggestion
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
End Class

Class Dictionaries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Maximum() As Long
	Property Get ActiveCustomDictionary() As Dictionary
	Property Let ActiveCustomDictionary(ByVal RHS As Dictionary)
	Function Item(ByRef Index As Variant) As Dictionary
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal FileName As String) As Dictionary
	Sub ClearAll()
End Class

Class HangulHanjaConversionDictionaries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Maximum() As Long
	Property Get ActiveCustomDictionary() As Dictionary
	Property Let ActiveCustomDictionary(ByVal RHS As Dictionary)
	Property Get BuiltinDictionary() As Dictionary
	Attribute BuiltinDictionary.VB_MemberFlags = "40"
	Function Item(ByRef Index As Variant) As Dictionary
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal FileName As String) As Dictionary
	Sub ClearAll()
End Class

Class Dictionary
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Path() As String
	Property Get LanguageID() As WdLanguageID
	Property Let LanguageID(ByVal RHS As WdLanguageID)
	Property Get ReadOnly() As Boolean
	Property Get Type() As WdDictionaryType
	Property Get LanguageSpecific() As Boolean
	Property Let LanguageSpecific(ByVal RHS As Boolean)
	Sub Delete()
End Class

Class ReadabilityStatistics
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As ReadabilityStatistic
	Attribute Item.VB_UserMemId = 0
End Class

Class ReadabilityStatistic
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Value() As Single
End Class

Class Versions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get AutoVersion() As WdAutoVersions
	Property Let AutoVersion(ByVal RHS As WdAutoVersions)
	Function Item(ByVal Index As Long) As Version
	Attribute Item.VB_UserMemId = 0
	Sub Save(Optional ByRef Comment As Variant)
End Class

Class Version
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get SavedBy() As String
	Property Get Comment() As String
	Property Get Date() As Date
	Property Get Index() As Long
	Sub OpenOld()
	Attribute OpenOld.VB_MemberFlags = "40"
	Sub Delete()
	Function Open() As Document
End Class

Class Options
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AllowAccentedUppercase() As Boolean
	Property Let AllowAccentedUppercase(ByVal RHS As Boolean)
	Property Get WPHelp() As Boolean
	Property Let WPHelp(ByVal RHS As Boolean)
	Attribute WPHelp.VB_MemberFlags = "40"
	Property Get WPDocNavKeys() As Boolean
	Property Let WPDocNavKeys(ByVal RHS As Boolean)
	Attribute WPDocNavKeys.VB_MemberFlags = "40"
	Property Get Pagination() As Boolean
	Property Let Pagination(ByVal RHS As Boolean)
	Property Get BlueScreen() As Boolean
	Property Let BlueScreen(ByVal RHS As Boolean)
	Attribute BlueScreen.VB_MemberFlags = "40"
	Property Get EnableSound() As Boolean
	Property Let EnableSound(ByVal RHS As Boolean)
	Property Get ConfirmConversions() As Boolean
	Property Let ConfirmConversions(ByVal RHS As Boolean)
	Property Get UpdateLinksAtOpen() As Boolean
	Property Let UpdateLinksAtOpen(ByVal RHS As Boolean)
	Property Get SendMailAttach() As Boolean
	Property Let SendMailAttach(ByVal RHS As Boolean)
	Property Get MeasurementUnit() As WdMeasurementUnits
	Property Let MeasurementUnit(ByVal RHS As WdMeasurementUnits)
	Property Get ButtonFieldClicks() As Long
	Property Let ButtonFieldClicks(ByVal RHS As Long)
	Property Get ShortMenuNames() As Boolean
	Property Let ShortMenuNames(ByVal RHS As Boolean)
	Property Get RTFInClipboard() As Boolean
	Property Let RTFInClipboard(ByVal RHS As Boolean)
	Property Get UpdateFieldsAtPrint() As Boolean
	Property Let UpdateFieldsAtPrint(ByVal RHS As Boolean)
	Property Get PrintProperties() As Boolean
	Property Let PrintProperties(ByVal RHS As Boolean)
	Property Get PrintFieldCodes() As Boolean
	Property Let PrintFieldCodes(ByVal RHS As Boolean)
	Property Get PrintComments() As Boolean
	Property Let PrintComments(ByVal RHS As Boolean)
	Property Get PrintHiddenText() As Boolean
	Property Let PrintHiddenText(ByVal RHS As Boolean)
	Property Get EnvelopeFeederInstalled() As Boolean
	Property Get UpdateLinksAtPrint() As Boolean
	Property Let UpdateLinksAtPrint(ByVal RHS As Boolean)
	Property Get PrintBackground() As Boolean
	Property Let PrintBackground(ByVal RHS As Boolean)
	Property Get PrintDrawingObjects() As Boolean
	Property Let PrintDrawingObjects(ByVal RHS As Boolean)
	Property Get DefaultTray() As String
	Property Let DefaultTray(ByVal RHS As String)
	Property Get DefaultTrayID() As Long
	Property Let DefaultTrayID(ByVal RHS As Long)
	Property Get CreateBackup() As Boolean
	Property Let CreateBackup(ByVal RHS As Boolean)
	Property Get AllowFastSave() As Boolean
	Property Let AllowFastSave(ByVal RHS As Boolean)
	Attribute AllowFastSave.VB_MemberFlags = "40"
	Property Get SavePropertiesPrompt() As Boolean
	Property Let SavePropertiesPrompt(ByVal RHS As Boolean)
	Property Get SaveNormalPrompt() As Boolean
	Property Let SaveNormalPrompt(ByVal RHS As Boolean)
	Property Get SaveInterval() As Long
	Property Let SaveInterval(ByVal RHS As Long)
	Property Get BackgroundSave() As Boolean
	Property Let BackgroundSave(ByVal RHS As Boolean)
	Property Get InsertedTextMark() As WdInsertedTextMark
	Property Let InsertedTextMark(ByVal RHS As WdInsertedTextMark)
	Property Get DeletedTextMark() As WdDeletedTextMark
	Property Let DeletedTextMark(ByVal RHS As WdDeletedTextMark)
	Property Get RevisedLinesMark() As WdRevisedLinesMark
	Property Let RevisedLinesMark(ByVal RHS As WdRevisedLinesMark)
	Property Get InsertedTextColor() As WdColorIndex
	Property Let InsertedTextColor(ByVal RHS As WdColorIndex)
	Property Get DeletedTextColor() As WdColorIndex
	Property Let DeletedTextColor(ByVal RHS As WdColorIndex)
	Property Get RevisedLinesColor() As WdColorIndex
	Property Let RevisedLinesColor(ByVal RHS As WdColorIndex)
	Property Get DefaultFilePath(ByVal Path As WdDefaultFilePath) As String
	Property Let DefaultFilePath(ByVal Path As WdDefaultFilePath, ByVal RHS As String)
	Property Get Overtype() As Boolean
	Property Let Overtype(ByVal RHS As Boolean)
	Property Get ReplaceSelection() As Boolean
	Property Let ReplaceSelection(ByVal RHS As Boolean)
	Property Get AllowDragAndDrop() As Boolean
	Property Let AllowDragAndDrop(ByVal RHS As Boolean)
	Property Get AutoWordSelection() As Boolean
	Property Let AutoWordSelection(ByVal RHS As Boolean)
	Property Get INSKeyForPaste() As Boolean
	Property Let INSKeyForPaste(ByVal RHS As Boolean)
	Property Get SmartCutPaste() As Boolean
	Property Let SmartCutPaste(ByVal RHS As Boolean)
	Property Get TabIndentKey() As Boolean
	Property Let TabIndentKey(ByVal RHS As Boolean)
	Property Get PictureEditor() As String
	Property Let PictureEditor(ByVal RHS As String)
	Property Get AnimateScreenMovements() As Boolean
	Property Let AnimateScreenMovements(ByVal RHS As Boolean)
	Property Get VirusProtection() As Boolean
	Property Let VirusProtection(ByVal RHS As Boolean)
	Attribute VirusProtection.VB_MemberFlags = "40"
	Property Get RevisedPropertiesMark() As WdRevisedPropertiesMark
	Property Let RevisedPropertiesMark(ByVal RHS As WdRevisedPropertiesMark)
	Property Get RevisedPropertiesColor() As WdColorIndex
	Property Let RevisedPropertiesColor(ByVal RHS As WdColorIndex)
	Property Get SnapToGrid() As Boolean
	Property Let SnapToGrid(ByVal RHS As Boolean)
	Property Get SnapToShapes() As Boolean
	Property Let SnapToShapes(ByVal RHS As Boolean)
	Property Get GridDistanceHorizontal() As Single
	Property Let GridDistanceHorizontal(ByVal RHS As Single)
	Property Get GridDistanceVertical() As Single
	Property Let GridDistanceVertical(ByVal RHS As Single)
	Property Get GridOriginHorizontal() As Single
	Property Let GridOriginHorizontal(ByVal RHS As Single)
	Property Get GridOriginVertical() As Single
	Property Let GridOriginVertical(ByVal RHS As Single)
	Property Get InlineConversion() As Boolean
	Property Let InlineConversion(ByVal RHS As Boolean)
	Property Get IMEAutomaticControl() As Boolean
	Property Let IMEAutomaticControl(ByVal RHS As Boolean)
	Property Get AutoFormatApplyHeadings() As Boolean
	Property Let AutoFormatApplyHeadings(ByVal RHS As Boolean)
	Property Get AutoFormatApplyLists() As Boolean
	Property Let AutoFormatApplyLists(ByVal RHS As Boolean)
	Property Get AutoFormatApplyBulletedLists() As Boolean
	Property Let AutoFormatApplyBulletedLists(ByVal RHS As Boolean)
	Property Get AutoFormatApplyOtherParas() As Boolean
	Property Let AutoFormatApplyOtherParas(ByVal RHS As Boolean)
	Property Get AutoFormatReplaceQuotes() As Boolean
	Property Let AutoFormatReplaceQuotes(ByVal RHS As Boolean)
	Property Get AutoFormatReplaceSymbols() As Boolean
	Property Let AutoFormatReplaceSymbols(ByVal RHS As Boolean)
	Property Get AutoFormatReplaceOrdinals() As Boolean
	Property Let AutoFormatReplaceOrdinals(ByVal RHS As Boolean)
	Property Get AutoFormatReplaceFractions() As Boolean
	Property Let AutoFormatReplaceFractions(ByVal RHS As Boolean)
	Property Get AutoFormatReplacePlainTextEmphasis() As Boolean
	Property Let AutoFormatReplacePlainTextEmphasis(ByVal RHS As Boolean)
	Property Get AutoFormatPreserveStyles() As Boolean
	Property Let AutoFormatPreserveStyles(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyHeadings() As Boolean
	Property Let AutoFormatAsYouTypeApplyHeadings(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyBorders() As Boolean
	Property Let AutoFormatAsYouTypeApplyBorders(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyBulletedLists() As Boolean
	Property Let AutoFormatAsYouTypeApplyBulletedLists(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyNumberedLists() As Boolean
	Property Let AutoFormatAsYouTypeApplyNumberedLists(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceQuotes() As Boolean
	Property Let AutoFormatAsYouTypeReplaceQuotes(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceSymbols() As Boolean
	Property Let AutoFormatAsYouTypeReplaceSymbols(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceOrdinals() As Boolean
	Property Let AutoFormatAsYouTypeReplaceOrdinals(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceFractions() As Boolean
	Property Let AutoFormatAsYouTypeReplaceFractions(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplacePlainTextEmphasis() As Boolean
	Property Let AutoFormatAsYouTypeReplacePlainTextEmphasis(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeFormatListItemBeginning() As Boolean
	Property Let AutoFormatAsYouTypeFormatListItemBeginning(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeDefineStyles() As Boolean
	Property Let AutoFormatAsYouTypeDefineStyles(ByVal RHS As Boolean)
	Property Get AutoFormatPlainTextWordMail() As Boolean
	Property Let AutoFormatPlainTextWordMail(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceHyperlinks() As Boolean
	Property Let AutoFormatAsYouTypeReplaceHyperlinks(ByVal RHS As Boolean)
	Property Get AutoFormatReplaceHyperlinks() As Boolean
	Property Let AutoFormatReplaceHyperlinks(ByVal RHS As Boolean)
	Property Get DefaultHighlightColorIndex() As WdColorIndex
	Property Let DefaultHighlightColorIndex(ByVal RHS As WdColorIndex)
	Property Get DefaultBorderLineStyle() As WdLineStyle
	Property Let DefaultBorderLineStyle(ByVal RHS As WdLineStyle)
	Property Get CheckSpellingAsYouType() As Boolean
	Property Let CheckSpellingAsYouType(ByVal RHS As Boolean)
	Property Get CheckGrammarAsYouType() As Boolean
	Property Let CheckGrammarAsYouType(ByVal RHS As Boolean)
	Property Get IgnoreInternetAndFileAddresses() As Boolean
	Property Let IgnoreInternetAndFileAddresses(ByVal RHS As Boolean)
	Property Get ShowReadabilityStatistics() As Boolean
	Property Let ShowReadabilityStatistics(ByVal RHS As Boolean)
	Property Get IgnoreUppercase() As Boolean
	Property Let IgnoreUppercase(ByVal RHS As Boolean)
	Property Get IgnoreMixedDigits() As Boolean
	Property Let IgnoreMixedDigits(ByVal RHS As Boolean)
	Property Get SuggestFromMainDictionaryOnly() As Boolean
	Property Let SuggestFromMainDictionaryOnly(ByVal RHS As Boolean)
	Property Get SuggestSpellingCorrections() As Boolean
	Property Let SuggestSpellingCorrections(ByVal RHS As Boolean)
	Property Get DefaultBorderLineWidth() As WdLineWidth
	Property Let DefaultBorderLineWidth(ByVal RHS As WdLineWidth)
	Property Get CheckGrammarWithSpelling() As Boolean
	Property Let CheckGrammarWithSpelling(ByVal RHS As Boolean)
	Property Get DefaultOpenFormat() As WdOpenFormat
	Property Let DefaultOpenFormat(ByVal RHS As WdOpenFormat)
	Property Get PrintDraft() As Boolean
	Property Let PrintDraft(ByVal RHS As Boolean)
	Property Get PrintReverse() As Boolean
	Property Let PrintReverse(ByVal RHS As Boolean)
	Property Get MapPaperSize() As Boolean
	Property Let MapPaperSize(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyTables() As Boolean
	Property Let AutoFormatAsYouTypeApplyTables(ByVal RHS As Boolean)
	Property Get AutoFormatApplyFirstIndents() As Boolean
	Property Let AutoFormatApplyFirstIndents(ByVal RHS As Boolean)
	Property Get AutoFormatMatchParentheses() As Boolean
	Property Let AutoFormatMatchParentheses(ByVal RHS As Boolean)
	Property Get AutoFormatReplaceFarEastDashes() As Boolean
	Property Let AutoFormatReplaceFarEastDashes(ByVal RHS As Boolean)
	Property Get AutoFormatDeleteAutoSpaces() As Boolean
	Property Let AutoFormatDeleteAutoSpaces(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyFirstIndents() As Boolean
	Property Let AutoFormatAsYouTypeApplyFirstIndents(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyDates() As Boolean
	Property Let AutoFormatAsYouTypeApplyDates(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyClosings() As Boolean
	Property Let AutoFormatAsYouTypeApplyClosings(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeMatchParentheses() As Boolean
	Property Let AutoFormatAsYouTypeMatchParentheses(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceFarEastDashes() As Boolean
	Property Let AutoFormatAsYouTypeReplaceFarEastDashes(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeDeleteAutoSpaces() As Boolean
	Property Let AutoFormatAsYouTypeDeleteAutoSpaces(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeInsertClosings() As Boolean
	Property Let AutoFormatAsYouTypeInsertClosings(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeAutoLetterWizard() As Boolean
	Property Let AutoFormatAsYouTypeAutoLetterWizard(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeInsertOvers() As Boolean
	Property Let AutoFormatAsYouTypeInsertOvers(ByVal RHS As Boolean)
	Property Get DisplayGridLines() As Boolean
	Property Let DisplayGridLines(ByVal RHS As Boolean)
	Property Get MatchFuzzyCase() As Boolean
	Property Let MatchFuzzyCase(ByVal RHS As Boolean)
	Property Get MatchFuzzyByte() As Boolean
	Property Let MatchFuzzyByte(ByVal RHS As Boolean)
	Property Get MatchFuzzyHiragana() As Boolean
	Property Let MatchFuzzyHiragana(ByVal RHS As Boolean)
	Property Get MatchFuzzySmallKana() As Boolean
	Property Let MatchFuzzySmallKana(ByVal RHS As Boolean)
	Property Get MatchFuzzyDash() As Boolean
	Property Let MatchFuzzyDash(ByVal RHS As Boolean)
	Property Get MatchFuzzyIterationMark() As Boolean
	Property Let MatchFuzzyIterationMark(ByVal RHS As Boolean)
	Property Get MatchFuzzyKanji() As Boolean
	Property Let MatchFuzzyKanji(ByVal RHS As Boolean)
	Property Get MatchFuzzyOldKana() As Boolean
	Property Let MatchFuzzyOldKana(ByVal RHS As Boolean)
	Property Get MatchFuzzyProlongedSoundMark() As Boolean
	Property Let MatchFuzzyProlongedSoundMark(ByVal RHS As Boolean)
	Property Get MatchFuzzyDZ() As Boolean
	Property Let MatchFuzzyDZ(ByVal RHS As Boolean)
	Property Get MatchFuzzyBV() As Boolean
	Property Let MatchFuzzyBV(ByVal RHS As Boolean)
	Property Get MatchFuzzyTC() As Boolean
	Property Let MatchFuzzyTC(ByVal RHS As Boolean)
	Property Get MatchFuzzyHF() As Boolean
	Property Let MatchFuzzyHF(ByVal RHS As Boolean)
	Property Get MatchFuzzyZJ() As Boolean
	Property Let MatchFuzzyZJ(ByVal RHS As Boolean)
	Property Get MatchFuzzyAY() As Boolean
	Property Let MatchFuzzyAY(ByVal RHS As Boolean)
	Property Get MatchFuzzyKiKu() As Boolean
	Property Let MatchFuzzyKiKu(ByVal RHS As Boolean)
	Property Get MatchFuzzyPunctuation() As Boolean
	Property Let MatchFuzzyPunctuation(ByVal RHS As Boolean)
	Property Get MatchFuzzySpace() As Boolean
	Property Let MatchFuzzySpace(ByVal RHS As Boolean)
	Property Get ApplyFarEastFontsToAscii() As Boolean
	Property Let ApplyFarEastFontsToAscii(ByVal RHS As Boolean)
	Property Get ConvertHighAnsiToFarEast() As Boolean
	Property Let ConvertHighAnsiToFarEast(ByVal RHS As Boolean)
	Property Get PrintOddPagesInAscendingOrder() As Boolean
	Property Let PrintOddPagesInAscendingOrder(ByVal RHS As Boolean)
	Property Get PrintEvenPagesInAscendingOrder() As Boolean
	Property Let PrintEvenPagesInAscendingOrder(ByVal RHS As Boolean)
	Property Get DefaultBorderColorIndex() As WdColorIndex
	Property Let DefaultBorderColorIndex(ByVal RHS As WdColorIndex)
	Property Get EnableMisusedWordsDictionary() As Boolean
	Property Let EnableMisusedWordsDictionary(ByVal RHS As Boolean)
	Property Get AllowCombinedAuxiliaryForms() As Boolean
	Property Let AllowCombinedAuxiliaryForms(ByVal RHS As Boolean)
	Property Get HangulHanjaFastConversion() As Boolean
	Property Let HangulHanjaFastConversion(ByVal RHS As Boolean)
	Property Get CheckHangulEndings() As Boolean
	Property Let CheckHangulEndings(ByVal RHS As Boolean)
	Property Get EnableHangulHanjaRecentOrdering() As Boolean
	Property Let EnableHangulHanjaRecentOrdering(ByVal RHS As Boolean)
	Property Get MultipleWordConversionsMode() As WdMultipleWordConversionsMode
	Property Let MultipleWordConversionsMode(ByVal RHS As WdMultipleWordConversionsMode)
	Sub SetWPHelpOptions(Optional ByRef CommandKeyHelp As Variant, Optional ByRef DocNavigationKeys As Variant, Optional ByRef MouseSimulation As Variant, Optional ByRef DemoGuidance As Variant, Optional ByRef DemoSpeed As Variant, Optional ByRef HelpType As Variant)
	Attribute SetWPHelpOptions.VB_MemberFlags = "40"
	Property Get DefaultBorderColor() As WdColor
	Property Let DefaultBorderColor(ByVal RHS As WdColor)
	Property Get AllowPixelUnits() As Boolean
	Property Let AllowPixelUnits(ByVal RHS As Boolean)
	Property Get UseCharacterUnit() As Boolean
	Property Let UseCharacterUnit(ByVal RHS As Boolean)
	Property Get AllowCompoundNounProcessing() As Boolean
	Property Let AllowCompoundNounProcessing(ByVal RHS As Boolean)
	Property Get AutoKeyboardSwitching() As Boolean
	Property Let AutoKeyboardSwitching(ByVal RHS As Boolean)
	Property Get DocumentViewDirection() As WdDocumentViewDirection
	Property Let DocumentViewDirection(ByVal RHS As WdDocumentViewDirection)
	Property Get ArabicNumeral() As WdArabicNumeral
	Property Let ArabicNumeral(ByVal RHS As WdArabicNumeral)
	Property Get MonthNames() As WdMonthNames
	Property Let MonthNames(ByVal RHS As WdMonthNames)
	Property Get CursorMovement() As WdCursorMovement
	Property Let CursorMovement(ByVal RHS As WdCursorMovement)
	Property Get VisualSelection() As WdVisualSelection
	Property Let VisualSelection(ByVal RHS As WdVisualSelection)
	Property Get ShowDiacritics() As Boolean
	Property Let ShowDiacritics(ByVal RHS As Boolean)
	Property Get ShowControlCharacters() As Boolean
	Property Let ShowControlCharacters(ByVal RHS As Boolean)
	Property Get AddControlCharacters() As Boolean
	Property Let AddControlCharacters(ByVal RHS As Boolean)
	Property Get AddBiDirectionalMarksWhenSavingTextFile() As Boolean
	Property Let AddBiDirectionalMarksWhenSavingTextFile(ByVal RHS As Boolean)
	Property Get StrictInitialAlefHamza() As Boolean
	Property Let StrictInitialAlefHamza(ByVal RHS As Boolean)
	Property Get StrictFinalYaa() As Boolean
	Property Let StrictFinalYaa(ByVal RHS As Boolean)
	Property Get HebrewMode() As WdHebSpellStart
	Property Let HebrewMode(ByVal RHS As WdHebSpellStart)
	Property Get ArabicMode() As WdAraSpeller
	Property Let ArabicMode(ByVal RHS As WdAraSpeller)
	Property Get AllowClickAndTypeMouse() As Boolean
	Property Let AllowClickAndTypeMouse(ByVal RHS As Boolean)
	Property Get UseGermanSpellingReform() As Boolean
	Property Let UseGermanSpellingReform(ByVal RHS As Boolean)
	Property Get InterpretHighAnsi() As WdHighAnsiText
	Property Let InterpretHighAnsi(ByVal RHS As WdHighAnsiText)
	Property Get AddHebDoubleQuote() As Boolean
	Property Let AddHebDoubleQuote(ByVal RHS As Boolean)
	Property Get UseDiffDiacColor() As Boolean
	Property Let UseDiffDiacColor(ByVal RHS As Boolean)
	Property Get DiacriticColorVal() As WdColor
	Property Let DiacriticColorVal(ByVal RHS As WdColor)
	Property Get OptimizeForWord97byDefault() As Boolean
	Property Let OptimizeForWord97byDefault(ByVal RHS As Boolean)
	Property Get LocalNetworkFile() As Boolean
	Property Let LocalNetworkFile(ByVal RHS As Boolean)
	Property Get TypeNReplace() As Boolean
	Property Let TypeNReplace(ByVal RHS As Boolean)
	Property Get SequenceCheck() As Boolean
	Property Let SequenceCheck(ByVal RHS As Boolean)
	Property Get BackgroundOpen() As Boolean
	Property Let BackgroundOpen(ByVal RHS As Boolean)
	Attribute BackgroundOpen.VB_MemberFlags = "40"
	Property Get DisableFeaturesbyDefault() As Boolean
	Property Let DisableFeaturesbyDefault(ByVal RHS As Boolean)
	Property Get PasteAdjustWordSpacing() As Boolean
	Property Let PasteAdjustWordSpacing(ByVal RHS As Boolean)
	Property Get PasteAdjustParagraphSpacing() As Boolean
	Property Let PasteAdjustParagraphSpacing(ByVal RHS As Boolean)
	Property Get PasteAdjustTableFormatting() As Boolean
	Property Let PasteAdjustTableFormatting(ByVal RHS As Boolean)
	Property Get PasteSmartStyleBehavior() As Boolean
	Property Let PasteSmartStyleBehavior(ByVal RHS As Boolean)
	Property Get PasteMergeFromPPT() As Boolean
	Property Let PasteMergeFromPPT(ByVal RHS As Boolean)
	Property Get PasteMergeFromXL() As Boolean
	Property Let PasteMergeFromXL(ByVal RHS As Boolean)
	Property Get CtrlClickHyperlinkToOpen() As Boolean
	Property Let CtrlClickHyperlinkToOpen(ByVal RHS As Boolean)
	Property Get PictureWrapType() As WdWrapTypeMerged
	Property Let PictureWrapType(ByVal RHS As WdWrapTypeMerged)
	Property Get DisableFeaturesIntroducedAfterbyDefault() As WdDisableFeaturesIntroducedAfter
	Property Let DisableFeaturesIntroducedAfterbyDefault(ByVal RHS As WdDisableFeaturesIntroducedAfter)
	Property Get PasteSmartCutPaste() As Boolean
	Property Let PasteSmartCutPaste(ByVal RHS As Boolean)
	Property Get DisplayPasteOptions() As Boolean
	Property Let DisplayPasteOptions(ByVal RHS As Boolean)
	Property Get PromptUpdateStyle() As Boolean
	Property Let PromptUpdateStyle(ByVal RHS As Boolean)
	Property Get DefaultEPostageApp() As String
	Property Let DefaultEPostageApp(ByVal RHS As String)
	Property Get DefaultTextEncoding() As Office.MsoEncoding
	Property Let DefaultTextEncoding(ByVal RHS As Office.MsoEncoding)
	Property Get LabelSmartTags() As Boolean
	Property Let LabelSmartTags(ByVal RHS As Boolean)
	Attribute LabelSmartTags.VB_MemberFlags = "40"
	Property Get DisplaySmartTagButtons() As Boolean
	Property Let DisplaySmartTagButtons(ByVal RHS As Boolean)
	Attribute DisplaySmartTagButtons.VB_MemberFlags = "40"
	Property Get WarnBeforeSavingPrintingSendingMarkup() As Boolean
	Property Let WarnBeforeSavingPrintingSendingMarkup(ByVal RHS As Boolean)
	Property Get StoreRSIDOnSave() As Boolean
	Property Let StoreRSIDOnSave(ByVal RHS As Boolean)
	Property Get ShowFormatError() As Boolean
	Property Let ShowFormatError(ByVal RHS As Boolean)
	Property Get FormatScanning() As Boolean
	Property Let FormatScanning(ByVal RHS As Boolean)
	Property Get PasteMergeLists() As Boolean
	Property Let PasteMergeLists(ByVal RHS As Boolean)
	Property Get AutoCreateNewDrawings() As Boolean
	Property Let AutoCreateNewDrawings(ByVal RHS As Boolean)
	Property Get SmartParaSelection() As Boolean
	Property Let SmartParaSelection(ByVal RHS As Boolean)
	Property Get RevisionsBalloonPrintOrientation() As WdRevisionsBalloonPrintOrientation
	Property Let RevisionsBalloonPrintOrientation(ByVal RHS As WdRevisionsBalloonPrintOrientation)
	Property Get CommentsColor() As WdColorIndex
	Property Let CommentsColor(ByVal RHS As WdColorIndex)
	Property Get PrintXMLTag() As Boolean
	Property Let PrintXMLTag(ByVal RHS As Boolean)
	Property Get PrintBackgrounds() As Boolean
	Property Let PrintBackgrounds(ByVal RHS As Boolean)
	Property Get AllowReadingMode() As Boolean
	Property Let AllowReadingMode(ByVal RHS As Boolean)
	Property Get ShowMarkupOpenSave() As Boolean
	Property Let ShowMarkupOpenSave(ByVal RHS As Boolean)
	Property Get SmartCursoring() As Boolean
	Property Let SmartCursoring(ByVal RHS As Boolean)
	Property Get MoveToTextMark() As WdMoveToTextMark
	Property Let MoveToTextMark(ByVal RHS As WdMoveToTextMark)
	Property Get MoveFromTextMark() As WdMoveFromTextMark
	Property Let MoveFromTextMark(ByVal RHS As WdMoveFromTextMark)
	Property Get BibliographyStyle() As String
	Property Let BibliographyStyle(ByVal RHS As String)
	Property Get BibliographySort() As String
	Property Let BibliographySort(ByVal RHS As String)
	Property Get InsertedCellColor() As WdCellColor
	Property Let InsertedCellColor(ByVal RHS As WdCellColor)
	Property Get DeletedCellColor() As WdCellColor
	Property Let DeletedCellColor(ByVal RHS As WdCellColor)
	Property Get MergedCellColor() As WdCellColor
	Property Let MergedCellColor(ByVal RHS As WdCellColor)
	Property Get SplitCellColor() As WdCellColor
	Property Let SplitCellColor(ByVal RHS As WdCellColor)
	Property Get ShowSelectionFloaties() As Boolean
	Property Let ShowSelectionFloaties(ByVal RHS As Boolean)
	Property Get ShowMenuFloaties() As Boolean
	Property Let ShowMenuFloaties(ByVal RHS As Boolean)
	Property Get ShowDevTools() As Boolean
	Property Let ShowDevTools(ByVal RHS As Boolean)
	Property Get EnableLivePreview() As Boolean
	Property Let EnableLivePreview(ByVal RHS As Boolean)
	Property Get OMathAutoBuildUp() As Boolean
	Property Let OMathAutoBuildUp(ByVal RHS As Boolean)
	Property Get AlwaysUseClearType() As Boolean
	Property Let AlwaysUseClearType(ByVal RHS As Boolean)
	Attribute AlwaysUseClearType.VB_MemberFlags = "40"
	Property Get PasteFormatWithinDocument() As WdPasteOptions
	Property Let PasteFormatWithinDocument(ByVal RHS As WdPasteOptions)
	Property Get PasteFormatBetweenDocuments() As WdPasteOptions
	Property Let PasteFormatBetweenDocuments(ByVal RHS As WdPasteOptions)
	Property Get PasteFormatBetweenStyledDocuments() As WdPasteOptions
	Property Let PasteFormatBetweenStyledDocuments(ByVal RHS As WdPasteOptions)
	Property Get PasteFormatFromExternalSource() As WdPasteOptions
	Property Let PasteFormatFromExternalSource(ByVal RHS As WdPasteOptions)
	Property Get PasteOptionKeepBulletsAndNumbers() As Boolean
	Property Let PasteOptionKeepBulletsAndNumbers(ByVal RHS As Boolean)
	Property Get INSKeyForOvertype() As Boolean
	Property Let INSKeyForOvertype(ByVal RHS As Boolean)
	Property Get RepeatWord() As Boolean
	Property Let RepeatWord(ByVal RHS As Boolean)
	Property Get FrenchReform() As WdFrenchSpeller
	Property Let FrenchReform(ByVal RHS As WdFrenchSpeller)
	Property Get ContextualSpeller() As Boolean
	Property Let ContextualSpeller(ByVal RHS As Boolean)
	Property Get MoveToTextColor() As WdColorIndex
	Property Let MoveToTextColor(ByVal RHS As WdColorIndex)
	Property Get MoveFromTextColor() As WdColorIndex
	Property Let MoveFromTextColor(ByVal RHS As WdColorIndex)
	Property Get OMathCopyLF() As Boolean
	Property Let OMathCopyLF(ByVal RHS As Boolean)
	Property Get UseNormalStyleForList() As Boolean
	Property Let UseNormalStyleForList(ByVal RHS As Boolean)
	Property Get AllowOpenInDraftView() As Boolean
	Property Let AllowOpenInDraftView(ByVal RHS As Boolean)
	Property Get EnableLegacyIMEMode() As Boolean
	Property Let EnableLegacyIMEMode(ByVal RHS As Boolean)
	Property Get DoNotPromptForConvert() As Boolean
	Property Let DoNotPromptForConvert(ByVal RHS As Boolean)
	Property Get PrecisePositioning() As Boolean
	Property Let PrecisePositioning(ByVal RHS As Boolean)
	Property Get UpdateStyleListBehavior() As WdUpdateStyleListBehavior
	Property Let UpdateStyleListBehavior(ByVal RHS As WdUpdateStyleListBehavior)
	Property Get StrictTaaMarboota() As Boolean
	Property Let StrictTaaMarboota(ByVal RHS As Boolean)
	Property Get StrictRussianE() As Boolean
	Property Let StrictRussianE(ByVal RHS As Boolean)
	Property Get SpanishMode() As WdSpanishSpeller
	Property Let SpanishMode(ByVal RHS As WdSpanishSpeller)
	Property Get PortugalReform() As WdPortugueseReform
	Property Let PortugalReform(ByVal RHS As WdPortugueseReform)
	Property Get BrazilReform() As WdPortugueseReform
	Property Let BrazilReform(ByVal RHS As WdPortugueseReform)
	Property Get UpdateFieldsWithTrackedChangesAtPrint() As Boolean
	Property Let UpdateFieldsWithTrackedChangesAtPrint(ByVal RHS As Boolean)
	Property Get DisplayAlignmentGuides() As Boolean
	Property Let DisplayAlignmentGuides(ByVal RHS As Boolean)
	Property Get PageAlignmentGuides() As Boolean
	Property Let PageAlignmentGuides(ByVal RHS As Boolean)
	Property Get MarginAlignmentGuides() As Boolean
	Property Let MarginAlignmentGuides(ByVal RHS As Boolean)
	Property Get ParagraphAlignmentGuides() As Boolean
	Property Let ParagraphAlignmentGuides(ByVal RHS As Boolean)
	Property Get EnableLiveDrag() As Boolean
	Property Let EnableLiveDrag(ByVal RHS As Boolean)
	Property Get UseSubPixelPositioning() As Boolean
	Property Let UseSubPixelPositioning(ByVal RHS As Boolean)
	Property Get AlertIfNotDefault() As Boolean
	Property Let AlertIfNotDefault(ByVal RHS As Boolean)
	Property Get EnableProofingToolsAdvertisement() As Boolean
	Property Let EnableProofingToolsAdvertisement(ByVal RHS As Boolean)
	Property Get PreferCloudSaveLocations() As Boolean
	Property Let PreferCloudSaveLocations(ByVal RHS As Boolean)
	Property Get SkyDriveSignInOption() As Boolean
	Property Let SkyDriveSignInOption(ByVal RHS As Boolean)
	Attribute SkyDriveSignInOption.VB_MemberFlags = "40"
	Property Get ExpandHeadingsOnOpen() As Boolean
	Property Let ExpandHeadingsOnOpen(ByVal RHS As Boolean)
	Property Get UseLocalUserInfo() As Boolean
	Property Let UseLocalUserInfo(ByVal RHS As Boolean)
	Property Get CloudSignInOption() As Boolean
	Property Let CloudSignInOption(ByVal RHS As Boolean)
	Property Get ShowPopupAddRowColToTable() As Boolean
	Property Let ShowPopupAddRowColToTable(ByVal RHS As Boolean)
	Property Get LiveWordCount() As Boolean
	Property Let LiveWordCount(ByVal RHS As Boolean)
	Property Get AllowCoAuthoringOnFilesWithMacros() As Boolean
	Property Let AllowCoAuthoringOnFilesWithMacros(ByVal RHS As Boolean)
End Class

Class MailMessage
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub CheckName()
	Sub Delete()
	Sub DisplayMoveDialog()
	Sub DisplayProperties()
	Sub DisplaySelectNamesDialog()
	Sub Forward()
	Sub GoToNext()
	Sub GoToPrevious()
	Sub Reply()
	Sub ReplyAll()
	Sub ToggleHeader()
End Class

Class ProofreadingErrors
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Type() As WdProofreadingErrorType
	Function Item(ByVal Index As Long) As Range
	Attribute Item.VB_UserMemId = 0
End Class

Class Mailer
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get BCCRecipients() As Variant
	Property Let BCCRecipients(ByRef RHS As Variant)
	Attribute BCCRecipients.VB_MemberFlags = "40"
	Property Get CCRecipients() As Variant
	Property Let CCRecipients(ByRef RHS As Variant)
	Attribute CCRecipients.VB_MemberFlags = "40"
	Property Get Recipients() As Variant
	Property Let Recipients(ByRef RHS As Variant)
	Attribute Recipients.VB_MemberFlags = "40"
	Property Get Enclosures() As Variant
	Property Let Enclosures(ByRef RHS As Variant)
	Attribute Enclosures.VB_MemberFlags = "40"
	Property Get Sender() As String
	Attribute Sender.VB_MemberFlags = "40"
	Property Get SendDateTime() As Date
	Attribute SendDateTime.VB_MemberFlags = "40"
	Property Get Received() As Boolean
	Attribute Received.VB_MemberFlags = "40"
	Property Get Subject() As String
	Property Let Subject(ByVal RHS As String)
	Attribute Subject.VB_MemberFlags = "40"
End Class

Class WrapFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Type() As WdWrapType
	Property Let Type(ByVal RHS As WdWrapType)
	Property Get Side() As WdWrapSideType
	Property Let Side(ByVal RHS As WdWrapSideType)
	Property Get DistanceTop() As Single
	Property Let DistanceTop(ByVal RHS As Single)
	Property Get DistanceBottom() As Single
	Property Let DistanceBottom(ByVal RHS As Single)
	Property Get DistanceLeft() As Single
	Property Let DistanceLeft(ByVal RHS As Single)
	Property Get DistanceRight() As Single
	Property Let DistanceRight(ByVal RHS As Single)
	Property Get AllowOverlap() As Long
	Property Let AllowOverlap(ByVal RHS As Long)
End Class

Class HangulAndAlphabetExceptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As HangulAndAlphabetException
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String) As HangulAndAlphabetException
End Class

Class HangulAndAlphabetException
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Sub Delete()
End Class

Class Adjustments
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get Item(ByVal Index As Long) As Single
	Property Let Item(ByVal Index As Long, ByVal RHS As Single)
	Attribute Item.VB_UserMemId = 0
End Class

Class CalloutFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Accent() As Office.MsoTriState
	Property Let Accent(ByVal RHS As Office.MsoTriState)
	Property Get Angle() As Office.MsoCalloutAngleType
	Property Let Angle(ByVal RHS As Office.MsoCalloutAngleType)
	Property Get AutoAttach() As Office.MsoTriState
	Property Let AutoAttach(ByVal RHS As Office.MsoTriState)
	Attribute AutoAttach.VB_MemberFlags = "40"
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
	Sub AutomaticLength()
	Attribute AutomaticLength.VB_MemberFlags = "40"
	Sub CustomDrop(ByVal Drop As Single)
	Sub CustomLength(ByVal Length As Single)
	Sub PresetDrop(ByVal DropType As Office.MsoCalloutDropType)
End Class

Class ColorFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get RGB() As Long
	Property Let RGB(ByVal RHS As Long)
	Attribute RGB.VB_UserMemId = 0
	Property Get SchemeColor() As Long
	Property Let SchemeColor(ByVal RHS As Long)
	Attribute SchemeColor.VB_MemberFlags = "40"
	Property Get Type() As Office.MsoColorType
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Attribute Name.VB_MemberFlags = "40"
	Property Get TintAndShade() As Single
	Property Let TintAndShade(ByVal RHS As Single)
	Property Get OverPrint() As Office.MsoTriState
	Property Let OverPrint(ByVal RHS As Office.MsoTriState)
	Attribute OverPrint.VB_MemberFlags = "40"
	Property Get Ink(ByVal Index As Long) As Single
	Property Let Ink(ByVal Index As Long, ByVal RHS As Single)
	Attribute Ink.VB_MemberFlags = "40"
	Property Get Cyan() As Long
	Property Let Cyan(ByVal RHS As Long)
	Attribute Cyan.VB_MemberFlags = "40"
	Property Get Magenta() As Long
	Property Let Magenta(ByVal RHS As Long)
	Attribute Magenta.VB_MemberFlags = "40"
	Property Get Yellow() As Long
	Property Let Yellow(ByVal RHS As Long)
	Attribute Yellow.VB_MemberFlags = "40"
	Property Get Black() As Long
	Property Let Black(ByVal RHS As Long)
	Attribute Black.VB_MemberFlags = "40"
	Sub SetCMYK(ByVal Cyan As Long, ByVal Magenta As Long, ByVal Yellow As Long, ByVal Black As Long)
	Attribute SetCMYK.VB_MemberFlags = "40"
	Property Get ObjectThemeColor() As WdThemeColorIndex
	Property Let ObjectThemeColor(ByVal RHS As WdThemeColorIndex)
	Property Get Brightness() As Single
	Property Let Brightness(ByVal RHS As Single)
End Class

Class ConnectorFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get BeginConnected() As Office.MsoTriState
	Property Get BeginConnectedShape() As Shape
	Property Get BeginConnectionSite() As Long
	Property Get EndConnected() As Office.MsoTriState
	Property Get EndConnectedShape() As Shape
	Property Get EndConnectionSite() As Long
	Property Get Parent() As Object
	Property Get Type() As Office.MsoConnectorType
	Property Let Type(ByVal RHS As Office.MsoConnectorType)
	Sub BeginConnect(ByRef ConnectedShape As Shape, ByVal ConnectionSite As Long)
	Sub BeginDisconnect()
	Sub EndConnect(ByRef ConnectedShape As Shape, ByVal ConnectionSite As Long)
	Sub EndDisconnect()
End Class

Class FillFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get BackColor() As ColorFormat
	Property Get ForeColor() As ColorFormat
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

Class FreeformBuilder
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub AddNodes(ByVal SegmentType As Office.MsoSegmentType, ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single, Optional ByVal X2 As Single, Optional ByVal Y2 As Single, Optional ByVal X3 As Single, Optional ByVal Y3 As Single)
	Function ConvertToShape(Optional ByRef Anchor As Variant) As Shape
End Class

Class LineFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get BackColor() As ColorFormat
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

Class PictureFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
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
	Property Get TransparencyColor() As Long
	Property Let TransparencyColor(ByVal RHS As Long)
	Property Get TransparentBackground() As Office.MsoTriState
	Property Let TransparentBackground(ByVal RHS As Office.MsoTriState)
	Sub IncrementBrightness(ByVal Increment As Single)
	Sub IncrementContrast(ByVal Increment As Single)
	Property Get Crop() As Office.Crop
	Property Let Crop(ByVal RHS As Office.Crop)
End Class

Class ShadowFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ForeColor() As ColorFormat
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
	Sub IncrementOffsetX(ByVal Increment As Single)
	Sub IncrementOffsetY(ByVal Increment As Single)
	Property Get Style() As Office.MsoShadowStyle
	Property Let Style(ByVal RHS As Office.MsoShadowStyle)
	Property Get Blur() As Single
	Property Let Blur(ByVal RHS As Single)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get RotateWithShape() As Office.MsoTriState
	Property Let RotateWithShape(ByVal RHS As Office.MsoTriState)
End Class

Class ShapeNode
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get EditingType() As Office.MsoEditingType
	Property Get Points() As Variant
	Property Get SegmentType() As Office.MsoSegmentType
End Class

Class ShapeNodes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Sub Delete(ByVal Index As Long)
	Function Item(ByRef Index As Variant) As ShapeNode
	Attribute Item.VB_UserMemId = 0
	Sub SetEditingType(ByVal Index As Long, ByVal EditingType As Office.MsoEditingType)
	Sub SetPosition(ByVal Index As Long, ByVal X1 As Single, ByVal Y1 As Single)
	Sub SetSegmentType(ByVal Index As Long, ByVal SegmentType As Office.MsoSegmentType)
	Sub Insert(ByVal Index As Long, ByVal SegmentType As Office.MsoSegmentType, ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single, Optional ByVal X2 As Single, Optional ByVal Y2 As Single, Optional ByVal X3 As Single, Optional ByVal Y3 As Single)
End Class

Class TextEffectFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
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
	Sub ToggleVerticalText()
End Class

Class ThreeDFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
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
	Sub IncrementRotationX(ByVal Increment As Single)
	Sub IncrementRotationY(ByVal Increment As Single)
	Sub ResetRotation()
	Sub SetExtrusionDirection(ByVal PresetExtrusionDirection As Office.MsoPresetExtrusionDirection)
	Sub SetThreeDFormat(ByVal PresetThreeDFormat As Office.MsoPresetThreeDFormat)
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

Class ApplicationEvents
	Sub Startup()
	Attribute Startup.VB_MemberFlags = "41"
	Sub Quit()
	Sub DocumentChange()
End Class

Class Global
	Attribute VB_Creatable = True
	Attribute VB_PredeclaredId = True
	Attribute VB_GlobalNameSpace = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Documents() As Documents
	Property Get Windows() As Windows
	Property Get ActiveDocument() As Document
	Property Get ActiveWindow() As Window
	Property Get Selection() As Selection
	Property Get WordBasic() As Object
	Property Get PrintPreview() As Boolean
	Property Let PrintPreview(ByVal RHS As Boolean)
	Property Get RecentFiles() As RecentFiles
	Property Get NormalTemplate() As Template
	Property Get System() As System
	Property Get AutoCorrect() As AutoCorrect
	Property Get FontNames() As FontNames
	Property Get LandscapeFontNames() As FontNames
	Property Get PortraitFontNames() As FontNames
	Property Get Languages() As Languages
	Property Get Assistant() As Office.Assistant
	Attribute Assistant.VB_MemberFlags = "40"
	Property Get FileConverters() As FileConverters
	Property Get Dialogs() As Dialogs
	Property Get CaptionLabels() As CaptionLabels
	Property Get AutoCaptions() As AutoCaptions
	Property Get AddIns() As AddIns
	Property Get Tasks() As Tasks
	Property Get MacroContainer() As Object
	Property Get CommandBars() As Office.CommandBars
	Property Get SynonymInfo(ByVal Word As String, Optional ByRef LanguageID As Variant) As SynonymInfo
	Property Get VBE() As VBIDE.VBE
	Property Get ListGalleries() As ListGalleries
	Property Get ActivePrinter() As String
	Property Let ActivePrinter(ByVal RHS As String)
	Property Get Templates() As Templates
	Property Get CustomizationContext() As Object
	Property Let CustomizationContext(ByVal RHS As Object)
	Property Get KeyBindings() As KeyBindings
	Property Get KeysBoundTo(ByVal KeyCategory As WdKeyCategory, ByVal Command As String, Optional ByRef CommandParameter As Variant) As KeysBoundTo
	Property Get FindKey(ByVal KeyCode As Long, Optional ByRef KeyCode2 As Variant) As KeyBinding
	Property Get Options() As Options
	Property Get CustomDictionaries() As Dictionaries
	Property Let StatusBar(ByVal RHS As String)
	Property Get ShowVisualBasicEditor() As Boolean
	Property Let ShowVisualBasicEditor(ByVal RHS As Boolean)
	Property Get IsObjectValid(ByVal Object As Object) As Boolean
	Property Get HangulHanjaDictionaries() As HangulHanjaConversionDictionaries
	Function Repeat(Optional ByRef Times As Variant) As Boolean
	Sub DDEExecute(ByVal Channel As Long, ByVal Command As String)
	Function DDEInitiate(ByVal App As String, ByVal Topic As String) As Long
	Sub DDEPoke(ByVal Channel As Long, ByVal Item As String, ByVal Data As String)
	Function DDERequest(ByVal Channel As Long, ByVal Item As String) As String
	Sub DDETerminate(ByVal Channel As Long)
	Sub DDETerminateAll()
	Function BuildKeyCode(ByVal Arg1 As WdKey, Optional ByRef Arg2 As Variant, Optional ByRef Arg3 As Variant, Optional ByRef Arg4 As Variant) As Long
	Function KeyString(ByVal KeyCode As Long, Optional ByRef KeyCode2 As Variant) As String
	Function CheckSpelling(ByVal Word As String, Optional ByRef CustomDictionary As Variant, Optional ByRef IgnoreUppercase As Variant, Optional ByRef MainDictionary As Variant, Optional ByRef CustomDictionary2 As Variant, Optional ByRef CustomDictionary3 As Variant, Optional ByRef CustomDictionary4 As Variant, Optional ByRef CustomDictionary5 As Variant, Optional ByRef CustomDictionary6 As Variant, Optional ByRef CustomDictionary7 As Variant, Optional ByRef CustomDictionary8 As Variant, Optional ByRef CustomDictionary9 As Variant, Optional ByRef CustomDictionary10 As Variant) As Boolean
	Function GetSpellingSuggestions(ByVal Word As String, Optional ByRef CustomDictionary As Variant, Optional ByRef IgnoreUppercase As Variant, Optional ByRef MainDictionary As Variant, Optional ByRef SuggestionMode As Variant, Optional ByRef CustomDictionary2 As Variant, Optional ByRef CustomDictionary3 As Variant, Optional ByRef CustomDictionary4 As Variant, Optional ByRef CustomDictionary5 As Variant, Optional ByRef CustomDictionary6 As Variant, Optional ByRef CustomDictionary7 As Variant, Optional ByRef CustomDictionary8 As Variant, Optional ByRef CustomDictionary9 As Variant, Optional ByRef CustomDictionary10 As Variant) As SpellingSuggestions
	Sub Help(ByRef HelpType As Variant)
	Function NewWindow() As Window
	Function CleanString(ByVal String As String) As String
	Sub ChangeFileOpenDirectory(ByVal Path As String)
	Function InchesToPoints(ByVal Inches As Single) As Single
	Function CentimetersToPoints(ByVal Centimeters As Single) As Single
	Function MillimetersToPoints(ByVal Millimeters As Single) As Single
	Function PicasToPoints(ByVal Picas As Single) As Single
	Function LinesToPoints(ByVal Lines As Single) As Single
	Function PointsToInches(ByVal Points As Single) As Single
	Function PointsToCentimeters(ByVal Points As Single) As Single
	Function PointsToMillimeters(ByVal Points As Single) As Single
	Function PointsToPicas(ByVal Points As Single) As Single
	Function PointsToLines(ByVal Points As Single) As Single
	Function PointsToPixels(ByVal Points As Single, Optional ByRef fVertical As Variant) As Single
	Function PixelsToPoints(ByVal Pixels As Single, Optional ByRef fVertical As Variant) As Single
	Property Get LanguageSettings() As Office.LanguageSettings
	Property Get AnswerWizard() As Office.AnswerWizard
	Attribute AnswerWizard.VB_MemberFlags = "40"
	Property Get AutoCorrectEmail() As AutoCorrect
	Property Get ProtectedViewWindows() As ProtectedViewWindows
	Property Get ActiveProtectedViewWindow() As ProtectedViewWindow
	Property Get IsSandboxed() As Boolean
End Class

Class Application
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Event Startup()
	Attribute Startup.VB_MemberFlags = "41"
	Event Quit()
	Event DocumentChange()
	Event DocumentOpen(ByVal Doc As Document)
	Event DocumentBeforeClose(ByVal Doc As Document, ByRef Cancel As Boolean)
	Event DocumentBeforePrint(ByVal Doc As Document, ByRef Cancel As Boolean)
	Event DocumentBeforeSave(ByVal Doc As Document, ByRef SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Event NewDocument(ByVal Doc As Document)
	Event WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
	Event WindowDeactivate(ByVal Doc As Document, ByVal Wn As Window)
	Event WindowSelectionChange(ByVal Sel As Selection)
	Event WindowBeforeRightClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Event WindowBeforeDoubleClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Event EPostagePropertyDialog(ByVal Doc As Document)
	Event EPostageInsert(ByVal Doc As Document)
	Event MailMergeAfterMerge(ByVal Doc As Document, ByVal DocResult As Document)
	Event MailMergeAfterRecordMerge(ByVal Doc As Document)
	Event MailMergeBeforeMerge(ByVal Doc As Document, ByVal StartRecord As Long, ByVal EndRecord As Long, ByRef Cancel As Boolean)
	Event MailMergeBeforeRecordMerge(ByVal Doc As Document, ByRef Cancel As Boolean)
	Event MailMergeDataSourceLoad(ByVal Doc As Document)
	Event MailMergeDataSourceValidate(ByVal Doc As Document, ByRef Handled As Boolean)
	Event MailMergeWizardSendToCustom(ByVal Doc As Document)
	Event MailMergeWizardStateChange(ByVal Doc As Document, ByRef FromState As Long, ByRef ToState As Long, ByRef Handled As Boolean)
	Event WindowSize(ByVal Doc As Document, ByVal Wn As Window)
	Event XMLSelectionChange(ByVal Sel As Selection, ByVal OldXMLNode As XMLNode, ByVal NewXMLNode As XMLNode, ByRef Reason As Long)
	Event XMLValidationError(ByVal XMLNode As XMLNode)
	Event DocumentSync(ByVal Doc As Document, ByVal SyncEventType As Office.MsoSyncEventType)
	Event EPostageInsertEx(ByVal Doc As Document, ByVal cpDeliveryAddrStart As Long, ByVal cpDeliveryAddrEnd As Long, ByVal cpReturnAddrStart As Long, ByVal cpReturnAddrEnd As Long, ByVal xaWidth As Long, ByVal yaHeight As Long, ByVal bstrPrinterName As String, ByVal bstrPaperFeed As String, ByVal fPrint As Boolean, ByRef fCancel As Boolean)
	Event MailMergeDataSourceValidate2(ByVal Doc As Document, ByRef Handled As Boolean)
	Event ProtectedViewWindowOpen(ByVal PvWindow As ProtectedViewWindow)
	Event ProtectedViewWindowBeforeEdit(ByVal PvWindow As ProtectedViewWindow, ByRef Cancel As Boolean)
	Event ProtectedViewWindowBeforeClose(ByVal PvWindow As ProtectedViewWindow, ByVal CloseReason As Long, ByRef Cancel As Boolean)
	Event ProtectedViewWindowSize(ByVal PvWindow As ProtectedViewWindow)
	Event ProtectedViewWindowActivate(ByVal PvWindow As ProtectedViewWindow)
	Event ProtectedViewWindowDeactivate(ByVal PvWindow As ProtectedViewWindow)
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Documents() As Documents
	Property Get Windows() As Windows
	Property Get ActiveDocument() As Document
	Property Get ActiveWindow() As Window
	Property Get Selection() As Selection
	Property Get WordBasic() As Object
	Property Get RecentFiles() As RecentFiles
	Property Get NormalTemplate() As Template
	Property Get System() As System
	Property Get AutoCorrect() As AutoCorrect
	Property Get FontNames() As FontNames
	Property Get LandscapeFontNames() As FontNames
	Property Get PortraitFontNames() As FontNames
	Property Get Languages() As Languages
	Property Get Assistant() As Office.Assistant
	Attribute Assistant.VB_MemberFlags = "40"
	Property Get Browser() As Browser
	Property Get FileConverters() As FileConverters
	Property Get MailingLabel() As MailingLabel
	Property Get Dialogs() As Dialogs
	Property Get CaptionLabels() As CaptionLabels
	Property Get AutoCaptions() As AutoCaptions
	Property Get AddIns() As AddIns
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get Version() As String
	Property Get ScreenUpdating() As Boolean
	Property Let ScreenUpdating(ByVal RHS As Boolean)
	Property Get PrintPreview() As Boolean
	Property Let PrintPreview(ByVal RHS As Boolean)
	Property Get Tasks() As Tasks
	Property Get DisplayStatusBar() As Boolean
	Property Let DisplayStatusBar(ByVal RHS As Boolean)
	Attribute DisplayStatusBar.VB_MemberFlags = "40"
	Property Get SpecialMode() As Boolean
	Property Get UsableWidth() As Long
	Property Get UsableHeight() As Long
	Property Get MathCoprocessorAvailable() As Boolean
	Property Get MouseAvailable() As Boolean
	Property Get International(ByVal Index As WdInternationalIndex) As Variant
	Property Get Build() As String
	Property Get CapsLock() As Boolean
	Property Get NumLock() As Boolean
	Property Get UserName() As String
	Property Let UserName(ByVal RHS As String)
	Property Get UserInitials() As String
	Property Let UserInitials(ByVal RHS As String)
	Property Get UserAddress() As String
	Property Let UserAddress(ByVal RHS As String)
	Property Get MacroContainer() As Object
	Property Get DisplayRecentFiles() As Boolean
	Property Let DisplayRecentFiles(ByVal RHS As Boolean)
	Property Get CommandBars() As Office.CommandBars
	Property Get SynonymInfo(ByVal Word As String, Optional ByRef LanguageID As Variant) As SynonymInfo
	Property Get VBE() As VBIDE.VBE
	Property Get DefaultSaveFormat() As String
	Property Let DefaultSaveFormat(ByVal RHS As String)
	Property Get ListGalleries() As ListGalleries
	Property Get ActivePrinter() As String
	Property Let ActivePrinter(ByVal RHS As String)
	Property Get Templates() As Templates
	Property Get CustomizationContext() As Object
	Property Let CustomizationContext(ByVal RHS As Object)
	Property Get KeyBindings() As KeyBindings
	Property Get KeysBoundTo(ByVal KeyCategory As WdKeyCategory, ByVal Command As String, Optional ByRef CommandParameter As Variant) As KeysBoundTo
	Property Get FindKey(ByVal KeyCode As Long, Optional ByRef KeyCode2 As Variant) As KeyBinding
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Property Get Path() As String
	Property Get DisplayScrollBars() As Boolean
	Property Let DisplayScrollBars(ByVal RHS As Boolean)
	Property Get StartupPath() As String
	Property Let StartupPath(ByVal RHS As String)
	Property Get BackgroundSavingStatus() As Long
	Property Get BackgroundPrintingStatus() As Long
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get WindowState() As WdWindowState
	Property Let WindowState(ByVal RHS As WdWindowState)
	Property Get DisplayAutoCompleteTips() As Boolean
	Property Let DisplayAutoCompleteTips(ByVal RHS As Boolean)
	Property Get Options() As Options
	Property Get DisplayAlerts() As WdAlertLevel
	Property Let DisplayAlerts(ByVal RHS As WdAlertLevel)
	Property Get CustomDictionaries() As Dictionaries
	Property Get PathSeparator() As String
	Property Let StatusBar(ByVal RHS As String)
	Property Get MAPIAvailable() As Boolean
	Property Get DisplayScreenTips() As Boolean
	Property Let DisplayScreenTips(ByVal RHS As Boolean)
	Property Get EnableCancelKey() As WdEnableCancelKey
	Property Let EnableCancelKey(ByVal RHS As WdEnableCancelKey)
	Property Get UserControl() As Boolean
	Property Get FileSearch() As Office.FileSearch
	Attribute FileSearch.VB_MemberFlags = "40"
	Property Get MailSystem() As WdMailSystem
	Property Get DefaultTableSeparator() As String
	Property Let DefaultTableSeparator(ByVal RHS As String)
	Property Get ShowVisualBasicEditor() As Boolean
	Property Let ShowVisualBasicEditor(ByVal RHS As Boolean)
	Property Get BrowseExtraFileTypes() As String
	Property Let BrowseExtraFileTypes(ByVal RHS As String)
	Property Get IsObjectValid(ByVal Object As Object) As Boolean
	Property Get HangulHanjaDictionaries() As HangulHanjaConversionDictionaries
	Property Get MailMessage() As MailMessage
	Property Get FocusInMailHeader() As Boolean
	Sub Quit(Optional ByRef SaveChanges As Variant, Optional ByRef OriginalFormat As Variant, Optional ByRef RouteDocument As Variant)
	Sub ScreenRefresh()
	Sub PrintOutOld(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef FileName As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant)
	Attribute PrintOutOld.VB_MemberFlags = "40"
	Sub LookupNameProperties(ByVal Name As String)
	Sub SubstituteFont(ByVal UnavailableFont As String, ByVal SubstituteFont As String)
	Function Repeat(Optional ByRef Times As Variant) As Boolean
	Sub DDEExecute(ByVal Channel As Long, ByVal Command As String)
	Function DDEInitiate(ByVal App As String, ByVal Topic As String) As Long
	Sub DDEPoke(ByVal Channel As Long, ByVal Item As String, ByVal Data As String)
	Function DDERequest(ByVal Channel As Long, ByVal Item As String) As String
	Sub DDETerminate(ByVal Channel As Long)
	Sub DDETerminateAll()
	Function BuildKeyCode(ByVal Arg1 As WdKey, Optional ByRef Arg2 As Variant, Optional ByRef Arg3 As Variant, Optional ByRef Arg4 As Variant) As Long
	Function KeyString(ByVal KeyCode As Long, Optional ByRef KeyCode2 As Variant) As String
	Sub OrganizerCopy(ByVal Source As String, ByVal Destination As String, ByVal Name As String, ByVal Object As WdOrganizerObject)
	Sub OrganizerDelete(ByVal Source As String, ByVal Name As String, ByVal Object As WdOrganizerObject)
	Sub OrganizerRename(ByVal Source As String, ByVal Name As String, ByVal NewName As String, ByVal Object As WdOrganizerObject)
	Sub AddAddress(ByRef TagID() As String, ByRef Value() As String)
	Function GetAddress(Optional ByRef Name As Variant, Optional ByRef AddressProperties As Variant, Optional ByRef UseAutoText As Variant, Optional ByRef DisplaySelectDialog As Variant, Optional ByRef SelectDialog As Variant, Optional ByRef CheckNamesDialog As Variant, Optional ByRef RecentAddressesChoice As Variant, Optional ByRef UpdateRecentAddresses As Variant) As String
	Function CheckGrammar(ByVal String As String) As Boolean
	Function CheckSpelling(ByVal Word As String, Optional ByRef CustomDictionary As Variant, Optional ByRef IgnoreUppercase As Variant, Optional ByRef MainDictionary As Variant, Optional ByRef CustomDictionary2 As Variant, Optional ByRef CustomDictionary3 As Variant, Optional ByRef CustomDictionary4 As Variant, Optional ByRef CustomDictionary5 As Variant, Optional ByRef CustomDictionary6 As Variant, Optional ByRef CustomDictionary7 As Variant, Optional ByRef CustomDictionary8 As Variant, Optional ByRef CustomDictionary9 As Variant, Optional ByRef CustomDictionary10 As Variant) As Boolean
	Sub ResetIgnoreAll()
	Function GetSpellingSuggestions(ByVal Word As String, Optional ByRef CustomDictionary As Variant, Optional ByRef IgnoreUppercase As Variant, Optional ByRef MainDictionary As Variant, Optional ByRef SuggestionMode As Variant, Optional ByRef CustomDictionary2 As Variant, Optional ByRef CustomDictionary3 As Variant, Optional ByRef CustomDictionary4 As Variant, Optional ByRef CustomDictionary5 As Variant, Optional ByRef CustomDictionary6 As Variant, Optional ByRef CustomDictionary7 As Variant, Optional ByRef CustomDictionary8 As Variant, Optional ByRef CustomDictionary9 As Variant, Optional ByRef CustomDictionary10 As Variant) As SpellingSuggestions
	Sub GoBack()
	Sub Help(ByRef HelpType As Variant)
	Sub AutomaticChange()
	Attribute AutomaticChange.VB_MemberFlags = "40"
	Sub ShowMe()
	Attribute ShowMe.VB_MemberFlags = "40"
	Sub HelpTool()
	Function NewWindow() As Window
	Sub ListCommands(ByVal ListAllCommands As Boolean)
	Sub ShowClipboard()
	Sub OnTime(ByRef When As Variant, ByVal Name As String, Optional ByRef Tolerance As Variant)
	Sub NextLetter()
	Function MountVolume(ByVal Zone As String, ByVal Server As String, ByVal Volume As String, Optional ByRef User As Variant, Optional ByRef UserPassword As Variant, Optional ByRef VolumePassword As Variant) As Integer
	Attribute MountVolume.VB_MemberFlags = "40"
	Function CleanString(ByVal String As String) As String
	Sub SendFax()
	Attribute SendFax.VB_MemberFlags = "40"
	Sub ChangeFileOpenDirectory(ByVal Path As String)
	Sub RunOld(ByVal MacroName As String)
	Attribute RunOld.VB_MemberFlags = "40"
	Sub GoForward()
	Sub Move(ByVal Left As Long, ByVal Top As Long)
	Sub Resize(ByVal Width As Long, ByVal Height As Long)
	Function InchesToPoints(ByVal Inches As Single) As Single
	Function CentimetersToPoints(ByVal Centimeters As Single) As Single
	Function MillimetersToPoints(ByVal Millimeters As Single) As Single
	Function PicasToPoints(ByVal Picas As Single) As Single
	Function LinesToPoints(ByVal Lines As Single) As Single
	Function PointsToInches(ByVal Points As Single) As Single
	Function PointsToCentimeters(ByVal Points As Single) As Single
	Function PointsToMillimeters(ByVal Points As Single) As Single
	Function PointsToPicas(ByVal Points As Single) As Single
	Function PointsToLines(ByVal Points As Single) As Single
	Sub Activate()
	Function PointsToPixels(ByVal Points As Single, Optional ByRef fVertical As Variant) As Single
	Function PixelsToPoints(ByVal Pixels As Single, Optional ByRef fVertical As Variant) As Single
	Sub KeyboardLatin()
	Sub KeyboardBidi()
	Sub ToggleKeyboard()
	Function Keyboard(Optional ByVal LangId As Long) As Long
	Function ProductCode() As String
	Function DefaultWebOptions() As DefaultWebOptions
	Sub DiscussionSupport(ByRef Range As Variant, ByRef cid As Variant, ByRef piCSE As Variant)
	Attribute DiscussionSupport.VB_MemberFlags = "40"
	Sub SetDefaultTheme(ByVal Name As String, ByVal DocumentType As WdDocumentMedium)
	Function GetDefaultTheme(ByVal DocumentType As WdDocumentMedium) As String
	Property Get EmailOptions() As EmailOptions
	Property Get Language() As Office.MsoLanguageID
	Property Get COMAddIns() As Office.COMAddIns
	Property Get CheckLanguage() As Boolean
	Property Let CheckLanguage(ByVal RHS As Boolean)
	Property Get LanguageSettings() As Office.LanguageSettings
	Property Get Dummy1() As Boolean
	Attribute Dummy1.VB_MemberFlags = "40"
	Property Get AnswerWizard() As Office.AnswerWizard
	Attribute AnswerWizard.VB_MemberFlags = "40"
	Property Get FeatureInstall() As Office.MsoFeatureInstall
	Property Let FeatureInstall(ByVal RHS As Office.MsoFeatureInstall)
	Sub PrintOut2000(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef FileName As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant, Optional ByRef PrintZoomColumn As Variant, Optional ByRef PrintZoomRow As Variant, Optional ByRef PrintZoomPaperWidth As Variant, Optional ByRef PrintZoomPaperHeight As Variant)
	Attribute PrintOut2000.VB_MemberFlags = "40"
	Function Run(ByVal MacroName As String, Optional ByRef varg1 As Variant, Optional ByRef varg2 As Variant, Optional ByRef varg3 As Variant, Optional ByRef varg4 As Variant, Optional ByRef varg5 As Variant, Optional ByRef varg6 As Variant, Optional ByRef varg7 As Variant, Optional ByRef varg8 As Variant, Optional ByRef varg9 As Variant, Optional ByRef varg10 As Variant, Optional ByRef varg11 As Variant, Optional ByRef varg12 As Variant, Optional ByRef varg13 As Variant, Optional ByRef varg14 As Variant, Optional ByRef varg15 As Variant, Optional ByRef varg16 As Variant, Optional ByRef varg17 As Variant, Optional ByRef varg18 As Variant, Optional ByRef varg19 As Variant, Optional ByRef varg20 As Variant, Optional ByRef varg21 As Variant, Optional ByRef varg22 As Variant, Optional ByRef varg23 As Variant, Optional ByRef varg24 As Variant, Optional ByRef varg25 As Variant, Optional ByRef varg26 As Variant, Optional ByRef varg27 As Variant, Optional ByRef varg28 As Variant, Optional ByRef varg29 As Variant, Optional ByRef varg30 As Variant) As Variant
	Sub PrintOut(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef FileName As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant, Optional ByRef PrintZoomColumn As Variant, Optional ByRef PrintZoomRow As Variant, Optional ByRef PrintZoomPaperWidth As Variant, Optional ByRef PrintZoomPaperHeight As Variant)
	Property Get AutomationSecurity() As Office.MsoAutomationSecurity
	Property Let AutomationSecurity(ByVal RHS As Office.MsoAutomationSecurity)
	Property Get FileDialog(ByVal FileDialogType As Office.MsoFileDialogType) As Office.FileDialog
	Property Get EmailTemplate() As String
	Property Let EmailTemplate(ByVal RHS As String)
	Property Get ShowWindowsInTaskbar() As Boolean
	Property Let ShowWindowsInTaskbar(ByVal RHS As Boolean)
	Attribute ShowWindowsInTaskbar.VB_MemberFlags = "40"
	Property Get NewDocument() As Office.NewFile
	Property Get ShowStartupDialog() As Boolean
	Property Let ShowStartupDialog(ByVal RHS As Boolean)
	Property Get AutoCorrectEmail() As AutoCorrect
	Property Get TaskPanes() As TaskPanes
	Property Get DefaultLegalBlackline() As Boolean
	Property Let DefaultLegalBlackline(ByVal RHS As Boolean)
	Function Dummy2() As Boolean
	Attribute Dummy2.VB_MemberFlags = "40"
	Property Get SmartTagRecognizers() As SmartTagRecognizers
	Attribute SmartTagRecognizers.VB_MemberFlags = "40"
	Property Get SmartTagTypes() As SmartTagTypes
	Attribute SmartTagTypes.VB_MemberFlags = "40"
	Property Get XMLNamespaces() As XMLNamespaces
	Sub PutFocusInMailHeader()
	Property Get ArbitraryXMLSupportAvailable() As Boolean
	Property Get BuildFull() As String
	Attribute BuildFull.VB_MemberFlags = "40"
	Property Get BuildFeatureCrew() As String
	Attribute BuildFeatureCrew.VB_MemberFlags = "40"
	Sub LoadMasterList(ByVal FileName As String)
	Function CompareDocuments(ByVal OriginalDocument As Document, ByVal RevisedDocument As Document, Optional ByVal Destination As WdCompareDestination, Optional ByVal Granularity As WdGranularity, Optional ByVal CompareFormatting As Boolean, Optional ByVal CompareCaseChanges As Boolean, Optional ByVal CompareWhitespace As Boolean, Optional ByVal CompareTables As Boolean, Optional ByVal CompareHeaders As Boolean, Optional ByVal CompareFootnotes As Boolean, Optional ByVal CompareTextboxes As Boolean, Optional ByVal CompareFields As Boolean, Optional ByVal CompareComments As Boolean, Optional ByVal CompareMoves As Boolean, Optional ByVal RevisedAuthor As String, Optional ByVal IgnoreAllComparisonWarnings As Boolean) As Document
	Function MergeDocuments(ByVal OriginalDocument As Document, ByVal RevisedDocument As Document, Optional ByVal Destination As WdCompareDestination, Optional ByVal Granularity As WdGranularity, Optional ByVal CompareFormatting As Boolean, Optional ByVal CompareCaseChanges As Boolean, Optional ByVal CompareWhitespace As Boolean, Optional ByVal CompareTables As Boolean, Optional ByVal CompareHeaders As Boolean, Optional ByVal CompareFootnotes As Boolean, Optional ByVal CompareTextboxes As Boolean, Optional ByVal CompareFields As Boolean, Optional ByVal CompareComments As Boolean, Optional ByVal CompareMoves As Boolean, Optional ByVal OriginalAuthor As String, Optional ByVal RevisedAuthor As String, Optional ByVal FormatFrom As WdMergeFormatFrom) As Document
	Property Get Bibliography() As Bibliography
	Property Get ShowStylePreviews() As Boolean
	Property Let ShowStylePreviews(ByVal RHS As Boolean)
	Property Get RestrictLinkedStyles() As Boolean
	Property Let RestrictLinkedStyles(ByVal RHS As Boolean)
	Property Get OMathAutoCorrect() As OMathAutoCorrect
	Property Get DisplayDocumentInformationPanel() As Boolean
	Property Let DisplayDocumentInformationPanel(ByVal RHS As Boolean)
	Property Get Assistance() As Office.IAssistance
	Property Get OpenAttachmentsInFullScreen() As Boolean
	Property Let OpenAttachmentsInFullScreen(ByVal RHS As Boolean)
	Property Get ActiveEncryptionSession() As Long
	Property Get DontResetInsertionPointProperties() As Boolean
	Property Let DontResetInsertionPointProperties(ByVal RHS As Boolean)
	Property Get SmartArtLayouts() As Office.SmartArtLayouts
	Property Get SmartArtQuickStyles() As Office.SmartArtQuickStyles
	Property Get SmartArtColors() As Office.SmartArtColors
	Sub ThreeWayMerge(ByVal LocalDocument As Document, ByVal ServerDocument As Document, ByVal BaseDocument As Document, ByVal FavorSource As Boolean)
	Attribute ThreeWayMerge.VB_MemberFlags = "40"
	Sub Dummy4()
	Attribute Dummy4.VB_MemberFlags = "40"
	Property Get UndoRecord() As UndoRecord
	Property Get PickerDialog() As Office.PickerDialog
	Property Get ProtectedViewWindows() As ProtectedViewWindows
	Property Get ActiveProtectedViewWindow() As ProtectedViewWindow
	Property Get IsSandboxed() As Boolean
	Property Get FileValidation() As Office.MsoFileValidationMode
	Property Let FileValidation(ByVal RHS As Office.MsoFileValidationMode)
	Property Get ChartDataPointTrack() As Boolean
	Property Let ChartDataPointTrack(ByVal RHS As Boolean)
	Property Get ShowAnimation() As Boolean
	Property Let ShowAnimation(ByVal RHS As Boolean)
	Property Get DataPrivacyOptions() As Office.DataPrivacyOptions
	Attribute DataPrivacyOptions.VB_MemberFlags = "40"
	Property Get SensitivityLabelPolicy() As Office.SensitivityLabelPolicy
End Class

Class DocumentEvents
	Sub New()
	Sub Open()
	Sub Close()
End Class

Class Document
	Attribute VB_Creatable = True
	Event New()
	Event Open()
	Event Close()
	Event Sync(ByVal SyncEventType As Office.MsoSyncEventType)
	Event XMLAfterInsert(ByVal NewXMLNode As XMLNode, ByVal InUndoRedo As Boolean)
	Event XMLBeforeDelete(ByVal DeletedRange As Range, ByVal OldXMLNode As XMLNode, ByVal InUndoRedo As Boolean)
	Event ContentControlAfterAdd(ByVal NewContentControl As ContentControl, ByVal InUndoRedo As Boolean)
	Event ContentControlBeforeDelete(ByVal OldContentControl As ContentControl, ByVal InUndoRedo As Boolean)
	Event ContentControlOnExit(ByVal ContentControl As ContentControl, ByRef Cancel As Boolean)
	Event ContentControlOnEnter(ByVal ContentControl As ContentControl)
	Event ContentControlBeforeStoreUpdate(ByVal ContentControl As ContentControl, ByRef Content As String)
	Event ContentControlBeforeContentUpdate(ByVal ContentControl As ContentControl, ByRef Content As String)
	Event BuildingBlockInsert(ByVal Range As Range, ByVal Name As String, ByVal Category As String, ByVal BlockType As String, ByVal Template As String)
	Event ContentControlNonContentChange(ByVal ContentControl As ContentControl)
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get BuiltInDocumentProperties() As Object
	Property Get CustomDocumentProperties() As Object
	Property Get Path() As String
	Property Get Bookmarks() As Bookmarks
	Property Get Tables() As Tables
	Property Get Footnotes() As Footnotes
	Property Get Endnotes() As Endnotes
	Property Get Comments() As Comments
	Property Get Type() As WdDocumentType
	Property Get AutoHyphenation() As Boolean
	Property Let AutoHyphenation(ByVal RHS As Boolean)
	Property Get HyphenateCaps() As Boolean
	Property Let HyphenateCaps(ByVal RHS As Boolean)
	Property Get HyphenationZone() As Long
	Property Let HyphenationZone(ByVal RHS As Long)
	Property Get ConsecutiveHyphensLimit() As Long
	Property Let ConsecutiveHyphensLimit(ByVal RHS As Long)
	Property Get Sections() As Sections
	Property Get Paragraphs() As Paragraphs
	Property Get Words() As Words
	Property Get Sentences() As Sentences
	Property Get Characters() As Characters
	Property Get Fields() As Fields
	Property Get FormFields() As FormFields
	Property Get Styles() As Styles
	Property Get Frames() As Frames
	Property Get TablesOfFigures() As TablesOfFigures
	Property Get Variables() As Variables
	Property Get MailMerge() As MailMerge
	Property Get Envelope() As Envelope
	Property Get FullName() As String
	Property Get Revisions() As Revisions
	Property Get TablesOfContents() As TablesOfContents
	Property Get TablesOfAuthorities() As TablesOfAuthorities
	Property Get PageSetup() As PageSetup
	Property Let PageSetup(ByVal RHS As PageSetup)
	Property Get Windows() As Windows
	Property Get HasRoutingSlip() As Boolean
	Property Let HasRoutingSlip(ByVal RHS As Boolean)
	Attribute HasRoutingSlip.VB_MemberFlags = "40"
	Property Get RoutingSlip() As RoutingSlip
	Attribute RoutingSlip.VB_MemberFlags = "40"
	Property Get Routed() As Boolean
	Attribute Routed.VB_MemberFlags = "40"
	Property Get TablesOfAuthoritiesCategories() As TablesOfAuthoritiesCategories
	Property Get Indexes() As Indexes
	Property Get Saved() As Boolean
	Property Let Saved(ByVal RHS As Boolean)
	Property Get Content() As Range
	Property Get ActiveWindow() As Window
	Property Get Kind() As WdDocumentKind
	Property Let Kind(ByVal RHS As WdDocumentKind)
	Property Get ReadOnly() As Boolean
	Property Get Subdocuments() As Subdocuments
	Property Get IsMasterDocument() As Boolean
	Property Get DefaultTabStop() As Single
	Property Let DefaultTabStop(ByVal RHS As Single)
	Property Get EmbedTrueTypeFonts() As Boolean
	Property Let EmbedTrueTypeFonts(ByVal RHS As Boolean)
	Property Get SaveFormsData() As Boolean
	Property Let SaveFormsData(ByVal RHS As Boolean)
	Property Get ReadOnlyRecommended() As Boolean
	Property Let ReadOnlyRecommended(ByVal RHS As Boolean)
	Property Get SaveSubsetFonts() As Boolean
	Property Let SaveSubsetFonts(ByVal RHS As Boolean)
	Property Get Compatibility(ByVal Type As WdCompatibility) As Boolean
	Property Let Compatibility(ByVal Type As WdCompatibility, ByVal RHS As Boolean)
	Property Get StoryRanges() As StoryRanges
	Property Get CommandBars() As Office.CommandBars
	Property Get IsSubdocument() As Boolean
	Property Get SaveFormat() As Long
	Property Get ProtectionType() As WdProtectionType
	Property Get Hyperlinks() As Hyperlinks
	Property Get Shapes() As Shapes
	Property Get ListTemplates() As ListTemplates
	Property Get Lists() As Lists
	Property Get UpdateStylesOnOpen() As Boolean
	Property Let UpdateStylesOnOpen(ByVal RHS As Boolean)
	Property Get AttachedTemplate() As Variant
	Property Let AttachedTemplate(ByRef RHS As Variant)
	Property Get InlineShapes() As InlineShapes
	Property Get Background() As Shape
	Property Let Background(ByVal RHS As Shape)
	Property Get GrammarChecked() As Boolean
	Property Let GrammarChecked(ByVal RHS As Boolean)
	Property Get SpellingChecked() As Boolean
	Property Let SpellingChecked(ByVal RHS As Boolean)
	Property Get ShowGrammaticalErrors() As Boolean
	Property Let ShowGrammaticalErrors(ByVal RHS As Boolean)
	Property Get ShowSpellingErrors() As Boolean
	Property Let ShowSpellingErrors(ByVal RHS As Boolean)
	Property Get Versions() As Versions
	Attribute Versions.VB_MemberFlags = "40"
	Property Get ShowSummary() As Boolean
	Property Let ShowSummary(ByVal RHS As Boolean)
	Attribute ShowSummary.VB_MemberFlags = "40"
	Property Get SummaryViewMode() As WdSummaryMode
	Property Let SummaryViewMode(ByVal RHS As WdSummaryMode)
	Attribute SummaryViewMode.VB_MemberFlags = "40"
	Property Get SummaryLength() As Long
	Property Let SummaryLength(ByVal RHS As Long)
	Attribute SummaryLength.VB_MemberFlags = "40"
	Property Get PrintFractionalWidths() As Boolean
	Property Let PrintFractionalWidths(ByVal RHS As Boolean)
	Attribute PrintFractionalWidths.VB_MemberFlags = "40"
	Property Get PrintPostScriptOverText() As Boolean
	Property Let PrintPostScriptOverText(ByVal RHS As Boolean)
	Property Get Container() As Object
	Property Get PrintFormsData() As Boolean
	Property Let PrintFormsData(ByVal RHS As Boolean)
	Property Get ListParagraphs() As ListParagraphs
	Property Let Password(ByVal RHS As String)
	Property Let WritePassword(ByVal RHS As String)
	Property Get HasPassword() As Boolean
	Property Get WriteReserved() As Boolean
	Property Get ActiveWritingStyle(ByRef LanguageID As Variant) As String
	Property Let ActiveWritingStyle(ByRef LanguageID As Variant, ByVal RHS As String)
	Property Get UserControl() As Boolean
	Property Let UserControl(ByVal RHS As Boolean)
	Property Get HasMailer() As Boolean
	Property Let HasMailer(ByVal RHS As Boolean)
	Attribute HasMailer.VB_MemberFlags = "40"
	Property Get Mailer() As Mailer
	Attribute Mailer.VB_MemberFlags = "40"
	Property Get ReadabilityStatistics() As ReadabilityStatistics
	Property Get GrammaticalErrors() As ProofreadingErrors
	Property Get SpellingErrors() As ProofreadingErrors
	Property Get VBProject() As VBIDE.VBProject
	Property Get FormsDesign() As Boolean
	Property Get [_CodeName]() As String
	Property Let [_CodeName](ByVal RHS As String)
	Property Get CodeName() As String
	Property Get SnapToGrid() As Boolean
	Property Let SnapToGrid(ByVal RHS As Boolean)
	Property Get SnapToShapes() As Boolean
	Property Let SnapToShapes(ByVal RHS As Boolean)
	Property Get GridDistanceHorizontal() As Single
	Property Let GridDistanceHorizontal(ByVal RHS As Single)
	Property Get GridDistanceVertical() As Single
	Property Let GridDistanceVertical(ByVal RHS As Single)
	Property Get GridOriginHorizontal() As Single
	Property Let GridOriginHorizontal(ByVal RHS As Single)
	Property Get GridOriginVertical() As Single
	Property Let GridOriginVertical(ByVal RHS As Single)
	Property Get GridSpaceBetweenHorizontalLines() As Long
	Property Let GridSpaceBetweenHorizontalLines(ByVal RHS As Long)
	Property Get GridSpaceBetweenVerticalLines() As Long
	Property Let GridSpaceBetweenVerticalLines(ByVal RHS As Long)
	Property Get GridOriginFromMargin() As Boolean
	Property Let GridOriginFromMargin(ByVal RHS As Boolean)
	Property Get KerningByAlgorithm() As Boolean
	Property Let KerningByAlgorithm(ByVal RHS As Boolean)
	Property Get JustificationMode() As WdJustificationMode
	Property Let JustificationMode(ByVal RHS As WdJustificationMode)
	Property Get FarEastLineBreakLevel() As WdFarEastLineBreakLevel
	Property Let FarEastLineBreakLevel(ByVal RHS As WdFarEastLineBreakLevel)
	Property Get NoLineBreakBefore() As String
	Property Let NoLineBreakBefore(ByVal RHS As String)
	Property Get NoLineBreakAfter() As String
	Property Let NoLineBreakAfter(ByVal RHS As String)
	Property Get TrackRevisions() As Boolean
	Property Let TrackRevisions(ByVal RHS As Boolean)
	Property Get PrintRevisions() As Boolean
	Property Let PrintRevisions(ByVal RHS As Boolean)
	Property Get ShowRevisions() As Boolean
	Property Let ShowRevisions(ByVal RHS As Boolean)
	Attribute ShowRevisions.VB_MemberFlags = "40"
	Sub Close(Optional ByRef SaveChanges As Variant, Optional ByRef OriginalFormat As Variant, Optional ByRef RouteDocument As Variant)
	Sub SaveAs2000(Optional ByRef FileName As Variant, Optional ByRef FileFormat As Variant, Optional ByRef LockComments As Variant, Optional ByRef Password As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef WritePassword As Variant, Optional ByRef ReadOnlyRecommended As Variant, Optional ByRef EmbedTrueTypeFonts As Variant, Optional ByRef SaveNativePictureFormat As Variant, Optional ByRef SaveFormsData As Variant, Optional ByRef SaveAsAOCELetter As Variant)
	Attribute SaveAs2000.VB_MemberFlags = "40"
	Sub Repaginate()
	Sub FitToPages()
	Sub ManualHyphenation()
	Sub Select()
	Sub DataForm()
	Sub Route()
	Attribute Route.VB_MemberFlags = "40"
	Sub Save()
	Sub PrintOutOld(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant)
	Attribute PrintOutOld.VB_MemberFlags = "40"
	Sub SendMail()
	Function Range(Optional ByRef Start As Variant, Optional ByRef End As Variant) As Range
	Sub RunAutoMacro(ByVal Which As WdAutoMacros)
	Sub Activate()
	Sub PrintPreview()
	Function GoTo(Optional ByRef What As Variant, Optional ByRef Which As Variant, Optional ByRef Count As Variant, Optional ByRef Name As Variant) As Range
	Function Undo(Optional ByRef Times As Variant) As Boolean
	Function Redo(Optional ByRef Times As Variant) As Boolean
	Function ComputeStatistics(ByVal Statistic As WdStatistic, Optional ByRef IncludeFootnotesAndEndnotes As Variant) As Long
	Sub MakeCompatibilityDefault()
	Sub Protect2002(ByVal Type As WdProtectionType, Optional ByRef NoReset As Variant, Optional ByRef Password As Variant)
	Attribute Protect2002.VB_MemberFlags = "40"
	Sub Unprotect(Optional ByRef Password As Variant)
	Sub EditionOptions(ByVal Type As WdEditionType, ByVal Option As WdEditionOption, ByVal Name As String, Optional ByRef Format As Variant)
	Attribute EditionOptions.VB_MemberFlags = "40"
	Sub RunLetterWizard(Optional ByRef LetterContent As Variant, Optional ByRef WizardMode As Variant)
	Function GetLetterContent() As LetterContent
	Sub SetLetterContent(ByRef LetterContent As Variant)
	Sub CopyStylesFromTemplate(ByVal Template As String)
	Sub UpdateStyles()
	Sub CheckGrammar()
	Sub CheckSpelling(Optional ByRef CustomDictionary As Variant, Optional ByRef IgnoreUppercase As Variant, Optional ByRef AlwaysSuggest As Variant, Optional ByRef CustomDictionary2 As Variant, Optional ByRef CustomDictionary3 As Variant, Optional ByRef CustomDictionary4 As Variant, Optional ByRef CustomDictionary5 As Variant, Optional ByRef CustomDictionary6 As Variant, Optional ByRef CustomDictionary7 As Variant, Optional ByRef CustomDictionary8 As Variant, Optional ByRef CustomDictionary9 As Variant, Optional ByRef CustomDictionary10 As Variant)
	Sub FollowHyperlink(Optional ByRef Address As Variant, Optional ByRef SubAddress As Variant, Optional ByRef NewWindow As Variant, Optional ByRef AddHistory As Variant, Optional ByRef ExtraInfo As Variant, Optional ByRef Method As Variant, Optional ByRef HeaderInfo As Variant)
	Sub AddToFavorites()
	Sub Reload()
	Function AutoSummarize(Optional ByRef Length As Variant, Optional ByRef Mode As Variant, Optional ByRef UpdateProperties As Variant) As Range
	Attribute AutoSummarize.VB_MemberFlags = "40"
	Sub RemoveNumbers(Optional ByRef NumberType As Variant)
	Sub ConvertNumbersToText(Optional ByRef NumberType As Variant)
	Function CountNumberedItems(Optional ByRef NumberType As Variant, Optional ByRef Level As Variant) As Long
	Sub Post()
	Sub ToggleFormsDesign()
	Sub Compare2000(ByVal Name As String)
	Attribute Compare2000.VB_MemberFlags = "40"
	Sub UpdateSummaryProperties()
	Attribute UpdateSummaryProperties.VB_MemberFlags = "40"
	Function GetCrossReferenceItems(ByRef ReferenceType As Variant) As Variant
	Sub AutoFormat()
	Sub ViewCode()
	Sub ViewPropertyBrowser()
	Sub ForwardMailer()
	Attribute ForwardMailer.VB_MemberFlags = "40"
	Sub Reply()
	Attribute Reply.VB_MemberFlags = "40"
	Sub ReplyAll()
	Attribute ReplyAll.VB_MemberFlags = "40"
	Sub SendMailer(Optional ByRef FileFormat As Variant, Optional ByRef Priority As Variant)
	Attribute SendMailer.VB_MemberFlags = "40"
	Sub UndoClear()
	Sub PresentIt()
	Sub SendFax(ByVal Address As String, Optional ByRef Subject As Variant)
	Sub Merge2000(ByVal FileName As String)
	Attribute Merge2000.VB_MemberFlags = "40"
	Sub ClosePrintPreview()
	Sub CheckConsistency()
	Function CreateLetterContent(ByVal DateFormat As String, ByVal IncludeHeaderFooter As Boolean, ByVal PageDesign As String, ByVal LetterStyle As WdLetterStyle, ByVal Letterhead As Boolean, ByVal LetterheadLocation As WdLetterheadLocation, ByVal LetterheadSize As Single, ByVal RecipientName As String, ByVal RecipientAddress As String, ByVal Salutation As String, ByVal SalutationType As WdSalutationType, ByVal RecipientReference As String, ByVal MailingInstructions As String, ByVal AttentionLine As String, ByVal Subject As String, ByVal CCList As String, ByVal ReturnAddress As String, ByVal SenderName As String, ByVal Closing As String, ByVal SenderCompany As String, ByVal SenderJobTitle As String, ByVal SenderInitials As String, ByVal EnclosureNumber As Long, Optional ByRef InfoBlock As Variant, Optional ByRef RecipientCode As Variant, Optional ByRef RecipientGender As Variant, Optional ByRef ReturnAddressShortForm As Variant, Optional ByRef SenderCity As Variant, Optional ByRef SenderCode As Variant, Optional ByRef SenderGender As Variant, Optional ByRef SenderReference As Variant) As LetterContent
	Sub AcceptAllRevisions()
	Sub RejectAllRevisions()
	Sub DetectLanguage()
	Sub ApplyTheme(ByVal Name As String)
	Sub RemoveTheme()
	Sub WebPagePreview()
	Sub ReloadAs(ByVal Encoding As Office.MsoEncoding)
	Property Get ActiveTheme() As String
	Property Get ActiveThemeDisplayName() As String
	Property Get Email() As Email
	Property Get Scripts() As Office.Scripts
	Property Get LanguageDetected() As Boolean
	Property Let LanguageDetected(ByVal RHS As Boolean)
	Property Get FarEastLineBreakLanguage() As WdFarEastLineBreakLanguageID
	Property Let FarEastLineBreakLanguage(ByVal RHS As WdFarEastLineBreakLanguageID)
	Property Get Frameset() As Frameset
	Property Get ClickAndTypeParagraphStyle() As Variant
	Property Let ClickAndTypeParagraphStyle(ByRef RHS As Variant)
	Property Get HTMLProject() As Office.HTMLProject
	Attribute HTMLProject.VB_MemberFlags = "40"
	Property Get WebOptions() As WebOptions
	Property Get OpenEncoding() As Office.MsoEncoding
	Property Get SaveEncoding() As Office.MsoEncoding
	Property Let SaveEncoding(ByVal RHS As Office.MsoEncoding)
	Property Get OptimizeForWord97() As Boolean
	Property Let OptimizeForWord97(ByVal RHS As Boolean)
	Property Get VBASigned() As Boolean
	Sub PrintOut2000(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant, Optional ByRef PrintZoomColumn As Variant, Optional ByRef PrintZoomRow As Variant, Optional ByRef PrintZoomPaperWidth As Variant, Optional ByRef PrintZoomPaperHeight As Variant)
	Attribute PrintOut2000.VB_MemberFlags = "40"
	Sub sblt(ByVal s As String)
	Attribute sblt.VB_MemberFlags = "40"
	Sub ConvertVietDoc(ByVal CodePageOrigin As Long)
	Sub PrintOut(Optional ByRef Background As Variant, Optional ByRef Append As Variant, Optional ByRef Range As Variant, Optional ByRef OutputFileName As Variant, Optional ByRef From As Variant, Optional ByRef To As Variant, Optional ByRef Item As Variant, Optional ByRef Copies As Variant, Optional ByRef Pages As Variant, Optional ByRef PageType As Variant, Optional ByRef PrintToFile As Variant, Optional ByRef Collate As Variant, Optional ByRef ActivePrinterMacGX As Variant, Optional ByRef ManualDuplexPrint As Variant, Optional ByRef PrintZoomColumn As Variant, Optional ByRef PrintZoomRow As Variant, Optional ByRef PrintZoomPaperWidth As Variant, Optional ByRef PrintZoomPaperHeight As Variant)
	Property Get MailEnvelope() As Office.MsoEnvelope
	Property Get DisableFeatures() As Boolean
	Property Let DisableFeatures(ByVal RHS As Boolean)
	Property Get DoNotEmbedSystemFonts() As Boolean
	Property Let DoNotEmbedSystemFonts(ByVal RHS As Boolean)
	Property Get Signatures() As Office.SignatureSet
	Property Get DefaultTargetFrame() As String
	Property Let DefaultTargetFrame(ByVal RHS As String)
	Property Get HTMLDivisions() As HTMLDivisions
	Property Get DisableFeaturesIntroducedAfter() As WdDisableFeaturesIntroducedAfter
	Property Let DisableFeaturesIntroducedAfter(ByVal RHS As WdDisableFeaturesIntroducedAfter)
	Property Get RemovePersonalInformation() As Boolean
	Property Let RemovePersonalInformation(ByVal RHS As Boolean)
	Property Get SmartTags() As SmartTags
	Attribute SmartTags.VB_MemberFlags = "40"
	Sub Compare2002(ByVal Name As String, Optional ByRef AuthorName As Variant, Optional ByRef CompareTarget As Variant, Optional ByRef DetectFormatChanges As Variant, Optional ByRef IgnoreAllComparisonWarnings As Variant, Optional ByRef AddToRecentFiles As Variant)
	Attribute Compare2002.VB_MemberFlags = "40"
	Sub CheckIn(Optional ByVal SaveChanges As Boolean, Optional ByRef Comments As Variant, Optional ByVal MakePublic As Boolean)
	Function CanCheckin() As Boolean
	Sub Merge(ByVal FileName As String, Optional ByRef MergeTarget As Variant, Optional ByRef DetectFormatChanges As Variant, Optional ByRef UseFormattingFrom As Variant, Optional ByRef AddToRecentFiles As Variant)
	Property Get EmbedSmartTags() As Boolean
	Property Let EmbedSmartTags(ByVal RHS As Boolean)
	Attribute EmbedSmartTags.VB_MemberFlags = "40"
	Property Get SmartTagsAsXMLProps() As Boolean
	Property Let SmartTagsAsXMLProps(ByVal RHS As Boolean)
	Attribute SmartTagsAsXMLProps.VB_MemberFlags = "40"
	Property Get TextEncoding() As Office.MsoEncoding
	Property Let TextEncoding(ByVal RHS As Office.MsoEncoding)
	Property Get TextLineEnding() As WdLineEndingType
	Property Let TextLineEnding(ByVal RHS As WdLineEndingType)
	Sub SendForReview(Optional ByRef Recipients As Variant, Optional ByRef Subject As Variant, Optional ByRef ShowMessage As Variant, Optional ByRef IncludeAttachment As Variant)
	Sub ReplyWithChanges(Optional ByRef ShowMessage As Variant)
	Sub EndReview()
	Property Get StyleSheets() As StyleSheets
	Property Get DefaultTableStyle() As Variant
	Property Get PasswordEncryptionProvider() As String
	Property Get PasswordEncryptionAlgorithm() As String
	Property Get PasswordEncryptionKeyLength() As Long
	Property Get PasswordEncryptionFileProperties() As Boolean
	Sub SetPasswordEncryptionOptions(ByVal PasswordEncryptionProvider As String, ByVal PasswordEncryptionAlgorithm As String, ByVal PasswordEncryptionKeyLength As Long, Optional ByRef PasswordEncryptionFileProperties As Variant)
	Sub RecheckSmartTags()
	Attribute RecheckSmartTags.VB_MemberFlags = "40"
	Sub RemoveSmartTags()
	Attribute RemoveSmartTags.VB_MemberFlags = "40"
	Sub SetDefaultTableStyle(ByRef Style As Variant, ByVal SetInTemplate As Boolean)
	Sub DeleteAllComments()
	Sub AcceptAllRevisionsShown()
	Sub RejectAllRevisionsShown()
	Sub DeleteAllCommentsShown()
	Sub ResetFormFields()
	Sub SaveAs(Optional ByRef FileName As Variant, Optional ByRef FileFormat As Variant, Optional ByRef LockComments As Variant, Optional ByRef Password As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef WritePassword As Variant, Optional ByRef ReadOnlyRecommended As Variant, Optional ByRef EmbedTrueTypeFonts As Variant, Optional ByRef SaveNativePictureFormat As Variant, Optional ByRef SaveFormsData As Variant, Optional ByRef SaveAsAOCELetter As Variant, Optional ByRef Encoding As Variant, Optional ByRef InsertLineBreaks As Variant, Optional ByRef AllowSubstitutions As Variant, Optional ByRef LineEnding As Variant, Optional ByRef AddBiDiMarks As Variant)
	Attribute SaveAs.VB_MemberFlags = "40"
	Property Get EmbedLinguisticData() As Boolean
	Property Let EmbedLinguisticData(ByVal RHS As Boolean)
	Property Get FormattingShowFont() As Boolean
	Property Let FormattingShowFont(ByVal RHS As Boolean)
	Property Get FormattingShowClear() As Boolean
	Property Let FormattingShowClear(ByVal RHS As Boolean)
	Property Get FormattingShowParagraph() As Boolean
	Property Let FormattingShowParagraph(ByVal RHS As Boolean)
	Property Get FormattingShowNumbering() As Boolean
	Property Let FormattingShowNumbering(ByVal RHS As Boolean)
	Property Get FormattingShowFilter() As WdShowFilter
	Property Let FormattingShowFilter(ByVal RHS As WdShowFilter)
	Sub CheckNewSmartTags()
	Attribute CheckNewSmartTags.VB_MemberFlags = "40"
	Property Get Permission() As Office.Permission
	Property Get XMLNodes() As XMLNodes
	Attribute XMLNodes.VB_MemberFlags = "40"
	Property Get XMLSchemaReferences() As XMLSchemaReferences
	Property Get SmartDocument() As Office.SmartDocument
	Property Get SharedWorkspace() As Office.SharedWorkspace
	Attribute SharedWorkspace.VB_MemberFlags = "40"
	Property Get Sync() As Office.Sync
	Property Get EnforceStyle() As Boolean
	Property Let EnforceStyle(ByVal RHS As Boolean)
	Property Get AutoFormatOverride() As Boolean
	Property Let AutoFormatOverride(ByVal RHS As Boolean)
	Property Get XMLSaveDataOnly() As Boolean
	Property Let XMLSaveDataOnly(ByVal RHS As Boolean)
	Attribute XMLSaveDataOnly.VB_MemberFlags = "40"
	Property Get XMLHideNamespaces() As Boolean
	Property Let XMLHideNamespaces(ByVal RHS As Boolean)
	Attribute XMLHideNamespaces.VB_MemberFlags = "40"
	Property Get XMLShowAdvancedErrors() As Boolean
	Property Let XMLShowAdvancedErrors(ByVal RHS As Boolean)
	Property Get XMLUseXSLTWhenSaving() As Boolean
	Property Let XMLUseXSLTWhenSaving(ByVal RHS As Boolean)
	Property Get XMLSaveThroughXSLT() As String
	Property Let XMLSaveThroughXSLT(ByVal RHS As String)
	Property Get DocumentLibraryVersions() As Office.DocumentLibraryVersions
	Property Get ReadingModeLayoutFrozen() As Boolean
	Property Let ReadingModeLayoutFrozen(ByVal RHS As Boolean)
	Property Get RemoveDateAndTime() As Boolean
	Property Let RemoveDateAndTime(ByVal RHS As Boolean)
	Sub SendFaxOverInternet(Optional ByRef Recipients As Variant, Optional ByRef Subject As Variant, Optional ByRef ShowMessage As Variant)
	Sub TransformDocument(ByVal Path As String, Optional ByVal DataOnly As Boolean)
	Sub Protect(ByVal Type As WdProtectionType, Optional ByRef NoReset As Variant, Optional ByRef Password As Variant, Optional ByRef UseIRM As Variant, Optional ByRef EnforceStyleLock As Variant)
	Sub SelectAllEditableRanges(Optional ByRef EditorID As Variant)
	Sub DeleteAllEditableRanges(Optional ByRef EditorID As Variant)
	Sub DeleteAllInkAnnotations()
	Sub AddDocumentWorkspaceHeader(ByVal RichFormat As Boolean, ByVal Url As String, ByVal Title As String, ByVal Description As String, ByVal ID As String)
	Attribute AddDocumentWorkspaceHeader.VB_MemberFlags = "40"
	Sub RemoveDocumentWorkspaceHeader(ByVal ID As String)
	Attribute RemoveDocumentWorkspaceHeader.VB_MemberFlags = "40"
	Sub Compare(ByVal Name As String, Optional ByRef AuthorName As Variant, Optional ByRef CompareTarget As Variant, Optional ByRef DetectFormatChanges As Variant, Optional ByRef IgnoreAllComparisonWarnings As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef RemovePersonalInformation As Variant, Optional ByRef RemoveDateAndTime As Variant)
	Sub RemoveLockedStyles()
	Property Get ChildNodeSuggestions() As XMLChildNodeSuggestions
	Attribute ChildNodeSuggestions.VB_MemberFlags = "40"
	Function SelectSingleNode(ByVal XPath As String, Optional ByVal PrefixMapping As String, Optional ByVal FastSearchSkippingTextNodes As Boolean) As XMLNode
	Function SelectNodes(ByVal XPath As String, Optional ByVal PrefixMapping As String, Optional ByVal FastSearchSkippingTextNodes As Boolean) As XMLNodes
	Property Get XMLSchemaViolations() As XMLNodes
	Attribute XMLSchemaViolations.VB_MemberFlags = "40"
	Property Get ReadingLayoutSizeX() As Long
	Property Let ReadingLayoutSizeX(ByVal RHS As Long)
	Property Get ReadingLayoutSizeY() As Long
	Property Let ReadingLayoutSizeY(ByVal RHS As Long)
	Property Get StyleSortMethod() As WdStyleSort
	Property Let StyleSortMethod(ByVal RHS As WdStyleSort)
	Property Get ContentTypeProperties() As Office.MetaProperties
	Property Get TrackMoves() As Boolean
	Property Let TrackMoves(ByVal RHS As Boolean)
	Property Get TrackFormatting() As Boolean
	Property Let TrackFormatting(ByVal RHS As Boolean)
	Property Get Dummy1() As Any
	Attribute Dummy1.VB_MemberFlags = "40"
	Property Get OMaths() As OMaths
	Sub RemoveDocumentInformation(ByVal RemoveDocInfoType As WdRemoveDocInfoType)
	Sub CheckInWithVersion(Optional ByVal SaveChanges As Boolean, Optional ByRef Comments As Variant, Optional ByVal MakePublic As Boolean, Optional ByRef VersionType As Variant)
	Sub Dummy2()
	Attribute Dummy2.VB_MemberFlags = "40"
	Property Get Dummy3() As Any
	Attribute Dummy3.VB_MemberFlags = "40"
	Property Get ServerPolicy() As Office.ServerPolicy
	Property Get ContentControls() As ContentControls
	Property Get DocumentInspectors() As Office.DocumentInspectors
	Sub LockServerFile()
	Function GetWorkflowTasks() As Office.WorkflowTasks
	Function GetWorkflowTemplates() As Office.WorkflowTemplates
	Sub Dummy4()
	Attribute Dummy4.VB_MemberFlags = "40"
	Sub AddMeetingWorkspaceHeader(ByVal SkipIfAbsent As Boolean, ByVal Url As String, ByVal Title As String, ByVal Description As String, ByVal ID As String)
	Attribute AddMeetingWorkspaceHeader.VB_MemberFlags = "40"
	Property Get Bibliography() As Bibliography
	Property Get LockTheme() As Boolean
	Property Let LockTheme(ByVal RHS As Boolean)
	Property Get LockQuickStyleSet() As Boolean
	Property Let LockQuickStyleSet(ByVal RHS As Boolean)
	Property Get OriginalDocumentTitle() As String
	Property Get RevisedDocumentTitle() As String
	Property Get CustomXMLParts() As Office.CustomXMLParts
	Property Get FormattingShowNextLevel() As Boolean
	Property Let FormattingShowNextLevel(ByVal RHS As Boolean)
	Property Get FormattingShowUserStyleName() As Boolean
	Property Let FormattingShowUserStyleName(ByVal RHS As Boolean)
	Sub SaveAsQuickStyleSet(ByVal FileName As String)
	Sub ApplyQuickStyleSet(ByVal Name As String)
	Attribute ApplyQuickStyleSet.VB_MemberFlags = "40"
	Property Get Research() As Research
	Property Get Final() As Boolean
	Property Let Final(ByVal RHS As Boolean)
	Property Get OMathBreakBin() As WdOMathBreakBin
	Property Let OMathBreakBin(ByVal RHS As WdOMathBreakBin)
	Property Get OMathBreakSub() As WdOMathBreakSub
	Property Let OMathBreakSub(ByVal RHS As WdOMathBreakSub)
	Property Get OMathJc() As WdOMathJc
	Property Let OMathJc(ByVal RHS As WdOMathJc)
	Property Get OMathLeftMargin() As Single
	Property Let OMathLeftMargin(ByVal RHS As Single)
	Property Get OMathRightMargin() As Single
	Property Let OMathRightMargin(ByVal RHS As Single)
	Property Get OMathWrap() As Single
	Property Let OMathWrap(ByVal RHS As Single)
	Property Get OMathIntSubSupLim() As Boolean
	Property Let OMathIntSubSupLim(ByVal RHS As Boolean)
	Property Get OMathNarySupSubLim() As Boolean
	Property Let OMathNarySupSubLim(ByVal RHS As Boolean)
	Property Get OMathSmallFrac() As Boolean
	Property Let OMathSmallFrac(ByVal RHS As Boolean)
	Property Get WordOpenXML() As String
	Property Get DocumentTheme() As Office.OfficeTheme
	Sub ApplyDocumentTheme(ByVal FileName As String)
	Property Get HasVBProject() As Boolean
	Function SelectLinkedControls(ByVal Node As Office.CustomXMLNode) As ContentControls
	Function SelectUnlinkedControls(Optional ByVal Stream As Office.CustomXMLPart) As ContentControls
	Function SelectContentControlsByTitle(ByVal Title As String) As ContentControls
	Sub ExportAsFixedFormat(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal Range As WdExportRange, Optional ByVal From As Long, Optional ByVal To As Long, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
	Sub FreezeLayout()
	Sub UnfreezeLayout()
	Attribute UnfreezeLayout.VB_MemberFlags = "40"
	Property Get OMathFontName() As String
	Property Let OMathFontName(ByVal RHS As String)
	Sub DowngradeDocument()
	Property Get EncryptionProvider() As String
	Property Let EncryptionProvider(ByVal RHS As String)
	Property Get UseMathDefaults() As Boolean
	Property Let UseMathDefaults(ByVal RHS As Boolean)
	Property Get CurrentRsid() As Long
	Sub Convert()
	Function SelectContentControlsByTag(ByVal Tag As String) As ContentControls
	Sub ConvertAutoHyphens()
	Property Get DocID() As Long
	Attribute DocID.VB_MemberFlags = "40"
	Sub ApplyQuickStyleSet2(ByRef Style As Variant)
	Property Get CompatibilityMode() As Long
	Sub SaveAs2(Optional ByRef FileName As Variant, Optional ByRef FileFormat As Variant, Optional ByRef LockComments As Variant, Optional ByRef Password As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef WritePassword As Variant, Optional ByRef ReadOnlyRecommended As Variant, Optional ByRef EmbedTrueTypeFonts As Variant, Optional ByRef SaveNativePictureFormat As Variant, Optional ByRef SaveFormsData As Variant, Optional ByRef SaveAsAOCELetter As Variant, Optional ByRef Encoding As Variant, Optional ByRef InsertLineBreaks As Variant, Optional ByRef AllowSubstitutions As Variant, Optional ByRef LineEnding As Variant, Optional ByRef AddBiDiMarks As Variant, Optional ByRef CompatibilityMode As Variant)
	Property Get CoAuthoring() As CoAuthoring
	Sub SetCompatibilityMode(ByVal Mode As Long)
	Property Get Broadcast() As Broadcast
	Function ReturnToLastReadPosition() As Long
	Property Get ChartDataPointTrack() As Boolean
	Property Let ChartDataPointTrack(ByVal RHS As Boolean)
	Property Get IsInAutosave() As Boolean
	Sub SaveCopyAs(Optional ByRef FileName As Variant, Optional ByRef FileFormat As Variant, Optional ByRef LockComments As Variant, Optional ByRef Password As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef WritePassword As Variant, Optional ByRef ReadOnlyRecommended As Variant, Optional ByRef EmbedTrueTypeFonts As Variant, Optional ByRef SaveNativePictureFormat As Variant, Optional ByRef SaveFormsData As Variant, Optional ByRef SaveAsAOCELetter As Variant, Optional ByRef Encoding As Variant, Optional ByRef InsertLineBreaks As Variant, Optional ByRef AllowSubstitutions As Variant, Optional ByRef LineEnding As Variant, Optional ByRef AddBiDiMarks As Variant, Optional ByRef CompatibilityMode As Variant)
	Attribute SaveCopyAs.VB_MemberFlags = "40"
	Sub InsertAppForOfficeTest(ByVal ID As String, ByVal Type As Long, ByVal Version As String, ByVal StoreType As Long, ByVal StoreId As String, ByVal AssetId As String, ByVal AssetStoreId As String, ByVal Width As Long, ByVal Height As Long)
	Attribute InsertAppForOfficeTest.VB_MemberFlags = "40"
	Property Get WorkIdentity() As String
	Property Let WorkIdentity(ByVal RHS As String)
	Property Get AutoSaveOn() As Boolean
	Property Let AutoSaveOn(ByVal RHS As Boolean)
	Sub ExportAsFixedFormat2(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal Range As WdExportRange, Optional ByVal From As Long, Optional ByVal To As Long, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal OptimizeForImageQuality As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
	Property Get SensitivityLabel() As Office.ISensitivityLabel
	Property Get TrackJustMyRevisions() As Boolean
	Property Let TrackJustMyRevisions(ByVal RHS As Boolean)
	Sub ExportAsFixedFormat3(ByVal OutputFileName As String, ByVal ExportFormat As WdExportFormat, Optional ByVal OpenAfterExport As Boolean, Optional ByVal OptimizeFor As WdExportOptimizeFor, Optional ByVal Range As WdExportRange, Optional ByVal From As Long, Optional ByVal To As Long, Optional ByVal Item As WdExportItem, Optional ByVal IncludeDocProps As Boolean, Optional ByVal KeepIRM As Boolean, Optional ByVal CreateBookmarks As WdExportCreateBookmarks, Optional ByVal DocStructureTags As Boolean, Optional ByVal BitmapMissingFonts As Boolean, Optional ByVal UseISO19005_1 As Boolean, Optional ByVal OptimizeForImageQuality As Boolean, Optional ByVal ImproveExportTagging As Boolean, Optional ByRef FixedFormatExtClassPtr As Variant)
End Class

Class Font
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Duplicate() As Font
	Property Get Bold() As Long
	Property Let Bold(ByVal RHS As Long)
	Property Get Italic() As Long
	Property Let Italic(ByVal RHS As Long)
	Property Get Hidden() As Long
	Property Let Hidden(ByVal RHS As Long)
	Property Get SmallCaps() As Long
	Property Let SmallCaps(ByVal RHS As Long)
	Property Get AllCaps() As Long
	Property Let AllCaps(ByVal RHS As Long)
	Property Get StrikeThrough() As Long
	Property Let StrikeThrough(ByVal RHS As Long)
	Property Get DoubleStrikeThrough() As Long
	Property Let DoubleStrikeThrough(ByVal RHS As Long)
	Property Get ColorIndex() As WdColorIndex
	Property Let ColorIndex(ByVal RHS As WdColorIndex)
	Property Get Subscript() As Long
	Property Let Subscript(ByVal RHS As Long)
	Property Get Superscript() As Long
	Property Let Superscript(ByVal RHS As Long)
	Property Get Underline() As WdUnderline
	Property Let Underline(ByVal RHS As WdUnderline)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Position() As Long
	Property Let Position(ByVal RHS As Long)
	Property Get Spacing() As Single
	Property Let Spacing(ByVal RHS As Single)
	Property Get Scaling() As Long
	Property Let Scaling(ByVal RHS As Long)
	Property Get Shadow() As Long
	Property Let Shadow(ByVal RHS As Long)
	Property Get Outline() As Long
	Property Let Outline(ByVal RHS As Long)
	Property Get Emboss() As Long
	Property Let Emboss(ByVal RHS As Long)
	Property Get Kerning() As Single
	Property Let Kerning(ByVal RHS As Single)
	Property Get Engrave() As Long
	Property Let Engrave(ByVal RHS As Long)
	Property Get Animation() As WdAnimation
	Property Let Animation(ByVal RHS As WdAnimation)
	Attribute Animation.VB_MemberFlags = "40"
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Property Get EmphasisMark() As WdEmphasisMark
	Property Let EmphasisMark(ByVal RHS As WdEmphasisMark)
	Property Get DisableCharacterSpaceGrid() As Boolean
	Property Let DisableCharacterSpaceGrid(ByVal RHS As Boolean)
	Property Get NameFarEast() As String
	Property Let NameFarEast(ByVal RHS As String)
	Property Get NameAscii() As String
	Property Let NameAscii(ByVal RHS As String)
	Property Get NameOther() As String
	Property Let NameOther(ByVal RHS As String)
	Sub Grow()
	Sub Shrink()
	Sub Reset()
	Sub SetAsTemplateDefault()
	Property Get Color() As WdColor
	Property Let Color(ByVal RHS As WdColor)
	Attribute Color.VB_MemberFlags = "40"
	Property Get BoldBi() As Long
	Property Let BoldBi(ByVal RHS As Long)
	Property Get ItalicBi() As Long
	Property Let ItalicBi(ByVal RHS As Long)
	Property Get SizeBi() As Single
	Property Let SizeBi(ByVal RHS As Single)
	Property Get NameBi() As String
	Property Let NameBi(ByVal RHS As String)
	Property Get ColorIndexBi() As WdColorIndex
	Property Let ColorIndexBi(ByVal RHS As WdColorIndex)
	Property Get DiacriticColor() As WdColor
	Property Let DiacriticColor(ByVal RHS As WdColor)
	Property Get UnderlineColor() As WdColor
	Property Let UnderlineColor(ByVal RHS As WdColor)
	Property Get Glow() As GlowFormat
	Property Let Glow(ByVal RHS As GlowFormat)
	Property Get Reflection() As ReflectionFormat
	Property Let Reflection(ByVal RHS As ReflectionFormat)
	Property Get TextShadow() As ShadowFormat
	Property Let TextShadow(ByVal RHS As ShadowFormat)
	Property Get Fill() As FillFormat
	Property Let Fill(ByVal RHS As FillFormat)
	Property Get Line() As LineFormat
	Property Let Line(ByVal RHS As LineFormat)
	Property Get ThreeD() As ThreeDFormat
	Property Let ThreeD(ByVal RHS As ThreeDFormat)
	Property Get TextColor() As ColorFormat
	Property Get Ligatures() As WdLigatures
	Property Let Ligatures(ByVal RHS As WdLigatures)
	Property Get NumberForm() As WdNumberForm
	Property Let NumberForm(ByVal RHS As WdNumberForm)
	Property Get NumberSpacing() As WdNumberSpacing
	Property Let NumberSpacing(ByVal RHS As WdNumberSpacing)
	Property Get ContextualAlternates() As Long
	Property Let ContextualAlternates(ByVal RHS As Long)
	Property Get StylisticSet() As WdStylisticSet
	Property Let StylisticSet(ByVal RHS As WdStylisticSet)
End Class

Class ParagraphFormat
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Duplicate() As ParagraphFormat
	Property Get Style() As Variant
	Property Let Style(ByRef RHS As Variant)
	Property Get Alignment() As WdParagraphAlignment
	Property Let Alignment(ByVal RHS As WdParagraphAlignment)
	Property Get KeepTogether() As Long
	Property Let KeepTogether(ByVal RHS As Long)
	Property Get KeepWithNext() As Long
	Property Let KeepWithNext(ByVal RHS As Long)
	Property Get PageBreakBefore() As Long
	Property Let PageBreakBefore(ByVal RHS As Long)
	Property Get NoLineNumber() As Long
	Property Let NoLineNumber(ByVal RHS As Long)
	Property Get RightIndent() As Single
	Property Let RightIndent(ByVal RHS As Single)
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get FirstLineIndent() As Single
	Property Let FirstLineIndent(ByVal RHS As Single)
	Property Get LineSpacing() As Single
	Property Let LineSpacing(ByVal RHS As Single)
	Property Get LineSpacingRule() As WdLineSpacing
	Property Let LineSpacingRule(ByVal RHS As WdLineSpacing)
	Property Get SpaceBefore() As Single
	Property Let SpaceBefore(ByVal RHS As Single)
	Property Get SpaceAfter() As Single
	Property Let SpaceAfter(ByVal RHS As Single)
	Property Get Hyphenation() As Long
	Property Let Hyphenation(ByVal RHS As Long)
	Property Get WidowControl() As Long
	Property Let WidowControl(ByVal RHS As Long)
	Property Get FarEastLineBreakControl() As Long
	Property Let FarEastLineBreakControl(ByVal RHS As Long)
	Property Get WordWrap() As Long
	Property Let WordWrap(ByVal RHS As Long)
	Property Get HangingPunctuation() As Long
	Property Let HangingPunctuation(ByVal RHS As Long)
	Property Get HalfWidthPunctuationOnTopOfLine() As Long
	Property Let HalfWidthPunctuationOnTopOfLine(ByVal RHS As Long)
	Property Get AddSpaceBetweenFarEastAndAlpha() As Long
	Property Let AddSpaceBetweenFarEastAndAlpha(ByVal RHS As Long)
	Property Get AddSpaceBetweenFarEastAndDigit() As Long
	Property Let AddSpaceBetweenFarEastAndDigit(ByVal RHS As Long)
	Property Get BaseLineAlignment() As WdBaselineAlignment
	Property Let BaseLineAlignment(ByVal RHS As WdBaselineAlignment)
	Property Get AutoAdjustRightIndent() As Long
	Property Let AutoAdjustRightIndent(ByVal RHS As Long)
	Property Get DisableLineHeightGrid() As Long
	Property Let DisableLineHeightGrid(ByVal RHS As Long)
	Property Get TabStops() As TabStops
	Property Let TabStops(ByVal RHS As TabStops)
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get Shading() As Shading
	Property Get OutlineLevel() As WdOutlineLevel
	Property Let OutlineLevel(ByVal RHS As WdOutlineLevel)
	Sub CloseUp()
	Sub OpenUp()
	Sub OpenOrCloseUp()
	Sub TabHangingIndent(ByVal Count As Integer)
	Sub TabIndent(ByVal Count As Integer)
	Sub Reset()
	Sub Space1()
	Sub Space15()
	Sub Space2()
	Sub IndentCharWidth(ByVal Count As Integer)
	Sub IndentFirstLineCharWidth(ByVal Count As Integer)
	Property Get CharacterUnitRightIndent() As Single
	Property Let CharacterUnitRightIndent(ByVal RHS As Single)
	Property Get CharacterUnitLeftIndent() As Single
	Property Let CharacterUnitLeftIndent(ByVal RHS As Single)
	Property Get CharacterUnitFirstLineIndent() As Single
	Property Let CharacterUnitFirstLineIndent(ByVal RHS As Single)
	Property Get LineUnitBefore() As Single
	Property Let LineUnitBefore(ByVal RHS As Single)
	Property Get LineUnitAfter() As Single
	Property Let LineUnitAfter(ByVal RHS As Single)
	Property Get ReadingOrder() As WdReadingOrder
	Property Let ReadingOrder(ByVal RHS As WdReadingOrder)
	Property Get SpaceBeforeAuto() As Long
	Property Let SpaceBeforeAuto(ByVal RHS As Long)
	Property Get SpaceAfterAuto() As Long
	Property Let SpaceAfterAuto(ByVal RHS As Long)
	Property Get MirrorIndents() As Long
	Property Let MirrorIndents(ByVal RHS As Long)
	Property Get TextboxTightWrap() As WdTextboxTightWrap
	Property Let TextboxTightWrap(ByVal RHS As WdTextboxTightWrap)
	Property Get CollapsedByDefault() As Long
	Property Let CollapsedByDefault(ByVal RHS As Long)
End Class

Class OCXEvents
	Sub GotFocus()
	Sub LostFocus()
End Class

Class OLEControl
	Attribute VB_Creatable = True
	Event GotFocus()
	Event LostFocus()
	Property Get Left() As Single
	Property Let Left(ByVal RHS As Single)
	Property Get Top() As Single
	Property Let Top(ByVal RHS As Single)
	Property Get Height() As Single
	Property Let Height(ByVal RHS As Single)
	Property Get Width() As Single
	Property Let Width(ByVal RHS As Single)
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Automation() As Object
	Sub Select()
	Sub Copy()
	Sub Cut()
	Sub Delete()
	Sub Activate()
	Property Get AltHTML() As String
	Property Let AltHTML(ByVal RHS As String)
	Attribute AltHTML.VB_MemberFlags = "40"
End Class

Class LetterContent
	Attribute VB_Creatable = True
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Duplicate() As LetterContent
	Property Get DateFormat() As String
	Property Let DateFormat(ByVal RHS As String)
	Property Get IncludeHeaderFooter() As Boolean
	Property Let IncludeHeaderFooter(ByVal RHS As Boolean)
	Property Get PageDesign() As String
	Property Let PageDesign(ByVal RHS As String)
	Property Get LetterStyle() As WdLetterStyle
	Property Let LetterStyle(ByVal RHS As WdLetterStyle)
	Property Get Letterhead() As Boolean
	Property Let Letterhead(ByVal RHS As Boolean)
	Property Get LetterheadLocation() As WdLetterheadLocation
	Property Let LetterheadLocation(ByVal RHS As WdLetterheadLocation)
	Property Get LetterheadSize() As Single
	Property Let LetterheadSize(ByVal RHS As Single)
	Property Get RecipientName() As String
	Property Let RecipientName(ByVal RHS As String)
	Property Get RecipientAddress() As String
	Property Let RecipientAddress(ByVal RHS As String)
	Property Get Salutation() As String
	Property Let Salutation(ByVal RHS As String)
	Property Get SalutationType() As WdSalutationType
	Property Let SalutationType(ByVal RHS As WdSalutationType)
	Property Get RecipientReference() As String
	Property Let RecipientReference(ByVal RHS As String)
	Property Get MailingInstructions() As String
	Property Let MailingInstructions(ByVal RHS As String)
	Property Get AttentionLine() As String
	Property Let AttentionLine(ByVal RHS As String)
	Property Get Subject() As String
	Property Let Subject(ByVal RHS As String)
	Property Get EnclosureNumber() As Long
	Property Let EnclosureNumber(ByVal RHS As Long)
	Property Get CCList() As String
	Property Let CCList(ByVal RHS As String)
	Property Get ReturnAddress() As String
	Property Let ReturnAddress(ByVal RHS As String)
	Property Get SenderName() As String
	Property Let SenderName(ByVal RHS As String)
	Property Get Closing() As String
	Property Let Closing(ByVal RHS As String)
	Property Get SenderCompany() As String
	Property Let SenderCompany(ByVal RHS As String)
	Property Get SenderJobTitle() As String
	Property Let SenderJobTitle(ByVal RHS As String)
	Property Get SenderInitials() As String
	Property Let SenderInitials(ByVal RHS As String)
	Property Get InfoBlock() As Boolean
	Property Let InfoBlock(ByVal RHS As Boolean)
	Property Get RecipientCode() As String
	Property Let RecipientCode(ByVal RHS As String)
	Property Get RecipientGender() As WdSalutationGender
	Property Let RecipientGender(ByVal RHS As WdSalutationGender)
	Property Get ReturnAddressShortForm() As String
	Property Let ReturnAddressShortForm(ByVal RHS As String)
	Property Get SenderCity() As String
	Property Let SenderCity(ByVal RHS As String)
	Property Get SenderCode() As String
	Property Let SenderCode(ByVal RHS As String)
	Property Get SenderGender() As WdSalutationGender
	Property Let SenderGender(ByVal RHS As WdSalutationGender)
	Property Get SenderReference() As String
	Property Let SenderReference(ByVal RHS As String)
End Class

Class IApplicationEvents
End Class

Class IApplicationEvents2
End Class

Class ApplicationEvents2
	Sub Startup()
	Attribute Startup.VB_MemberFlags = "41"
	Sub Quit()
	Sub DocumentChange()
	Sub DocumentOpen(ByVal Doc As Document)
	Sub DocumentBeforeClose(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub DocumentBeforePrint(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub DocumentBeforeSave(ByVal Doc As Document, ByRef SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Sub NewDocument(ByVal Doc As Document)
	Sub WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
	Sub WindowDeactivate(ByVal Doc As Document, ByVal Wn As Window)
	Sub WindowSelectionChange(ByVal Sel As Selection)
	Sub WindowBeforeRightClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Sub WindowBeforeDoubleClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
End Class

Enum WdBrowserLevel
	wdBrowserLevelV4 = 0
	wdBrowserLevelMicrosoftInternetExplorer5 = 1
	wdBrowserLevelMicrosoftInternetExplorer6 = 2
End Enum

Enum WdEnclosureType
	wdEnclosureCircle = 0
	wdEnclosureSquare = 1
	wdEnclosureTriangle = 2
	wdEnclosureDiamond = 3
End Enum

Enum WdEncloseStyle
	wdEncloseStyleNone = 0
	wdEncloseStyleSmall = 1
	wdEncloseStyleLarge = 2
End Enum

Enum WdHighAnsiText
	wdHighAnsiIsFarEast = 0
	wdHighAnsiIsHighAnsi = 1
	wdAutoDetectHighAnsiFarEast = 2
End Enum

Enum WdLayoutMode
	wdLayoutModeDefault = 0
	wdLayoutModeGrid = 1
	wdLayoutModeLineGrid = 2
	wdLayoutModeGenko = 3
End Enum

Enum WdDocumentMedium
	wdEmailMessage = 0
	wdDocument = 1
	wdWebPage = 2
End Enum

Enum WdMailerPriority
	wdPriorityNormal = 1
	wdPriorityLow = 2
	wdPriorityHigh = 3
End Enum

Enum WdDocumentViewDirection
	wdDocumentViewRtl = 0
	wdDocumentViewLtr = 1
End Enum

Enum WdArabicNumeral
	wdNumeralArabic = 0
	wdNumeralHindi = 1
	wdNumeralContext = 2
	wdNumeralSystem = 3
End Enum

Enum WdMonthNames
	wdMonthNamesArabic = 0
	wdMonthNamesEnglish = 1
	wdMonthNamesFrench = 2
End Enum

Enum WdCursorMovement
	wdCursorMovementLogical = 0
	wdCursorMovementVisual = 1
End Enum

Enum WdVisualSelection
	wdVisualSelectionBlock = 0
	wdVisualSelectionContinuous = 1
End Enum

Enum WdTableDirection
	wdTableDirectionRtl = 0
	wdTableDirectionLtr = 1
End Enum

Enum WdFlowDirection
	wdFlowLtr = 0
	wdFlowRtl = 1
End Enum

Enum WdDiacriticColor
	wdDiacriticColorBidi = 0
	wdDiacriticColorLatin = 1
End Enum

Enum WdGutterStyle
	wdGutterPosLeft = 0
	wdGutterPosTop = 1
	wdGutterPosRight = 2
End Enum

Enum WdGutterStyleOld
	wdGutterStyleLatin = -10
	wdGutterStyleBidi = 2
End Enum

Enum WdSectionDirection
	wdSectionDirectionRtl = 0
	wdSectionDirectionLtr = 1
End Enum

Enum WdDateLanguage
	wdDateLanguageBidi = 10
	wdDateLanguageLatin = 1033
End Enum

Enum WdCalendarTypeBi
	wdCalendarTypeBidi = 99
	wdCalendarTypeGregorian = 100
End Enum

Enum WdCalendarType
	wdCalendarWestern = 0
	wdCalendarArabic = 1
	wdCalendarHebrew = 2
	wdCalendarTaiwan = 3
	wdCalendarJapan = 4
	wdCalendarThai = 5
	wdCalendarKorean = 6
	wdCalendarSakaEra = 7
	wdCalendarTranslitEnglish = 8
	wdCalendarTranslitFrench = 9
	wdCalendarUmalqura = 13
End Enum

Enum WdReadingOrder
	wdReadingOrderRtl = 0
	wdReadingOrderLtr = 1
End Enum

Enum WdHebSpellStart
	wdFullScript = 0
	wdPartialScript = 1
	wdMixedScript = 2
	wdMixedAuthorizedScript = 3
End Enum

Enum WdAraSpeller
	wdNone = 0
	wdInitialAlef = 1
	wdFinalYaa = 2
	wdBoth = 3
End Enum

Enum WdColor
	wdColorAutomatic = -16777216
	wdColorBlack = 0
	wdColorBlue = 16711680
	wdColorTurquoise = 16776960
	wdColorBrightGreen = 65280
	wdColorPink = 16711935
	wdColorRed = 255
	wdColorYellow = 65535
	wdColorWhite = 16777215
	wdColorDarkBlue = 8388608
	wdColorTeal = 8421376
	wdColorGreen = 32768
	wdColorViolet = 8388736
	wdColorDarkRed = 128
	wdColorDarkYellow = 32896
	wdColorBrown = 13209
	wdColorOliveGreen = 13107
	wdColorDarkGreen = 13056
	wdColorDarkTeal = 6697728
	wdColorIndigo = 10040115
	wdColorOrange = 26367
	wdColorBlueGray = 10053222
	wdColorLightOrange = 39423
	wdColorLime = 52377
	wdColorSeaGreen = 6723891
	wdColorAqua = 13421619
	wdColorLightBlue = 16737843
	wdColorGold = 52479
	wdColorSkyBlue = 16763904
	wdColorPlum = 6697881
	wdColorRose = 13408767
	wdColorTan = 10079487
	wdColorLightYellow = 10092543
	wdColorLightGreen = 13434828
	wdColorLightTurquoise = 16777164
	wdColorPaleBlue = 16764057
	wdColorLavender = 16751052
	wdColorGray05 = 15987699
	wdColorGray10 = 15132390
	wdColorGray125 = 14737632
	wdColorGray15 = 14277081
	wdColorGray20 = 13421772
	wdColorGray25 = 12632256
	wdColorGray30 = 11776947
	wdColorGray35 = 10921638
	wdColorGray375 = 10526880
	wdColorGray40 = 10066329
	wdColorGray45 = 9211020
	wdColorGray50 = 8421504
	wdColorGray55 = 7566195
	wdColorGray60 = 6710886
	wdColorGray625 = 6316128
	wdColorGray65 = 5855577
	wdColorGray70 = 5000268
	wdColorGray75 = 4210752
	wdColorGray80 = 3355443
	wdColorGray85 = 2500134
	wdColorGray875 = 2105376
	wdColorGray90 = 1644825
	wdColorGray95 = 789516
End Enum

Enum WdShapePosition
	wdShapeTop = -999999
	wdShapeLeft = -999998
	wdShapeBottom = -999997
	wdShapeRight = -999996
	wdShapeCenter = -999995
	wdShapeInside = -999994
	wdShapeOutside = -999993
End Enum

Enum WdTablePosition
	wdTableTop = -999999
	wdTableLeft = -999998
	wdTableBottom = -999997
	wdTableRight = -999996
	wdTableCenter = -999995
	wdTableInside = -999994
	wdTableOutside = -999993
End Enum

Enum WdDefaultListBehavior
	wdWord8ListBehavior = 0
	wdWord9ListBehavior = 1
	wdWord10ListBehavior = 2
End Enum

Enum WdDefaultTableBehavior
	wdWord8TableBehavior = 0
	wdWord9TableBehavior = 1
End Enum

Enum WdAutoFitBehavior
	wdAutoFitFixed = 0
	wdAutoFitContent = 1
	wdAutoFitWindow = 2
End Enum

Enum WdPreferredWidthType
	wdPreferredWidthAuto = 1
	wdPreferredWidthPercent = 2
	wdPreferredWidthPoints = 3
End Enum

Enum WdFarEastLineBreakLanguageID
	wdLineBreakJapanese = 1041
	wdLineBreakKorean = 1042
	wdLineBreakSimplifiedChinese = 2052
	wdLineBreakTraditionalChinese = 1028
End Enum

Enum WdViewTypeOld
	wdPageView = 3
	wdOnlineView = 6
End Enum

Enum WdFramesetType
	wdFramesetTypeFrameset = 0
	wdFramesetTypeFrame = 1
End Enum

Enum WdFramesetSizeType
	wdFramesetSizeTypePercent = 0
	wdFramesetSizeTypeFixed = 1
	wdFramesetSizeTypeRelative = 2
End Enum

Enum WdFramesetNewFrameLocation
	wdFramesetNewFrameAbove = 0
	wdFramesetNewFrameBelow = 1
	wdFramesetNewFrameRight = 2
	wdFramesetNewFrameLeft = 3
End Enum

Enum WdScrollbarType
	wdScrollbarTypeAuto = 0
	wdScrollbarTypeYes = 1
	wdScrollbarTypeNo = 2
End Enum

Enum WdTwoLinesInOneType
	wdTwoLinesInOneNone = 0
	wdTwoLinesInOneNoBrackets = 1
	wdTwoLinesInOneParentheses = 2
	wdTwoLinesInOneSquareBrackets = 3
	wdTwoLinesInOneAngleBrackets = 4
	wdTwoLinesInOneCurlyBrackets = 5
End Enum

Enum WdHorizontalInVerticalType
	wdHorizontalInVerticalNone = 0
	wdHorizontalInVerticalFitInLine = 1
	wdHorizontalInVerticalResizeLine = 2
End Enum

Enum WdHorizontalLineAlignment
	wdHorizontalLineAlignLeft = 0
	wdHorizontalLineAlignCenter = 1
	wdHorizontalLineAlignRight = 2
End Enum

Enum WdHorizontalLineWidthType
	wdHorizontalLinePercentWidth = -1
	wdHorizontalLineFixedWidth = -2
End Enum

Enum WdPhoneticGuideAlignmentType
	wdPhoneticGuideAlignmentCenter = 0
	wdPhoneticGuideAlignmentZeroOneZero = 1
	wdPhoneticGuideAlignmentOneTwoOne = 2
	wdPhoneticGuideAlignmentLeft = 3
	wdPhoneticGuideAlignmentRight = 4
	wdPhoneticGuideAlignmentRightVertical = 5
End Enum

Enum WdNewDocumentType
	wdNewBlankDocument = 0
	wdNewWebPage = 1
	wdNewEmailMessage = 2
	wdNewFrameset = 3
	wdNewXMLDocument = 4
End Enum

Enum WdKana
	wdKanaKatakana = 8
	wdKanaHiragana = 9
End Enum

Enum WdCharacterWidth
	wdWidthHalfWidth = 6
	wdWidthFullWidth = 7
End Enum

Enum WdNumberStyleWordBasicBiDi
	wdListNumberStyleBidi1 = 49
	wdListNumberStyleBidi2 = 50
	wdCaptionNumberStyleBidiLetter1 = 49
	wdCaptionNumberStyleBidiLetter2 = 50
	wdNoteNumberStyleBidiLetter1 = 49
	wdNoteNumberStyleBidiLetter2 = 50
	wdPageNumberStyleBidiLetter1 = 49
	wdPageNumberStyleBidiLetter2 = 50
End Enum

Enum WdTCSCConverterDirection
	wdTCSCConverterDirectionSCTC = 0
	wdTCSCConverterDirectionTCSC = 1
	wdTCSCConverterDirectionAuto = 2
End Enum

Class EmailAuthor
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Style() As Style
End Class

Class EmailOptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get UseThemeStyle() As Boolean
	Property Let UseThemeStyle(ByVal RHS As Boolean)
	Property Get MarkCommentsWith() As String
	Property Let MarkCommentsWith(ByVal RHS As String)
	Property Get MarkComments() As Boolean
	Property Let MarkComments(ByVal RHS As Boolean)
	Property Get EmailSignature() As EmailSignature
	Property Get ComposeStyle() As Style
	Property Get ReplyStyle() As Style
	Property Get ThemeName() As String
	Property Let ThemeName(ByVal RHS As String)
	Property Get Dummy1() As Boolean
	Attribute Dummy1.VB_MemberFlags = "40"
	Property Get Dummy2() As Boolean
	Attribute Dummy2.VB_MemberFlags = "40"
	Sub Dummy3()
	Attribute Dummy3.VB_MemberFlags = "40"
	Property Get NewColorOnReply() As Boolean
	Property Let NewColorOnReply(ByVal RHS As Boolean)
	Property Get PlainTextStyle() As Style
	Property Get UseThemeStyleOnReply() As Boolean
	Property Let UseThemeStyleOnReply(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyHeadings() As Boolean
	Property Let AutoFormatAsYouTypeApplyHeadings(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyBorders() As Boolean
	Property Let AutoFormatAsYouTypeApplyBorders(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyBulletedLists() As Boolean
	Property Let AutoFormatAsYouTypeApplyBulletedLists(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyNumberedLists() As Boolean
	Property Let AutoFormatAsYouTypeApplyNumberedLists(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceQuotes() As Boolean
	Property Let AutoFormatAsYouTypeReplaceQuotes(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceSymbols() As Boolean
	Property Let AutoFormatAsYouTypeReplaceSymbols(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceOrdinals() As Boolean
	Property Let AutoFormatAsYouTypeReplaceOrdinals(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceFractions() As Boolean
	Property Let AutoFormatAsYouTypeReplaceFractions(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplacePlainTextEmphasis() As Boolean
	Property Let AutoFormatAsYouTypeReplacePlainTextEmphasis(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeFormatListItemBeginning() As Boolean
	Property Let AutoFormatAsYouTypeFormatListItemBeginning(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeDefineStyles() As Boolean
	Property Let AutoFormatAsYouTypeDefineStyles(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceHyperlinks() As Boolean
	Property Let AutoFormatAsYouTypeReplaceHyperlinks(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyTables() As Boolean
	Property Let AutoFormatAsYouTypeApplyTables(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyFirstIndents() As Boolean
	Property Let AutoFormatAsYouTypeApplyFirstIndents(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyDates() As Boolean
	Property Let AutoFormatAsYouTypeApplyDates(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeApplyClosings() As Boolean
	Property Let AutoFormatAsYouTypeApplyClosings(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeMatchParentheses() As Boolean
	Property Let AutoFormatAsYouTypeMatchParentheses(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeReplaceFarEastDashes() As Boolean
	Property Let AutoFormatAsYouTypeReplaceFarEastDashes(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeDeleteAutoSpaces() As Boolean
	Property Let AutoFormatAsYouTypeDeleteAutoSpaces(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeInsertClosings() As Boolean
	Property Let AutoFormatAsYouTypeInsertClosings(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeAutoLetterWizard() As Boolean
	Property Let AutoFormatAsYouTypeAutoLetterWizard(ByVal RHS As Boolean)
	Property Get AutoFormatAsYouTypeInsertOvers() As Boolean
	Property Let AutoFormatAsYouTypeInsertOvers(ByVal RHS As Boolean)
	Property Get RelyOnCSS() As Boolean
	Property Let RelyOnCSS(ByVal RHS As Boolean)
	Property Get HTMLFidelity() As WdEmailHTMLFidelity
	Property Let HTMLFidelity(ByVal RHS As WdEmailHTMLFidelity)
	Property Get EmbedSmartTag() As Boolean
	Property Let EmbedSmartTag(ByVal RHS As Boolean)
	Attribute EmbedSmartTag.VB_MemberFlags = "40"
	Property Get TabIndentKey() As Boolean
	Property Let TabIndentKey(ByVal RHS As Boolean)
End Class

Class EmailSignature
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get NewMessageSignature() As String
	Property Let NewMessageSignature(ByVal RHS As String)
	Property Get ReplyMessageSignature() As String
	Property Let ReplyMessageSignature(ByVal RHS As String)
	Property Get EmailSignatureEntries() As EmailSignatureEntries
End Class

Class Email
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get CurrentEmailAuthor() As EmailAuthor
End Class

Class HorizontalLineFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get PercentWidth() As Single
	Property Let PercentWidth(ByVal RHS As Single)
	Property Get NoShade() As Boolean
	Property Let NoShade(ByVal RHS As Boolean)
	Property Get Alignment() As WdHorizontalLineAlignment
	Property Let Alignment(ByVal RHS As WdHorizontalLineAlignment)
	Property Get WidthType() As WdHorizontalLineWidthType
	Property Let WidthType(ByVal RHS As WdHorizontalLineWidthType)
End Class

Class Frameset
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get ParentFrameset() As Frameset
	Property Get Type() As WdFramesetType
	Attribute Type.VB_UserMemId = 0
	Property Get WidthType() As WdFramesetSizeType
	Property Let WidthType(ByVal RHS As WdFramesetSizeType)
	Property Get HeightType() As WdFramesetSizeType
	Property Let HeightType(ByVal RHS As WdFramesetSizeType)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get ChildFramesetCount() As Long
	Property Get ChildFramesetItem(ByVal Index As Long) As Frameset
	Property Get FramesetBorderWidth() As Single
	Property Let FramesetBorderWidth(ByVal RHS As Single)
	Property Get FramesetBorderColor() As WdColor
	Property Let FramesetBorderColor(ByVal RHS As WdColor)
	Property Get FrameScrollbarType() As WdScrollbarType
	Property Let FrameScrollbarType(ByVal RHS As WdScrollbarType)
	Property Get FrameResizable() As Boolean
	Property Let FrameResizable(ByVal RHS As Boolean)
	Property Get FrameName() As String
	Property Let FrameName(ByVal RHS As String)
	Property Get FrameDisplayBorders() As Boolean
	Property Let FrameDisplayBorders(ByVal RHS As Boolean)
	Property Get FrameDefaultURL() As String
	Property Let FrameDefaultURL(ByVal RHS As String)
	Property Get FrameLinkToFile() As Boolean
	Property Let FrameLinkToFile(ByVal RHS As Boolean)
	Function AddNewFrame(ByVal Where As WdFramesetNewFrameLocation) As Frameset
	Sub Delete()
End Class

Class DefaultWebOptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get OptimizeForBrowser() As Boolean
	Property Let OptimizeForBrowser(ByVal RHS As Boolean)
	Property Get BrowserLevel() As WdBrowserLevel
	Property Let BrowserLevel(ByVal RHS As WdBrowserLevel)
	Property Get RelyOnCSS() As Boolean
	Property Let RelyOnCSS(ByVal RHS As Boolean)
	Property Get OrganizeInFolder() As Boolean
	Property Let OrganizeInFolder(ByVal RHS As Boolean)
	Property Get UpdateLinksOnSave() As Boolean
	Property Let UpdateLinksOnSave(ByVal RHS As Boolean)
	Property Get UseLongFileNames() As Boolean
	Property Let UseLongFileNames(ByVal RHS As Boolean)
	Property Get CheckIfOfficeIsHTMLEditor() As Boolean
	Property Let CheckIfOfficeIsHTMLEditor(ByVal RHS As Boolean)
	Property Get CheckIfWordIsDefaultHTMLEditor() As Boolean
	Property Let CheckIfWordIsDefaultHTMLEditor(ByVal RHS As Boolean)
	Property Get RelyOnVML() As Boolean
	Property Let RelyOnVML(ByVal RHS As Boolean)
	Property Get AllowPNG() As Boolean
	Property Let AllowPNG(ByVal RHS As Boolean)
	Property Get ScreenSize() As Office.MsoScreenSize
	Property Let ScreenSize(ByVal RHS As Office.MsoScreenSize)
	Property Get PixelsPerInch() As Long
	Property Let PixelsPerInch(ByVal RHS As Long)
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
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get OptimizeForBrowser() As Boolean
	Property Let OptimizeForBrowser(ByVal RHS As Boolean)
	Property Get BrowserLevel() As WdBrowserLevel
	Property Let BrowserLevel(ByVal RHS As WdBrowserLevel)
	Property Get RelyOnCSS() As Boolean
	Property Let RelyOnCSS(ByVal RHS As Boolean)
	Property Get OrganizeInFolder() As Boolean
	Property Let OrganizeInFolder(ByVal RHS As Boolean)
	Property Get UseLongFileNames() As Boolean
	Property Let UseLongFileNames(ByVal RHS As Boolean)
	Property Get RelyOnVML() As Boolean
	Property Let RelyOnVML(ByVal RHS As Boolean)
	Property Get AllowPNG() As Boolean
	Property Let AllowPNG(ByVal RHS As Boolean)
	Property Get ScreenSize() As Office.MsoScreenSize
	Property Let ScreenSize(ByVal RHS As Office.MsoScreenSize)
	Property Get PixelsPerInch() As Long
	Property Let PixelsPerInch(ByVal RHS As Long)
	Property Get Encoding() As Office.MsoEncoding
	Property Let Encoding(ByVal RHS As Office.MsoEncoding)
	Property Get FolderSuffix() As String
	Sub UseDefaultFolderSuffix()
	Property Get TargetBrowser() As Office.MsoTargetBrowser
	Property Let TargetBrowser(ByVal RHS As Office.MsoTargetBrowser)
End Class

Class OtherCorrectionsExceptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As OtherCorrectionsException
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String) As OtherCorrectionsException
End Class

Class OtherCorrectionsException
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Sub Delete()
End Class

Class EmailSignatureEntries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As EmailSignatureEntry
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Range As Range) As EmailSignatureEntry
End Class

Class EmailSignatureEntry
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Sub Delete()
End Class

Class HTMLDivision
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Borders() As Borders
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get RightIndent() As Single
	Property Let RightIndent(ByVal RHS As Single)
	Property Get SpaceBefore() As Single
	Property Let SpaceBefore(ByVal RHS As Single)
	Property Get SpaceAfter() As Single
	Property Let SpaceAfter(ByVal RHS As Single)
	Property Get HTMLDivisions() As HTMLDivisions
	Function HTMLDivisionParent(Optional ByRef LevelsUp As Variant) As HTMLDivision
	Sub Delete()
End Class

Class HTMLDivisions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get NestingLevel() As Long
	Function Add(Optional ByRef Range As Variant) As HTMLDivision
	Function Item(ByVal Index As Long) As HTMLDivision
	Attribute Item.VB_UserMemId = 0
End Class

Class DiagramNode
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Children() As DiagramNodeChildren
	Property Get Shape() As Shape
	Property Get Root() As DiagramNode
	Property Get Diagram() As Diagram
	Property Get Layout() As Office.MsoOrgChartLayoutType
	Property Let Layout(ByVal RHS As Office.MsoOrgChartLayoutType)
	Property Get TextShape() As Shape
	Function AddNode(Optional ByVal Pos As Office.MsoRelativeNodePosition, Optional ByVal NodeType As Office.MsoDiagramNodeType) As DiagramNode
	Sub Delete()
	Sub MoveNode(ByRef TargetNode As DiagramNode, ByVal Pos As Office.MsoRelativeNodePosition)
	Sub ReplaceNode(ByRef TargetNode As DiagramNode)
	Sub SwapNode(ByRef TargetNode As DiagramNode, Optional ByVal Pos As Office.MsoRelativeNodePosition)
	Function CloneNode(ByVal copyChildren As Boolean, Optional ByRef TargetNode As DiagramNode, Optional ByVal Pos As Office.MsoRelativeNodePosition) As DiagramNode
	Sub TransferChildren(ByRef ReceivingNode As DiagramNode)
	Function NextNode() As DiagramNode
	Function PrevNode() As DiagramNode
End Class

Class DiagramNodeChildren
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get FirstChild() As DiagramNode
	Property Get LastChild() As DiagramNode
	Function Item(ByRef Index As Variant) As DiagramNode
	Attribute Item.VB_UserMemId = 0
	Function AddNode(Optional ByRef Index As Variant, Optional ByVal NodeType As Office.MsoDiagramNodeType) As DiagramNode
	Sub SelectAll()
End Class

Class DiagramNodes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get [_NewEnum]() As Any
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As DiagramNode
	Attribute Item.VB_UserMemId = 0
	Sub SelectAll()
End Class

Class Diagram
	Attribute Lib_Closed = True
	Property Get Application() As Application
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

Class CustomProperty
	Attribute Lib_Closed = True
	Property Get Name() As String
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Attribute Value.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Delete()
End Class

Class CustomProperties
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As CustomProperty
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Value As String) As CustomProperty
End Class

Class SmartTag
	Attribute Lib_Closed = True
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Attribute Name.VB_MemberFlags = "40"
	Property Get XML() As String
	Attribute XML.VB_MemberFlags = "40"
	Property Get Range() As Range
	Attribute Range.VB_MemberFlags = "40"
	Property Get DownloadURL() As String
	Attribute DownloadURL.VB_MemberFlags = "40"
	Property Get Properties() As CustomProperties
	Attribute Properties.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Sub Select()
	Attribute Select.VB_MemberFlags = "40"
	Sub Delete()
	Attribute Delete.VB_MemberFlags = "40"
	Property Get SmartTagActions() As SmartTagActions
	Attribute SmartTagActions.VB_MemberFlags = "40"
	Property Get XMLNode() As XMLNode
	Attribute XMLNode.VB_MemberFlags = "40"
End Class

Class SmartTags
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "40"
	Property Get Count() As Long
	Attribute Count.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Function Item(ByRef Index As Variant) As SmartTag
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
	Function Add(ByVal Name As String, Optional ByRef Range As Variant, Optional ByRef Properties As Variant) As SmartTag
	Attribute Add.VB_MemberFlags = "40"
	Function SmartTagsByType(ByVal Name As String) As SmartTags
	Attribute SmartTagsByType.VB_MemberFlags = "40"
End Class

Class StyleSheet
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get FullName() As String
	Property Get Index() As Long
	Property Get Name() As String
	Property Get Path() As String
	Property Get Type() As WdStyleSheetLinkType
	Property Let Type(ByVal RHS As WdStyleSheetLinkType)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Sub Move(ByVal Precedence As WdStyleSheetPrecedence)
	Sub Delete()
End Class

Class StyleSheets
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As StyleSheet
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal FileName As String, ByVal LinkType As WdStyleSheetLinkType, ByVal Title As String, ByVal Precedence As WdStyleSheetPrecedence) As StyleSheet
End Class

Class MappedDataField
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get DataFieldName() As String
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get Value() As String
	Property Get DataFieldIndex() As Long
	Property Let DataFieldIndex(ByVal RHS As Long)
End Class

Class MappedDataFields
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As WdMappedDataFields) As MappedDataField
	Attribute Item.VB_UserMemId = 0
End Class

Class CanvasShapes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByRef Index As Variant) As Shape
	Attribute Item.VB_UserMemId = 0
	Function AddCallout(ByVal Type As Office.MsoCalloutType, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddConnector(ByVal Type As Office.MsoConnectorType, ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddCurve(ByRef SafeArrayOfPoints As Variant) As Shape
	Function AddLabel(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddLine(ByVal BeginX As Single, ByVal BeginY As Single, ByVal EndX As Single, ByVal EndY As Single) As Shape
	Function AddPicture(ByVal FileName As String, Optional ByRef LinkToFile As Variant, Optional ByRef SaveWithDocument As Variant, Optional ByRef Left As Variant, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant) As Shape
	Function AddPolyline(ByRef SafeArrayOfPoints As Variant) As Shape
	Function AddShape(ByVal Type As Long, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function AddTextEffect(ByVal PresetTextEffect As Office.MsoPresetTextEffect, ByVal Text As String, ByVal FontName As String, ByVal FontSize As Single, ByVal FontBold As Office.MsoTriState, ByVal FontItalic As Office.MsoTriState, ByVal Left As Single, ByVal Top As Single) As Shape
	Function AddTextbox(ByVal Orientation As Office.MsoTextOrientation, ByVal Left As Single, ByVal Top As Single, ByVal Width As Single, ByVal Height As Single) As Shape
	Function BuildFreeform(ByVal EditingType As Office.MsoEditingType, ByVal X1 As Single, ByVal Y1 As Single) As FreeformBuilder
	Function Range(ByRef Index As Variant) As ShapeRange
	Sub SelectAll()
End Class

Class TableStyle
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AllowPageBreaks() As Boolean
	Property Let AllowPageBreaks(ByVal RHS As Boolean)
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get BottomPadding() As Single
	Property Let BottomPadding(ByVal RHS As Single)
	Property Get LeftPadding() As Single
	Property Let LeftPadding(ByVal RHS As Single)
	Property Get TopPadding() As Single
	Property Let TopPadding(ByVal RHS As Single)
	Property Get RightPadding() As Single
	Property Let RightPadding(ByVal RHS As Single)
	Property Get Alignment() As WdRowAlignment
	Property Let Alignment(ByVal RHS As WdRowAlignment)
	Property Get Spacing() As Single
	Property Let Spacing(ByVal RHS As Single)
	Function Condition(ByVal ConditionCode As WdConditionCode) As ConditionalStyle
	Property Get TableDirection() As WdTableDirection
	Property Let TableDirection(ByVal RHS As WdTableDirection)
	Property Get AllowBreakAcrossPage() As Long
	Property Let AllowBreakAcrossPage(ByVal RHS As Long)
	Property Get LeftIndent() As Single
	Property Let LeftIndent(ByVal RHS As Single)
	Property Get Shading() As Shading
	Property Get RowStripe() As Long
	Property Let RowStripe(ByVal RHS As Long)
	Property Get ColumnStripe() As Long
	Property Let ColumnStripe(ByVal RHS As Long)
End Class

Class ConditionalStyle
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Shading() As Shading
	Property Get Borders() As Borders
	Property Let Borders(ByVal RHS As Borders)
	Property Get BottomPadding() As Single
	Property Let BottomPadding(ByVal RHS As Single)
	Property Get TopPadding() As Single
	Property Let TopPadding(ByVal RHS As Single)
	Property Get LeftPadding() As Single
	Property Let LeftPadding(ByVal RHS As Single)
	Property Get RightPadding() As Single
	Property Let RightPadding(ByVal RHS As Single)
	Property Get ParagraphFormat() As ParagraphFormat
	Property Let ParagraphFormat(ByVal RHS As ParagraphFormat)
	Property Get Font() As Font
	Property Let Font(ByVal RHS As Font)
End Class

Class FootnoteOptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Location() As WdFootnoteLocation
	Property Let Location(ByVal RHS As WdFootnoteLocation)
	Property Get NumberStyle() As WdNoteNumberStyle
	Property Let NumberStyle(ByVal RHS As WdNoteNumberStyle)
	Property Get StartingNumber() As Long
	Property Let StartingNumber(ByVal RHS As Long)
	Property Get NumberingRule() As WdNumberingRule
	Property Let NumberingRule(ByVal RHS As WdNumberingRule)
	Property Get LayoutColumns() As Long
	Property Let LayoutColumns(ByVal RHS As Long)
End Class

Class EndnoteOptions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Location() As WdEndnoteLocation
	Property Let Location(ByVal RHS As WdEndnoteLocation)
	Property Get NumberStyle() As WdNoteNumberStyle
	Property Let NumberStyle(ByVal RHS As WdNoteNumberStyle)
	Property Get StartingNumber() As Long
	Property Let StartingNumber(ByVal RHS As Long)
	Property Get NumberingRule() As WdNumberingRule
	Property Let NumberingRule(ByVal RHS As WdNumberingRule)
End Class

Class Reviewers
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As Reviewer
	Attribute Item.VB_UserMemId = 0
End Class

Class Reviewer
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Attribute Visible.VB_UserMemId = 0
End Class

Class TaskPane
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
End Class

Class TaskPanes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As WdTaskPanes) As TaskPane
	Attribute Item.VB_UserMemId = 0
End Class

Class IApplicationEvents3
End Class

Class ApplicationEvents3
	Sub Startup()
	Attribute Startup.VB_MemberFlags = "41"
	Sub Quit()
	Sub DocumentChange()
	Sub DocumentOpen(ByVal Doc As Document)
	Sub DocumentBeforeClose(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub DocumentBeforePrint(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub DocumentBeforeSave(ByVal Doc As Document, ByRef SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Sub NewDocument(ByVal Doc As Document)
	Sub WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
	Sub WindowDeactivate(ByVal Doc As Document, ByVal Wn As Window)
	Sub WindowSelectionChange(ByVal Sel As Selection)
	Sub WindowBeforeRightClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Sub WindowBeforeDoubleClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Sub EPostagePropertyDialog(ByVal Doc As Document)
	Sub EPostageInsert(ByVal Doc As Document)
	Sub MailMergeAfterMerge(ByVal Doc As Document, ByVal DocResult As Document)
	Sub MailMergeAfterRecordMerge(ByVal Doc As Document)
	Sub MailMergeBeforeMerge(ByVal Doc As Document, ByVal StartRecord As Long, ByVal EndRecord As Long, ByRef Cancel As Boolean)
	Sub MailMergeBeforeRecordMerge(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub MailMergeDataSourceLoad(ByVal Doc As Document)
	Sub MailMergeDataSourceValidate(ByVal Doc As Document, ByRef Handled As Boolean)
	Sub MailMergeWizardSendToCustom(ByVal Doc As Document)
	Sub MailMergeWizardStateChange(ByVal Doc As Document, ByRef FromState As Long, ByRef ToState As Long, ByRef Handled As Boolean)
	Sub WindowSize(ByVal Doc As Document, ByVal Wn As Window)
End Class

Enum WdDisableFeaturesIntroducedAfter
	wd70 = 0
	wd70FE = 1
	wd80 = 2
End Enum

Enum WdWrapTypeMerged
	wdWrapMergeInline = 0
	wdWrapMergeSquare = 1
	wdWrapMergeTight = 2
	wdWrapMergeBehind = 3
	wdWrapMergeFront = 4
	wdWrapMergeThrough = 5
	wdWrapMergeTopBottom = 6
End Enum

Enum WdRecoveryType
	wdPasteDefault = 0
	wdSingleCellText = 5
	wdSingleCellTable = 6
	wdListContinueNumbering = 7
	wdListRestartNumbering = 8
	wdTableInsertAsRows = 11
	wdTableAppendTable = 10
	wdTableOriginalFormatting = 12
	wdChartPicture = 13
	wdChart = 14
	wdChartLinked = 15
	wdFormatOriginalFormatting = 16
	wdFormatSurroundingFormattingWithEmphasis = 20
	wdFormatPlainText = 22
	wdTableOverwriteCells = 23
	wdListCombineWithExistingList = 24
	wdListDontMerge = 25
	wdUseDestinationStylesRecovery = 19
End Enum

Enum WdLineEndingType
	wdCRLF = 0
	wdCROnly = 1
	wdLFOnly = 2
	wdLFCR = 3
	wdLSPS = 4
End Enum

Enum WdStyleSheetLinkType
	wdStyleSheetLinkTypeLinked = 0
	wdStyleSheetLinkTypeImported = 1
End Enum

Enum WdStyleSheetPrecedence
	wdStyleSheetPrecedenceHigher = -1
	wdStyleSheetPrecedenceLower = -2
	wdStyleSheetPrecedenceHighest = 1
	wdStyleSheetPrecedenceLowest = 0
End Enum

Enum WdEmailHTMLFidelity
	wdEmailHTMLFidelityLow = 1
	wdEmailHTMLFidelityMedium = 2
	wdEmailHTMLFidelityHigh = 3
End Enum

Enum WdMailMergeMailFormat
	wdMailFormatPlainText = 0
	wdMailFormatHTML = 1
End Enum

Enum WdMappedDataFields
	wdUniqueIdentifier = 1
	wdCourtesyTitle = 2
	wdFirstName = 3
	wdMiddleName = 4
	wdLastName = 5
	wdSuffix = 6
	wdNickname = 7
	wdJobTitle = 8
	wdCompany = 9
	wdAddress1 = 10
	wdAddress2 = 11
	wdCity = 12
	wdState = 13
	wdPostalCode = 14
	wdCountryRegion = 15
	wdBusinessPhone = 16
	wdBusinessFax = 17
	wdHomePhone = 18
	wdHomeFax = 19
	wdEmailAddress = 20
	wdWebPageURL = 21
	wdSpouseCourtesyTitle = 22
	wdSpouseFirstName = 23
	wdSpouseMiddleName = 24
	wdSpouseLastName = 25
	wdSpouseNickname = 26
	wdRubyFirstName = 27
	wdRubyLastName = 28
	wdAddress3 = 29
	wdDepartment = 30
End Enum

Enum WdConditionCode
	wdFirstRow = 0
	wdLastRow = 1
	wdOddRowBanding = 2
	wdEvenRowBanding = 3
	wdFirstColumn = 4
	wdLastColumn = 5
	wdOddColumnBanding = 6
	wdEvenColumnBanding = 7
	wdNECell = 8
	wdNWCell = 9
	wdSECell = 10
	wdSWCell = 11
End Enum

Enum WdCompareTarget
	wdCompareTargetSelected = 0
	wdCompareTargetCurrent = 1
	wdCompareTargetNew = 2
End Enum

Enum WdMergeTarget
	wdMergeTargetSelected = 0
	wdMergeTargetCurrent = 1
	wdMergeTargetNew = 2
End Enum

Enum WdUseFormattingFrom
	wdFormattingFromCurrent = 0
	wdFormattingFromSelected = 1
	wdFormattingFromPrompt = 2
End Enum

Enum WdRevisionsView
	wdRevisionsViewFinal = 0
	wdRevisionsViewOriginal = 1
End Enum

Enum WdRevisionsMode
	wdBalloonRevisions = 0
	wdInLineRevisions = 1
	wdMixedRevisions = 2
End Enum

Enum WdRevisionsBalloonWidthType
	wdBalloonWidthPercent = 0
	wdBalloonWidthPoints = 1
End Enum

Enum WdRevisionsBalloonPrintOrientation
	wdBalloonPrintOrientationAuto = 0
	wdBalloonPrintOrientationPreserve = 1
	wdBalloonPrintOrientationForceLandscape = 2
End Enum

Enum WdRevisionsBalloonMargin
	wdLeftMargin = 0
	wdRightMargin = 1
End Enum

Enum WdTaskPanes
	wdTaskPaneFormatting = 0
	wdTaskPaneRevealFormatting = 1
	wdTaskPaneMailMerge = 2
	wdTaskPaneTranslate = 3
	wdTaskPaneSearch = 4
	wdTaskPaneXMLStructure = 5
	wdTaskPaneDocumentProtection = 6
	wdTaskPaneDocumentActions = 7
	wdTaskPaneSharedWorkspace = 8
	wdTaskPaneHelp = 9
	wdTaskPaneResearch = 10
	wdTaskPaneFaxService = 11
	wdTaskPaneXMLDocument = 12
	wdTaskPaneDocumentUpdates = 13
	wdTaskPaneSignature = 14
	wdTaskPaneStyleInspector = 15
	wdTaskPaneDocumentManagement = 16
	wdTaskPaneApplyStyles = 17
	wdTaskPaneNav = 18
	wdTaskPaneSelection = 19
	wdTaskPaneProofing = 20
	wdTaskPaneXMLMapping = 21
	wdTaskPaneRevPaneFlex = 22
	wdTaskPaneThesaurus = 23
End Enum

Enum WdShowFilter
	wdShowFilterStylesAvailable = 0
	wdShowFilterStylesInUse = 1
	wdShowFilterStylesAll = 2
	wdShowFilterFormattingInUse = 3
	wdShowFilterFormattingAvailable = 4
	wdShowFilterFormattingRecommended = 5
End Enum

Enum WdMergeSubType
	wdMergeSubTypeOther = 0
	wdMergeSubTypeAccess = 1
	wdMergeSubTypeOAL = 2
	wdMergeSubTypeOLEDBWord = 3
	wdMergeSubTypeWorks = 4
	wdMergeSubTypeOLEDBText = 5
	wdMergeSubTypeOutlook = 6
	wdMergeSubTypeWord = 7
	wdMergeSubTypeWord2000 = 8
End Enum

Enum WdDocumentDirection
	wdLeftToRight = 0
	wdRightToLeft = 1
End Enum

Enum WdLanguageID2000
	wdChineseHongKong = 3076
	wdChineseMacao = 5124
	wdEnglishTrinidad = 11273
End Enum

Class SmartTagAction
	Attribute Lib_Closed = True
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Attribute Name.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Sub Execute()
	Attribute Execute.VB_MemberFlags = "40"
	Property Get Type() As WdSmartTagControlType
	Attribute Type.VB_MemberFlags = "40"
	Property Get PresentInPane() As Boolean
	Attribute PresentInPane.VB_MemberFlags = "40"
	Property Get ExpandHelp() As Boolean
	Property Let ExpandHelp(ByVal RHS As Boolean)
	Attribute ExpandHelp.VB_MemberFlags = "40"
	Property Get CheckboxState() As Boolean
	Property Let CheckboxState(ByVal RHS As Boolean)
	Attribute CheckboxState.VB_MemberFlags = "40"
	Property Get TextboxText() As String
	Property Let TextboxText(ByVal RHS As String)
	Attribute TextboxText.VB_MemberFlags = "40"
	Property Get ListSelection() As Long
	Property Let ListSelection(ByVal RHS As Long)
	Attribute ListSelection.VB_MemberFlags = "40"
	Property Get RadioGroupSelection() As Long
	Property Let RadioGroupSelection(ByVal RHS As Long)
	Attribute RadioGroupSelection.VB_MemberFlags = "40"
	Property Get ExpandDocumentFragment() As Boolean
	Property Let ExpandDocumentFragment(ByVal RHS As Boolean)
	Attribute ExpandDocumentFragment.VB_MemberFlags = "40"
	Property Get ActiveXControl() As Object
	Attribute ActiveXControl.VB_MemberFlags = "40"
End Class

Class SmartTagActions
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Attribute Count.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Function Item(ByRef Index As Variant) As SmartTagAction
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
	Sub ReloadActions()
	Attribute ReloadActions.VB_MemberFlags = "40"
End Class

Class SmartTagRecognizer
	Attribute Lib_Closed = True
	Property Get FullName() As String
	Attribute FullName.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get Enabled() As Boolean
	Property Let Enabled(ByVal RHS As Boolean)
	Attribute Enabled.VB_MemberFlags = "40"
	Property Get ProgID() As String
	Attribute ProgID.VB_UserMemId = 0
	Attribute ProgID.VB_MemberFlags = "40"
	Property Get Caption() As String
	Attribute Caption.VB_MemberFlags = "40"
End Class

Class SmartTagRecognizers
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "40"
	Property Get Count() As Long
	Attribute Count.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Function Item(ByRef Index As Variant) As SmartTagRecognizer
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
	Sub ReloadRecognizers()
	Attribute ReloadRecognizers.VB_MemberFlags = "40"
End Class

Class SmartTagType
	Attribute Lib_Closed = True
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Attribute Name.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get SmartTagActions() As SmartTagActions
	Attribute SmartTagActions.VB_MemberFlags = "40"
	Property Get SmartTagRecognizers() As SmartTagRecognizers
	Attribute SmartTagRecognizers.VB_MemberFlags = "40"
	Property Get FriendlyName() As String
	Attribute FriendlyName.VB_MemberFlags = "40"
End Class

Class SmartTagTypes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "40"
	Property Get Count() As Long
	Attribute Count.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Function Item(ByRef Index As Variant) As SmartTagType
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
	Sub ReloadAll()
	Attribute ReloadAll.VB_MemberFlags = "40"
End Class

Class Line
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get LineType() As WdLineType
	Property Get Left() As Long
	Property Get Top() As Long
	Property Get Width() As Long
	Property Get Height() As Long
	Property Get Range() As Range
	Property Get Rectangles() As Rectangles
End Class

Class Lines
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Line
	Attribute Item.VB_UserMemId = 0
End Class

Class Rectangle
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get RectangleType() As WdRectangleType
	Property Get Left() As Long
	Property Get Top() As Long
	Property Get Width() As Long
	Property Get Height() As Long
	Property Get Range() As Range
	Property Get Lines() As Lines
End Class

Class Rectangles
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Rectangle
	Attribute Item.VB_UserMemId = 0
End Class

Class Break
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get PageIndex() As Long
End Class

Class Breaks
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Break
	Attribute Item.VB_UserMemId = 0
End Class

Class Page
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Left() As Long
	Property Get Top() As Long
	Property Get Width() As Long
	Property Get Height() As Long
	Property Get Rectangles() As Rectangles
	Property Get Breaks() As Breaks
	Property Get EnhMetaFileBits() As Variant
	Sub SaveAsPNG(ByVal FileName As String)
	Attribute SaveAsPNG.VB_MemberFlags = "40"
End Class

Class Pages
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Page
	Attribute Item.VB_UserMemId = 0
End Class

Class XMLNode
	Attribute Lib_Closed = True
	Property Get BaseName() As String
	Attribute BaseName.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Property Get NamespaceURI() As String
	Property Get XML(Optional ByVal DataOnly As Boolean) As String
	Property Get NextSibling() As XMLNode
	Property Get PreviousSibling() As XMLNode
	Property Get ParentNode() As XMLNode
	Property Get FirstChild() As XMLNode
	Property Get LastChild() As XMLNode
	Property Get OwnerDocument() As Document
	Property Get NodeType() As WdXMLNodeType
	Property Get ChildNodes() As XMLNodes
	Property Get Attributes() As XMLNodes
	Property Get NodeValue() As String
	Property Let NodeValue(ByVal RHS As String)
	Property Get HasChildNodes() As Boolean
	Function SelectSingleNode(ByVal XPath As String, Optional ByVal PrefixMapping As String, Optional ByVal FastSearchSkippingTextNodes As Boolean) As XMLNode
	Function SelectNodes(ByVal XPath As String, Optional ByVal PrefixMapping As String, Optional ByVal FastSearchSkippingTextNodes As Boolean) As XMLNodes
	Property Get ChildNodeSuggestions() As XMLChildNodeSuggestions
	Attribute ChildNodeSuggestions.VB_MemberFlags = "40"
	Property Get Level() As WdXMLNodeLevel
	Property Get ValidationStatus() As WdXMLValidationStatus
	Property Get SmartTag() As SmartTag
	Attribute SmartTag.VB_MemberFlags = "40"
	Property Get ValidationErrorText(Optional ByVal Advanced As Boolean) As String
	Property Get PlaceholderText() As String
	Property Let PlaceholderText(ByVal RHS As String)
	Sub Delete()
	Sub Copy()
	Sub RemoveChild(ByVal ChildElement As XMLNode)
	Sub Cut()
	Sub Validate()
	Sub SetValidationError(ByVal Status As WdXMLValidationStatus, Optional ByRef ErrorText As Variant, Optional ByVal ClearedAutomatically As Boolean)
	Property Get WordOpenXML() As String
End Class

Class XMLNodes
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As XMLNode
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Namespace As String, Optional ByRef Range As Variant) As XMLNode
	Attribute Add.VB_MemberFlags = "40"
End Class

Class XMLSchemaReference
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get NamespaceURI() As String
	Property Get Location() As String
	Sub Delete()
	Sub Reload()
End Class

Class XMLSchemaReferences
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get AutomaticValidation() As Boolean
	Property Let AutomaticValidation(ByVal RHS As Boolean)
	Attribute AutomaticValidation.VB_MemberFlags = "40"
	Property Get AllowSaveAsXMLWithoutValidation() As Boolean
	Property Let AllowSaveAsXMLWithoutValidation(ByVal RHS As Boolean)
	Attribute AllowSaveAsXMLWithoutValidation.VB_MemberFlags = "40"
	Property Get HideValidationErrors() As Boolean
	Property Let HideValidationErrors(ByVal RHS As Boolean)
	Property Get IgnoreMixedContent() As Boolean
	Property Let IgnoreMixedContent(ByVal RHS As Boolean)
	Property Get ShowPlaceholderText() As Boolean
	Property Let ShowPlaceholderText(ByVal RHS As Boolean)
	Function Item(ByRef Index As Variant) As XMLSchemaReference
	Attribute Item.VB_UserMemId = 0
	Sub Validate()
	Function Add(Optional ByRef NamespaceURI As Variant, Optional ByRef Alias As Variant, Optional ByRef FileName As Variant, Optional ByVal InstallForAllUsers As Boolean) As XMLSchemaReference
End Class

Class XMLChildNodeSuggestion
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get BaseName() As String
	Attribute BaseName.VB_UserMemId = 0
	Attribute BaseName.VB_MemberFlags = "40"
	Property Get NamespaceURI() As String
	Attribute NamespaceURI.VB_MemberFlags = "40"
	Property Get XMLSchemaReference() As XMLSchemaReference
	Attribute XMLSchemaReference.VB_MemberFlags = "40"
	Function Insert(Optional ByRef Range As Variant) As XMLNode
	Attribute Insert.VB_MemberFlags = "40"
End Class

Class XMLChildNodeSuggestions
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Attribute [_NewEnum].VB_MemberFlags = "40"
	Property Get Count() As Long
	Attribute Count.VB_MemberFlags = "40"
	Property Get Application() As Application
	Attribute Application.VB_MemberFlags = "40"
	Property Get Creator() As Long
	Attribute Creator.VB_MemberFlags = "40"
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Function Item(ByRef Index As Variant) As XMLChildNodeSuggestion
	Attribute Item.VB_UserMemId = 0
	Attribute Item.VB_MemberFlags = "40"
End Class

Class XMLNamespace
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get URI() As String
	Property Get Location(Optional ByVal AllUsers As Boolean) As String
	Property Let Location(Optional ByVal AllUsers As Boolean, ByVal RHS As String)
	Property Get Alias(Optional ByVal AllUsers As Boolean) As String
	Property Let Alias(Optional ByVal AllUsers As Boolean, ByVal RHS As String)
	Property Get XSLTransforms() As XSLTransforms
	Property Get DefaultTransform(Optional ByVal AllUsers As Boolean) As XSLTransform
	Property Let DefaultTransform(Optional ByVal AllUsers As Boolean, ByVal RHS As XSLTransform)
	Sub AttachToDocument(ByRef Document As Variant)
	Sub Delete()
End Class

Class XMLNamespaces
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As XMLNamespace
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Path As String, Optional ByRef NamespaceURI As Variant, Optional ByRef Alias As Variant, Optional ByVal InstallForAllUsers As Boolean) As XMLNamespace
	Sub InstallManifest(ByVal Path As String, Optional ByVal InstallForAllUsers As Boolean)
End Class

Class XSLTransform
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Alias(Optional ByVal AllUsers As Boolean) As String
	Property Let Alias(Optional ByVal AllUsers As Boolean, ByVal RHS As String)
	Property Get Location(Optional ByVal AllUsers As Boolean) As String
	Property Let Location(Optional ByVal AllUsers As Boolean, ByVal RHS As String)
	Sub Delete()
	Property Get ID() As String
End Class

Class XSLTransforms
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByRef Index As Variant) As XSLTransform
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Location As String, Optional ByRef Alias As Variant, Optional ByVal InstallForAllUsers As Boolean) As XSLTransform
End Class

Class Editors
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As Editor
	Attribute Item.VB_UserMemId = 0
	Function Add(ByRef EditorID As Variant) As Editor
End Class

Class Editor
	Attribute Lib_Closed = True
	Property Get ID() As String
	Property Get Name() As String
	Property Get Range() As Range
	Property Get NextRange() As Range
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub Delete()
	Sub DeleteAll()
	Sub SelectAll()
End Class

Class IApplicationEvents4
End Class

Class ApplicationEvents4
	Attribute Lib_Closed = True
	Sub Startup()
	Attribute Startup.VB_MemberFlags = "41"
	Sub Quit()
	Sub DocumentChange()
	Sub DocumentOpen(ByVal Doc As Document)
	Sub DocumentBeforeClose(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub DocumentBeforePrint(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub DocumentBeforeSave(ByVal Doc As Document, ByRef SaveAsUI As Boolean, ByRef Cancel As Boolean)
	Sub NewDocument(ByVal Doc As Document)
	Sub WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
	Sub WindowDeactivate(ByVal Doc As Document, ByVal Wn As Window)
	Sub WindowSelectionChange(ByVal Sel As Selection)
	Sub WindowBeforeRightClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Sub WindowBeforeDoubleClick(ByVal Sel As Selection, ByRef Cancel As Boolean)
	Sub EPostagePropertyDialog(ByVal Doc As Document)
	Sub EPostageInsert(ByVal Doc As Document)
	Sub MailMergeAfterMerge(ByVal Doc As Document, ByVal DocResult As Document)
	Sub MailMergeAfterRecordMerge(ByVal Doc As Document)
	Sub MailMergeBeforeMerge(ByVal Doc As Document, ByVal StartRecord As Long, ByVal EndRecord As Long, ByRef Cancel As Boolean)
	Sub MailMergeBeforeRecordMerge(ByVal Doc As Document, ByRef Cancel As Boolean)
	Sub MailMergeDataSourceLoad(ByVal Doc As Document)
	Sub MailMergeDataSourceValidate(ByVal Doc As Document, ByRef Handled As Boolean)
	Sub MailMergeWizardSendToCustom(ByVal Doc As Document)
	Sub MailMergeWizardStateChange(ByVal Doc As Document, ByRef FromState As Long, ByRef ToState As Long, ByRef Handled As Boolean)
	Sub WindowSize(ByVal Doc As Document, ByVal Wn As Window)
	Sub XMLSelectionChange(ByVal Sel As Selection, ByVal OldXMLNode As XMLNode, ByVal NewXMLNode As XMLNode, ByRef Reason As Long)
	Sub XMLValidationError(ByVal XMLNode As XMLNode)
	Sub DocumentSync(ByVal Doc As Document, ByVal SyncEventType As Office.MsoSyncEventType)
	Sub EPostageInsertEx(ByVal Doc As Document, ByVal cpDeliveryAddrStart As Long, ByVal cpDeliveryAddrEnd As Long, ByVal cpReturnAddrStart As Long, ByVal cpReturnAddrEnd As Long, ByVal xaWidth As Long, ByVal yaHeight As Long, ByVal bstrPrinterName As String, ByVal bstrPaperFeed As String, ByVal fPrint As Boolean, ByRef fCancel As Boolean)
	Sub MailMergeDataSourceValidate2(ByVal Doc As Document, ByRef Handled As Boolean)
	Sub ProtectedViewWindowOpen(ByVal PvWindow As ProtectedViewWindow)
	Sub ProtectedViewWindowBeforeEdit(ByVal PvWindow As ProtectedViewWindow, ByRef Cancel As Boolean)
	Sub ProtectedViewWindowBeforeClose(ByVal PvWindow As ProtectedViewWindow, ByVal CloseReason As Long, ByRef Cancel As Boolean)
	Sub ProtectedViewWindowSize(ByVal PvWindow As ProtectedViewWindow)
	Sub ProtectedViewWindowActivate(ByVal PvWindow As ProtectedViewWindow)
	Sub ProtectedViewWindowDeactivate(ByVal PvWindow As ProtectedViewWindow)
End Class

Class DocumentEvents2
	Sub New()
	Sub Open()
	Sub Close()
	Sub Sync(ByVal SyncEventType As Office.MsoSyncEventType)
	Sub XMLAfterInsert(ByVal NewXMLNode As XMLNode, ByVal InUndoRedo As Boolean)
	Sub XMLBeforeDelete(ByVal DeletedRange As Range, ByVal OldXMLNode As XMLNode, ByVal InUndoRedo As Boolean)
	Sub ContentControlAfterAdd(ByVal NewContentControl As ContentControl, ByVal InUndoRedo As Boolean)
	Sub ContentControlBeforeDelete(ByVal OldContentControl As ContentControl, ByVal InUndoRedo As Boolean)
	Sub ContentControlOnExit(ByVal ContentControl As ContentControl, ByRef Cancel As Boolean)
	Sub ContentControlOnEnter(ByVal ContentControl As ContentControl)
	Sub ContentControlBeforeStoreUpdate(ByVal ContentControl As ContentControl, ByRef Content As String)
	Sub ContentControlBeforeContentUpdate(ByVal ContentControl As ContentControl, ByRef Content As String)
	Sub BuildingBlockInsert(ByVal Range As Range, ByVal Name As String, ByVal Category As String, ByVal BlockType As String, ByVal Template As String)
	Sub ContentControlNonContentChange(ByVal ContentControl As ContentControl)
End Class

Enum WdRectangleType
	wdTextRectangle = 0
	wdShapeRectangle = 1
	wdMarkupRectangle = 2
	wdMarkupRectangleButton = 3
	wdPageBorderRectangle = 4
	wdLineBetweenColumnRectangle = 5
	wdSelection = 6
	wdSystem = 7
	wdMarkupRectangleArea = 8
	wdReadingModeNavigation = 9
	wdMarkupRectangleMoveMatch = 10
	wdReadingModePanningArea = 11
	wdMailNavArea = 12
	wdDocumentControlRectangle = 13
End Enum

Enum WdLineType
	wdTextLine = 0
	wdTableRow = 1
End Enum

Enum WdXMLNodeType
	wdXMLNodeElement = 1
	wdXMLNodeAttribute = 2
End Enum

Enum WdXMLSelectionChangeReason
	wdXMLSelectionChangeReasonMove = 0
	wdXMLSelectionChangeReasonInsert = 1
	wdXMLSelectionChangeReasonDelete = 2
End Enum

Enum WdXMLNodeLevel
	wdXMLNodeLevelInline = 0
	wdXMLNodeLevelParagraph = 1
	wdXMLNodeLevelRow = 2
	wdXMLNodeLevelCell = 3
End Enum

Enum WdSmartTagControlType
	wdControlSmartTag = 1
	wdControlLink = 2
	wdControlHelp = 3
	wdControlHelpURL = 4
	wdControlSeparator = 5
	wdControlButton = 6
	wdControlLabel = 7
	wdControlImage = 8
	wdControlCheckbox = 9
	wdControlTextbox = 10
	wdControlListbox = 11
	wdControlCombo = 12
	wdControlActiveX = 13
	wdControlDocumentFragment = 14
	wdControlDocumentFragmentURL = 15
	wdControlRadioGroup = 16
End Enum

Enum WdEditorType
	wdEditorEveryone = -1
	wdEditorOwners = -4
	wdEditorEditors = -5
	wdEditorCurrent = -6
End Enum

Enum WdXMLValidationStatus
	wdXMLValidationStatusOK = 0
	wdXMLValidationStatusCustom = -1072898048
End Enum

Class Source
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Tag() As String
	Property Get Field(ByVal Name As String) As String
	Property Let Field(ByVal Name As String, ByVal RHS As String)
	Property Get XML() As String
	Property Get Cited() As Boolean
	Sub Delete()
End Class

Class Sources
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Item(ByVal Index As Long) As Source
	Attribute Item.VB_UserMemId = 0
	Sub Add(ByVal Data As String)
End Class

Class Bibliography
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Sources() As Sources
	Property Get BibliographyStyle() As String
	Property Let BibliographyStyle(ByVal RHS As String)
	Function GenerateUniqueTag() As String
End Class

Class OMaths
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As OMath
	Attribute Item.VB_UserMemId = 0
	Sub Linearize()
	Sub BuildUp()
	Function Add(ByVal Range As Range) As Range
End Class

Class OMath
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Functions() As OMathFunctions
	Property Get Type() As WdOMathType
	Property Let Type(ByVal RHS As WdOMathType)
	Property Get ParentOMath() As OMath
	Property Get ParentFunction() As OMathFunction
	Property Get ParentRow() As OMathMatRow
	Property Get ParentCol() As OMathMatCol
	Property Get ParentArg() As OMath
	Property Get ArgIndex() As Long
	Property Get NestingLevel() As Long
	Property Get ArgSize() As Long
	Property Let ArgSize(ByVal RHS As Long)
	Property Get Breaks() As OMathBreaks
	Property Get Justification() As WdOMathJc
	Property Let Justification(ByVal RHS As WdOMathJc)
	Property Get AlignPoint() As Long
	Property Let AlignPoint(ByVal RHS As Long)
	Sub Linearize()
	Sub BuildUp()
	Sub Remove()
	Sub ConvertToMathText()
	Sub ConvertToNormalText()
	Sub ConvertToLiteralText()
End Class

Class OMathFunctions
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As OMathFunction
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range, ByVal Type As WdOMathFunctionType, Optional ByRef NumArgs As Variant, Optional ByRef NumCols As Variant) As OMathFunction
End Class

Class OMathArgs
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As OMath
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef BeforeArg As Variant) As OMath
End Class

Class OMathFunction
	Attribute Lib_Closed = True
	Property Get Type() As WdOMathFunctionType
	Attribute Type.VB_UserMemId = 0
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Args() As OMathArgs
	Property Get Acc() As OMathAcc
	Property Get Bar() As OMathBar
	Property Get Box() As OMathBox
	Property Get BorderBox() As OMathBorderBox
	Property Get Delim() As OMathDelim
	Property Get EqArray() As OMathEqArray
	Property Get Frac() As OMathFrac
	Property Get Func() As OMathFunc
	Property Get GroupChar() As OMathGroupChar
	Property Get LimLow() As OMathLimLow
	Property Get LimUpp() As OMathLimUpp
	Property Get Mat() As OMathMat
	Property Get Nary() As OMathNary
	Property Get Phantom() As OMathPhantom
	Property Get ScrPre() As OMathScrPre
	Property Get Rad() As OMathRad
	Property Get ScrSub() As OMathScrSub
	Property Get ScrSubSup() As OMathScrSubSup
	Property Get ScrSup() As OMathScrSup
	Property Get OMath() As OMath
	Function Remove() As OMathFunction
End Class

Class OMathAcc
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Char() As Integer
	Property Let Char(ByVal RHS As Integer)
End Class

Class OMathBar
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get BarTop() As Boolean
	Property Let BarTop(ByVal RHS As Boolean)
End Class

Class OMathBox
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get OpEmu() As Boolean
	Property Let OpEmu(ByVal RHS As Boolean)
	Property Get NoBreak() As Boolean
	Property Let NoBreak(ByVal RHS As Boolean)
	Property Get Diff() As Boolean
	Property Let Diff(ByVal RHS As Boolean)
End Class

Class OMathBorderBox
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get HideTop() As Boolean
	Property Let HideTop(ByVal RHS As Boolean)
	Property Get HideBot() As Boolean
	Property Let HideBot(ByVal RHS As Boolean)
	Property Get HideLeft() As Boolean
	Property Let HideLeft(ByVal RHS As Boolean)
	Property Get HideRight() As Boolean
	Property Let HideRight(ByVal RHS As Boolean)
	Property Get StrikeH() As Boolean
	Property Let StrikeH(ByVal RHS As Boolean)
	Property Get StrikeV() As Boolean
	Property Let StrikeV(ByVal RHS As Boolean)
	Property Get StrikeBLTR() As Boolean
	Property Let StrikeBLTR(ByVal RHS As Boolean)
	Property Get StrikeTLBR() As Boolean
	Property Let StrikeTLBR(ByVal RHS As Boolean)
End Class

Class OMathDelim
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMathArgs
	Property Get BegChar() As Integer
	Property Let BegChar(ByVal RHS As Integer)
	Property Get SepChar() As Integer
	Property Let SepChar(ByVal RHS As Integer)
	Property Get EndChar() As Integer
	Property Let EndChar(ByVal RHS As Integer)
	Property Get Grow() As Boolean
	Property Let Grow(ByVal RHS As Boolean)
	Property Get Shape() As WdOMathShapeType
	Property Let Shape(ByVal RHS As WdOMathShapeType)
	Property Get NoLeftChar() As Boolean
	Property Let NoLeftChar(ByVal RHS As Boolean)
	Property Get NoRightChar() As Boolean
	Property Let NoRightChar(ByVal RHS As Boolean)
End Class

Class OMathEqArray
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMathArgs
	Property Get MaxDist() As Boolean
	Property Let MaxDist(ByVal RHS As Boolean)
	Property Get ObjDist() As Boolean
	Property Let ObjDist(ByVal RHS As Boolean)
	Property Get Align() As WdOMathVertAlignType
	Property Let Align(ByVal RHS As WdOMathVertAlignType)
	Property Get RowSpacingRule() As WdOMathSpacingRule
	Property Let RowSpacingRule(ByVal RHS As WdOMathSpacingRule)
	Property Get RowSpacing() As Long
	Property Let RowSpacing(ByVal RHS As Long)
End Class

Class OMathFrac
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Num() As OMath
	Property Get Den() As OMath
	Property Get Type() As WdOMathFracType
	Property Let Type(ByVal RHS As WdOMathFracType)
End Class

Class OMathFunc
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get FName() As OMath
	Property Get E() As OMath
End Class

Class OMathGroupChar
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Char() As Integer
	Property Let Char(ByVal RHS As Integer)
	Property Get CharTop() As Boolean
	Property Let CharTop(ByVal RHS As Boolean)
	Property Get AlignTop() As Boolean
	Property Let AlignTop(ByVal RHS As Boolean)
End Class

Class OMathLimLow
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Lim() As OMath
	Function ToLimUpp() As OMathFunction
End Class

Class OMathLimUpp
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Lim() As OMath
	Function ToLimLow() As OMathFunction
End Class

Class OMathMat
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Rows() As OMathMatRows
	Property Get Cols() As OMathMatCols
	Property Get Cell(ByVal Row As Long, ByVal Col As Long) As OMath
	Property Get Align() As WdOMathVertAlignType
	Property Let Align(ByVal RHS As WdOMathVertAlignType)
	Property Get PlcHoldHidden() As Boolean
	Property Let PlcHoldHidden(ByVal RHS As Boolean)
	Property Get RowSpacingRule() As WdOMathSpacingRule
	Property Let RowSpacingRule(ByVal RHS As WdOMathSpacingRule)
	Property Get RowSpacing() As Long
	Property Let RowSpacing(ByVal RHS As Long)
	Property Get ColSpacing() As Long
	Property Let ColSpacing(ByVal RHS As Long)
	Property Get ColGapRule() As WdOMathSpacingRule
	Property Let ColGapRule(ByVal RHS As WdOMathSpacingRule)
	Property Get ColGap() As Long
	Property Let ColGap(ByVal RHS As Long)
End Class

Class OMathMatRows
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As OMathMatRow
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef BeforeRow As Variant) As OMathMatRow
End Class

Class OMathMatCols
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As OMathMatCol
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByRef BeforeCol As Variant) As OMathMatCol
End Class

Class OMathMatRow
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Args() As OMathArgs
	Property Get RowIndex() As Long
	Sub Delete()
End Class

Class OMathMatCol
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Args() As OMathArgs
	Property Get ColIndex() As Long
	Property Get Align() As WdOMathHorizAlignType
	Property Let Align(ByVal RHS As WdOMathHorizAlignType)
	Sub Delete()
End Class

Class OMathNary
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Sub() As OMath
	Property Get Sup() As OMath
	Property Get E() As OMath
	Property Get Char() As Integer
	Property Let Char(ByVal RHS As Integer)
	Property Get Grow() As Boolean
	Property Let Grow(ByVal RHS As Boolean)
	Property Get SubSupLim() As Boolean
	Property Let SubSupLim(ByVal RHS As Boolean)
	Property Get HideSub() As Boolean
	Property Let HideSub(ByVal RHS As Boolean)
	Property Get HideSup() As Boolean
	Property Let HideSup(ByVal RHS As Boolean)
End Class

Class OMathPhantom
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Show() As Boolean
	Property Let Show(ByVal RHS As Boolean)
	Property Get ZeroWid() As Boolean
	Property Let ZeroWid(ByVal RHS As Boolean)
	Property Get ZeroAsc() As Boolean
	Property Let ZeroAsc(ByVal RHS As Boolean)
	Property Get ZeroDesc() As Boolean
	Property Let ZeroDesc(ByVal RHS As Boolean)
	Property Get Transp() As Boolean
	Property Let Transp(ByVal RHS As Boolean)
	Property Get Smash() As Boolean
	Property Let Smash(ByVal RHS As Boolean)
End Class

Class OMathScrPre
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Sub() As OMath
	Property Get Sup() As OMath
	Property Get E() As OMath
	Function ToScrSubSup() As OMathFunction
End Class

Class OMathRad
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Deg() As OMath
	Property Get E() As OMath
	Property Get HideDeg() As Boolean
	Property Let HideDeg(ByVal RHS As Boolean)
End Class

Class OMathScrSub
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Sub() As OMath
End Class

Class OMathScrSubSup
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Sub() As OMath
	Property Get Sup() As OMath
	Property Get AlignScripts() As Boolean
	Property Let AlignScripts(ByVal RHS As Boolean)
	Function RemoveSub() As OMathFunction
	Function RemoveSup() As OMathFunction
	Function ToScrPre() As OMathFunction
End Class

Class OMathScrSup
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get E() As OMath
	Property Get Sup() As OMath
End Class

Class OMathAutoCorrect
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ReplaceText() As Boolean
	Property Let ReplaceText(ByVal RHS As Boolean)
	Property Get UseOutsideOMath() As Boolean
	Property Let UseOutsideOMath(ByVal RHS As Boolean)
	Property Get Entries() As OMathAutoCorrectEntries
	Property Get Functions() As OMathRecognizedFunctions
End Class

Class OMathAutoCorrectEntries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As OMathAutoCorrectEntry
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Value As String) As OMathAutoCorrectEntry
End Class

Class OMathAutoCorrectEntry
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Sub Delete()
End Class

Class OMathRecognizedFunctions
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As OMathRecognizedFunction
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String) As OMathRecognizedFunction
End Class

Class OMathRecognizedFunction
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Sub Delete()
End Class

Class ContentControls
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As ContentControl
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal Type As WdContentControlType, Optional ByRef Range As Variant) As ContentControl
End Class

Class ContentControl
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get LockContentControl() As Boolean
	Property Let LockContentControl(ByVal RHS As Boolean)
	Property Get LockContents() As Boolean
	Property Let LockContents(ByVal RHS As Boolean)
	Property Get XMLMapping() As XMLMapping
	Property Get Type() As WdContentControlType
	Property Let Type(ByVal RHS As WdContentControlType)
	Sub Copy()
	Sub Cut()
	Sub Delete(Optional ByVal DeleteContents As Boolean)
	Property Get DropdownListEntries() As ContentControlListEntries
	Property Get PlaceholderText() As BuildingBlock
	Sub SetPlaceholderText(Optional ByVal BuildingBlock As BuildingBlock, Optional ByVal Range As Range, Optional ByVal Text As String)
	Property Get Title() As String
	Property Let Title(ByVal RHS As String)
	Property Get DateDisplayFormat() As String
	Property Let DateDisplayFormat(ByVal RHS As String)
	Property Get MultiLine() As Boolean
	Property Let MultiLine(ByVal RHS As Boolean)
	Property Get ParentContentControl() As ContentControl
	Property Get Temporary() As Boolean
	Property Let Temporary(ByVal RHS As Boolean)
	Property Get ID() As String
	Property Get ShowingPlaceholderText() As Boolean
	Property Get DateStorageFormat() As WdContentControlDateStorageFormat
	Property Let DateStorageFormat(ByVal RHS As WdContentControlDateStorageFormat)
	Property Get BuildingBlockType() As WdBuildingBlockTypes
	Property Let BuildingBlockType(ByVal RHS As WdBuildingBlockTypes)
	Property Get BuildingBlockCategory() As String
	Property Let BuildingBlockCategory(ByVal RHS As String)
	Property Get DateDisplayLocale() As WdLanguageID
	Property Let DateDisplayLocale(ByVal RHS As WdLanguageID)
	Sub Ungroup()
	Property Get DefaultTextStyle() As Variant
	Property Let DefaultTextStyle(ByRef RHS As Variant)
	Property Get DateCalendarType() As WdCalendarType
	Property Let DateCalendarType(ByVal RHS As WdCalendarType)
	Property Get Tag() As String
	Property Let Tag(ByVal RHS As String)
	Property Get Checked() As Boolean
	Property Let Checked(ByVal RHS As Boolean)
	Sub SetCheckedSymbol(ByVal CharacterNumber As Long, Optional ByVal Font As String)
	Sub SetUncheckedSymbol(ByVal CharacterNumber As Long, Optional ByVal Font As String)
	Property Get Color() As WdColor
	Property Let Color(ByVal RHS As WdColor)
	Property Get Appearance() As WdContentControlAppearance
	Property Let Appearance(ByVal RHS As WdContentControlAppearance)
	Property Get Level() As WdContentControlLevel
	Property Get RepeatingSectionItems() As RepeatingSectionItemColl
	Property Get RepeatingSectionItemTitle() As String
	Property Let RepeatingSectionItemTitle(ByVal RHS As String)
	Property Get AllowInsertDeleteSection() As Boolean
	Property Let AllowInsertDeleteSection(ByVal RHS As Boolean)
End Class

Class XMLMapping
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get IsMapped() As Boolean
	Attribute IsMapped.VB_UserMemId = 0
	Property Get CustomXMLPart() As Office.CustomXMLPart
	Property Get CustomXMLNode() As Office.CustomXMLNode
	Function SetMapping(ByVal XPath As String, Optional ByVal PrefixMapping As String, Optional ByVal Source As Office.CustomXMLPart) As Boolean
	Sub Delete()
	Function SetMappingByNode(ByVal Node As Office.CustomXMLNode) As Boolean
	Property Get XPath() As String
	Property Get PrefixMappings() As String
End Class

Class ContentControlListEntries
	Attribute Lib_Closed = True
	Property Get [_NewEnum]() As Any
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Sub Clear()
	Function Item(ByVal Index As Long) As ContentControlListEntry
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Text As String, Optional ByVal Value As String, Optional ByVal Index As Long) As ContentControlListEntry
End Class

Class ContentControlListEntry
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Text() As String
	Property Let Text(ByVal RHS As String)
	Attribute Text.VB_UserMemId = 0
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Property Get Index() As Long
	Property Let Index(ByVal RHS As Long)
	Sub Delete()
	Sub MoveUp()
	Sub MoveDown()
	Sub Select()
End Class

Class BuildingBlockTypes
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As WdBuildingBlockTypes) As BuildingBlockType
	Attribute Item.VB_UserMemId = 0
End Class

Class BuildingBlockType
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Get Categories() As Categories
End Class

Class Categories
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As Category
	Attribute Item.VB_UserMemId = 0
End Class

Class Category
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Get BuildingBlocks() As BuildingBlocks
	Property Get Type() As BuildingBlockType
End Class

Class BuildingBlocks
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As BuildingBlock
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Range As Range, Optional ByRef Description As Variant, Optional ByVal InsertOptions As WdDocPartInsertOptions) As BuildingBlock
End Class

Class BuildingBlock
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Index() As Long
	Property Get Name() As String
	Property Let Name(ByVal RHS As String)
	Property Get Type() As BuildingBlockType
	Property Get Description() As String
	Property Let Description(ByVal RHS As String)
	Property Get ID() As String
	Property Get Category() As Category
	Property Get Value() As String
	Property Let Value(ByVal RHS As String)
	Attribute Value.VB_UserMemId = 0
	Property Get InsertOptions() As Long
	Property Let InsertOptions(ByVal RHS As Long)
	Sub Delete()
	Function Insert(ByVal Where As Range, Optional ByRef RichText As Variant) As Range
End Class

Class BuildingBlockEntries
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As BuildingBlock
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Name As String, ByVal Type As WdBuildingBlockTypes, ByVal Category As String, ByVal Range As Range, Optional ByRef Description As Variant, Optional ByVal InsertOptions As WdDocPartInsertOptions) As BuildingBlock
End Class

Class OMathBreaks
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As OMathBreak
	Attribute Item.VB_UserMemId = 0
	Function Add(ByVal Range As Range) As OMathBreak
End Class

Class OMathBreak
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get AlignAt() As Long
	Property Let AlignAt(ByVal RHS As Long)
	Sub Delete()
End Class

Class Research
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Function Query(ByVal ServiceID As String, Optional ByVal QueryString As String, Optional ByVal QueryLanguage As WdLanguageID, Optional ByVal UseSelection As Boolean, Optional ByVal LaunchQuery As Boolean) As Variant
	Function SetLanguagePair(ByVal LanguageFrom As WdLanguageID, ByVal LanguageTo As WdLanguageID) As Variant
	Function IsResearchService(ByVal ServiceID As String) As Boolean
	Property Get FavoriteService() As String
	Property Let FavoriteService(ByVal RHS As String)
End Class

Class SoftEdgeFormat
	Attribute Lib_Closed = True
	Property Get Type() As Office.MsoSoftEdgeType
	Property Let Type(ByVal RHS As Office.MsoSoftEdgeType)
	Property Get Radius() As Single
	Property Let Radius(ByVal RHS As Single)
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class GlowFormat
	Attribute Lib_Closed = True
	Property Get Radius() As Single
	Property Let Radius(ByVal RHS As Single)
	Property Get Color() As ColorFormat
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
End Class

Class ReflectionFormat
	Attribute Lib_Closed = True
	Property Get Type() As Office.MsoReflectionType
	Property Let Type(ByVal RHS As Office.MsoReflectionType)
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Transparency() As Single
	Property Let Transparency(ByVal RHS As Single)
	Property Get Size() As Single
	Property Let Size(ByVal RHS As Single)
	Property Get Offset() As Single
	Property Let Offset(ByVal RHS As Single)
	Property Get Blur() As Single
	Property Let Blur(ByVal RHS As Single)
End Class

Enum WdStyleSort
	wdStyleSortByName = 0
	wdStyleSortRecommended = 1
	wdStyleSortByFont = 2
	wdStyleSortByBasedOn = 3
	wdStyleSortByType = 4
End Enum

Enum WdRemoveDocInfoType
	wdRDIComments = 1
	wdRDIRevisions = 2
	wdRDIVersions = 3
	wdRDIRemovePersonalInformation = 4
	wdRDIEmailHeader = 5
	wdRDIRoutingSlip = 6
	wdRDISendForReview = 7
	wdRDIDocumentProperties = 8
	wdRDITemplate = 9
	wdRDIDocumentWorkspace = 10
	wdRDIInkAnnotations = 11
	wdRDIDocumentServerProperties = 14
	wdRDIDocumentManagementPolicy = 15
	wdRDIContentType = 16
	wdRDITaskpaneWebExtensions = 17
	wdRDIAtMentions = 18
	wdRDIDocumentTasks = 19
	wdRDIDocumentIntelligence = 20
	wdRDICommentReactions = 21
	wdRDIAll = 99
End Enum

Enum WdCheckInVersionType
	wdCheckInMinorVersion = 0
	wdCheckInMajorVersion = 1
	wdCheckInOverwriteVersion = 2
End Enum

Enum WdMoveToTextMark
	wdMoveToTextMarkNone = 0
	wdMoveToTextMarkBold = 1
	wdMoveToTextMarkItalic = 2
	wdMoveToTextMarkUnderline = 3
	wdMoveToTextMarkDoubleUnderline = 4
	wdMoveToTextMarkColorOnly = 5
	wdMoveToTextMarkStrikeThrough = 6
	wdMoveToTextMarkDoubleStrikeThrough = 7
End Enum

Enum WdMoveFromTextMark
	wdMoveFromTextMarkHidden = 0
	wdMoveFromTextMarkDoubleStrikeThrough = 1
	wdMoveFromTextMarkStrikeThrough = 2
	wdMoveFromTextMarkCaret = 3
	wdMoveFromTextMarkPound = 4
	wdMoveFromTextMarkNone = 5
	wdMoveFromTextMarkBold = 6
	wdMoveFromTextMarkItalic = 7
	wdMoveFromTextMarkUnderline = 8
	wdMoveFromTextMarkDoubleUnderline = 9
	wdMoveFromTextMarkColorOnly = 10
End Enum

Enum WdOMathFunctionType
	wdOMathFunctionAcc = 1
	wdOMathFunctionBar = 2
	wdOMathFunctionBox = 3
	wdOMathFunctionBorderBox = 4
	wdOMathFunctionDelim = 5
	wdOMathFunctionEqArray = 6
	wdOMathFunctionFrac = 7
	wdOMathFunctionFunc = 8
	wdOMathFunctionGroupChar = 9
	wdOMathFunctionLimLow = 10
	wdOMathFunctionLimUpp = 11
	wdOMathFunctionMat = 12
	wdOMathFunctionNary = 13
	wdOMathFunctionPhantom = 14
	wdOMathFunctionScrPre = 15
	wdOMathFunctionRad = 16
	wdOMathFunctionScrSub = 17
	wdOMathFunctionScrSubSup = 18
	wdOMathFunctionScrSup = 19
	wdOMathFunctionText = 20
	wdOMathFunctionNormalText = 21
	wdOMathFunctionLiteralText = 22
End Enum

Enum WdOMathHorizAlignType
	wdOMathHorizAlignCenter = 0
	wdOMathHorizAlignLeft = 1
	wdOMathHorizAlignRight = 2
End Enum

Enum WdOMathVertAlignType
	wdOMathVertAlignCenter = 0
	wdOMathVertAlignTop = 1
	wdOMathVertAlignBottom = 2
End Enum

Enum WdOMathFracType
	wdOMathFracBar = 0
	wdOMathFracNoBar = 1
	wdOMathFracSkw = 2
	wdOMathFracLin = 3
End Enum

Enum WdOMathSpacingRule
	wdOMathSpacingSingle = 0
	wdOMathSpacing1pt5 = 1
	wdOMathSpacingDouble = 2
	wdOMathSpacingExactly = 3
	wdOMathSpacingMultiple = 4
End Enum

Enum WdOMathType
	wdOMathDisplay = 0
	wdOMathInline = 1
End Enum

Enum WdOMathShapeType
	wdOMathShapeCentered = 0
	wdOMathShapeMatch = 1
End Enum

Enum WdOMathJc
	wdOMathJcCenterGroup = 1
	wdOMathJcCenter = 2
	wdOMathJcLeft = 3
	wdOMathJcRight = 4
	wdOMathJcInline = 7
End Enum

Enum WdOMathBreakBin
	wdOMathBreakBinBefore = 0
	wdOMathBreakBinAfter = 1
	wdOMathBreakBinRepeat = 2
End Enum

Enum WdOMathBreakSub
	wdOMathBreakSubMinusMinus = 0
	wdOMathBreakSubPlusMinus = 1
	wdOMathBreakSubMinusPlus = 2
End Enum

Enum WdReadingLayoutMargin
	wdAutomaticMargin = 0
	wdSuppressMargin = 1
	wdFullMargin = 2
End Enum

Enum WdContentControlType
	wdContentControlRichText = 0
	wdContentControlText = 1
	wdContentControlPicture = 2
	wdContentControlComboBox = 3
	wdContentControlDropdownList = 4
	wdContentControlBuildingBlockGallery = 5
	wdContentControlDate = 6
	wdContentControlGroup = 7
	wdContentControlCheckBox = 8
	wdContentControlRepeatingSection = 9
End Enum

Enum WdCompareDestination
	wdCompareDestinationOriginal = 0
	wdCompareDestinationRevised = 1
	wdCompareDestinationNew = 2
End Enum

Enum WdGranularity
	wdGranularityCharLevel = 0
	wdGranularityWordLevel = 1
End Enum

Enum WdMergeFormatFrom
	wdMergeFormatFromOriginal = 0
	wdMergeFormatFromRevised = 1
	wdMergeFormatFromPrompt = 2
End Enum

Enum WdShowSourceDocuments
	wdShowSourceDocumentsNone = 0
	wdShowSourceDocumentsOriginal = 1
	wdShowSourceDocumentsRevised = 2
	wdShowSourceDocumentsBoth = 3
End Enum

Enum WdPasteOptions
	wdKeepSourceFormatting = 0
	wdMatchDestinationFormatting = 1
	wdKeepTextOnly = 2
	wdUseDestinationStyles = 3
End Enum

Enum WdBuildingBlockTypes
	wdTypeQuickParts = 1
	wdTypeCoverPage = 2
	wdTypeEquations = 3
	wdTypeFooters = 4
	wdTypeHeaders = 5
	wdTypePageNumber = 6
	wdTypeTables = 7
	wdTypeWatermarks = 8
	wdTypeAutoText = 9
	wdTypeTextBox = 10
	wdTypePageNumberTop = 11
	wdTypePageNumberBottom = 12
	wdTypePageNumberPage = 13
	wdTypeTableOfContents = 14
	wdTypeCustomQuickParts = 15
	wdTypeCustomCoverPage = 16
	wdTypeCustomEquations = 17
	wdTypeCustomFooters = 18
	wdTypeCustomHeaders = 19
	wdTypeCustomPageNumber = 20
	wdTypeCustomTables = 21
	wdTypeCustomWatermarks = 22
	wdTypeCustomAutoText = 23
	wdTypeCustomTextBox = 24
	wdTypeCustomPageNumberTop = 25
	wdTypeCustomPageNumberBottom = 26
	wdTypeCustomPageNumberPage = 27
	wdTypeCustomTableOfContents = 28
	wdTypeCustom1 = 29
	wdTypeCustom2 = 30
	wdTypeCustom3 = 31
	wdTypeCustom4 = 32
	wdTypeCustom5 = 33
	wdTypeBibliography = 34
	wdTypeCustomBibliography = 35
End Enum

Enum WdAlignmentTabRelative
	wdMargin = 0
	wdIndent = 1
End Enum

Enum WdAlignmentTabAlignment
	wdLeft = 0
	wdCenter = 1
	wdRight = 2
End Enum

Enum WdCellColor
	wdCellColorByAuthor = -1
	wdCellColorNoHighlight = 0
	wdCellColorPink = 1
	wdCellColorLightBlue = 2
	wdCellColorLightYellow = 3
	wdCellColorLightPurple = 4
	wdCellColorLightOrange = 5
	wdCellColorLightGreen = 6
	wdCellColorLightGray = 7
End Enum

Enum WdTextboxTightWrap
	wdTightNone = 0
	wdTightAll = 1
	wdTightFirstAndLastLines = 2
	wdTightFirstLineOnly = 3
	wdTightLastLineOnly = 4
End Enum

Enum WdShapePositionRelative
	wdShapePositionRelativeNone = -999999
End Enum

Enum WdShapeSizeRelative
	wdShapeSizeRelativeNone = -999999
End Enum

Enum WdRelativeHorizontalSize
	wdRelativeHorizontalSizeMargin = 0
	wdRelativeHorizontalSizePage = 1
	wdRelativeHorizontalSizeLeftMarginArea = 2
	wdRelativeHorizontalSizeRightMarginArea = 3
	wdRelativeHorizontalSizeInnerMarginArea = 4
	wdRelativeHorizontalSizeOuterMarginArea = 5
End Enum

Enum WdRelativeVerticalSize
	wdRelativeVerticalSizeMargin = 0
	wdRelativeVerticalSizePage = 1
	wdRelativeVerticalSizeTopMarginArea = 2
	wdRelativeVerticalSizeBottomMarginArea = 3
	wdRelativeVerticalSizeInnerMarginArea = 4
	wdRelativeVerticalSizeOuterMarginArea = 5
End Enum

Enum WdThemeColorIndex
	wdNotThemeColor = -1
	wdThemeColorMainDark1 = 0
	wdThemeColorMainLight1 = 1
	wdThemeColorMainDark2 = 2
	wdThemeColorMainLight2 = 3
	wdThemeColorAccent1 = 4
	wdThemeColorAccent2 = 5
	wdThemeColorAccent3 = 6
	wdThemeColorAccent4 = 7
	wdThemeColorAccent5 = 8
	wdThemeColorAccent6 = 9
	wdThemeColorHyperlink = 10
	wdThemeColorHyperlinkFollowed = 11
	wdThemeColorBackground1 = 12
	wdThemeColorText1 = 13
	wdThemeColorBackground2 = 14
	wdThemeColorText2 = 15
End Enum

Enum WdExportFormat
	wdExportFormatPDF = 17
	wdExportFormatXPS = 18
End Enum

Enum WdExportOptimizeFor
	wdExportOptimizeForPrint = 0
	wdExportOptimizeForOnScreen = 1
End Enum

Enum WdExportCreateBookmarks
	wdExportCreateNoBookmarks = 0
	wdExportCreateHeadingBookmarks = 1
	wdExportCreateWordBookmarks = 2
End Enum

Enum WdExportItem
	wdExportDocumentContent = 0
	wdExportDocumentWithMarkup = 7
End Enum

Enum WdExportRange
	wdExportAllDocument = 0
	wdExportSelection = 1
	wdExportCurrentPage = 2
	wdExportFromTo = 3
End Enum

Enum WdFrenchSpeller
	wdFrenchBoth = 0
	wdFrenchPreReform = 1
	wdFrenchPostReform = 2
End Enum

Enum WdDocPartInsertOptions
	wdInsertContent = 0
	wdInsertParagraph = 1
	wdInsertPage = 2
End Enum

Enum WdContentControlDateStorageFormat
	wdContentControlDateStorageText = 0
	wdContentControlDateStorageDate = 1
	wdContentControlDateStorageDateTime = 2
End Enum

Class ChartData
	Attribute Lib_Closed = True
	Property Get Workbook() As Object
	Sub Activate()
	Property Get IsLinked() As Boolean
	Sub BreakLink()
	Sub ActivateChartDataWindow()
End Class

Class Chart
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get HasTitle() As Boolean
	Property Let HasTitle(ByVal RHS As Boolean)
	Property Get ChartTitle() As ChartTitle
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
	Property Get DisplayBlanksAs() As XlDisplayBlanksAs
	Property Let DisplayBlanksAs(ByVal RHS As XlDisplayBlanksAs)
	Property Get ChartGroups(Optional ByVal Index As Variant) As Object
	Function SeriesCollection(Optional ByVal Index As Variant) As Object
	Property Get SubType() As Long
	Property Let SubType(ByVal RHS As Long)
	Attribute SubType.VB_MemberFlags = "40"
	Property Get Type() As Long
	Property Let Type(ByVal RHS As Long)
	Attribute Type.VB_MemberFlags = "40"
	Property Get Corners() As Corners
	Attribute Corners.VB_MemberFlags = "40"
	Sub ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant)
	Property Get ChartType() As Office.XlChartType
	Property Let ChartType(ByVal RHS As Office.XlChartType)
	Property Get HasDataTable() As Boolean
	Property Let HasDataTable(ByVal RHS As Boolean)
	Sub ApplyCustomType(ByVal ChartType As Office.XlChartType, Optional ByVal TypeName As Variant)
	Attribute ApplyCustomType.VB_MemberFlags = "40"
	Sub GetChartElement(ByVal x As Long, ByVal y As Long, ByRef ElementID As Long, ByRef Arg1 As Long, ByRef Arg2 As Long)
	Sub SetSourceData(ByVal Source As String, Optional ByVal PlotBy As Variant)
	Property Get PlotBy() As XlRowCol
	Property Let PlotBy(ByVal RHS As XlRowCol)
	Property Get HasLegend() As Boolean
	Property Let HasLegend(ByVal RHS As Boolean)
	Property Get Legend() As Legend
	Function Axes(Optional ByVal Type As Variant, Optional ByVal AxisGroup As XlAxisGroup) As Object
	Property Get HasAxis(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant) As Variant
	Property Let HasAxis(Optional ByVal Index1 As Variant, Optional ByVal Index2 As Variant, Optional ByVal RHS As Variant)
	Property Get Walls() As Walls
	Property Get Floor() As Floor
	Property Get PlotArea() As PlotArea
	Property Get PlotVisibleOnly() As Boolean
	Property Let PlotVisibleOnly(ByVal RHS As Boolean)
	Property Get ChartArea() As ChartArea
	Sub AutoFormat(ByVal Gallery As Long, Optional ByVal Format As Variant)
	Attribute AutoFormat.VB_MemberFlags = "40"
	Property Get AutoScaling() As Boolean
	Property Let AutoScaling(ByVal RHS As Boolean)
	Sub SetBackgroundPicture(ByVal FileName As String)
	Sub ChartWizard(Optional ByVal Source As Variant, Optional ByVal Gallery As Variant, Optional ByVal Format As Variant, Optional ByVal PlotBy As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal SeriesLabels As Variant, Optional ByVal HasLegend As Variant, Optional ByVal Title As Variant, Optional ByVal CategoryTitle As Variant, Optional ByVal ValueTitle As Variant, Optional ByVal ExtraTitle As Variant)
	Sub CopyPicture(Optional ByVal Appearance As XlPictureAppearance, Optional ByVal Format As XlCopyPictureFormat, Optional ByVal Size As XlPictureAppearance)
	Property Get DataTable() As DataTable
	Sub Paste(Optional ByVal Type As Variant)
	Property Get BarShape() As XlBarShape
	Property Let BarShape(ByVal RHS As XlBarShape)
	Function Export(ByVal FileName As String, Optional ByVal FilterName As Variant, Optional ByVal Interactive As Variant) As Boolean
	Sub SetDefaultChart(ByVal Name As Variant)
	Sub ApplyChartTemplate(ByVal FileName As String)
	Sub SaveChartTemplate(ByVal FileName As String)
	Property Get SideWall() As Walls
	Property Get BackWall() As Walls
	Property Get ChartStyle() As Variant
	Property Let ChartStyle(ByVal RHS As Variant)
	Sub ClearToMatchStyle()
	Property Get PivotLayout() As Object
	Property Get HasPivotFields() As Boolean
	Property Let HasPivotFields(ByVal RHS As Boolean)
	Attribute HasPivotFields.VB_MemberFlags = "40"
	Property Get ShowDataLabelsOverMaximum() As Boolean
	Property Let ShowDataLabelsOverMaximum(ByVal RHS As Boolean)
	Sub ApplyLayout(ByVal Layout As Long, Optional ByVal ChartType As Variant)
	Sub Refresh()
	Sub SetElement(ByVal Element As Office.MsoChartElementType)
	Property Get ChartData() As ChartData
	Property Get Shapes() As Object
	Property Get Application() As Object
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
	Function Delete() As Variant
	Sub Copy(Optional ByVal Before As Variant, Optional ByVal After As Variant)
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
End Class

Class Corners
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Attribute Parent.VB_MemberFlags = "40"
	Property Get Name() As String
	Attribute Name.VB_MemberFlags = "40"
	Function Select() As Variant
	Attribute Select.VB_MemberFlags = "40"
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class ChartBorder
	Attribute Lib_Closed = True
	Property Get Color() As Variant
	Property Let Color(ByVal RHS As Variant)
	Property Get ColorIndex() As Variant
	Property Let ColorIndex(ByVal RHS As Variant)
	Property Get LineStyle() As Variant
	Property Let LineStyle(ByVal RHS As Variant)
	Property Get Weight() As Variant
	Property Let Weight(ByVal RHS As Variant)
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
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
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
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
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class SeriesLines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Function Delete() As Variant
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class LeaderLines
	Attribute Lib_Closed = True
	Sub Select()
	Property Get Border() As ChartBorder
	Sub Delete()
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class Gridlines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Function Delete() As Variant
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class UpBars
	Attribute Lib_Closed = True
	Property Get Name() As String
	Function Select() As Variant
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Function Delete() As Variant
	Property Get Interior() As Interior
	Property Get Fill() As ChartFillFormat
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class Interior
	Attribute Lib_Closed = True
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class ChartFillFormat
	Attribute Lib_Closed = True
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class LegendEntries
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As LegendEntry
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Variant) As LegendEntry
End Class

Class ChartFont
	Attribute Lib_Closed = True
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
	Property Get StrikeThrough() As Variant
	Property Let StrikeThrough(ByVal RHS As Variant)
	Property Get Subscript() As Variant
	Property Let Subscript(ByVal RHS As Variant)
	Property Get Superscript() As Variant
	Property Let Superscript(ByVal RHS As Variant)
	Property Get Underline() As Variant
	Property Let Underline(ByVal RHS As Variant)
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
End Class

Class ChartColorFormat
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get SchemeColor() As Long
	Property Let SchemeColor(ByVal RHS As Long)
	Property Get RGB() As Long
	Property Get [_Default]() As Long
	Property Get Type() As Long
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Property Get PictureUnit() As Double
	Property Let PictureUnit(ByVal RHS As Double)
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
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
End Class

Class SeriesCollection
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Function Add(ByVal Source As Variant, Optional ByVal Rowcol As XlRowCol, Optional ByVal SeriesLabels As Variant, Optional ByVal CategoryLabels As Variant, Optional ByVal Replace As Variant) As Series
	Property Get Count() As Long
	Function Extend(ByVal Source As Variant, Optional ByVal Rowcol As Variant, Optional ByVal CategoryLabels As Variant) As Variant
	Function Item(ByVal Index As Variant) As Series
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Function NewSeries() As Series
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Variant) As Series
End Class

Class Series
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get AxisGroup() As XlAxisGroup
	Property Let AxisGroup(ByVal RHS As XlAxisGroup)
	Property Get Border() As ChartBorder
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
	Property Get PictureUnit() As Double
	Property Let PictureUnit(ByVal RHS As Double)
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
	Function ApplyDataLabels(Optional ByVal Type As XlDataLabelsType, Optional ByVal LegendKey As Variant, Optional ByVal AutoText As Variant, Optional ByVal HasLeaderLines As Variant, Optional ByVal ShowSeriesName As Variant, Optional ByVal ShowCategoryName As Variant, Optional ByVal ShowValue As Variant, Optional ByVal ShowPercentage As Variant, Optional ByVal ShowBubbleSize As Variant, Optional ByVal Separator As Variant) As Variant
	Property Get Format() As ChartFormat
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
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class Trendline
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Backward() As Double
	Property Let Backward(ByVal RHS As Double)
	Attribute Backward.VB_MemberFlags = "40"
	Property Get Border() As ChartBorder
	Function ClearFormats() As Variant
	Property Get DataLabel() As DataLabel
	Function Delete() As Variant
	Property Get DisplayEquation() As Boolean
	Property Let DisplayEquation(ByVal RHS As Boolean)
	Property Get DisplayRSquared() As Boolean
	Property Let DisplayRSquared(ByVal RHS As Boolean)
	Property Get Forward() As Double
	Property Let Forward(ByVal RHS As Double)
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
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Backward2() As Double
	Property Let Backward2(ByVal RHS As Double)
	Property Get Forward2() As Double
	Property Let Forward2(ByVal RHS As Double)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class Trendlines
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Function Add(Optional ByVal Type As XlTrendlineType, Optional ByVal Order As Variant, Optional ByVal Period As Variant, Optional ByVal Forward As Variant, Optional ByVal Backward As Variant, Optional ByVal Intercept As Variant, Optional ByVal DisplayEquation As Variant, Optional ByVal DisplayRSquared As Variant, Optional ByVal Name As Variant) As Trendline
	Property Get Count() As Long
	Function Item(Optional ByVal Index As Variant) As Trendline
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](Optional ByVal Index As Variant) As Trendline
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
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Variant) As DataLabel
	Sub Propagate(ByVal Index As Variant)
	Property Get ShowRange() As Boolean
	Property Let ShowRange(ByVal RHS As Boolean)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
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
	Property Get Application() As Object
	Property Get Creator() As Long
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

Class Points
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As Point
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Long) As Point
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
	Property Get PictureUnit() As Double
	Property Let PictureUnit(ByVal RHS As Double)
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
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get PictureUnit2() As Double
	Property Let PictureUnit2(ByVal RHS As Double)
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

Class Axes
	Attribute Lib_Closed = True
	Property Get Count() As Long
	Function Item(ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As Axis
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](ByVal Type As XlAxisType, Optional ByVal AxisGroup As XlAxisGroup) As Axis
	Property Get Parent() As Object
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
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get CategorySortOrder() As XlCategorySortOrder
	Property Let CategorySortOrder(ByVal RHS As XlCategorySortOrder)
	Sub SetProperty(ByVal ID As String, ByVal Value As Variant)
	Function GetProperty(ByVal ID As String) As Variant
End Class

Class DataTable
	Attribute Lib_Closed = True
	Property Get ShowLegendKey() As Boolean
	Property Let ShowLegendKey(ByVal RHS As Boolean)
	Property Get HasBorderHorizontal() As Boolean
	Property Let HasBorderHorizontal(ByVal RHS As Boolean)
	Property Get HasBorderVertical() As Boolean
	Property Let HasBorderVertical(ByVal RHS As Boolean)
	Property Get HasBorderOutline() As Boolean
	Property Let HasBorderOutline(ByVal RHS As Boolean)
	Property Get Border() As ChartBorder
	Property Get Font() As ChartFont
	Sub Select()
	Sub Delete()
	Property Get Parent() As Object
	Property Get AutoScaleFont() As Variant
	Property Let AutoScaleFont(ByVal RHS As Variant)
	Attribute AutoScaleFont.VB_MemberFlags = "40"
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class ChartTitle
	Attribute Lib_Closed = True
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
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Attribute Lib_Closed = True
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
	Property Get Application() As Object
	Property Get Creator() As Long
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

Class DisplayUnitLabel
	Attribute Lib_Closed = True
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
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class DropLines
	Attribute Lib_Closed = True
	Property Get Name() As String
	Sub Select()
	Property Get Parent() As Object
	Property Get Border() As ChartBorder
	Sub Delete()
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class HiLoLines
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Name() As String
	Sub Select()
	Property Get Border() As ChartBorder
	Sub Delete()
	Property Get Format() As ChartFormat
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class ChartGroup
	Attribute Lib_Closed = True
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
	Function Item(ByVal Index As Variant) As ChartGroup
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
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
	Property Get Application() As Object
	Property Get Creator() As Long
End Class

Class ChartFormat
	Attribute Lib_Closed = True
	Property Get Fill() As FillFormat
	Property Get Glow() As GlowFormat
	Property Get Line() As LineFormat
	Property Get Parent() As Object
	Property Get PictureFormat() As PictureFormat
	Property Get Shadow() As ShadowFormat
	Property Get SoftEdge() As SoftEdgeFormat
	Property Get TextFrame2() As Office.TextFrame2
	Property Get ThreeD() As ThreeDFormat
	Property Get Application() As Object
	Property Get Creator() As Long
	Property Get Adjustments() As Adjustments
	Property Get AutoShapeType() As Office.MsoAutoShapeType
	Property Let AutoShapeType(ByVal RHS As Office.MsoAutoShapeType)
End Class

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
	xlAliceBlue = 16775408
	xlAntiqueWhite = 14150650
	xlAqua = 16776960
	xlAquamarine = 13959039
	xlAzure = 16777200
	xlBeige = 14480885
	xlBisque = 12903679
	xlBlack = 0
	xlBlanchedAlmond = 13495295
	xlBlue = 16711680
	xlBlueViolet = 14822282
	xlBrown = 2763429
	xlBurlyWood = 8894686
	xlCadetBlue = 10526303
	xlChartreuse = 65407
	xlCoral = 5275647
	xlCornflowerBlue = 15570276
	xlCornsilk = 14481663
	xlCrimson = 3937500
	xlDarkBlue = 9109504
	xlDarkCyan = 9145088
	xlDarkGoldenrod = 755384
	xlDarkGreen = 25600
	xlDarkGray = 11119017
	xlDarkGrey = 11119017
	xlDarkKhaki = 7059389
	xlDarkMagenta = 9109643
	xlDarkOliveGreen = 3107669
	xlDarkOrange = 36095
	xlDarkOrchid = 13382297
	xlDarkRed = 139
	xlDarkSalmon = 8034025
	xlDarkSeaGreen = 9419919
	xlDarkSlateBlue = 9125192
	xlDarkSlateGray = 5197615
	xlDarkSlateGrey = 5197615
	xlDarkTurquoise = 13749760
	xlDarkViolet = 13828244
	xlDeepPink = 9639167
	xlDeepSkyBlue = 16760576
	xlDimGray = 6908265
	xlDimGrey = 6908265
	xlDodgerBlue = 16748574
	xlFireBrick = 2237106
	xlFloralWhite = 15792895
	xlForestGreen = 2263842
	xlFuchsia = 16711935
	xlGainsboro = 14474460
	xlGhostWhite = 16775416
	xlGold = 55295
	xlGoldenrod = 2139610
	xlGray = 8421504
	xlGreen = 32768
	xlGrey = 8421504
	xlGreenYellow = 3145645
	xlHoneydew = 15794160
	xlHotPink = 11823615
	xlIndianRed = 6053069
	xlIndigo = 8519755
	xlIvory = 15794175
	xlKhaki = 9234160
	xlLavender = 16443110
	xlLavenderBlush = 16118015
	xlLawnGreen = 64636
	xlLemonChiffon = 13499135
	xlLightBlue = 15128749
	xlLightCoral = 8421616
	xlLightCyan = 9145088
	xlLightGoldenrodYellow = 13826810
	xlLightGray = 13882323
	xlLightGreen = 9498256
	xlLightGrey = 13882323
	xlLightPink = 12695295
	xlLightSalmon = 8036607
	xlLightSeaGreen = 11186720
	xlLightSkyBlue = 16436871
	xlLightSlateGray = 10061943
	xlLightSlateGrey = 10061943
	xlLightSteelBlue = 14599344
	xlLightYellow = 14745599
	xlLime = 65280
	xlLimeGreen = 3329330
	xlLinen = 15134970
	xlMaroon = 128
	xlMediumAquamarine = 11206502
	xlMediumBlue = 13434880
	xlMediumOrchid = 13850042
	xlMediumPurple = 14381203
	xlMediumSeaGreen = 7451452
	xlMediumSlateBlue = 15624315
	xlMediumSpringGreen = 10156544
	xlMediumTurquoise = 13422920
	xlMediumVioletRed = 8721863
	xlMidnightBlue = 7346457
	xlMintCream = 16449525
	xlMistyRose = 14804223
	xlMoccasin = 11920639
	xlNavajoWhite = 11394815
	xlNavy = 8388608
	xlNavyBlue = 8388608
	xlOldLace = 15136253
	xlOlive = 32896
	xlOliveDrab = 2330219
	xlOrange = 42495
	xlOrangeRed = 17919
	xlOrchid = 14053594
	xlPaleGoldenrod = 7071982
	xlPaleGreen = 10025880
	xlPaleTurquoise = 15658671
	xlPaleVioletRed = 9662683
	xlPapayaWhip = 14020607
	xlPeachPuff = 12180223
	xlPeru = 4163021
	xlPink = 13353215
	xlPlum = 14524637
	xlPowderBlue = 15130800
	xlPurple = 8388736
	xlRed = 255
	xlRosyBrown = 9408444
	xlRoyalBlue = 14772545
	xlSalmon = 7504122
	xlSandyBrown = 6333684
	xlSeaGreen = 5737262
	xlSeashell = 15660543
	xlSienna = 2970272
	xlSilver = 12632256
	xlSkyBlue = 15453831
	xlSlateBlue = 13458026
	xlSlateGray = 9470064
	xlSlateGrey = 9470064
	xlSnow = 16448255
	xlSpringGreen = 8388352
	xlSteelBlue = 11829830
	xlTan = 9221330
	xlTeal = 8421376
	xlThistle = 14204888
	xlTomato = 4678655
	xlTurquoise = 13688896
	xlYellow = 65535
	xlYellowGreen = 3329434
	xlViolet = 15631086
	xlWheat = 11788021
	xlWhite = 16777215
	xlWhiteSmoke = 16119285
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

Enum XlChartElementPosition
	xlChartElementPositionAutomatic = -4105
	xlChartElementPositionCustom = -4114
End Enum

Class UndoRecord
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Sub StartCustomRecord(Optional ByVal Name As String)
	Sub EndCustomRecord()
	Property Get IsRecordingCustomRecord() As Boolean
	Property Get CustomRecordName() As String
	Property Get CustomRecordLevel() As Long
End Class

Class CoAuthLock
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Type() As WdLockType
	Property Get Owner() As CoAuthor
	Property Get Range() As Range
	Property Get HeaderFooter() As Boolean
	Sub Unlock()
End Class

Class CoAuthLocks
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Long) As CoAuthLock
	Attribute Item.VB_UserMemId = 0
	Function Add(Optional ByVal Range As Variant, Optional ByVal Type As WdLockType) As CoAuthLock
	Sub RemoveEphemeralLocks()
End Class

Class CoAuthUpdate
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
End Class

Class CoAuthUpdates
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Long) As CoAuthUpdate
	Attribute Item.VB_UserMemId = 0
End Class

Class CoAuthor
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get ID() As String
	Property Get Name() As String
	Attribute Name.VB_UserMemId = 0
	Property Get IsMe() As Boolean
	Property Get Locks() As CoAuthLocks
	Property Get EmailAddress() As String
End Class

Class CoAuthors
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Count() As Long
	Property Get [_NewEnum]() As Any
	Function Item(ByVal Index As Variant) As CoAuthor
	Attribute Item.VB_UserMemId = 0
End Class

Class CoAuthoring
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Authors() As CoAuthors
	Property Get Me() As CoAuthor
	Property Get PendingUpdates() As Boolean
	Property Get Locks() As CoAuthLocks
	Property Get Updates() As CoAuthUpdates
	Property Get Conflicts() As Conflicts
	Property Get CanShare() As Boolean
	Property Get CanMerge() As Boolean
End Class

Class Conflicts
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As Conflict
	Attribute Item.VB_UserMemId = 0
	Sub AcceptAll()
	Sub RejectAll()
End Class

Class Conflict
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Property Get Type() As WdRevisionType
	Property Get Index() As Long
	Sub Accept()
	Sub Reject()
End Class

Class ProtectedViewWindows
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByRef Index As Variant) As ProtectedViewWindow
	Attribute Item.VB_UserMemId = 0
	Function Open(ByRef FileName As Variant, Optional ByRef AddToRecentFiles As Variant, Optional ByRef PasswordDocument As Variant, Optional ByRef Visible As Variant, Optional ByRef OpenAndRepair As Variant) As ProtectedViewWindow
End Class

Class ProtectedViewWindow
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Caption() As String
	Property Let Caption(ByVal RHS As String)
	Attribute Caption.VB_UserMemId = 0
	Property Get Document() As Document
	Property Get Left() As Long
	Property Let Left(ByVal RHS As Long)
	Property Get Top() As Long
	Property Let Top(ByVal RHS As Long)
	Property Get Width() As Long
	Property Let Width(ByVal RHS As Long)
	Property Get Height() As Long
	Property Let Height(ByVal RHS As Long)
	Property Get WindowState() As WdWindowState
	Property Let WindowState(ByVal RHS As WdWindowState)
	Property Get Active() As Boolean
	Property Get Index() As Long
	Property Get Visible() As Boolean
	Property Let Visible(ByVal RHS As Boolean)
	Property Get SourceName() As String
	Property Get SourcePath() As String
	Sub Activate()
	Function Edit(Optional ByRef PasswordTemplate As Variant, Optional ByRef WritePasswordDocument As Variant, Optional ByRef WritePasswordTemplate As Variant) As Document
	Sub Close()
	Sub ToggleRibbon()
End Class

Enum WdUpdateStyleListBehavior
	wdListBehaviorKeepPreviousPattern = 0
	wdListBehaviorAddBulletsNumbering = 1
End Enum

Enum WdApplyQuickStyleSets
	wdSessionStartSet = 1
	wdTemplateSet = 2
End Enum

Enum WdLigatures
	wdLigaturesNone = 0
	wdLigaturesStandard = 1
	wdLigaturesContextual = 2
	wdLigaturesHistorical = 4
	wdLigaturesDiscretional = 8
	wdLigaturesStandardContextual = 3
	wdLigaturesStandardHistorical = 5
	wdLigaturesContextualHistorical = 6
	wdLigaturesStandardDiscretional = 9
	wdLigaturesContextualDiscretional = 10
	wdLigaturesHistoricalDiscretional = 12
	wdLigaturesStandardContextualHistorical = 7
	wdLigaturesStandardContextualDiscretional = 11
	wdLigaturesStandardHistoricalDiscretional = 13
	wdLigaturesContextualHistoricalDiscretional = 14
	wdLigaturesAll = 15
End Enum

Enum WdNumberForm
	wdNumberFormDefault = 0
	wdNumberFormLining = 1
	wdNumberFormOldStyle = 2
End Enum

Enum WdNumberSpacing
	wdNumberSpacingDefault = 0
	wdNumberSpacingProportional = 1
	wdNumberSpacingTabular = 2
End Enum

Enum WdStylisticSet
	wdStylisticSetDefault = 0
	wdStylisticSet01 = 1
	wdStylisticSet02 = 2
	wdStylisticSet03 = 4
	wdStylisticSet04 = 8
	wdStylisticSet05 = 16
	wdStylisticSet06 = 32
	wdStylisticSet07 = 64
	wdStylisticSet08 = 128
	wdStylisticSet09 = 256
	wdStylisticSet10 = 512
	wdStylisticSet11 = 1024
	wdStylisticSet12 = 2048
	wdStylisticSet13 = 4096
	wdStylisticSet14 = 8192
	wdStylisticSet15 = 16384
	wdStylisticSet16 = 32768
	wdStylisticSet17 = 65536
	wdStylisticSet18 = 131072
	wdStylisticSet19 = 262144
	wdStylisticSet20 = 524288
End Enum

Enum WdSpanishSpeller
	wdSpanishTuteoOnly = 0
	wdSpanishTuteoAndVoseo = 1
	wdSpanishVoseoOnly = 2
End Enum

Enum WdLockType
	wdLockNone = 0
	wdLockReservation = 1
	wdLockEphemeral = 2
	wdLockChanged = 3
End Enum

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

Enum WdCompatibilityMode
	wdWord2003 = 11
	wdWord2007 = 12
	wdWord2010 = 14
	wdWord2013 = 15
	wdCurrent = 65535
End Enum

Enum WdProtectedViewCloseReason
	wdProtectedViewCloseNormal = 0
	wdProtectedViewCloseEdit = 1
	wdProtectedViewCloseForced = 2
End Enum

Enum WdPortugueseReform
	wdPortuguesePreReform = 1
	wdPortuguesePostReform = 2
	wdPortugueseBoth = 3
End Enum

Class RepeatingSectionItemColl
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get [_NewEnum]() As Any
	Property Get Count() As Long
	Function Item(ByVal Index As Long) As RepeatingSectionItem
	Attribute Item.VB_UserMemId = 0
End Class

Class RepeatingSectionItem
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Creator() As Long
	Property Get Parent() As Object
	Property Get Range() As Range
	Function InsertItemBefore() As RepeatingSectionItem
	Function InsertItemAfter() As RepeatingSectionItem
	Sub Delete()
End Class

Class FullSeriesCollection
	Attribute Lib_Closed = True
	Property Get Parent() As Object
	Property Get Count() As Long
	Function Item(ByVal Index As Variant) As Series
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Variant) As Series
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
	Attribute Item.VB_UserMemId = 0
	Function [_NewEnum]() As Any
	Property Get Application() As Object
	Property Get Creator() As Long
	Function [_Default](ByVal Index As Variant) As ChartCategory
End Class

Class Broadcast
	Attribute Lib_Closed = True
	Property Get Application() As Application
	Property Get Parent() As Object
	Property Get AttendeeUrl() As String
	Property Get State() As Office.MsoBroadcastState
	Property Get Capabilities() As Long
	Property Get PresenterServiceUrl() As String
	Property Get SessionID() As String
	Sub Start(ByVal serverUrl As String)
	Sub Pause()
	Sub Resume()
	Sub End()
	Sub AddMeetingNotes(ByVal notesUrl As String, ByVal notesWacUrl As String)
End Class

Class RevisionsFilter
	Attribute Lib_Closed = True
	Property Get View() As WdRevisionsView
	Property Let View(ByVal RHS As WdRevisionsView)
	Property Get Markup() As WdRevisionsMarkup
	Property Let Markup(ByVal RHS As WdRevisionsMarkup)
	Property Get Reviewers() As Reviewers
	Sub ToggleShowAllReviewers()
End Class

Enum WdContentControlAppearance
	wdContentControlBoundingBox = 0
	wdContentControlTags = 1
	wdContentControlHidden = 2
End Enum

Enum WdContentControlLevel
	wdContentControlLevelInline = 0
	wdContentControlLevelParagraph = 1
	wdContentControlLevelRow = 2
	wdContentControlLevelCell = 3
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

Enum WdPageColor
	wdPageColorNone = 0
	wdPageColorSepia = 1
	wdPageColorInverse = 2
End Enum

Enum WdColumnWidth
	wdColumnWidthNarrow = 1
	wdColumnWidthDefault = 2
	wdColumnWidthWide = 3
End Enum

Enum WdRevisionsMarkup
	wdRevisionsMarkupNone = 0
	wdRevisionsMarkupSimple = 1
	wdRevisionsMarkupAll = 2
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

Enum WdPageMovementType
	wdVertical = 1
	wdSideToSide = 2
End Enum

Class Model3DFormat
	Attribute Lib_Closed = True
	Property Get Application() As Application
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
