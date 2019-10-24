<script RunAt="Server" Language="VBScript">
'--------------------------------------------------------------------
' ChartFX Internet Include File
'
' (c) 1999-2004 Sofware FX, Inc.  All Rights Reserved.
'
'
' ChartFX 6.2 Main Include File for VBScript/JScript
'
'--------------------------------------------------------------------

' DashStyle
Const DashStyle_Solid = 0
Const DashStyle_Dash = 1
Const DashStyle_Dot = 2
Const DashStyle_DashDot = 3
Const DashStyle_DashDotDot = 4

' FontStyle
Const FontStyle_Regular = 0
Const FontStyle_Bold = 1
Const FontStyle_Italic = 2
Const FontStyle_Underline = 4
Const FontStyle_Strikeout = 8

' StringAlignment
Const StringAlignment_Near = 0
Const StringAlignment_Center = 1
Const StringAlignment_Far = 2

' HatchStyle
Const HatchStyle_BackwardDiagonal = 3
Const HatchStyle_Cross = 4
Const HatchStyle_DarkDownwardDiagonal = 20
Const HatchStyle_DarkHorizontal = 29
Const HatchStyle_DarkUpwardDiagonal = 21
Const HatchStyle_DarkVertical = 28
Const HatchStyle_DashedDownwardDiagonal = 30
Const HatchStyle_DashedHorizontal = 32
Const HatchStyle_DashedUpwardDiagonal = 31
Const HatchStyle_DashedVertical = 33
Const HatchStyle_DiagonalBrick = 38
Const HatchStyle_DiagonalCross = 5
Const HatchStyle_Divot = 42
Const HatchStyle_DottedDiamond = 44
Const HatchStyle_DottedGrid = 43
Const HatchStyle_ForwardDiagonal = 2
Const HatchStyle_Horizontal = 0
Const HatchStyle_HorizontalBrick = 39
Const HatchStyle_LargeCheckerBoard = 50
Const HatchStyle_LargeConfetti = 35
Const HatchStyle_LargeGrid = 4
Const HatchStyle_LightDownwardDiagonal = 18
Const HatchStyle_LightHorizontal = 25
Const HatchStyle_LightUpwardDiagonal = 19
Const HatchStyle_LightVertical = 24
Const HatchStyle_Max = 4
Const HatchStyle_Min = 0
Const HatchStyle_NarrowHorizontal = 27
Const HatchStyle_NarrowVertical = 26
Const HatchStyle_OutlinedDiamond = 51
Const HatchStyle_Percent05 = 6
Const HatchStyle_Percent10 = 7
Const HatchStyle_Percent20 = 8
Const HatchStyle_Percent25 = 9
Const HatchStyle_Percent30 = 10
Const HatchStyle_Percent40 = 11
Const HatchStyle_Percent50 = 12 
Const HatchStyle_Percent60 = 13
Const HatchStyle_Percent70 = 14
Const HatchStyle_Percent75 = 15
Const HatchStyle_Percent80 = 16
Const HatchStyle_Percent90 = 17
Const HatchStyle_Plaid = 41
Const HatchStyle_Shingle = 45
Const HatchStyle_SmallCheckerBoard = 49
Const HatchStyle_SmallConfetti = 34
Const HatchStyle_SmallGrid = 48
Const HatchStyle_SolidDiamond = 52
Const HatchStyle_Sphere = 47
Const HatchStyle_Trellis = 46
Const HatchStyle_Vertical = 1
Const HatchStyle_Wave = 21
Const HatchStyle_Weave = 40
Const HatchStyle_WideDownwardDiagonal = 22
Const HatchStyle_WideUpwardDiagonal = 23
Const HatchStyle_ZigZag = 36

' AnchorStyles
Const AnchorStyles_None = 0
Const AnchorStyles_Top = 1
Const AnchorStyles_Bottom = 2
Const AnchorStyles_Left = 4
Const AnchorStyles_Right = 8

' DataElement
Const DataElement_YValue = 0
Const DataElement_XValue = 1
Const DataElement_IniValue = 2

' Gallery
Const Gallery_Lines = 1
Const Gallery_Bar = 2
Const Gallery_Area = 3
Const Gallery_Scatter = 4
Const Gallery_Pie = 5
Const Gallery_Step = 8
Const Gallery_HiLowClose = 9
Const Gallery_Radar = 11
Const Gallery_Cube = 12
Const Gallery_Bubble = 15
Const Gallery_OpenHiLowClose = 16
Const Gallery_Candlestick = 17
Const Gallery_Gantt = 20
Const Gallery_Curve = 6
Const Gallery_Pareto = 7
Const Gallery_Surface = 10
Const Gallery_Doughnut = 13
Const Gallery_Pyramid = 14
Const Gallery_Contour = 18
Const Gallery_CurveArea = 19

' Stacked
Const Stacked_No = 0
Const Stacked_Normal = 1
Const Stacked_Stacked100 = 2

' MarkerShape
Const MarkerShape_None = 0
Const MarkerShape_Rect = 1
Const MarkerShape_Circle = 2
Const MarkerShape_Triangle = 3
Const MarkerShape_Diamond = 4
Const MarkerShape_Marble = 5
Const MarkerShape_HorzLine = 6
Const MarkerShape_VertLine = 7
Const MarkerShape_Cross = 8
Const MarkerShape_InvertedTriangle = 9
Const MarkerShape_X = 10
Const MarkerShape_Picture = 11
Const MarkerShape_Many = 12

' COD
Const COD_Values = 1
Const COD_Constants = 2
Const COD_Colors = 3
Const COD_Stripes = 4
Const COD_IniValues = 5
Const COD_XValues = 6
Const COD_Titles = 8
Const COD_RealTime = 16
Const COD_RealTimeScroll = 48
Const COD_InsertPoints = 64
Const COD_AddPoints = 128
Const COD_NoAlloc = 256
Const COD_AllocHidden = 512
Const COD_Remove = 2048
Const COD_NoInvalidate = 4096
Const COD_ScrollLegend = 8192
Const COD_Unknown = -1
Const COD_Unchange = 0

' AxisFormat
Const AxisFormat_None = 0
Const AxisFormat_Number = 1
Const AxisFormat_Currency = 2
Const AxisFormat_Scientific = 3
Const AxisFormat_Percentage = 4
Const AxisFormat_Date = 5
Const AxisFormat_LongDate = 6
Const AxisFormat_Time = 7
Const AxisFormat_DateTime = 8

' DataType
Const DataType_Default = 0
Const DataType_Label = 1
Const DataType_Value = 2
Const DataType_XValue = 3
Const DataType_IniValue = 5
Const DataType_KeyLegend = 4
Const DataType_Series = 6
Const DataType_Point = 7
Const DataType_NotUsed = -2

' HitType
Const HitType_Background = 0
Const HitType_InsideArea = 1
Const HitType_Between = 2
Const HitType_Point = 3
Const HitType_Axis = 4
Const HitType_Title = 5
Const HitType_ConstantLine = 6
Const HitType_Stripe = 7
Const HitType_Drag = 8
Const HitType_CrossHair = 9
Const HitType_Zoom = 10
Const HitType_Scroll = 11
Const HitType_LegendBox = 12
Const HitType_DataEditor = 13
Const HitType_Other = 14
Const HitType_AxisSection = 15

' ChartGrid
Const ChartGrid_None = 0
Const ChartGrid_Horz = 1
Const ChartGrid_Vert = 2

' ClearDataFlag
Const ClearDataFlag_Data = 7
Const ClearDataFlag_Values = 1
Const ClearDataFlag_XValues = 2
Const ClearDataFlag_IniValues = 4
Const ClearDataFlag_Stripes = 8
Const ClearDataFlag_ConstantLines = 16
Const ClearDataFlag_ColorsAndPatterns = 32
Const ClearDataFlag_PerSeriesAttributes = 64
Const ClearDataFlag_Labels = 128
Const ClearDataFlag_Titles = 256
Const ClearDataFlag_Strings = 384
Const ClearDataFlag_Tools = 512
Const ClearDataFlag_Extensions = 1024
Const ClearDataFlag_Commands = 2048
Const ClearDataFlag_Fonts = 4096
Const ClearDataFlag_PerPointAttributes = 8192
Const ClearDataFlag_Other = 134217728
Const ClearDataFlag_AllData = 67108864

' DataStyle
Const DataStyle_NoMinMax = 8
Const DataStyle_Transpose = 16
Const DataStyle_UseBlobText = 32
Const DataStyle_KeepSerLeg = 64
Const DataStyle_KeepLegend = 128
Const DataStyle_AllocHidden = 256
Const DataStyle_ReadXValues = 512
Const DataStyle_ReadIniValues = 1024
Const DataStyle_DatesAsLabels = 2048
Const DataStyle_Default = 0

' AxisStyle
Const AxisStyle_HideText = 1
Const AxisStyle_Notify = 2
Const AxisStyle_Show2Levels = 4
Const AxisStyle_SingleLine = 8
Const AxisStyle_BreakZero = 32
Const AxisStyle_Hide = 64
Const AxisStyle_NotClipped = 128
Const AxisStyle_Interlaced = 256
Const AxisStyle_Centered = 512
Const AxisStyle_RotateText = 1024
Const AxisStyle_LongTick = 2048
Const AxisStyle_AutoScale = 4096
Const AxisStyle_ForceZero = 8192
Const AxisStyle_ShowEnds = 16384
Const AxisStyle_NoRoundStep = 32768
Const AxisStyle_IgnoreLabels = 65536
Const AxisStyle_GridFront = 131072
Const AxisStyle_Inverted = 262144
Const AxisStyle_DetectArea = 524288
Const AxisStyle_ShowIntermediateLogLabels = 1048576
Const AxisStyle_AutoMinorStep = 2097152
Const AxisStyle_AutoFirstLabel = 4194304
Const AxisStyle_AutoCenter = 8388608
Const AxisStyle_FixRightAligned = 16777216
Const AxisStyle_Default = 14694440

' TickMark
Const TickMark_None = 0
Const TickMark_Outside = 1
Const TickMark_Inside = 2
Const TickMark_Cross = 3

' DockArea
Const DockArea_Left = 0
Const DockArea_Top = 1
Const DockArea_Right = 2
Const DockArea_Bottom = 3

' YAxis
Const YAxis_Main = 0
Const YAxis_Secondary = 1

' AxisPosition
Const AxisPosition_Near = 0
Const AxisPosition_Center = 1
Const AxisPosition_Far = 2

' ImgMap
Const ImgMap_TitleTip = 1
Const ImgMap_MouseTip = 2
Const ImgMap_UrlTip = 4
Const ImgMap_Embedded = 8
Const ImgMap_HasUrls = 16
Const ImgMap_Event = 32
Const ImgMap_NoConnected = 64
Const ImgMap_EncodeTip = 128
Const ImgMap_ForceEvent = 256

' TitleFlag
Const TitleFlag_DrawingArea = 1
Const TitleFlag_Hidden = 2
Const TitleFlag_ExcludeFromBorder = 4
Const TitleFlag_NoChangeDockArea = 8
Const TitleFlag_FixInverted = 16
Const TitleFlag_HiddenByBorder = 32768

' PersonalizedFlags
Const PersonalizedFlags_None = 0
Const PersonalizedFlags_AutoLoad = 1
Const PersonalizedFlags_AutoSave = 2
Const PersonalizedFlags_EnableRestore = 4
Const PersonalizedFlags_ServerSide = 8

' Interlaced
Const Interlaced_None = 0
Const Interlaced_Horizontal = 1
Const Interlaced_Vertical = 2

' Shadows
Const Shadows_None = 0
Const Shadows_Fixed = 1
Const Shadows_Realistic = 2

' ChartType
Const ChartType_ColorLine = 1
Const ChartType_PaintMarker = 2
Const ChartType_Show3D = 256
Const ChartType_Horz = 512
Const ChartType_Tool = 1024
Const ChartType_Palette = 2048
Const ChartType_Legend = 4096
Const ChartType_HideSeries = 8192
Const ChartType_UserLegend = 16384
Const ChartType_EachBar = 65536
Const ChartType_Cluster = 131072
Const ChartType_Editor = 262144
Const ChartType_DlgGray = 524288
Const ChartType_Pattern = 1048576
Const ChartType_PointLabels = 2097152
Const ChartType_Menu = 4194304
Const ChartType_InternalBorder = 33554432
Const ChartType_NoBorders = 67108864
Const ChartType_PieValues = 134217728
Const ChartType_TrackMouse = 268435456
Const ChartType_EvenSpacing = 536870912
Const ChartType_SerLegend = 1073741824
Const ChartType_Default = 524289
Const ChartType_Global = 1885298432
Const ChartType_ShowData = 262144
Const ChartType_ShowValues = 2097152

' ChartStyle
Const ChartStyle_Tips = 1
Const ChartStyle_MenusOnDemand = 2
Const ChartStyle_AllowDrag = 4
Const ChartStyle_Scrollbars = 8
Const ChartStyle_ChangeStep = 256
Const ChartStyle_Gallery = 1024
Const ChartStyle_Multitype = 2048
Const ChartStyle_Change3D = 8192
Const ChartStyle_Scale = 131072
Const ChartStyle_Titles = 262144
Const ChartStyle_Fonts = 524288
Const ChartStyle_Editable = 1048576
Const ChartStyle_FileExport = 2097152
Const ChartStyle_FileImport = 4194304
Const ChartStyle_Scrollable = 8388608
Const ChartStyle_Printable = 16777216
Const ChartStyle_Change3DView = 33554432
Const ChartStyle_Grid = 67108864
Const ChartStyle_Resizeable = 134217728
Const ChartStyle_Copy = 536870912
Const ChartStyle_Closeable = 1073741824
Const ChartStyle_Logscale = 268435456
Const ChartStyle_All = 2147483647
Const ChartStyle_Default = 2139095035

' ChartTypeEx
Const ChartTypeEx_DoubleBuffer = 2
Const ChartTypeEx_NoLegInvalidate = 8
Const ChartTypeEx_ActMinMax = 16
Const ChartTypeEx_NoTitleShadow = 32
Const ChartTypeEx_CreateLegends = 64
Const ChartTypeEx_NoCross = 128
Const ChartTypeEx_OnlyChart = 512
Const ChartTypeEx_Plain2DAxis = 1024
Const ChartTypeEx_SidebySide = 2048
Const ChartTypeEx_Monochrome = 4096
Const ChartTypeEx_UsePalette = 8192
Const ChartTypeEx_GetTipDrag = 16384
Const ChartTypeEx_MergePalette = 32768
Const ChartTypeEx_RandomFixed = 65536
Const ChartTypeEx_Default = 8322

' ChartStyleEx
Const ChartStyleEx_NoSeparate = 1
Const ChartStyleEx_NoLastPage = 2
Const ChartStyleEx_Win95Top = 4
Const ChartStyleEx_ChildDestroy = 8
Const ChartStyleEx_ExportXValues = 16
Const ChartStyleEx_FastLegends = 32

' RealTimeStyle
Const RealTimeStyle_Default = 0
Const RealTimeStyle_LoopPos = 1
Const RealTimeStyle_NoWaitArrow = 2

' AxisItem
Const AxisItem_Y = 0
Const AxisItem_Y2 = 1
Const AxisItem_X = 2
Const AxisItem_X2 = 3

' AxesStyle
Const AxesStyle_None = 0
Const AxesStyle_Frame3D = 1
Const AxesStyle_Math = 2
Const AxesStyle_FlatFrame = 3

' ToolAlignment
Const ToolAlignment_Spread = 0
Const ToolAlignment_Near = 1
Const ToolAlignment_Center = 2
Const ToolAlignment_Far = 3

' ConstantFlag
Const ConstantFlag_Default = 0
Const ConstantFlag_HideText = 1
Const ConstantFlag_Hide = 2
Const ConstantFlag_BackOnly = 8
Const ConstantFlag_ColorText = 16
Const ConstantFlag_HideLine = 32
Const ConstantFlag_OutsideText = 64
Const ConstantFlag_ShowValue = 128
Const ConstantFlag_AxisClip = 256

' LabelAlign
Const LabelAlign_Left = 1
Const LabelAlign_Center = 2
Const LabelAlign_Right = 4
Const LabelAlign_Top = 16
Const LabelAlign_VCenter = 32
Const LabelAlign_Bottom = 64

' Scheme
Const Scheme_Solid = 0
Const Scheme_BWPattern = 1
Const Scheme_Pattern = 2
Const Scheme_Gradient = 3

' Shadow
Const Shadow_None = 0
Const Shadow_Fixed = 1
Const Shadow_Realistic = 2

' LegendBoxFlag
Const LegendBoxFlag_WordBreak = 1
Const LegendBoxFlag_SkipEmpty = 2
Const LegendBoxFlag_ShowMenu = 4
Const LegendBoxFlag_RightAlign = 16
Const LegendBoxFlag_NoColor = 32
Const LegendBoxFlag_Inverted = 64
Const LegendBoxFlag_Default = 4

' FileMask
Const FileMask_General = 1
Const FileMask_Fonts = 2
Const FileMask_Scale = 4
Const FileMask_Titles = 8
Const FileMask_Multi = 16
Const FileMask_Colors = 32
Const FileMask_Labels = 64
Const FileMask_SizeData = 128
Const FileMask_Data = 256
Const FileMask_Elements = 512
Const FileMask_Tools = 1024
Const FileMask_Extensions = 2048
Const FileMask_PrinterInfo = 4096
Const FileMask_Pictures = 8192
Const FileMask_Template = 35
Const FileMask_License = 16384
Const FileMask_Internet = 32768
Const FileMask_All = 65535
Const FileMask_DataBind = 65536
Const FileMask_ReuseExtensions = 131072

' Hlc
Const Hlc_Low = 0
Const Hlc_Close = 1
Const Hlc_High = 2

' Ohlc
Const Ohlc_Low = 0
Const Ohlc_Open = 1
Const Ohlc_Close = 2
Const Ohlc_High = 3

' ImageMode
Const ImageMode_Stretch = 0
Const ImageMode_Clipped = 1
Const ImageMode_Tile = 2
Const ImageMode_Center = 3
Const ImageMode_Watermark = 4

' CommandID
Const CommandID_First = 29440
Const CommandID_Last = 29951
Const CommandID_ReservedFirst = 29952
Const CommandID_ReservedLast = 30207
Const CommandID_ImportFile = 29440
Const CommandID_ExportFile = 29441
Const CommandID_Print = 29442
Const CommandID_PrintDialog = 29443
Const CommandID_PageSetup = 29444
Const CommandID_Show3D = 29445
Const CommandID_Rotate = 29446
Const CommandID_Cluster = 29447
Const CommandID_Zoom = 29448
Const CommandID_Options = 29449
Const CommandID_EditTitle = 29450
Const CommandID_HelpSearch = 29451
Const CommandID_About = 29452
Const CommandID_Legend = 29453
Const CommandID_SeriesLegend = 29454
Const CommandID_DataEditor = 29455
Const CommandID_ToolBar = 29456
Const CommandID_MenuBar = 29457
Const CommandID_UserLegend = 29458
Const CommandID_SmartLegendBox = 29459
Const CommandID_ExportClipboard = 29460
Const CommandID_Tools = 29461
Const CommandID_ColorCombo = 29462
Const CommandID_Separator = 29463
Const CommandID_ExportBitmap = 29464
Const CommandID_ExportMetafile = 29465
Const CommandID_ExportData = 29466
Const CommandID_HelpContents = 29467
Const CommandID_Font = 29468
Const CommandID_PointLabels = 29469
Const CommandID_Gallery = 29470
Const CommandID_Color = 29471
Const CommandID_TextColor = 29472
Const CommandID_File = 29473
Const CommandID_View = 29474
Const CommandID_Help = 29475
Const CommandID_ContextMenuSeries = 29476
Const CommandID_ContextMenuBack = 29477
Const CommandID_ContextMenuAxis = 29478
Const CommandID_ContextMenuTitle = 29479
Const CommandID_ContextMenuBar = 29480
Const CommandID_Toolbars = 29481
Const CommandID_ContextMenuConstantLine = 29482
Const CommandID_ContextMenuStripe = 29483
Const CommandID_Line = 29484
Const CommandID_Bar = 29485
Const CommandID_Area = 29486
Const CommandID_Scatter = 29487
Const CommandID_Pie = 29488
Const CommandID_Curve = 29489
Const CommandID_Pareto = 29490
Const CommandID_Step = 29491
Const CommandID_HiLowClose = 29492
Const CommandID_Surface = 29493
Const CommandID_Radar = 29494
Const CommandID_Cube = 29495
Const CommandID_Doughnut = 29496
Const CommandID_Pyramid = 29497
Const CommandID_Bubble = 29498
Const CommandID_OpenHiLowClose = 29499
Const CommandID_Candlestick = 29500
Const CommandID_Contour = 29501
Const CommandID_CurveArea = 29502
Const CommandID_Gantt = 29503
Const CommandID_StackedNo = 29504
Const CommandID_Stacked = 29505
Const CommandID_Stacked100 = 29506
Const CommandID_AxesNone = 29507
Const CommandID_Axes3DFrame = 29508
Const CommandID_AxesMath = 29509
Const CommandID_AxesFlatFrame = 29510
Const CommandID_SchemeSolid = 29511
Const CommandID_SchemeBWPattern = 29512
Const CommandID_SchemeColorPattern = 29513
Const CommandID_SchemeGradient = 29514
Const CommandID_ColorSelector = 29515
Const CommandID_PersonalizedOptions = 29516
Const CommandID_LoadPersonalized = 29517
Const CommandID_SavePersonalized = 29518
Const CommandID_ResetDefaults = 29519
Const CommandID_Smooth = 29520
Const CommandID_PaletteSelector = 29521
Const CommandID_RotateY = 29522
Const CommandID_RotateX = 29523
Const CommandID_View3D = 29524
Const CommandID_AxesSettings = 29525
Const CommandID_AxisGrid = 29526
Const CommandID_AxisInterlaced = 29527
Const CommandID_AxisVisible = 29528
Const CommandID_AxisShowLabels = 29529
Const CommandID_AxisVertical = 29530
Const CommandID_Axis2Levels = 29531
Const CommandID_AxisXGrid = 29532
Const CommandID_AxisXInterlaced = 29533
Const CommandID_AxisXVisible = 29534
Const CommandID_AxisXShowLabels = 29535
Const CommandID_AxisXVertical = 29536
Const CommandID_AxisX2Levels = 29537
Const CommandID_AxesOptionsDlg = 29538
Const CommandID_GalleryLite = 29539
Const CommandID_AxesYAxisTitle = 29540
Const CommandID_AxesXAxisTitle = 29541
Const CommandID_ContextMenuTool = 29542
Const CommandID_ToolLeft = 29543
Const CommandID_ToolTop = 29544
Const CommandID_ToolRight = 29545
Const CommandID_ToolBottom = 29546
Const CommandID_PrintPreview = 29547
Const CommandID_ShowText = 29548
Const CommandID_Apply = 29696

' Orientation
Const Orientation_Default = 0
Const Orientation_Portrait = 1
Const Orientation_Landscape = 2

' PaintFlags
Const PaintFlags_Normal = 0
Const PaintFlags_Print = 2
Const PaintFlags_Background = 4
Const PaintFlags_Border = 128
Const PaintFlags_Metafile = 2048

' BorderEffect
Const BorderEffect_None = 0
Const BorderEffect_Raised = 1
Const BorderEffect_Light = 2
Const BorderEffect_Dark = 3
Const BorderEffect_Opposite = 4
Const BorderEffect_Shadow = 5

' HighlightData
Const HighlightData_None = 0
Const HighlightData_Auto = 1
Const HighlightData_Marker = 2
Const HighlightData_Series = 4

' ExplodingMode
Const ExplodingMode_None = 0
Const ExplodingMode_All = 1
Const ExplodingMode_First = 2
Const ExplodingMode_Last = 3

' SmoothFlags
Const SmoothFlags_None = 0
Const SmoothFlags_Fill = 1
Const SmoothFlags_Border = 2
Const SmoothFlags_Text = 4
Const SmoothFlags_TextSystem = 8

' ToolBorder
Const ToolBorder_None = 0
Const ToolBorder_External = 1
Const ToolBorder_Internal = 2

' CommandPaintStyle
Const CommandPaintStyle_Faded = 1
Const CommandPaintStyle_Alpha = 2

' Docked
Const Docked_Top = 256
Const Docked_Left = 513
Const Docked_Bottom = 258
Const Docked_Right = 515

' CommandState
Const CommandState_Checked = 1
Const CommandState_Disabled = 2
Const CommandState_MenuTitle = 4
Const CommandState_Dirty = 8
Const CommandState_SelectorList = 16
Const CommandState_DirtyList = 32

' CommandStyle
Const CommandStyle_TwoState = 1
Const CommandStyle_Group = 2
Const CommandStyle_Head = 4
Const CommandStyle_GroupHead = 6
Const CommandStyle_Selector = 8
Const CommandStyle_PreferImage = 16
Const CommandStyle_OwnerDraw = 32
Const CommandStyle_ChildImage = 64
Const CommandStyle_VirtualList = 128
Const CommandStyle_SmartList = 256
Const CommandStyle_ShowTextOnly = 512
Const CommandStyle_SelectorChild = 1024
Const CommandStyle_Transposed = 2048

' BorderType
Const BorderType_None = 0
Const BorderType_Color = 1
Const BorderType_Dark = 2
Const BorderType_Light = 3
Const BorderType_SunkenOuter = 4
Const BorderType_SunkenInner = 5
Const BorderType_RaisedOuter = 6
Const BorderType_RaisedInner = 7
Const BorderType_Raised = 8
Const BorderType_Etched = 9
Const BorderType_Bump = 10
Const BorderType_Sunken = 11

' URLFlag
Const URLFlag_Jump = 0
Const URLFlag_Reload = 1

' PersonalizedAction
Const PersonalizedAction_Save = 0
Const PersonalizedAction_Load = 1
Const PersonalizedAction_Reset = 2

' FileFormat
Const FileFormat_Binary = 0
Const FileFormat_BinaryTemplate = 1
Const FileFormat_XML = 2
Const FileFormat_Text = 3
Const FileFormat_Bitmap = 4
Const FileFormat_Metafile = 5
Const FileFormat_Jpeg = 6
Const FileFormat_Png = 7
Const FileFormat_External = 8

' ClientEvents
Const ClientEvents_MouseMove = 1
Const ClientEvents_MouseAction = 2
Const ClientEvents_PaintGeneral = 4
Const ClientEvents_PaintMarker = 8
Const ClientEvents_LabelMultiple = 16
Const ClientEvents_Command = 32
Const ClientEvents_UserAction = 64
Const ClientEvents_ToolTip = 128

' HighlightSpeed
Const HighlightSpeed_Fast = 1
Const HighlightSpeed_Normal = 2
Const HighlightSpeed_Slow = 3

' AttachOperation
Const AttachOperation_PhysicalToLogical = 0
Const AttachOperation_LogicalToPhysical = 1

' SpecialCommand
Const SpecialCommand_Toolbars = 0

' ContainerFlags
Const ContainerFlags_Designer = 1
Const ContainerFlags_Runtime = 2
Const ContainerFlags_Server = 4

' IPaintXMethod
Const IPaintXMethod_PaintBackground = 0
Const IPaintXMethod_PaintBefore = 1
Const IPaintXMethod_PaintAfter = 2
Const IPaintXMethod_PaintRecalc = 3

' IMouseXMethod
Const IMouseXMethod_MouseDown = 0
Const IMouseXMethod_MouseUp = 1
Const IMouseXMethod_MouseMove = 2

' IKeyboardXMethod
Const IKeyboardXMethod_KeyDown = 0
Const IKeyboardXMethod_KeyUp = 1
Const IKeyboardXMethod_SetFocus = 2

' IDataXMethod
Const IDataXMethod_DataChanged = 0

Const Chart_Hidden = 1E+108

'--------------------------------------------------------------------
' Utility functions

' RGB is not defined in JavaScript
Function CHART_RGB (r,g,b)
    CHART_RGB = (b * &H10000) + (g * &H100) + r
End Function

Function CHART_ALPHA(a)
    ' Note that to be compatible with standard OLE COLORREFS we use the inverse alpha (0 = opaque)
    If (a >= 255) Then
        a = 127
    Else
        a = Int(a/2)
    End If
    CHART_ALPHA = 127-a
End Function

Function CHART_ARGB (a,r,g,b)
    CHART_ARGB = (CHART_ALPHA(a) * &H1000000) + (b * &H10000) + (g * &H100) + r
End Function

Function CHART_ARGB2 (a,clr)
    CHART_ARGB2 = (CHART_ALPHA(a) * &H1000000) + (clr And &H00FFFFFF)
End Function

Const Color_Transparent = 2130706432

</script>
