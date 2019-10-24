Attribute VB_Name = "SFE220"
'************************************************************************
'*  モジュール名  : SFE220
'*  機能概要      : 見積ＣＳＶ編集Excelマクロのモジュール
'*  備考          :
'*  更新履歴      : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
'テンプレートシート名
Const TEMPLATE_SHEET_NAME = "Template"
'トグルボタンのテキスト
Const TOGGLE_BUTTON_TEXT_CLOSE = "ヘッダを" & vbCrLf & "閉じる"
Const TOGGLE_BUTTON_TEXT_OPEN = "ヘッダを" & vbCrLf & "表示する"
'パスワード
Const PROTECT_PASSWORD = "aspitH24"
'シート名（計算式設定）のセル座標
Const ADDRESS_SHEET_NAME = "D2"
'見積書番号（値）のセル座標
Const ADDRESS_MITSUMORI_NO_VALUE = "D4"
'見積書番号（表示用）のセル座標
Const ADDRESS_MITSUMORI_NO_TEXT = "D7"


'************************************************************************
'*  関数名    : Sub asPreAction
'*  機能概要  : 処理開始前処理
'*  引数      : なし
'*  備考      : 管理用の３シートをマクロのみ許容の形式でシート保護する
'*  更新履歴  : Rev 12.12.14 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Private Sub asPreAction()
'    ControlSheet.Protect Password:=PROTECT_PASSWORD, UserInterfaceOnly:=True
'    TemplateSheet.Protect Password:=PROTECT_PASSWORD, UserInterfaceOnly:=True
    TempText.Protect Password:=PROTECT_PASSWORD, UserInterfaceOnly:=True
    TypeDefSheet.Protect Password:=PROTECT_PASSWORD, UserInterfaceOnly:=True
    TemplateSheet.Visible = xlSheetVeryHidden
    TempText.Visible = xlSheetVeryHidden
    TypeDefSheet.Visible = xlSheetVeryHidden
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_CreateNew
'*  機能概要  : 新規手入力ボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.12.14 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Sub asClickAction_CreateNew()
    Dim xUploadFormat As New UploadFormat
    Dim xSheetName As String
    Dim xSheet As Worksheet
    Call asPreAction
    'テンプレートシートをシート名「NEW」で複写・ヘッダー項目値をセット
    Application.ScreenUpdating = False
    xSheetName = "NEW"
    xSheetName = afCopyTemplateSheet(xSheetName)
    Set xSheet = afOpenSheetAndSetProtect(xSheetName)
    Call xUploadFormat.asPutHeaderValuesToSheet(xSheet)
    xSheet.Range(ADDRESS_MITSUMORI_NO_TEXT).Value = "NEW"
    Set xUploadFormat = Nothing
    Application.ScreenUpdating = True
    xSheet.Activate
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_InputCsvFile
'*  機能概要  : CSVファイル取込ボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Sub asClickAction_InputCsvFile()
    Dim xCsvFilePath As Variant
    Call asPreAction
    
    MsgBox "取り込むCSVファイルを選択してください。"
    If ControlSheet.Range("D23").Value <> "" Then
        If Dir(ControlSheet.Range("D23").Value, vbDirectory) <> "" Then
            ChDrive Left(ControlSheet.Range("D23").Value, 2)
            ChDir ControlSheet.Range("D23").Value
        Else
            ChDrive Left(ThisWorkbook.Path, 2)
            ChDir ThisWorkbook.Path
        End If
    Else
        ChDrive Left(ThisWorkbook.Path, 2)
        ChDir ThisWorkbook.Path
    End If
    xCsvFilePath = Application.GetOpenFilename(FileFilter:="CSVファイル(*.csv),*.csv", _
                                               Title:="CSVファイルの選択")
    If xCsvFilePath = False Then
        Exit Sub
    End If
    ControlSheet.Range("D23").Value = Left(xCsvFilePath, InStrRev(xCsvFilePath, "\"))
    If afLoadCsv(xCsvFilePath, True) Then
        MsgBox "CSVファイルを取り込みました。"
    End If
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_Validate
'*  機能概要  : 全データチェックボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Sub asClickAction_ValidateAll()
    Call afValidateAll
End Sub

Private Function afValidateAll() As Boolean
    Dim xMitsumoriValidator As New MitsumoriValidator
    afValidateAll = False
    
    Dim xFirstSheet As Worksheet
    Dim xSheet As Worksheet
    Call asPreAction
    
    Application.ScreenUpdating = True
    ControlSheet.Range("H6").Value = "データチェック中..."
    
    Set xFirstSheet = Nothing
    For Each xSheet In Worksheets
        'xSheet.Protect Password:=PROTECT_PASSWORD, UserInterfaceOnly:=True, AllowInsertingRows:=True, AllowDeletingRows:=True
        If xSheet.Name = ControlSheet.Name Then
            '表紙は処理しない
        ElseIf xSheet.Name = TemplateSheet.Name Then
            'テンプレートも処理しない
        ElseIf xSheet.Name = TempText.Name Then
            '作業用シートも処理しない
        ElseIf xSheet.Name = TypeDefSheet.Name Then
            '型定義シートも処理しない
        Else
            If xFirstSheet Is Nothing Then
                Set xFirstSheet = xSheet
            End If
            '入力チェック実施
            ControlSheet.Range("H7").Value = "シート：" & xSheet.Name
            If Not (xMitsumoriValidator.ValidateSheet(xSheet, xFirstSheet)) Then
                Set xMitsumoriValidator = Nothing
                ControlSheet.Range("H6").Value = ""
                ControlSheet.Range("H7").Value = ""
                Exit Function
            End If
        End If
    Next xSheet
    
    ControlSheet.Range("H6").Value = ""
    ControlSheet.Range("H7").Value = ""
    
    afValidateAll = True
End Function

'************************************************************************
'*  関数名    : Sub asClickAction_OutputCsvFile
'*  機能概要  : CSVファイル出力ボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Sub asClickAction_OutputCsvFile()
    Dim xShell As Variant
    Dim xInitialFileName As String
    Dim xOutputFolder As Object
    Dim xCsvFolderPath As String
    
    '全データチェック
    If Not (afValidateAll()) Then
        Exit Sub
    End If
    
    If ControlSheet.Range("D24").Value <> "" Then
        If Dir(ControlSheet.Range("D24").Value, vbDirectory) <> "" Then
            ChDrive Left(ControlSheet.Range("D24").Value, 2)
            ChDir ControlSheet.Range("D24").Value
            xCsvFolderPath = ControlSheet.Range("D24").Value
        Else
            ChDrive Left(ThisWorkbook.Path, 2)
            ChDir ThisWorkbook.Path
            xCsvFolderPath = ""
        End If
    Else
        ChDrive Left(ThisWorkbook.Path, 2)
        ChDir ThisWorkbook.Path
        xCsvFolderPath = ""
    End If
    If xCsvFolderPath = "" Then
        Set xShell = CreateObject("Shell.Application")
        Set xOutputFolder = xShell.BrowseForFolder(&O0, "保存先のフォルダを選択してください。", &H1 + &H10)
        If xOutputFolder Is Nothing Then
            Set xOutputFolder = Nothing
            Set xShell = Nothing
            Exit Sub
        End If
        On Error Resume Next
        xCsvFolderPath = xOutputFolder.Items.Item.Path
        If Err > 0 Then
            xCsvFolderPath = xOutputFolder.Self.Path
        End If
        Err.Clear
        On Error GoTo 0
        Set xOutputFolder = Nothing
        Set xShell = Nothing
    End If
    If Right(xCsvFolderPath, 1) <> "\" Then
        xCsvFolderPath = xCsvFolderPath & "\"
    End If
    ControlSheet.Range("D24").Value = xCsvFolderPath
    
    'ControlSheet.Protect Password:=PROTECT_PASSWORD, UserInterfaceOnly:=True
    If afWriteCsv(xCsvFolderPath) Then
        MsgBox "CSVデータを" & xCsvFolderPath & "配下に出力しました。"
    End If
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_DeleteData
'*  機能概要  : 取り込みデータのクリアボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Sub asClickAction_DeleteData()
    Dim xSheet As Worksheet
    Call asPreAction
    
    If MsgBox("全てのシートを削除します。よろしいですか？", vbYesNo) = vbYes Then
        For Each xSheet In Worksheets
            If xSheet.Name = ControlSheet.Name Then
                '表紙は処理しない
            ElseIf xSheet.Name = TemplateSheet.Name Then
                'テンプレートも処理しない
            ElseIf xSheet.Name = TempText.Name Then
                '作業用シートも処理しない
            ElseIf xSheet.Name = TypeDefSheet.Name Then
                '型定義シートも処理しない
            Else
                'シートを削除
                Application.DisplayAlerts = False
                xSheet.Delete
                Application.DisplayAlerts = True
            End If
        Next xSheet
    End If
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_AddRow
'*  機能概要  : 行追加ボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Sub asClickAction_AddRow()
    Dim xCsvFilePath As Variant
    MsgBox "取り込むCSVファイルを選択してください。"
    xCsvFilePath = Application.GetOpenFilename(FileFilter:="CSVファイル(*.csv),*.csv", _
                                               Title:="CSVファイルの選択")
    If xCsvFilePath = False Then
        Exit Sub
    End If
    If afLoadCsv(xCsvFilePath, False) Then
        MsgBox "CSVファイルを取り込みました。"
    End If
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_ToggleHeader
'*  機能概要  : トグルボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Sub asClickAction_ToggleHeader()
    Dim xSheet As Worksheet
    Dim xToggleButton As Button
    Dim xCurrentText As String
    Set xSheet = afOpenSheetAndSetProtect(ActiveSheet.Name)
    Set xToggleButton = xSheet.Shapes("トグルボタン").OLEFormat.Object
    xCurrentText = xToggleButton.Text
    If xCurrentText = TOGGLE_BUTTON_TEXT_CLOSE Then
        xToggleButton.Text = TOGGLE_BUTTON_TEXT_OPEN
        xSheet.Rows("8:29").EntireRow.Hidden = True
    Else
        xToggleButton.Text = TOGGLE_BUTTON_TEXT_CLOSE
        xSheet.Rows("8:29").EntireRow.Hidden = False
    End If
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_Clear
'*  機能概要  : 明細行クリアボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Sub asClickAction_Clear()
    Dim xMitsumoriValidator As New MitsumoriValidator
    Dim xSheet As Worksheet
    Set xSheet = afOpenSheetAndSetProtect(ActiveSheet.Name)
    Call xMitsumoriValidator.ClearMeisai(xSheet)
    Set xMitsumoriValidator = Nothing
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_Validate
'*  機能概要  : データチェックボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Sub asClickAction_Validate()
    Dim xMitsumoriValidator As New MitsumoriValidator
    Dim xFirstSheet As Worksheet
    Dim xSheet As Worksheet
    
    Set xFirstSheet = TemplateSheet
    For Each xSheet In Worksheets
        If xSheet.Name = ControlSheet.Name Then
        ElseIf xSheet.Name = TemplateSheet.Name Then
        ElseIf xSheet.Name = TempText.Name Then
        ElseIf xSheet.Name = TypeDefSheet.Name Then
        Else
            Set xFirstSheet = xSheet
            Exit For
        End If
    Next xSheet
    Set xSheet = afOpenSheetAndSetProtect(ActiveSheet.Name)
    If xMitsumoriValidator.ValidateSheet(xSheet, xFirstSheet) Then
        MsgBox "データは正常です" & vbNewLine & "（得意先コードなどはアップロード時にマスタチェックされます）"
    End If
    Set xMitsumoriValidator = Nothing
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_Option新規
'*  機能概要  : 新規オプションボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Sub asClickAction_Option新規()
    Dim xSheet As Worksheet
    Set xSheet = afOpenSheetAndSetProtect(ActiveSheet.Name)
    xSheet.Range(ADDRESS_MITSUMORI_NO_TEXT).Value = "NEW"
End Sub

'************************************************************************
'*  関数名    : Sub asClickAction_Option更新
'*  機能概要  : 更新オプションボタン押下時の処理
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Sub asClickAction_Option更新()
    Dim xSheet As Worksheet
    Set xSheet = afOpenSheetAndSetProtect(ActiveSheet.Name)
    xSheet.Range(ADDRESS_MITSUMORI_NO_TEXT).Value = ActiveSheet.Range(ADDRESS_MITSUMORI_NO_VALUE).Value
End Sub

'************************************************************************
'*  関数名    : Sub afLoadCsv
'*  機能概要  : CSVファイル取込処理
'*  引数      : ByVal vCsvFilePath : CSVファイルパス
'*            : ByVal vIsNew       : True:新規取り込み、False:行追加
'*  戻り値    : 正常時True
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Function afLoadCsv(ByVal vCsvFilePath As Variant, ByVal vIsNew As Boolean) As Boolean
    Dim xUploadFormat As New UploadFormat
    Dim xMitsumoriValidator As New MitsumoriValidator
    Dim xHomeSheet As Worksheet
    Dim xFileNo As Integer
    Dim xRowCount As Integer
    Dim xBufRow As String
    Dim xFormatType As Integer
    Dim xIsNewHeader As Boolean
    Dim xCsvArray() As String
    Dim xSheetName As String
    Dim xSheet As Worksheet
    Dim xRowIdx As Integer
    Dim xIdx As Integer
    
    afLoadCsv = False
    
    Set xHomeSheet = ActiveSheet
    
    Call asShowControlMessage("CSVファイル取り込み中...")
    Application.ScreenUpdating = False
    TempText.Columns("A:B").Delete Shift:=xlToLeft
    
    xFileNo = FreeFile
    xRowCount = 0
    Open vCsvFilePath For Input As #xFileNo 'CSVファイルをオープン
        If EOF(xFileNo) Then
            Close #xFileNo
            Set xMitsumoriValidator = Nothing
            Set xUploadFormat = Nothing
            xHomeSheet.Activate
            Call asHideControlMessage
            Application.ScreenUpdating = True
            MsgBox "データがありませんでした"
            Exit Function
        End If
        Do Until EOF(xFileNo)
            xRowCount = xRowCount + 1
            Line Input #xFileNo, xBufRow
            TempText.Range("A" & xRowCount).Value = xBufRow
        Loop
    Close #xFileNo
    
    If xRowCount < 2 Then
        Set xMitsumoriValidator = Nothing
        Set xUploadFormat = Nothing
        xHomeSheet.Activate
        Call asHideControlMessage
        Application.ScreenUpdating = True
        MsgBox "データがありませんでした"
        Exit Function
    End If
    
    '一行目を読み込んでフォーマット判定
    xFormatType = xUploadFormat.afGetFormatType(afParseForCsv(TempText.Range("A1").Value))
    If xFormatType = xUploadFormat.エラー Then
        Set xMitsumoriValidator = Nothing
        Set xUploadFormat = Nothing
        xHomeSheet.Activate
        Call asHideControlMessage
        Application.ScreenUpdating = True
        MsgBox "取り込めない形式のCSVファイルです"
        Exit Function
    End If
    
    For xIdx = 2 To xRowCount
        If vIsNew Then
            ControlSheet.Activate
            Application.ScreenUpdating = True
            Select Case xFormatType
            Case xUploadFormat.標準フォーマット
                Call asShowControlMessage("標準フォーマットとして読み込み中" & vbCrLf & "[" & (xIdx - 1) & "/" & (xRowCount - 1) & "]")
            Case xUploadFormat.互換フォーマット
                Call asShowControlMessage("互換フォーマットとして読み込み中" & vbCrLf & "[" & (xIdx - 1) & "/" & (xRowCount - 1) & "]")
            End Select
            Application.ScreenUpdating = False
        End If
        xCsvArray = afParseForCsv(TempText.Range("A" & xIdx).Value)
        'クラスに値を注入
        Select Case xFormatType
        Case xUploadFormat.標準フォーマット
            xUploadFormat.CsvArray = xCsvArray
            xIsNewHeader = xUploadFormat.IsNewHeader()
        Case xUploadFormat.互換フォーマット
            xUploadFormat.CsvArrayMeisai = xCsvArray
            xIsNewHeader = False
        End Select
        If vIsNew Then
            If xIsNewHeader Then
                'テンプレートシートを複写・ヘッダー項目値をセット
                xSheetName = xCsvArray(1)
                xSheetName = afCopyTemplateSheet(xSheetName)
                Set xSheet = afOpenSheetAndSetProtect(xSheetName)
                xRowIdx = 1
                Call xUploadFormat.asPutHeaderValuesToSheet(xSheet)
            ElseIf xSheetName = "" Then
                'テンプレートシートをシート名「NEW」で複写・ヘッダー項目値をセット
                xSheetName = "NEW"
                xSheetName = afCopyTemplateSheet(xSheetName)
                Set xSheet = afOpenSheetAndSetProtect(xSheetName)
                xRowIdx = 1
                Call xUploadFormat.asPutHeaderValuesToSheet(xSheet)
            End If
        Else
            If xSheetName = "" Then
                xSheetName = ActiveSheet.Name
                Set xSheet = afOpenSheetAndSetProtect(xSheetName)
                xRowIdx = xMitsumoriValidator.MeisaiCount(xSheet) + 1
            End If
        End If
        
        If xUploadFormat.ExistMeisai() Then
            '明細項目値をセット
            Call xUploadFormat.asPutMeisaiValuesToSheet(xSheet, xRowIdx)
            xRowIdx = xRowIdx + 1
        End If
    Next
    
    Set xMitsumoriValidator = Nothing
    Set xUploadFormat = Nothing
    xHomeSheet.Activate
    Call asHideControlMessage
    Application.ScreenUpdating = True
    
    afLoadCsv = True
    
End Function

'************************************************************************
'*  関数名    : Sub afWriteCsv
'*  機能概要  : CSVファイル出力処理
'*  引数      : ByVal vCsvFolderPath : CSV出力先フォルダパス
'*  戻り値    : 正常時True
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Function afWriteCsv(ByVal vCsvFolderPath As String) As Boolean
    Dim xCsvFileName As String
    Dim xUploadFormat As New UploadFormat
    Dim xMitsumoriValidator As New MitsumoriValidator
    Dim xTypeDefinition As New TypeDefinition
    Dim xSheetName As String
    Dim xSheet As Worksheet
    Dim xFileNo As Integer
    Dim xMeisaiCount As Integer
    Dim xTempCode As String
    Dim xRowIdx As Long
    Dim xRowIdx2 As Long
    Dim xRowIdx3 As Long
    Dim xRowCount As Long
    
    afWriteCsv = False
    
    Call asShowControlMessage("CSVファイル出力中...")
    Application.ScreenUpdating = False
    
    On Error Resume Next
    
    'シートとファイル名の対応リスト作成
    TempText.Columns("A:B").Delete Shift:=xlToLeft
    xRowIdx = 0
    For Each xSheet In Worksheets
        If xSheet.Name = ControlSheet.Name Then
            '表紙は処理しない
        ElseIf xSheet.Name = TemplateSheet.Name Then
            'テンプレートも処理しない
        ElseIf xSheet.Name = TempText.Name Then
            '作業用シートも処理しない
        ElseIf xSheet.Name = TypeDefSheet.Name Then
            '型定義シートも処理しない
        Else
            'シート名とファイル名を出力
            xRowIdx = xRowIdx + 1
            TempText.Range("A" & xRowIdx).Value = xSheet.Name
            xTempCode = "00000000"
            Select Case xSheet.Range("D9").Value
            Case xTypeDefinition.cfGetText("見積先", "1")   '得意先
                xTempCode = Right(xTempCode & xSheet.Range("D10").Value, 8)
            Case xTypeDefinition.cfGetText("見積先", "2")   '量販店
                xTempCode = Right(xTempCode & xSheet.Range("D10").Value, 4)
            End Select
            TempText.Range("B" & xRowIdx).Value = "見積アップロード用CSV" & Replace(FormatDateTime(Now, vbShortDate), "/", "") & xTempCode & ".csv"
        End If
    Next xSheet
    xRowCount = xRowIdx
    
    'シートとファイル名の対応リストを元に、順次CSV出力
    For xRowIdx = 1 To xRowCount
        xCsvFileName = TempText.Range("B" & xRowIdx).Value
        If xCsvFileName <> "" Then
            'CSVファイルを編集モードでオープン-----------------------------
            xFileNo = FreeFile
            Open vCsvFolderPath & xCsvFileName For Output As #xFileNo
            If Err.Number <> 0 Then
                MsgBox "ファイルの出力に失敗しました。" & vCsvFolderPath & xCsvFileName & "を開けません。"
                Set xTypeDefinition = Nothing
                Set xMitsumoriValidator = Nothing
                Set xUploadFormat = Nothing
                ControlSheet.Activate
                Call asHideControlMessage
                Application.ScreenUpdating = True
                Exit Function
            End If
            
            'ヘッダをファイル出力
            Write #xFileNo, xUploadFormat.HEADER_COLNAME(0), xUploadFormat.HEADER_COLNAME(1), xUploadFormat.HEADER_COLNAME(2), xUploadFormat.HEADER_COLNAME(3), xUploadFormat.HEADER_COLNAME(4), xUploadFormat.HEADER_COLNAME(5), xUploadFormat.HEADER_COLNAME(6), xUploadFormat.HEADER_COLNAME(7), xUploadFormat.HEADER_COLNAME(8), xUploadFormat.HEADER_COLNAME(9) _
                          , xUploadFormat.HEADER_COLNAME(10), xUploadFormat.HEADER_COLNAME(11), xUploadFormat.HEADER_COLNAME(12), xUploadFormat.HEADER_COLNAME(13), xUploadFormat.HEADER_COLNAME(14), xUploadFormat.HEADER_COLNAME(15), xUploadFormat.HEADER_COLNAME(16), xUploadFormat.HEADER_COLNAME(17), xUploadFormat.HEADER_COLNAME(18), xUploadFormat.HEADER_COLNAME(19), xUploadFormat.HEADER_COLNAME(20) _
                          , xUploadFormat.MEISAI_COLNAME(0), xUploadFormat.MEISAI_COLNAME(1), xUploadFormat.MEISAI_COLNAME(2), xUploadFormat.MEISAI_COLNAME(3), xUploadFormat.MEISAI_COLNAME(4), xUploadFormat.MEISAI_COLNAME(5), xUploadFormat.MEISAI_COLNAME(6), xUploadFormat.MEISAI_COLNAME(7), xUploadFormat.MEISAI_COLNAME(8), xUploadFormat.MEISAI_COLNAME(9) _
                          , xUploadFormat.MEISAI_COLNAME(10), xUploadFormat.MEISAI_COLNAME(11), xUploadFormat.MEISAI_COLNAME(12), xUploadFormat.MEISAI_COLNAME(13), xUploadFormat.MEISAI_COLNAME(14), xUploadFormat.MEISAI_COLNAME(15), xUploadFormat.MEISAI_COLNAME(16), xUploadFormat.MEISAI_COLNAME(17), xUploadFormat.MEISAI_COLNAME(18), xUploadFormat.MEISAI_COLNAME(19) _
                          , xUploadFormat.MEISAI_COLNAME(20), xUploadFormat.MEISAI_COLNAME(21), xUploadFormat.MEISAI_COLNAME(22), xUploadFormat.MEISAI_COLNAME(23), xUploadFormat.MEISAI_COLNAME(24), xUploadFormat.MEISAI_COLNAME(25), xUploadFormat.MEISAI_COLNAME(26), xUploadFormat.MEISAI_COLNAME(27), xUploadFormat.MEISAI_COLNAME(28), xUploadFormat.MEISAI_COLNAME(29) _
                          , xUploadFormat.MEISAI_COLNAME(30), xUploadFormat.MEISAI_COLNAME(31), xUploadFormat.MEISAI_COLNAME(32), xUploadFormat.MEISAI_COLNAME(33), xUploadFormat.MEISAI_COLNAME(34), xUploadFormat.MEISAI_COLNAME(35), xUploadFormat.MEISAI_COLNAME(36), xUploadFormat.MEISAI_COLNAME(37), xUploadFormat.MEISAI_COLNAME(38), xUploadFormat.MEISAI_COLNAME(39) _
                          , xUploadFormat.MEISAI_COLNAME(40), xUploadFormat.MEISAI_COLNAME(41), xUploadFormat.MEISAI_COLNAME(42), xUploadFormat.MEISAI_COLNAME(43), xUploadFormat.MEISAI_COLNAME(44), xUploadFormat.MEISAI_COLNAME(45), xUploadFormat.MEISAI_COLNAME(46), xUploadFormat.MEISAI_COLNAME(47), xUploadFormat.MEISAI_COLNAME(48), xUploadFormat.MEISAI_COLNAME(49) _
                          , xUploadFormat.MEISAI_COLNAME(50), xUploadFormat.MEISAI_COLNAME(51), xUploadFormat.MEISAI_COLNAME(52), xUploadFormat.MEISAI_COLNAME(53)
            
            For xRowIdx2 = 1 To xRowCount
                If xCsvFileName = TempText.Range("B" & xRowIdx2).Value Then
                    TempText.Range("B" & xRowIdx2).Value = ""
                    xSheetName = TempText.Range("A" & xRowIdx2).Value
                    Set xSheet = ThisWorkbook.Worksheets(xSheetName)
                    'シート内容をファイル出力
                    xMeisaiCount = xMitsumoriValidator.MeisaiCount(xSheet)
                    ControlSheet.Activate
                    If xMeisaiCount = 0 Then
                        Application.ScreenUpdating = True
                        Call asShowControlMessage("出力中...[" & xSheet.Name & "]" & vbCrLf & "[0/1]")
                        Application.ScreenUpdating = False
                        Print #xFileNo, xUploadFormat.PrintFormat(xSheet, 0)
                        Application.ScreenUpdating = True
                        Call asShowControlMessage("出力中...[" & xSheet.Name & "]" & vbCrLf & "[1/1]")
                        Application.ScreenUpdating = False
                    Else
                        Application.ScreenUpdating = True
                        Call asShowControlMessage("出力中...[" & xSheet.Name & "]" & vbCrLf & "[0/" & xMeisaiCount & "]")
                        Application.ScreenUpdating = False
                        For xRowIdx3 = 0 To xMeisaiCount - 1
                            Print #xFileNo, xUploadFormat.PrintFormat(xSheet, xRowIdx3)
                            Application.ScreenUpdating = True
                            Call asShowControlMessage("出力中...[" & xSheet.Name & "]" & vbCrLf & "[" & (xRowIdx3 + 1) & "/" & xMeisaiCount & "]")
                            Application.ScreenUpdating = False
                        Next
                    End If
                End If
            Next
            
            Close #xFileNo
            'オープンしていたCSVファイルをクローズ-----------------------------
        End If
    Next
    
    Set xTypeDefinition = Nothing
    Set xMitsumoriValidator = Nothing
    Set xUploadFormat = Nothing
    ControlSheet.Activate
    Call asHideControlMessage
    Application.ScreenUpdating = True
    
    afWriteCsv = True
    
End Function

'************************************************************************
'*  関数名    : Function afOpenSheetAndSetProtect
'*  機能概要  : 指定されたシート名のシートを返す。
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afOpenSheetAndSetProtect(ByVal vSheetName) As Worksheet
    Dim xSheet As Worksheet
    Set xSheet = ThisWorkbook.Sheets(vSheetName)
    'xSheet.Protect Password:=PROTECT_PASSWORD, UserInterfaceOnly:=True, AllowInsertingRows:=True, AllowDeletingRows:=True
    Set afOpenSheetAndSetProtect = xSheet
End Function

'************************************************************************
'*  関数名    : Function afCopyTemplateSheet
'*  機能概要  : テンプレートシートを指定した名称で複写する
'*  引数      : ByVal xSheetName : 新しいシート名
'*  戻り値    : 実際の複写後シート名
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afCopyTemplateSheet(ByVal xSheetName As String) As String
    Dim xCopiedSheetName As String
    Dim xNewSheetName As String
    ThisWorkbook.Worksheets(TEMPLATE_SHEET_NAME).Visible = xlSheetHidden
    'コピー処理
    xCopiedSheetName = afGetNewSheetName(TEMPLATE_SHEET_NAME)
    xNewSheetName = afGetNewSheetName(xSheetName)
    Worksheets(TEMPLATE_SHEET_NAME).Copy Before:=Worksheets(TEMPLATE_SHEET_NAME)
    Worksheets(xCopiedSheetName).Name = xNewSheetName
    Worksheets(xNewSheetName).Visible = xlSheetVisible
    ThisWorkbook.Worksheets(TEMPLATE_SHEET_NAME).Visible = xlSheetVeryHidden
    '複写後シート名を返す
    afCopyTemplateSheet = xNewSheetName
End Function

'************************************************************************
'*  関数名    : Function afGetNewSheetName
'*  機能概要  : 新しいシート名の取得
'*  引数      : ByVal xSheetName : ベースとなるシート名
'*  戻り値    : 新しいシート名
'*  備考      : 渡されたシートが存在しない場合、そのまま返却される
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afGetNewSheetName(ByVal xSheetName As String) As String
    Dim xSheet As Worksheet
    Dim xSheetExist As Boolean
    Dim xIdx As Integer
    
    afGetNewSheetName = xSheetName
    xSheetExist = True
    xIdx = 1
    
    Do Until xSheetExist = False
        xSheetExist = False
        For Each xSheet In Worksheets
            If xSheet.Name = afGetNewSheetName Then
                xSheetExist = True
                Exit For
            End If
        Next xSheet
        If xSheetExist Then
            xIdx = xIdx + 1
            afGetNewSheetName = xSheetName & " (" & CStr(xIdx) & ")"
        End If
    Loop
End Function

'************************************************************************
'*  関数名    : Function afExistWorkSheet
'*  機能概要  : ワークシートの存在チェック
'*  引数      : ByVal xSheetName : シート名
'*  戻り値    : ワークシートが存在する場合True
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afExistWorkSheet(ByVal xSheetName As String) As Boolean
    Dim xSheet As Worksheet
    
    afExistWorkSheet = False
    
    For Each xSheet In Worksheets
        If xSheet.Name = xSheetName Then
            afExistWorkSheet = True
            Exit Function
        End If
    Next xSheet
End Function

'************************************************************************
'*  関数名    : Sub asShowControlMessage
'*  機能概要  : コントロールシートでのメッセージ表示
'*  引数      : ByVal xMessage : メッセージ
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Sub asShowControlMessage(ByVal xMessage As String)
    Dim xMessageRectangle As Rectangle
    If ActiveSheet.Name = ControlSheet.Name Then
        Set xMessageRectangle = ControlSheet.Shapes("MessageRectangle").OLEFormat.Object
        xMessageRectangle.Visible = True
        xMessageRectangle.Text = xMessage
    End If
End Sub

'************************************************************************
'*  関数名    : Sub asHideControlMessage
'*  機能概要  : コントロールシートでのメッセージ表示終了
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Sub asHideControlMessage()
    Dim xMessageRectangle As Rectangle
    If ActiveSheet.Name = ControlSheet.Name Then
        Set xMessageRectangle = ControlSheet.Shapes("MessageRectangle").OLEFormat.Object
        xMessageRectangle.Visible = False
    End If
End Sub
