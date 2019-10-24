<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xColumnIdx
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngLayoutCode = 0
    apstrLayoutName = ""
    
    
    '--------------------------------------------------
    'マスタから起点日取得
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '--------------------------------------------------
    'レイアウトリストを取得
    '--------------------------------------------------
    If Not afGetLayoutList() Then
        Exit Sub
    End If
    
    '--------------------------------------------------
    '項目情報オブジェクトのリストの初期化
    '--------------------------------------------------
    If Not afInitialize_ColumnInfoList(1, apColumnInfo1List) Then
        Exit Sub
    End If
    If Not afInitialize_ColumnInfoList(2, apColumnInfo2List) Then
        Exit Sub
    End If
    
End Sub

Function afInitialize_ColumnInfoList(ByVal vBaseLayoutType, ByRef rColumnInfoList)
'************************************************************************
'*  関数名      : Function afInitialize_ColumnInfoList
'*  機能概要    : 項目情報オブジェクトのリストの初期化
'*  引数        : ByVal vBaseLayoutType : 1:標準レイアウト１、2:標準レイアウト２
'*              : ByRef rColumnInfoList : 項目情報オブジェクトのリスト
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTempContentsInfoList()
    Dim xColumnIdx
    Dim xContentsIdx
    Dim xIdx
    
    afInitialize_ColumnInfoList = False
    
    Set xParameterList = New ParameterList
    'SQL文([MNT_調理工程表_帳票項目ID]の情報取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [帳票項目ID]"
    xSql = xSql & ",[非表示化可否]"
    xSql = xSql & ",[labelバイト数]"
    xSql = xSql & ",[label必須検査要否]"
    xSql = xSql & ",[editStyle有無]"
    xSql = xSql & ",[店舗非表示化可否]"
    xSql = xSql & ",[未入力時非表示化可否]"
    xSql = xSql & " FROM [MNT_調理工程表_帳票項目ID] WITH(NOLOCK)"
    Select Case vBaseLayoutType
    Case 1
        xSql = xSql & " WHERE [標準1] > 0"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [標準1]"
    Case 2
        xSql = xSql & " WHERE [標準2] > 0"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [標準2]"
    End Select
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afInitialize_ColumnInfoList(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLogError_Param("afInitialize_ColumnInfoList(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If apLayoutListDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    xParameterList.Clear
    
    'ColumnInfoリストの初期化と値の設定
    ReDim rColumnInfoList(UBound(xDBResult.RecordTbl, 2))
    For xColumnIdx = 0 To UBound(rColumnInfoList)
        Set rColumnInfoList(xColumnIdx) = New ColumnInfo
        rColumnInfoList(xColumnIdx).ColNumber = (xColumnIdx + 1)
        rColumnInfoList(xColumnIdx).ColumnId = xDBResult.RecordTbl(0, xColumnIdx)
        rColumnInfoList(xColumnIdx).DisplayFlag = True
        rColumnInfoList(xColumnIdx).DisabledDisplayFlag = Not xDBResult.RecordTbl(1, xColumnIdx)
        rColumnInfoList(xColumnIdx).ByteCountColumnLabel = CLng(xDBResult.RecordTbl(2, xColumnIdx))
        rColumnInfoList(xColumnIdx).EnableColumnLabel = (CLng(xDBResult.RecordTbl(2, xColumnIdx)) > 0)
        rColumnInfoList(xColumnIdx).RequireColumnLabel = xDBResult.RecordTbl(3, xColumnIdx)
        rColumnInfoList(xColumnIdx).ColumnLabel = ""
        rColumnInfoList(xColumnIdx).EnablePosition = xDBResult.RecordTbl(4, xColumnIdx)
        rColumnInfoList(xColumnIdx).EnableHideToTenpo = xDBResult.RecordTbl(5, xColumnIdx)
        rColumnInfoList(xColumnIdx).EnableHideByNoData = xDBResult.RecordTbl(6, xColumnIdx)
    Next
    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [MNT_調理工程表_帳票項目ID].[帳票項目ID]"
    xSql = xSql & ",[MNT_調理工程表_表示内容ID].[表示内容ID]"
    xSql = xSql & ",[MNT_調理工程表_表示内容ID].[表示内容名称]"
    xSql = xSql & ",[MNT_調理工程表_表示内容ID].[標準帳票項目名]"
    xSql = xSql & ",[MNT_調理工程表_表示内容ID].[書式種別]"
    xSql = xSql & ",[MNT_調理工程表_表示内容ID].[標準表示位置]"
    xSql = xSql & " FROM [MNT_調理工程表_帳票項目ID] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [MNT_調理工程表_帳票項目ID表示内容ID] WITH(NOLOCK)"
    xSql = xSql & " ON [MNT_調理工程表_帳票項目ID表示内容ID].[帳票項目ID] = [MNT_調理工程表_帳票項目ID].[帳票項目ID]"
    xSql = xSql & " INNER JOIN [MNT_調理工程表_表示内容ID] WITH(NOLOCK)"
    xSql = xSql & " ON [MNT_調理工程表_表示内容ID].[表示内容ID] = [MNT_調理工程表_帳票項目ID表示内容ID].[表示内容ID]"
    Select Case vBaseLayoutType
    Case 1
        xSql = xSql & " WHERE [標準1] > 0"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [標準1]"
    Case 2
        xSql = xSql & " WHERE [標準2] > 0"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [標準2]"
    End Select
    xSql = xSql & ",[MNT_調理工程表_帳票項目ID表示内容ID].[表示順]"
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afInitialize_ColumnInfoList(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLogError_Param("afInitialize_ColumnInfoList(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If apLayoutListDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    
    'ColumnInfoリスト内のContentsInfoリスト初期化と値の設定
    xColumnIdx = 0
    xContentsIdx = 0
    ReDim xTempContentsInfoList(xContentsIdx)
    For xIdx = 0 To xDBResult.RecordCnt - 1
        Do While xColumnIdx <= UBound(rColumnInfoList)
            If rColumnInfoList(xColumnIdx).ColumnId = xDBResult.RecordTbl(0, xIdx) Then
                '帳票項目IDが一致
                ReDim Preserve xTempContentsInfoList(xContentsIdx)
                Set xTempContentsInfoList(xContentsIdx) = New ContentsInfo
                xTempContentsInfoList(xContentsIdx).ContentsId          = CStr(xDBResult.RecordTbl(1, xIdx))
                xTempContentsInfoList(xContentsIdx).ContentsName        = CStr(xDBResult.RecordTbl(2, xIdx))
                xTempContentsInfoList(xContentsIdx).DefaultColumnLabel  = CStr(xDBResult.RecordTbl(3, xIdx))
                xTempContentsInfoList(xContentsIdx).FormatType          = CLng(xDBResult.RecordTbl(4, xIdx))
                xTempContentsInfoList(xContentsIdx).DefaultPosition     = CLng(xDBResult.RecordTbl(5, xIdx))
                Select Case xTempContentsInfoList(xContentsIdx).FormatType
                Case 1 '日時書式可
                    rColumnInfoList(xColumnIdx).EnableDateTimeFormat = True
                Case 2 '日付書式可
                    rColumnInfoList(xColumnIdx).EnableDateFormat = True
                Case 3 '端数処理可
                    rColumnInfoList(xColumnIdx).EnableRounding = True
                End Select
                
                xContentsIdx = xContentsIdx + 1
                Exit Do
            Else
                If xContentsIdx > 0 Then
                    Call rColumnInfoList(xColumnIdx).SetContentsInfoList(xTempContentsInfoList)
                End If
                
                xColumnIdx = xColumnIdx + 1
                xContentsIdx = 0
                ReDim xTempContentsInfoList(xContentsIdx)
            End If
        Loop
    Next
    If xContentsIdx > 0 Then
        Call rColumnInfoList(xColumnIdx).SetContentsInfoList(xTempContentsInfoList)
    End If
    
    afInitialize_ColumnInfoList = True
    
End Function
%>
