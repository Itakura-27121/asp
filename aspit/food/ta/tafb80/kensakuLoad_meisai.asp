<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim apSelectKigyoCode
    Dim apSelectTenpoCode
    Dim apCheckFlg

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Err.Raise 9999, , "Session Timeout"
	End If
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrCodeFrom               = apRequestDataMap.GetStr("strCodeFrom")
    apstrCodeTo                 = apRequestDataMap.GetStr("strCodeTo")
    apstrCode                   = apRequestDataMap.GetStr("strCode")
    apSelectKigyoCode           = apRequestDataMap.GetLng("lngKigyoKensaku", 0)
    apSelectTenpoCode           = apRequestDataMap.GetLng("lngTenpoKensaku", 0)
    aplngCodeMethod             = apRequestDataMap.GetLng("lngCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apdateErrorDateFrom         = apRequestDataMap.GetStr("dateErrorDateFrom")
    apdateErrorDateTo           = apRequestDataMap.GetStr("dateErrorDateTo")
    aplngProcessStatus          = apRequestDataMap.GetLng("lngProcessStatus", P_CON_OUTPUT_ORDER_ERROR_DATE)
    aplngOutputOrder            = apRequestDataMap.GetLng("lngOutputOrder", P_CON_OUTPUT_ORDER_ERROR_DATE)
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    ElseIf apstrSourceId = "imgCmdBackToPreURL" Then
        apstrSourceId = ""
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WA_POSデータ再取込] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WA_POSデータ再取込 "
    xSql = xSql & "( SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",ｻｰﾊﾞｰ名 "
    xSql = xSql & ",処理ID "
    xSql = xSql & ",POS種別 "
    xSql = xSql & ",POS種別名称 "
    xSql = xSql & ",取込処理日時 "
    xSql = xSql & ",処理ｽﾃｰﾀｽ "
    xSql = xSql & ",処理ｽﾃｰﾀｽ名称 "
    xSql = xSql & ",売上日 "
    xSql = xSql & ",ﾌｧｲﾙ名 "
    xSql = xSql & ",ﾌｧｲﾙﾊﾟｽ "
    xSql = xSql & ",ｴﾗｰ内容 "
    xSql = xSql & ",取込企業CD "
    xSql = xSql & ",取込企業名称 "
    xSql = xSql & ",取込店舗CD "
    xSql = xSql & ",取込店舗名称 "
    xSql = xSql & ",画面指定企業CD "
    xSql = xSql & ",画面指定企業名称 "
    xSql = xSql & ",画面指定店舗CD "
    xSql = xSql & ",画面指定店舗名称 "
    xSql = xSql & ",再取込方法区分 "
    xSql = xSql & ",再取込指示ﾌﾗｸﾞ "
    xSql = xSql & ",削除ﾌﾗｸﾞ "
    xSql = xSql & ",再取込情報指定ﾌﾗｸﾞ "
    xSql = xSql & ",再取込処理日時 "
    xSql = xSql & ",再取込処理ﾕｰｻﾞID "

    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & " ? AS SESSIONID"
    xSql = xSql & ",? AS 作成日時"
    xSql = xSql & ",? AS ｻｰﾊﾞｰ名 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & "  , L_POS再取込指示F.処理ID "
    xSql = xSql & "  , L_POS再取込指示F.POS種別 "
    xSql = xSql & "  , ISNULL(MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称, '') AS POS種別名称 "
    xSql = xSql & "  , L_POS再取込指示F.取込処理日時 "
    xSql = xSql & "  , L_POS再取込指示F.処理ｽﾃｰﾀｽ "
    xSql = xSql & "  , CASE L_POS再取込指示F.処理ｽﾃｰﾀｽ "
    xSql = xSql & "    WHEN ? THEN '' "
    xSql = xSql & "    WHEN ? THEN '処理待ち' "
    xSql = xSql & "    WHEN ? THEN '正常終了' "
    xSql = xSql & "    WHEN ? THEN '異常終了' "
    Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_NOT_PROCESS, 1, 0)      '未処理, numeric(1, 0)
    Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_WAIT_PROCESS, 1, 0)     '処理待ち, numeric(1, 0)
    Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_SUCCESS_PROCESS, 3, 0)  '正常終了, numeric(3, 0)
    Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_ERROR_PROCESS, 3, 0)    '異常終了, numeric(3, 0)
    xSql = xSql & "    ELSE '' "
    xSql = xSql & "    END AS 処理ｽﾃｰﾀｽ名称 "
    xSql = xSql & "  , L_POS再取込指示F.売上日 "
    xSql = xSql & "  , L_POS再取込指示F.ﾌｧｲﾙ名 "
    xSql = xSql & "  , L_POS再取込指示F.ﾌｧｲﾙﾊﾟｽ "
    xSql = xSql & "  , L_POS再取込指示F.ｴﾗｰ内容 "
    xSql = xSql & "  , ISNULL(L_POS再取込指示F.取込企業CD, 0) AS 取込企業CD "
    xSql = xSql & "  , ISNULL(取込企業.企業略称, '') AS 取込企業名称 "
    xSql = xSql & "  , ISNULL(L_POS再取込指示F.取込店舗CD, 0) AS 取込店舗CD "
    xSql = xSql & "  , ISNULL(取込店舗.店舗名称, '') AS 取込店舗名称 "
    xSql = xSql & "  , ISNULL(L_POS再取込指示F.画面指定企業CD, 0) AS 画面指定企業CD "
    xSql = xSql & "  , ISNULL(画面企業.企業略称, '') AS 画面指定企業名称 "
    xSql = xSql & "  , ISNULL(L_POS再取込指示F.画面指定店舗CD, 0) AS 画面指定店舗CD "
    xSql = xSql & "  , ISNULL(画面店舗.店舗名称, '') AS 画面指定店舗名称 "
    xSql = xSql & "  , L_POS再取込指示F.再取込方法区分 "
    xSql = xSql & "  , 0 AS 再取込指示ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 削除ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 再取込情報指定ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(L_POS再取込指示F.再取込処理日時, '') AS 再取込処理日時 "
    xSql = xSql & "  , ISNULL(L_POS再取込指示F.再取込処理ﾕｰｻﾞID, '') AS 再取込処理ﾕｰｻﾞID "
    xSql = xSql & "FROM L_POS再取込指示F WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ WITH(NOLOCK) "
    xSql = xSql & "    ON L_POS再取込指示F.POS種別 = MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ.POS種別 "
    xSql = xSql & "  LEFT JOIN M_企業 AS 取込企業 WITH(NOLOCK) "
    xSql = xSql & "    ON L_POS再取込指示F.取込企業CD = 取込企業.企業CD "
    xSql = xSql & "  LEFT JOIN M_店舗 AS 取込店舗 WITH(NOLOCK) "
    xSql = xSql & "    ON L_POS再取込指示F.取込企業CD = 取込店舗.企業CD "
    xSql = xSql & "    AND L_POS再取込指示F.取込店舗CD = 取込店舗.店舗CD "
    xSql = xSql & "  LEFT JOIN M_企業 AS 画面企業 WITH(NOLOCK) "
    xSql = xSql & "    ON L_POS再取込指示F.画面指定企業CD = 画面企業.企業CD "
    xSql = xSql & "  LEFT JOIN M_店舗 AS 画面店舗 WITH(NOLOCK) "
    xSql = xSql & "    ON L_POS再取込指示F.画面指定企業CD = 画面店舗.企業CD "
    xSql = xSql & "    AND L_POS再取込指示F.画面指定店舗CD = 画面店舗.店舗CD "
    xSql = xSql & "  WHERE Not 処理ｽﾃｰﾀｽ = -1 "

    
    If apSelectKigyoCode <> 0 Then
        xSql = xSql & " AND L_POS再取込指示F.取込企業CD = ?"
        Call xParameterList.AddNumeric(apSelectKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
    End If
    If apSelectTenpoCode <> 0 Then
        xSql = xSql & " AND L_POS再取込指示F.取込店舗CD = ?"
        Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)    '店舗CD, numeric(4, 0)
    End If

    Select Case aplngCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrCodeFrom <> "" Then
            xSql = xSql & " AND 処理ID = ?"
            Call xParameterList.AddVarchar(apstrCodeFrom, 32)    '処理ID, numeric(32)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrCodeFrom <> "" Then
            xSql = xSql & " AND 処理ID >= ?"
            Call xParameterList.AddVarchar(apstrCodeFrom, 32)    '処理ID, numeric(32)
        End If
        If apstrCodeTo <> "" Then
            xSql = xSql & " AND 処理ID <= ?"
            Call xParameterList.AddVarchar(apstrCodeTo, 32)      '処理ID, numeric(32)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrCode <> "" Then
            xArray = Split(apstrCode, vbLf)
            xSql = xSql & " AND 処理ID IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 32)        '処理ID, numeric(32)
            Next
            xSql = xSql & ")"
        End If
    End Select
    If apdateErrorDateFrom <> "" Then
        xSql = xSql & " AND L_POS再取込指示F.取込処理日時 >= ?"
        Call xParameterList.AddVarchar(apdateErrorDateFrom & " 00:00:00", 19)          '更新日付, varchar(19)
    End If
    If apdateErrorDateTo <> "" Then
        xSql = xSql & " AND L_POS再取込指示F.取込処理日時 <= ?"
        Call xParameterList.AddVarchar(apdateErrorDateTo & " 99:99:99", 19)            '更新日付, varchar(19)
    End If

    Select Case aplngProcessStatus
    Case P_CON_PROCESS_STATUS_NOT_PROCESS
        xSql = xSql & " AND L_POS再取込指示F.処理ｽﾃｰﾀｽ = ? "
        Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_NOT_PROCESS, 1, 0)      '未処理, numeric(1, 0)
    Case P_CON_PROCESS_STATUS_WAIT_PROCESS
        xSql = xSql & " AND L_POS再取込指示F.処理ｽﾃｰﾀｽ = ? "
        Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_WAIT_PROCESS, 1, 0)     '処理待ち, numeric(1, 0)
    Case P_CON_PROCESS_STATUS_SUCCESS_PROCESS
        xSql = xSql & " AND L_POS再取込指示F.処理ｽﾃｰﾀｽ = ? "
        Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_SUCCESS_PROCESS, 3, 0)  '正常終了, numeric(3, 0)
    Case P_CON_PROCESS_STATUS_ERROR_PROCESS
        xSql = xSql & " AND L_POS再取込指示F.処理ｽﾃｰﾀｽ = ? "
        Call xParameterList.AddNumeric(P_CON_TABLE_VALUE_PROCESS_STATUS_ERROR_PROCESS, 3, 0)    '異常終了, numeric(3, 0)
    Case Else
    End Select
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_meisai.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xlngCode
    Dim xlngReFetchFlg
    Dim xlngDeleteFlg
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngCode                = apRequestDataMap.GetLng("lngCode_" & vIdx, 0)
    xlngReFetchFlg          = apRequestDataMap.GetLng("blnReFetchFlg_" & vIdx, 0)
    xlngDeleteFlg           = apRequestDataMap.GetLng("blnDeleteFlg_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WA_POSデータ再取込] SET"
    xSql = xSql & " [再取込指示ﾌﾗｸﾞ] = ?"
    Call xParameterList.AddNumeric(xlngReFetchFlg, 1, 0)        '再取込指示フラグ, numeric(1, 0)
    xSql = xSql & ",[削除フラグ] = ?"
    Call xParameterList.AddNumeric(xlngDeleteFlg, 1, 0)         '削除フラグ, numeric(1, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND [処理ID] = ?"
    Call xParameterList.AddVarchar(xlngCode, 32)                '処理ID, numeric(32)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WA_POSデータ再取込] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(チェック状態取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  * "
    xSql = xSql & "FROM  ( "
    
    xSql = xSql & "SELECT "
    xSql = xSql & "   ROW_NUMBER() OVER "
    xSql = xSql & "   ( ORDER BY"
    Select Case aplngOutputOrder
    Case P_CON_OUTPUT_ORDER_POS
    xSql = xSql & " [POS種別] "
    Case P_CON_OUTPUT_ORDER_KIGYO_TENPO
    xSql = xSql & " CASE [取込企業CD] WHEN 0 THEN 2 ELSE 1 END , [取込企業CD] "
    xSql = xSql & ",[取込店舗CD] "
    Case P_CON_OUTPUT_ORDER_ERROR_DATE
    xSql = xSql & " [取込処理日時] DESC "
    End Select
    xSql = xSql & " ) AS 行番号"

    xSql = xSql & ",[処理ID] "
    xSql = xSql & ",[再取込指示ﾌﾗｸﾞ] "
    xSql = xSql & ",[削除ﾌﾗｸﾞ] "

    xSql = xSql & " FROM [WA_POSデータ再取込] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    
    xSql = xSql & "  ) TMP_POSデータ再取込 "
    xSql = xSql & "WHERE "
    xSql = xSql & " Not [行番号] BETWEEN ? AND ?"
    xSql = xSql & " AND ([再取込指示ﾌﾗｸﾞ] = 1 OR [削除ﾌﾗｸﾞ] = 1) "
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apCheckFlg = 1
    Case SQL_DATA_NONE
        apCheckFlg = 0
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select



    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  * "
    xSql = xSql & "FROM  ( "
    
    xSql = xSql & "SELECT "
    xSql = xSql & "   ROW_NUMBER() OVER "
    xSql = xSql & "   ( ORDER BY"
    Select Case aplngOutputOrder
    Case P_CON_OUTPUT_ORDER_POS
    xSql = xSql & " [POS種別] "
    Case P_CON_OUTPUT_ORDER_KIGYO_TENPO
    xSql = xSql & " CASE [取込企業CD] WHEN 0 THEN 2 ELSE 1 END , [取込企業CD] "
    xSql = xSql & ",[取込店舗CD] "
    Case P_CON_OUTPUT_ORDER_ERROR_DATE
    xSql = xSql & " [取込処理日時] DESC "
    End Select
    xSql = xSql & " ) AS 行番号"

    xSql = xSql & ",[処理ID] "                '1
    xSql = xSql & ",[POS種別] "               '2
    xSql = xSql & ",[POS種別名称] "           '3
    xSql = xSql & ",[取込処理日時] "          '4
    xSql = xSql & ",[処理ｽﾃｰﾀｽ] "             '5
    xSql = xSql & ",[処理ｽﾃｰﾀｽ名称] "         '6
    xSql = xSql & ",[売上日] "                '7
    xSql = xSql & ",[ﾌｧｲﾙ名] "                '8
    xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ] "               '9
    xSql = xSql & ",[ｴﾗｰ内容] "               '10
    xSql = xSql & ",[取込企業CD] "            '11
    xSql = xSql & ",[取込企業名称] "          '12
    xSql = xSql & ",[取込店舗CD] "            '13
    xSql = xSql & ",[取込店舗名称] "          '14
    xSql = xSql & ",[画面指定企業CD] "        '15
    xSql = xSql & ",[画面指定企業名称] "      '16
    xSql = xSql & ",[画面指定店舗CD] "        '17
    xSql = xSql & ",[画面指定店舗名称] "      '18
    xSql = xSql & ",[再取込方法区分] "        '19
    xSql = xSql & ",[再取込指示ﾌﾗｸﾞ] "        '20
    xSql = xSql & ",[削除ﾌﾗｸﾞ] "              '21
    xSql = xSql & ",[再取込情報指定ﾌﾗｸﾞ] "    '22
    xSql = xSql & ",[再取込処理日時] "        '23
    xSql = xSql & ",[再取込処理ﾕｰｻﾞID] "      '24

    xSql = xSql & " FROM [WA_POSデータ再取込] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    
    xSql = xSql & "  ) TMP_POSデータ再取込 "
    xSql = xSql & "WHERE "
    xSql = xSql & " [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 5px;">
        <table>
        <tr>
            <td width="80px">
                出力順
            </td>
            <td>：</td>
            <td width="150px">
                <%
                Select Case aplngOutputOrder
                Case P_CON_OUTPUT_ORDER_POS
                    Response.Write "POS種別順"
                Case P_CON_OUTPUT_ORDER_KIGYO_TENPO
                    Response.Write "企業CD、店舗CD"
                Case P_CON_OUTPUT_ORDER_ERROR_DATE
                    Response.Write "エラー発生日時"
                End Select
                %>
            </td>
        </tr>
        </table>
    </div>
</div>
<span style="color:red;">（注意）実際の企業店舗とは異なる場合があります。</span>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="lngOutputOrder"        value="<% cwStr(aplngOutputOrder) %>" />
<input type="hidden" id="hidCheckFlg"           value="<% cwStr(apCheckFlg) %>" />
<input type="hidden" id="hidRecordTenpoCode"    value="0" />
<input type="hidden" id="strSourceId" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
<tr>
    <td class="cell_header2 cell_center" width="40px" nowrap>ID</td>
    <td class="cell_header2 cell_center" width="120px" nowrap>取込エラー日時</td>
    <td class="cell_header2 cell_center" width="120px" nowrap>ファイル名</td>
    <td class="cell_header2 cell_center" width="70px" nowrap>POS種別</td>
    <td class="cell_header2 cell_center" width="70px" nowrap>売上日</td>
    <td class="cell_header2 cell_center" width="220px" nowrap>企業名(店舗名)</td>
    <td class="cell_header2 cell_center" width="40px" nowrap>再取込</td>
    <td class="cell_header2 cell_center" width="100px" nowrap>再取込指示履歴</td>
    <td class="cell_header2 cell_center" width="220px" nowrap>エラー内容</td>
    <td class="cell_header2 cell_center" width="40px" nowrap>削除</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Const IDX_ID                        = 1  '処理ID
    Const IDX_POS_TYPE                  = 2  'POS種別
    Const IDX_POS_TYPE_NAME             = 3  'POS種別名称
    Const IDX_FETCH_PROCESS_DATE        = 4  '取込処理日時
    Const IDX_PROCESS_STATUS            = 5  '処理ｽﾃｰﾀｽ
    Const IDX_PROCESS_STATUS_NAME       = 6  '処理ｽﾃｰﾀｽ名称
    Const IDX_URIAGEBI                  = 7  '売上日
    Const IDX_FILE_NAME                 = 8  'ﾌｧｲﾙ名
    Const IDX_FILE_PATH                 = 9  'ﾌｧｲﾙﾊﾟｽ
    Const IDX_ERROR_CONTENT             = 10 'ｴﾗｰ内容
    Const IDX_FETCH_KIGYO_CD            = 11 '取込企業CD
    Const IDX_FETCH_KIGYO_NAME          = 12 '取込企業名称
    Const IDX_FETCH_TENPO_CD            = 13 '取込店舗CD
    Const IDX_FETCH_TENPO_NAME          = 14 '取込店舗名称
    Const IDX_DISPLAY_KIGYO_CD          = 15 '画面指定企業CD
    Const IDX_DISPLAY_KIGYO_NAME        = 16 '画面指定企業名称
    Const IDX_DISPLAY_TENPO_CD          = 17 '画面指定店舗CD
    Const IDX_DISPLAY_TENPO_NAME        = 18 '画面指定店舗名称
    Const IDX_RE_FETCH_METHOD_KUBUN     = 19 '再取込方法区分
    Const IDX_RE_FETCH_SHITEI_FLG       = 20 '再取込指示ﾌﾗｸﾞ
    Const IDX_DELETE_FLG                = 21 '削除ﾌﾗｸﾞ
    Const IDX_RE_FETCH_INFO_SHITEI_FLG  = 22 '再取込情報指定ﾌﾗｸﾞ
    Const IDX_RE_FETCH_PROCESS_DATE     = 23 '再取込処理日時
    Const IDX_RE_FETCH_PROCESS_USER_ID  = 24 '再取込処理ﾕｰｻﾞID

    Dim xDisplaynone
    Dim xReFetchDisabled
    Dim xDeleteDisabled
    xReFetchDisabled = ""
    xDeleteDisabled = ""
    If CLng(apMeisaiDBResult.RecordTbl(IDX_RE_FETCH_SHITEI_FLG, vIdx)) = 1 Then
        xDeleteDisabled = "disabled"
    End If
    If CLng(apMeisaiDBResult.RecordTbl(IDX_DELETE_FLG, vIdx)) = 1 Then
        xReFetchDisabled = "disabled"
    End If

    If CLng(apMeisaiDBResult.RecordTbl(IDX_PROCESS_STATUS, vIdx)) = 0 Then
        xDisplaynone = ""
    Else
        xDisplaynone = "display:none"
    End If
%>
<tr>
    
    <td class="cell_field cell_right" nowrap>
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>
        <input type="hidden" id="lngCode_<%cwStr(vIdx) %>" value="<%cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_FETCH_PROCESS_DATE, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asFileDownload('<%cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>', '<%cwStr(apstrWorkCreateDate) %>')"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_FILE_NAME, vIdx)) %></span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_POS_TYPE_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_URIAGEBI, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <table style="width:100%;"><tr>
        <%If CLng(apMeisaiDBResult.RecordTbl(IDX_DISPLAY_KIGYO_CD, vIdx)) <> 0 Then %> 
            <td nowrap><span style="color:red;font-weight:bold;"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_DISPLAY_KIGYO_NAME, vIdx)) %>(<%cwStr(apMeisaiDBResult.RecordTbl(IDX_DISPLAY_TENPO_NAME, vIdx)) %>)</span></td>
        <%ElseIf CLng(apMeisaiDBResult.RecordTbl(IDX_FETCH_KIGYO_CD, vIdx)) <> 0 Then %> 
            <td nowrap><%cwStr(apMeisaiDBResult.RecordTbl(IDX_FETCH_KIGYO_NAME, vIdx)) %>(<%cwStr(apMeisaiDBResult.RecordTbl(IDX_FETCH_TENPO_NAME, vIdx)) %>)</td>
        <%End If %> 
        <%If CLng(apMeisaiDBResult.RecordTbl(IDX_RE_FETCH_METHOD_KUBUN, vIdx)) = P_CON_RE_FETCH_METHOD_KUBUN_KIGYO_TENPO Then %>
            <%If CLng(apMeisaiDBResult.RecordTbl(IDX_PROCESS_STATUS, vIdx)) = P_CON_TABLE_VALUE_PROCESS_STATUS_NOT_PROCESS Then %>
                <td nowrap><img class="img_right img_button" name="imgCmdAssign" alt="指定" title="指定" src="<% cwStr(G_CON_IMG_BTN_ASSIGN) %>" onclick="asKigyoTenpoShitei(<%cwStr(apMeisaiDBResult.RecordTbl(IDX_FETCH_KIGYO_CD, vIdx))%>, <%cwStr(apMeisaiDBResult.RecordTbl(IDX_FETCH_TENPO_CD, vIdx)) %>, <%cwStr(apMeisaiDBResult.RecordTbl(IDX_ID, vIdx)) %>, <%cwStr(vIdx) %>)"></td>
            <%End If %>
        <%End If %>
            </tr></table>
    </td>
    <td class="cell_field cell_center" nowrap>
        <%
        Select Case CLng(apMeisaiDBResult.RecordTbl(IDX_PROCESS_STATUS, vIdx))
            Case P_CON_TABLE_VALUE_PROCESS_STATUS_NOT_PROCESS
                %><%
            Case P_CON_TABLE_VALUE_PROCESS_STATUS_WAIT_PROCESS
                %>処理待ち<%

            Case P_CON_TABLE_VALUE_PROCESS_STATUS_SUCCESS_PROCESS
                %><span style="color:blue;">正常終了</span><%
            Case P_CON_TABLE_VALUE_PROCESS_STATUS_ERROR_PROCESS
                %><span style="color:red;">異常終了</span><%
        End Select
                %>
                <input type="checkbox" id="blnReFetchFlg_<% cwStr(vIdx) %>" value="1" class="blnReFetchFlg" name="blnReFetchFlg" onclick="asCheckProcess(<%cwStr(vIdx)%>,1)"
                    <% cwStr(cfCompareToChecked(CLng(apMeisaiDBResult.RecordTbl(IDX_RE_FETCH_SHITEI_FLG, vIdx)), 1)) %>
                    <% cwStr(xReFetchDisabled) %>
                    style="<%cwStr(xDisplaynone)%>"
                    />
    </td>
    <td class="cell_field cell_left" nowrap>
        <%If apMeisaiDBResult.RecordTbl(IDX_RE_FETCH_PROCESS_DATE, vIdx) <> "" Then %>
            <%cwStr(apMeisaiDBResult.RecordTbl(IDX_RE_FETCH_PROCESS_DATE, vIdx)) %>(<%cwStr(apMeisaiDBResult.RecordTbl(IDX_RE_FETCH_PROCESS_USER_ID, vIdx)) %>)
        <%End If %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_ERROR_CONTENT, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnDeleteFlg_<% cwStr(vIdx) %>" value="1" class="blnDeleteFlg" name="blnDeleteFlg" onclick="asCheckProcess(<%cwStr(vIdx)%>,2)"
            <% cwStr(cfCompareToChecked(CLng(apMeisaiDBResult.RecordTbl(IDX_DELETE_FLG, vIdx)), 1)) %>
            <% cwStr(xDeleteDisabled) %>
            style="<%cwStr(xDisplaynone)%>"
          />
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
