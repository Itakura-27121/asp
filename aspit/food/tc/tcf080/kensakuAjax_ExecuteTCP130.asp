<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_ExecuteTCP130.asp
'*  機能概要    : 公開処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim apblnIsMultiTarget  '複数データ対象処理か否か

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngKoukaiButtonKubun      = apRequestDataMap.GetLng("lngKoukaiButtonKubun",0)
    apstrTCP130KouteihyoIdList  = apRequestDataMap.GetStr("arrKouteihyoIdList")
    aplngTCP130KouteihyoIdCount = apRequestDataMap.GetLng("lngKouteihyoIdCount",0)


    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apstrTCP130ShoriId = ""
    apblnIsMultiTarget = (aplngTCP130KouteihyoIdCount > 1)

    
     Call csCollectOperationLog("公開処理実行")
    
    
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
    Call asCreateJSON_ExecuteTCP130()

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    

    '--------------------------------------------------------
    ' 処理中データの存在チェック
    '--------------------------------------------------------
    If Not afCheckIsExist_ExecutingTCP130Data() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 処理対象データの更新チェック
    '--------------------------------------------------------
    If Not afCheckIsExist_UpdatedKouteihyoData() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 対象データを[L_調理工程表公開処理ログ]に登録
    '--------------------------------------------------------
    If Not afInsert_TCP130LogTable() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 調理工程表スナップショット作成バッチ（TCP130）を起動
    '--------------------------------------------------------
    If Not afExecuteBatch() Then
        Exit Sub
    End If
    
    
    
End Sub

Function afCheckIsExist_ExecutingTCP130Data()
'************************************************************************
'*  関数名      : Function afCheckIsExist_ExecutingTCP130Data
'*  機能概要    : 処理中の調理工程表データの存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 指定時間より後に実行された処理中のデータがあれば他ユーザによる実行中と判断
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTempMaxExecuteDateTime     '処理中判断用の実行日時（実行間隔の指定時間を加味）
    Dim xIdx
    Dim xTmpArray
    Dim xTmpSql

    afCheckIsExist_ExecutingTCP130Data = False

    xTempMaxExecuteDateTime = DateAdd("n", -P_CON_TCP130_EXECUTE_INTERVAL_MINUTES, cfSetDatetime())

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT * FROM [L_調理工程表公開処理ログ] "
    xSql = xSql & " WHERE [L_調理工程表公開処理ログ].[処理ステータス] < 100 "
    xSql = xSql & "   AND [L_調理工程表公開処理ログ].[実行日時] >= ?"
    Call xParameterList.AddVarchar(xTempMaxExecuteDateTime, 19) '実行日時, varchar(19)

    '調理工程表ID
    If apblnIsMultiTarget Then
        xTmpArray = Split(apstrTCP130KouteihyoIdList, ",")
	    For xIdx = 0 To UBound(xTmpArray)
	        If (xIdx = 0) Then
	            xTmpSql = "?"
	        Else
	            xTmpSql = xTmpSql & ",?"
	        End If
	        Call xParameterList.AddNumeric(xTmpArray(xIdx), 32, 0)   '調理工程表ID, Numeric(32, 0)
	    Next
        xSql = xSql & " AND [L_調理工程表公開処理ログ].[調理工程表ID] IN (" & xTmpSql & ") "
    Else
        xSql = xSql & " AND [L_調理工程表公開処理ログ].[調理工程表ID] = ?"
        Call xParameterList.AddNumeric(apstrTCP130KouteihyoIdList, 32, 0)   '調理工程表ID, Numeric(32, 0)
    End If

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afCheckIsExist_ExecutingTCP130Data(kensakuAjax_ExecuteTCP130.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '実行中データ有
        Call csCollectOperationLog("他ユーザ実行中データ有：選択調理工程表ID(" & apstrTCP130KouteihyoIdList & ")")
        aplngResultCode = P_CON_RESULT_CODE_OTHER_EXECUTE
    Case SQL_DATA_NONE
        afCheckIsExist_ExecutingTCP130Data = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

    

End Function

Function afCheckIsExist_UpdatedKouteihyoData()
'************************************************************************
'*  関数名      : Function afCheckIsExist_UpdatedKouteihyoData
'*  機能概要    : 処理対象データの更新チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ワーク作成後に更新or削除したデータが存在した場合チェックNGとする
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTmpArray
    Dim xTmpSql

    afCheckIsExist_UpdatedKouteihyoData = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT * FROM [C_調理工程表] "
    xSql = xSql & " LEFT JOIN [WC_調理工程表一覧] WITH(NOLOCK) "
    xSql = xSql & " ON [WC_調理工程表一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[調理工程表ID] = [C_調理工程表].[調理工程表ID] "
    
    xSql = xSql & " WHERE [C_調理工程表].[更新日付] < [WC_調理工程表一覧].[公開操作可否検査用日時] "
    xSql = xSql & "   AND [C_調理工程表].[公開日時] < [WC_調理工程表一覧].[公開操作可否検査用日時] "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    
    '調理工程表ID
    If apblnIsMultiTarget Then
        xTmpArray = Split(apstrTCP130KouteihyoIdList, ",")
	    For xIdx = 0 To UBound(xTmpArray)
	        If (xIdx = 0) Then
	            xTmpSql = "?"
	        Else
	            xTmpSql = xTmpSql & ",?"
	        End If
	        Call xParameterList.AddNumeric(xTmpArray(xIdx), 32, 0)   '調理工程表ID, Numeric(32, 0)
	    Next
        xSql = xSql & " AND [C_調理工程表].[調理工程表ID] IN (" & xTmpSql & ") "
    Else
        xSql = xSql & " AND [C_調理工程表].[調理工程表ID] = ?"
        Call xParameterList.AddNumeric(apstrTCP130KouteihyoIdList, 32, 0)   '調理工程表ID, Numeric(32, 0)
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckIsExist_UpdatedKouteihyoData(更新・削除済みチェック)(kensakuAjax_ExecuteTCP130.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt <> aplngTCP130KouteihyoIdCount Then
            '処理対象件数<>取得結果の件数⇒更新済or削除済データ有
            aplngResultCode = P_CON_RESULT_CODE_TARGET_DATA_UPDATED
        End If
    Case SQL_DATA_NONE
        '処理対象データが更新済or削除済
        aplngResultCode = P_CON_RESULT_CODE_TARGET_DATA_UPDATED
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

    If aplngResultCode = P_CON_RESULT_CODE_TARGET_DATA_UPDATED Then
        Call csCollectOperationLog("処理対象データに更新or削除済データ有：選択調理工程表ID(" & apstrTCP130KouteihyoIdList & ")：処理対象件数(" & aplngTCP130KouteihyoIdCount &"件)/SQL取得件数(" & xDBResult.RecordCnt &"件)")
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear()
    xTmpSql = ""

    If aplngKoukaiButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP Then
        '『公開停止』の場合は[更新日付]、[公開日時]が変更されないため公開ステータスも確認する
        xSql = ""
        xSql = xSql & "SELECT * FROM [C_調理工程表] "
        xSql = xSql & "  WHERE [C_調理工程表].[公開ステータス] in (?, ?) "
        Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI, 1, 0)                '公開ステータス【公開中】:Numeric(1, 0)
        Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST, 1, 0)   '公開ステータス【公開中】（最新データ未公開）:Numeric(1, 0)
        '調理工程表ID
        If apblnIsMultiTarget Then
            xTmpArray = Split(apstrTCP130KouteihyoIdList, ",")
	        For xIdx = 0 To UBound(xTmpArray)
	            If (xIdx = 0) Then
	                xTmpSql = "?"
	            Else
	                xTmpSql = xTmpSql & ",?"
	            End If
	            Call xParameterList.AddNumeric(xTmpArray(xIdx), 32, 0)   '調理工程表ID, Numeric(32, 0)
	        Next
            xSql = xSql & " AND [C_調理工程表].[調理工程表ID] IN (" & xTmpSql & ") "
        Else
            xSql = xSql & " AND [C_調理工程表].[調理工程表ID] = ?"
            Call xParameterList.AddNumeric(apstrTCP130KouteihyoIdList, 32, 0)   '調理工程表ID, Numeric(32, 0)
        End If

        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckIsExist_UpdatedKouteihyoData(公開停止済みチェック)(kensakuAjax_ExecuteTCP130.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            If xDBResult.RecordCnt <> aplngTCP130KouteihyoIdCount Then
                '処理対象件数<>取得結果の件数⇒公開停止済データ有
                aplngResultCode = P_CON_RESULT_CODE_TARGET_DATA_KOUKAI_STOPPED
            End If
        Case SQL_DATA_NONE
            '処理対象データが公開停止済
            aplngResultCode = P_CON_RESULT_CODE_TARGET_DATA_KOUKAI_STOPPED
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
        If aplngResultCode = P_CON_RESULT_CODE_TARGET_DATA_KOUKAI_STOPPED Then
            Call csCollectOperationLog("処理対象データに公開停止済データ有：選択調理工程表ID(" & apstrTCP130KouteihyoIdList & ")：処理対象件数(" & aplngTCP130KouteihyoIdCount &"件)/SQL取得件数(" & xDBResult.RecordCnt &"件)")
            Set xParameterList = Nothing
            Exit Function
        End If
    End If

    Set xParameterList = Nothing

    afCheckIsExist_UpdatedKouteihyoData = True
    

End Function

Function afInsert_TCP130LogTable()
'************************************************************************
'*  関数名      : Function afInsert_TCP130LogTable
'*  機能概要    : [L_調理工程表公開処理ログ]の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTempWorkCreateDate '[L_調理工程表公開処理ログ].[作成日時]登録用
    Dim xIdx
    Dim xTmpArray
    Dim xTmpSql

    afInsert_TCP130LogTable = False
    
    xTempWorkCreateDate = cfSetDatetime()

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "INSERT INTO [L_調理工程表公開処理ログ] ( "
    xSql = xSql & "  [SESSIONID] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [サーバー名] "
    xSql = xSql & "  , [画面ID] "
    xSql = xSql & "  , [押下ボタン区分] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [実行日時] "
    xSql = xSql & "  , [実行ﾕｰｻﾞID] "
    xSql = xSql & "  , [調理工程表ID] "
    If Not apblnIsMultiTarget Then
        '単独データ処理時のみ登録
        xSql = xSql & "  , [調理工程区分] "
        xSql = xSql & "  , [業態CD] "
        xSql = xSql & "  , [店舗CD] "
        xSql = xSql & "  , [新旧区分] "
        xSql = xSql & "  , [メニューCD] "
        xSql = xSql & "  , [処理前公開ステータス] "
    End If
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & " ? " 'SESSIONID
    xSql = xSql & ",? " '作成日時
    xSql = xSql & ",? " 'サーバー名
    xSql = xSql & ",? " '画面ID
    xSql = xSql & ",? " '押下ボタン区分
    xSql = xSql & ",? " '企業CD
    xSql = xSql & ",? " '実行日時
    xSql = xSql & ",? " '実行ﾕｰｻﾞID
    xSql = xSql & ",? " '調理工程表ID
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(xTempWorkCreateDate, 19)             '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                 'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apSpec.strId, 6)                     '画面ID, varchar(6)
    Call xParameterList.AddNumeric(aplngKoukaiButtonKubun, 1, 0)        '押下ボタン区分, Numeric(1, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, Numeric(8, 0)
    Call xParameterList.AddVarchar(xTempWorkCreateDate, 19)             '実行日時, varchar(19)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		            'ﾕｰｻﾞID, Varchar(8)
    Call xParameterList.AddNumeric(cfIIf(apblnIsMultiTarget, 0, apstrTCP130KouteihyoIdList), 32, 0)   '調理工程表ID, Numeric(32, 0)
    If Not apblnIsMultiTarget Then
        '単独データ処理時→[WC_調理工程表一覧]を元に指定調理工程表IDのデータを登録
        '(複数データ処理時はバッチ処理ID取得用の調理工程表ID=0のデータを固定値で登録)
        xSql = xSql & ",[WC_調理工程表一覧].[調理工程区分] "
        '店舗メニューの場合は業態CD：0で登録
        xSql = xSql & ",CASE WHEN [WC_調理工程表一覧].[調理工程区分] = " & P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " THEN 0 ELSE [WC_調理工程表一覧].[業態CD] END"
        xSql = xSql & ",[WC_調理工程表一覧].[店舗CD] "
        xSql = xSql & ",[WC_調理工程表一覧].[新旧区分] "
        xSql = xSql & ",[WC_調理工程表一覧].[メニューCD] "
        xSql = xSql & ",[WC_調理工程表一覧].[公開ステータス] "
        xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK) "
        xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
        xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
        xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
        xSql = xSql & " AND [WC_調理工程表一覧].[調理工程表ID] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(apstrTCP130KouteihyoIdList, 32, 0)     '調理工程表ID, Numeric(32, 0)
    End If

    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_TCP130LogTable(kensakuAjax_ExecuteTCP130.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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


    'オートインクリメントで割り振られたIDを確認
	xSql = " SELECT @@IDENTITY FROM L_調理工程表公開処理ログ "

	'SQL実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsert_TCP130LogTable(kensakuAjax_ExecuteTCP130.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrTCP130ShoriId = CStr(xDBResult.FirstData)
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

    If apblnIsMultiTarget Then
        '複数データ処理時の対象データを登録
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "INSERT INTO [L_調理工程表公開処理ログ] ( "
        xSql = xSql & "  [SESSIONID] "
        xSql = xSql & "  , [作成日時] "
        xSql = xSql & "  , [サーバー名] "
        xSql = xSql & "  , [画面ID] "
        xSql = xSql & "  , [押下ボタン区分] "
        xSql = xSql & "  , [企業CD] "
        xSql = xSql & "  , [実行日時] "
        xSql = xSql & "  , [実行ﾕｰｻﾞID] "
        xSql = xSql & "  , [調理工程表ID] "
        xSql = xSql & "  , [調理工程区分] "
        xSql = xSql & "  , [業態CD] "
        xSql = xSql & "  , [店舗CD] "
        xSql = xSql & "  , [新旧区分] "
        xSql = xSql & "  , [メニューCD] "
        xSql = xSql & "  , [処理前公開ステータス] "
        xSql = xSql & ") "
        xSql = xSql & " SELECT "
        xSql = xSql & " ? " 'SESSIONID
        xSql = xSql & ",? " '作成日時
        xSql = xSql & ",? " 'サーバー名
        xSql = xSql & ",? " '画面ID
        xSql = xSql & ",? " '押下ボタン区分
        xSql = xSql & ",? " '企業CD
        xSql = xSql & ",? " '実行日時
        xSql = xSql & ",? " '実行ﾕｰｻﾞID
        Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(xTempWorkCreateDate, 19)             '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)                 'サーバー名, varchar(20)
        Call xParameterList.AddVarchar(apSpec.strId, 6)                     '画面ID, varchar(6)
        Call xParameterList.AddNumeric(aplngKoukaiButtonKubun, 1, 0)        '押下ボタン区分, Numeric(1, 0)
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, Numeric(8, 0)
        Call xParameterList.AddVarchar(xTempWorkCreateDate, 19)             '実行日時, varchar(19)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)		            'ﾕｰｻﾞID, Varchar(8)
        xSql = xSql & ",[WC_調理工程表一覧].[調理工程表ID] "
        xSql = xSql & ",[WC_調理工程表一覧].[調理工程区分] "
        '店舗メニューの場合は業態CD：0で登録
        xSql = xSql & ",CASE WHEN [WC_調理工程表一覧].[調理工程区分] = " & P_CON_CHOURI_KBN_TENPO
        xSql = xSql & " THEN 0 ELSE [WC_調理工程表一覧].[業態CD] END"
        xSql = xSql & ",[WC_調理工程表一覧].[店舗CD] "
        xSql = xSql & ",[WC_調理工程表一覧].[新旧区分] "
        xSql = xSql & ",[WC_調理工程表一覧].[メニューCD] "
        xSql = xSql & ",[WC_調理工程表一覧].[公開ステータス] "
        xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK) "
        xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
        xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
        xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        '調理工程表ID
        xTmpArray = Split(apstrTCP130KouteihyoIdList, ",")
	    For xIdx = 0 To UBound(xTmpArray)
	        If (xIdx = 0) Then
	            xTmpSql = "?"
	        Else
	            xTmpSql = xTmpSql & ",?"
	        End If
	        Call xParameterList.AddNumeric(xTmpArray(xIdx), 32, 0)   '調理工程表ID, Numeric(32, 0)
	    Next
        xSql = xSql & " AND [WC_調理工程表一覧].[調理工程表ID] IN (" & xTmpSql & ") "
        
        'SQL実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_TCP130LogTable(kensakuAjax_ExecuteTCP130.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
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

    End If 

    afInsert_TCP130LogTable = True

	Set xParameterList = Nothing

End Function

Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理EXEを実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TCP130.exe (起動タイプ) (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TCP130\TCP130.exe"
    xExe = xExe & " """ & apstrTCP130ShoriId & """"

    'Debugモード時は実行内容をログ出力
    Call csWriteDebugLog("afExecuteBatch(kensakuAjax_ExecuteTCP130.asp)", "xExe=" & xExe)
    
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afExecuteBatch(kensakuAjax_ExecuteTCP130.asp)", "バッチ起動エラー:" & err.Description & "処理：" & xExe)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function


Sub asCreateJSON_ExecuteTCP130()
'************************************************************************
'*  関数名      : Sub asCreateJSON_ExecuteTCP130()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xLayerMessage

    '処理監視レイヤーのメッセージを取得
    Select Case aplngKoukaiButtonKubun
    Case P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_START, P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA
        '『公開』『最新データで公開』
        xLayerMessage = "～公開用データを作成中です。"
    Case P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME
        '『公開再開』
        xLayerMessage = "～公開再開に更新中です。"
    Case P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP
        '『公開停止』
        xLayerMessage = "～公開停止中です。"
    End Select
    xLayerMessage = xLayerMessage & "処理が完了するまでしばらくお待ちください。～"

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"            : <% cwStr(aplngResultCode) %>
,"strResultMessage"         : "<% Response.Write afGetMessage(aplngResultCode) %>"
,"lngKoukaiButtonKubun"     : <% cwStr(aplngKoukaiButtonKubun) %>
,"strTCP130_ShoriId"        : "<% cwStr(apstrTCP130ShoriId) %>"
,"strTCP130_ShoriMessage"   : "<% cwStr(xLayerMessage) %>"
}
<%  
End Sub
%>
