<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf110/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_expose.asp
'*  機能概要    : 公開処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim aplngPushCommandButton  '押下コマンドボタン値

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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngPushCommandButton      = apRequestDataMap.GetLng("lngPushCommandButton", P_CON_COMMAND_BUTTON_EXPOSE)
    aplngUpdateExposeStatus     = apRequestDataMap.GetLng("lngExposeStatus", P_CON_EXPOSE_STATUS_NOT_EXPOSE)
    apstrDisplayOpenDateTime    = apRequestDataMap.GetStrNullToDefault("hidDisplayOpenDateTime", "")
    apstrUpdateDate             = cfSetDatetime()
    aplngShoriID                = 0
    
    'POST値
    apstrChouriKouteihyoId          = apRequestDataMap.GetStrNullToDefault("hidChouriKouteihyoId", "")                  '調理工程表ID
    aplngChouriKouteiKubun          = apRequestDataMap.GetLng("hidChouriKouteiKubun", P_CON_CHOURI_KOUTEI_KUBUN_ERROR)  '調理工程表区分
    aplngGyotaiCode                 = apRequestDataMap.GetLng("hidGyotaiCode", 0)                                       '業態CD
    aplngNewOldKubun                = apRequestDataMap.GetLng("hidNewOldKubun", P_CON_NEW_OLD_KUBUN_ERROR)              '新旧区分
    apstrMenuCd                     = apRequestDataMap.GetStrNullToDefault("hidMenuCd", "")                             'ﾒﾆｭｰCD
    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("公開処理")
    
    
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
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
    'トランザクション後処理
    If Not afPostTransLogic() Then
        Exit Sub
    End If
    
End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    afPreTransLogic = False

    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
    End If
    
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 他ユーザーの公開処理確認
    '--------------------------------------------------------
    If Not afCheckExpose() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 他ユーザーの更新処理確認
    '--------------------------------------------------------
    If Not afCheckUpdate() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 実テーブルの削除登録
    '--------------------------------------------------------
    If Not afDelete_NotExposeTenpo() Then
        Exit Function
    End If

    If Not afInsert_NotExposeTenpo() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 他ユーザーの公開処理確認
    '--------------------------------------------------------
    If Not afCheckExpose() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 他ユーザーの更新処理確認
    '--------------------------------------------------------
    If Not afCheckUpdate() Then
        Exit Function
    End If

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afPostTransLogic()
'************************************************************************
'*  関数名      : Function afPostTransLogic()
'*  機能概要    : トランザクション後処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    
    afPostTransLogic = False
    
    'L_調理工程表公開処理ログ登録処理
    If Not afInsert_Expose_Process_Log() Then
        Exit Function
    End If
    
    'Batch起動
    If Not afExecuteBatch() Then
        Exit Function
    End IF

    afPostTransLogic = True
    
End Function


Function afCheckExpose()
'************************************************************************
'*  関数名      : Function afCheckExpose()
'*  機能概要    : 他ユーザーによる公開処理中のチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckExpose = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & "FROM L_調理工程表公開処理ログ "
    xSql = xSql & "WHERE 調理工程表ID = ? "
    xSql = xSql & "  AND 処理ステータス < 100 "
    xSql = xSql & "  AND 実行日時 > DATEADD(minute, -30, ?) "

    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '実行時間, varchar(19)

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afCheckExpose(kensakuAjax_expose.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngResultCode = P_CON_RESULT_CODE_NOW_EXPOSE
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing

    afCheckExpose = True

End Function


Function afCheckUpdate()
'************************************************************************
'*  関数名      : Function afCheckUpdate()
'*  機能概要    : 他ユーザーによる更新処理後かのチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCheckUpdate = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & "FROM C_調理工程表 "
    xSql = xSql & "WHERE 調理工程表ID = ? "
    xSql = xSql & "  AND ( ? < C_調理工程表.公開日時 OR ? < C_調理工程表.更新日付) "
    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)            '調理工程表ID:Numeric(32, 0)
    Call xParameterList.AddVarchar(apstrDisplayOpenDateTime, 19)             '画面表示時間, varchar(19)
    Call xParameterList.AddVarchar(apstrDisplayOpenDateTime, 19)             '画面表示時間, varchar(19)

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afCheckUpdate(kensakuAjax_expose.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngResultCode = P_CON_RESULT_CODE_AFTER_UPDATE
        Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing

    
    afCheckUpdate = True

End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_expose.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xlngMeisaiTenpoCode
    Dim xlngExposeKubun
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngMeisaiTenpoCode     = apRequestDataMap.GetLng("hidMeisaiTenpoCode_" & vIdx, 0)
    xlngExposeKubun         = apRequestDataMap.GetLng("lngExposeSetteiMethodMeisai_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表公開先設定] SET"
    xSql = xSql & "[非公開区分] = ?"
    Call xParameterList.AddNumeric(xlngExposeKubun, 1, 0)    '非公開区分, numeric(1, 0)

    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngMeisaiTenpoCode, 4, 0)     '店舗CD, numeric(4, 0)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuAjax_expose.asp)")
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


Function afDelete_NotExposeTenpo()
'************************************************************************
'*  関数名      : Function afDelete_NotExposeTenpo
'*  機能概要    : [C_調理工程表非公開店舗]の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDelete_NotExposeTenpo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE TMP_調理工程表非公開店舗 "
    xSql = xSql & "FROM C_調理工程表非公開店舗 AS TMP_調理工程表非公開店舗 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  EXISTS ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      * "
    xSql = xSql & "    FROM WC_調理工程表公開先設定 "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      WC_調理工程表公開先設定.SESSIONID = ? "
    xSql = xSql & "      AND WC_調理工程表公開先設定.作成日時 = ? "
    xSql = xSql & "      AND WC_調理工程表公開先設定.サーバー名 = ? "
    xSql = xSql & "      AND WC_調理工程表公開先設定.調理工程表ID = TMP_調理工程表非公開店舗.調理工程表ID "
    xSql = xSql & "      AND WC_調理工程表公開先設定.店舗CD = TMP_調理工程表非公開店舗.店舗CD "
    xSql = xSql & "  ) "

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDelete_NotExposeTenpo(kensakuAjax_expose.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDelete_NotExposeTenpo = True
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
    Set xParameterList = Nothing
    
End Function


Function afInsert_NotExposeTenpo()
'************************************************************************
'*  関数名      : Function afInsert_NotExposeTenpo
'*  機能概要    : [C_調理工程表非公開店舗]の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsert_NotExposeTenpo = False
    
    Set xParameterList = New ParameterList
    xSql = xSql & "INSERT INTO [C_調理工程表非公開店舗] "
    xSql = xSql & "( [調理工程表ID]"
    xSql = xSql & "  ,[店舗CD]"
    xSql = xSql & "  ,[ﾕｰｻﾞID]"
    xSql = xSql & "  , [更新日付] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & " [調理工程表ID]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)		    '更新日付…Varchar(19)
    xSql = xSql & "FROM [WC_調理工程表公開先設定] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND WC_調理工程表公開先設定.非公開区分 <> 0 "
    xSql = xSql & " AND WC_調理工程表公開先設定.店舗独自の調理工程表存在区分 = 0 "
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_NotExposeTenpo(kensakuAjax_expose.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsert_NotExposeTenpo = True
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
    Set xParameterList = Nothing

    afInsert_NotExposeTenpo = True
    
End Function


Function afInsert_Expose_Process_Log()
'************************************************************************
'*  関数名      : Function afInsert_Expose_Process_Log
'*  機能概要    : [L_調理工程表公開処理ログ]の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsert_Expose_Process_Log = False
    
    Set xParameterList = New ParameterList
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
    xSql = xSql & "  , [処理ステータス] "
    xSql = xSql & "  , [履歴作成対象件数] "
    xSql = xSql & "  , [履歴作成成功件数] "
    xSql = xSql & "  , [終了日時] "
    xSql = xSql & "  , [エラー店舗情報] "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & " ? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",0 "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",0 "
    xSql = xSql & ",0 "
    xSql = xSql & ",0 "
    xSql = xSql & ",'' "
    xSql = xSql & ",'' "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apSpec.strId, 20)                '画面ID, varchar(6)
    Call xParameterList.AddNumeric(aplngPushCommandButton, 1, 0)    '押下ボタン区分, Numeric(1,0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, Numeric(8,0)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)		        '実行日時…Varchar(19)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		        'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)
    Call xParameterList.AddNumeric(aplngChouriKouteiKubun, 1, 0)    '調理工程表区分, Numeric(1,0)
    Call xParameterList.AddNumeric(aplngGyotaiCode, 4, 0)           '業態CD
    Call xParameterList.AddNumeric(aplngNewOldKubun, 1, 0)          '新旧区分:Numeric(1,0)
    Call xParameterList.AddVarchar(apstrMenuCd, 20)                 'ﾒﾆｭｰCD:Varchar(20)
    Call xParameterList.AddNumeric(aplngUpdateExposeStatus, 1, 0)   '公開ステータス:Numeric(1,0)
    xSql = xSql & ") "

    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_Expose_Process_Log(kensakuAjax_expose.asp)")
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
    Set xParameterList = Nothing


    'オートインクリメントで割り振られたIDを確認
	xSql = " SELECT @@IDENTITY FROM L_調理工程表公開処理ログ "

	'SQL実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsert_Expose_Process_Log(kensakuAjax_expose.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngShoriID = CLng(xDBResult.FirstData)
        afInsert_Expose_Process_Log = True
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

	Set xParameterList = Nothing

    afInsert_Expose_Process_Log = True
    
End Function
    
Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理EXEを実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TCP130.exe (起動タイプ) (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TCP130\TCP130.exe"
    xExe = xExe & " """ & aplngShoriID & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afExecuteBatch(kensakuAjax_expose.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        aplngResultCode = P_CON_RESULT_CODE_FAILED_EXE_KICK
        Call csWriteErrorLog("afExecuteBatch(kensakuAjax_expose.asp)", "バッチ起動エラー:" & err.Description)
        If Not afUpdateWork_Exe_Error Then
            
        End If
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function


Function afUpdateWork_Exe_Error()
'************************************************************************
'*  関数名      : Function afUpdateWork_Exe_Error
'*  機能概要    : Exe起動エラー時の更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Exe_Error = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [L_調理工程表公開処理ログ] SET"
    xSql = xSql & "[処理ステータス] = ? "
    xSql = xSql & " WHERE [処理ID] = ?"
    Call xParameterList.AddNumeric(P_CON_PROCESS_STATUS_FAILED_EXE_KICK , 3 , 0)    '処理ｽﾃｰﾀｽ:Numeric(3,0)
    Call xParameterList.AddNumeric(aplngShoriID , 32 , 0)                           '処理ID:Numeric(32,0)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Exe_Error(kensakuAjax_expose.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Exe_Error = True
    Case Else
        'SQL_NG
        afUpdateWork_Exe_Error = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"lngShoriID"       : <% cwStr(aplngShoriID) %>
}
<%
End Sub
%>
