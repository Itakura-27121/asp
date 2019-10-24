<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tjf330/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : mitsumoriAjax_NotChange_AllKaitou.asp
'*  機能概要    : 依頼取消処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 18.5.9   No.17_080  登録依頼一覧 見積依頼データ連携改修 by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim aglngID
    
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
    apstrWorkCreateDate_M       = apRequestDataMap.GetStr("strWorkCreateDate_M")
    apblnTankaEndDayAllUpdate   = apRequestDataMap.GetLng("hidTankaEndDayAllUpdate", 0)
    aglngID                     = apRequestDataMap.GetLng("hidSelectID", 0)
    
    apblnShokuzaiCd_DuplicateFlg = False
    apblnFutureDate_ConfigFlg = False
    apblnPastDate_CheckFlg = False
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("依頼取消")
    
    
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If

    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
    End If
        
    '--------------------------------------------------------
    ' 選択データの食材コード重複チェック
    '--------------------------------------------------------
    If Not afExistShokuzaiCode_Duplicate() Then
        Exit Function
    End If
    '--------------------------------------------------------
    ' 選択データの新単価開始日未来日付設定済チェック
    '--------------------------------------------------------
    If Not afExistFutureDate_Config() Then
        Exit Function
    End If
    '--------------------------------------------------------
    ' 選択データの新単価開始日が設定済新単価開始日より過去日付チェック
    '--------------------------------------------------------
    If Not afExistPastDate_Check() Then
        Exit Function
    End If

    If aplngResultCode = P_CON_RESULT_CODE_TANKA_NOT_CHANGE_PREEXE_CHECK Then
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateTable() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(mitsumoriAjax_NotChange_AllKaitou.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xlngDeleteFlg
    Dim xlngID
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    xlngDeleteFlg           = apRequestDataMap.GetLng("blnDeleteFlg_" & vIdx, 0)
    xlngID                  = apRequestDataMap.GetLng("hidID_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WJ_見積依頼一覧 SET "
    xSql = xSql & "単価変更無しフラグ = ?"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND ID = ?"
    Call xParameterList.AddNumeric(xlngDeleteFlg, 1, 0)         '削除フラグ, numeric(1, 0)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngID, 12, 0)               'ID, numeric(12)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(mitsumoriAjax_NotChange_AllKaitou.asp)")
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

Function afExistShokuzaiCode_Duplicate()
'************************************************************************
'*  関数名      : Function afExistShokuzaiCode_Duplicate
'*  機能概要    : 食材コードが重複しているかチェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xKigyoListMessage
    Dim xIdx

    afExistShokuzaiCode_Duplicate = False

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  企業食材CD "
    xSql = xSql & "FROM WJ_見積依頼一覧 WITH(NOLOCK) "
    xSql = xSql & " WHERE SESSIONID = ? "
    xSql = xSql & " AND 作成日時 = ? "
    xSql = xSql & " AND サーバー名 = ? "
    xSql = xSql & " AND 単価変更無しフラグ = 1 "
    xSql = xSql & " AND 依頼取消フラグ = 0 "
    xSql = xSql & "GROUP BY 企業食材CD "
    xSql = xSql & "HAVING COUNT(企業食材CD)<>1 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afExistShokuzaiCode_Duplicate(mitsumoriAjax_NotChange_AllKaitou.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnShokuzaiCd_DuplicateFlg = True
        xKigyoListMessage = ""
        For xIdx = 0 To xDBResult.RecordCnt - 1
            If xIdx <> 0 Then
                xKigyoListMessage = xKigyoListMessage & "、"
            ElseIf True Then

            End If
            xKigyoListMessage = xKigyoListMessage & "「" & CStr(xDBResult.RecordTbl(0, xIdx)) & "」"
        Next
        apstrMessage_ShokuzaiCd_Duplicate = Replace(P_CON_MESSAGE_SHOKUZAI_CODE_DUPLICATE, "{0}", CStr(xKigyoListMessage))
        aplngResultCode = P_CON_RESULT_CODE_TANKA_NOT_CHANGE_PREEXE_CHECK
        afExistShokuzaiCode_Duplicate = True
    Case SQL_DATA_NONE
        afExistShokuzaiCode_Duplicate = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afExistFutureDate_Config()
'************************************************************************
'*  関数名      : Function afExistFutureDate_Config
'*  機能概要    : 選択データの新単価開始日未来日付設定済チェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xKigyoListMessage
    Dim xIdx
    Dim xCreateDate

    afExistFutureDate_Config = False
    
    xCreateDate = cfSetDatetime()
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   WJ_見積依頼一覧.企業食材CD "
    xSql = xSql & " FROM WJ_見積依頼一覧 WITH(NOLOCK) "
    xSql = xSql & " WHERE SESSIONID = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    xSql = xSql & "   AND WJ_見積依頼一覧.単価変更無しフラグ = 1 "
    xSql = xSql & "   AND WJ_見積依頼一覧.依頼取消フラグ = 0 "
    xSql = xSql & "   AND EXISTS ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       'X' "
    xSql = xSql & "     FROM M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       M_業者企業食材.食材ID = WJ_見積依頼一覧.食材ID "
    xSql = xSql & "       AND M_業者企業食材.新単価開始日 <> '9999/99/99' "
    xSql = xSql & "       AND M_業者企業食材.新単価開始日 > ? "
    xSql = xSql & "   ) "
    xSql = xSql & " GROUP BY "
    xSql = xSql & "   WJ_見積依頼一覧.企業食材CD "
    xSql = xSql & " HAVING "
    xSql = xSql & "   COUNT(WJ_見積依頼一覧.企業食材CD) > 0 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(Left(xCreateDate, 10), 10)   'システム日付, varchar(10)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afExistFutureDate_Config(mitsumoriAjax_NotChange_AllKaitou.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnFutureDate_ConfigFlg = True
        xKigyoListMessage = ""
        For xIdx = 0 To xDBResult.RecordCnt - 1
            If xIdx <> 0 Then
                xKigyoListMessage = xKigyoListMessage & "、"
            ElseIf True Then

            End If
            xKigyoListMessage = xKigyoListMessage & "「" & CStr(xDBResult.RecordTbl(0, xIdx)) & "」"
        Next
        apstrMessage_FutureDate_Config = Replace(P_CON_MESSAGE_FUTUREDATE_CONFIG, "{0}", CStr(xKigyoListMessage))
        aplngResultCode = P_CON_RESULT_CODE_TANKA_NOT_CHANGE_PREEXE_CHECK
        afExistFutureDate_Config = True
    Case SQL_DATA_NONE
        afExistFutureDate_Config = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afExistPastDate_Check()
'************************************************************************
'*  関数名      : Function afExistPastDate_Check
'*  機能概要    : 選択データの新単価開始日が設定済新単価開始日より過去日付チェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xKigyoListMessage
    Dim xIdx
    Dim xCreateDate

    afExistPastDate_Check = False
    
    xCreateDate = cfSetDatetime()
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   WJ_見積依頼一覧.企業食材CD "
    xSql = xSql & " FROM WJ_見積依頼一覧 WITH(NOLOCK) "
    xSql = xSql & " WHERE SESSIONID = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    xSql = xSql & "   AND WJ_見積依頼一覧.単価変更無しフラグ = 1 "
    xSql = xSql & "   AND WJ_見積依頼一覧.依頼取消フラグ = 0 "
    xSql = xSql & "   AND EXISTS ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       'X' "
    xSql = xSql & "     FROM M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       M_業者企業食材.食材ID = WJ_見積依頼一覧.食材ID "
    xSql = xSql & "       AND M_業者企業食材.新単価開始日 <= ? "
    xSql = xSql & "       AND M_業者企業食材.新単価開始日 >= WJ_見積依頼一覧.単価開始日 "
    xSql = xSql & "   ) "
        
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(Left(xCreateDate, 10), 10)   'システム日付, varchar(10)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afExistPastDate_Check(mitsumoriAjax_NotChange_AllKaitou.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnPastDate_CheckFlg = True
        xKigyoListMessage = ""
        For xIdx = 0 To xDBResult.RecordCnt - 1
            If xIdx <> 0 Then
                xKigyoListMessage = xKigyoListMessage & "、"
            ElseIf True Then

            End If
            xKigyoListMessage = xKigyoListMessage & "「" & CStr(xDBResult.RecordTbl(0, xIdx)) & "」"
        Next
        apstrMessage_PastDate_Check = Replace(P_CON_MESSAGE_PASTDATE_CHECK, "{0}", CStr(xKigyoListMessage))
        aplngResultCode = P_CON_RESULT_CODE_TANKA_NOT_CHANGE_PREEXE_CHECK
        afExistPastDate_Check = True
    Case SQL_DATA_NONE
        afExistPastDate_Check = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22  新規作成 by 力久
'*              : Rev 18.5.9   No.17_080  登録依頼一覧 見積依頼データ連携改修 by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xParameterList
    Dim xRcdCount
    Dim xCreateDate
    Dim xDBResult
    Dim xDBResultSelect
    
    afUpdateTable = False
    
    Set xParameterList = New ParameterList
    xCreateDate = cfSetDatetime()
        
    xSql = ""    
    xSql = xSql & "UPDATE WJ_見積依頼一覧 "
    xSql = xSql & "SET "
    xSql = xSql & "  単価変更無しフラグ = 0 "

    xSql = xSql & "FROM WJ_見積依頼一覧 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & "    ON WJ_見積依頼一覧.食材ID = M_業者企業食材.食材ID "
    xSql = xSql & "  INNER JOIN J_見積依頼 WITH(NOLOCK) "
    xSql = xSql & "    ON WJ_見積依頼一覧.ID = J_見積依頼.ID "

    xSql = xSql & "WHERE "
    xSql = xSql & "  WJ_見積依頼一覧.SESSIONID = ? "
    xSql = xSql & "  AND WJ_見積依頼一覧.作成日時 = ? "
    xSql = xSql & "  AND WJ_見積依頼一覧.サーバー名 = ? "
    xSql = xSql & "  AND WJ_見積依頼一覧.単価変更無しフラグ = 1 "
    xSql = xSql & "  AND WJ_見積依頼一覧.作成日時 < CASE WHEN M_業者企業食材.企業反映日付 IS NULL "
    xSql = xSql & "    THEN ISNULL(ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付), '0000/00/00 00:00:00') "
    xSql = xSql & "    ELSE CASE WHEN ISNULL(ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付), '0000/00/00 00:00:00') < M_業者企業食材.企業反映日付 "
    xSql = xSql & "      THEN M_業者企業食材.企業反映日付 "
    xSql = xSql & "      ELSE ISNULL(ISNULL(M_業者企業食材.修正日付, M_業者企業食材.登録日付), '0000/00/00 00:00:00') "
    xSql = xSql & "      END "
    xSql = xSql & "    END "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'SQL発行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(mitsumoriAjax_NotChange_AllKaitou.asp)")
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
    Set xParameterList = New ParameterList
    '処理対象の食材IDリストを取得
    xSql = ""
    xSql = xSql & "SELECT 食材ID "
    xSql = xSql & "  FROM WJ_見積依頼一覧 WITH(NOLOCK) "
    xSql = xSql & " WHERE SESSIONID = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    xSql = xSql & "   AND 単価変更無しフラグ = 1 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    'SQL発行
    Set xDBResultSelect = cfSelectArrayData(xSql, xParameterList, "afExistPastDate_Check(mitsumoriAjax_NotChange_AllKaitou.asp)")
    Select Case xDBResultSelect.Code
    Case SQL_SUCCESS
        For xIdx = 0 To xDBResultSelect.RecordCnt - 1
            '処理対象の食材IDごとに1件ずつUPDATE
            xParameterList.Clear()
            Set xParameterList = New ParameterList

            xSql = ""    
            xSql = xSql & "UPDATE M_業者企業食材 "
            xSql = xSql & "SET "
            xSql = xSql & "  業者新単価開始日 = J_見積依頼.単価期間開始日 "
            '=============================================================================
            '新単価を設定していない食材の場合、「単価変更なし一括回答」を使用すると
            '旧売価、新売価が"0"になってしまうため、設定されていないものは旧売価で更新する
            '※ソフメリ連携では基本的に新売価でのマスタ連携を行っている
            '=============================================================================
            xSql = xSql & "  , 業者本部旧売価 = CASE WHEN M_業者企業食材.業者本部新売価 = 0 AND M_業者企業食材.業者新単価開始日 = '9999/99/99' "
            xSql = xSql & "                          THEN M_業者企業食材.業者本部旧売価 "
            xSql = xSql & "                          ELSE M_業者企業食材.業者本部新売価 "
            xSql = xSql & "                     END "
            xSql = xSql & "  , 業者本部新売価 = CASE WHEN M_業者企業食材.業者本部新売価 = 0 AND M_業者企業食材.業者新単価開始日 = '9999/99/99' "
            xSql = xSql & "                          THEN M_業者企業食材.業者本部旧売価 "
            xSql = xSql & "                          ELSE M_業者企業食材.業者本部新売価 "
            xSql = xSql & "                     END "
            xSql = xSql & "  , 業者店舗旧売価 = CASE WHEN M_業者企業食材.業者店舗新売価 = 0 AND M_業者企業食材.業者新単価開始日 = '9999/99/99' "
            xSql = xSql & "                          THEN M_業者企業食材.業者店舗旧売価 "
            xSql = xSql & "                          ELSE M_業者企業食材.業者店舗新売価 "
            xSql = xSql & "                     END "
            xSql = xSql & "  , 業者店舗新売価 = CASE WHEN M_業者企業食材.業者店舗新売価 = 0 AND M_業者企業食材.業者新単価開始日 = '9999/99/99' "
            xSql = xSql & "                          THEN M_業者企業食材.業者店舗旧売価 "
            xSql = xSql & "                          ELSE M_業者企業食材.業者店舗新売価 "
            xSql = xSql & "                     END "
            xSql = xSql & "  , 業者前回新単価開始日 = M_業者企業食材.業者新単価開始日 "
            xSql = xSql & "  , 業者前回本部旧売価 = M_業者企業食材.業者前回本部新売価 "
            xSql = xSql & "  , 業者前回本部新売価 = M_業者企業食材.業者本部新売価 "
            xSql = xSql & "  , 業者前回店舗旧売価 = M_業者企業食材.業者前回店舗新売価 "
            xSql = xSql & "  , 業者前回店舗新売価 = M_業者企業食材.業者店舗新売価 "
    

            xSql = xSql & "  , 登録ﾕｰｻﾞID = CASE WHEN (登録日付 IS NULL) Or (登録日付 = '') "
            xSql = xSql & "           THEN ? "
            xSql = xSql & "           ELSE 登録ﾕｰｻﾞID END "
            xSql = xSql & "  , 登録日付 = CASE WHEN (登録日付 IS NULL) Or (登録日付 = '') "
            xSql = xSql & "           THEN ? "
            xSql = xSql & "           ELSE 登録日付 END "
            xSql = xSql & "  , 修正ﾕｰｻﾞID = CASE WHEN (登録日付 IS NOT NULL) Or (登録日付 = '') "
            xSql = xSql & "           THEN ? "
            xSql = xSql & "           ELSE 修正ﾕｰｻﾞID END "
            xSql = xSql & "  , 修正日付 = CASE WHEN (登録日付 IS NOT NULL) Or (登録日付 = '') "
            xSql = xSql & "           THEN ? "
            xSql = xSql & "           ELSE 修正日付 END "
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID, varchar(8)
            Call xParameterList.AddVarchar(xCreateDate, 19)             '作成日時, varchar(19)
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID, varchar(8)
            Call xParameterList.AddVarchar(xCreateDate, 19)             '作成日時, varchar(19)

            If apblnTankaEndDayAllUpdate = 1 Then
                xSql = xSql & "  , 業者備考 = CASE WHEN (業者備考 IS NULL) Or (業者備考 = '') "
                xSql = xSql & "  THEN '単価終了日：' + J_見積依頼.単価期間終了日 "
                xSql = xSql & "  ELSE CASE WHEN (LEFT(業者備考, 6) = '単価終了日：') "
                xSql = xSql & "    THEN Convert( varchar(100) , Substring( Convert(text, '単価終了日：' + J_見積依頼.単価期間終了日 + ' ' + ISNULL(SUBSTRING(業者備考, 17, 84), '')) , 1 , 100 ) ) "

                xSql = xSql & " ELSE CASE WHEN (DATALENGTH(業者備考) < 78) "
                xSql = xSql & "         THEN Convert(varchar (100), Substring(Convert(text, '単価終了日：' + J_見積依頼.単価期間終了日 + ' ' + 業者備考) , 1 , 100) ) "
                xSql = xSql & "         ELSE 業者備考 "
                xSql = xSql & "         END "

                xSql = xSql & "    END "
                xSql = xSql & "  END "
            End If

            xSql = xSql & " ,最終更新ﾕｰｻﾞID = ? "
            xSql = xSql & " ,最終更新日付 = ? "
            xSql = xSql & " ,最終更新利用者区分 = ? "
            xSql = xSql & " ,最終更新ｽﾃｰﾀｽ = 10 "
            Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ユーザID, varchar(8)
            Call xParameterList.AddVarchar(xCreateDate, 19)     '作成日時, varchar(19)
            Call xParameterList.AddNumeric(apstrComType, 1, 0)     '利用者区分, numeric(1, 0)

            xSql = xSql & "FROM M_業者企業食材 WITH(NOLOCK) "
            xSql = xSql & "  INNER JOIN WJ_見積依頼一覧 WITH(NOLOCK) "
            xSql = xSql & "    ON M_業者企業食材.食材ID = WJ_見積依頼一覧.食材ID "
            xSql = xSql & "  INNER JOIN J_見積依頼 WITH(NOLOCK) "
            xSql = xSql & "    ON WJ_見積依頼一覧.ID = J_見積依頼.ID "

            xSql = xSql & "WHERE WJ_見積依頼一覧.食材ID = ? "
            xSql = xSql & "  AND WJ_見積依頼一覧.SESSIONID = ? "
            xSql = xSql & "  AND WJ_見積依頼一覧.作成日時 = ? "
            xSql = xSql & "  AND WJ_見積依頼一覧.サーバー名 = ? "
            xSql = xSql & "  AND WJ_見積依頼一覧.単価変更無しフラグ = 1 "
            Call xParameterList.AddNumeric(CStr(xDBResultSelect.RecordTbl(0, xIdx)), 8, 0)    '食材ID, numeric(8, 0)
            Call xParameterList.AddVarchar(Session.SessionID, 20)                       'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)                   '作成日時, varchar(19)
            Call xParameterList.AddVarchar(apstrServerName, 20)                         'サーバー名, varchar(20)
    
            'SQL発行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(mitsumoriAjax_NotChange_AllKaitou.asp)")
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
        Next
    Case Else
        'SQL_NG
        If xDBResultSelect.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "INSERT INTO M_業者企業食材_承認履歴 "
    xSql = xSql & "  (ステータス "
    xSql = xSql & "  , 仕入先変更ID "
    xSql = xSql & "  , 仕入先変更日時 "
    xSql = xSql & "  , 食材ID "
    xSql = xSql & "  , 業者CD "
    xSql = xSql & "  , 業者食材CD "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 企業食材CD "
    xSql = xSql & "  , 企業食材名称 "
    xSql = xSql & "  , 業者食材名称 "
    xSql = xSql & "  , 規格 "
    xSql = xSql & "  , 本部旧単価 "
    xSql = xSql & "  , 店舗旧単価 "
    xSql = xSql & "  , 店舗旧単価適用区分 "
    xSql = xSql & "  , 新単価開始日 "
    xSql = xSql & "  , 本部新単価 "
    xSql = xSql & "  , 店舗新単価 "
    xSql = xSql & "  , 店舗新単価適用区分 "
    xSql = xSql & "  , 発注単位 "
    xSql = xSql & "  , 発注入数 "
    xSql = xSql & "  , 単価単位 "
    xSql = xSql & "  , プログラムID "
    xSql = xSql & "  , 更新日時 "
    xSql = xSql & "  , 企業食材ｶﾅ名称 "
    xSql = xSql & "  , 大分類CD "
    xSql = xSql & "  , 中分類CD "
    xSql = xSql & "  , 取扱開始日 "
    xSql = xSql & "  , 取扱終了日 "
    xSql = xSql & "  , 食材承認ﾙｰﾄCD "
    xSql = xSql & "  , 備考 ) "

    xSql = xSql & "  SELECT "
    xSql = xSql & "  1 "
    xSql = xSql & "  , ? "
    xSql = xSql & "  , ? "
    xSql = xSql & "  , M_業者企業食材.食材ID "
    xSql = xSql & "  , M_業者企業食材.業者CD "
    xSql = xSql & "  , M_業者企業食材.業者食材CD "
    xSql = xSql & "  , M_業者企業食材.企業CD "
    xSql = xSql & "  , M_業者企業食材.企業食材CD "
    xSql = xSql & "  , M_業者企業食材.企業食材名称 "
    xSql = xSql & "  , M_業者企業食材.業者食材名称 "
    xSql = xSql & "  , M_業者企業食材.規格 "
    xSql = xSql & "  , M_業者企業食材.業者本部旧売価 "
    xSql = xSql & "  , M_業者企業食材.業者店舗旧売価 "
    xSql = xSql & "  , M_業者企業食材.業者店舗旧単価適用区分 "
    xSql = xSql & "  , J_見積依頼.単価期間開始日 "
    xSql = xSql & "  , M_業者企業食材.業者本部新売価 "
    xSql = xSql & "  , M_業者企業食材.業者店舗新売価 "
    xSql = xSql & "  , M_業者企業食材.業者店舗新単価適用区分 "
    xSql = xSql & "  , M_業者企業食材.業者発注単位 "
    xSql = xSql & "  , M_業者企業食材.業者発注入数 "
    xSql = xSql & "  , M_業者企業食材.業者単価単位 "
    xSql = xSql & "  , プログラムID = 'TJF330' "
    xSql = xSql & "  , 更新日時 = ? "
    xSql = xSql & "  , M_業者企業食材.企業食材ｶﾅ名称 "
    xSql = xSql & "  , M_業者企業食材.大分類CD "
    xSql = xSql & "  , M_業者企業食材.中分類CD "
    xSql = xSql & "  , M_業者企業食材.取扱開始日 "
    xSql = xSql & "  , M_業者企業食材.取扱終了日 "
    xSql = xSql & "  , M_業者企業食材.食材承認ﾙｰﾄCD "
    xSql = xSql & "  , M_業者企業食材.備考 "
    
    xSql = xSql & "FROM M_業者企業食材 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN WJ_見積依頼一覧 WITH(NOLOCK) "
    xSql = xSql & "    ON M_業者企業食材.食材ID = WJ_見積依頼一覧.食材ID "
    xSql = xSql & "  INNER JOIN J_見積依頼 WITH(NOLOCK) "
    xSql = xSql & "    ON WJ_見積依頼一覧.ID = J_見積依頼.ID "

    xSql = xSql & "WHERE "
    xSql = xSql & "  WJ_見積依頼一覧.SESSIONID = ? "
    xSql = xSql & "  AND WJ_見積依頼一覧.作成日時 = ? "
    xSql = xSql & "  AND WJ_見積依頼一覧.サーバー名 = ? "
    xSql = xSql & "  AND WJ_見積依頼一覧.単価変更無しフラグ = 1 "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID, varchar(8)
    Call xParameterList.AddVarchar(xCreateDate, 19)             '処理日付, varchar(19)
    Call xParameterList.AddVarchar(xCreateDate, 19)             '処理日付, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    
    'SQL発行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(mitsumoriAjax_NotChange_AllKaitou.asp)")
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



    afUpdateTable = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"単価変更無し一括回答処理が終了しました。"
        xMessage = "単価変更無し一括回答処理が終了しました。"
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_TANKA_NOT_CHANGE_PREEXE_CHECK
        '----------------------------------------
        '食材CD重複エラー
        '----------------------------------------
        If apblnShokuzaiCd_DuplicateFlg Then
            '"単価変更無し一括回答は、一つの食材について一つのみ選択してください。"
            xMessage = apstrMessage_ShokuzaiCd_Duplicate
        End If
        '----------------------------------------
        '新単価開始日未来日付エラー
        '----------------------------------------
        If apblnFutureDate_ConfigFlg Then
            If apblnShokuzaiCd_DuplicateFlg Then
                xMessage = xMessage & "<br><br>"
            End If
            '"登録済の新単価開始日が未来の日付で、まだ適用されていないため、単価変更無し一括回答をできません。"
            xMessage = xMessage & apstrMessage_FutureDate_Config
        End If
        '----------------------------------------
        '登録済み新単価開始日過去日付エラー
        '----------------------------------------
        If apblnPastDate_CheckFlg Then
            If apblnFutureDate_ConfigFlg Or apblnShokuzaiCd_DuplicateFlg Then
                xMessage = xMessage & "<br><br>"
            End If
            '"選択された食材の新単価開始日が、登録済の新単価開始日以前の日付であるため、単価変更無し一括回答をできません。"
            xMessage = xMessage & apstrMessage_PastDate_Check
        End If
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
}
<%
End Sub
%>
