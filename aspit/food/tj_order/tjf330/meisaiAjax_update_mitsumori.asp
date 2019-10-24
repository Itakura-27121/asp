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
'*  ファイル名  : kensakuAjax_update_mitsumori.asp
'*  機能概要    : 依頼取消処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim aglngKigyoCD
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
    aglngKigyoCD                = apRequestDataMap.GetStr("hidstrKigyoCd")
    aglngID                     = apRequestDataMap.GetLng("hidSelectID", 0)
    aplngKaitouKubunCode        = apRequestDataMap.GetLng("idIraiTorikeshiKaitouKubun", 1)
    apstrShiiresakiComment      = apRequestDataMap.GetStr("strIraiTorikeshiShiiresakiComment")
    apstrKigyoComment           = apRequestDataMap.GetStr("strIraiTorikeshiKigyoComment")
    aplngPushButtonKubun        = apRequestDataMap.GetLng("lngPushButtonKubun", P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE)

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
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.4.22  新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    
    afMainTransLogic = False

    '--------------------------------------------------------
    ' 他ユーザ更新チェック
    '--------------------------------------------------------
    If Not afUpdateCheckFromOtherUser() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateTable() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afUpdateCheckFromOtherUser()
'************************************************************************
'*  関数名      : Function afUpdateCheckFromOtherUser
'*  機能概要    : 他ﾕｰｻﾞ更新チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    
    afUpdateCheckFromOtherUser = False

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT ID "
    xSql = xSql & " FROM J_見積依頼 "
    xSql = xSql & " WHERE ID = ? "
    xSql = xSql & "   AND 更新日付 > ? "
    xSql = xSql & "   AND 削除フラグ = 0 "
    Call xParameterList.AddNumeric(aglngID, 12, 0)                  'ID, numeric(12, 0)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)       '作成日時, varchar(19)

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afUpdateCheckFromOtherUser(kensakuAjax_update_mitsumori.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        afUpdateCheckFromOtherUser = True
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

Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xCreateDate
    Dim xDBResult
    
    afUpdateTable = False
    
    Set xParameterList = New ParameterList
    xCreateDate = cfSetDatetime()
    
    xSql = ""
    xSql = xSql & "UPDATE J_見積依頼 "
    xSql = xSql & "SET "
    Select Case aplngPushButtonKubun
    Case P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE
        xSql = xSql & "  回答区分CD = ? "
        xSql = xSql & "  , 依頼取消区分 = 2 "
        xSql = xSql & "  , 仕入先コメント = ? "
        Call xParameterList.AddNumeric(aplngKaitouKubunCode, 4, 0)      '回答区分CD, numeric(4, 0)
        Call xParameterList.AddVarchar(apstrShiiresakiComment, 200)     '仕入先コメント, varchar(200)
    Case P_CON_IRAI_TORIKESHI_BUTTON_SHONIN, P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI
        xSql = xSql & "  削除フラグ = 1 "
        xSql = xSql & "  , 依頼取消区分 = 3 "
    Case P_CON_IRAI_TORIKESHI_BUTTON_REJECT
        xSql = xSql & "  依頼取消区分 = 4 "
        xSql = xSql & "  , 企業コメント = ? "
        Call xParameterList.AddVarchar(apstrKigyoComment, 200)     '企業コメント, varchar(200)
    End Select
    xSql = xSql & "  , 更新日付   = ? "
    xSql = xSql & "  , ﾕｰｻﾞID     = ? "
    xSql = xSql & "WHERE "
    xSql = xSql & "  ID = ? "
    xSql = xSql & "  AND 削除フラグ = 0 "
    
    Call xParameterList.AddVarchar(xCreateDate, 19)                 '処理日付, varchar(19)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ユーザID, varchar(8)
    Call xParameterList.AddNumeric(aglngID, 12, 0)                  'ID, numeric(12, 0)
    
    'SQL発行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(kensakuAjax_update_mitsumori.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "UPDATE WJ_見積依頼一覧 "
    xSql = xSql & "SET "
    Select Case aplngPushButtonKubun
    Case P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE
        xSql = xSql & "  回答区分CD = ? "
        xSql = xSql & "  , 依頼取消区分 = 2 "
        xSql = xSql & "  , ステータス = ? "
        Call xParameterList.AddNumeric(aplngKaitouKubunCode, 4, 0)      '回答区分CD, numeric(4, 0)
        Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_NOT_FINISH, 8, 0)    '依頼取消
    Case P_CON_IRAI_TORIKESHI_BUTTON_SHONIN, P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI
        xSql = xSql & "  依頼取消区分 = 3 "
        xSql = xSql & "  , ステータス = ? "
        Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH, 8, 0)        '依頼取消確定済
    Case P_CON_IRAI_TORIKESHI_BUTTON_REJECT
        xSql = xSql & "  依頼取消区分 = 4 "
        xSql = xSql & "  , ステータス = ? "
        Call xParameterList.AddNumeric(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_REJECT, 8, 0)        '依頼取消却下
    End Select
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & "  AND 作成日時 = ?"
    xSql = xSql & "  AND サーバー名 = ?"
    xSql = xSql & "  AND ID = ? "
    Select Case aplngPushButtonKubun
    Case P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE
    Case P_CON_IRAI_TORIKESHI_BUTTON_SHONIN
    Case P_CON_IRAI_TORIKESHI_BUTTON_REJECT
    End Select
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_M, 19)       '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aglngID, 12, 0)                  'ID, numeric(12, 0)
    
    
    'SQL発行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(kensakuAjax_update_mitsumori.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        aplngResultCode = G_CON_RESULT_CODE_NG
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
        Select Case aplngPushButtonKubun
        Case P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE
            xMessage = afGetMessage(P_CON_RESULT_CODE_IRAI_TORIKESHI_EXECUTE)
        Case P_CON_IRAI_TORIKESHI_BUTTON_SHONIN
            xMessage = afGetMessage(P_CON_RESULT_CODE_IRAI_TORIKESHI_SHONIN)
        Case P_CON_IRAI_TORIKESHI_BUTTON_REJECT
            xMessage = afGetMessage(P_CON_RESULT_CODE_IRAI_TORIKESHI_REJECT)
        End Select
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
}
<%
End Sub
%>
