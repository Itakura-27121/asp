<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf200/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_editflg_off.asp
'*  機能概要    : 棚卸入力更新可否フラグのクリア
'*  備考        : 
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrWorkCreateDate     = apRequestDataMap.GetStr("strWorkCreateDate")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("更新可否フラグのクリア")
        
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
    Call asCreateJSON_EditFlgOff()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************    
    'トランザクション主処理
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
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************
    afMainTransLogic = False    
    apintResultCode = G_CON_RESULT_CODE_NG
    
    If Not afUpdateEditFlagOff() Then
        Exit Function
    End If    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL    
    afMainTransLogic = True
    
End Function

Function afUpdateEditFlagOff()
'************************************************************************
'*  関数名      : Function afUpdateEditFlagOff
'*  機能概要    : [WG_棚卸入力2015]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateEditFlagOff = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸入力更新可否フラグ] = 0"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "  AND [SESSIONID] = ?"
    xSql = xSql & "  AND [サーバー名] = ?"
    xSql = xSql & "  AND [棚卸入力更新可否フラグ] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuAjax_editflg_off.asp", "afUpdateEditFlagOff")
    Call csSQLMonitorLog("kensakuAjax_editflg_off.asp", "afUpdateEditFlagOff", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateEditFlagOff(kensakuAjax_editflg_off.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateEditFlagOff = True
    
End Function

Sub asCreateJSON_EditFlgOff()
'************************************************************************
'*  関数名      : Sub asCreateJSON_EditFlgOff()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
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
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
