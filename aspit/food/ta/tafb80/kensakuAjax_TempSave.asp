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
'*  ファイル名  : kensakuAjax_TempSave.asp
'*  機能概要    : 一時保存時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim aplngDisplayKigyoCD '画面指定企業CD
    Dim aplngDisplayTenpoCD '画面指定店舗CD
    Dim aplngIdx            '指定ボタンを押したレコードのインデックス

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
    apstrID                     = apRequestDataMap.GetLng("strProcessID", 0)
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngDisplayKigyoCD         = apRequestDataMap.GetLng("lngDisplayKigyo", 0)
    aplngDisplayTenpoCD         = apRequestDataMap.GetLng("lngDisplayTenpo", 0)
    aplngIdx                    = apRequestDataMap.GetLng("lngIdx", 0)
    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("一時保存")
    
    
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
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


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRcdCount
    
    afUpdateTable = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "UPDATE WA_POSデータ再取込 "
    xSql = xSql & " SET 画面指定企業CD = ? "
    xSql = xSql & " , 画面指定企業名称 = M_企業.企業略称 "
    xSql = xSql & " , 画面指定店舗CD = ? "
    xSql = xSql & " , 画面指定店舗名称 = M_店舗.店舗名称 "
    xSql = xSql & " , 再取込情報指定ﾌﾗｸﾞ = 1 "
    Call xParameterList.AddNumeric(aplngDisplayKigyoCD, 8, 0)    '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngDisplayTenpoCD, 4, 0)    '店舗CD, numeric(4, 0)
    
    xSql = xSql & "  FROM WA_POSデータ再取込 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN M_企業 WITH(NOLOCK) "
    xSql = xSql & "    ON M_企業.企業CD = ? "
    Call xParameterList.AddNumeric(aplngDisplayKigyoCD, 8, 0)    '企業CD, numeric(8, 0)
    xSql = xSql & "  LEFT JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "    ON M_店舗.企業CD = ? "
    xSql = xSql & "    AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngDisplayKigyoCD, 8, 0)    '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngDisplayTenpoCD, 4, 0)    '店舗CD, numeric(4, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & " AND [処理ID] = ?"
    
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrID, 32)                 '処理ID, varchar(32)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(kensakuAjax_TempSave.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateTable = True
    Case Else
        'SQL_NG
        afUpdateTable = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateTable = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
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
,"lngIdx"     : <% cwStr(aplngIdx) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
