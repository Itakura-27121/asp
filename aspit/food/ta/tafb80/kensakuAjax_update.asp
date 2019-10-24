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
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("明細更新")
    
    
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
    Dim xRcdCount
    Dim xDBResult
    
    afUpdateTable = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "UPDATE L_POS再取込指示F "
    xSql = xSql & " SET 処理ｽﾃｰﾀｽ = CASE WHEN WA_POSデータ再取込.再取込指示ﾌﾗｸﾞ = 1 THEN 1 ELSE - 1 END "
    xSql = xSql & " , 画面指定企業CD = CASE WHEN WA_POSデータ再取込.削除ﾌﾗｸﾞ = 1 THEN 0 ELSE WA_POSデータ再取込.画面指定企業CD END "
    xSql = xSql & " , 画面指定店舗CD = CASE WHEN WA_POSデータ再取込.削除ﾌﾗｸﾞ = 1 THEN 0 ELSE WA_POSデータ再取込.画面指定店舗CD END "
    xSql = xSql & " , 再取込処理日時 = ? "
    xSql = xSql & " , 再取込処理ﾕｰｻﾞID = ? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)                 '更新日付, varchar(19)
    Call xParameterList.AddVarchar(apstrLogonUserId, 19)                'ﾕｰｻﾞID, varchar(8)
    
    xSql = xSql & "  FROM L_POS再取込指示F WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN WA_POSデータ再取込 WITH(NOLOCK) "
    xSql = xSql & "    ON WA_POSデータ再取込.処理ID = L_POS再取込指示F.処理ID "
    
    xSql = xSql & " WHERE WA_POSデータ再取込.SESSIONID = ?"
    xSql = xSql & "   AND WA_POSデータ再取込.作成日時 = ?"
    xSql = xSql & "   AND WA_POSデータ再取込.ｻｰﾊﾞｰ名 = ?"
    xSql = xSql & "   AND (WA_POSデータ再取込.再取込指示ﾌﾗｸﾞ = 1 OR WA_POSデータ再取込.削除ﾌﾗｸﾞ = 1) "

    
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable(afUpdateTable.asp)")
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
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
