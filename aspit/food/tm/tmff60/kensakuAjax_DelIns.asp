<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmff60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_DelIns.asp
'*  機能概要    : 削除/登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim apSelectNengetsu    '選択年月
    Dim aplngMode           '処理モード 1:削除/登録 2:削除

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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    apSelectTenpoCode    = apRequestDataMap.GetLng("lngSelectTenpoCode", 0)
    apSelectNengetsu     = apRequestDataMap.GetStr("strNengetsu")
    aplngMode            = apRequestDataMap.GetLng("lngMode", 0)
    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("明細データ登録")
    
    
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
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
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
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************

    Const X_CON_MODE_DELETE_INSERT  = 1
    Const X_CON_MODE_DELETE         = 2

    afMainTransLogic = False

    '--------------------------------------------------------
    ' 実テーブルへの削除
    '--------------------------------------------------------
    If Not afDeleteTable() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 実テーブルへの登録
    '--------------------------------------------------------
    If aplngMode = X_CON_MODE_DELETE_INSERT Then
        If Not afInsertTable() Then
            Exit Function
        End If
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function    

Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : 実テーブルへの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTable = False
    
    Set xParameterList = New ParameterList    
    xSql = xSql & "DELETE "
    xSql = xSql & "FROM M_店休日 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND 年月日 = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)             '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apSelectNengetsu, 10)                '選択年月日, varchar(10)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable(kensakuAjax_DelIns.asp)")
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


    afDeleteTable = True
    
End Function

Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTable = False
    
    Set xParameterList = New ParameterList    
    xSql = xSql & "INSERT INTO M_店休日 "
    xSql = xSql & "(企業CD "
    xSql = xSql & ",店舗CD "
    xSql = xSql & ",年月日 "
    xSql = xSql & ",納品区分 "
    xSql = xSql & ",ﾕｰｻﾞID "
    xSql = xSql & ",更新日付 "
    xSql = xSql & ") "
    xSql = xSql & " VALUES "
    xSql = xSql & "(? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",1 "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ")"
    
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)             '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apSelectNengetsu, 10)                '選択年月日, varchar(10)
    Call xParameterList.AddVarchar(apstrLogonUserId, 19)                'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)                 '更新日付, varchar(19)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable(kensakuAjax_DelIns.asp)")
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
    
    afInsertTable = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case G_CON_RESULT_CODE_DUPLICATE
        '"コード「{1}」は登録済みです。"
        xMessage = Replace(Replace(MSG_ERR042, "{0}", ""), "{1}", apRequestDataMap.GetLng("lngPrototypeCode_Insert", 0))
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
,"strNengetsu"      : "<% cwStr(Left(apSelectNengetsu, 7)) %>"
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
