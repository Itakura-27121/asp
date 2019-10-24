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
'*  ファイル名  : kensakuLoad_ChangeLayoutAllLayerAjax_update.asp
'*  機能概要    : 一括変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
Dim aplngLayoutMotoCd '変更元レイアウトCD
Dim aplngLayoutSakiCd '変更先レイアウトCD
   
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

    aplngLayoutMotoCd   = apRequestDataMap.GetLng("lngLayoutMotoCd", 0)
    aplngLayoutSakiCd   = apRequestDataMap.GetLng("lngLayoutSakiCd", 0)

    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("一括変更")
    
    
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
    Call asCreateJSON_Update()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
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
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 実テーブルへの登録
    '--------------------------------------------------------
    '【C_調理工程表】
    If Not afUpdateTable_Chouri() Then
        Exit Function
    End If
 
    '【C_一時保存_調理工程表】
    If Not afUpdateTable_ChouriTemp() Then
        Exit Function
    End If      

    '【C_履歴_調理工程表】
    If Not afUpdateTable_ChouriRireki() Then
        Exit Function
    End If      

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afUpdateTable_Chouri()
'************************************************************************
'*  関数名      : Function afUpdateTable_Chouri
'*  機能概要    : C_調理工程表テーブルへの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afUpdateTable_Chouri = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [C_調理工程表] SET"
    xSql = xSql & "[選択レイアウトCD] = ? "
    Call xParameterList.AddNumeric(aplngLayoutSakiCd, 8, 0)         '変更先レイアウトCD, numeric(8, 0)
    xSql = xSql & ",[ﾕｰｻﾞID] = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ﾕｰｻﾞID, varchar(19)
    xSql = xSql & ",[更新日付] = ?"
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '作成日時, varchar(19)

    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND [選択レイアウトCD] = ?"
    Call xParameterList.AddNumeric(aplngLayoutMotoCd, 8, 0)         '変更元レイアウトCD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable_Chouri(kensakuLoad_ChangeLayoutAllLayerAjax_update.asp)")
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

    afUpdateTable_Chouri = True
    
End Function

Function afUpdateTable_ChouriTemp()
'************************************************************************
'*  関数名      : Function afUpdateTable_ChouriTemp
'*  機能概要    : C_一時保存_調理工程表テーブルへの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afUpdateTable_ChouriTemp = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [C_一時保存_調理工程表] SET "
    xSql = xSql & "[選択レイアウトCD] = ? "
    Call xParameterList.AddNumeric(aplngLayoutSakiCd, 8, 0)         '変更先レイアウトCD, numeric(8, 0)
    xSql = xSql & ",[ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)             'ﾕｰｻﾞID, varchar(19)
    xSql = xSql & ",[更新日付] = ? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '作成日時, varchar(19)

    xSql = xSql & "FROM [C_一時保存_調理工程表] "
    xSql = xSql & "INNER JOIN [C_調理工程表] "
    xSql = xSql & "ON   [C_一時保存_調理工程表].[調理工程表ID] = [C_調理工程表].[調理工程表ID] "
    xSql = xSql & "WHERE [C_調理工程表].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & "AND [C_一時保存_調理工程表].[選択レイアウトCD] = ? "
    Call xParameterList.AddNumeric(aplngLayoutMotoCd, 8, 0)         '変更元レイアウトCD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable_ChouriTemp(kensakuLoad_ChangeLayoutAllLayerAjax_update.asp)")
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

    afUpdateTable_ChouriTemp = True
    
End Function

Function afUpdateTable_ChouriRireki()
'************************************************************************
'*  関数名      : Function afUpdateTable_ChouriRireki
'*  機能概要    : C_履歴_調理工程表テーブルへの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.30 新規作成 by 土井
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afUpdateTable_ChouriRireki = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [C_履歴_調理工程表] SET"
    xSql = xSql & "[選択レイアウトCD] = ? "
    Call xParameterList.AddNumeric(aplngLayoutSakiCd, 8, 0)         '変更先レイアウトCD, numeric(8, 0)
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND [選択レイアウトCD] = ?"
    Call xParameterList.AddNumeric(aplngLayoutMotoCd, 8, 0)         '変更元レイアウトCD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable_ChouriRireki(kensakuLoad_ChangeLayoutAllLayerAjax_update.asp)")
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

    afUpdateTable_ChouriRireki = True
    
End Function

Sub asCreateJSON_Update()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Update()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = "調理工程表のレイアウト変更が完了しました。"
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
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
