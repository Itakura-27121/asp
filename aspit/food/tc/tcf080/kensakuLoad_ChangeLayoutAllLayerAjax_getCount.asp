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
'*  ファイル名  : kensakuLoad_ChangeLayoutAllLayerAjax_getCount.asp
'*  機能概要    : 変更元レイアウト変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
Dim aplngLayoutMotoCd
Dim aplngChouriKouteiCount
   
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    aplngLayoutMotoCd   = apRequestDataMap.GetLng("lngLayoutMotoCd", 0)

    aplngResultCode     = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("変更元レイアウト変更時")
    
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
    Call asCreateJSON_GetCount()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult


    '--------------------------------------------------------
    ' データ取得処理
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT COUNT(*) "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT  "
    xSql = xSql & "         C_調理工程表.調理工程表ID,"
    xSql = xSql & "         C_調理工程表.選択レイアウトCD "
    xSql = xSql & "     FROM C_調理工程表 "
    xSql = xSql & "     WHERE C_調理工程表.企業CD = ? "
    xSql = xSql & "     AND C_調理工程表.選択レイアウトCD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)    '企業CD
    Call xParameterList.AddNumeric(aplngLayoutMotoCd, 8, 0)    '変更元レイアウトCD

    xSql = xSql & "     UNION "
    xSql = xSql & "     SELECT "
    xSql = xSql & "         C_一時保存_調理工程表.調理工程表ID, "
    xSql = xSql & "         C_一時保存_調理工程表.選択レイアウトCD "
    xSql = xSql & "     FROM C_一時保存_調理工程表 "
    xSql = xSql & "     INNER JOIN C_調理工程表 "
    xSql = xSql & "     ON C_一時保存_調理工程表.調理工程表ID=C_調理工程表.調理工程表ID "
    xSql = xSql & "     WHERE C_調理工程表.企業CD = ? "
    xSql = xSql & "     AND C_一時保存_調理工程表.選択レイアウトCD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)    '企業CD
    Call xParameterList.AddNumeric(aplngLayoutMotoCd, 8, 0)    '変更元レイアウトCD
    xSql = xSql & " ) AS 調理工程表件数 "
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuLoad_ChangeLayoutAllLayerAjax_getCount.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngChouriKouteiCount = CLng(xDBResult.FirstData)

    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Sub
    End Select

    Set xParameterList = Nothing
    
End Sub

Sub asCreateJSON_GetCount()
'************************************************************************
'*  関数名      : Sub asCreateJSON_GetCount()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by 佐藤
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = "対象調理工程表： " & aplngChouriKouteiCount & "件" 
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
,"lngChouriKouteiCount" : <% cwStr(aplngChouriKouteiCount) %>
}
<%
End Sub
%>
