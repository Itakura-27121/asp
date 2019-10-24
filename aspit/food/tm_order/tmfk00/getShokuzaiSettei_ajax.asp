<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk00/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : getShokuzaiSettei_ajax.asp
'*  機能概要    : 食材の使用食材設定区分、業態取扱終了設定使用区分の両情報取得
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    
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
    aplngKigyoCd                = apRequestDataMap.GetLng("lngKigyoCd", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogDebug("MAIN(refreshZentenNextButton_ajax.asp)", "agstrLogName:" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshZentenNextButton_ajax.asp)", "aplngKigyoCd:" & aplngKigyoCd, agblnDebugMode)

    '--------------------------------------------------
    ' DB処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        If afGetSiyoShokuzaiKubun(aplngKigyoCd) Then
            '取得OK（取得値そのまま）
        Else
            '取得NG
        End If
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_GetShokuzaiSettei()
    Set apRequestDataMap = Nothing
    

Sub asCreateJSON_GetShokuzaiSettei()
'************************************************************************
'*  関数名      : Sub asCreateJSON_GetShokuzaiSettei()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xMessage
    Dim xlngSiyoShokuzaiKubun
    Dim xlngGyotaiEndSiyoKubun
    xlngSiyoShokuzaiKubun  = 0
    xlngGyotaiEndSiyoKubun = 0
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
        xlngSiyoShokuzaiKubun  = apSiyoShokuzaiKubun.RecordTbl(0, 0)
        xlngGyotaiEndSiyoKubun = apSiyoShokuzaiKubun.RecordTbl(1, 0)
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
 "lngResultCode"         : <% cwStr(aplngResultCode) %>
,"lngSiyoShokuzaiKubun"  : <% cwStr(xlngSiyoShokuzaiKubun) %>
,"lngGyotaiEndSiyoKubun" : <% cwStr(xlngGyotaiEndSiyoKubun) %>
,"strResultMessage"      : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
