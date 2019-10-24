<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : checkTanmatsuNoDuplicate_ajax.asp
'*  機能概要    : 端末番号の重複チェック処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrTanmatsuNo             = apRequestDataMap.GetStrNullToDefault("idTanmatsuNoTarget", "")
    aplngKigyoCd                = apRequestDataMap.GetLng("idKigyoCd", 0)
    aplngTenpoCd                = apRequestDataMap.GetLng("idTenpoCd", 0)
    aplngPosType                = apRequestDataMap.GetLng("idPosType", 0)
    aplngPosKigyoCd             = apRequestDataMap.GetLng("idPosKigyoCd", 0)
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        Dim xlngValidateResult
        xlngValidateResult = afValidateTanmatsuNoJounalize(aplngPosKigyoCd, apstrTanmatsuNo)
        'メイン処理呼び出し
        If xlngValidateResult = 0 Then
            '未使用端末番号（使用OK、ステータスは正常のまま）
        ElseIf xlngValidateResult = 1 Then
            '重複あり
            aplngResultCode = P_CON_RESULT_COPY_CODE_DUPE
        Else
            'エラー（ステータスは関数内でセット済み）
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
    Dim xlngKigyoCd_Dupe
    Dim xlngTenpoCd_Dupe
    Dim xMessage

    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case P_CON_RESULT_COPY_CODE_DUPE
        '"重複エラー"
        xMessage = "指定した端末番号は使用中です"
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
,"strResultMessage"      : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
