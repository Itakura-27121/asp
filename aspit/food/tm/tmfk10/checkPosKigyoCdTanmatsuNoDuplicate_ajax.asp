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
'*  ファイル名  : checkPosKigyoCdTanmatsuNoDuplicate_ajax.asp
'*  機能概要    : POS企業CDと端末番号の組み合わせの重複チェック処理
'*  備考        : 
'*  更新履歴    : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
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
    aplngPosKigyoCd             = apRequestDataMap.GetStrNullToDefault("idPosKigyoCdTarget", "")
    apstrTanmatsuNo             = apRequestDataMap.GetStrNullToDefault("idTanmatsuNoTarget", "")
    aplngKigyoCd                = apRequestDataMap.GetLng("idKigyoCd", 0)
    aplngTenpoCd                = apRequestDataMap.GetLng("idTenpoCd", 0)
    aplngPosType                = apRequestDataMap.GetLng("idPosType", 0)
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        Dim xlngValidateResult
        xlngValidateResult = afValidatePosKigyoCdTanmatsuNo(aplngPosKigyoCd, apstrTanmatsuNo)
        'メイン処理呼び出し
        If xlngValidateResult = 0 Then
            '未使用POS企業CD（使用OK、ステータスは正常のまま）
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
    Call asCreateJSON_PosKigyoCdTanmatsuNo()
    Set apRequestDataMap = Nothing
    

Sub asCreateJSON_PosKigyoCdTanmatsuNo()
'************************************************************************
'*  関数名      : Sub asCreateJSON_PosKigyoCdTanmatsuNo()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'************************************************************************
    Dim xMessage

    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case P_CON_RESULT_COPY_CODE_DUPE
        '"重複エラー"
        xMessage = "指定したPOS企業CDと端末番号の組み合わせは使用中です"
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
