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
'*  ファイル名  : refreshZentenNextButton_ajax.asp
'*  機能概要    : 全店準拠の「次へ」ボタン表示有無
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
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
    aplngKigyoCd                = apRequestDataMap.GetLng("idKigyoCd", 0)
    aplngPosType                = apRequestDataMap.GetLng("idPosType", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogDebug("MAIN(refreshZentenNextButton_ajax.asp)", "agstrLogName:" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshZentenNextButton_ajax.asp)", "aplngKigyoCd:" & aplngKigyoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshZentenNextButton_ajax.asp)", "aplngPosType:" & aplngPosType, agblnDebugMode)

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asDBMain
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_RefreshZentenNextButton()
    Set apRequestDataMap = Nothing
    

Sub asDBMain()
'************************************************************************
'*  関数名      : asDBMain()
'*  機能概要    : DB取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    '全店設定の取得
    If Not afGetPosTypeInformation() Then
        Exit Sub
    End If

    If Not afGetZentenInformation() Then
        Exit Sub
    End If

End Sub

Sub asCreateJSON_RefreshZentenNextButton()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xMessage
    Dim xlngUsableNextButton
    xlngUsableNextButton = 0
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select

    If apPosTypeInformation.RecordCnt <> 0 Then
        If cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_GAMEN7, 0)) = 1 Or _
           cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_GAMEN8, 0)) = 1 Then
            xlngUsableNextButton = 1
        End If
    End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"lngZentenExist"   : <% cwStr(apZentenInformation.RecordCnt) %>
,"lngUsableNextButton"   : <% cwStr(xlngUsableNextButton) %>
}
<%
End Sub
%>
