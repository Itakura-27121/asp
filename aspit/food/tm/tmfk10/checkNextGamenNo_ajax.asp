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
'*  ファイル名  : checkNextGamenNo_ajax.asp
'*  機能概要    : 次画面の番号チェック（画面１よりCall）
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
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
    aplngPosType                = apRequestDataMap.GetLng("idPosType", 0)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogDebug("MAIN(refreshZentenInformation_ajax.asp)", "agstrLogName:" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(refreshZentenInformation_ajax.asp)", "aplngPosType:" & aplngPosType, agblnDebugMode)

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If afGetPosTypeInformation() Then
        '取得OK（取得値そのまま）
    Else
        '取得NG
    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase

    '次画面判定
    Call asGetNextGamenNo    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_NextGamenNo()
    Set apRequestDataMap = Nothing

    
Sub asGetNextGamenNo()
'************************************************************************
'*  関数名      : Sub asGetNextGamenNo()
'*  機能概要    : 次画面番号判定
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    Dim xIdx

    aplngNextGamenNo = 0

    If apPosTypeInformation.RecordCnt = 0 Then
        Exit Sub
    End If

    For xIdx = P_CON_IDX_FORMAT_GAMEN2 To P_CON_IDX_FORMAT_GAMEN9
        If cLng(apPosTypeInformation.RecordTbl(xIdx, 0)) = 1 Then
            aplngNextGamenNo = xIdx - 1
            Exit Sub
        End If
    Next

End Sub


Sub asCreateJSON_NextGamenNo()
'************************************************************************
'*  関数名      : Sub asCreateJSON_NextGamenNo()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xlngUsableZenten

    If apPosTypeInformation.RecordCnt <> 0 Then
        xlngUsableZenten = apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_ZENTENUSE, 0)
    Else 
        xlngUsableZenten = 0
    End If
    Dim xMessage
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
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"lngNextGamenNo"   : <% cwStr(aplngNextGamenNo) %>
}
<%
End Sub
%>
