<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf610/0common_vbscript.asp"-->
<!--#INCLUDE FILE="../tmf610/config_shain_Control.asp"-->
<%
'************************************************************************
'*  モジュール名    : config_shain_ajax_getKintaiKihonInfo.asp
'*  機能概要        : 勤怠基本マスタ情報を取得する
'*  備考            : 旧店舗切替時に勤怠基本マスタから情報再取得を行う
'*  更新履歴        : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*				    : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'************************************************************************
    '■変数宣言
    Dim apRequestDataMap
    Dim aplngKigyoCode
    Dim apintTenpoCode
    Dim apKintaiKihonInfoDataTbl()  '勤怠基本マスタデータリスト
    Dim apKintaiKihonInfoDataCnt    '勤怠基本マスタデータ数（1のはず）
    Dim apintResultCode
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    aplngKigyoCode = apRequestDataMap.GetLng("lngKigyoCode", 0)
    apintTenpoCode = apRequestDataMap.GetInt("intTenpoCode", 0)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_GetKintaiKihonInfo()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_GetKintaiKihonInfo()
    Set apRequestDataMap = Nothing
    
Sub asMain_GetKintaiKihonInfo()
'************************************************************************
'*  関数名      : Sub asMain_GetKintaiKihonInfo()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'************************************************************************
    
    If Not(afGetKintaiKihonInfoData(aplngKigyoCode, apintTenpoCode, apKintaiKihonInfoDataTbl, apKintaiKihonInfoDataCnt)) Then
        apintResultCode = G_CON_RESULT_CODE_NG
    End If
    
End Sub


Sub asCreateJSON_GetKintaiKihonInfo()
'************************************************************************
'*  関数名      : Sub asCreateJSON_GetKintaiKihonInfo()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"正常に終了しました。"
        xMessage = MSG_INF015
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"        : <% cwStr(apintResultCode) %>
,"strResultMessage"     : "<% Response.Write xMessage %>"
<%  If apintResultCode = 0 Then %>
,"intKotsuhiSiharaimoto": <% = apKintaiKihonInfoDataTbl(0, 0) %>
<%  End If %>
}
<%
End Sub
%>
