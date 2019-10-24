<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************************
%>
<!--#INCLUDE FILE="../tarc10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************************
'*  ファイル名  : kensakuAjax_selectboxKyakusou.asp
'*  機能概要    : 企業セレクト変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    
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
    aplngKigyoCD	     = apRequestDataMap.GetLng("lngKigyoCd", 0)
    aplngFcMode          = apRequestDataMap.GetLng("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
        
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
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_KyakusouSelect()
    Else
        Call asCreateHtml_KyakusouSelect_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
   
    '客層ﾏｽﾀﾃﾞｰﾀの取得(客層ｾﾚｸﾄﾎﾞｯｸｽ)
	If Not afGetKyakusouMst(aplngKigyoCD) Then
		Exit Sub
	End If
    
End Sub

Sub asCreateHtml_KyakusouSelect_Error()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_KyakusouSelect_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidKyakusouSelectResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
