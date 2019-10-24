<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf100/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisaiAjax_Reload.asp
'*  機能概要    : 選択履歴データ変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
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
    aplngCompareGeneration      = apRequestDataMap.GetLng("lngGeneration",1)
    apstrChouriKouteihyoId      = apRequestDataMap.GetStr("strChouriKouteihyoId")
    apstrRirekiKoukaiDatetime_0 = apRequestDataMap.GetStr("strRirekiKoukaiDatetime_0")
    apstrRirekiKoukaiDatetime_1 = apRequestDataMap.GetStr("strRirekiKoukaiDatetime_1")
    apstrRirekiKoukaiDatetime_2 = apRequestDataMap.GetStr("strRirekiKoukaiDatetime_2")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")

    
    aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
     Call csCollectOperationLog("比較データ世代切替")
    
    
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
    If aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_KouteihyoMeisai()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
    

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList(aplngCompareGeneration) Then
        Exit Sub
    End If
    
    
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngErrorCode) %>" />
<%  
End Sub
%>
