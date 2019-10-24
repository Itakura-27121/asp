<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************************
%>
<!--#INCLUDE FILE="../tarc10/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_ReferLimitDate.asp"-->
<%
Response.Clear()
'************************************************************************************
'*  ファイル名  : kensakuAjax_ReferLimitDate.asp
'*  機能概要    : 企業セレクト変更時のajax処理
'*  備考        : テーブル参照下限日付の取得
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
    agstrLogName                  = apRequestDataMap.GetStr("strLogName")
    aplngKigyoCD	              = apRequestDataMap.GetLng("lngKigyoCd", 0)
    apstrDefDate                  = apRequestDataMap.GetStr("strDefDate")
    apstrWorkCreateDate_LimitDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate_LimitDate", cfSetDatetime())
    aplngResultCode               = G_CON_RESULT_CODE_SUCCESSFUL
        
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
        Call asCreateHtml_ReferLimitDate()
    Else
        Call asCreateHtml_ReferLimitDate_Error()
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
    Dim xResultCode

    'ワークに登録した参照年度・参照月度を取得
	xResultCode = cfGetReferLimitDate_ByWorkTable("A_月別時間別客層2017F",cfIIf(aplngKigyoCD = 0,"",aplngKigyoCD),apstrWorkCreateDate_LimitDate,apReferLimitNendoGatsudo)
    Select Case xResultCode
    Case SQL_SUCCESS
        'ＯＫ
        Call csWriteDebugLog("sample", "参照下限期間表示用テキスト＝" & apReferLimitNendoGatsudo.LimitText)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    'ワークに登録した参照日を取得
	xResultCode = cfGetReferLimitDate_ByWorkTable("A_日別時間別客層2017F",cfIIf(aplngKigyoCD = 0,"",aplngKigyoCD),apstrWorkCreateDate_LimitDate,apReferLimitDate)
    Select Case xResultCode
    Case SQL_SUCCESS
        'ＯＫ
        Call csWriteDebugLog("sample", "参照下限期間表示用テキスト＝" & apReferLimitDate.LimitText)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
End Sub

Sub asCreateHtml_ReferLimitDate_Error()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_ReferLimitDate_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="text" id="hidReferLimitDateResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
