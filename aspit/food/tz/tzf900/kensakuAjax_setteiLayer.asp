<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tzf900/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_setteiLayer.asp
'*  機能概要    : 案件管理レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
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
    aplngRegistMode            = apRequestDataMap.GetStr("lngRegistMode")
    aplngResultCode            = G_CON_RESULT_CODE_SUCCESSFUL
    apstrAnkenNum_Layer        = apRequestDataMap.GetStr("strAnkenNumText_Layer")
    aplngReleasePhase_Layer    = apRequestDataMap.GetLng("lngReleasePhase_Layer",1)
    aplngDisplayCount          = apRequestDataMap.GetLng("lngMeisaiDisplayCount", -1)
    aplngCurrentPage           = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou            = apRequestDataMap.GetLng("lngPageHoukou", 0)
    apstrAnkenNum_Layer        = apRequestDataMap.GetStr("strAnkenNumText_Layer")
    apAddAnkenObjRecord        = apRequestDataMap.GetLng("hidAddAnkenObjRecord", 0)  
    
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
        Call asCreateHtml_AnkenKanriObj()
    Else
        Call asCreateHtml_AnkenKanriObjError()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************

    If Not afGetAnkenNameAnkenKanriObjMaster() Then
        Exit Sub
    End If
    If Not afGetAnkenKanriObjMaster() Then
        Exit Sub
    End If
     
End Sub

Sub asCreateHtml_AnkenKanriObjError()
'************************************************************************
'*  関数名      : Sub asCreateHtml_AnkenKanriObjError()
'*  機能概要    : 処理結果HTMLの出力処理（エラー時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidAnkenSetteiResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>


