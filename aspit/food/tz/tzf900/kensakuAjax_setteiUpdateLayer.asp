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
    aplngResultCode            = G_CON_RESULT_CODE_NG
    apstrAnkenNum_Layer        = apRequestDataMap.GetStr("strAnkenNumText_Layer")
    aplngReleasePhase_Layer    = apRequestDataMap.GetLng("lngReleasePhase_Layer",1)
    aplngDisplayCount          = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage           = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou            = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber             = apRequestDataMap.GetLng("lngRcdNumber", 0)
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
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
      
        'トランザクション前処理
        If Not afPreTransLogic() Then
            Exit Sub
        End If
        
        'トランザクション主処理
        objConn.BeginTrans
        If afMainTransLogic() Then
            objConn.CommitTrans
        Else
            objConn.RollbackTrans
            Exit Sub
        End If
  
End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult   

    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Set xDBResult = afExistsAnkenKanriMaster()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '他ユーザによる更新あり
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xIdx
    Dim xMaxRecordCnt

    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    '管理_案件オブジェクトマスタの削除
    If Not afDelete_AnkenObjMaster() Then
        Exit Function
    End If
    '管理_案件オブジェクトマスタの登録
    If Not afInsert_AnkenObjMaster() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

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

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        If Cint(aplngRegistMode) = P_CON_SHORI_MODE_UPDATE Then
            '"更新が終了しました。"
            xMessage = MSG_INF003
        End If
    Case G_CON_RESULT_CODE_DUPLICATE
        '"店舗コード「{1}」は登録済みです。"
        xMessage = Replace(Replace(MSG_ERR042, "{0}", "店舗"), "{1}", aplngTenpoCode)
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        xMessage = "他ユーザーにより既に削除されています。"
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
}
<%
End Sub
%>


