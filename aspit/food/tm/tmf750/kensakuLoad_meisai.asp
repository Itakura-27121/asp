<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf750/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
    aplngHaikiKubun             = apRequestDataMap.GetLng("lngHaikiKubun", P_CON_HAIKIKUBUN_ALL)
    apstrHaikiRiyuuCodeFrom     = apRequestDataMap.GetStr("strHaikiRiyuuCodeFrom")
    apstrHaikiRiyuuCodeTo       = apRequestDataMap.GetStr("strHaikiRiyuuCodeTo")
    aplngHaikiRiyuuCodeMethod   = apRequestDataMap.GetLng("lngHaikiRiyuuCodeMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrHaikiRiyuuName         = apRequestDataMap.GetStr("strHaikiRiyuuName")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngRcdNumber              = apRequestDataMap.GetLng("lngRcdNumber", 0)
    aplngPageHoukou             = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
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
        Call asCreateHtml_MeisaiSearch()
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
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetHaikiRiyuuMaster() Then
        Exit Sub
    End If
    If apblnMasterExistFlag = false Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


%>