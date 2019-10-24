<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../sql/kamokuSQL.asp"-->
<%
'************************************************************************
'*  ファイル名  : kamoku.asp
'*  機能概要    : 科目セレクトボックスのデータを返却する(ajax用)
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
    Dim apRequestDataMap    'パラメータリスト取得用
    
    agstrLogName   = "selectbox"
    agblnDebugMode = False
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Set apRequestDataMap = New RequestDataMap
        Call csAjaxMain()
        Set apRequestDataMap = Nothing
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Err.Raise 9999, , "DBConnect Error"
    End If
    
'************************************************************************
'*  関数名      : Sub csAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csAjaxMain()
    '・引継パラメータ
    Dim xlngFcMode              'FCMode(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrBaseDate            '基点日
    Dim xlngKigyoCode           '選択企業CD(選択無し時0)
    Dim xstrSummaryKubun        '集計区分（0:集計科目以外、1:集計科目 ※カンマ区切りで複数指定可・空文字は絞込無し）
    Dim xstrCostKubun           '経費区分（0:仕入、1:経費科目、2:原価科目 ※カンマ区切りで複数指定可・空文字は絞込無し）
    Dim xstrGyomuKubun          '表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用 ※カンマ区切りで複数指定可・空文字は絞込無し）
    '・その他の変数
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xPkey
    Dim xCode
    Dim xName
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xlngFcMode              = apRequestDataMap.GetLng("lngFcMode", G_CON_FC_MODE_NORMAL)
    xlngTenpoKubun          = apRequestDataMap.GetLng("lngTenpoKubun", G_CON_TENPO_KBN_ALL)
    xstrBaseDate            = apRequestDataMap.GetStr("strBaseDate")
    xlngKigyoCode           = apRequestDataMap.GetLng("lngKigyoCode", 0)
    xstrSummaryKubun        = apRequestDataMap.GetStr("strSummaryKubun")
    xstrCostKubun           = apRequestDataMap.GetStr("strCostKubun")
    xstrGyomuKubun          = apRequestDataMap.GetStr("strGyomuKubun")
    
    '--------------------------------------------------------
    ' リスト取得
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    xSql = cfGetListQuery_for_kamoku(xlngFcMode, xlngTenpoKubun, xstrBaseDate, xlngKigyoCode, _
                                     xstrSummaryKubun, xstrCostKubun, xstrGyomuKubun, "0", "9999", "", xParameterList)
    
    'SQL実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "csAjaxMain(kamoku.asp)")
    Set xParameterList = Nothing
    
    '--------------------------------------------------------
    ' 結果返却
    '--------------------------------------------------------
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        Response.Write "{""data"" : ["
        For xIdx = 0 To xDBResult.RecordCnt - 1
            xPkey = Right("00000000" & xDBResult.RecordTbl(0, xIdx), 8) & Right("0000" & xDBResult.RecordTbl(1, xIdx), 4)
            xCode = xDBResult.RecordTbl(1, xIdx)
            xName = xDBResult.RecordTbl(2, xIdx)
            If xIdx > 0 Then
                Response.Write ","
            End If
            Response.Write "{""pkey"" : """ & xPkey & """"
            Response.Write ",""code"" : """ & xCode & """"
            Response.Write ",""name"" : """ & xName & """"
            Response.Write "}"
        Next
        Response.Write "]}"
    Case SQL_DATA_NONE
        Response.Write "{""data"" : []}"
    Case Else
        Set xParameterList = Nothing
        Err.Raise 9999, , "SQL_NG"
    End Select
    
End Sub
%>
