<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../sql/bumonSQL.asp"-->
<%
'************************************************************************
'*  ファイル名  : bumon.asp
'*  機能概要    : 部門セレクトボックスのデータを返却する(ajax用)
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
    Dim xstrTenpoIndex          '選択店舗表示順(カンマ区切り)
    Dim xblnDistinct            'コード・名称による重複排除するか否か
    Dim xstrBumonBaseDate       '部門基点日
    '・その他の変数
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xPkey
    Dim xCode
    Dim xName
    Dim xCodeName
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xlngFcMode              = apRequestDataMap.GetLng("lngFcMode", G_CON_FC_MODE_NORMAL)
    xlngTenpoKubun          = apRequestDataMap.GetLng("lngTenpoKubun", G_CON_TENPO_KBN_ALL)
    xstrBaseDate            = apRequestDataMap.GetStr("strBaseDate")
    xlngKigyoCode           = apRequestDataMap.GetLng("lngKigyoCode", 0)
    xstrTenpoIndex          = apRequestDataMap.GetStr("strTenpoIndex")
    xblnDistinct            = apRequestDataMap.GetBool("blnDistinct")
    xstrBumonBaseDate       = apRequestDataMap.GetStr("strBumonBaseDate")
    If xstrTenpoIndex = "" Then
        xstrTenpoIndex = "0"
    End If
    If xstrBumonBaseDate = "" Then
        xstrBumonBaseDate = xstrBaseDate
    End If
    
    '--------------------------------------------------------
    ' リスト取得
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    xSql = cfGetListQuery_for_bumon(xlngFcMode, xlngTenpoKubun, xstrBaseDate, xlngKigyoCode, xstrTenpoIndex, xblnDistinct, xstrBumonBaseDate, "0", "9999", "", xParameterList)
    
    'SQL実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "csAjaxMain(bumon.asp)")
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
            If xblnDistinct Then
                xCode = xDBResult.RecordTbl(0, xIdx)
                xName = xDBResult.RecordTbl(1, xIdx)
                xCodeName = Right("0000" & xDBResult.RecordTbl(0, xIdx), 4) & xDBResult.RecordTbl(1, xIdx)
            Else
                xPkey = Right("00000000" & xDBResult.RecordTbl(0, xIdx), 8) & Right("0000" & xDBResult.RecordTbl(1, xIdx), 4) & Right("0000" & xDBResult.RecordTbl(2, xIdx), 4)
                xCode = xDBResult.RecordTbl(2, xIdx)
                xName = xDBResult.RecordTbl(3, xIdx)
                xCodeName = Right("0000" & xDBResult.RecordTbl(2, xIdx), 4) & xDBResult.RecordTbl(3, xIdx)
            End If
            If xIdx > 0 Then
                Response.Write ","
            End If
            If xblnDistinct Then
                Response.Write "{""code"" : """ & xCode & """"
                Response.Write ",""name"" : """ & xName & """"
                Response.Write ",""codename"" : """ & xCodeName & """"
                Response.Write "}"
            Else
                Response.Write "{""pkey"" : """ & xPkey & """"
                Response.Write ",""code"" : """ & xCode & """"
                Response.Write ",""name"" : """ & xName & """"
                Response.Write ",""codename"" : """ & xCodeName & """"
                Response.Write "}"
            End If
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
