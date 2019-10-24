<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (共通化も念頭に置いて少な目のINCLUDE)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_searchShokuzai.asp
'*  機能概要    : 食材コード検索処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim apRequestDataMap
    Dim aplngResultCode
    Dim apDBResult
    
    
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
    agstrLogName    = apRequestDataMap.GetStr("strLogName")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
    Call asCreateJSON_SearchShokuzai()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Dim xlngKigyoCd
    Dim xlngShiiresaki
    Dim xlngHaisou
    Dim xstrShokuzaiCd
    Dim xstrTargetDate
    Dim xSql
    Dim xParameterList
    Dim xObjArgument
    Dim xblnExcludeHanseihinHacchuDisabled  '検索条件 - 発注不可半製品を除外するか否か
    
    '検索条件を取得
    xlngKigyoCd     = apRequestDataMap.GetLng("lngKigyoCd", CLng(Trim(Session("wk_ComCd"))))
    xlngShiiresaki  = apRequestDataMap.GetLng("lngShiiresaki", 0)
    xlngHaisou      = apRequestDataMap.GetLng("lngHaisou", 0)
    xstrShokuzaiCd  = apRequestDataMap.GetStr("strShokuzaiCd")
    xstrTargetDate  = apRequestDataMap.GetStr("strTargetDate")
    xblnExcludeHanseihinHacchuDisabled = True
    
    
    Set xParameterList = New ParameterList
    'SQL文
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [M_企業食材].[企業食材CD]"
    xSql = xSql & ",[M_企業食材].[企業食材名称]"
    xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON [M_業者企業食材].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [M_企業食材].[企業食材CD]"
    xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)   '企業CD:Numetic(8,0)
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
    Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)  '企業食材CD:Varchar(13)
    If xlngShiiresaki > 0 Then
        xSql = xSql & " AND [M_業者企業食材].[業者CD] = ?"
        Call xParameterList.AddNumeric(xlngShiiresaki, 8, 0)    '業者CD…Numeric(8, 0)
    End If
    If xlngHaisou > 0 Then
        'KigyoShokuzaiSearch_ajax.asp と合わせるので、配送部門での絞込はなし
    End If
    xSql = xSql & " AND ISNULL([M_業者企業食材].[取扱開始日], '0000/00/00') <= ?"
    xSql = xSql & " AND ISNULL([M_業者企業食材].[取扱終了日], '9999/99/99') >= ?"
    Call xParameterList.AddVarchar(xstrTargetDate, 10)          '取扱開始日, varchar(10)
    Call xParameterList.AddVarchar(xstrTargetDate, 10)          '取扱終了日, varchar(10)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [M_大分類] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
    xSql = xSql & ")"
    If xblnExcludeHanseihinHacchuDisabled Then
        xSql = xSql & " AND ([M_企業食材].[半製品区分] = 0 OR [M_企業食材].[配送区分] = 1 OR [M_企業食材].[配送部門CD] > 0)"
    End If
    Set xObjArgument = Nothing
    
    'SQL発行
    Set apDBResult = cfSelectArrayData(xSql, xParameterList, "afGetEditablKamoku(kensaku_vbs.asp)")
    Select Case apDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Sub


Sub asCreateJSON_SearchShokuzai()
'************************************************************************
'*  関数名      : Sub asCreateJSON_SearchShokuzai()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strShokuzaiCd"    : "<% cwStr(apDBResult.RecordTbl(0, 0)) %>"
,"strShokuzaiName"  : "<% cwStr(apDBResult.RecordTbl(1, 0)) %>"
}
<%
    Else
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
}
<%
    End If
End Sub
%>
