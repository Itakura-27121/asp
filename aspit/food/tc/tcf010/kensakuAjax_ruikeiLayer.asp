<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf010/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_ruikeiLayer.asp
'*  機能概要    : 累計金額/原価表示レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim aplngKingaku
    Dim aplngGenka
    Dim apcurGenkaRate
    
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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrMenuWorkCreateDate = apRequestDataMap.GetStr("strMenuWorkCreateDate")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    aplngKingaku    = 0
    aplngGenka      = 0
    apcurGenkaRate  = 0
    
    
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
    Call asCreateJSON_registLayer()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    '--------------------------------------------------------
    ' データ取得処理
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CEILING(SUM([売価金額])) AS 累計金額"
    xSql = xSql & ",CEILING(SUM([原価金額])) AS 累計原価"
    xSql = xSql & ",ROUND(ISNULL(CEILING(SUM([原価金額])) / NULLIF(CEILING(SUM([売価金額])), 0), 0) * 100, 1) AS 累計原価率"
    xSql = xSql & " FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuAjax_ruikeiLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngKingaku    = cfTryCLng(xDBResult.RecordTbl(0,0), 0)
        aplngGenka      = cfTryCLng(xDBResult.RecordTbl(1,0), 0)
        apcurGenkaRate  = cfTryCCur(xDBResult.RecordTbl(2,0), 0)
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("asAjaxMain(kensakuAjax_ruikeiLayer.asp):SQL_DATA_NONE", xSql, xParameterList)
        aplngResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Sub


Sub asCreateJSON_registLayer()
'************************************************************************
'*  関数名      : Sub asCreateJSON_registLayer()
'*  機能概要    : 累計金額/原価表示レイヤ用JSONを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strKingaku"       : "<% cwStr(cfFormatCommaNumber(aplngKingaku, 0)) %>"
,"strGenka"         : "<% cwStr(cfFormatCommaNumber(aplngGenka, 0)) %>"
,"strGenkaRate"     : "<% cwStr(afFormatCommaRate(apcurGenkaRate, 1)) %>"
}
<%
End Sub
%>
