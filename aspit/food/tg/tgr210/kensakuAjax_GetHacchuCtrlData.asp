<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgr210/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_GetHacchuCtrlData.asp
'*  機能概要    : M_発注ｺﾝﾄﾛｰﾙのデータ取得のajax処理(部門→発注分類セレクトの連携可否判断で使用)
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim aplngHacchuRecordCnt
Dim aparrHacchuRecordTbl()
Dim aplngZaikoRecordCnt
Dim aparrZaikoRecordTbl()
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apintFcMode                      = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    aplngKigyoCd                     = apRequestDataMap.GetLng("lngKigyo", aplngLogonKigyoCd)
    apintTenpoCd                     = apRequestDataMap.GetInt("intTenpo", apintLogonTenpoCd)    
	apstrKitenDay                    = apRequestDataMap.GetStr("idSelect_Common_KitenDay")

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_GetKigyoData()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_HacchuCtrlData()
    Set apRequestDataMap = Nothing
    
Sub asMain_GetKigyoData()
'************************************************************************
'*  関数名      : Sub asMain_GetKigyoData()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
        
	Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    xSql = xSql & "    ,MAX(発注分類表示制御使用ﾌﾗｸﾞ_部門) "
    xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ  WITH(NOLOCK)"
    
    '店舗情報のSQL(店舗ログイン時以外)
    If Not apblnIsTenpo Then
	    '店舗情報のSQL
	    xSql = xSql & " INNER JOIN ( "
	    xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, apintTenpoCd, xParameterList)
		xSql = xSql & "     ) AS WK_選択店舗"
		xSql = xSql & "     ON WK_選択店舗.企業CD = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD]"
	Else
		xSql = xSql & " WHERE M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	End If
	
	xSql = xSql & " GROUP BY M_発注ｺﾝﾄﾛｰﾙ.企業CD "


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngHacchuRecordCnt, aparrHacchuRecordTbl, "asMain_GetKigyoData(kensakuAjax_GetHacchuCtrlData.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase aparrHacchuRecordTbl
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Sub
    End Select
    
    
    '在庫ｺﾝﾄﾛｰﾙの取得
	xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     M_在庫ｺﾝﾄﾛｰﾙ.企業CD "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分 "
    xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ  WITH(NOLOCK)"
    If Not apblnIsTenpo Then
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, apintTenpoCd, xParameterList)
	    xSql = xSql & " ) WK_店舗 "
	    xSql = xSql & " ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = WK_店舗.企業CD "
    Else
		xSql = xSql & " WHERE M_在庫ｺﾝﾄﾛｰﾙ.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	End If
	xSql = xSql & " GROUP BY "
    xSql = xSql & "     M_在庫ｺﾝﾄﾛｰﾙ.企業CD "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分 "
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngZaikoRecordCnt, aparrZaikoRecordTbl, "asMain_GetKigyoData(kensakuAjax_GetHacchuCtrlData.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Erase aparrZaikoRecordTbl
        Exit Sub
    Case Else
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Sub
    End Select
    
End Sub


Sub asCreateJSON_HacchuCtrlData()
'************************************************************************
'*  関数名      : Sub asCreateJSON_HacchuCtrlData()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
    Dim xintHacchuBunruiBumonRendoFlg
    Dim xintBumon_NoConfigFlg
    
    xintBumon_NoConfigFlg = 0
    xintHacchuBunruiBumonRendoFlg = 0
    
    If( aplngHacchuRecordCnt > 0 )Then
    	xintHacchuBunruiBumonRendoFlg = CDbl(aparrHacchuRecordTbl(1,0))
    End If
    
    If( aplngZaikoRecordCnt > 0 )Then
    	'棚卸区分が部門単位以外の場合にのみ部門セレクトに「未設定」を表示
    	If( CDbl(aparrZaikoRecordTbl(1,0)) <> 1 )Then
	    	xintBumon_NoConfigFlg = 1
	    End If
	End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"                : <% cwStr(apintResultCode) %>
,"intHacchuBunruiBumonRendoFlg" : <% cwStr(xintHacchuBunruiBumonRendoFlg) %>
,"intBumon_NoConfigFlg"         : <% cwStr(xintBumon_NoConfigFlg) %>
}
<%
End Sub
%>
