<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_changeKigyo.asp
'*  機能概要    : 企業名セレクト変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim apintList				'選択データの値（企業CD）
	Dim aplngKigyoCd			'企業CD
	Dim apstrLastUpdateDate		'最終更新日
	Dim apintDisplayPattern		'表示パターン
	Dim apintDisplayCodeType	'表示食材コード
	Dim apintOutputUnit			'出力単位
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("strLogName")
	aplngKigyoCd		= cfRequestToCLng("lngKigyoCd", 0)
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_ChangeKigyo()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_ChangeKigyo()
	
Sub asMain_ChangeKigyo()
'************************************************************************
'*  関数名      : Sub asMain_ChangeKigyo()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	apstrLastUpdateDate = ""
	apintDisplayPattern = P_CON_DISPLAY_PATTERN_HEAD_0_LF_0
	apintDisplayCodeType = P_CON_DISPLAY_CODE_TYPE_JISHA_CODE
	apintOutputUnit = P_CON_OUTPUT_UNIT_KIGYO
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " MAX([更新日付]) AS 更新日付"
	xSql = xSql & " FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, apstrLastUpdateDate, "asMain_ChangeKigyo(meisai_ajax_changeKigyo.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
	End Select
	xParameterList.Clear()
	
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [表示パターン]"
	xSql = xSql & ",[表示食材コード]"
	xSql = xSql & ",[出力単位]"
	xSql = xSql & " FROM [M_仕入先発注_オーダーブック表示条件] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asMain_ChangeKigyo(meisai_ajax_changeKigyo.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		apintDisplayPattern		= cfTryCInt(xTempTbl(0,0), apintDisplayPattern)
		apintDisplayCodeType	= cfTryCInt(xTempTbl(1,0), apintDisplayCodeType)
		apintOutputUnit			= cfTryCInt(xTempTbl(2,0), apintOutputUnit)
	End Select
	
End Sub
	
Sub asCreateJSON_ChangeKigyo()
'************************************************************************
'*  関数名      : Sub asCreateJSON_ChangeKigyo()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xstrLastUpdateDate
	Dim xstrLastUpdateDate_R
	Dim xstrLastUpdateDate_Y
	Dim xstrLastUpdateDate_M
	Dim xstrLastUpdateDate_D
	Dim xstrLastUpdateDate_HH
	Dim xstrLastUpdateDate_MM
	Dim xstrLastUpdateDate_SS
	If apstrLastUpdateDate <> "" Then
		xstrLastUpdateDate_Y = cfYear(apstrLastUpdateDate)
		xstrLastUpdateDate_M = cfMonth(apstrLastUpdateDate)
		xstrLastUpdateDate_D = cfDay(apstrLastUpdateDate)
		xstrLastUpdateDate_HH = cfHour(apstrLastUpdateDate)
		xstrLastUpdateDate_MM = cfMinute(apstrLastUpdateDate)
		xstrLastUpdateDate_SS = cfSecond(apstrLastUpdateDate)
		xstrLastUpdateDate = xstrLastUpdateDate_Y & "年" & xstrLastUpdateDate_M & "月" & xstrLastUpdateDate_D & "日"
		xstrLastUpdateDate = xstrLastUpdateDate & " " & xstrLastUpdateDate_HH & ":" & xstrLastUpdateDate_MM
		xstrLastUpdateDate_R = "最終更新日：" & xstrLastUpdateDate_Y & "年" & xstrLastUpdateDate_M & "月" & xstrLastUpdateDate_D & "日 "
		xstrLastUpdateDate_R = xstrLastUpdateDate_R & xstrLastUpdateDate_HH & ":" & xstrLastUpdateDate_MM
	Else
		xstrLastUpdateDate_Y = ""
		xstrLastUpdateDate_M = "99"
		xstrLastUpdateDate_D = "99"
		xstrLastUpdateDate = ""
		xstrLastUpdateDate_R = ""
	End If
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strLastUpdateDate"   : "<% = xstrLastUpdateDate %>",
"strLastUpdateDate_R" : "<% = xstrLastUpdateDate_R %>",
"strLastUpdateDate_Y" : "<% = xstrLastUpdateDate_Y %>",
"strLastUpdateDate_M" : "<% = xstrLastUpdateDate_M %>",
"strLastUpdateDate_D" : "<% = xstrLastUpdateDate_D %>",
"intDisplayPattern"   : <% = apintDisplayPattern %>,
"intDisplayCodeType"  : <% = apintDisplayCodeType %>,
"intOutputUnit"       : <% = apintOutputUnit %>
}
<%
End Sub
%>
