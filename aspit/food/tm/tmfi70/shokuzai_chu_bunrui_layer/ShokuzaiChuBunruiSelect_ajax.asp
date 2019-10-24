<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../const.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShokuzaiChuBunruiSelect_ajax.asp
'*  機能概要        : 食材中分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		'セレクトボックスのID
	Dim xintMode			'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	'ログオン企業CD
	Dim xstrLogonUserId		'ログオンユーザID
	Dim xintTenpoKubun		'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		'基点日
	Dim xlngSelKigyoCd		'選択企業CD(選択無し時0)
	Dim xstrDaiBunrui		'選択大分類(選択無し時"0")
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId		= cfRequestToCStr("strSelectId")
	xintMode			= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd	= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId		= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun		= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay		= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd		= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrDaiBunrui		= cfRequestToCStr("strDaiBunrui")
	xintFlgNoSelect		= cfRequestToCInt("intFlgNoSelect", 0)
	
	'--------------------------------------------------------
	' 表示食材中分類リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(ShokuzaiChuBunruiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [M_中分類].[大分類CD]"
	xSql = xSql & ",[M_中分類].[中分類CD]"
	xSql = xSql & ",[M_中分類].[中分類名称]"
	xSql = xSql & " FROM [M_中分類]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",MIN(表示順) AS 表示順"
	xSql = xSql & " FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " GROUP BY "
	xSql = xSql & " 企業CD"
	xSql = xSql & ") AS WK_企業"
	xSql = xSql & " ON WK_企業.企業CD = [M_中分類].[企業CD]"
	If xstrDaiBunrui <> "0" Then
		xSql = xSql & " WHERE [M_中分類].[大分類CD] = ?"
		Call xParameterList.AddNumeric(CInt(Right(xstrDaiBunrui, 4)), 4, 0)	'大分類CD…Numeric(4, 0)
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_企業.表示順"
	xSql = xSql & ",[M_中分類].[企業CD]"
	xSql = xSql & ",[M_中分類].[大分類CD]"
	xSql = xSql & ",[M_中分類].[中分類CD]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShokuzaiChuBunruiSelect_ajax.asp)", "selectbox_param", apblnConst_DebugMode) = SQL_NG Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
	End If
	Set xParameterList = Nothing
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintFlgNoSelect = 1 Then
		'先頭の選択無し<option>を作成
			xValue = P_CON_NO_SELECT
			xText  = "選択無し"
		%><option class="opt_<% = xstrSelectId %>" id="idOption0_<% = xstrSelectId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	xValue = "00000000"
	xText  = "全中分類"
	%>
	<option class="opt_<% = xstrSelectId %>" id="idOption0_<% = xstrSelectId %>" value="<% = xValue %>"><% = xText %></option>
	<%
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			xValue = Right("0000" & xDataListTbl(0, xIdx), 4) & Right("0000" & xDataListTbl(1, xIdx), 4)
			xText  = xDataListTbl(2, xIdx)
			%><option class="opt_<% = xstrSelectId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
