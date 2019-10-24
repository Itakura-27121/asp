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
'*  モジュール名    : TenpoSelect_ajax.asp
'*  機能概要        : 店舗セレクトボックスの中身を変更する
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
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintFlgTenpoTanka	'店舗単価適用フラグ(0:適用しない 1:適用する 9:全て)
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
	xintFlgNoSelect		= cfRequestToCInt("intFlgNoSelect", 0)
	xintFlgTenpoTanka	= cfRequestToCInt("intFlgTenpoTanka", 9)
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(TenpoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " WK_店舗.店舗CD"
	xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	Select Case xintFlgTenpoTanka
	Case 0	'店舗単価適用しない
		xSql = xSql & " WHERE [M_店舗].[FC区分] = 0"
	Case 1	'店舗単価適用する
		xSql = xSql & " WHERE [M_店舗].[FC区分] = 1"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_店舗.表示順"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(TenpoSelect_ajax.asp)", "selectbox_param", apblnConst_DebugMode) = SQL_NG Then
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
	xValue = "0"
	xText  = "全店舗"
	%>
	<option class="opt_<% = xstrSelectId %>" id="idOption0_<% = xstrSelectId %>" value="<% = xValue %>"><% = xText %></option>
	<%
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			xValue = xDataListTbl(0, xIdx)
			xText  = xDataListTbl(1, xIdx)
			%><option class="opt_<% = xstrSelectId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
