<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : bankBranchSelect_ajax.asp
'*  機能概要        : 銀行支店セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 17.3.2  新規作成　レスポンス対応（銀行・銀行支店セレクトをajaxにて処理） by 酒匂
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xlngSelGinkoCd			'選択銀行CD(選択無し時0)
	Dim xlngFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(銀行)が選択無しの場合選択無しのみ)
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xArray
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xlngSelGinkoCd				= cfRequestToCLng("lngSelGinkoCd", 0)
	xlngFlgNoSelect				= cfRequestToCLng("lngFlgNoSelect", 0)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	Set objBASP = Nothing

	
	'--------------------------------------------------------
	' 表示銀行支店リスト取得
	'--------------------------------------------------------
	If xlngFlgNoSelect = 2 And xlngSelGinkoCd = 0 Then
		'選択無しのみ
		xDataListCnt = 0
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(bankBranchSelect_ajax.asp):" & err.Description, "Error", "gmf110")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		xSql = "SELECT"
		xSql = xSql & " [M_銀行支店].[銀行CD]"
		xSql = xSql & ",[M_銀行支店].[銀行支店CD]"
		xSql = xSql & ",[M_銀行支店].[支店名]"
		xSql = xSql & " FROM [M_銀行支店] WITH(NOLOCK)"

		xSql = xSql & " WHERE [M_銀行支店].[銀行CD]= ?"
		Call xParameterList.AddNumeric(xlngSelGinkoCd, 4, 0)	'銀行CD…Numeric(4, 0)
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [M_銀行支店].[銀行CD]"
		xSql = xSql & ",[M_銀行支店].[銀行支店CD]"
		
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(bankBranchSelect_ajax.asp)", "gmf110", xblnDebugMode) = SQL_NG Then
			Set xParameterList = Nothing
			Call cfCloseDatabase
			Response.End()
		End If
		Set xParameterList = Nothing
		'DB接続解除
		Call cfCloseDatabase
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xlngFlgNoSelect > 0 Then
		'先頭の選択無し<option>を作成
			xValue = "NOSELECT"
			xText  = "選択なし"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% cwStr(xstrSelectId) %>" id="<% cwStr(xOptionId) %>" value="<% cwStr(xValue) %>"><% cwStr(xText) %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
            xValue = xDataListTbl(1, xIdx)
			xText  = xDataListTbl(2, xIdx)
			xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			%><option class="opt_<% cwStr(xstrSelectId) %>" id="<% cwStr(xOptionId) %>" value="<% cwStr(xValue) %>"><% cwStr(xText) %></option><%
		Next
	End If
%>
