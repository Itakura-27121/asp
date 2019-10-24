<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="./HacchuMotoShiiresakiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuMotoShiiresakiSelect_ajax.asp
'*  機能概要        : 発注元仕入先(仕入先発注用)セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xintFlagNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する(※初期値))
	Dim xintFlagNoMiddle		'中帳合無し表示フラグ(0:表示しない(※初期値) 1:表示する)
	Dim xintValueType			'値の持ち方（0:発注元仕入先CD、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xCode
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCInt("intLogonEigyoshoCd", 0)
	xintFlagNoSelect			= cfRequestToCInt("intFlagNoSelect", 0)
	xintFlagNoMiddle			= cfRequestToCInt("intFlagNoMiddle", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_HACCHU_MOTO_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示発注元仕入先リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuMotoShiiresakiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",ISNULL(自社管理情報.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注元仕入先CD])"
	xSql = xSql & " FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON 自社管理情報.[仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 自社管理情報.[取引仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " WHERE [M_仕入先発注_仕入先関連].[発注先仕入先CD] = ?"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_営業所関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_営業所関連].[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_営業所関連].[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_営業所関連].[発注先営業所CD] = ?"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " ISNULL(自社管理情報.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注元仕入先CD])"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xintLogonEigyoshoCd, 3, 0)	'営業所CD…Numeric(3, 0)
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuMotoShiiresakiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	
	If xintFlagNoSelect > 0 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = cfGetNoSelectLabelName(G_CON_NOSELECT_LABEL_TYPE_BLANK)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	If xintFlagNoMiddle > 0 Then
		'先頭の中帳合無し<option>を作成
			xValue = "-1"
			xText  = "中帳合無し"
			xOptionId = "idOption_" & xstrSelectId & "_" & xValue
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_HACCHU_MOTO_SHIIRESAKI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xCode  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %> code_<% = xCode %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>
