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
<!--#INCLUDE FILE="./ShiiresakiHacchuTenpoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuTenpo_ajax.asp
'*  機能概要        : 仕入先発注店舗(仕入先発注用)セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.5.19  [aspit-developer:#1761]対応 by 吉村
'*                  : Rev 15.5.19  optionタグid名 修正 by 藤本
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xstrShiiresaki			'選択発注元仕入先(選択無し時"0")
	Dim xstrKigyo				'選択仕入先発注企業(選択無し時"0")
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(仕入先発注企業)が選択無しの場合選択無しのみ)(※初期値))
	Dim xintValueType			'値の持ち方（0:仕入先発注店舗CD、その他:エラー）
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
	xstrShiiresaki				= cfRequestToCStr("strShiiresaki")
	xstrKigyo					= cfRequestToCStr("strKigyo")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	If xintFlgNoSelect = 2 And xstrKigyo = "0" Then
		xDataListCnt = 0
	Else
		'--------------------------------------------------------
		' 表示仕入先発注店舗リスト取得
		'--------------------------------------------------------
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHacchuTenpo_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		xSql = xSql & "SELECT"
		xSql = xSql & " [M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & ",ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD], [M_店舗].[店舗CD])"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[仕入先CD] = ?"
		Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_仕入先営業所設定].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = ?"
		Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If xintLogonEigyoshoCd > 0 Then
			xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
			Call xParameterList.AddNumeric(xintLogonEigyoshoCd, 8, 0)	'営業所CD…Numeric(8, 0)
		End If
		If xstrKigyo <> "0" Then
			xSql = xSql & " AND [M_仕入先営業所設定].[企業CD] = ?"
			Call xParameterList.AddNumeric(CLng(xstrKigyo), 8, 0)	'企業CD…Numeric(8, 0)
		End If
		If CLng(xstrShiiresaki) = 0 Then
			'仕入先連動無し or 未選択
		Else
			If CLng(xstrShiiresaki) < 0 Then
				'中帳合なし
				xSql = xSql & " AND NOT EXISTS "
			Else
				'仕入先
				xSql = xSql & " AND EXISTS "
			End If
			xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [M_仕入先営業所設定].[仕入先CD]"
			xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = [M_仕入先営業所設定].[営業所CD]"
			xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = [M_仕入先営業所設定].[企業CD]"
			xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = [M_仕入先営業所設定].[店舗CD]"
			If CLng(xstrShiiresaki) > 0 Then
				xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元仕入先CD] = ?"
				Call xParameterList.AddNumeric(xstrShiiresaki, 8, 0)	'仕入先CD…Numeric(8, 0)
			End If
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY"
		xSql = xSql & " ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD], [M_店舗].[店舗CD])"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShiiresakiHacchuTenpo_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	
	If xintFlgNoSelect > 0 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = cfGetNoSelectLabelName(G_CON_NOSELECT_LABEL_TYPE_BLANK)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE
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
