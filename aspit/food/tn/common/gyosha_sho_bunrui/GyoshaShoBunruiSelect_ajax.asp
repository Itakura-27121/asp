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
<!--#INCLUDE FILE="./GyoshaShoBunruiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : GyoshaShoBunruiSelect_ajax.asp
'*  機能概要        : 業者小分類(仕入先発注用)セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xstrDaiBunrui			'選択大分類(選択無し時"0")
	Dim xstrChuBunrui			'選択中分類(選択無し時"0")
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(業者中分類)が選択無しの場合選択無しのみ)(※初期値))
	Dim xintValueType			'値の持ち方（0:小分類CD、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xstrDaiBunrui				= cfRequestToCStr("strDaiBunrui")
	xstrChuBunrui				= cfRequestToCStr("strChuBunrui")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_GYOSHA_SHOBUNRUI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	If xintFlgNoSelect = 2 And (xstrDaiBunrui = "0" Or xstrChuBunrui = "0") Then
		xDataListCnt = 0
	Else
		'--------------------------------------------------------
		' 表示業者小分類リスト取得
		'--------------------------------------------------------
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(GyoshaShoBunruiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		xSql = "SELECT"
		xSql = xSql & " [小分類CD]"
		xSql = xSql & ",[小分類名称]"
		xSql = xSql & " FROM [M_業者食材_小分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [仕入先CD] = ?"
		Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		If xstrDaiBunrui <> "0" Then
			xSql = xSql & " AND [大分類CD] = ?"
			Call xParameterList.AddNumeric(CInt(xstrDaiBunrui), 4, 0)	'大分類CD…Numeric(4, 0)
		End If
		If xstrChuBunrui <> "0" Then
			xSql = xSql & " AND [中分類CD] = ?"
			Call xParameterList.AddNumeric(CInt(xstrChuBunrui), 4, 0)	'中分類CD…Numeric(4, 0)
		End If
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [大分類CD]"
		xSql = xSql & ",[中分類CD]"
		xSql = xSql & ",[小分類CD]"
		
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(GyoshaShoBunruiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
			Case G_CON_GYOSHA_SHOBUNRUI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>
