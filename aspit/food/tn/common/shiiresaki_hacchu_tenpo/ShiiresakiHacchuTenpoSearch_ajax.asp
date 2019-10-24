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
'*  機能概要        : 仕入先発注店舗検索レイヤー(仕入先発注用)の検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 14.5.19  [aspit-developer:#1761]対応 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xstrShiiresaki			'選択発注元仕入先(選択無し時"0")
	Dim xstrKigyo				'選択仕入先発注企業(選択無し時"0")
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(仕入先発注企業)が選択無しの場合選択無しのみ)(※初期値))
	Dim xintDispMaxCnt			'1ページ最大表示件数
	Dim xstrCodeFrom			'検索条件 - コード(From)
	Dim xstrCodeTo				'検索条件 - コード(To)
	Dim xstrName				'検索条件 - 名称
	Dim xintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			'検索開始レコード位置
	Dim xblnMultipleFlg			'マルチ選択フラグ
	Dim xstrSelectedVal			'セレクトボックス選択の値
	Dim xstrSecond				'二番目のレイヤの場合"Second"
	Dim xintValueType			'値の持ち方（0:仕入先発注店舗CD、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xParameterList
	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t_Select_Param()) Then
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(ShiiresakiHacchuTenpo_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCInt("intLogonEigyoshoCd", 0)
	xstrShiiresaki				= cfRequestToCStr("strShiiresaki")
	xstrKigyo					= cfRequestToCStr("strKigyo")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xstrCodeFrom				= cfRequestToCStr("strCodeFrom")
	xstrCodeTo					= cfRequestToCStr("strCodeTo")
	xstrName					= cfRequestToCStrWithBASP("strName", objBASP)
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xblnMultipleFlg				= (cfRequestToCStr("blnMultipleFlg") = "true")
	xstrSelectedVal				= "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond					= cfRequestToCStr("strSecond")
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	Set objBASP = Nothing
	
	If xintFlgNoSelect = 2 And xstrKigyo = "0" Then
		xDataListCnt = 0
		xResult = SQL_DATA_NONE
	Else
		'--------------------------------------------------------
		' 表示仕入先発注店舗リスト取得
		'--------------------------------------------------------
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHacchuTenpo_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
			Exit Sub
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
		If xstrCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD], [M_店舗].[店舗CD]) >= ?"
			Call xParameterList.AddVarchar(xstrCodeFrom, 20)	'店舗自社管理CD…Varchar(20)
		End If
		If xstrCodeTo <> "" Then
			xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD], [M_店舗].[店舗CD]) <= ?"
			Call xParameterList.AddVarchar(xstrCodeTo, 20)		'店舗自社管理CD…Varchar(20)
		End If
		If xstrName <> "" Then
			xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
			Call xParameterList.AddVarchar("%" & xstrName & "%", 52)	'仕入先名称…Varchar(50)
		End If
		xSql = xSql & " ORDER BY"
		xSql = xSql & " ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD], [M_店舗].[店舗CD])"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		'SQL実行
		xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(ShiiresakiHacchuTenpo_ajax.asp)", "selectbox_param", xblnDebugMode)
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
	Select Case xResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call csShiiresakiHacchuTenpo_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csShiiresakiHacchuTenpo_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csShiiresakiHacchuTenpo_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csShiiresakiHacchuTenpo_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xintValueType, xstrSecond)
	End Select
	
End Sub

Sub csShiiresakiHacchuTenpo_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csShiiresakiHacchuTenpo_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csShiiresakiHacchuTenpo_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vintValueType, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csShiiresakiHacchuTenpo_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xValue
	Dim xCode
	Dim xName
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteShiiresakiHacchuTenpoSearch<% = vSecond %>_TN(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteShiiresakiHacchuTenpoSearch<% = vSecond %>_TN(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_ShiiresakiHacchuTenpoSearchMultiSelect<% = vSecond %>_TN('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_ShiiresakiHacchuTenpoSearchMultiSelect<% = vSecond %>_TN('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idShiiresakiHacchuTenpoSearchArea<% = vSecond %>_TN_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteShiiresakiHacchuTenpoSearch<% = vSecond %>_TN(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_header" width="5%"></td>
	<td class="common_search_cell_header" width="15%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% Else %>
	<td class="common_search_cell_header" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% End If %>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
	Select Case vintValueType
	Case G_CON_SHIIRESAKI_HACCHU_TENPO_SELECT_VALUE_TYPE_CODE
		xValue = vDataListTbl(0, xIdx)
	End Select
	xCode = vDataListTbl(2, xIdx)
	xName = cfHtmlEncode(vDataListTbl(1, xIdx))
%>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" class="chk_<% = vSelectId %>" value="<%= xValue %>"
		 onclick="cfOnChangeCheckBox_ShiiresakiHacchuTenpoSearchMultiSelect<% = vSecond %>_TN('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & xValue & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_right">
		<%= xCode %>
	</td>
	<td class="common_search_cell_field cell_left">
		<%= xName %>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_ShiiresakiHacchuTenpoSearch<% = vSecond %>_TN('<% = vSelectId %>', '<%= xValue%>');">
			<%= xCode %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_ShiiresakiHacchuTenpoSearch<% = vSecond %>_TN('<% = vSelectId %>', '<%= xValue%>');">
			<%= xName %>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
