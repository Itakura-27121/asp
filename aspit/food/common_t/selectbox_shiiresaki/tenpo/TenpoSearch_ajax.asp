<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : TenpoSearch_ajax.asp
'*  機能概要        : 店舗検索レイヤー(仕入先ログイン用)の検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                 : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMstReferType		'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xstrInitSelected		'初期選択リスト(カンマ区切り)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(企業)が選択無しの場合選択無しのみ))
	Dim xintDispMaxCnt			'1ページ最大表示件数
	Dim xstrCodeFrom			'検索条件 - 店舗CD From
	Dim xstrCodeTo				'検索条件 - 店舗CD To
	Dim xstrName				'検索条件 - 店舗名称
	Dim xstrBunsekiGroup		'分析グループ(選択無し時"0")
	Dim xintFlgTenpoTanka		'店舗単価適用フラグ(0:適用しない 1:適用する 9:全て)
	Dim xintFlgHacchuBunrui		'発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			'検索開始レコード位置
	Dim xblnMultipleFlg			'マルチ選択フラグ
	Dim xstrSelectedVal			'選択店舗の値
	Dim xstrSecond				'二番目のレイヤの場合"Second"
	Dim xintValueType			'値の持ち方（100:店舗CD、101:企業CD8桁+店舗CD4桁、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	Dim xintIsChoai				'帳合先フラグ
	Dim xintExcludeUnavailable	'参照不可店舗除外フラグ（0:参照不可店舗を含める、1:参照不可店舗を省く）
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
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(TenpoSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xstrCodeFrom				= cfRequestToCStr("strCodeFrom")
	xstrCodeTo					= cfRequestToCStr("strCodeTo")
	xstrName					= cfRequestToCStrWithBASP("strName", objBASP)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xstrBunsekiGroup			= cfRequestToCInt("strBunsekiGroup", 0)
	xintFlgTenpoTanka			= cfRequestToCInt("intFlgTenpoTanka", 9)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xblnMultipleFlg				= (cfRequestToCStr("blnMultipleFlg") = "true")
	xstrSelectedVal				= "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond					= cfRequestToCStr("strSecond")
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	xintIsChoai					= cfRequestToCInt("intIsChoai", 0)
	xintExcludeUnavailable		= cfRequestToCInt("intExcludeUnavailable", 0)
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "9999"
	End If
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xlngSelKigyoCd = 0 Then
		xResult = SQL_DATA_NONE
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(TenpoSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
			Exit Sub
		End If
		
		Set xParameterList = New ParameterList
		xSql = "SELECT"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "("
		If xintIsChoai = 1 Then
			xSql = xSql & cfGetSelectedTenpoSubQuery_Choai(xlngLogonShiiresakiCd, xintTenpoKubun, xstrKitenDay, xParameterList, xintExcludeUnavailable)
		Else
			xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE2(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList, xintExcludeUnavailable)
		End If
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
		Call xParameterList.AddNumeric(xstrCodeFrom, 4, 0)	'店舗CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(xstrCodeTo, 4, 0)	'店舗CD…Numeric(4, 0)
		If xstrName <> "" Then
			xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
			Call xParameterList.AddVarchar("%" & xstrName & "%", 32)	'店舗名称…Varchar(30)
		End If
		If xstrBunsekiGroup <> "" And xstrBunsekiGroup <> "0" And xstrBunsekiGroup <> "NOSELECT" Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ設定] WITH(NOLOCK)"
			xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = [M_店舗].[企業CD]"
			xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[店舗CD] = [M_店舗].[店舗CD]"
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ].[企業CD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD]"
			xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD]"
			xSql = xSql & ")"
			xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = ?"
			xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD] = ?"
			xSql = xSql & ")"
			Call xParameterList.AddNumeric(Left(xstrBunsekiGroup, 8), 8, 0)	'企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(Right(xstrBunsekiGroup, 4), 4, 0)	'分析ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
		End If
		Select Case xintFlgTenpoTanka
		Case 0	'店舗単価適用しない
			xSql = xSql & " AND [M_店舗].[FC区分] = 0"
		Case 1	'店舗単価適用する
			xSql = xSql & " AND [M_店舗].[FC区分] = 1"
		End Select
		If xintFlgHacchuBunrui = 1 Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_発注分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_発注分類].[企業CD] = [M_店舗].[企業CD]"
			xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_店舗].[店舗CD]"
			xSql = xSql & ")"
		End If
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [M_店舗].[企業CD]"
		xSql = xSql & ",[M_店舗].[店舗CD]"
		'SQL実行
		xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(TenpoSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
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
		Call csTenpoSearch_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csTenpoSearch_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csTenpoSearch_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csTenpoSearch_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xintValueType, xstrSecond)
	End Select
	
End Sub

Sub csTenpoSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csTenpoSearch_CreateMessageHtml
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

Sub csTenpoSearch_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vintValueType, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csTenpoSearch_CreateMeisaiHtml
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
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch<% = vSecond %>_Shiiresaki(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteTenpoSearch<% = vSecond %>_Shiiresaki(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_TenpoSearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_TenpoSearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idTenpoSearchArea<% = vSecond %>_Shiiresaki_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteTenpoSearch<% = vSecond %>_Shiiresaki(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
	Case G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE
		xValue = vDataListTbl(1, xIdx)
	Case G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO
		xValue = Right("00000000" & vDataListTbl(0, xIdx), 8) & Right("0000" & vDataListTbl(1, xIdx), 4)
	End Select
%>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" class="chk_<% = vSelectId %>" value="<%= xValue %>"
		 onclick="cfOnChangeCheckBox_TenpoSearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & xValue & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_right">
		<%= vDataListTbl(1, xIdx) %>
	</td>
	<td class="common_search_cell_field cell_left">
		<%= cfHtmlEncode(vDataListTbl(2, xIdx)) %>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_TenpoSearch<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<%= xValue%>');">
			<%= vDataListTbl(1, xIdx) %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_TenpoSearch<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<%= xValue%>');">
			<%= cfHtmlEncode(vDataListTbl(2, xIdx)) %>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
