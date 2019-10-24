<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->              <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->

<!--#INCLUDE FILE="../../../../food/tm_order/tmf490/const.asp"-->
<%
'************************************************************************
'*  モジュール名    : KigyoSearch_ajax.asp
'*  機能概要        : 企業検索レイヤー(仕入先ログイン用)の検索処理を行う
'*  備考            : common_t\selectbox_shiiresakiを参考に変更
'*  更新履歴        : Rev 13.12.24 新規作成 by 森川
'*  			    : Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMstReferType		'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xstrInitSelected		'初期選択リスト(カンマ区切り)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintDispMaxCnt			'1ページ最大表示件数
	Dim xstrCodeFrom			'検索条件 - 企業CD From
	Dim xstrCodeTo				'検索条件 - 企業CD To
	Dim xstrName				'検索条件 - 企業名称
	Dim xintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			'検索開始レコード位置
	Dim xblnMultipleFlg			'マルチ選択フラグ
	Dim xstrSelectedVal			'選択企業の値
	Dim xstrSecond				'二番目のレイヤの場合"Second"
	Dim xblnDebugMode			'デバッグモードフラグ
	
	Dim xintOpenKubun           '業者食材マスタ起動区分
	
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
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(KigyoSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCLng("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCLng("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintTenpoKubun				= cfRequestToCLng("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xintDispMaxCnt				= cfRequestToCLng("intDispMaxCnt", 10)
	xstrCodeFrom				= cfRequestToCStr("strCodeFrom")
	xstrCodeTo					= cfRequestToCStr("strCodeTo")
	xstrName					= cfRequestToCStrWithBASP("strName", objBASP)
	xintPageHoukou				= cfRequestToCLng("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xblnMultipleFlg				= (cfRequestToCStr("blnMultipleFlg") = "true")
	xstrSelectedVal				= "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond					= cfRequestToCStr("strSecond")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xintOpenKubun               = cfRequestToCLng("xintOpenKubun",P_CON_OPEN_KBN_SHINKI )
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "99999999"
	End If
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' 表示企業リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(KigyoSearch_ajax.asp):" & err.Description, "Error", "tmf490")
		Response.End()
		Exit Sub
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [M_企業選択].[企業CD]"
	xSql = xSql & ",[M_企業].[企業略称]"
	xSql = xSql & " FROM [M_企業選択] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_企業]"
	xSql = xSql & " ON [M_企業選択].[企業CD] = [M_企業].[企業CD]"
	xSql = xSql & " WHERE [M_企業選択].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	'--閉店店舗の絞り込み
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Shiiresaki(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintTenpoKubun, xstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
	xSql = xSql & ")"
	
	xSql = xSql & " AND [M_企業].[企業CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(xstrCodeFrom, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(xstrCodeTo, 8, 0)	'企業CD…Numeric(8, 0)
	If xstrName <> "" Then
		xSql = xSql & " AND [M_企業].[企業名称] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrName & "%", 32)	'企業略称…Varchar(30)
	End If
	'--食材登録ルールによる絞り込み
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & " SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",Max([仕入先CD]) AS 仕入先CD"
	xSql = xSql & " FROM [M_食材登録ﾙｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_食材登録ﾙｰﾙ].[仕入先CD] in (0,?)"
	    Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	If xintOpenKubun = P_CON_OPEN_KBN_ICHIRAN then
	    xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[更新権限区分] = 1"
	Else
	    xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[新規登録権限区分] = 1"
	End If
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [M_食材登録ﾙｰﾙ].[企業CD] ) AS WK_ﾙｰﾙ "
	xSql = xSql & " WHERE [WK_ﾙｰﾙ].[企業CD] = [M_企業選択].[企業CD]"
	xSql = xSql & ")"
	'xSql = xSql & " ORDER BY"
	'xSql = xSql & " [M_企業].[企業CD]"
	'SQL実行
	xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(KigyoSearch_ajax.asp)", "tmf490", xblnDebugMode)
	Set xParameterList = Nothing
	
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case xResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call csKigyoSearch_CreateMessageHtml_TMF490(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csKigyoSearch_CreateMessageHtml_TMF490(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csKigyoSearch_CreateMessageHtml_TMF490(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csKigyoSearch_CreateMeisaiHtml_TMF490(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
	End Select
	
End Sub

Sub csKigyoSearch_CreateMessageHtml_TMF490(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csKigyoSearch_CreateMessageHtml_TMF490
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.12.24 新規作成 by 森川  
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csKigyoSearch_CreateMeisaiHtml_TMF490(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csKigyoSearch_CreateMeisaiHtml_TMF490
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.12.24 新規作成 by 森川  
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
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteKigyoSearch<% = vSecond %>_Shiiresaki(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteKigyoSearch<% = vSecond %>_Shiiresaki(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_KigyoSearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_KigyoSearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idKigyoSearchArea<% = vSecond %>_Shiiresaki_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteKigyoSearch<% = vSecond %>_Shiiresaki(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
	xValue = vDataListTbl(0, xIdx)
%>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" class="chk_<% = vSelectId %>" value="<%= xValue %>"
		 onclick="cfOnChangeCheckBox_KigyoSearchMultiSelect<% = vSecond %>_Shiiresaki('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & xValue & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_right">
		<%= vDataListTbl(0, xIdx) %>
	</td>
	<td class="common_search_cell_field cell_left">
		<%= cfHtmlEncode(vDataListTbl(1, xIdx)) %>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_KigyoSearch<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<%= xValue%>');">
			<%= vDataListTbl(0, xIdx) %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_KigyoSearch<% = vSecond %>_Shiiresaki('<% = vSelectId %>', '<%= xValue%>');">
			<%= cfHtmlEncode(vDataListTbl(1, xIdx)) %>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
