<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->

<!--#INCLUDE FILE="FurikaeMokutekiSearch.asp"-->
<%
'************************************************************************
'*  モジュール名    : FurikaeMokutekiSearch_ajax.asp
'*  機能概要        : 振替目的検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 13.11.19 新規作成 by 成尾
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*                  : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		        'セレクトボックスのID
	Dim xintMode			        'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	        'ログオン企業CD
	Dim xstrLogonUserId		        'ログオンユーザID
	Dim xintTenpoKubun		        '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		        '基点日
	Dim xlngSelKigyoCd		        '選択企業CD(選択無し時0)
	Dim xstrInitSelected	        '初期選択リスト(カンマ区切り)
	Dim xintFlgNoSelect		        '選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintDispMaxCnt		        '1ページ最大表示件数
	Dim xintValueType		        '値の持ち方（0:仕入先CD、1:仕入先CD4桁+仕入先略称、2:仕入先CD8桁+配送店舗CD4桁、その他:エラー）
	Dim xintDataType		        '検索条件 - 表示対象
	Dim xstrCodeFrom		        '検索条件 - 仕入先CD From
	Dim xstrCodeTo			        '検索条件 - 仕入先CD To
	Dim xintTenpoCodeFrom	        '検索条件 - 配送店舗CD From
	Dim xintTenpoCodeTo		        '検索条件 - 配送店舗CD To
	Dim xstrName			        '検索条件 - 仕入先名称
	Dim xintPageHoukou		        '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber		        '検索開始レコード位置
	Dim xblnMultipleFlg		        'マルチ選択フラグ
	Dim xstrSelectedVal		        '選択仕入先の表示順番号
	Dim xstrSecond			        '二番目のレイヤの場合"Second"
    Dim xintHaisouFurikaeTenpoFlg   '配送部門振替店舗制御フラグ
	Dim xblnDebugMode		        'デバッグモードフラグ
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
	If Not cfValidateSessionConnection() Then
		Call csOutputLogTxt(err.number, "cfValidateSessionConnection(FurikaeMokutekiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId		          = cfRequestToCStr("strSelectId")
	xintMode			          = cfRequestToCLng("intMode", 0)
	xlngLogonKigyoCd	          = cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId		          = cfRequestToCStr("strLogonUserId")
	xintTenpoKubun		          = cfRequestToCLng("intTenpoKubun", G_CON_TENPO_KBN_ALL)
	xstrKitenDay		          = cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd		          = cfRequestToCLng("lngSelKigyoCd", 0)
	xintDispMaxCnt		          = cfRequestToCLng("intDispMaxCnt", 10)
	xintValueType		          = cfRequestToCLng("intValueType", P_CON_FURIKAEMOKUTEKI_SEARCH_VALUE_TYPE_CODE)
	xintDataType		          = cfRequestToCLng("intDataType", P_CON_FURIKAEMOKUTEKI_SEARCH_DATA_TYPE_FURIKAEMOKUTEKI)
	xstrCodeFrom		          = cfRequestToCStr("strCodeFrom")
	xstrCodeTo			          = cfRequestToCStr("strCodeTo")
	xstrName			          = cfRequestToCStrWithBASP("strName", objBASP)
	xintPageHoukou		          = cfRequestToCLng("intPageHoukou", 0)
	xlngRcdNumber		          = cfRequestToCLng("lngRcdNumber", 0)
	xblnMultipleFlg		          = (cfRequestToCStr("blnMultipleFlg") = "true")
	xstrSelectedVal		          = "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond			          = cfRequestToCStr("strSecond")
	xintHaisouFurikaeTenpoFlg	  = cfRequestToCLng("intHaisouFurikaeTenpoFlg", 0)
	xblnDebugMode		          = (cfRequestToCStr("blnDebugMode") = "True")
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "9999"
	End If
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(FurikaeMokutekiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = "SELECT"
	xSql = xSql & " [M_振替目的].[企業CD]"
	xSql = xSql & ",[M_振替目的].[振替目的CD]"
	xSql = xSql & ",[M_振替目的].[振替目的]"
	xSql = xSql & " FROM [M_振替目的]"
	xSql = xSql & " WHERE [M_振替目的].[企業CD] = ?"
	    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	    
	xSql = xSql & " AND [M_振替目的].[振替目的CD] BETWEEN ? AND ?"
	    Call xParameterList.AddNumeric(xstrCodeFrom, 4, 0)	'振替目的CD…Numeric(4, 0)
	    Call xParameterList.AddNumeric(xstrCodeTo, 4, 0)	'振替目的CD…Numeric(4, 0)
	
	If xstrName <> "" Then
			xSql = xSql & " AND [M_振替目的].[振替目的] LIKE ?"
			Call xParameterList.AddVarchar("%" & xstrName & "%", 32)	'振替目的…Varchar(50)
		End If
	xSql = xSql & " AND ([M_振替目的].[振替目的使用制御] = ? OR [M_振替目的].[振替目的使用制御] = ?)"    ''追加
	Select Case CLng(Trim(Session("wk_ComType")))
	    Case 4
	        Call xParameterList.AddNumeric(0, 1, 0) ''店舗表示
	        Call xParameterList.AddNumeric(2, 1, 0)
	    Case Else
	        Call xParameterList.AddNumeric(0, 1, 0) ''本部表示
	        Call xParameterList.AddNumeric(1, 1, 0)
	End Select	    

    '配送部門振替店舗制御フラグが1の場合
    'NOT (振替先店舗部門制御 = 1 AND 振替先店舗CD、部門CDが表示対象外)
    If xintHaisouFurikaeTenpoFlg = 1 Then
    	xSql = xSql & " AND (   ([M_振替目的].[振替先店舗部門制御] <> 1)"
    	xSql = xSql & "      OR ((    [M_振替目的].[振替先店舗部門制御] = 1)"
	    xSql = xSql & "           AND EXISTS ("
	    xSql = xSql & "                       SELECT *"
	    xSql = xSql & "                         FROM [G_在庫照会対象店舗部門F]"
	    xSql = xSql & "                        WHERE [M_振替目的].[企業CD]       = [G_在庫照会対象店舗部門F].[基準企業CD]"
	    xSql = xSql & "                          AND [M_振替目的].[振替先店舗CD] = [G_在庫照会対象店舗部門F].[表示対象店舗CD]"
	    xSql = xSql & "                      )"
	    xSql = xSql & "         )"
    	xSql = xSql & "     )"
    End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_振替目的].[振替目的CD]"
	'SQL実行
	xResult = cfSelectPageData_CPT(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "asMain(FurikaeMokutekiSearch_ajax.asp)", "tgf430", xblnDebugMode)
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
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		'明細HTMLを出力
		Call asFurikaeMokutekiSearch_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xintValueType, xstrSelectId, xstrSecond)
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call asFurikaeMokutekiSearch_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call asFurikaeMokutekiSearch_CreateMessageHtml(MSG_ERR002)
	Case Else
        If cfSystemRetryPossible(xResult) Then
		    '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		    Call asFurikaeMokutekiSearch_CreateMessageHtml(MSG_ERR001)
        Else
		    'サーバーエラーです。
		    Call asFurikaeMokutekiSearch_CreateMessageHtml(MSG_ERR057)
        End If
	End Select
	
End Sub

Sub asFurikaeMokutekiSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asFurikaeMokutekiSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub asFurikaeMokutekiSearch_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vintValueType, ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub asFurikaeMokutekiSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*              : ByVal vintValueType   : 値の持ち方(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xValue
	Dim xCode
	Dim xText
	Dim xCheckId
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="afExecuteFurikaeMokutekiSearch<% = vSecond %>(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="afExecuteFurikaeMokutekiSearch<% = vSecond %>(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>


<%'明細部%>
<table id="idFurikaeMokutekiSearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="afExecuteFurikaeMokutekiSearch<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
	<td class="common_search_cell_header" align="center" width="15%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% Else %>
	<td class="common_search_cell_header" align="center" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% End If %>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
	Select Case vintValueType
	Case P_CON_FURIKAEMOKUTEKI_SEARCH_VALUE_TYPE_CODE
		xValue = vDataListTbl(1, xIdx)
		xCode  = vDataListTbl(1, xIdx)
		xText  = vDataListTbl(2, xIdx)
		xCheckId = "idCheck_" & vSelectId & "_" & xValue
	End Select
%>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" id="<% = xCheckId %>" class="chk_<% = vSelectId %>" value="<% = xValue %>"
		 onclick="cfOnChangeCheckBox_FurikaeMokutekiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & xValue & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_center">
		<% = xCode %>
	</td>
	<td class="common_search_cell_field cell_left">
		<% = xText %>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_center">
		<span class="forLinkText" onclick="afOnClickLink_FurikaeMokutekiSearch<% = vSecond %>('<% = vSelectId %>', '<% = xValue %>');">
			<% = xCode %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="afOnClickLink_FurikaeMokutekiSearch<% = vSecond %>('<% = vSelectId %>', '<% = xValue %>');">
			<% = xText %>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
