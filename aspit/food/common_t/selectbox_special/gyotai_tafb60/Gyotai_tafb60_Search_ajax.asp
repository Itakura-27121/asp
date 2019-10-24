<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/gyotai_tafb60/Gyotai_tafb60_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : GyotaiSearch_ajax.asp
'*  機能概要        : 業態検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 14.12.8  新規作成 by 末永
'*                  : Rev 15.2.2   いろいろ考慮漏れバグ改修 by 吉村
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
	Dim xstrInitSelected	'初期選択リスト(カンマ区切り)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintDispMaxCnt		'1ページ最大表示件数
	Dim xintFlgHacchuBunrui	'発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintValueType		'値の持ち方（0:業態CD、1:企業CD4桁+業態CD4桁、その他:エラー）
	Dim xstrCodeFrom		'検索条件 - 業態CD From
	Dim xstrCodeTo			'検索条件 - 業態CD To
	Dim xstrName			'検索条件 - 業態名称
	Dim xintPageHoukou		'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber		'検索開始レコード位置
	Dim xblnMultipleFlg		'マルチ選択フラグ
	Dim xstrSelectedVal		'選択店舗の表示順番号
	Dim xstrSecond			'二番目のレイヤの場合"Second"
	Dim xblnDebugMode		'デバッグモードフラグ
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
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(GyotaiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
	xstrCodeFrom				= cfRequestToCStr("strCodeFrom")
	xstrCodeTo					= cfRequestToCStr("strCodeTo")
	xstrName					= cfRequestToCStrWithBASP("strName", objBASP)
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xblnMultipleFlg				= (cfRequestToCStr("blnMultipleFlg") = "true")
	xstrSelectedVal				= "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond					= cfRequestToCStr("strSecond")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "9999"
	End If
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' 表示業態リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(GyotaiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	Set xParameterList = New ParameterList
'	xSql = "SELECT"
'	xSql = xSql & " [M_業態].[業態CD]"
'	xSql = xSql & ",[M_業態].[業態名称]"
'	Select Case xintValueType
'	Case G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE
'		xSql = xSql & ",[M_業態].[業態CD]"
'	Case G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI
'		xSql = xSql & ",RIGHT('00000000' + LTRIM(STR([M_業態].[企業CD])),8) + RIGHT('0000' + LTRIM(STR([M_業態].[業態CD])),4)"
'	End Select
'	xSql = xSql & " FROM [M_業態]"
'	xSql = xSql & " INNER JOIN "
'	xSql = xSql & "(SELECT"
'	xSql = xSql & " 企業CD"
'	xSql = xSql & ",MIN(表示順) AS 表示順"
'	xSql = xSql & " FROM ("
'	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
'	xSql = xSql & ") AS WK_店舗"
'	xSql = xSql & " GROUP BY "
'	xSql = xSql & " 企業CD"
'	xSql = xSql & ") AS WK_企業"
'	xSql = xSql & " ON WK_企業.企業CD = [M_業態].[企業CD]"
'	xSql = xSql & " WHERE [M_業態].[業態CD] BETWEEN ? AND ?"
'	Call xParameterList.AddNumeric(xstrCodeFrom, 4, 0)	'業態CD…Numeric(4, 0)
'	Call xParameterList.AddNumeric(xstrCodeTo, 4, 0)	'業態CD…Numeric(4, 0)
'	If xstrName <> "" Then
'		xSql = xSql & " AND [M_業態].[業態名称] LIKE ?"
'		Call xParameterList.AddVarchar("%" & xstrName & "%", 22)	'業態名称…Varchar(20)
'	End If
'	If xintMode <> 0 Then
'		xSql = xSql & " AND EXISTS "
'		xSql = xSql & "(SELECT * FROM [M_店舗]"
'		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態].[企業CD]"
'		xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
'		xSql = xSql & " AND EXISTS "
'		xSql = xSql & "(SELECT * FROM ("
'		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
'		xSql = xSql & ") AS WK_店舗"
'		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
'		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
'		xSql = xSql & ")"
'		xSql = xSql & ")"
'	End If
'	If xintFlgHacchuBunrui = 1 Then
'		xSql = xSql & " AND EXISTS "
'		xSql = xSql & "(SELECT * FROM [M_業態発注分類]"
'		xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = [M_業態].[企業CD]"
'		xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD]"
'		xSql = xSql & ")"
'	End If
'	xSql = xSql & " ORDER BY"
'	xSql = xSql & " WK_企業.表示順"
'	xSql = xSql & ",[M_業態].[企業CD]"
'	xSql = xSql & ",[M_業態].[業態CD]"

	xSql = "SELECT"
	xSql = xSql & " [M_業態].[業態CD]"
	xSql = xSql & ",[M_業態].[業態名称]"
	Select Case xintValueType
	Case G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE
		xSql = xSql & ",[M_業態].[業態CD]"
	Case G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI
		xSql = xSql & ",RIGHT('00000000' + LTRIM(STR([M_業態].[企業CD])),8) + RIGHT('0000' + LTRIM(STR([M_業態].[業態CD])),4)"
	End Select
	xSql = xSql & " FROM [M_業態]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [M_店舗].[企業CD]"
	xSql = xSql & ",[M_店舗].[業態CD]"
	xSql = xSql & " FROM" 
	xSql = xSql & " [M_店舗]"
	xSql = xSql & " INNER JOIN"	
	xSql = xSql & "  ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON  WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & " [M_売上ﾃﾞｰﾀ取込管理]"
    xSql = xSql & " ON  [M_売上ﾃﾞｰﾀ取込管理].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_売上ﾃﾞｰﾀ取込管理].[店舗CD] = [M_店舗].[店舗CD]"	
    xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN 0 AND 9999"
    xSql = xSql & " AND ("
    xSql = xSql & "      [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] = 1"
    xSql = xSql & "      OR ([M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] IS NULL"
    xSql = xSql & "      AND EXISTS (SELECT *"
    xSql = xSql & "                  FROM [M_売上ﾃﾞｰﾀ取込管理] AS 売上"
    xSql = xSql & "                  WHERE 売上.[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "                  AND 売上.[店舗CD] = 0"
    xSql = xSql & "                  AND 売上.[売上速報取込ﾌﾗｸﾞ] = 1)"
    xSql = xSql & "      )"
    xSql = xSql & " )"        
	xSql = xSql & " ) AS 売上"
	xSql = xSql & " ON  売上.企業CD = [M_業態].[企業CD]"
	xSql = xSql & " AND  売上.業態CD = [M_業態].業態CD"        
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"
	xSql = xSql & ",[M_業態].[業態名称]"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"
    
	'SQL実行
	xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(GyotaiSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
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
		Call csGyotaiSearch_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csGyotaiSearch_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csGyotaiSearch_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csGyotaiSearch_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
	End Select
	
End Sub

Sub csGyotaiSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csGyotaiSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csGyotaiSearch_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csGyotaiSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.12.8   新規作成 by 末永
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteGyotaiSearch<% = vSecond %>(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteGyotaiSearch<% = vSecond %>(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_GyotaiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_GyotaiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idGyotaiSearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteGyotaiSearch<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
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
<% For xIdx = 0 To UBound(vDataListTbl, 2) %>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" id="idCheck_<% = vSelectId & "_" & vDataListTbl(0, xIdx) %>" class="chk_<% = vSelectId %>" value="<%=vDataListTbl(2, xIdx)%>"
		 onclick="cfOnChangeCheckBox_GyotaiSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & vDataListTbl(2, xIdx) & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_right">
		<%= vDataListTbl(0, xIdx)%>
	</td>
	<td class="common_search_cell_field cell_left">
		<%= vDataListTbl(1, xIdx)%>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_GyotaiSearch<% = vSecond %>('<% = vSelectId %>', '<%= vDataListTbl(2, xIdx)%>');">
			<%= vDataListTbl(0, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_GyotaiSearch<% = vSecond %>('<% = vSelectId %>', '<%= vDataListTbl(2, xIdx)%>');">
			<%= vDataListTbl(1, xIdx)%>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
