<!-- pattern_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern()
'*  機能概要    : パターン設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>

<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<div id="divPatternMeisai">
<%
	Call asCreateHtml_Pattern_Meisai()
%>
</div>
<%
End Sub

Sub asCreateHtml_Pattern_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern_Meisai()
'*  機能概要    : パターン設定画面のHTMLを出力する（明細部）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Select Case apintPattern_SearchResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call asCreateHtml_CreateMessageHtml(MSG_INF007)
		Exit Sub
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call asCreateHtml_CreateMessageHtml(MSG_ERR002)
		Exit Sub
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
		Exit Sub
	Case Else
	End Select
	
	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	xMaxCount = apintPattern_MaxCount
	xRcdNumber = aplngPattern_RcdNumber
	xRcdCount = apintPattern_RcdCount
	xSearchResult = apintPattern_SearchResult
	
	' 現在ページ
	xPage = xRcdNumber/xMaxCount + 1
	' 総ページ数
	xPageMax = (xRcdCount + xMaxCount - 1) \ xMaxCount
	' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divPatternPageButtons">
	<table>
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgPattern_SelectAll" class="img_button" alt="全選択"
			 onclick="$('#divPatternMeisaiMain').find('input.chkPatternMain_Flg').attr('checked','checked');" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgPattern_SelectAllCancel" class="img_button" alt="全選択解除"
			 onclick="$('#divPatternMeisaiMain').find('input.chkPatternMain_Flg').removeAttr('checked');" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPattern_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPattern_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selPattern_Page" class="selNum4" onchange="asPageMove_Pattern(this);" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = xRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPattern_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPattern_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selPattern_MaxCount" class="selNum3" onchange="onChange_Pattern_MaxCount(this.value);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidPattern_MaxCount"      value="<% = apintPattern_MaxCount %>" />
	<input type="hidden" id="hidPattern_RcdNumber"     value="<% = aplngPattern_RcdNumber %>" />
	<input type="hidden" id="hidPattern_PageMax"       value="<% = xPageMax %>" />
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divPatternMeisaiMain" class="divMeisaiMain">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="30px">
		<col width="80px">
		<col width="*">
		<col width="200px">
	</colgroup>
	<tr>
		<td class="cell_header cell_center">
			選択
		</td>
		<td class="cell_header cell_center">
			パターンコード
		</td>
		<td class="cell_header cell_center">
			パターン名称
		</td>
		<td class="cell_header cell_center">
			給与ソフト
		</td>
	</tr>
	<%
	For xIdx = 0 To UBound(apstrPattern_ListTbl, 2)
	%>
	<tr>
		<td class="cell_field cell_center">
			<input type="checkbox" id="chkPatternMain_Flg_<% = xIdx %>" class="chkPatternMain_Flg"
			 value="<% = xIdx %>"
			 <% = cfCompareToChecked(CInt(apstrPattern_ListTbl(3, xIdx)), 1) %> />
		</td>
		<td class="cell_field cell_right">
			<% = apstrPattern_ListTbl(0, xIdx) %>
			<input type="hidden" id="hidPatternMain_Code_<% = xIdx %>" value="<% = apstrPattern_ListTbl(0, xIdx) %>" />
		</td>
		<td class="cell_field cell_left">
			<% = apstrPattern_ListTbl(1, xIdx) %>
		</td>
		<td class="cell_field cell_left">
			<% = apstrPattern_ListTbl(2, xIdx) %>
		</td>
	</tr>
	<%
	Next
	%>
	</table>
	<div style="margin-top: 5px;">
		※：このプロトタイプでは「選択」のチェック情報を保持しません。
	</div>
</div>
<%
End Sub
%>
