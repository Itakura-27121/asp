<!-- menuMeisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_MenuMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisai() 
'*  機能概要    : メニュー別明細画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	
	'初期表示画面のHTMLはすべて含む
	Call asCreateHtml_Search()
	
	'メッセージ表示判定
	If apintMenuMeisai_ErrorMessage <> "" Then
		Call asCreateHtml_CreateMessageHtml(apintMenuMeisai_ErrorMessage)
		Exit Sub
	End If
	Select Case apintMenuMeisai_SearchResult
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
%>


<%
'--------------------------------------------------
' 指定条件表示部
'--------------------------------------------------
%>
<div id="divDisplayJyoken">
	<table>
	<colgroup>
		<col width="130px">
		<col width="70px">
		<col width="80px">
		<col width="90px">
		<col width="90px">
		<col width="280px">
	</colgroup>
	<tr>
		<td>発注分類設定単位 ： </td>
		<td><% = afGetHacchuBunruiTaniName(apintSearch_HacchuBunruiTani) %></td>
		<td>支援単位 ： </td>
		<td><% = afGetSupportTaniName(apintSearch_HacchuBunruiTani, apintSearch_SupportTani) %></td>
		<td>支援パターン ： </td>
		<td><% = afGetSupportPatternName(apintSearch_SupportPattern, apintSearch_RegistMethod) %></td>
	</tr>
	</table>
</div>


<% If apintSearch_DisplayPattern = P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST Then
'--------------------------------------------------
' パターン条件変更部
'--------------------------------------------------
%>
<div id="divPatternJyoken">
	<img class="img_button" id="imgPatternJyoken" name="imgPatternJyoken" alt="閉じる" src="<% = G_CON_IMG_BTN_TOGGLE2_CLOSE %>" style="vertical-align: middle;">
	<span id="idPatternJyoken" style="margin-left: 1px; color: blue;">パターン条件変更</span>
	</table>
	<table id="tblPatternJyoken" width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="2">
			メニュー条件
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">
			レシピ更新日
		</td>
		<td class="cell_field">
			<label for="chkPatternJyoken_RecipeUpdateDateFlg">
				<input type="checkbox" id="chkPatternJyoken_RecipeUpdateDateFlg"
				 value="1"
				 />パターン設定条件を以下条件に置き換える
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<select id="selPatternJyoken_RecipeUpdateDate_Y" disabled>
				<% Call csMakeNumberList((Year(Now)-2), (Year(Now)), 4, Left(apstrMenuMeisai_RecipeUpdateDate, 4), "    ") %>
			</select>年
			<select id="selPatternJyoken_RecipeUpdateDate_M" disabled>
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrMenuMeisai_RecipeUpdateDate, 6, 2), "  ") %>
			</select>月
			<select id="selPatternJyoken_RecipeUpdateDate_D" disabled>
				<% Call csMakeNumberList(1, 31, 2, Mid(apstrMenuMeisai_RecipeUpdateDate, 9, 2), "  ") %>
			</select>日
			<img id="imgPatternJyoken_RecipeUpdateDate_Calender" name="imgPatternJyoken_RecipeUpdateDate_Calender" src="<%= G_CON_IMG_CALENDER%>"
			 class="point imgCalender img_button img_nodisp" alt="カレンダーを表示します"
			 /><img id="imgPatternJyoken_RecipeUpdateDate_Calender_Disabled" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender"
			 />
			以降にレシピが登録・更新されたメニュー
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="2">
			メニュー条件
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">
			利用可能メニュー
		</td>
		<td class="cell_field">
			<label for="chkPatternJyoken_MenuKikanFlg">
				<input type="checkbox" id="chkPatternJyoken_MenuKikanFlg"
				 value="1"
				 />パターン設定条件を以下条件に置き換える
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<select id="selPatternJyoken_MenuKikanF_Y" disabled>
				<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrMenuMeisai_MenuKikanF, 4), "    ") %>
			</select>年
			<select id="selPatternJyoken_MenuKikanF_M" disabled>
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrMenuMeisai_MenuKikanF, 6, 2), "  ") %>
			</select>月
			<select id="selPatternJyoken_MenuKikanF_D" disabled>
				<% Call csMakeNumberList(1, 31, 2, Mid(apstrMenuMeisai_MenuKikanF, 9, 2), "  ") %>
			</select>日
			<img id="imgPatternJyoken_MenuKikanF_Calender" name="imgPatternJyoken_MenuKikanF_Calender" src="<%= G_CON_IMG_CALENDER%>"
			 class="point imgCalender img_button img_nodisp" alt="カレンダーを表示します"
			 /><img id="imgPatternJyoken_MenuKikanF_Calender_Disabled" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender"
			 />
			 ～ 
			<select id="selPatternJyoken_MenuKikanT_Y" disabled>
				<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrMenuMeisai_MenuKikanT, 4), "    ") %>
			</select>年
			<select id="selPatternJyoken_MenuKikanT_M" disabled>
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrMenuMeisai_MenuKikanT, 6, 2), "  ") %>
			</select>月
			<select id="selPatternJyoken_MenuKikanT_D" disabled>
				<% Call csMakeNumberList(1, 31, 2, Mid(apstrMenuMeisai_MenuKikanT, 9, 2), "  ") %>
			</select>日
			<img id="imgPatternJyoken_MenuKikanT_Calender" name="imgPatternJyoken_MenuKikanT_Calender" src="<%= G_CON_IMG_CALENDER%>"
			 class="point imgCalender img_button img_nodisp" alt="カレンダーを表示します"
			 /><img id="imgPatternJyoken_MenuKikanT_Calender_Disabled" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender"
			 />
			の期間に利用可能なメニュー
		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_REDISPLAY %>" id="imgReDisplay" name="imgReDisplay" class="img_button img_right" style="margin-top: 10px;"
	 alt="再表示" />
</div>
<% End If %>

<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<div id="divMenuMeisai">
<%
	Call asCreateHtml_MenuMeisai_Meisai(apintMenuMeisai_MaxCount, aplngMenuMeisai_RcdNumber, apintMenuMeisai_RcdCount, apstrMenuMeisai_ListTbl, apintMenuMeisai_SearchResult)
%>
</div>

<%'画面遷移用フォーム%>
<form name="frmMoveMenuMeisaiToHacchuBunruiLink" id="frmMoveMenuMeisaiToHacchuBunruiLink" action="../tmfe00/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI %>" />
	<input type="hidden" name="hidDisplayPattern" value="<% = cfRequestToCStr("hidDisplayPattern") %>" />
	<input type="hidden" name="hidFromMenuMeisai" value="1" />
	<input type="hidden" name="hidCreateDate" id="hidMoveMenuMeisaiToHacchuBunruiLink_CreateDate" value="<% = apstrMenuMeisai_CreateDate %>" />
	<%'検索画面項目%>
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_rdoMeisaiDisplayTani"		value="<% = apintSearch_MeisaiDisplayTani %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_rdoSearch_HacchuBunruiTani"	value="<% = apintSearch_HacchuBunruiTani %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_rdoSearch_SupportTani"		value="<% = apintSearch_SupportTani %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selGyotai"					value="<% = apintSearch_GyotaiCd %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selTenpo"					value="<% = apintSearch_TenpoIdx %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selHacchuBunrui"			value="<% = apintSearch_HacchuBunruiCd %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_rdoSupportPattern"			value="<% = apintSearch_SupportPattern %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_rdoRegistMethod"			value="<% = apintSearch_RegistMethod %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_rdoDeleteJyoken"			value="<% = apintSearch_DeleteJyoken %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selDeleteJyokenKikan"		value="<% = apstrSearch_DeleteJyokenKikan %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_rdoMenuCodeShiteiMethod"	value="<% = apintSearch_MenuCodeMethod %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_txtMenuCodeFrom"			value="<% = apstrSearch_MenuCodeFrom %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_txtMenuCodeTo"				value="<% = apstrSearch_MenuCodeTo %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_txtMenuName"				value="<% = apstrSearch_MenuName %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_txtMenuCode"				value="<% = apstrSearch_MenuCode %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuGroup"				value="<% = apstrSearch_MenuGroup %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuBumon"				value="<% = apstrSearch_MenuBumon %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuBunrui1"				value="<% = apstrSearch_MenuBunrui1 %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuBunrui2"				value="<% = apstrSearch_MenuBunrui2 %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selBumon"					value="<% = apstrSearch_Bumon %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selShiiresaki"				value="<% = apstrSearch_Shiiresaki %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selDaiBunrui"				value="<% = apstrSearch_DaiBunrui %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selChuBunrui"				value="<% = apstrSearch_ChuBunrui %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selRecipeUpdateDate_Y"		value="<% = Left(apstrSearch_RecipeUpdateDate, 4) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selRecipeUpdateDate_M"		value="<% = Mid(apstrSearch_RecipeUpdateDate, 6, 2) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selRecipeUpdateDate_D"		value="<% = Mid(apstrSearch_RecipeUpdateDate, 9, 2) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuKikanF_Y"			value="<% = Left(apstrSearch_MenuKikanF, 4) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuKikanF_M"			value="<% = Mid(apstrSearch_MenuKikanF, 6, 2) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuKikanF_D"			value="<% = Mid(apstrSearch_MenuKikanF, 9, 2) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuKikanT_Y"			value="<% = Left(apstrSearch_MenuKikanT, 4) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuKikanT_M"			value="<% = Mid(apstrSearch_MenuKikanT, 6, 2) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selMenuKikanT_D"			value="<% = Mid(apstrSearch_MenuKikanT, 9, 2) %>" />
	<input type="hidden" class="hidMenuMeisai_Search" id="hidMenuMeisai_selDisplayCount"			value="<% = apintMenuMeisai_MaxCount %>" />
</form>
<%
End Sub

Sub asCreateHtml_MenuMeisai_Meisai(vMaxCount, vRcdNumber, vRcdCount, vListTbl(), vSearchResult)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisai_Meisai() 
'*  機能概要    : メニュー別明細画面のHTMLを出力する（明細部）
'*  引数        : vMaxCount       : データ表示件数
'*              : vRcdNumber      : データレコード位置
'*              : vRcdCount       : データ数
'*              : vListTbl        : データリスト
'*              : vSearchResult   : データ検索結果
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	If apintMenuMeisai_ErrorMessage <> "" Then
		Call asCreateHtml_CreateMessageHtml(apintMenuMeisai_ErrorMessage)
		Exit Sub
	End If
	Select Case vSearchResult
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
		'明細HTMLを出力
	End Select
	
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xCode
	Dim xText
	Dim xIdx
	' 現在ページ
	xPage = vRcdNumber/vMaxCount + 1
	' 総ページ数
	xPageMax = (vRcdCount + vMaxCount - 1) \ vMaxCount
	If vSearchResult = BUTTON_BACK Or vSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If vSearchResult = BUTTON_NEXT Or vSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgMenuMeisai_SelectAll" class="img_button" alt="全選択"
			 onclick="$('.chkMenuMeisaiMain_Flg').attr('checked','checked');" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgMenuMeisai_SelectAllCancel" class="img_button" alt="全選択解除"
			 onclick="$('.chkMenuMeisaiMain_Flg').removeAttr('checked');" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMenuMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_MenuMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMenuMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_MenuMeisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selMenuMeisai_Page" class="selNum4" onchange="asPageMove_MenuMeisai(this);" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = vRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMenuMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_MenuMeisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMenuMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_MenuMeisai(this);" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selMenuMeisai_DisplayCount" class="selNum3" onchange="onChange_MenuMeisai_DisplayCount(this.value);">
			<% For xIdx = 0 To UBound(aparrDisplayCount) %>
				<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(vMaxCount, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidMenuMeisai_CreateDate"    value="<% = apstrMenuMeisai_CreateDate %>" />
	<input type="hidden" id="hidMenuMeisai_MaxCount"      value="<% = apintMenuMeisai_MaxCount %>" />
	<input type="hidden" id="hidMenuMeisai_RcdNumber"     value="<% = aplngMenuMeisai_RcdNumber %>" />
	<input type="hidden" id="hidMenuMeisai_PageMax"       value="<% = xPageMax %>" />
	<input type="hidden" id="hidMenuMeisai_CountSelected" value="<% = apintMenuMeisai_CountSelected %>" />
	<input type="hidden" id="hidMenuMeisai_CountCurrent"  value="0" />
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMenuMeisaiMain" class="divMaisaiMain">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="30px">
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center">
			選択
		</td>
		<td class="cell_header cell_center">
			メニューコード
		</td>
		<td class="cell_header cell_center">
			メニュー名称
		</td>
	</tr>
	<%
	For xIdx = 0 To UBound(vListTbl, 2)
		xCode = vListTbl(0, xIdx)
		xText = vListTbl(1, xIdx)
	%>
	<tr>
		<td class="cell_field cell_center">
			<input type="checkbox" id="chkMenuMeisaiMain_Flg_<% = xIdx %>" class="chkMenuMeisaiMain_Flg"
			 value="<% = xIdx %>"
			 <% = cfCompareToChecked(CInt(vListTbl(2, xIdx)), 1) %> />
		</td>
		<td class="cell_field cell_right">
			<% = xCode %>
			<input type="hidden" id="hidMenuMeisaiMain_Code_<% = xIdx %>" value="<% = xCode %>" />
		</td>
		<td class="cell_field cell_left">
			<% = xText %>
			<input type="hidden" id="hidMenuMeisaiMain_Text_<% = xIdx %>" value="<% = xText %>" />
		</td>
	</tr>
	<%
	Next
	%>
	</table>
</div>

<%
'--------------------------------------------------
' リンク部
'--------------------------------------------------
%>
<div id="divMoveMenuMeisaiToHacchuBunruiLink" style="height:auto; padding: 5px;">
	<span id="idMoveMenuMeisaiToHacchuBunruiLink" class="forLinkText">選択状態を保存して登録対象発注分類の表示画面へ遷移</span>
</div>
<%
End Sub
%>

