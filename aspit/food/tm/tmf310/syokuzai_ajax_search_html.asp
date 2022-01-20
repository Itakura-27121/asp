<!-- syokuzai_ajax_search_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asMeisaiSyokuzaiDetailHtml
'************************************************************************
'*  ファイル名  : Sub asMeisaiSyokuzaiDetailHtml
'*  機能概要    : 食材設定明細画面
'*  備考        : ★★★「Rev 17.1.11」よりメニューレシピ設定レイヤでは『tmf310RecipeLayer_shokuzai_search_ajax_html.asp』を使用しています★★★
'*              : ★★★レシピ設定レイヤ以外での食材検索ではこのファイルが使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前ページボタン表示スタイル
Dim xVisibleBtnNext		'次ページボタン表示スタイル
Dim xSelZumiSyokuzaiCd
Dim xSelZumixIdx
Dim xSelZumiFlg			'0:未選択 1:選択済

	on error resume next
	
	'--- 現在ページ
	xPage = clng(aplngRecNum) / clng(apintHyojiKensu) + 1
	'--- 総ページ数
	xPageMax = (clng(xListCnt) + clng(apintHyojiKensu) - 1) \ clng(apintHyojiKensu)
	'--- 件数情報
	'xKensuInfomation = "件数：" & xListCnt & "件 "
	If apSearchResult = BUTTON_BACK Or apSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchResult = BUTTON_NEXT Or apSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
	
	
	xSelZumiSyokuzaiCd = split(apStrSelZumiSyokuzaiCdComma,",")
%>
<table width="100%">
<tr>
	<td class="cell_center" width="*">
		<table>
		<tr>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" name="btnSyokuzaiSearchPrevData2" id="btnSyokuzaiSearchPrevData2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"onclick="asjSyokuzaiSearchMovePrevPage2()"/>
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" name="btnSyokuzaiSearchPrevData" id="btnSyokuzaiSearchPrevData" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" onclick="asjSyokuzaiSearchMovePrevPage()"/>
			</td>
			<td nowrap>
				<select name="selSyokuzaiMeisai_Page" id="selSyokuzaiMeisai_Page" class="selNum2" onchange="asjSyokuzaiSearchMovePage($(this).val());">
					<%For xIdx = 1 To xPageMax %>
					<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
					<%Next %>
				</select>
				/<%=xPageMax%>ページ&nbsp;&nbsp;（<%=xListCnt%>件）&nbsp;&nbsp;
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" name="btnSyokuzaiSearchNextData" id="btnSyokuzaiSearchNextData" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"  onclick="asjSyokuzaiSearchMoveNextPage()"/>
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" name="btnSyokuzaiSearchNextData2" id="btnSyokuzaiSearchNextData2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"  onclick="asjSyokuzaiSearchMoveNextPage2()"/>
			</td>			
		</tr>
		</table>
	</td>
	</tr>
</table>
	
	<table width="780px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="common_search_cell_header cell_center" width="120px">食材コード</td>
			<td class="common_search_cell_header cell_center" width="*">食 材 名【規格】</td>
			<td class="common_search_cell_header cell_center" width="80px">調理単位</td>
			<td class="common_search_cell_header cell_center" width="80px">選択</td>
		</tr>
	</table>
	<div id="idSyokuzaiSearchMeisai" style="width: 797px; height:300px; overflow:auto; margin-left:12px; padding:0; text-align:left;">
	<table width="780px" class="tbl_radius tbl_shadow tbl_border" style="margin:0">
	<%for xIdx=0 to Ubound(xListTbl,2)%>
		<tr>
			<td class="cell_field cell_right" width="120px"><%=xListTbl(P_CON_SYOKUZAI_SYOKUZAICD,xIdx)%></td>
			<td class="cell_field cell_left" width="*"><%=xListTbl(P_CON_SYOKUZAI_SYOKUZAINM,xIdx)%></td>
			<td class="cell_field cell_center" width="80px"><%=xListTbl(P_CON_SYOKUZAI_TANINM,xIdx)%></td>
			<td class="cell_field cell_center" width="80px">
			<%
			xSelZumiFlg = 0
			for xSelZumixIdx = 0 to Ubound(xSelZumiSyokuzaiCd)
				if cstr(xListTbl(P_CON_SYOKUZAI_SYOKUZAICD,xIdx)) = cstr(Trim(xSelZumiSyokuzaiCd(xSelZumixIdx))) then
					xSelZumiFlg = 1
					exit for
				end if
			next
			%>			
			<div id="checkSyokuzai<%=xIdx%>">
				<%if xSelZumiFlg = 0 then%>
					<img src="<%= G_CON_IMG_BTN_SUB_CONFIG2 %>" class="img_button" id="checkSyokuzai<%=xIdx%>" name="chkSyokuzai<%=xIdx%>" alt="設定" onclick="afSelSyokuzai(<%=xIdx%>)" style="width:60px;">
				<%else%>
					&nbsp;
				<%end if%>
			</div></td>
			<input type="hidden" id="hidSyokuzaiSearchSyokuzaiCd<%=xIdx%>" 		name="hidSyokuzaiSearchSyokuzaiCd" 		value="<%=xListTbl(P_CON_SYOKUZAI_SYOKUZAICD,xIdx)%>">
			<input type="hidden" id="hidSyokuzaiSearchSyokuzaiNm<%=xIdx%>" 		name="hidSyokuzaiSearchSyokuzaiNm" 		value="<%=xListTbl(P_CON_SYOKUZAI_SYOKUZAINM,xIdx)%>">
			<input type="hidden" id="hidSyokuzaiSearchTyoritani<%=xIdx%>" 		name="hidSyokuzaiSearchTyoritani" 		value="<%=xListTbl(P_CON_SYOKUZAI_TANINM,xIdx)%>">
			<input type="hidden" id="hidSyokuzaiSearchKikaku<%=xIdx%>" 			name="hidSyokuzaiSearchKikaku" 			value="<%=xListTbl(P_CON_SYOKUZAI_KIKAKU,xIdx)%>">
			<input type="hidden" id="hidSyokuzaiSearchTanka<%=xIdx%>" 			name="hidSyokuzaiSearchTanka" 			value="<%=xListTbl(P_CON_SYOKUZAI_TANKA,xIdx)%>">
			<input type="hidden" id="hidSyokuzaiSearchCalory<%=xIdx%>" 			name="hidSyokuzaiSearchCalory" 			value="<%=xListTbl(P_CON_SYOKUZAI_CALORIE,xIdx)%>">
			<input type="hidden" id="hidSyokuzaiSearchTyoritaniCd<%=xIdx%>" 	name="hidSyokuzaiSearchTyoritaniCd" 	value="<%=xListTbl(P_CON_SYOKUZAI_TANICD,xIdx)%>">
			<input type="hidden" id="hidSyokuzaiSearchShiiresakiNm<%=xIdx%>"	name="hidSyokuzaiSearchShiiresakiNm" 	value="<%=xListTbl(P_CON_SYOKUZAI_SHIIRESAKINM,xIdx)%>">
		</tr>
	<%next%>
	</table>
		</div>
</td>
</tr>
</table>
<br>
	<input type="hidden" id="hidSyokuzaiPageHoukou" 		name="hidSyokuzaiPageHoukou" 	value="<%= apintPageHoukou%>">
	<input type="hidden" id="hidSyokuzaiSearchRecNum" 		name="hidSyokuzaiSearchRecNum" 	value="<%= aplngRecNum%>">
	<input type="hidden" id="hidSyokuzaiSearchSelPage" 		name="hidSyokuzaiSearchSelPage" value="<%= aplngSelPage%>">
	<input type="hidden" id="hidSyokuzaiSearchPageMax" 		name="hidSyokuzaiSearchPageMax" value="<%= xPageMax%>">
	<%'ウィンドウ区分%>
	<input type="hidden" id="hidWindowKbn" value="<%=apintWindowKbn%>">
<%
end sub

Sub asRecipeDispSyokuzaiAdd
'************************************************************************
'*	ファイル名	: Sub asRecipeDispSyokuzaiAdd
'*	版数		: 001
'*	機能概要	: レシピ設定画面食材追加処理
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************

	on error resume next
	'食材追加処理
		
%>
	<input type="hidden" id="hidSelGyotaiCd" value="<%=aplngGyotaiCd%>">
	<input type="hidden" id="hidSelTenpoCd" value="<%=aplngTenpoCd%>">
	<input type="hidden" id="hidNewOldKbn" value="<%=apNewOldKbn%>">
	<input type="hidden" id="hidFirstSecondKbn" value="<%=request("hidFirstSecondKbn")%>">
	<input type="hidden" id="hidMenuSiyoFlg" value="<%=apMenuSiyoFlg%>">
	<input type="hidden" id="hidHyojiKbn" value="<%=apintHyojiKbn%>">
	<input type="hidden" id="hidSyokuzaiSearchSyokuzaiCd0" name="hidSyokuzaiSearchSyokuzaiCd" value="<%=xListTbl(P_CON_SYOKUZAI_SYOKUZAICD,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchSyokuzaiNm0" name="hidSyokuzaiSearchSyokuzaiNm" value="<%=xListTbl(P_CON_SYOKUZAI_SYOKUZAINM,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchTyoritani0" name="hidSyokuzaiSearchTyoritani" value="<%=xListTbl(P_CON_SYOKUZAI_TANINM,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchKikaku0" name="hidSyokuzaiSearchKikaku" value="<%=xListTbl(P_CON_SYOKUZAI_KIKAKU,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchTanka0" name="hidSyokuzaiSearchTanka" value="<%=xListTbl(P_CON_SYOKUZAI_TANKA,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchCalory0" name="hidSyokuzaiSearchCalory" value="<%=xListTbl(P_CON_SYOKUZAI_CALORIE,0)%>">
	<%'ウィンドウ区分%>
	<input type="hidden" id="hidWindowKbn" value="<%=apintWindowKbn%>">
			
<script Language="JavaScript">
<!--
	afSelSyokuzai(0);
-->
</script>
<%
end sub

Sub asSyokuzaiChangeDispSyokuzaiSet
'************************************************************************
'*	ファイル名	: Sub asSyokuzaiChangeDispSyokuzaiSet
'*	版数		: 001
'*	機能概要	: 食材変更画面食材追加処理
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************

	on error resume next
	'食材追加処理
		
%>
	<input type="hidden" id="hidSyokuzaiSearchSyokuzaiCd0" name="hidSyokuzaiSearchSyokuzaiCd" value="<%=xListTbl(P_CON_SYOKUZAI_SYOKUZAICD,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchSyokuzaiNm0" name="hidSyokuzaiSearchSyokuzaiNm" value="<%=xListTbl(P_CON_SYOKUZAI_SYOKUZAINM,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchTyoritani0" name="hidSyokuzaiSearchTyoritani" value="<%=xListTbl(P_CON_SYOKUZAI_TANINM,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchKikaku0" name="hidSyokuzaiSearchKikaku" value="<%=xListTbl(P_CON_SYOKUZAI_KIKAKU,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchTanka0" name="hidSyokuzaiSearchTanka" value="<%=xListTbl(P_CON_SYOKUZAI_TANKA,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchCalory0" name="hidSyokuzaiSearchCalory" value="<%=xListTbl(P_CON_SYOKUZAI_CALORIE,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchTyoritaniCd0" name="hidSyokuzaiSearchTyoritaniCd" value="<%=xListTbl(P_CON_SYOKUZAI_TANICD,0)%>">
	<input type="hidden" id="hidSyokuzaiSearchShiiresakiNm0" name="hidSyokuzaiSearchShiiresakiNm" value="<%=xListTbl(P_CON_SYOKUZAI_SHIIRESAKINM,0)%>">
			
	<input type="hidden" id="hidHyojiKbn" name="hidHyojiKbn" value="<%=apintHyojiKbn%>">
	<%'ウィンドウ区分%>
	<input type="hidden" id="hidWindowKbn" value="<%=apintWindowKbn%>">
<script Language="JavaScript">
<!--
	afSelSyokuzai(0);
-->
</script>
<%
end sub
%>
