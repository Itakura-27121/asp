<!-- tmf310RecipeLayer_shokuzai_search_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : tmf310RecipeLayer_shokuzai_search_ajax_html.asp
'*  機能概要    : 食材検索html
'*  備考        : ★★tmf310より作成★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Sub asTMF310LayerMeisaiSyokuzaiDetailHtml
'************************************************************************
'*  関数名      : Sub asTMF310LayerMeisaiSyokuzaiDetailHtml
'*  機能概要    : 食材設定明細画面
'*  引数        : 無し
'*  備考        : ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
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
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" name="btnSyokuzaiSearchPrevData2" id="btnSyokuzaiSearchPrevData2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"onclick="asTMF310LayerjSyokuzaiSearchMovePrevPage2()"/>
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" name="btnSyokuzaiSearchPrevData" id="btnSyokuzaiSearchPrevData" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" onclick="asTMF310LayerjSyokuzaiSearchMovePrevPage()"/>
			</td>
			<td nowrap>
				<select name="selSyokuzaiMeisai_Page" id="selTMF310LayerSyokuzaiMeisai_Page" class="selNum2" onchange="asTMF310LayerjSyokuzaiSearchMovePage($(this).val());">
					<%For xIdx = 1 To xPageMax %>
					<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
					<%Next %>
				</select>
				/<%=xPageMax%>ページ&nbsp;&nbsp;（<%=xListCnt%>件）&nbsp;&nbsp;
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" name="btnSyokuzaiSearchNextData" id="btnSyokuzaiSearchNextData" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"  onclick="asTMF310LayerjSyokuzaiSearchMoveNextPage()"/>
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" name="btnSyokuzaiSearchNextData2" id="btnSyokuzaiSearchNextData2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"  onclick="asTMF310LayerjSyokuzaiSearchMoveNextPage2()"/>
			</td>			
		</tr>
		</table>
	</td>
	</tr>
</table>
	
	<table width="780px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="common_search_cell_header cell_center" style="width:120px;">食材コード</td>
			<td class="common_search_cell_header cell_center" style="width:auto;">食 材 名【規格】</td>
			<td class="common_search_cell_header cell_center" style="width:80px;" >調理単位</td>
			<td class="common_search_cell_header cell_center" style="width:80px;" >選択</td>
		</tr>
	</table>
	<div id="idTMF310LayerSyokuzaiSearchMeisai" style="width: 797px; height:300px; overflow:auto; margin-left:12px; padding:0px; text-align:left;">
	<table width="780px" class="tbl_radius tbl_shadow tbl_border" style="margin:0px">
	<%for xIdx=0 to Ubound(xListTbl,2)%>
		<tr>
			<td class="cell_field cell_right" width="120px"><%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAICD,xIdx)%></td>
			<td class="cell_field cell_left" width="*"><%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAINM,xIdx)%></td>
			<td class="cell_field cell_center" width="80px"><%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANINM,xIdx)%></td>
			<td class="cell_field cell_center" width="80px">
			<%
			xSelZumiFlg = 0
			for xSelZumixIdx = 0 to Ubound(xSelZumiSyokuzaiCd)
				if cstr(xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAICD,xIdx)) = cstr(Trim(xSelZumiSyokuzaiCd(xSelZumixIdx))) then
					xSelZumiFlg = 1
					exit for
				end if
			next
			%>			
			<div id="checkSyokuzai<%=xIdx%>">
				<%if xSelZumiFlg = 0 then%>
					<img src="<%= G_CON_IMG_BTN_SUB_CONFIG2 %>" class="img_button" id="checkSyokuzai<%=xIdx%>" name="chkSyokuzai<%=xIdx%>" alt="設定" onclick="afTMF310LayerSelSyokuzai(<%=xIdx%>)" style="width:60px;">
				<%else%>
					&nbsp;
				<%end if%>
			</div></td>
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchSyokuzaiCd<%=xIdx%>" 		name="hidSyokuzaiSearchSyokuzaiCd" 		value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAICD,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchSyokuzaiNm<%=xIdx%>" 		name="hidSyokuzaiSearchSyokuzaiNm" 		value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAINM,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTyoritani<%=xIdx%>" 		name="hidSyokuzaiSearchTyoritani" 		value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANINM,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchKikaku<%=xIdx%>" 			name="hidSyokuzaiSearchKikaku" 			value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_KIKAKU,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTanka<%=xIdx%>" 			name="hidSyokuzaiSearchTanka" 			value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANKA,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchHaikiRate<%=xIdx%>" 		name="hidSyokuzaiSearchHaikiRate" 		value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_HAIKIRATE,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchHanseihinKbn<%=xIdx%>" 	name="hidSyokuzaiSearchHanseihinKbn" 	value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_HANSEIHINKBN,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchCalory<%=xIdx%>" 			name="hidSyokuzaiSearchCalory" 			value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_CALORIE,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTyoritaniCd<%=xIdx%>" 	name="hidSyokuzaiSearchTyoritaniCd" 	value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANICD,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchShiiresakiNm<%=xIdx%>"	name="hidSyokuzaiSearchShiiresakiNm" 	value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SHIIRESAKINM,xIdx)%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchZeiHyojiKbn"           name="hidSyokuzaiSearchZeiHyojiKbn"     value="<%=apintZeiHyojiKbn%>">
			<input type="hidden" id="hidTMF310LayerSyokuzaiSearchNewStartDate" name="hidSyokuzaiSearchNewStartDate" value="<%=apstrNewReserveDay%>">
		</tr>
	<%next%>
	</table>
		</div>
</td>
</tr>
</table>
<br>
	<input type="hidden" id="hidTMF310LayerSyokuzaiPageHoukou" 		name="hidSyokuzaiPageHoukou" 	value="<%= apintPageHoukou%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchRecNum" 		name="hidSyokuzaiSearchRecNum" 	value="<%= aplngRecNum%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchSelPage" 		name="hidSyokuzaiSearchSelPage" value="<%= aplngSelPage%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchPageMax" 		name="hidSyokuzaiSearchPageMax" value="<%= xPageMax%>">
	<%'ウィンドウ区分%>
	<input type="hidden" id="hidTMF310LayerWindowKbn" value="<%=apintWindowKbn%>">
<%
end sub

Sub asTMF310LayerRecipeDispSyokuzaiAdd
'************************************************************************
'*  関数名      : Sub asTMF310LayerRecipeDispSyokuzaiAdd
'*  機能概要    : レシピ設定画面食材追加処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

	on error resume next
	'食材追加処理
		
%>
	<input type="hidden" id="hidTMF310LayerSelGyotaiCd" value="<%=aplngGyotaiCd%>">
	<input type="hidden" id="hidTMF310LayerSelTenpoCd" value="<%=aplngTenpoCd%>">
	<input type="hidden" id="hidTMF310LayerNewOldKbn" value="<%=apNewOldKbn%>">
	<input type="hidden" id="hidTMF310LayerFirstSecondKbn" value="<%=request("hidFirstSecondKbn")%>">
	<input type="hidden" id="hidTMF310LayerMenuSiyoFlg" value="<%=apMenuSiyoFlg%>">
	<input type="hidden" id="hidTMF310LayerHyojiKbn" value="<%=apintHyojiKbn%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchSyokuzaiCd0" name="hidSyokuzaiSearchSyokuzaiCd" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAICD,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchSyokuzaiNm0" name="hidSyokuzaiSearchSyokuzaiNm" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAINM,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTyoritani0" name="hidSyokuzaiSearchTyoritani" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANINM,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchKikaku0" name="hidSyokuzaiSearchKikaku" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_KIKAKU,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTanka0" name="hidSyokuzaiSearchTanka" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANKA,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchHaikiRate0" name="hidSyokuzaiSearchHaikiRate" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_HAIKIRATE,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchHanseihinKbn0" name="hidSyokuzaiSearchHanseihinKbn" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_HANSEIHINKBN,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchCalory0" name="hidSyokuzaiSearchCalory" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_CALORIE,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchZeiHyojiKbn" name="hidSyokuzaiSearchZeiHyojiKbn" value="<%=apintZeiHyojiKbn%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchNewStartDate" name="hidSyokuzaiSearchNewStartDate" value="<%=apstrNewReserveDay%>">
	<%'ウィンドウ区分%>
	<input type="hidden" id="hidTMF310LayerWindowKbn" value="<%=apintWindowKbn%>">
			
<script Language="JavaScript">
<!--
	afTMF310LayerSelSyokuzai(0);
-->
</script>
<%
end sub

Sub asTMF310LayerSyokuzaiChangeDispSyokuzaiSet
'************************************************************************
'*  関数名      : Sub asTMF310LayerSyokuzaiChangeDispSyokuzaiSet
'*  機能概要    : 食材変更画面食材追加処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'************************************************************************

	on error resume next
	'食材追加処理
		
%>
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchSyokuzaiCd0" name="hidSyokuzaiSearchSyokuzaiCd" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAICD,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchSyokuzaiNm0" name="hidSyokuzaiSearchSyokuzaiNm" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SYOKUZAINM,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTyoritani0" name="hidSyokuzaiSearchTyoritani" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANINM,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchKikaku0" name="hidSyokuzaiSearchKikaku" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_KIKAKU,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTanka0" name="hidSyokuzaiSearchTanka" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANKA,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchHaikiRate0" name="hidSyokuzaiSearchHaikiRate" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_HAIKIRATE,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchHanseihinKbn0" name="hidSyokuzaiSearchHanseihinKbn" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_HANSEIHINKBN,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchCalory0" name="hidSyokuzaiSearchCalory" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_CALORIE,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTyoritaniCd0" name="hidSyokuzaiSearchTyoritaniCd" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_TANICD,0)%>">
	<input type="hidden" id="hidTMF310LayerSyokuzaiSearchShiiresakiNm0" name="hidSyokuzaiSearchShiiresakiNm" value="<%=xListTbl(P_CON_TMF310_LAYER_SYOKUZAI_SHIIRESAKINM,0)%>">
			
	<input type="hidden" id="hidTMF310LayerHyojiKbn" name="hidHyojiKbn" value="<%=apintHyojiKbn%>">
	<%'ウィンドウ区分%>
	<input type="hidden" id="hidTMF310LayerWindowKbn" value="<%=apintWindowKbn%>">
<script Language="JavaScript">
<!--
	afTMF310LayerSelSyokuzai(0);
-->
</script>
<%
end sub
%>
