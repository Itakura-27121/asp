<!-- meisai_ajax_search_html.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'明細表示左マージン
	Const P_CON_MEISAI_LEFT_MARGIN = 30
	'明細表示縦限度(限度を超えるとスクロール表示)
	Const P_CON_MEISAI_HEIGHT_LIMIT = 400
	'メニュー明細(単一表示)横幅
	Const P_CON_WIDTH_MENU_MEISAI_SINGLE = 970
	'メニュー明細(複数表示)横幅
	Const P_CON_WIDTH_MENU_MEISAI_MULTI = 800


Sub asMeisaiHtml
'************************************************************************
'*  ファイル名  : Sub asMeisaiHtml
'*  機能概要    : メニュー明細画面
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.21  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim xWidthPx
	
	Select Case apintPhase
		Case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO, P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO
			xWidthPx = 700
		Case P_CON_SHORI_MODE_MEISAI_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU
			If apintRecipePhase = P_CON_SHORI_MODE_MENU Then
				xWidthPx = 1000
			Else
				xWidthPx = 890
			End If
		Case P_CON_SHORI_MODE_MEISAI_MULTI,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI,P_CON_SHORI_MODE_MEISAI_GYOTAITENPO
			xWidthPx = 700
	End Select
%>
<div style="margin-left:30px; width:<%=xWidthPx%>px;">
	<%
	Call asMeisaiHeader
	
	Select Case apintPhase
		Case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO, P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO
			'業態店舗画面より
			Call asMeisaiGyotaiTenpoDetailHtml
		Case P_CON_SHORI_MODE_MEISAI_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU
			'単一画面より
			If apintRecipePhase = P_CON_SHORI_MODE_MENU Then
				'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
				Call asMeisaiMenuTanituDetailHtml
			Else
				'■■■半製品ﾚｼﾋﾟ■■■
				Call asMeisaiHanseihinTanituDetailHtml
			End If
		Case P_CON_SHORI_MODE_MEISAI_MULTI,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI
			'複数画面より
			Call asMeisaiMultiDetailHtml
	End Select
	%>
</div>
<%
End Sub


Sub asMeisaiHeader
'************************************************************************
'*	ファイル名	: Sub asMeisaiHeader
'*	版数		: 001
'*	機能概要	: 明細画面(ﾍｯﾀﾞｰ)
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*  　　　　    : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	
	'--- 現在ページ
	xPage = clng(aplngRecNum) / clng(apintHyojiKensu) + 1
	'--- 総ページ数
	xPageMax = (clng(xListCnt) + clng(apintHyojiKensu) - 1) \ clng(apintHyojiKensu)
	'--- 件数情報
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

	call asCreateJavascriptHtml_AjaxMeisai()
%>

<table width="100%">
<tr>
	<td></td>
	<td></td>
	<td class="cell_right">
	<%Select Case apintPhase%>
		<%Case P_CON_SHORI_MODE_MEISAI_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>
			<%'単一画面より%>
			<%If apintRecipePhase = P_CON_SHORI_MODE_MENU Then%>
				<%'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■%>
				<%Select Case apintZeiHyojiKbn%>
					<%Case 1%>
						※売価・原価は税込で表示されています。
					<%Case 2%>
						※売価・原価は税抜で表示されています。
				<%End Select%>
			<%Else%>
				<%'■■■半製品ﾚｼﾋﾟ■■■%>
				<%Select Case apintZeiHyojiKbn%>
					<%Case 1%>
						※原価は税込で表示されています。
					<%Case 2%>
						※原価は税抜で表示されています。
				<%End Select%>
			<%End If%>
			
	<%End Select%>
	</td>
</tr>
</table>
<table width="100%">
<tr>
	<td class="cell_left" width="180px">
		<table width="100%">
		<tr>
			<td class="cell_center" width="50%"><img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgMenuMeisai_SelectAll" class="img_button" alt="全選択" onclick="$('.chkMenuMeisaiMain_Flg').attr('checked','checked');" /></td>
			<td class="cell_center" width="50%"><img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgMenuMeisai_SelectAllCancel" class="img_button" alt="全選択解除" onclick="$('.chkMenuMeisaiMain_Flg').removeAttr('checked');" /></td>
		</tr>
		</table>
	</td>

	<td class="cell_center" width="*">
		<table>
		<tr>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" name="imgMenuMeisai_PagePrev2" id="imgMenuMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"/>
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" name="imgMenuMeisai_PagePrev" id="imgMenuMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" />
			</td>
			<td nowrap>
				<select name="selMenuMeisai_Page" id="selMenuMeisai_Page" class="selNum2" onchange="asjMovePage($(this).val());">
					<%For xIdx = 1 To xPageMax %>
					<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
					<%Next %>
				</select>
				/<%=xPageMax%>ページ&nbsp;&nbsp;（<%=xListCnt%>件）&nbsp;&nbsp;
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" name="imgMenuMeisai_PageNext" id="imgMenuMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" />
			</td>
			<td width="45px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" name="imgMenuMeisai_PageNext2" id="imgMenuMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" />
			</td>			
		</tr>
		</table>
	</td>
	<td class="cell_right" width="180px">
		表示件数
		<select id="selMenuMeisai_DisplayCount" class="selNum2" onchange="asChange_MenuMeisai_DisplayCount();">
			<%For xIdx = 0 To UBound(aparrDisplayCount) %>
			<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(apintHyojiKensu, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<%Next %>
		</select>
		件
	</td>
</tr>
<table>	
<input type="hidden" id="hidPhase"						name="hidPhase"						value="<%= apintPhase%>">
<input type="hidden" id="hidLogName"					name="hidLogName"					value="<%= apstrLogName %>">
<input type="hidden" id="hidPageHoukou"					name="hidPageHoukou"				value="<%= apintPageHoukou%>">
<input type="hidden" id="hidRecNum"						name="hidRecNum"					value="<%= aplngRecNum%>">
<input type="hidden" id="hidSelPage"					name="hidSelPage"					value="<%= aplngSelPage%>">
<input type="hidden" id="hidPageMax"					name="hidPageMax"					value="<%= xPageMax%>">
<input type="hidden" id="hidPageHoukou"					name="hidPageHoukou"				value="<%= apintPageHoukou%>">
<input type="hidden" id="hidMeisaiTani"					name="hidMeisaiTani"				value="<%= apintMeisaiTani%>">
<input type="hidden" id="hidSelGyotaiCd"				name="hidSelGyotaiCd"				value="<%= aplngGyotaiCd%>">
<input type="hidden" id="hidSelTenpoCd"					name="hidSelTenpoCd"				value="<%= aplngTenpoCd%>">
<input type="hidden" id="hidSelGyotaiList"				name="hidSelGyotaiList"				value="<%= Request("hidSelGyotaiList")%>">
<input type="hidden" id="hidSelTenpoList"				name="hidSelTenpoList"				value="<%= Request("hidSelTenpoList")%>">
<input type="hidden" id="hidStrSyoriTime"				name="hidStrSyoriTime"				value="<%= apStrSyoriTime%>">
<input type="hidden" id="hidKoushinCnt"					name="hidKoushinCnt"				value="<%= ubound(xListTbl,2)%>">
<input type="hidden" id="hidMenuSiyoFlg"				name="hidMenuSiyoFlg"				value="<%= apMenuSiyoFlg%>">
<input type="hidden" id="hidMenuPhase"					name="hidMenuPhase"					value="<%= apintRecipePhase%>">
<input type="hidden" id="hidHanseihinRecipeTani"		name="hidHanseihinRecipeTani"		value="<%= apintHanseihinRecipeTani%>">
<input type="hidden" id="hidKitenbi"					name="hidKitenbi"					value="<%= apstrKiten%>">
<input type="hidden" id="hidGetsudoTo"					name="hidGetsudoTo"					value="<%= apstrDateGetsudoTo%>">
<input type="hidden" id="hidTaisyobi"					name="hidTaisyobi"					value="<%= apStrTaisyoBi%>">
<input type="hidden" id="hidMeisaiPhase"				name="hidMeisaiPhase"				value="<%= apintMeisaiPhase%>">
<input type="hidden" id="hidGyotaiTenpoTransitionFlg"   name="hidGyotaiTenpoTransitionFlg"  value="<%= apintGyotaiTenpoTransitionFlg%>">
<input type="hidden" id="hidWkUpdAfterUpdFlg"   		name="hidWkUpdAfterUpdFlg"  		value="0">
<input type="hidden" id="hidWkUpdMenuCd"   				name="hidWkUpdMenuCd"  				value="">
<input type="hidden" id="hidZeiHyojiKbn"   				name="hidZeiHyojiKbn"  				value="<%= apintZeiHyojiKbn%>">

<%
End Sub

Sub asMeisaiMenuTanituDetailHtml
'************************************************************************
'*  ファイル名  : Sub asMeisaiMenuTanituDetailHtml
'*  機能概要    : ﾒﾆｭｰﾚｼﾋﾟ明細画面（単一）
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim xIdx
	Dim xOldNewKbn

%>
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="common_search_cell_header cell_center" rowspan="2" style="width: 60px">更新対象</td>
		<td class="common_search_cell_header cell_center" rowspan="2" style="width: 100px">ﾒﾆｭｰｺｰﾄﾞ</td>
	    <td class="common_search_cell_header cell_center" rowspan="2">ﾒﾆｭｰ名称</td>
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 65px">設定単位</td>
	    <td class="common_search_cell_header cell_center" colspan="2">設定食材数</td>
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 40px">新区分</td>
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 65px">売価</td>
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 65px">原価</td>
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 65px">原価率</td>
	    <%if cint(xListTbl(P_CON_TEMPSONZAIFLG,0)) <> 9 then%><td class="common_search_cell_header cell_center" rowspan="2" style="width: 70px">添付資料</td><%end if%><%'添付使用%>	
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 70px">ﾚｼﾋﾟ設定</td>
	</tr>
	<tr>		
		<td class="common_search_cell_header cell_center" style="width: 35px">共通</td>
		<td class="common_search_cell_header cell_center" style="width: 35px">新</td>
	</tr>
	<%For xIdx = 0 To ubound(xListTbl,2)%>
	<tr>
		<td class="cell_field_odd cell_center">
			<input type="checkbox" name="updTaisyo" id="updTaisyo<%=xIdx%>" class="chkMenuMeisaiMain_Flg" <%if cint(xListTbl(P_CON_KOSINTAISYOFLG,xIdx)) = 1 then%><%="checked"%><%end if%> >
		</td>
		<td class="cell_field_odd cell_left">
			<%=cstr(xListTbl(P_CON_CODE,xIdx))%>
		</td>
		<td class="cell_field_odd cell_left">
			<%=Trim(cstr(cfNullToDefault(xListTbl(P_CON_MEISYO,xIdx),"")))%>
		</td>
	    <td class="cell_field_odd cell_center">
	    	<%if cint(xListTbl(P_CON_SYOKUZAISU_KYOTU,xIdx)) = 0 and cint(xListTbl(P_CON_SYOKUZAISU_SIN,xIdx)) = 0 then%>
	    		&nbsp;
	    	<%else%>
				<%select case cint(xListTbl(P_CON_SETTEITANI,xIdx))%>
				<%case 0%>
					業態
				<%case 1%>
					業態/店舗
				<%case 2%>
					店舗
				<%case 3%>
					企業
				<%case else%>
					<%If apMenuSiyoFlg = P_CON_GYOTAIMENU Then%>
						業態
					<%else%>
						業態/店舗
					<%end if%>
				<%end select%>
			<%end if%>
	    </td>
	    <td class="cell_field_odd cell_right">
			<%if cint(xListTbl(P_CON_SYOKUZAISU_KYOTU,xIdx)) = 0 then%>
				&nbsp;
			<%else%>
				<%=cint(xListTbl(P_CON_SYOKUZAISU_KYOTU,xIdx))%>
			<%end if%>
	    </td>
	    <td class="cell_field_odd cell_right">
			<%if cint(xListTbl(P_CON_SYOKUZAISU_SIN,xIdx)) = 0 then%>
				&nbsp;
			<%else%>
				<%=cint(xListTbl(P_CON_SYOKUZAISU_SIN,xIdx))%>
			<%end if%>
	    </td>
	    <td class="cell_field_odd cell_center">
			<%if cint(xListTbl(P_CON_SINKBN,xIdx)) = 1 then%>
				新
				<%xOldNewKbn = 2%>
			<%else%>
				&nbsp;
				<%xOldNewKbn = 0%>
			<%end if%>
	    </td>
	    <td class="cell_field_odd cell_right">
			<%=afCommaEdit(CCur(xListTbl(P_CON_BAIKA,xIdx)))%>
	    </td>
	    <td class="cell_field_odd cell_right">
			<%=afCommaEdit(cfRoundFormatNumber(CCur(xListTbl(P_CON_GENKA,xIdx)),2))%>
	    </td>
	    <td class="cell_field_odd cell_right">
			<%=afCommaEdit(cfRoundFormatNumber(CCur(xListTbl(P_CON_GENKARITU,xIdx)),2))%>%
	    </td>
	    	<%select case cint(xListTbl(P_CON_TEMPSONZAIFLG,xIdx))%>
			<%'添付データなし%>
			<%case 0%>
			    <td class="cell_field_odd cell_center">
					<img src="<%= P_CON_IMG_BTN_ATTACHECONFIG %>" class="img_button" id="btnPrevData" alt="添付" onclick="asAttacheULDL(<%=cint(xListTbl(P_CON_TEMPSONZAIFLG,xIdx))%>,'<%=cstr(xListTbl(P_CON_CODE,xIdx))%>',<%=cint(xListTbl(P_CON_SETTEITANI,xIdx))%>,'<%=apMenuSiyoFlg%>',<%=xOldNewKbn%>)" width="100%" height="100%">
			    </td>
			<%'添付データあり%>
			<%case 1%>
			    <td class="cell_field_odd cell_center">
		  			<img src="images/ix_leaf.gif" class="img_button" id="btnPrevData" alt="添付" onclick="asAttacheULDL(<%=cint(xListTbl(P_CON_TEMPSONZAIFLG,xIdx))%>,'<%=cstr(xListTbl(P_CON_CODE,xIdx))%>',<%=cint(xListTbl(P_CON_SETTEITANI,xIdx))%>,'<%=apMenuSiyoFlg%>',<%=xOldNewKbn%>)"  WIDTH="14" HEIGHT="18">
				</td>
			<%'添付使用不可%>
			<%case else%>
			<%end select%>
	    <td class="cell_field_odd cell_center">
		  <img src="<%= P_CON_IMG_BTN_CONFIG %>" class="img_button" id="btnPrevData" alt="設定" 
		  	onclick="asRecipeLayerOpen('<%=cstr(xListTbl(P_CON_CODE,xIdx))%>',<%=cint(xListTbl(P_CON_SETTEITANI,xIdx))%>,'<%=apMenuSiyoFlg%>', <%=apintPhase%>, 
										'<%=apstrLogName%>', '<%=apStrSyoriTime%>', <%=aplngGyotaiCd%>, <%=aplngTenpoCd%>, <%=apintRecipePhase%>, <%=apintHanseihinRecipeTani%>, 
										'<%=apstrKiten%>', '<%=apstrDateGetsudoTo%>', '<%=apstrTaisyobi%>', <%=apintGyotaiTenpoTransitionFlg%>, 10, <%=apintZeiHyojiKbn%>)" width="100%" height="100%">
	    </td>
	</tr>
	<input type="hidden" id="hidCode<%=xIdx%>" name="hidCode" value="<%=cstr(xListTbl(P_CON_CODE,xIdx))%>">
	<%Next%>
</table>
<%	
End Sub


Sub asMeisaiHanseihinTanituDetailHtml
'************************************************************************
'*  ファイル名  : Sub asMeisaiHanseihinTanituDetailHtml
'*  機能概要    : 半製品ﾚｼﾋﾟ明細画面（単一）
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim xIdx
	Dim xClass
	Dim xRowspan
	Dim xColspan


	if apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then
		xRowspan = "rowspan=2"	
		xColspan = "colspan=2"
	else
		xRowspan = ""
		xColspan = " style=""width: 70px"""
	end if
%>
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="common_search_cell_header cell_center" <%=xRowspan%> style="width: 60px">更新対象</td>
		<td class="common_search_cell_header cell_center" <%=xRowspan%> style="width: 100px">食材ｺｰﾄﾞ</td>
		<td class="common_search_cell_header cell_center" <%=xRowspan%>>食材名称</td>
		<td class="common_search_cell_header cell_center" <%=xColspan%>>設定食材数</td>
		<td class="common_search_cell_header cell_center" <%=xRowspan%> style="width: 40px">新区分</td>
		<td class="common_search_cell_header cell_center" <%=xRowspan%> style="width: 65px">原価</td>
		<td class="common_search_cell_header cell_center" <%=xRowspan%> style="width: 60px">ﾚｼﾋﾟ設定</td>
	</tr>
	<%if apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then %>
		<tr>
			<td class="common_search_cell_header cell_center" style="width: 35px">共通</td>
			<td class="common_search_cell_header cell_center" style="width: 35px">新</td>
		</tr>
	<%end if%>
	<%For xIdx = 0 To ubound(xListTbl,2)%>
	<tr>
		<td class="cell_field_odd cell_center">
			<input type="checkbox" name="updTaisyo" id="updTaisyo<%=xIdx%>" class="chkMenuMeisaiMain_Flg" <%if cint(xListTbl(P_CON_KOSINTAISYOFLG,xIdx)) = 1 then%><%="checked"%><%end if%> >
		</td>
		<td class="cell_field_odd cell_left">
			<%=cstr(xListTbl(P_CON_CODE,xIdx))%>
		</td>
		<td class="cell_field_odd cell_left">
			<%=Trim(cstr(cfNullToDefault(xListTbl(P_CON_MEISYO,xIdx),"")))%>
		</td>
	    <td class="cell_field_odd cell_right">
			<%if cint(xListTbl(P_CON_SYOKUZAISU_KYOTU,xIdx)) = 0 then%>
			&nbsp;
			<%else%>
			<%=cint(xListTbl(P_CON_SYOKUZAISU_KYOTU,xIdx))%>
			<%end if%>
	    </td>
		<%if apintHanseihinRecipeTani = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then %>
		    <td class="cell_field_odd cell_right" >
				<%if cint(xListTbl(P_CON_SYOKUZAISU_SIN,xIdx)) = 0 then%>
				&nbsp;
				<%else%>
				<%=cint(xListTbl(P_CON_SYOKUZAISU_SIN,xIdx))%>
				<%end if%>
		    </td>
	    <%end if%>
	    <td class="cell_field_odd cell_center">
			<%if cint(xListTbl(P_CON_SINKBN,xIdx)) = 1 then%>新<%else%>&nbsp;<%end if%>
	    </td>
	    <td class="cell_field_odd cell_right">
			<%=afCommaEdit(cfRoundFormatNumber(CCur(xListTbl(P_CON_GENKA,xIdx)),2))%>
	    </td>
	    <td class="cell_field_odd cell_center">
			<img src="<%= P_CON_IMG_BTN_CONFIG %>" class="img_button" id="btnPrevData" alt="設定" 
				onclick="asRecipeLayerOpen('<%=cstr(xListTbl(P_CON_CODE,xIdx))%>',<%=cint(xListTbl(P_CON_SETTEITANI,xIdx))%>,'<%=apMenuSiyoFlg%>', <%=apintPhase%>, '<%=apstrLogName%>', 
											'<%=apStrSyoriTime%>', 0, <%=aplngTenpoCd%>, <%=apintRecipePhase%>, <%=apintHanseihinRecipeTani%>, '<%=apstrKiten%>', '<%=apstrDateGetsudoTo%>', 
											'<%=apstrTaisyobi%>', <%=apintGyotaiTenpoTransitionFlg%>, 10, <%=apintZeiHyojiKbn%>)" width="100%" height="100%">
	    </td>
	</tr>
	<input type="hidden" id="hidCode<%=xIdx%>" name="hidCode" value="<%=cstr(xListTbl(P_CON_CODE,xIdx))%>">
	<%Next%>
</table>
<%	
End Sub


Sub asDispResultHtml(xPhase)
'************************************************************************
'*	ファイル名	: Sub asDispResultHtml
'*	版数		: 001
'*	機能概要	: 結果表示画面(dllエラー用)
'*	備考		: 
'*  更新履歴    : Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xIdx
%><table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			select case xPhase
				case 0
					Response.Write(MSG_INF003)
				case else
					Response.Write(MSG_ERR001)
			end select
			
			%>
		<br></strong></font>
	</td>
</tr>
</table>
<%	
End Sub


Sub asMeisaiMultiDetailHtml
'************************************************************************
'*  ファイル名  : Sub asMeisaiMultiDetailHtml
'*  機能概要    : 明細画面(複数)
'*  備考        :
'*  更新履歴    : Rev 13.5.30  新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim xIdx
	
%>
<table width="100%" class="tbl_radius tbl_shadow tbl_border;">
	<tr>
		<td class="common_search_cell_header cell_center" style="width: 60px">更新対象</td>
		<td class="common_search_cell_header cell_center" style="width: 100px"><%If apintRecipePhase = P_CON_SHORI_MODE_MENU Then Response.Write("ﾒﾆｭｰ") End If%>ｺｰﾄﾞ</td>
	    <td class="common_search_cell_header cell_center"><%If apintRecipePhase = P_CON_SHORI_MODE_MENU Then Response.Write("ﾒﾆｭｰ") End If%>名称</td>
	    <td class="common_search_cell_header cell_center" style="width: 80px">利用店舗数</td>
	</tr>
	<%For xIdx = 0 To ubound(xListTbl,2)%>
	<tr>
		<td class="cell_field_odd cell_center">
			<input type="checkbox" name="updTaisyo" id="updTaisyo<%=xIdx%>" class="chkMenuMeisaiMain_Flg" <%if cint(xListTbl(P_CON_MULTI_KOSINTAISYOFLG,xIdx)) = 1 then%><%="checked"%><%end if%> >
		</td>
		<td class="cell_field_odd cell_right">
			<%=cstr(xListTbl(P_CON_MULTI_CODE,xIdx))%>
		</td>
		<td class="cell_field_odd">
			<%=cstr(xListTbl(P_CON_MULTI_MEISYO,xIdx))%>
		</td>
	    <td class="cell_field_odd cell_right">
			<%=afCommaEdit(cstr(xListTbl(P_CON_MULTI_RIYOTENPOSU,xIdx)))%>
	    </td>
	</tr>
	<input type="hidden" id="hidCode<%=xIdx%>" name="hidCode" value="<%=cstr(xListTbl(P_CON_MULTI_CODE,xIdx))%>">
	<%next%>
</table>

<%	
End Sub

Sub asMeisaiGyotaiTenpoDetailHtml
'************************************************************************
'*  ファイル名  : Sub asMeisaiGyotaiTenpoDetailHtml
'*  機能概要    : 業態/店舗明細画面(明細)
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim xIdx
	Dim xClass
	Dim xDataSonzaiFlg			'0:存在しない 1:存在する
	
	Dim xGyotaiKey				'業態ﾒﾆｭｰがなく店舗ﾒﾆｭｰが存在する場合のﾍｯﾀﾞｰ出力用

	xGyotaiKey = 0
%>
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="common_search_cell_header cell_center" colspan="2">更新対象メニュー</td>
		<td class="common_search_cell_header cell_center" rowspan="2">名 称</td>
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 100px">メニュー数</td>
	    <td class="common_search_cell_header cell_center" rowspan="2" style="width: 100px">レシピ登録済み<br>メニュー数</td>
	</tr>
	<tr>		
		<td class="common_search_cell_header cell_center" style="width: 45px">業態</td>
		<td class="common_search_cell_header cell_center" style="width: 45px">店舗</td>
	</tr>
	<%For xIdx = 0 To Ubound(xListTbl,2)%>
		<%
		'業態ﾍｯﾀﾞｰ出力判断
		if xIdx = 0 then
		'初期処理
			if cint(xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx)) <> 0 then
				'ﾍｯﾀﾞｰ出力処理
				asMeisaiGyotaiTenpoGyotaiHeaderHtml(xIdx)
			end if
			xGyotaiKey = cint(xListTbl(P_CON_GYOTAITENPO_GYOTAICD,xIdx))
		else
		'キーブレイク判断
			if xGyotaiKey <> cint(xListTbl(P_CON_GYOTAITENPO_GYOTAICD,xIdx)) then
				if cint(xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx)) <> 0 then
					'ﾍｯﾀﾞｰ出力処理
					asMeisaiGyotaiTenpoGyotaiHeaderHtml(xIdx)
				end if
				xGyotaiKey = cint(xListTbl(P_CON_GYOTAITENPO_GYOTAICD,xIdx))
			end if
		end if
		%>	
	<tr>
	<%
		if cint(xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx)) = 0 then
			xClass = "cell_field_even"
		else
			xClass = "cell_field_odd"
		end if
		if cint(xListTbl(P_CON_GYOTAITENPO_MENUSU,xIdx)) = 0 and cint(xListTbl(P_CON_GYOTAITENPO_RECIPEZUMI_MENUSU,xIdx)) = 0 then
			xDataSonzaiFlg = 0
		else
			xDataSonzaiFlg = 1
		end if
		%>
		<td class="<%=xClass%> cell_center">
			<%if cint(xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx)) = 0 then%>
				<%if xDataSonzaiFlg = 0 then%>
					&nbsp;
				<%else%>
					<input type="checkbox" name="updTaisyo" id="updTaisyo<%=xIdx%>" class="chkMenuMeisaiMain_Flg" <%if cint(xListTbl(P_CON_GYOTAITENPO_KOSINTAISYOFLG,xIdx)) = 1 then%><%="checked"%><%end if%> >
				<%end if%>
			<%else%>
				&nbsp;
			<%end if%>
		</td>
		<td class="<%=xClass%> cell_center">
			<%if cint(xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx)) = 0 then%>
				&nbsp;
			<%else%>
				<%if xDataSonzaiFlg = 0 then%>
					&nbsp;
				<%else%>
					<input type="checkbox" name="updTaisyo" id="updTaisyo<%=xIdx%>" class="chkMenuMeisaiMain_Flg" <%if cint(xListTbl(P_CON_GYOTAITENPO_KOSINTAISYOFLG,xIdx)) = 1 then%><%="checked"%><%end if%> >
				<%end if%>
			<%end if%>
		</td>
		<td class="<%=xClass%>">
			<%=cstr(xListTbl(P_CON_GYOTAITENPO_MEISYO,xIdx))%>
		</td>
	    <td class="<%=xClass%> cell_center">
			<%if xDataSonzaiFlg = 0 then%>
				&nbsp;
			<%else%>
				<%=cint(xListTbl(P_CON_GYOTAITENPO_MENUSU,xIdx))%>
			<%end if%>
	    </td>
	    <td class="<%=xClass%> cell_center">
			<%if xDataSonzaiFlg = 0 then%>
				&nbsp;
			<%else%>
				<div class="forLinkText" onclick="asClickRecipeMenuSu(<%=xListTbl(P_CON_GYOTAITENPO_GYOTAICD,xIdx)%>,<%=xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx)%>,<%=cint(xListTbl(P_CON_GYOTAITENPO_MENUSIYOHANDANFLG,xIdx))%>)">
					<%=cint(xListTbl(P_CON_GYOTAITENPO_RECIPEZUMI_MENUSU,xIdx))%>
				</div>
			<%end if%>
	    </td>
	</tr>
	<input type="hidden" id="hidCode<%=xIdx%>" name="hidCode" value="<%=cstr(right("0000" & xListTbl(P_CON_GYOTAITENPO_GYOTAICD,xIdx),4) & right("0000" & xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx),4))%>">
	<%Next%>		
</table>

<%	
End Sub

Sub asMeisaiGyotaiTenpoGyotaiHeaderHtml(xIdx)
'************************************************************************
'*	ファイル名	: Sub asMeisaiGyotaiTenpoGyotaiHeaderHtml
'*	版数		: 001
'*	機能概要	: 業態/店舗明細画面(業態ﾍｯﾀﾞｰ)
'*	備考		: 業態ﾒﾆｭｰがなく店舗ﾒﾆｭｰが存在する場合のﾍｯﾀﾞｰ出力用
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xClass
	
	xClass = "cell_field_even"
%>
	<tr>
		<td class="<%=xClass%> cell_center">
			&nbsp;
		</td>
		<td class="<%=xClass%> cell_center">
			&nbsp;
		</td>
		<td class="<%=xClass%>">
			<%=cstr(xListTbl(P_CON_GYOTAITENPO_GYOTAIMEISYO,xIdx))%>
		</td>
	    <td class="<%=xClass%> cell_center">
			&nbsp;
	    </td>
	    <td class="<%=xClass%> cell_center">
			&nbsp;
	    </td>
	</tr>
	<input type="hidden" id="hidCode<%=xIdx%>" name="hidCode" value="<%=cstr(right("0000" & xListTbl(P_CON_GYOTAITENPO_GYOTAICD,xIdx),4) & right("0000" & xListTbl(P_CON_GYOTAITENPO_TENPOCD,xIdx),4))%>">

<%	
End Sub

Sub asRecipeChangeHtml
'************************************************************************
'*	ファイル名	: Sub asRecipeChangeHtml
'*	版数		: 001
'*	機能概要	: レシピ変更食材選択画面
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	
	'横幅設定
	Dim xWidth1
	Dim xWidth2
	Dim xWidth3
	Dim xWidth4
	Dim xWidth5
	Dim xWidth6
	Dim xTotalWidth
	xWidth1 = 100
	xWidth2 = 100
	xWidth3 = 250
	xWidth4 = 200
	xWidth5 = 80
	xWidth6 = 80
	xTotalWidth = xWidth1 + xWidth2 + xWidth3 + xWidth4 + xWidth5 + xWidth6
	
%>

<div id="idRecipeChangeMeisai">
	
	<%'メッセージ表示部%>
	<table align="center">
	<tr>
		<td>
			<div id="divFoodChangeLayer_Message" style="display:none;">
				<table style="width:<%=xTotalWidth%>px; height:100%">
				<tr>
					<td class="forMessage divMessage cell_center" style="vertical-align:middle;" id="cellFoodChangeLayer_Message"></td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	</table>
	
	<%'変更食材設定部部%>
	<div id ="divFoodChangeLayer_Settei">
	
		<table align="center">
		<%'変更前食材選択部%>
		<tr>
			<td class="cell_right">
				<%Select Case apintZeiHyojiKbn%>
					<%Case 1%>
						※単価は税込で表示されています。
					<%Case 2%>
						※単価は税抜で表示されています。
				<%End Select%>
			</td>
		</tr>
		<tr>
			<td>
				<table width="<%=xTotalWidth%>px">
				<colgroup>
					<col width="<%=xWidth1%>px">
					<col width="<%=xWidth2%>px">
					<col width="<%=xWidth3%>px">
					<col width="<%=xWidth4%>px">
					<col width="<%=xWidth5%>px">
					<col width="<%=xWidth6%>px">
				</colgroup>
				<tr>
					<td class="common_search_cell_header" rowspan="2">変更前食材
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="idSyokuzaiChangeBefore" 
						 class="img_button" width="18px" height="18px" onclick="asSyokuzaiChangeSearchSecond(<%=P_CON_SYOKUZAI_POP_MODE_SYOKUZAICHANGE%>,<%=P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEBEFORE%>)">
					</td>
					<td class="common_search_cell_header cell_center">食材コード</td>
					<td class="common_search_cell_header cell_center">食材名称【規格】</td>
					<td class="common_search_cell_header cell_center">仕入先</td>
					<td class="common_search_cell_header cell_center">調理単位</td>
					<td class="common_search_cell_header cell_center">単価</td>
				</tr>
				<tr>
					<td class="cell_field_odd cell_right">
				    	<span id="spanBeforeSyokuzaiCd">&nbsp;</span>
				    	<input type="hidden" id="hidBeforeSyokuzaiCd" name="hidBeforeSyokuzaiCd" value="<%=apstrChangeBeforeSyokuzaiCd%>">
					</td>
					<td class="cell_field_odd">
				    	<span id="spanBeforeSyokuzaiNm">&nbsp;</span>
					</td>
					<td class="cell_field_odd">
				    	<span id="spanBeforeShiiresakiNm">&nbsp;</span>
					</td>
					<td class="cell_field_odd cell_center">
				    	<span id="spanBeforeTyoritani">&nbsp;</span>
				    	<input type="hidden" id="hidBeforeTyoritaniCd" name="hidBeforeTyoritaniCd" value="<%=apstrBeforeTyoritaniCd%>">
					</td>
					<td class="cell_field_odd cell_center">
				    	<span id="spanBeforeTanka">&nbsp;</span>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<%'下矢印%>
		<tr>
			<td class="cell_center">
				<img src="<% = P_CON_IMG_ARROW %>">
			</td>
		</tr>
		<%'変更後食材選択部%>
		<tr>
			<td>
				<table width="<%=xTotalWidth%>px">
				<colgroup>
					<col width="<%=xWidth1%>px">
					<col width="<%=xWidth2%>px">
					<col width="<%=xWidth3%>px">
					<col width="<%=xWidth4%>px">
					<col width="<%=xWidth5%>px">
					<col width="<%=xWidth6%>px">
				</colgroup>
				<tr>
					<td class="common_search_cell_header" rowspan="2">変更後食材
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="idSyokuzaiChangeAfter" 
						 class="img_button" width="18px" height="18px" onclick="asSyokuzaiChangeSearchSecond(<%=P_CON_SYOKUZAI_POP_MODE_SYOKUZAICHANGE%>,<%=P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEAFTER%>)">
					</td>
					<td class="common_search_cell_header cell_center">食材コード</td>
					<td class="common_search_cell_header cell_center">食材名称【規格】</td>
					<td class="common_search_cell_header cell_center">仕入先</td>
					<td class="common_search_cell_header cell_center">調理単位</td>
					<td class="common_search_cell_header cell_center">単価</td>
				</tr>
				<tr>
					<td class="cell_field_odd cell_right">
				    	<span id="spanAfterSyokuzaiCd">&nbsp;</span>
				    	<input type="hidden" id="hidAfterSyokuzaiCd" name="hidAfterSyokuzaiCd" value="">
					</td>
					<td class="cell_field_odd">
				    	<span id="spanAfterSyokuzaiNm">&nbsp;</span>
					</td>
					<td class="cell_field_odd">
				    	<span id="spanAfterShiiresakiNm">&nbsp;</span>
					</td>
					<td id="henkogosyokuzaiTyoritaniTd1" class="cell_field_odd cell_center">
				    	<span id="spanAfterTyoritani">&nbsp;</span>
				    	<input type="hidden" id="hidAfterTyoritaniCd" name="hidAfterTyoritaniCd">
					</td>
					<td class="cell_field_odd cell_center">
				    	<span id="spanAfterTanka">&nbsp;</span>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<%'フッタ部%>
		<tr>
			<td class="cell_right">
				<img src="<%= G_CON_IMG_BTN_SUB_UPDATE%>" id="imgRecipeSyokuzaiChange" name="imgRecipeSyokuzaiChange" alt="更新" class="img_right img_button ">
			</td>
		</tr>
		</table>
	
		<div id="divSyokuzaiChangeSearch"></div>

	
		<%'食材検索用%>
		<input type="hidden" id="hidSelGyotaiCd_SyokuzaiChange"         name="hidSelGyotaiCd_SyokuzaiChange"         value="<%= aplngGyotaiCd%>">
		<input type="hidden" id="hidSelTenpoCd_SyokuzaiChange"          name="hidSelTenpoCd_SyokuzaiChange"          value="<%= aplngTenpoCd%>">
		<input type="hidden" id="hidMenuSiyoFlg_SyokuzaiChange"         name="hidMenuSiyoFlg_SyokuzaiChange"         value="<%=apMenuSiyoFlg%>">
		<input type="hidden" id="hidMenuPhase_SyokuzaiChange"           name="hidMenuPhase_SyokuzaiChange"           value="<%=apintRecipePhase%>">
		<input type="hidden" id="hidHanseihinRecipeTani_SyokuzaiChange" name="hidHanseihinRecipeTani_SyokuzaiChange" value="<%=apintHanseihinRecipeTani%>">
		<input type="hidden" id="hidKitenbi_SyokuzaiChange"             name="hidKitenbi_SyokuzaiChange"             value="<%=apstrKiten%>">
		<input type="hidden" id="hidGetsudoTo_SyokuzaiChange"           name="hidGetsudoTo_SyokuzaiChange"           value="<%=apstrDateGetsudoTo%>">
		<input type="hidden" id="hidTaisyobi_SyokuzaiChange"            name="hidTaisyobi_SyokuzaiChange"            value="<%=apStrTaisyoBi%>">
		<input type="hidden" id="hidZeiHyojiKbn"                        name="hidZeiHyojiKbn"                        value="<%=apintZeiHyojiKbn%>">
	
	</div>
	
</div>


<%
End Sub

sub apErrDispHtml
'************************************************************************
'*	ファイル名	: function apErrDispHtml
'*	版数		: 001
'*	機能概要	: エラー画面表示
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
Response.Clear()
Response.Charset = "Shift_JIS"
%>

<table width="90%" height="70%" align="center">
<colgroup>
	<col width="120px">
	<col width="*">
</colgroup>

	<tr>
		<td align="center">
			<font color="red"><strong>
				<%
				Response.Write(MSG_ERR001)
				%>
			<br></strong></font>
		</td>
	</tr>
</table>
<br>
<br>
<br>
<%
end sub

%>