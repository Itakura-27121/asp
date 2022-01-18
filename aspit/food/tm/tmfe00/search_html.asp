<!-- search_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Search()
'*  機能概要    : 初期表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    Const CELL_HEADER_WIDTH = "120px"
    Const CELL_FIELD_WIDTH = "240px"
	Dim xIdx
%>


<%
'--------------------------------------------------
' ガイダンス表示部
'--------------------------------------------------
%>
<div id="divGuidance" class="nodisp">
<%
	Call asCreateHtml_Guidance()
%>
</div>


<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divSearch" class="divKensakuFrame nodisp">
<form name="frmSearch" id="idFrmSearch" action="../tmfe00/default.asp" method="POST" target="_self" onsubmit="return false">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			登録対象発注分類
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			発注分類設定単位
		</td>
		<td class="cell_field" style="width: <%=CELL_FIELD_WIDTH%>">
			<label for="rdoSearch_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>">
				<input type="radio" name="rdoSearch_HacchuBunruiTani"
				 id="rdoSearch_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>"
				 value="<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>"
				 <% = cfCompareToChecked(apintSearch_HacchuBunruiTani, P_CON_HACCHU_BUNRUI_TANI_GYOTAI) %>
				 <% = cfIIf(apblnSearch_ExistGyotai, "", "disabled") %> />業態
			</label>
			<label for="rdoSearch_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>">
				<input type="radio" name="rdoSearch_HacchuBunruiTani"
				 id="rdoSearch_HacchuBunruiTani_<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>"
				 value="<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>"
				 <% = cfCompareToChecked(apintSearch_HacchuBunruiTani, P_CON_HACCHU_BUNRUI_TANI_TENPO) %>
				 <% = cfIIf(apblnSearch_ExistTenpo, "", "disabled") %> />店舗
			</label>
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_SUPPORT_TANI %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			支援単位
		</td>
		<td class="cell_field">
			<label for="rdoSearch_SupportTani_<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>">
				<input type="radio" name="rdoSearch_SupportTani"
				 id="rdoSearch_SupportTani_<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>"
				 value="<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>"
				 <% = cfCompareToChecked(apintSearch_SupportTani, P_CON_SUPPORT_TANI_INDIVIDUAL) %> /><span class="lblHacchuBunruiTani">業態</span>個別
			</label>
			<label for="rdoSearch_SupportTani_<%=P_CON_SUPPORT_TANI_COMMON%>">
				<input type="radio" name="rdoSearch_SupportTani"
				 id="rdoSearch_SupportTani_<%=P_CON_SUPPORT_TANI_COMMON%>"
				 value="<%=P_CON_SUPPORT_TANI_COMMON%>"
				 <% = cfCompareToChecked(apintSearch_SupportTani, P_CON_SUPPORT_TANI_COMMON) %> /><span class="lblHacchuBunruiTani">業態</span>共通
			</label>
		</td>
	</tr>
	<tr id="trSearch_GyotaiIndividual" class="nodisp trSearch_Tani">
		<td id="thSearch_<% = P_CON_GUIDANCE_GYOTAI_INDIVIDUAL %>" class="cell_header">
			業態
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idGyotaiSelector" name="selGyotai" class="sel_100per">
			</select>
			<input type="hidden" id="idGyotaiSelector_InitValue"        value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL), apintSearch_GyotaiCd, 0) %>">
			<input type="hidden" id="idGyotaiSelector_FlagNoSelect"     value="1">
			<input type="hidden" id="idGyotaiSelector_FlagHacchuBunrui" value="1">
			<input type="hidden" id="idGyotaiSelector_ValueType"        value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_INDIVIDUAL %>" class="cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_Gyotai" name="selHacchuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_InitValue"    value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL), apintSearch_HacchuBunruiCd, 0) %>">
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_FlagNoSelect" value="2">
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_ValueType"    value="<% = G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idHacchuBunruiSelector_Gyotai_IdGyotaiSelect" value="idGyotaiSelector">
		</td>
	</tr>
	<tr id="trSearch_TenpoIndividual" class="nodisp trSearch_Tani">
		<td id="thSearch_<% = P_CON_GUIDANCE_TENPO_INDIVIDUAL %>" class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="FlgHacchuBunrui" value="1" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"        value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_TENPO) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL), apintSearch_TenpoIdx, 0) %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
			<input type="hidden" id="idTenpoSelector_FlagHacchuBunrui" value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_INDIVIDUAL %>" class="cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_Tenpo" name="selHacchuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_InitValue"    value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_TENPO) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL), apintSearch_HacchuBunruiCd, 0) %>">
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_FlagNoSelect" value="2">
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_ValueType"    value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idHacchuBunruiSelector_Tenpo_IdTenpoSelect" value="idTenpoSelector">
		</td>
	</tr>
	<tr id="trSearch_GyotaiCommon" class="nodisp trSearch_Tani">
		<td id="thSearch_<% = P_CON_GUIDANCE_GYOTAI_COMMON %>" class="cell_header">
			業態
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idGyotaiSelector_Common" name="selGyotai" class="sel_100per">
			</select>
			<input type="hidden" id="idGyotaiSelector_Common_InitValue"        value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_COMMON), apintSearch_GyotaiCd, 0) %>">
			<input type="hidden" id="idGyotaiSelector_Common_FlagNoSelect"     value="1">
			<input type="hidden" id="idGyotaiSelector_Common_FlagHacchuBunrui" value="1">
			<input type="hidden" id="idGyotaiSelector_Common_ValueType"        value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_COMMON %>" class="cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_GyotaiCommon" name="selHacchuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_GyotaiCommon_InitValue"    value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_COMMON), apintSearch_HacchuBunruiCd, 0) %>">
			<input type="hidden" id="idHacchuBunruiSelector_GyotaiCommon_FlagNoSelect" value="1">
			<input type="hidden" id="idHacchuBunruiSelector_GyotaiCommon_ValueType"    value="<% = G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idHacchuBunruiSelector_GyotaiCommon_IdGyotaiSelect" value="idGyotaiSelector_Common">
			<input type="hidden" id="idHacchuBunruiSelector_GyotaiCommon_FlagKeepSelected" value="1">
		</td>
	</tr>
	<tr id="trSearch_TenpoCommon" class="nodisp trSearch_Tani">
		<td id="thSearch_<% = P_CON_GUIDANCE_TENPO_COMMON %>" class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector_Common" />
			<input type="hidden" class="FlgHacchuBunrui" value="1" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector_Common" name="selTenpo" class="sel_100per">
			</select>
			<input type="hidden" id="idTenpoSelector_Common_InitValue"        value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_TENPO) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_COMMON), apintSearch_TenpoIdx, 0) %>">
			<input type="hidden" id="idTenpoSelector_Common_FlagNoSelect"     value="1">
			<input type="hidden" id="idTenpoSelector_Common_FlagHacchuBunrui" value="1">
			<input type="hidden" id="idTenpoSelector_Common_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_COMMON %>" class="cell_header">
			発注分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idHacchuBunruiSelector_TenpoCommon" name="selHacchuBunrui" class="sel_100per">
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_TenpoCommon_InitValue"    value="<% = cfIIf((apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_TENPO) And (apintSearch_SupportTani = P_CON_SUPPORT_TANI_COMMON), apintSearch_HacchuBunruiCd, 0) %>">
			<input type="hidden" id="idHacchuBunruiSelector_TenpoCommon_FlagNoSelect" value="1">
			<input type="hidden" id="idHacchuBunruiSelector_TenpoCommon_ValueType"    value="<% = G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idHacchuBunruiSelector_TenpoCommon_IdTenpoSelect" value="idTenpoSelector_Common">
			<input type="hidden" id="idHacchuBunruiSelector_TenpoCommon_FlagKeepSelected" value="1">
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>" class="cell_header">
			支援パターン
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoSupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>">
				<input type="radio" name="rdoSupportPattern"
				 id="rdoSupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>"
				 value="<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>"
				 <% = cfCompareToChecked(apintSearch_SupportPattern, P_CON_SUPPORT_PATTERN_NYUSHUKKO) %>
				 />入出庫棚卸実績
			</label>
			<label for="rdoSupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>">
				<input type="radio" name="rdoSupportPattern"
				 id="rdoSupportPattern_<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>"
				 value="<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>"
				 <% = cfCompareToChecked(apintSearch_SupportPattern, P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS) %>
				 />入出庫棚卸実績（理論在庫＞０）
			</label>
			<% If apblnSearch_DisplayRecipe Then %>
			<label for="rdoSupportPattern_<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>">
				<input type="radio" name="rdoSupportPattern"
				 id="rdoSupportPattern_<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>"
				 value="<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>"
				 <% = cfCompareToChecked(apintSearch_SupportPattern, P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI) %>
				 />レシピ登録食材
			</label>
			<% End If %>
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_REGIST_METHOD %>" class="cell_header">
			登録方法
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoRegistMethod_<%=P_CON_REGIST_METHOD_ADD%>">
				<input type="radio" name="rdoRegistMethod"
				 id="rdoRegistMethod_<%=P_CON_REGIST_METHOD_ADD%>"
				 value="<%=P_CON_REGIST_METHOD_ADD%>"
				 checked />追加
			</label>
			<label for="rdoRegistMethod_<%=P_CON_REGIST_METHOD_DELETE%>">
				<input type="radio" name="rdoRegistMethod"
				 id="rdoRegistMethod_<%=P_CON_REGIST_METHOD_DELETE%>"
				 value="<%=P_CON_REGIST_METHOD_DELETE%>"
				 />削除
			</label>
			<label for="rdoRegistMethod_<%=P_CON_REGIST_METHOD_ADD_DEL%>">
				<input type="radio" name="rdoRegistMethod"
				 id="rdoRegistMethod_<%=P_CON_REGIST_METHOD_ADD_DEL%>"
				 value="<%=P_CON_REGIST_METHOD_ADD_DEL%>"
				 />追加＋削除
			</label>
		</td>
	</tr>
	<tr id="trSearch_DeleteJyoken" class="nodisp">
		<td id="thSearch_<% = P_CON_GUIDANCE_DELETE_JYOKEN %>" class="cell_header">
			削除条件
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoDeleteJyoken_<%=P_CON_DELETE_JYOKEN_NONE%>">
				<input type="radio" name="rdoDeleteJyoken"
				 id="rdoDeleteJyoken_<%=P_CON_DELETE_JYOKEN_NONE%>"
				 value="<%=P_CON_DELETE_JYOKEN_NONE%>"
				 checked />指定なし
			</label>
			<label for="rdoDeleteJyoken_<%=P_CON_DELETE_JYOKEN_AFTER%>">
				<input type="radio" name="rdoDeleteJyoken"
				 id="rdoDeleteJyoken_<%=P_CON_DELETE_JYOKEN_AFTER%>"
				 value="<%=P_CON_DELETE_JYOKEN_AFTER%>"
				 />オーダーブック登録から
				 <select name="selDeleteJyokenKikan" id="selDeleteJyokenKikan" class="selNum2">
					<% Call csMakeNumberList(P_CON_DELETE_JYOKEN_KIKAN_MIN, P_CON_DELETE_JYOKEN_KIKAN_MAX, P_CON_DELETE_JYOKEN_KIKAN_DIGIT, apstrSearch_DeleteJyokenKikan, NULL) %>
				 </select>
				 ヶ月以上経過したものを対象とする
			</label>
		</td>
	</tr>
	</table>
	
	<table class="nodisp tblSearch_ForNyushukko" width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			表示条件
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_DISPLAY_COUNT_FOR_NYUSHUKKO %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			表示件数
		</td>
		<td class="cell_field" colspan="3">
			<select id="selDisplayCount_ForNyushukko" name="selDisplayCount" class="selNum2">
			<% For xIdx = 0 To UBound(aparrDisplayCount) %>
				<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(P_CON_MAX_COUNT_DEFAULT, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	
	<table class="nodisp tblSearch_ForNyushukko" width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			登録食材条件
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_TAISHO_KIKAN %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			実績データ対象期間
		</td>
		<td class="cell_field" colspan="3">
			<select id="selTaishoKikanF_Y" name="selTaishoKikanF_Y">
				<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrSearch_TaishoKikanF, 4), NULL) %>
			</select>年
			<select id="selTaishoKikanF_M" name="selTaishoKikanF_M">
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrSearch_TaishoKikanF, 6, 2), NULL) %>
			</select>月
			<select id="selTaishoKikanF_D" name="selTaishoKikanF_D">
				<% Call csMakeNumberList(1, 31, 2, Mid(apstrSearch_TaishoKikanF, 9, 2), NULL) %>
			</select>日
			<img name="imgTaishoKikanF_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			 ～ 
			<select id="selTaishoKikanT_Y" name="selTaishoKikanT_Y">
				<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrSearch_TaishoKikanT, 4), NULL) %>
			</select>年
			<select id="selTaishoKikanT_M" name="selTaishoKikanT_M">
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrSearch_TaishoKikanT, 6, 2), NULL) %>
			</select>月
			<select id="selTaishoKikanT_D" name="selTaishoKikanT_D">
				<% Call csMakeNumberList(1, 31, 2, Mid(apstrSearch_TaishoKikanT, 9, 2), NULL) %>
			</select>日
			<img name="imgTaishoKikanT_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
			の期間に入出庫棚卸実績がある食材
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			登録食材検索
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_BUMON %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			部門
		</td>
		<td class="cell_field" style="padding: 3px;" style="width: <%=CELL_FIELD_WIDTH%>">
			<select id="idBumonSelector" name="selBumon" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idBumonSelector_InitValue"    value="<% = apstrSearch_Bumon %>">
			<input type="hidden" id="idBumonSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idBumonSelector_ValueType"    value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_SHIIRESAKI_FOR_NYUSHUKKO %>" class="cell_header_search ShiiresakiSearchAreaOpenerSecond" style="width: <%=CELL_HEADER_WIDTH%>">
			仕入先
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector_ForNyushukko" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector_ForNyushukko" name="selShiiresaki" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idShiiresakiSelector_ForNyushukko_InitValue"    value="<% = apstrSearch_Shiiresaki %>">
			<input type="hidden" id="idShiiresakiSelector_ForNyushukko_FlagNoSelect" value="1">
			<input type="hidden" id="idShiiresakiSelector_ForNyushukko_ValueType"    value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU %>">
		</td>
	</tr>
	</table>
	
	<table class="nodisp tblSearch_ForRecipe" width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			表示条件
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			明細表示単位
		</td>
		<td class="cell_field" style="width: <%=CELL_FIELD_WIDTH%>">
			<label for="rdoMeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI%>">
				<input type="radio" name="rdoMeisaiDisplayTani"
				 id="rdoMeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI%>"
				 value="<%=P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI%>"
				 <% = cfCompareToChecked(apintSearch_MeisaiDisplayTani, P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI) %>
				 />発注分類
			</label>
			<label for="rdoMeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_MENU%>">
				<input type="radio" name="rdoMeisaiDisplayTani"
				 id="rdoMeisaiDisplayTani_<%=P_CON_MEISAI_DISPLAY_TANI_MENU%>"
				 value="<%=P_CON_MEISAI_DISPLAY_TANI_MENU%>"
				 <% = cfCompareToChecked(apintSearch_MeisaiDisplayTani, P_CON_MEISAI_DISPLAY_TANI_MENU) %>
				 />メニュー
			</label>
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_DISPLAY_COUNT_FOR_RECIPE %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			表示件数
		</td>
		<td class="cell_field">
			<select id="selDisplayCount_ForRecipe" name="selDisplayCount" class="selNum2">
			<% For xIdx = 0 To UBound(aparrDisplayCount) %>
				<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(P_CON_MAX_COUNT_DEFAULT, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	
	<table class="nodisp tblSearch_ForRecipe" width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px;">
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px;" colspan="4">
			登録メニュー条件
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_MENU_GROUP %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニューグループ
		</td>
		<td class="cell_field" style="padding: 3px; width: <%=CELL_FIELD_WIDTH%>">
			<select id="idMenuGroupSelector" name="selMenuGroup" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idMenuGroupSelector_InitValue"    value="<% = apstrSearch_MenuGroup %>">
			<input type="hidden" id="idMenuGroupSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idMenuGroupSelector_ValueType"    value="<% = G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_MENU_BUMON %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニュー部門
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idMenuBumonSelector" name="selMenuBumon" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idMenuBumonSelector_InitValue"        value="<% = apstrSearch_MenuBumon %>">
			<input type="hidden" id="idMenuBumonSelector_FlagNoSelect"     value="1">
			<input type="hidden" id="idMenuBumonSelector_ValueType"        value="<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			<input type="hidden" id="idMenuBumonSelector_GyotaiTenpoKubun" value="<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION %>">
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>" class="cell_header">
			メニュー分類１
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idMenuBunrui1Selector" name="selMenuBunrui1" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idMenuBunrui1Selector_InitValue"    value="<% = apstrSearch_MenuBunrui1 %>">
			<input type="hidden" id="idMenuBunrui1Selector_FlagNoSelect" value="1">
			<input type="hidden" id="idMenuBunrui1Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>" class="cell_header">
			メニュー分類２
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idMenuBunrui2Selector" name="selMenuBunrui2" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idMenuBunrui2Selector_InitValue"    value="<% = apstrSearch_MenuBunrui2 %>">
			<input type="hidden" id="idMenuBunrui2Selector_FlagNoSelect" value="1">
			<input type="hidden" id="idMenuBunrui2Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>
	</table>
	
	<table class="nodisp tblSearch_ForRecipe" width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 0px;">
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_MENU_CODE %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニューコード
		</td>
		<td class="cell_field">
			<div id="idMenuCodeText" class="left" style="width: 140px;">
				<input type="text" id="txtMenuCodeFrom" name="txtMenuCodeFrom" class="txtAlphabet" style="width: 135px;" maxlength="14" value="<% = apstrSearch_MenuCodeFrom %>" />
			</div>
			<div id="idMenuCodeTextArea" class="left nodisp" style="width: 140px;">
				<textarea id="txtMenuCode" name="txtMenuCode" style="width: 135px; height: 75px;"><% = apstrSearch_MenuCode %></textarea>
				<input type="hidden" id="txtMenuCodeTemp" />
			</div>
			<div id="idMenuCodeTextTo" class="left" style="width: 180px;">
				　～　
				<input type="text" id="txtMenuCodeTo" name="txtMenuCodeTo" class="txtAlphabet" style="width: 135px;" maxlength="14" value="<% = apstrSearch_MenuCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="rdoMenuCodeShiteiMethod"
					 id="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=P_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintSearch_MenuCodeMethod, P_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="rdoMenuCodeShiteiMethod"
					 id="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintSearch_MenuCodeMethod, P_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="rdoMenuCodeShiteiMethod"
					 id="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintSearch_MenuCodeMethod, P_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="rdoMenuCodeShiteiMethod"
					 id="rdoMenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=P_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintSearch_MenuCodeMethod, P_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_MENU_NAME %>" class="cell_header">
			メニュー名称
		</td>
		<td class="cell_field">
			＊<input type="text" id="txtMenuName" name="txtMenuName" maxlength="50" style="width: 655px" value="<% = apstrSearch_MenuName %>" />＊
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>" class="cell_header">
			レシピ更新日
		</td>
		<td class="cell_field">
			<div class="left">
				<select id="selRecipeUpdateDate_Y" name="selRecipeUpdateDate_Y">
					<% Call csMakeNumberList((Year(Now)-2), (Year(Now)), 4, Left(apstrSearch_RecipeUpdateDate, 4), "    ") %>
				</select>年
				<select id="selRecipeUpdateDate_M" name="selRecipeUpdateDate_M">
					<% Call csMakeNumberList(1, 12, 2, Mid(apstrSearch_RecipeUpdateDate, 6, 2), "  ") %>
				</select>月
				<select id="selRecipeUpdateDate_D" name="selRecipeUpdateDate_D">
					<% Call csMakeNumberList(1, 31, 2, Mid(apstrSearch_RecipeUpdateDate, 9, 2), "  ") %>
				</select>日
				<img id="imgRecipeUpdateDate_Calender" name="imgRecipeUpdateDate_Calender" src="<%= G_CON_IMG_CALENDER %>"
				 class="point imgCalender img_button" alt="カレンダーを表示します"
				 /><img id="imgRecipeUpdateDate_Calender_Disabled" src="<%= G_CON_IMG_CALENDER_DIS %>" class="img_button img_nodisp" style="vertical-align: middle;" />
				以降にレシピが登録・更新されたメニュー
			</div>
			<input id="btnRecipeUpdateDate_Clear" type="button" class="right" value="指定なし"
			 onclick='$("#selRecipeUpdateDate_Y").val("    ");$("#selRecipeUpdateDate_M").val("  ");$("#selRecipeUpdateDate_D").val("  ");' />
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_MENU_KIKAN %>" class="cell_header">
			利用可能メニュー
		</td>
		<td class="cell_field">
			<div class="left">
				<select id="selMenuKikanF_Y" name="selMenuKikanF_Y">
					<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrSearch_MenuKikanF, 4), "    ") %>
				</select>年
				<select id="selMenuKikanF_M" name="selMenuKikanF_M">
					<% Call csMakeNumberList(1, 12, 2, Mid(apstrSearch_MenuKikanF, 6, 2), "  ") %>
				</select>月
				<select id="selMenuKikanF_D" name="selMenuKikanF_D">
					<% Call csMakeNumberList(1, 31, 2, Mid(apstrSearch_MenuKikanF, 9, 2), "  ") %>
				</select>日
				<img name="imgMenuKikanF_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
				 ～ 
				<select id="selMenuKikanT_Y" name="selMenuKikanT_Y">
					<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrSearch_MenuKikanT, 4), "    ") %>
				</select>年
				<select id="selMenuKikanT_M" name="selMenuKikanT_M">
					<% Call csMakeNumberList(1, 12, 2, Mid(apstrSearch_MenuKikanT, 6, 2), "  ") %>
				</select>月
				<select id="selMenuKikanT_D" name="selMenuKikanT_D">
					<% Call csMakeNumberList(1, 31, 2, Mid(apstrSearch_MenuKikanT, 9, 2), "  ") %>
				</select>日
				<img name="imgMenuKikanT_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" />
				の期間に利用可能なメニュー
			</div>
			<input id="btnMenuKikan_Clear" type="button" class="right" value="指定なし"
			 onclick='$("#selMenuKikanF_Y").val("    ");$("#selMenuKikanF_M").val("  ");$("#selMenuKikanF_D").val("  ");$("#selMenuKikanT_Y").val("    ");$("#selMenuKikanT_M").val("  ");$("#selMenuKikanT_D").val("  ");' />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="2">
			登録食材検索
		</td>
	</tr>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_SHIIRESAKI_FOR_RECIPE %>" class="cell_header_search ShiiresakiSearchAreaOpenerSecond">
			仕入先
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector_ForRecipe" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idShiiresakiSelector_ForRecipe" name="selShiiresaki" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idShiiresakiSelector_ForRecipe_InitValue"    value="<% = apstrSearch_Shiiresaki %>">
			<input type="hidden" id="idShiiresakiSelector_ForRecipe_FlagNoSelect" value="1">
			<input type="hidden" id="idShiiresakiSelector_ForRecipe_ValueType"    value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU %>">
		</td>
	</tr>
	</table>
	
	<table class="" width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 0px;">
	<colgroup>
		<col width="120px">
		<col width="245px">
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td id="thSearch_<% = P_CON_GUIDANCE_DAI_BUNRUI %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			食材大分類
		</td>
		<td class="cell_field" style="padding: 3px;width: <%=CELL_FIELD_WIDTH%>">
			<select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<% = apstrSearch_DaiBunrui %>">
			<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td id="thSearch_<% = P_CON_GUIDANCE_CHU_BUNRUI %>" class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			食材中分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idChuBunruiSelector_InitValue"    value="<% = apstrSearch_ChuBunrui %>">
			<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" />
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="idFrmSearch" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidKensaku_ShoriMode" name="hidShoriMode" value="" />
	<input type="hidden" id="hidKensaku_DisplayPattern" name="hidDisplayPattern" value="" />
</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' オーダーブック作成支援実行履歴画面（レイヤ）
'--------------------------------------------------
%>
<div id="idHistoryLayer" class="PopupWrapper tmfe00Layer" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
			<div class="divTitleBox3">オーダーブック作成支援実行履歴</div>
		</div>
	</div>
	<div id="idHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%'オーダーブック作成支援実行履歴からの画面遷移用フォーム%>
<form name="frmMoveHistoryToHacchuBunruiMeisai" id="frmMoveHistoryToHacchuBunruiMeisai" action="../tmfe00/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI %>" />
	<input type="hidden" name="hidDisplayPattern" value="<% = P_CON_DISPLAY_PATTERN_LINK_HISTORY %>" />
	<input type="hidden" name="hidExecuteSupport" value="<% = P_CON_EXECUTE_SUPPORT_SUCCESSFUL %>" />
	<input type="hidden" name="hidObRegistStatus" value="<% = P_CON_OB_REGIST_STATUS_NONE %>" />
	<input type="hidden" name="hidShoriId" />
	<input type="hidden" class="hidMoveHistory" id="hidMoveHistory_rdoSearch_HacchuBunruiTani" />
	<input type="hidden" class="hidMoveHistory" id="hidMoveHistory_rdoSearch_SupportTani" />
	<input type="hidden" class="hidMoveHistory" id="hidMoveHistory_rdoSupportPattern" />
	<input type="hidden" class="hidMoveHistory" id="hidMoveHistory_rdoRegistMethod" />
</form>
<%'オーダーブック作成支援実行履歴からのCSVダウンロード用フォーム%>
<form name="frmHistoryToDownload" id="frmHistoryToDownload" action="../tmfe00/hacchuBunruiMeisai_csvDownload.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidHacchuBunruiTani" />
	<input type="hidden" name="hidShoriId" />
	<input type="hidden" name="hidDownloadType" />
	<input type="hidden" name="hidLogName"	value="<% = apstrLogName %>" />
</form>
<%
End Sub
%>
