<!-- obPatternDetail_layer_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_ObPatternDetail_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ObPatternDetail_layer() 
'*  機能概要    : ＯＢ登録パターン設定レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    Const CELL_HEADER_WIDTH = "120px"
    Const CELL_FIELD_WIDTH = "250px"
%>
<div id="divObPatternDetailLayer_DisplayJyoken">
	<table>
	<tr>
		<% If apintObPatternDetail_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then %>
		<td style="width: 45px" nowrap><% = apstrObPatternDetail_HacchuBunruiTaniName %> ： </td>
		<td style="width: 190px" nowrap><% = apintObPatternDetail_GyotaiTenpoCd & " " & apstrObPatternDetail_GyotaiTenpoName %></td>
		<% End If %>
		<td style="width: 75px" nowrap>発注分類 ： </td>
		<td style="width: 190px"><% = apintObPatternDetail_HacchuBunruiCd & " " & apstrObPatternDetail_HacchuBunruiName %></td>
		<td style="width: 115px" nowrap>登録支援パターン ： </td>
		<td style="width: 270px"><% = apstrObPatternDetail_SupportPatternName %></td>
	</tr>
	</table>
</div>


<div id="divObPatternDetailLayer_JyokenMain">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<% If apintObPatternDetail_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI Then %>
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			登録メニュー条件
		</td>
	</tr>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニューグループ
		</td>
		<td class="cell_field" style="width: <%=CELL_FIELD_WIDTH%>; padding: 3px;">
			<select id="idPatternDetailLayer_MenuGroupSelector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_MenuGroupSelector_InitValue"    value="<% = apstrObPatternDetail_MenuGroup %>">
			<input type="hidden" id="idPatternDetailLayer_MenuGroupSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_MenuGroupSelector_ValueType"    value="<% = G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
		</td>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニュー部門
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idPatternDetailLayer_MenuBumonSelector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_MenuBumonSelector_InitValue"        value="<% = apstrObPatternDetail_MenuBumon %>">
			<input type="hidden" id="idPatternDetailLayer_MenuBumonSelector_FlagNoSelect"     value="1">
			<input type="hidden" id="idPatternDetailLayer_MenuBumonSelector_ValueType"        value="<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			<input type="hidden" id="idPatternDetailLayer_MenuBumonSelector_GyotaiTenpoKubun" value="<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニュー分類１
		</td>
		<td class="cell_field" style="width: <%=CELL_FIELD_WIDTH%>; padding: 3px;">
			<select id="idPatternDetailLayer_MenuBunrui1Selector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_MenuBunrui1Selector_InitValue"    value="<% = apstrObPatternDetail_MenuBunrui1 %>">
			<input type="hidden" id="idPatternDetailLayer_MenuBunrui1Selector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_MenuBunrui1Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニュー分類２
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idPatternDetailLayer_MenuBunrui2Selector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_MenuBunrui2Selector_InitValue"    value="<% = apstrObPatternDetail_MenuBunrui2 %>">
			<input type="hidden" id="idPatternDetailLayer_MenuBunrui2Selector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_MenuBunrui2Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニューコード
		</td>
		<td class="cell_field" colspan="3">
			<div id="idPatternDetailLayer_MenuCodeText" class="left" style="width: 140px;">
				<input type="text" id="txtPatternDetailLayer_MenuCodeFrom" class="txtAlphabet" style="width: 135px;" maxlength="14" value="<% = apstrObPatternDetail_MenuCodeFrom %>"
				 onchange="asChangePatternDetailLayer_Item();" />
			</div>
			<div id="idPatternDetailLayer_MenuCodeTextArea" class="left nodisp" style="width: 140px;">
				<textarea id="txtPatternDetailLayer_MenuCode" style="width: 135px; height: 75px;" onchange="asChangePatternDetailLayer_Item();"><% = apstrObPatternDetail_MenuCode %></textarea>
			</div>
			<div id="idPatternDetailLayer_MenuCodeTextTo" class="left" style="width: 180px;">
				　～　
				<input type="text" id="txtPatternDetailLayer_MenuCodeTo" class="txtAlphabet" style="width: 135px;" maxlength="14" value="<% = apstrObPatternDetail_MenuCodeTo %>"
				 onchange="asChangePatternDetailLayer_Item();" disabled />
			</div>
			<label for="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>">
				<input type="radio" name="rdoPatternDetailLayer_MenuCodeShiteiMethod"
				 id="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>"
				 value="<%=P_CON_SHITEI_METHOD_VALUE%>"
				 <% = cfCompareToChecked(apintObPatternDetail_MenuCodeShiteiMethod, P_CON_SHITEI_METHOD_VALUE) %>
				 />値指定
			</label>
			<label for="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>">
				<input type="radio" name="rdoPatternDetailLayer_MenuCodeShiteiMethod"
				 id="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
				 value="<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
				 <% = cfCompareToChecked(apintObPatternDetail_MenuCodeShiteiMethod, P_CON_SHITEI_METHOD_MULTIPLE) %>
				 />複数指定
			</label>
			<label for="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
				<input type="radio" name="rdoPatternDetailLayer_MenuCodeShiteiMethod"
				 id="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
				 value="<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
				 <% = cfCompareToChecked(apintObPatternDetail_MenuCodeShiteiMethod, P_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
				 />前方一致
			</label>
			<label for="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>">
				<input type="radio" name="rdoPatternDetailLayer_MenuCodeShiteiMethod"
				 id="rdoPatternDetailLayer_MenuCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>"
				 value="<%=P_CON_SHITEI_METHOD_RANGE%>"
				 <% = cfCompareToChecked(apintObPatternDetail_MenuCodeShiteiMethod, P_CON_SHITEI_METHOD_RANGE) %>
				 />範囲指定
			</label>
		</td>
	</tr>
	</table>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 0px;">
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			メニュー名称
		</td>
		<td class="cell_field">
			＊<input type="text" id="txtPatternDetailLayer_MenuName" maxlength="50" style="width: 640px" value="<% = apstrObPatternDetail_MenuName %>"
			 onchange="asChangePatternDetailLayer_Item();" />＊
		</td>
	</tr>
	<%		If apintObPatternDetail_RegistMethod = P_CON_REGIST_METHOD_ADD Then %>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			レシピ更新日
		</td>
		<td class="cell_field">
			<label for="rdoPatternDetailLayer_RecipeUpdDateShitei_<%=P_CON_RECIPE_UPDDATE_SHITEI_NONE%>">
				<input type="radio" name="rdoPatternDetailLayer_RecipeUpdDateShitei"
				 id="rdoPatternDetailLayer_RecipeUpdDateShitei_<%=P_CON_RECIPE_UPDDATE_SHITEI_NONE%>"
				 value="<%=P_CON_RECIPE_UPDDATE_SHITEI_NONE%>"
				 onclick="asChangePatternDetailLayer_Item();"
				 <% = cfCompareToChecked(apintObPatternDetail_RecipeUpdDateShitei, P_CON_RECIPE_UPDDATE_SHITEI_NONE) %>
				 />指定無し
			</label>
			<br>
			<label for="rdoPatternDetailLayer_RecipeUpdDateShitei_<%=P_CON_RECIPE_UPDDATE_SHITEI_UPDATED%>">
				<input type="radio" name="rdoPatternDetailLayer_RecipeUpdDateShitei"
				 id="rdoPatternDetailLayer_RecipeUpdDateShitei_<%=P_CON_RECIPE_UPDDATE_SHITEI_UPDATED%>"
				 value="<%=P_CON_RECIPE_UPDDATE_SHITEI_UPDATED%>"
				 onclick="asChangePatternDetailLayer_Item();"
				 <% = cfCompareToChecked(apintObPatternDetail_RecipeUpdDateShitei, P_CON_RECIPE_UPDDATE_SHITEI_UPDATED) %>
				 />前回オーダーブック作成支援実行日以降にレシピが登録・更新されたメニュー
			</label>
		</td>
	</tr>
	<%		End If %>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			利用可能メニュー
		</td>
		<td class="cell_field">
			<label for="rdoPatternDetailLayer_AvailableMenu_<%=P_CON_AVAILABLE_MENU_NONE%>">
				<input type="radio" name="rdoPatternDetailLayer_AvailableMenu"
				 id="rdoPatternDetailLayer_AvailableMenu_<%=P_CON_AVAILABLE_MENU_NONE%>"
				 value="<%=P_CON_AVAILABLE_MENU_NONE%>"
				 onclick="asChangePatternDetailLayer_Item();"
				 <% = cfCompareToChecked(apintObPatternDetail_AvailableMenu, P_CON_AVAILABLE_MENU_NONE) %>
				 />指定無し
			</label>
			<br>
			<label for="rdoPatternDetailLayer_AvailableMenu_<%=P_CON_AVAILABLE_MENU_AVAILABLE%>">
				<input type="radio" name="rdoPatternDetailLayer_AvailableMenu"
				 id="rdoPatternDetailLayer_AvailableMenu_<%=P_CON_AVAILABLE_MENU_AVAILABLE%>"
				 value="<%=P_CON_AVAILABLE_MENU_AVAILABLE%>"
				 onclick="asChangePatternDetailLayer_Item();"
				 <% = cfCompareToChecked(apintObPatternDetail_AvailableMenu, P_CON_AVAILABLE_MENU_AVAILABLE) %>
				 />オーダーブック作成支援実行日以降に有効なメニューを対象とする
			</label>
		</td>
	</tr>
	</table>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 0px;">
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			登録メニュー条件
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpenerSecond" style="width: <%=CELL_HEADER_WIDTH%>">
			仕入先
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" class="Id_SelectBox" value="idPatternDetailLayer_ShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="idPatternDetailLayer_ShiiresakiSelector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_ShiiresakiSelector_InitValue"    value="<% = apstrObPatternDetail_Shiiresaki %>">
			<input type="hidden" id="idPatternDetailLayer_ShiiresakiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_ShiiresakiSelector_ValueType"    value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU %>">
		</td>
	</tr>
	<% Else %>
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			登録食材条件
		</td>
	</tr>
	<%		If apintObPatternDetail_RegistMethod <> P_CON_REGIST_METHOD_ADD Then %>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			削除条件
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoPatternDetailLayer_DeleteJyoken_<%=P_CON_DELETE_JYOKEN_NONE%>">
				<input type="radio" name="rdoPatternDetailLayer_DeleteJyoken"
				 id="rdoPatternDetailLayer_DeleteJyoken_<%=P_CON_DELETE_JYOKEN_NONE%>"
				 value="<%=P_CON_DELETE_JYOKEN_NONE%>"
				 <% = cfCompareToChecked(apintObPatternDetail_DeleteJyoken, P_CON_DELETE_JYOKEN_NONE) %>
				 />指定なし
			</label>
			<label for="rdoPatternDetailLayer_DeleteJyoken_<%=P_CON_DELETE_JYOKEN_AFTER%>">
				<input type="radio" name="rdoPatternDetailLayer_DeleteJyoken"
				 id="rdoPatternDetailLayer_DeleteJyoken_<%=P_CON_DELETE_JYOKEN_AFTER%>"
				 value="<%=P_CON_DELETE_JYOKEN_AFTER%>"
				 <% = cfCompareToChecked(apintObPatternDetail_DeleteJyoken, P_CON_DELETE_JYOKEN_AFTER) %>
				 />オーダーブック登録から
				 <select id="selPatternDetailLayer_DeleteJyokenKikan" class="selNum2" onchange="asChangePatternDetailLayer_Item();" disabled>
					<% Call csMakeNumberList(P_CON_DELETE_JYOKEN_KIKAN_MIN, P_CON_DELETE_JYOKEN_KIKAN_MAX, P_CON_DELETE_JYOKEN_KIKAN_DIGIT, apstrObPatternDetail_DeleteJyokenKikan, NULL) %>
				 </select>
				 ヶ月以上経過し、かつ入出庫棚卸実績がない食材
			</label>
		</td>
	</tr>
	<%		End If %>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			実績データ対象期間
		</td>
		<td class="cell_field" colspan="3">
			OB作成支援実行日から過去
			 <select id="selPatternDetailLayer_TaishoKikan" class="selNum2" onchange="asChangePatternDetailLayer_Item();">
				<% Call csMakeNumberList(P_CON_TAISHO_KIKAN_MIN, P_CON_TAISHO_KIKAN_MAX, P_CON_TAISHO_KIKAN_DIGIT, apstrObPatternDetail_TaishoKikan, NULL) %>
			 </select>
			 ヶ月以内に入出庫棚卸実績がある食材
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center sub_cell_header3" style="height:20px" colspan="4">
			登録メニュー条件
		</td>
	</tr>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			部門
		</td>
		<td class="cell_field" style="width: <%=CELL_FIELD_WIDTH%>; padding: 3px;">
			<select id="idPatternDetailLayer_BumonSelector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_BumonSelector_InitValue"    value="<% = apstrObPatternDetail_Bumon %>">
			<input type="hidden" id="idPatternDetailLayer_BumonSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_BumonSelector_ValueType"    value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td class="cell_header_search ShiiresakiSearchAreaOpenerSecond" style="width: <%=CELL_HEADER_WIDTH%>">
			仕入先
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			<input type="hidden" class="Id_SelectBox" value="idPatternDetailLayer_ShiiresakiSelector" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idPatternDetailLayer_ShiiresakiSelector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_ShiiresakiSelector_InitValue"    value="<% = apstrObPatternDetail_Shiiresaki %>">
			<input type="hidden" id="idPatternDetailLayer_ShiiresakiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_ShiiresakiSelector_ValueType"    value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU %>">
		</td>
	</tr>
	<% End If %>
	<tr>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			食材大分類
		</td>
		<td class="cell_field" style="width: <%=CELL_FIELD_WIDTH%>; padding: 3px;">
			<select id="idPatternDetailLayer_DaiBunruiSelector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_DaiBunruiSelector_InitValue"    value="<% = apstrObPatternDetail_DaiBunrui %>">
			<input type="hidden" id="idPatternDetailLayer_DaiBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_DaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
		<td class="cell_header" style="width: <%=CELL_HEADER_WIDTH%>">
			食材中分類
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idPatternDetailLayer_ChuBunruiSelector" class="sel_100per" size="5" onchange="asChangePatternDetailLayer_Item();" multiple>
			</select>
			<input type="hidden" id="idPatternDetailLayer_ChuBunruiSelector_InitValue"    value="<% = apstrObPatternDetail_ChuBunrui %>">
			<input type="hidden" id="idPatternDetailLayer_ChuBunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idPatternDetailLayer_ChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidObMeisaiDetailLayer_HacchuBunruiTani"	value="<% = apstrObPatternDetail_HacchuBunruiTani %>">
	<input type="hidden" id="hidObMeisaiDetailLayer_SupportTani"		value="<% = apintObPatternDetail_SupportTani %>">
	<input type="hidden" id="hidObMeisaiDetailLayer_GyotaiTenpoCd"		value="<% = apintObPatternDetail_GyotaiTenpoCd %>">
	<input type="hidden" id="hidObMeisaiDetailLayer_HacchuBunruiCd"		value="<% = apintObPatternDetail_HacchuBunruiCd %>">
	<input type="hidden" id="hidObMeisaiDetailLayer_SupportPattern"		value="<% = apintObPatternDetail_SupportPattern %>">
	<input type="hidden" id="hidObMeisaiDetailLayer_RegistMethod"		value="<% = apintObPatternDetail_RegistMethod %>">
	<input type="hidden" id="hidObMeisaiDetailLayer_ConfirmMessage"		value="<% = apstrObPatternDetail_UpdateConfirmMessage %>">
	<% If apintObPatternDetail_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI Then %>
	<input type="radio" name="rdoPatternDetailLayer_DeleteJyoken"		value="<%=P_CON_DELETE_JYOKEN_NONE%>" class="nodisp" checked />
	<input type="hidden" id="selPatternDetailLayer_DeleteJyokenKikan"	value="0">
	<input type="hidden" id="selPatternDetailLayer_TaishoKikan"			value="0">
	<input type="hidden" id="idPatternDetailLayer_BumonSelector"		value="0">
	<% Else %>
	<input type="hidden" id="idPatternDetailLayer_MenuGroupSelector"	value="0">
	<input type="hidden" id="idPatternDetailLayer_MenuBumonSelector"	value="0">
	<input type="hidden" id="idPatternDetailLayer_MenuBunrui1Selector"	value="0">
	<input type="hidden" id="idPatternDetailLayer_MenuBunrui2Selector"	value="0">
	<input type="hidden" id="txtPatternDetailLayer_MenuCodeFrom"		value="">
	<input type="hidden" id="txtPatternDetailLayer_MenuCodeTo"			value="">
	<input type="hidden" id="txtPatternDetailLayer_MenuCode"			value="">
	<input type="hidden" id="txtPatternDetailLayer_MenuName"			value="">
	<input type="radio" name="rdoPatternDetailLayer_MenuCodeShiteiMethod"	value="<%=P_CON_SHITEI_METHOD_VALUE%>" class="nodisp" checked />
	<input type="radio" name="rdoPatternDetailLayer_RecipeUpdDateShitei"	value="<%=P_CON_RECIPE_UPDDATE_SHITEI_NONE%>" class="nodisp" checked />
	<input type="radio" name="rdoPatternDetailLayer_AvailableMenu"	 		value="<%=P_CON_AVAILABLE_MENU_NONE%>" class="nodisp" checked />
	<%		If apintObPatternDetail_RegistMethod = P_CON_REGIST_METHOD_ADD Then %>
	<input type="radio" name="rdoPatternDetailLayer_DeleteJyoken"			value="<%=P_CON_DELETE_JYOKEN_NONE%>" class="nodisp" checked />
	<input type="hidden" id="selPatternDetailLayer_DeleteJyokenKikan"	value="0">
	<%		End If %>
	<% End If %>
</div>

<div style="height:auto; padding: 5px; width:820px">
	<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" class="img_right img_button" alt="更新"
	 onclick="asUpdateObPatternDetailLayer(<% = apintObPatternDetail_Idx %>, <% = apstrObPatternDetail_PatternId %>)" />
</div>
<%
	If apintObPatternDetail_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI Then
		'メニューグループセレクトボックスを利用
		Call csIncludeMenuGroupSelectHeader_Param("idPatternDetailLayer_MenuGroupSelector", apblnConst_DebugMode)
		'メニュー部門セレクトボックスを利用
		Call csIncludeMenuBumonSelectHeader_Param("idPatternDetailLayer_MenuBumonSelector", apblnConst_DebugMode)
		'メニュー分類セレクトボックスを利用
		Call csIncludeMenuBunrui1SelectHeader_Param("idPatternDetailLayer_MenuBunrui1Selector", apblnConst_DebugMode)
		Call csIncludeMenuBunrui2SelectHeader_Param("idPatternDetailLayer_MenuBunrui2Selector", apblnConst_DebugMode)
	Else
		'部門セレクトボックスを利用
		Call csIncludeBumonSelectHeader_Param("idPatternDetailLayer_BumonSelector", apblnConst_DebugMode)
	End If
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idPatternDetailLayer_ShiiresakiSelector", apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idPatternDetailLayer_DaiBunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idPatternDetailLayer_ChuBunruiSelector", apblnConst_DebugMode)
End Sub
%>
