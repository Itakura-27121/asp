<!-- syokuzai_pop_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : syokuzai_pop_html.asp
'*  機能概要    : ポップアップ表示
'*  備考        : ★★★「Rev 17.1.11」よりメニューレシピ設定レイヤでは『tmf310RecipeLayer_shokuzai_pop_html.asp』を使用しています★★★
'*              : ★★★レシピ設定レイヤ以外での食材検索ではこのファイルが使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Sub asCreateSyokuzaiSearchHtml_Default
'************************************************************************
'*  ファイル名  : Sub asCreateSyokuzaiSearchHtml_Default
'*  機能概要    : 食材検索初期表示画面
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xIdx
%>
<form name="frmSyokuzaiSearch">
<table>
	<tr>
		<td>
			<table width="780px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
				<tr>
					<td class="common_search_cell_header common_search_cell_title">検　索　条　件</td>
				</tr>
			</table>
			<table width="780px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
			<colgroup>
				<col width="80px" />
				<col width="310px" />
				<col width="80px" />
				<col />
			</colgroup>

				<tr>
					<td class="common_search_cell_header" nowrap>表示件数</td>
					<td class="sub_cell_field" nowrap>
					<select id="selSyokuzaiSearchDispCount" name="selSyokuzaiSearchDispCount" class="selNum2">
					<% For xIdx = 0 To UBound(aparrDisplayCount) %>
						<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(apintHyojiKensu, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
					<% Next %>
					</select>
					件
					</td>
					<td id="th_Shiiresaki" class="cell_header_search ShiiresakiSearchAreaOpenerSecond">
						仕入先
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
						<input type="hidden" class="Id_SelectBox" value="idShiiresakiSelectorSecond" />
						<input type="hidden" class="LayerTop" value="50" />
						<input type="hidden" class="LayerLeft" value="50" />
					</td>
					<td class="cell_field" style="padding: 3px;">
						<select id="idShiiresakiSelectorSecond" name="selShiiresaki" class="sel_100per">
						</select>
						<input type="hidden" id="idShiiresakiSelectorSecond_InitValue" value="">
						<input type="hidden" id="idShiiresakiSelectorSecond_FlagNoSelect" value="1">
						<input type="hidden" id="idShiiresakiSelectorSecond_ValueType" value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
					</td>
				</tr>
				<tr>
					<td class="common_search_cell_header" nowrap>大分類名</td>
					<td class="cell_field" style="padding: 3px;">
						<select id="idSyokuzaiSearchDaiBunruiSelector" name="selSyokuzaiSearchDaiBunrui" class="sel_100per">
						</select>
						<input type="hidden" id="idSyokuzaiSearchDaiBunruiSelector_InitValue"    value="">
						<input type="hidden" id="idSyokuzaiSearchDaiBunruiSelector_FlagNoSelect" value="1">
						<input type="hidden" id="idSyokuzaiSearchDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>">
					</td>
					<td class="common_search_cell_header" nowrap>中分類名</td>
					<td class="cell_field" style="padding: 3px;">
						<select id="idSyokuzaiSearchChuBunruiSelector" name="selSyokuzaiSearchChuBunrui" class="sel_100per">
						</select>
						<input type="hidden" id="idSyokuzaiSearchChuBunruiSelector_InitValue"    value="">
						<input type="hidden" id="idSyokuzaiSearchChuBunruiSelector_FlagNoSelect" value="1">
						<input type="hidden" id="idSyokuzaiSearchChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
						<input type="hidden" id="idSyokuzaiSearchChuBunruiSelector_IdDaiBunrui"  value="idSyokuzaiSearchDaiBunruiSelector">
					</td>
				</tr>  
				<tr>
					<td class="common_search_cell_header">食材コード</td>
					<td class="cell_field" colspan="3" nowrap>
				    	<div id="idSyokuzaiSearchCodeTextFrom" class="left" style="width: 130px;">
				    		<input type="text" class="txtNum13 txt_left ClearTarget" id="txtSyokuzaiSearchCode_From" name="txtSyokuzaiSearchCode_From" value="" style="ime-mode:disabled;" maxlength="13">
				    	</div>
						<div id="idSyokuzaiSearchCodeTextArea" class="left nodisp" style="width: 130px;">
							<textarea id="txtSyokuzaiSearchCode" name="txtSyokuzaiSearchCode" style="width: 125px; height: 75px;ime-mode:disabled;"></textarea>
							<input type="hidden" id="hidSyokuzaiSearchCodeMulti" name="hidSyokuzaiSearchCodeMulti" value="">
						</div>
				    	<div id="idSyokuzaiSearchCodeTextTo" class="left" style="width:170px;">
				    		　～　
				    		<input type="text" class="txtNum13 txt_left ClearTarget txtDisabled " id="txtSyokuzaiSearchCode_To" name="txtSyokuzaiSearchCode_To" value="" style="ime-mode:disabled;" maxlength="13" disabled>
				    	</div>
				    	<div class="left">
				    		<label for="rdoSyokuzaiSearchCode_1">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoSyokuzaiSearchCode_1" value="<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>" onclick='asCodeChange(0,"txtSyokuzaiSearchCode_To")'>
								値指定</label>
							<label for="rdoSyokuzaiSearchCode_2">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoSyokuzaiSearchCode_2" value="<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>" onclick='asCodeChange(1,"txtSyokuzaiSearchCode_To")'>
								複数指定</label>
							<label for="rdoSyokuzaiSearchCode_3">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoSyokuzaiSearchCode_3" value="<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>" onclick='asCodeChange(0,"txtSyokuzaiSearchCode_To")'>
								前方一致</label>
							<label for="rdoSyokuzaiSearchCode_4">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoSyokuzaiSearchCode_4" value="<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>" onclick='asCodeChange(0,"txtSyokuzaiSearchCode_To")'>
								範囲指定</label>
						</div>
					</td> 
				</tr>
				<tr>
				<!-- 食材名称 -->	
					<td class="common_search_cell_header">食材名称</td>
					<td class="cell_field" colspan="3">
				    	＊<input type="text" class="txt_left ClearTarget" id="txtSyokuzaiSearchName" style="width:300px;" name="txtSyokuzaiSearchName" value maxlength="50">＊
						<label for="rdoSyokuzaiSearchName_1">
							<input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiSearchName" id="rdoSyokuzaiSearchName_1" value="<%=P_CON_SEARCH_KUBUN_TEXT_AND%>" checked>
							AND</label>
						<label for="rdoSyokuzaiSearchName_2">
							<input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiSearchName" id="rdoSyokuzaiSearchName_2" value="<%=P_CON_SEARCH_KUBUN_TEXT_OR%>">
							OR</label>
						<label for="rdoSyokuzaiSearchName_3">
							<input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiSearchName" id="rdoSyokuzaiSearchName_3" value="<%=P_CON_SEARCH_KUBUN_TEXT_NONE%>">
							含まない</label>
					</td>
				</tr>
				<tr>
				<!-- 取扱食材 -->
					<td class="common_search_cell_header">取扱食材</td>
					<td class="cell_field" colspan="3">
						<label for="rdoSyokuzaiHandling_1"><input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiHandling" id="rdoSyokuzaiHandling_1" value="<%=P_CON_SEARCH_KUBUN_HANDLING_ON%>"  checked>取扱中</label>
						<label for="rdoSyokuzaiHandling_2"><input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiHandling" id="rdoSyokuzaiHandling_2" value="<%=P_CON_SEARCH_KUBUN_HANDLING_ALL%>"        >全て</label>
						<label for="rdoSyokuzaiHandling_3"><input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiHandling" id="rdoSyokuzaiHandling_3" value="<%=P_CON_SEARCH_KUBUN_HANDLING_OFF%>"        >取扱終了</label>
						　（対象日：<%= apStrTaisyoBi%>）
					</td>
				</tr>
			</table>
		<%'ボタン%>
		<div id="search_tempo_divButtonBlock" style="width: 95%; margin-top:10px;">
			<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button" onclick="asMeisaiSyokuzaiSearchInitial(<%=apintPhase%>);" />	
			<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button" onclick="asSyokuzaiSearchReset();" />
		</div>
	<br>
		</td>
	</tr>
</table>

<div id="search_syokuzai_detail"></div>
<%'明細表示用hidden項目 %>
<input type="hidden" id="hidHyojiKbn" 					value="<%=apintHyojiKbn%>">
<input type="hidden" id="hidSyokuzaiSearchTaisyobi" 	value="<%=apStrTaisyoBi%>">
<%'ウィンドウ区分%>
<input type="hidden" id="hidWindowKbn" value="<%=apintWindowKbn%>">
<%'税表示区分%>
<input type="hidden" id="hidZeiHyojiKbn" value="<%=apintZeiHyojiKbn%>">

<div id="idSyokuzaiSearchLayerMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage divMessage" id="spanSyokuzaiSearchLayerMessage" style="text-align:center;"></div>
</div>

</form>
<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_DefaultSyokuzai
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
end sub
%>