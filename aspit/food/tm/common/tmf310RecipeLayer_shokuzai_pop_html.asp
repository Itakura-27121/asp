<!-- tmf310RecipeLayer_shokuzai_pop_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : tmf310RecipeLayer_shokuzai_pop_html.asp
'*  機能概要    : ポップアップ表示
'*  備考        : ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 22.1.27  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Sub asTMF310LayerCreateSyokuzaiSearchHtml_Default
'************************************************************************
'*  ファイル名  : Sub asTMF310LayerCreateSyokuzaiSearchHtml_Default
'*  機能概要    : 食材検索初期表示画面
'*  備考        : ★★tmf310より移動★★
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

				<tr>
					<td class="common_search_cell_header" style="width:80px;" nowrap>表示件数</td>
					<td class="sub_cell_field" style="width:310px;" nowrap>
					<select id="selTMF310LayerSyokuzaiSearchDispCount" name="selSyokuzaiSearchDispCount" class="selNum2">
					<% For xIdx = 0 To UBound(aparrDisplayCount) %>
						<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(apintHyojiKensu, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
					<% Next %>
					</select>
					件
					</td>
					<td id="th_Shiiresaki" class="cell_header_search ShiiresakiSearchAreaOpenerSecond" style="width:80px;">
						仕入先
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
						<input type="hidden" class="Id_SelectBox" value="idTMF310LayerShiiresakiSelectorSecond" />
						<input type="hidden" class="LayerTop" value="50" />
						<input type="hidden" class="LayerLeft" value="50" />
					</td>
					<td class="cell_field" style="padding: 3px;width:310px;">
						<select id="idTMF310LayerShiiresakiSelectorSecond" name="selShiiresaki" class="sel_100per">
						</select>
						<input type="hidden" id="idTMF310LayerShiiresakiSelectorSecond_InitValue" value="">
						<input type="hidden" id="idTMF310LayerShiiresakiSelectorSecond_FlagNoSelect" value="1">
						<input type="hidden" id="idTMF310LayerShiiresakiSelectorSecond_ValueType" value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
					</td>
				</tr>
				<tr>
					<td class="common_search_cell_header" nowrap>大分類名</td>
					<td class="cell_field" style="padding: 3px;">
						<select id="idTMF310LayerSyokuzaiSearchDaiBunruiSelector" name="selSyokuzaiSearchDaiBunrui" class="sel_100per">
						</select>
						<input type="hidden" id="idTMF310LayerSyokuzaiSearchDaiBunruiSelector_InitValue"    value="">
						<input type="hidden" id="idTMF310LayerSyokuzaiSearchDaiBunruiSelector_FlagNoSelect" value="1">
						<input type="hidden" id="idTMF310LayerSyokuzaiSearchDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>">
					</td>
					<td class="common_search_cell_header" nowrap>中分類名</td>
					<td class="cell_field" style="padding: 3px;">
						<select id="idTMF310LayerSyokuzaiSearchChuBunruiSelector" name="selSyokuzaiSearchChuBunrui" class="sel_100per">
						</select>
						<input type="hidden" id="idTMF310LayerSyokuzaiSearchChuBunruiSelector_InitValue"    value="">
						<input type="hidden" id="idTMF310LayerSyokuzaiSearchChuBunruiSelector_FlagNoSelect" value="1">
						<input type="hidden" id="idTMF310LayerSyokuzaiSearchChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
						<input type="hidden" id="idTMF310LayerSyokuzaiSearchChuBunruiSelector_IdDaiBunrui"  value="idTMF310LayerSyokuzaiSearchDaiBunruiSelector">
					</td>
				</tr>  
				<tr>
					<td class="common_search_cell_header">食材コード</td>
					<td class="cell_field" colspan="3" nowrap>
				    	<div id="idTMF310LayerSyokuzaiSearchCodeTextFrom" class="left" style="width: 130px;">
				    		<input type="text" class="txt_left ClearTarget" id="txtTMF310LayerSyokuzaiSearchCode_From" name="txtSyokuzaiSearchCode_From" value="" style="ime-mode:disabled; width:116px;" maxlength="13">
				    	</div>
						<div id="idTMF310LayerSyokuzaiSearchCodeTextArea" class="left nodisp" style="width: 130px;">
							<textarea id="txtTMF310LayerSyokuzaiSearchCode" name="txtSyokuzaiSearchCode" style="width: 116px; height: 75px;ime-mode:disabled;"></textarea>
							<input type="hidden" id="hidTMF310LayerSyokuzaiSearchCodeMulti" name="hidSyokuzaiSearchCodeMulti" value="">
						</div>
				    	<div id="idTMF310LayerSyokuzaiSearchCodeTextTo" class="left" style="width:160px;">
				    		&nbsp;&nbsp;～&nbsp;&nbsp;&nbsp;&nbsp;
				    		<input type="text" class="txt_left ClearTarget txtDisabled " id="txtTMF310LayerSyokuzaiSearchCode_To" name="txtSyokuzaiSearchCode_To" value="" style="ime-mode:disabled; width:116px;" maxlength="13" disabled>
				    	</div>
				    	<div class="left">
				    		<label for="rdoTMF310LayerSyokuzaiSearchCode_1">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoTMF310LayerSyokuzaiSearchCode_1" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE%>" onclick='asTMF310LayerCodeChange(0,"txtSyokuzaiSearchCode_To")'>
								値指定</label>
							<label for="rdoTMF310LayerSyokuzaiSearchCode_2">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoTMF310LayerSyokuzaiSearchCode_2" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_MULTI%>" onclick='asTMF310LayerCodeChange(1,"txtSyokuzaiSearchCode_To")'>
								複数指定</label>
							<label for="rdoTMF310LayerSyokuzaiSearchCode_3">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoTMF310LayerSyokuzaiSearchCode_3" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_FORWARD%>" onclick='asTMF310LayerCodeChange(0,"txtSyokuzaiSearchCode_To")'>
								前方一致</label>
							<label for="rdoTMF310LayerSyokuzaiSearchCode_4">
								<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiSearchCode" id="rdoTMF310LayerSyokuzaiSearchCode_4" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_RANGE%>" onclick='asTMF310LayerCodeChange(0,"txtSyokuzaiSearchCode_To")'>
								範囲指定</label>
						</div>
					</td> 
				</tr>
				<tr>
				<!-- 食材名称 -->	
					<td class="common_search_cell_header">食材名称</td>
					<td class="cell_field" colspan="3">
				    	＊<input type="text" class="txt_left ClearTarget" id="txtTMF310LayerSyokuzaiSearchName" style="width:300px;" name="txtSyokuzaiSearchName" value maxlength="50">＊
						<label for="rdoTMF310LayerSyokuzaiSearchName_1">
							<input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiSearchName" id="rdoTMF310LayerSyokuzaiSearchName_1" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_AND%>" checked>
							AND</label>
						<label for="rdoTMF310LayerSyokuzaiSearchName_2">
							<input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiSearchName" id="rdoTMF310LayerSyokuzaiSearchName_2" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_OR%>">
							OR</label>
						<label for="rdoTMF310LayerSyokuzaiSearchName_3">
							<input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiSearchName" id="rdoTMF310LayerSyokuzaiSearchName_3" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_NONE%>">
							含まない</label>
					</td>
				</tr>
				<tr>
				<!-- 取扱食材 -->
					<td class="common_search_cell_header">取扱食材</td>
					<td class="cell_field" colspan="3">
						<label for="rdoTMF310LayerSyokuzaiHandling_1"><input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiHandling" id="rdoTMF310LayerSyokuzaiHandling_1" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_HANDLING_ON%>"  checked>取扱中</label>
						<label for="rdoTMF310LayerSyokuzaiHandling_2"><input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiHandling" id="rdoTMF310LayerSyokuzaiHandling_2" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_HANDLING_ALL%>"        >全て</label>
						<label for="rdoTMF310LayerSyokuzaiHandling_3"><input type="radio" class="Search_Condition_rdo_Name" name="rdoSyokuzaiHandling" id="rdoTMF310LayerSyokuzaiHandling_3" value="<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_HANDLING_OFF%>"        >取扱終了</label>
						　（対象日：<%= apStrTaisyoBi%>）
					</td>
				</tr>
			</table>
		<%'ボタン%>
		<div id="search_tempo_divButtonBlock" style="width: 95%; margin-top:10px;">
		
			<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgTMF310LayerSubSearch" alt="検索" class="img_right img_button" onclick="asTMF310LayerMeisaiSyokuzaiSearchInitial(<%=apintPhase%>);" />	
			<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgTMF310LayerSubClear" alt="クリア" class="img_right img_button" onclick="asTMF310LayerSyokuzaiSearchReset();" />
		</div>
	<br>
		</td>
	</tr>
</table>

<div id="TMF310Layer_search_syokuzai_detail"></div>
<%'明細表示用hidden項目 %>
<input type="hidden" id="hidTMF310LayerHyojiKbn" 					value="<%=apintHyojiKbn%>">
<input type="hidden" id="hidTMF310LayerSyokuzaiSearchTaisyobi" 	value="<%=apStrTaisyoBi%>">
<input type="hidden" id="hidTMF310LayerStrSyoriTime" 	value="<%cwStr(apStrSyoriTime)%>">
<input type="hidden" id="hidTMF310LayerSyokuzaiSearchZeiHyojiKbn" 	value="<%=apintZeiHyojiKbn%>">
<input type="hidden" id="hidTMF310LayerSyokuzaiSearchNewReserveDay" 	value="<%=apstrNewReserveDay%>">
<%'ウィンドウ区分%>
<input type="hidden" id="hidTMF310LayerWindowKbn" value="<%=apintWindowKbn%>">


<div id="idTMF310LayerSyokuzaiSearchLayerMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanSyokuzaiSearchLayerMessage" style="text-align:center;"></div>
</div>
<%'TMFK20遷移用ボタン%>
<div id="idTMF310LayerSyokuzaiSearchLayerButtonBlock" style="display:none; text-align:center;">
    <img src="<% = P_CON_TMF310_LAYER_IMG_BTN_OPENTMFK20 %>" id="imgTMF310LayerOpenTmfk20" alt="食材の設定を確認する" class="img_center img_button" onclick="asOpenNewWindowTMFK20();" />	
</div>
</form>
<%'TMFK20遷移用パラメータ%>
<form name="frmOpenTMFK20" action="../../tm_order/tmfk20/default.asp" target="WindowTMFK20" method="post">
    <input type="hidden" name="hidKigyoCd" />
    <input type="hidden" name="hidGyotaiTenpoCd" />
    <input type="hidden" name="hidPopupMotoId" />
    <input type="hidden" name="hidSearchExecuteFlg">

    <input type="hidden" name="hidMenuSiyoFlg" />
    <input type="hidden" name="hidSyokuzaiSearchCdFrom" />
    <input type="hidden" name="hidSyokuzaiSearchCdTo" />
    <input type="hidden" name="hidShiireCd" />
    <input type="hidden" name="hidDaibunruiCd" />
    <input type="hidden" name="hidChubunruiCd" />
    <input type="hidden" name="hidSyokuzaiSearchNm" />

    <input type="hidden" name="strWorkCreateDate" />
    <input type="hidden" name="lngSearchMode" />
                
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>
<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
call asTMF310LayerCreateJavascriptHtml_DefaultSyokuzai
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
end sub
%>