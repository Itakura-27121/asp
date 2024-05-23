<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_MenuMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MenuMeisai() 
'*  機能概要    : メニューレシピ明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim xIdx
	Dim xTblHeight
	Dim xColHeight
	Dim xMultipleSize
	Dim xDivHeight
	
		xTblHeight = "112px"
		xColHeight = "84px"
		xMultipleSize = 4
		xDivHeight = "240px"
	
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:1000px">
<form action="default.asp" method="POST" name="frmKensaku" onsubmit="return false" target="_self">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="15%">
			<col width="35%">
			<col width="15%">
			<col width="35%">
		</colgroup>
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_MEISAITANI %>" class="common_search_cell_header classMenuRecipeGuidance2" id="idTdHeaderMeisaiTani">
				明細表示単位
			</td>
			<td class="cell_field">
				<label for="rdoMeisaiTani_1">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoMeisaiTani" id="rdoMeisaiTani_1" value="<%=P_CON_MENUTANI_GYOTAITENPO%>">
					業態/店舗</label>
				<label for="rdoMeisaiTani_2">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoMeisaiTani" id="rdoMeisaiTani_2" value="<%=P_CON_MENUTANI_GYOTAI%>">
					業態メニュー</label>
				<label for="rdoMeisaiTani_3">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoMeisaiTani" id="rdoMeisaiTani_3" value="<%=P_CON_MENUTANI_TENPO%>">
					店舗メニュー</label>
			</td>
		    <td class="common_search_cell_header">
		      表示件数
		    </td>
		    <td class="cell_field tbl_border">
		    <select id="selKensu" name="selKensu" class="selNum3">
			<% For xIdx = 0 To UBound(aparrDisplayCount) %>
				<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(apintHyojiKensu, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
			<% Next %>
		    </select>&nbsp;件
		    </td>
		</tr>

		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_GYOTAI %>" class='common_search_cell_header classMenuRecipeGuidance3' height="<%=xColHeight%>">業態名</td>
			<td class='cell_field' height="<%=xColHeight%>">
				<select name='selGyotaiList' id='idGyotaiSelector' class='sel_100per' multiple size='<%=xMultipleSize%>'>
        			<%If apstrSeniSyokuzaiCode <> "" Then%>
                        <option class="opt_idGyotaiSelector" id="idOption0_idGyotaiSelector" value="0" selected="selected">選択無し</option>
					<%End If%>
				</select>
			    <input type="hidden" id="idSelect_Gyotai_InitValue" name="Select_Gyotai_InitValue" value="<%'=apstrGyotaiInit%>">
			</td>
			<td id="thSearch_<% = P_CON_GUIDANCE_TENPO %>" class="cell_header_search TenpoSearchAreaOpener classMenuRecipeGuidance4" height="<%=xColHeight%>">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			</td>
			<td class="cell_field" height="<%=xColHeight%>">
				<select class="sel_100per" id="idTenpoSelector" name="selTenpoList" multiple size='<%=xMultipleSize%>'>
            		<%If apstrSeniSyokuzaiCode <> "" Then%>
                        <option class="opt_idTenpoSelector" id="idOption0_idTenpoSelector" value="0" selected="selected">選択無し</option>
					<%End If%>
				</select>
				<input type="hidden" id="idTenpoSelector_InitValue"        value="">
				<input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="1">
				<input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			</td>
		</tr>
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_ZEIHYOJI %>" class='common_search_cell_header classMenuRecipeGuidance3' height="<%=xColHeight%>">税表示区分</td>
			<td class='cell_field' colspan="3" nowrap>
				<label for="rdoZeiHyojiKbn_1">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoZeiHyojiKbn" id="rdoZeiHyojiKbn_1" value="<%=P_CON_ZEIKOMI%>">
					税込</label>
				<label for="rdoZeiHyojiKbn_2">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoZeiHyojiKbn" id="rdoZeiHyojiKbn_2" value="<%=P_CON_ZEINUKI%>">
					税抜</label>
			</td>
		</tr>
	</table>

	<br>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="15%">
			<col width="35%">
			<col width="15%">
			<col width="35%">
		</colgroup>
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %>"  class='search_cell_group_header' colspan="4">メニュー抽出条件
			</td>
		</tr>
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_MENUGROUP %>" class='common_search_cell_header classMenuRecipeGuidance6' height="<%=xColHeight%>">メニューグループ</td>
			<td class='cell_field' height="<%=xColHeight%>">
				<select id="idMenuGroupSelector" name="selMenuGroup" class="sel_100per" size="5" multiple>
				    <%If apstrSeniSyokuzaiCode <> "" Then%>
                        <option class="opt_idMenuGroupSelector" id="idOption0_idMenuGroupSelector" value="0" selected="selected">選択無し</option>
					<%End If%>
				</select>
				<input type="hidden" id="idMenuGroupSelector_InitValue"    value="">
				<input type="hidden" id="idMenuGroupSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idMenuGroupSelector_ValueType"    value="<% = G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			</td>
			<td id="thSearch_<% = P_CON_GUIDANCE_MENUBUMON %>" class="common_search_cell_header classMenuRecipeGuidance7" height="<%=xColHeight%>">メニュー部門
			</td>
			<td class="cell_field" height="<%=xColHeight%>">
			<select id="idMenuBumonSelector" name="selMenuBumon" class="sel_100per" size="5" multiple>
			    <%If apstrSeniSyokuzaiCode <> "" Then%>
                    <option class="opt_idMenuGroupSelector" id="Option1" value="0" selected="selected">選択無し</option>
				<%End If%>
			</select>
			<input type="hidden" id="idMenuBumonSelector_InitValue"        value="">
			<input type="hidden" id="idMenuBumonSelector_FlagNoSelect"     value="1">
			<input type="hidden" id="idMenuBumonSelector_ValueType"        value="<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			<input type="hidden" id="idMenuBumonSelector_GyotaiTenpoKubun" value="<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION %>">
			</td>
		</tr>
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_MENUBUNRUI1 %>" class='common_search_cell_header classMenuRecipeGuidance8' height="<%=xColHeight%>">メニュー分類１</td>
			<td class='cell_field' height="<%=xColHeight%>">
				<select id="idMenuBunrui1Selector" name="selMenuBunrui1" class="sel_100per" size="5" multiple>
				    <%If apstrSeniSyokuzaiCode <> "" Then%>
                        <option class="opt_idMenuBunrui1Selector" id="idOption0_idMenuBunrui1Selector" value="0" selected="selected">選択無し</option>
				    <%End If%>			    
				</select>
				<input type="hidden" id="idMenuBunrui1Selector_InitValue"    value="">
				<input type="hidden" id="idMenuBunrui1Selector_FlagNoSelect" value="1">
				<input type="hidden" id="idMenuBunrui1Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			</td>
			<td id="thSearch_<% = P_CON_GUIDANCE_MENUBUNRUI2 %>" class="common_search_cell_header classMenuRecipeGuidance8" height="<%=xColHeight%>">メニュー分類２
			</td>
			<td class="cell_field" height="<%=xColHeight%>">
				<select id="idMenuBunrui2Selector" name="selMenuBunrui2" class="sel_100per" size="5" multiple>
				    <%If apstrSeniSyokuzaiCode <> "" Then%>
				        <option class="opt_idMenuBunrui2Selector" id="idOption0_idMenuBunrui2Selector" value="0" selected="selected">選択無し</option>
				    <%End If%>			    
				</select>
				<input type="hidden" id="idMenuBunrui2Selector_InitValue"    value="">
				<input type="hidden" id="idMenuBunrui2Selector_FlagNoSelect" value="1">
				<input type="hidden" id="idMenuBunrui2Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			</td>
		</tr>
		<!-- ﾒﾆｭｰｺｰﾄﾞ -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_MENUCODE %>" class="common_search_cell_header classMenuRecipeGuidance9">メニューコード</td>
			<td class="cell_field" colspan="3" nowrap>
		    	<div id="idMenuCodeTextFrom" class="left" style="width: 130px;">
		    		<input type="text" class="txt_left ClearTarget" id="txtMenuCodeFrom" name="txtMenuCodeFrom" value="" style="width: 125px; ime-mode:disabled;" maxlength="14">
		    	</div>
				<div id="idMenuCodeTextArea" class="left nodisp" style="width: 130px;">
					<textarea id="txtMenuCodeTextArea" name="txtMenuCodeTextArea" style="width: 125px; height: 75px;ime-mode:disabled;"></textarea>
					<input type="hidden" id="hidMenuCodeMulti" name="hidMenuCodeMulti" value="" >
				</div>
		    	<div id="idMenuCodeTextTo" class="left" style="width: 170px;">
		    		　～　
		    		<input type="text" class="txt_left ClearTarget txtDisabled " id="txtMenuCodeTo" name="txtMenuCodeTo" value="" style="width: 125px; ime-mode:disabled;" maxlength="14" disabled>
				</div>
				<div class="left">
					<label for="rdoMenuCode1">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode1" value="<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>" onclick='asCodeChange(0,"txtMenuCode_To")'>
						値指定</label>
					<label for="rdoMenuCode2">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode2" value="<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>" onclick='asCodeChange(0,"txtMenuCode_To")'>
						複数指定</label>
					<label for="rdoMenuCode3">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode3" value="<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>" onclick='asCodeChange(0,"txtMenuCode_To")'>
						前方一致</label>
					<label for="rdoMenuCode4">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode4" value="<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>" onclick='asCodeChange(1,"txtMenuCode_To")'>
						範囲指定</label>
				</div>
			</td>
		</tr>	    
		<!-- ﾒﾆｭｰ名称 -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_MENUMEISYO %>" class="common_search_cell_header classMenuRecipeGuidance10">メニュー名称</td>
			<td class="cell_field">
		    	＊<input type="text" class="txt_left ClearTarget" id="txtMenuName" style="width:300px;" name="txtMenuName" value="" maxlength="50">＊
			</td>
		<!-- 対象日 -->
			<td id="thSearch_<% = P_CON_GUIDANCE_TAISYOBI %>" class="common_search_cell_header classMenuRecipeGuidance11">対象日</td>
			<td class="cell_field">
				    <select size="1" name="Taisyo_Year" id="idTaisyoYear" class="selNum4" onchange="afGetYoubi();">
				        <%For xIdx = Cint(Left(apstrKiten,4)) - URIAGE_YEARRANGE_INPUT To (Cint(Left(apstrDateGetsudoTo,4)) +1)%>
					        <%If xIdx = Cint(Left(apstrSysDate,4)) Then%>
						        <option value='<% = xIdx %>' selected><%=xIdx%></option>
					        <%Else%>
						        <option value='<% = xIdx %>'><%=xIdx%></option>
					        <%End If%>
				        <%Next%>	
				    </select>
				&nbsp;年&nbsp;

				<select name="Taisyo_Month" id="idTaisyoMonth" size="1" class="selNum2" onchange="afGetYoubi();">
				    <%For xIdx = 1 To 12%>
					    <%If xIdx = Cint(Mid(apstrSysDate,6,2)) Then%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
					    <%Else%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
					    <%End If%>
				    <%Next%>		
				</select>&nbsp;月&nbsp;

				<select name="Taisyo_Day" id="idTaisyoDay" size="1" class="selNum2" onchange="afGetYoubi();">
				    <%For xIdx = 1 To 31%>
					    <%If xIdx = Cint(Right(apstrSysDate,2)) Then%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
					    <%Else%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
					    <%End If%>
				    <%Next%>
				</select>&nbsp;日&nbsp;
				<font id='Youbi'></font>&nbsp;&nbsp;
				<img id="idCalender" name="Calender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idTaisyoYear','idTaisyoMonth','idTaisyoDay','対象日','',afGetYoubi,'<%= Cint(Left(apstrKiten,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apstrDateGetsudoTo,4)) +1 %>',400,360);">
			</td>
		</tr>	
	
	</table>

	<br>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="15%">
			<col width="*">
		</colgroup>
		<tr>
			<td class='search_cell_group_header classMenuRecipeGuidance12' colspan="2">レシピ食材情報
			</td>
		</tr>
		<!-- 食材指定 -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_SYOKUZAISITEI %>" class="common_search_cell_header classMenuRecipeGuidance13">
				食材指定
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="idSyokuzaiShitei" name="SyokuzaiShitei"
						class="img_button" width="18px" height="18px">
			</td>
			<td class="cell_field">
				<table>
					<tr>
						<td>
							<span id="spanSyokuzaiShitei">&nbsp;</span>
						</td>
						<td style="align:right;">
							<input type="button" value="クリア" id="idSyokuzaiShiteiClear" name="idSyokuzaiShiteiClear" class="img_button">
						</td>
					</tr>
				</table>
			</td>
		</tr>	    
		<!-- 食材ｺｰﾄﾞ -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_SYOKUZAICODE %>" class="common_search_cell_header classMenuRecipeGuidance14">食材コード</td>
			<td class="cell_field" nowrap>
		    	<div id="idSyokuzaiCodeTextFrom" class="left" style="width: 130px;">
		    		<input type="text" class="txt_left ClearTarget" id="txtSyokuzaiCode_From" name="txtSyokuzaiCode_From" value="" style="width: 125px; ime-mode:disabled;" maxlength="13">
		    	</div>
		    	<div id="idSyokuzaiCodeTextArea" class="left nodisp" style="width: 130px;">
		    		<textarea id="txtSyokuzaiCode" name="txtSyokuzaiCode" style="width: 125px; height: 75px;ime-mode:disabled;" ></textarea>
					<input type="hidden" id="hidSyokuzaiCodeMulti" name="hidSyokuzaiCodeMulti" value="">
					<input type="hidden" id="hidSeniSyokuzaiCodeMulti" name="hidSeniSyokuzaiCodeMulti" value="<% = apstrSeniSyokuzaiCode %>">
	    	    </div>
		    	<div id="idSyokuzaiCodeTextTo" class="left" style="width: 170px;">
		    		　～　
		    		<input type="text" class="txt_left ClearTarget txtDisabled " id="txtSyokuzaiCode_To" name="txtSyokuzaiCode_To" value="" style="width: 125px; ime-mode:disabled;" maxlength="13" disabled>
		    	</div>
		    	<div class="left">
		    		<label for="rdoSyokuzaiCode_1">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_1" value="<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>" onclick='asCodeChange(0,"txtSyokuzaiCode_To")'>
						値指定</label>
					<label for="rdoSyokuzaiCode_2">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_2" value="<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>" onclick='asCodeChange(1,"txtSyokuzaiCode_To")'>
						複数指定</label>
					<label for="rdoSyokuzaiCode_3">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_3" value="<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>" onclick='asCodeChange(0,"txtSyokuzaiCode_To")'>
						前方一致</label>
					<label for="rdoSyokuzaiCode_4">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_4" value="<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>" onclick='asCodeChange(0,"txtSyokuzaiCode_To")'>
						範囲指定</label>
				</div>
			</td>
		</tr>	    
		<!-- 食材名称 -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>" class="common_search_cell_header classMenuRecipeGuidance15">食材名称</td>
			<td class="cell_field">
		    	＊<input type="text" class="txt_left ClearTarget" id="txtSyokuzaiName" style="width:300px;" name="txtSyokuzaiName" value="" maxlength="50">＊
			</td>
		</tr>	
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgSearchReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" />
	
	<input type="hidden" id="hidPhase" name="hidPhase" value="<%= apintPhase%>">
	<input type="hidden" id="hidSyokuzaiShiteiCd" name="hidSyokuzaiShiteiCd" value="">
	<input type="hidden" id="hidKitenbi" name="hidKitenbi" value="<%= apstrKiten%>">
	<input type="hidden" id="hidGetsudoTo" name="hidGetsudoTo" value="<%= apstrDateGetsudoTo%>">
	
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
<%' カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="divKensakuMeisai">
	
	

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	
	
</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

	
<%
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
End Sub
%>

<%
Sub asCreateHtml_HanseihinMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HanseihinMeisai() 
'*  機能概要    : 半製品レシピ明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim xIdx
	Dim xTblHeight
	Dim xColHeight
	Dim xMultipleSize
	Dim xDivHeight
	
		xTblHeight = "112px"
		xColHeight = "84px"
		xMultipleSize = 4
		xDivHeight = "240px"
	
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:1000px">
<form action="default.asp" method="POST" name="frmKensaku" onsubmit="return false" target="_self">
	
	<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then%>
		<div id="divHanseihinRecipeTani" >
			<table width="100%" class="tbl_radius tbl_shadow tbl_border">
				<colgroup>
					<col width="15%">
					<col width="35%">
					<col width="15%">
					<col width="35%">
				</colgroup>
				<tr>
				    <td class="common_search_cell_header">
				      表示件数
				    </td>
				    <td class="cell_field tbl_border">
						<select id="selKensu" class="selNum2">
						<% For xIdx = 0 To UBound(aparrDisplayCount) %>
							<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(apintHyojiKensu, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
						<% Next %>
						</select>件
				    </td>
					<td id="thSearch_<% = P_CON_GUIDANCE_ZEIHYOJI %>" class='common_search_cell_header classMenuRecipeGuidance3' height="<%=xColHeight%>">税表示区分</td>
					<td class='cell_field'>
						<label for="rdoZeiHyojiKbn_1">
							<input type="radio" class="Search_Condition_rdo_Code" name="rdoZeiHyojiKbnHanseihin" id="rdoZeiHyojiKbn_1" value="<%=P_CON_ZEIKOMI%>">
							税込</label>
						<label for="rdoZeiHyojiKbn_2">
							<input type="radio" class="Search_Condition_rdo_Code" name="rdoZeiHyojiKbnHanseihin" id="rdoZeiHyojiKbn_2" value="<%=P_CON_ZEINUKI%>">
							税抜</label>
					</td>
				</tr>
				<tr>
					<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %>" class="common_search_cell_header" id="idTdHeaderMeisaiTani">
						レシピ設定単位
					</td>
					<td class="cell_field">
						<label for="rdoRecipeTani_1">
							<input type="radio" class="Search_Condition_rdo_Code" name="rdoRecipeTani" id="rdoRecipeTani_1" value="<%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO%>">
							企業</label>
						<label for="rdoRecipeTani_2">
							<input type="radio" class="Search_Condition_rdo_Code" name="rdoRecipeTani" id="rdoRecipeTani_2" value="<%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO%>">
							店舗</label>
					</td>
					<input type="hidden" id="hidRecipeTani" value="<%=cint(apintHanseihinKanriKbn)%>">
					<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %>" class="cell_header_search TenpoSearchAreaOpener" height="<%=xColHeight%>">店舗名
						<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
						<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
					</td>
					<td class="cell_field" height="<%=xColHeight%>">
						<select class="sel_100per" id="idTenpoSelector" name="selTenpoList"></select>
						<input type="hidden" id="idTenpoSelector_InitValue"        value="">
						<input type="hidden" id="idTenpoSelector_FlagNoSelect"     value="0">
						<input type="hidden" id="idTenpoSelector_ValueType"        value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
					</td>
				</tr>
			</table>
			<br>
		</div>
	<%end if%>

	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="15%">
			<col width="35%">
			<col width="15%">
			<col width="35%">
		</colgroup>
		<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then%>
			<tr>
			    <td class="common_search_cell_header">
			      表示件数
			    </td>
			    <td class="cell_field tbl_border">
					<select id="selKensu" class="selNum2">
					<% For xIdx = 0 To UBound(aparrDisplayCount) %>
						<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(apintHyojiKensu, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
					<% Next %>
					</select>件
			    </td>
				<td id="thSearch_<% = P_CON_GUIDANCE_ZEIHYOJI %>" class='common_search_cell_header classMenuRecipeGuidance3' height="<%=xColHeight%>">税表示区分</td>
				<td class='cell_field'>
					<label for="rdoZeiHyojiKbn_1">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoZeiHyojiKbnHanseihin" id="rdoZeiHyojiKbn_1" value="<%=P_CON_ZEIKOMI%>">
						税込</label>
					<label for="rdoZeiHyojiKbn_2">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoZeiHyojiKbnHanseihin" id="rdoZeiHyojiKbn_2" value="<%=P_CON_ZEINUKI%>">
						税抜</label>
				</td>
			</tr>
		<%end if%>
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %>" class='search_cell_group_header' colspan="4">半製品抽出条件
			</td>
		</tr>
		<!-- 半製品ｺｰﾄﾞ -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_CODE %>" class="common_search_cell_header">コード</td>
			<td class="cell_field" colspan="3" nowrap>
		    	<div id="idMenuCodeTextFrom" class="left" style="width: 130px;">
		    		<input type="text" class="txtNum13 txt_left ClearTarget" id="txtMenuCodeFrom" name="txtMenuCodeFrom" value="" style="ime-mode:disabled;" maxlength="13">
		    	</div>
				<div id="idMenuCodeTextArea" class="left nodisp" style="width: 130px;">
					<textarea id="txtMenuCodeTextArea" name="txtMenuCodeTextArea" style="width: 125px; height: 75px;ime-mode:disabled;"></textarea>
					<input type="hidden" id="hidMenuCodeMulti" name="hidMenuCodeMulti" value="">
				</div>
		    	<div id="idMenuCodeTextTo" class="left" style="width: 170px;">
		    		　～　
		    		<input type="text" class="txtNum13 txt_left ClearTarget txtDisabled " id="txtMenuCodeTo" name="txtMenuCodeTo" value="" style="ime-mode:disabled;" maxlength="13" disabled>
		    	</div>
				<div class="left">
					<label for="rdoMenuCode1">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode1" value="<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>" onclick='asCodeChange(0,"txtMenuCode_To")'>
						値指定</label>
					<label for="rdoMenuCode2">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode2" value="<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>" onclick='asCodeChange(0,"txtMenuCode_To")'>
						複数指定</label>
					<label for="rdoMenuCode3">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode3" value="<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>" onclick='asCodeChange(0,"txtMenuCode_To")'>
						前方一致</label>
					<label for="rdoMenuCode4">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoMenuCode" id="rdoMenuCode4" value="<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>" onclick='asCodeChange(1,"txtMenuCode_To")'>
						範囲指定</label>
				</div>
			</td>
		</tr>	    
		<!-- 半製品名称 -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %>" class="common_search_cell_header">名称</td>
			<td class="cell_field">
		    	＊<input type="text" class="txt_left ClearTarget" id="txtMenuName" style="width:300px;" name="txtMenuName" value="" maxlength="50">＊
			</td>
		<!-- 対象日 -->
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %>" class="common_search_cell_header">対象日</td>
			<td class="cell_field">
				    <select size="1" name="idTaisyoYear" id="idTaisyoYear" class="selNum4" onchange="afGetYoubi();">
				        <%For xIdx = Cint(Left(apstrKiten,4)) - URIAGE_YEARRANGE_INPUT To (Cint(Left(apstrDateGetsudoTo,4)) +1)%>
					        <%If xIdx = Cint(Left(apstrSysDate,4)) Then%>
						        <option value='<% = xIdx %>' selected><%=xIdx%></option>
					        <%Else%>
						        <option value='<% = xIdx %>'><%=xIdx%></option>
					        <%End If%>
				        <%Next%>	
				    </select>
				&nbsp;年&nbsp;

				<select name="idTaisyoMonth" id="idTaisyoMonth" size="1" class="selNum2" onchange="afGetYoubi();">
				    <%For xIdx = 1 To 12%>
					    <%If xIdx = Cint(Mid(apstrSysDate,6,2)) Then%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
					    <%Else%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
					    <%End If%>
				    <%Next%>		
				</select>&nbsp;月&nbsp;

				<select name="idTaisyoDay" id="idTaisyoDay" size="1" class="selNum2" onchange="afGetYoubi();">
				    <%For xIdx = 1 To 31%>
					    <%If xIdx = Cint(Right(apstrSysDate,2)) Then%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
					    <%Else%>
						    <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
					    <%End If%>
				    <%Next%>
				</select>&nbsp;日&nbsp;
				<font id='Youbi'></font>&nbsp;&nbsp;
				<img id="idCalender" name="Calender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idTaisyoYear','idTaisyoMonth','idTaisyoDay','対象日','',afGetYoubi,'<%= Cint(Left(apstrKiten,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apstrDateGetsudoTo,4)) +1 %>',400,360);">
			</td>
		</tr>	
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %>" class='common_search_cell_header' height="<%=xColHeight%>">大分類</td>
			<td class='cell_field' height="<%=xColHeight%>">
				<select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per" size="5" multiple>
				</select>
				<input type="hidden" id="idDaiBunruiSelector_InitValue"    value="">
				<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI %>">
			</td>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %>" class="common_search_cell_header" height="<%=xColHeight%>">中分類
			</td>
			<td class="cell_field" height="<%=xColHeight%>">
				<select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per" size="5" multiple>
				</select>
				<input type="hidden" id="idChuBunruiSelector_InitValue"    value="">
				<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="1">
				<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
			</td>
		</tr>
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>" class="common_search_cell_header">
				配送部門
			</td>
			<td class="cell_field" colspan="3">
				<label for="rdoHaisobumonTani_1">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoHaisobumonTani" id="rdoHaisobumonTani_1" value="1">
					設定有り</label>
				<label for="rdoHaisobumonTani_2">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoHaisobumonTani" id="rdoHaisobumonTani_2" value="2">
					設定無し</label>
				<label for="rdoHaisobumonTani_3">
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoHaisobumonTani" id="rdoHaisobumonTani_3" value="3" checked>
					全て</label>
			</td>
		</tr>
	
	</table>

	<br>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="15%">
			<col width="*">
		</colgroup>
		<tr>
			<td class='search_cell_group_header' colspan="2">レシピ食材情報
			</td>
		</tr>
		<!-- 食材指定 -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %>" class="common_search_cell_header">食材指定
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="idSyokuzaiShitei" name="SyokuzaiShitei" 
			 class="img_button" width="20px" height="15px">
			</td>
			<td class="cell_field">
				<table>
					<tr>
						<td>
							<span id="spanSyokuzaiShitei">&nbsp;</span>
						</td>
						<td style="align:right;">
							<input type="button" value="クリア" id="idSyokuzaiShiteiClear" name="idSyokuzaiShiteiClear" class="img_button">
						</td>
					</tr>
				</table>
			</td>
		</tr>	    
		<!-- 食材ｺｰﾄﾞ -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %>" class="common_search_cell_header">食材コード</td>
			<td class="cell_field" nowrap>
		    	<div id="idSyokuzaiCodeTextFrom" class="left" style="width: 130px;">
		    		<input type="text" class="txtNum13 txt_left ClearTarget" id="txtSyokuzaiCode_From" name="txtSyokuzaiCode_From" value="" style="ime-mode:disabled;" maxlength="13">
		    	</div>
		    	<div id="idSyokuzaiCodeTextArea" class="left nodisp" style="width: 130px;">
		    		<textarea id="txtSyokuzaiCode" name="txtSyokuzaiCode" style="width: 125px; height: 75px;ime-mode:disabled;"></textarea>
					<input type="hidden" id="hidSyokuzaiCodeMulti" name="hidSyokuzaiCodeMulti" value="">
		    	</div>
		    	<div id="idSyokuzaiCodeTextTo" class="left" style="width: 170px;">
		    		　～　
		    		<input type="text" class="txtNum13 txt_left ClearTarget txtDisabled " id="txtSyokuzaiCode_To" name="txtSyokuzaiCode_To" value="" style="ime-mode:disabled;" maxlength="13" disabled>
		    	</div>
		    	<div class="left">
		    		<label for="rdoSyokuzaiCode_1">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_1" value="<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>" onclick='asCodeChange(0,"txtSyokuzaiCode_To")'>
						値指定</label>
					<label for="rdoSyokuzaiCode_2">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_2" value="<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>" onclick='asCodeChange(0,"txtSyokuzaiCode_To")'>
						複数指定</label>
					<label for="rdoSyokuzaiCode_3">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_3" value="<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>" onclick='asCodeChange(0,"txtSyokuzaiCode_To")'>
						前方一致</label>
					<label for="rdoSyokuzaiCode_4">
						<input type="radio" class="Search_Condition_rdo_Code" name="rdoSyokuzaiCode" id="rdoSyokuzaiCode_4" value="<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>" onclick='asCodeChange(1,"txtSyokuzaiCode_To")'>
						範囲指定</label>
				</div>
			</td>
		</tr>	    
		<!-- 食材名称 -->	    
		<tr>
			<td id="thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAIMEISYO %>" class="common_search_cell_header">食材名称</td>
			<td class="cell_field">
		    	＊<input type="text" class="txt_left ClearTarget" id="txtSyokuzaiName" style="width:300px;" name="txtSyokuzaiName" value="" maxlength="50">＊
			</td>
		</tr>	
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgSearchReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" />
	<input type="hidden" id="hidPhase" name="hidPhase" value="<%= apintPhase%>">
	<input type="hidden" id="hidSyokuzaiShiteiCd" name="hidSyokuzaiShiteiCd" value="">
	<input type="hidden" id="hidKitenbi" name="hidKitenbi" value="<%= apstrKiten%>">
	<input type="hidden" id="hidGetsudoTo" name="hidGetsudoTo" value="<%= apstrDateGetsudoTo%>">
	<input type="hidden" id="hidKensakuAfterFlg" name="hidKensakuAfterFlg" value="0">
	
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmKensaku">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
<%' カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="divKensakuMeisai">
	
</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>
<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then%>
<%'【POPUP】検索画面
'--- 店舗
%>  <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
<%	Call csCreateTenpoSearchLayerHtml_Param(False)%>
<%end if%>
<%
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml()
End Sub
%>
